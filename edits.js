import { identify, readDocx, openPdf, isMostlyImage, listPages, ReadError } from "./extract.js";
import { formatProps } from "./formats.js";
import { traceDrawing, toLines, findRedlines, findPrintedBoxes, findChangeBars, readMarkups } from "./pdfmarks.js";

// Lists the edits that are marked in one document: tracked changes and comments in a Word file,
// markups and printed redlines in a PDF.
//
// findEdits(file, onProgress) resolves to { type, edits, warnings } plus `blocks` for Word, or
// `pdf` and `sizes` for a PDF. Edit: { id, kind, before?, after?, target? (the text that is marked),
// note?, pre?, post?, near? (text around it), author?, date?, replies, done?, status?, label? }
// plus where it is: `spots` [{ b, s, e }] in blocks, or `page` and `boxes`.

export async function findEdits(file, onProgress = () => {}) {
  const { kind, data } = await identify(file);
  if (kind === "text") throw new ReadError("A text file can't hold marked edits. Add a Word (.docx) or PDF file.");
  const found = kind === "word" ? await fromWord(data) : await fromPdf(data, onProgress);
  found.edits.forEach((e, id) => { e.id = id; e.replies ||= []; });
  return found;
}

// ---------- Joining pieces ----------

// runs: the document's text in order, cut where its marking changes:
// { type: "ins" | "del" | "from" | "to" | null, text, author?, date?, pre, post, wraps? (goes on from
// the line or paragraph before), breaks? (a new paragraph starts here), ... }
// Pieces of one edit are joined, and a deletion next to an addition becomes one replacement.
export function joinRuns(runs, merge) {
  const groups = [];
  let open = null; // the group that the next run may continue
  for (const r of runs) {
    if (!r.type) { if (r.text.trim() || open && r.text.length > 2) open = null; else if (open) open.gap = (open.gap || "") + r.text; continue; }
    const same = open && open.type === r.type && (open.author || "") === (r.author || "") && !(open.last.breaks && !r.wraps) && (!r.breaks || r.wraps);
    if (same) {
      const sep = r.wraps && !open.gap ? r.joint ?? (/\s$/.test(open.text) || /^\s/.test(r.text) ? "" : " ") : open.gap || "";
      open.text += sep + r.text; open.post = r.post; open.parts.push(r); open.last = r; open.gap = "";
    } else {
      const g = { type: r.type, text: r.text, author: r.author, date: r.date, pre: r.pre, post: r.post, parts: [r], last: r };
      if (open && (!r.breaks || r.wraps)) g.after = { group: open, gap: open.gap || "" };
      groups.push(g); open = g;
    }
  }
  const edits = [], used = new Set();
  for (const g of groups) {
    if (used.has(g) || !g.text.length) continue;
    const next = groups[groups.indexOf(g) + 1];
    const touches = next && next.after?.group === g && (g.author || "") === (next.author || "");
    const pair = touches && (g.type === "del" && next.type === "ins" || g.type === "ins" && next.type === "del" && !next.after.gap && !/\s$/.test(g.text));
    const base = { author: g.author, date: g.date, pre: g.pre, post: pair ? next.post : g.post, ...merge(pair ? [...g.parts, ...next.parts] : g.parts) };
    if (pair) {
      used.add(next);
      const [del, ins] = g.type === "del" ? [g, next] : [next, g];
      edits.push({ kind: "replace", before: del.text, after: ins.text, ...base });
    } else if (g.type === "ins") edits.push({ kind: "insert", after: g.text, ...base });
    else if (g.type === "del") edits.push({ kind: "delete", before: g.text, ...base });
    else edits.push({ kind: "move", [g.type === "from" ? "before" : "after"]: g.text, ...base });
  }
  return edits;
}

// ---------- Word ----------

const TYPES = { ins: "ins", del: "del", moveFrom: "from", moveTo: "to" };

async function fromWord(data) {
  const track = {};
  const { blocks, warnings, pages } = await readDocx(data, track);
  return { type: "word", blocks, warnings, pages, edits: wordEdits(blocks, track.comments) };
}

export function wordEdits(blocks, comments = []) {
  const index = new Map(blocks.map((b, i) => [b, i])), runs = [], extra = [];
  const AROUND = 45;
  const around = (b, s, e) => {
    const { text, marks = [] } = blocks[b], gone = marks.filter(m => m.type === "del" || m.type === "moveFrom");
    const kept = (from, to) => [...text.slice(from, to).split("")].filter((_, i) => !gone.some(m => m.s <= from + i && m.e > from + i)).join(""); // without deleted text
    const pre = kept(0, s), post = kept(e, text.length);
    return {
      pre: pre.length > AROUND ? "…" + pre.slice(-AROUND).replace(/^\S*\s/, "") : pre,
      post: post.length > AROUND ? post.slice(0, AROUND).replace(/\s\S*$/, "") + "…" : post,
    };
  };
  const spots = parts => ({ spots: parts.map(p => ({ b: p.b, s: p.s, e: p.e, type: p.type })) });

  let wasFull = null; // the change that covers the end of the previous paragraph, its mark or its row
  blocks.forEach((block, b) => {
    const n = block.text.length, kind = Array(n).fill(null), look = Array(n).fill(false);
    for (const m of block.marks || []) {
      if (TYPES[m.type]) for (let i = m.s; i < m.e; i++) kind[i] = m;
      if (m.type === "link") for (let i = m.s; i < m.e; i++) look[i] = true;
      if (m.type === "format" || m.type === "layout") extra.push({ kind: "format", note: m.note, target: block.text.slice(m.s, m.e), author: m.author, date: m.date, ...spots([{ b, s: m.s, e: m.e }]), ...around(b, m.s, m.e) });
    }
    // Struck out, highlighted, or colored and underlined by hand.
    let lit = null;
    for (let i = 0; i <= n; i++) {
      const p = i < n && block.fmt ? formatProps(block.fmt[i]) : {};
      if (i < n && !kind[i]) {
        if (p.s) kind[i] = HAND.del; else if (p.u && p.color && !isGray(p.color) && !look[i]) kind[i] = HAND.ins;
      }
      if (lit && p.highlight !== lit.color) {
        extra.push({ kind: "highlight", target: block.text.slice(lit.s, i), ...spots([{ b, s: lit.s, e: i }]), ...around(b, lit.s, i) });
        lit = null;
      }
      if (!lit && p.highlight) lit = { s: i, color: p.highlight };
    }
    const sameChange = (x, y) => x && y && TYPES[x.type] === TYPES[y.type] && x.author === y.author;
    for (let i = 0; i < n;) {
      let e = i + 1;
      while (e < n && (kind[e] === kind[i] || sameChange(kind[e], kind[i]) && !kind[e].hand === !kind[i].hand)) e++;
      const m = kind[i], wraps = i === 0 && sameChange(wasFull, m) && (wasFull.row === undefined || wasFull.row === m.row);
      runs.push({
        type: m ? TYPES[m.type] : null, text: block.text.slice(i, e), author: m?.author, date: m?.date, b, s: i, e,
        breaks: i === 0, wraps, joint: wraps && wasFull.row !== undefined ? " | " : " ¶ ", ...around(b, i, e),
      });
      i = e;
    }
    const tail = kind[n - 1], end = block.end;
    wasFull = end || (tail?.row !== undefined ? tail : null);
    if (end && !sameChange(tail, end)) {
      const word = { ins: "added", moveTo: "added", del: "deleted", moveFrom: "deleted" }[end.type];
      const next = blocks[b + 1];
      if (!(next?.marks || []).some(m => m.s === 0 && sameChange(m, end))) {
        extra.push({ kind: "paragraph", note: `Paragraph break ${word} here`, author: end.author, date: end.date, ...spots([{ b, s: n, e: n }]), pre: around(b, n, n).pre, post: next && next.sec === block.sec ? next.text.slice(0, AROUND) + (next.text.length > AROUND ? "…" : "") : "" });
      }
    }
  });

  const edits = joinRuns(runs, spots);
  // The two halves of a move are one edit.
  for (const e of edits.filter(e => e.kind === "move" && e.before)) {
    const to = edits.find(t => t.kind === "move" && t.after && !t.before && t.after.trim() === e.before.trim());
    if (to) { e.after = to.after; e.to = to.spots; e.spots = [...e.spots, ...to.spots]; edits.splice(edits.indexOf(to), 1); }
  }
  for (const c of comments || []) {
    const e = { kind: "comment", note: c.text, author: c.author, date: c.date, done: c.done, replies: c.replies.map(r => ({ text: r.text, author: r.author, date: r.date })) };
    const from = c.from && index.get(c.from.block), to = c.to && index.get(c.to.block);
    if (from !== undefined && from !== null) {
      const last = to ?? from, place = [];
      for (let b = from; b <= last; b++) {
        const s = b === from ? c.from.o : 0, end = b === last && to != null ? c.to.o : blocks[b].text.length;
        if (end > s || from === last) place.push({ b, s, e: Math.max(s, end) });
      }
      e.target = place.map(p => blocks[p.b].text.slice(p.s, p.e)).join(" ¶ ");
      Object.assign(e, spots(place), { pre: around(from, place[0].s, 0).pre, post: around(place.at(-1).b, 0, place.at(-1).e).post });
    } else e.spots = [];
    extra.push(e);
  }
  const at = e => e.spots[0] ? e.spots[0].b * 1e6 + e.spots[0].s : Infinity;
  return [...edits, ...extra].sort((a, b) => at(a) - at(b));
}
const HAND = { ins: { type: "ins", author: "", date: "", hand: true }, del: { type: "del", author: "", date: "", hand: true } };
const isGray = c => { const v = [1, 3, 5].map(i => parseInt(c.slice(i, i + 2), 16)); return Math.max(...v) - Math.min(...v) < 45; };

// ---------- PDF ----------

async function fromPdf(data, onProgress) {
  const { lib, pdf } = await openPdf(data);
  try {
    const edits = [], sizes = [], scans = [], style = {}, found = [];
    for (let n = 1; n <= pdf.numPages; n++) {
      const page = await pdf.getPage(n), view = page.getViewport({ scale: 1 });
      const size = { width: view.width, height: view.height };
      sizes.push(size);
      const [ops, annotations] = [await page.getOperatorList(), await page.getAnnotations()];
      const drawn = traceDrawing(lib.OPS, ops, view.transform, id => page.commonObjs.has(id) ? page.commonObjs.get(id) : null);
      const lines = toLines(drawn.glyphs);
      const corners = r => { const m = view.transform, p = (x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]], a = p(r[0], r[1]), b = p(r[2], r[3]); return { x0: Math.min(a[0], b[0]), x1: Math.max(a[0], b[0]), y0: Math.min(a[1], b[1]), y1: Math.max(a[1], b[1]) }; };
      const links = annotations.filter(a => a.subtype === "Link").map(a => corners(a.rect));
      const letters = lines.reduce((sum, l) => sum + l.text.length, 0);
      if (letters < 200 && await isMostlyImage(lib, page)) scans.push(n);
      found.push({ n, ...pageEdits({ drawn, lines, size, links, annotations, base: view.transform, style }) });
      page.cleanup();
      onProgress(`${Math.round(n / pdf.numPages * 100)}%`);
    }
    // A bar in the margin means something only in a document that has printed redlines.
    const redlined = found.some(p => p.redlined);
    for (const { n, list, bars } of found) for (const e of [...list, ...(redlined ? bars : [])].sort((a, b) => a.boxes[0].y0 - b.boxes[0].y0 || a.boxes[0].x0 - b.boxes[0].x0)) edits.push({ ...e, page: n });
    const warnings = [];
    if (scans.length) warnings.push(`Page${scans.length > 1 ? "s" : ""} ${listPages(scans)} ${scans.length > 1 ? "are scans" : "is a scan"}. Edits that were on the paper or in the picture can't be found there, so read ${scans.length > 1 ? "those pages" : "that page"} yourself.`);
    return { type: "pdf", pdf, sizes, edits, warnings, pages: pdf.numPages };
  } catch (e) { await pdf.loadingTask.destroy(); throw e; }
}

export function pageEdits({ drawn, lines, size, links = [], annotations = [], base, style = {} }) {
  const red = findRedlines(drawn, lines, size, links, style);
  const joined = joinRuns(red.runs, parts => ({ boxes: parts.flatMap(p => p.boxes) })).filter(e => (e.before || e.after).trim() || e.kind === "delete");
  const printed = findPrintedBoxes(drawn, red.lines, joined.filter(e => e.kind === "delete"));
  const list = [...joined.filter(e => !e.taken), ...red.edits, ...printed.edits, ...readMarkups(annotations, drawn.notes, printed.lines, base)];
  return { list, bars: findChangeBars(drawn.shapes, printed.lines, list, size), redlined: joined.length > 0 || red.edits.some(e => e.kind === "comment") };
}
