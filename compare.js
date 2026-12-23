import { formatProps, TEXT_PROPERTIES, LAYOUT_PROPERTIES, layoutChange } from "./formats.js";

// Compares two documents that extract.js has turned into lists of blocks (paragraphs).
// No browser APIs are used here, so this file can be tested with `node --test`.
//
// Block: { text, sec: "body" | "margin" | "notes", fmt?: string, layout?: object, group?: any }
//   fmt and layout say how the text and the paragraph look; see formats.js.
//   Neighbouring blocks with the same group (the cells of a table row) are kept side by side.

export const SECTIONS = ["body", "margin", "notes"];

const CJK = "\\p{Script=Han}\\p{Script=Hiragana}\\p{Script=Katakana}\\p{Script=Thai}";
const TOKEN = new RegExp(
  `[${CJK}]` +                                             // scripts without spaces: one by one
  `|\\.{4,}` +                                             // dot leaders in a table of contents
  `|_{3,}` +                                               // blanks to fill in
  `|\\p{N}+(?:[.,]\\p{N}+)+` +                             // 1,250.75
  `|(?:(?![${CJK}])[\\p{L}\\p{M}\\p{N}])+(?:['’](?:(?![${CJK}])[\\p{L}\\p{M}\\p{N}])+)*` + // word, don't
  `|[^\\s\\p{L}\\p{M}\\p{N}]`, "gu");                      // any single symbol
const WORDLIKE = /[\p{L}\p{N}]/u;
const LINE_END_HYPHEN = "-\uE000"; // written by extract.js where a PDF line ends in a hyphen

const plainMarks = s => s
  .replace(/[‘’‚‛′]/g, "'").replace(/[“”„‟″]/g, '"').replace(/[‐‑‒–—―−]/g, "-");

function tokenize(blocks, first, opt) {
  const out = [];
  blocks.forEach((block, i) => {
    for (const m of block.text.matchAll(TOKEN)) {
      const raw = m[0];
      if (raw.startsWith("....")) continue;
      const word = WORDLIKE.test(raw);
      if (!word && opt.ignorePunctuation) continue;
      let key = raw[0] === "_" ? (raw.length > 2 ? "___" : raw) : raw;
      key = key.replace(/[‐‑]/g, "-");
      if (opt.ignoreQuotes) key = plainMarks(key);
      if (opt.ignoreCase) key = key.toLowerCase();
      out.push({ b: first + i, s: m.index, e: m.index + raw.length, raw, key, word });
    }
  });
  return out;
}

// A hyphen at the end of a PDF line may belong to the word ("well-known") or only to the line
// ("compar-ison"). Whichever spelling appears elsewhere in the two documents decides.
export function resolveHyphens(docs) {
  if (!docs.some(d => d.some(b => b.text.includes(LINE_END_HYPHEN)))) return docs;
  const seen = new Set();
  const words = /[\p{L}\p{N}]+(?:-[\p{L}\p{N}]+)*/gu;
  for (const d of docs) for (const b of d) {
    for (const m of b.text.matchAll(words)) {
      if (b.text[m.index + m[0].length + 1] === "\uE000" || b.text[m.index - 1] === "\uE000") continue;
      seen.add(m[0].toLowerCase());
    }
  }
  return docs.map(d => d.map(b => {
    if (!b.text.includes(LINE_END_HYPHEN)) return b;
    const pages = b.pages?.map(p => [...p]);
    let { text, fmt } = b, at;
    while ((at = text.indexOf(LINE_END_HYPHEN)) >= 0) {
      const left = text.slice(0, at).match(/[\p{L}\p{N}-]*$/u)[0];
      const right = text.slice(at + 2).match(/^[\p{L}\p{N}]*(?:-(?!\uE000)[\p{L}\p{N}]+)*/u)[0];
      const join = seen.has((left + right).toLowerCase()) && !seen.has((left + "-" + right).toLowerCase());
      const cut = join ? 2 : 1;
      text = text.slice(0, at) + (join ? "" : "-") + text.slice(at + 2);
      if (fmt) fmt = fmt.slice(0, join ? at : at + 1) + fmt.slice(at + 2);
      pages?.forEach(p => { if (p[0] > at) p[0] -= cut; });
    }
    return { ...b, text, fmt, pages };
  }));
}

// Headers and footers have no order of their own (first page, odd pages, even pages), and files list
// them differently. Puts those of b that also occur in a in the same order as there.
function matchMarginOrder(a, b) {
  const order = new Map(a.filter(x => x.sec === "margin").map((x, i) => [x.text, i]));
  const mine = b.filter(x => x.sec === "margin");
  let last = -1;
  const place = new Map(mine.map(x => [x, last = order.get(x.text) ?? last]));
  return [...b.filter(x => x.sec !== "margin"), ...mine.sort((x, y) => place.get(x) - place.get(y))];
}

// ---------- Alignment ----------

// Returns match[i] = index in b of the token that a[i] corresponds to, or -1.
export function align(aKeys, bKeys) {
  const ids = new Map();
  const toId = k => { let v = ids.get(k); if (v === undefined) ids.set(k, v = ids.size); return v; };
  const a = Int32Array.from(aKeys, toId), b = Int32Array.from(bKeys, toId);
  const match = new Int32Array(a.length).fill(-1);
  const work = [[0, a.length, 0, b.length]];
  while (work.length) {
    let [a0, a1, b0, b1] = work.pop();
    while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) match[a0++] = b0++;
    while (a0 < a1 && b0 < b1 && a[a1 - 1] === b[b1 - 1]) match[--a1] = --b1;
    if (a0 === a1 || b0 === b1) continue;
    if ((a1 - a0) * (b1 - b0) <= 1e6) { lcs(a, b, a0, a1, b0, b1, match); continue; }
    let anchors = [];
    for (const k of [5, 3, 1]) {
      anchors = uniqueAnchors(a, b, a0, a1, b0, b1, k);
      if (anchors.length) break;
    }
    if (!anchors.length) {
      // Nothing distinctive to hold on to: split both sides at the same proportion.
      const am = (a0 + a1) >> 1, bm = (b0 + b1) >> 1;
      work.push([a0, am, b0, bm], [am, a1, bm, b1]);
      continue;
    }
    let pa = a0, pb = b0;
    for (const [i, j] of anchors) {
      if (i < pa || j < pb) continue;
      match[i] = j;
      work.push([pa, i, pb, j]);
      pa = i + 1; pb = j + 1;
    }
    work.push([pa, a1, pb, b1]);
  }
  return match;
}

function lcs(a, b, a0, a1, b0, b1, match) {
  const n = a1 - a0, m = b1 - b0, w = m + 1;
  const t = new Uint32Array((n + 1) * w);
  for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) {
    t[i * w + j] = a[a0 + i] === b[b0 + j]
      ? t[(i + 1) * w + j + 1] + 1
      : Math.max(t[(i + 1) * w + j], t[i * w + j + 1]);
  }
  for (let i = 0, j = 0; i < n && j < m;) {
    if (a[a0 + i] === b[b0 + j]) match[a0 + i++] = b0 + j++;
    else if (t[(i + 1) * w + j] >= t[i * w + j + 1]) i++;
    else j++;
  }
}

// Runs of k tokens that occur exactly once on each side, reduced to those in the same order.
function uniqueAnchors(a, b, a0, a1, b0, b1, k) {
  const index = (s, from, to) => {
    const map = new Map();
    for (let i = from; i + k <= to; i++) {
      const key = k === 1 ? s[i] : s.subarray(i, i + k).join();
      map.set(key, map.has(key) ? -1 : i);
    }
    return map;
  };
  const inB = index(b, b0, b1), pairs = [];
  for (const [key, i] of index(a, a0, a1)) {
    const j = inB.get(key);
    if (i >= 0 && j >= 0) pairs.push([i, j]); // -1 means repeated; undefined fails the test too
  }
  pairs.sort((x, y) => x[0] - y[0]);
  const tails = [], prev = new Int32Array(pairs.length);
  pairs.forEach(([, j], p) => {
    let lo = 0, hi = tails.length;
    while (lo < hi) { const mid = (lo + hi) >> 1; if (pairs[tails[mid]][1] < j) lo = mid + 1; else hi = mid; }
    prev[p] = lo ? tails[lo - 1] : -1;
    tails[lo] = p;
  });
  const chain = [];
  for (let p = tails.length ? tails[tails.length - 1] : -1; p >= 0; p = prev[p]) chain.push(pairs[p]);
  return chain.reverse();
}

// Drops tiny matches ("the", ",") stranded between two larger changes, so that a rewritten
// sentence reads as one difference and not as confetti.
function dropStrandedMatches(match, bLen) {
  for (let pass = 0; pass < 3; pass++) {
    const runs = [];
    for (let i = 0; i < match.length;) {
      if (match[i] < 0) { i++; continue; }
      let n = 1;
      while (i + n < match.length && match[i + n] === match[i] + n) n++;
      runs.push({ i, j: match[i], n });
      i += n;
    }
    let dropped = false, ai = 0, bj = 0;
    runs.forEach((r, x) => {
      const next = runs[x + 1] || { i: match.length, j: bLen };
      const left = Math.max(r.i - ai, r.j - bj);
      const right = Math.max(next.i - r.i - r.n, next.j - r.j - r.n);
      if (r.n <= 3 && r.n * 2 <= left && r.n * 2 <= right) {
        for (let k = 0; k < r.n; k++) match[r.i + k] = -1;
        dropped = true;
      } else { ai = r.i + r.n; bj = r.j + r.n; }
    });
    if (!dropped) return;
  }
}

// "sent [by post,] by email" and "sent by [post, by] email" are the same edit. Moves the edges of
// an addition or deletion to where a person would put them: after a sentence or a comma.
function tidyEdges(match, A, B) {
  const slide = (own, i0, i1, keep) => { // own[i0..i1) is unmatched
    const score = (s, e) => {
      const first = s === 0 || own[s - 1].b !== own[s].b, last = e === own.length || own[e].b !== own[e - 1].b;
      const end = own[e - 1].raw;
      return first && last ? 4 : /^[.!?]$/.test(end) ? 3 : /^[,;:]$/.test(end) ? 2 : /^[.!?,;:]$/.test(own[s].raw) ? 0 : 1;
    };
    let best = 0, top = score(i0, i1);
    for (let k = 1; k <= i1 - i0 && i0 - k >= 0 && keep(k) && own[i0 - k].key === own[i1 - k].key; k++) {
      const s = score(i0 - k, i1 - k);
      if (s > top) { top = s; best = k; }
    }
    return best;
  };
  for (let i = 0, j = 0; i < A.length || j < B.length;) {
    if (i < A.length && match[i] === j) { i++; j++; continue; }
    const i0 = i, j0 = j;
    while (i < A.length && match[i] < 0) i++;
    j = i < A.length ? match[i] : B.length;
    const keep = k => match[i0 - k] === j0 - k;
    if (j === j0) {
      const k = slide(A, i0, i, keep);
      for (let x = 1; x <= k; x++) { match[i - x] = j0 - x; match[i0 - x] = -1; }
    } else if (i === i0) {
      const k = slide(B, j0, j, keep);
      for (let x = 1; x <= k; x++) match[i0 - x] = j - x;
    }
  }
}

// ---------- Rows: which paragraphs sit side by side ----------

function buildRows(a, b, A, B, match, aRange, bRange) {
  const whole = (list, n) => { // the first and one-past-last block of the group that n is in
    let s = n, e = n + 1;
    const g = list[n].group;
    if (g !== undefined) { while (list[s - 1]?.group === g) s--; while (list[e]?.group === g) e++; }
    return [s, e];
  };
  const size = toks => { const m = new Map(); for (const t of toks) m.set(t.b, (m.get(t.b) || 0) + 1); return m; };
  const sa = size(A), sb = size(B), links = [];
  match.forEach((j, i) => {
    if (j < 0) return;
    const x = A[i].b, y = B[j].b, last = links[links.length - 1];
    if (last && last.x === x && last.y === y) last.n++;
    else links.push({ x, y, n: 1 });
  });
  const rows = [];
  let pa = aRange[0], pb = bRange[0], cur = null;
  const flush = () => { if (cur) { rows.push(cur); pa = cur.a1; pb = cur.b1; cur = null; } };
  const gap = (a1, b1) => { if (pa < a1 || pb < b1) rows.push({ a0: pa, a1, b0: pb, b1 }); };
  for (const { x, y, n } of links) {
    if (n < 0.3 * Math.min(sa.get(x), sb.get(y))) continue;
    const [a0, a1] = whole(a, x), [b0, b1] = whole(b, y);
    if (cur && (a0 < cur.a1 || b0 < cur.b1)) {
      cur.a1 = Math.max(cur.a1, a1); cur.b1 = Math.max(cur.b1, b1);
      continue;
    }
    flush();
    gap(a0, b0);
    cur = { a0, a1, b0, b1 };
  }
  flush();
  gap(aRange[1], bRange[1]);
  return rows;
}

// ---------- Differences ----------

const joinText = (blocks, ranges) => ranges.map(r => blocks[r.b].text.slice(r.s, r.e)).join(" ¶ ");

function rangesOf(toks, from, to) {
  const out = [];
  for (let i = from; i < to; i++) {
    const t = toks[i], last = out[out.length - 1];
    if (last && last.b === t.b) last.e = t.e; else out.push({ b: t.b, s: t.s, e: t.e });
  }
  return out;
}

// Where something is missing on this side: just after the token before it, if in the same row.
function caretAt(toks, i, from, to) {
  if (i > from) return { b: toks[i - 1].b, o: toks[i - 1].e };
  if (i < to) return { b: toks[i].b, o: toks[i].s };
  return null;
}

function categorize(da, db) {
  if (!da.length || !db.length) {
    const all = da.length ? da : db;
    if (all.every(t => !t.word)) return "punctuation";
    return all.length === 1 && /^[\p{N}.,]+$/u.test(all[0].raw) ? "number" : "wording";
  }
  const text = (d, f) => d.filter(f || (() => true)).map(t => t.raw).join(" ");
  const isWord = t => t.word;
  if (text(da).toLowerCase() === text(db).toLowerCase()) return "capitals";
  if (text(da, isWord) === text(db, isWord)) return "punctuation";
  if (plainMarks(text(da)) === plainMarks(text(db))) return "punctuation";
  const digitsOut = s => s.replace(/\p{N}+(?:[.,]\p{N}+)*/gu, "0");
  if (digitsOut(text(da)) === digitsOut(text(db))) return "number";
  return "wording";
}

// For one word changed into a similar one, the letters that differ.
function letterFocus(ra, rb, ta, tb) {
  if (ra.length !== 1 || rb.length !== 1 || /\s/.test(ta) || /\s/.test(tb)) return;
  const min = Math.min(ta.length, tb.length);
  let p = 0, q = 0;
  while (p < min && ta[p] === tb[p]) p++;
  while (q < min - p && ta[ta.length - 1 - q] === tb[tb.length - 1 - q]) q++;
  if ((p + q) * 2 < Math.max(ta.length, tb.length)) return;
  ra[0].focus = [ra[0].s + p, ra[0].e - q];
  rb[0].focus = [rb[0].s + p, rb[0].e - q];
}

/**
 * options: ignoreCase, ignorePunctuation, ignoreQuotes, ignoreSpacing, ignoreFormatting,
 *   ignoreFont, ignoreLayout
 * Returns { a, b, rows, items }. a and b are the block lists that the positions refer to.
 */
export function compareDocuments(aBlocks, bBlocks, options = {}) {
  const bySection = list => SECTIONS.flatMap(s => list.filter(b => b.sec === s));
  const [a, b] = resolveHyphens([bySection(aBlocks), bySection(matchMarginOrder(aBlocks, bBlocks))]);
  const rows = [], items = [];
  const pairedA = new Set(), pairedB = new Set();         // blocks of a and b whose layout has been compared
  const wordsA = new Map(), wordsB = new Map();           // matched words per block
  const properties = TEXT_PROPERTIES.filter(([, cat]) => !(cat === "formatting" ? options.ignoreFormatting : options.ignoreFont));

  for (const sec of SECTIONS) {
    const range = list => { const f = list.findIndex(x => x.sec === sec); return f < 0 ? [0, 0] : [f, f + list.filter(x => x.sec === sec).length]; };
    const ar = range(a), br = range(b);
    const A = tokenize(a.slice(...ar), ar[0], options), B = tokenize(b.slice(...br), br[0], options);
    const match = align(A.map(t => t.key), B.map(t => t.key));
    dropStrandedMatches(match, B.length);

    let i = 0, j = 0;
    for (const r of buildRows(a, b, A, B, match, ar, br)) {
      const row = rows.length;
      rows.push({ ...r, sec });
      const i0 = i, j0 = j;
      let i1 = i, j1 = j;
      while (i1 < A.length && A[i1].b < r.a1) i1++;
      while (j1 < B.length && B[j1].b < r.b1) j1++;
      // Align again inside the row, so that a match never points to a paragraph in another row.
      const local = align(A.slice(i, i1).map(t => t.key), B.slice(j, j1).map(t => t.key));
      dropStrandedMatches(local, j1 - j);
      tidyEdges(local, A.slice(i, i1), B.slice(j, j1));
      const matched = x => local[x - i0] < 0 ? -1 : local[x - i0] + j0;
      const open = new Map(); // changes of format that the next word may continue

      while (i < i1 || j < j1) {
        if (i < i1 && matched(i) === j) {
          if (!options.ignoreSpacing && i > i0 && j > j0 && matched(i - 1) === j - 1) spacing(A, B, i, j, row);
          if (A[i].word) { layout(A[i].b, B[j].b, row); formatting(A[i], B[j], row, open); }
          i++; j++;
          continue;
        }
        const fi = i, fj = j;
        while (i < i1 && matched(i) < 0) i++;
        j = i < i1 ? matched(i) : j1;
        const ra = rangesOf(A, fi, i), rb = rangesOf(B, fj, j);
        const ta = joinText(a, ra), tb = joinText(b, rb);
        letterFocus(ra, rb, ta, tb);
        items.push({
          row, kind: !ra.length ? "added" : !rb.length ? "deleted" : "changed",
          cat: categorize(A.slice(fi, i), B.slice(fj, j)), ra, rb, ta, tb,
          ca: ra.length ? null : caretAt(A, fi, i0, i1), cb: rb.length ? null : caretAt(B, fj, j0, j1),
          moveKey: i - fi + j - fj >= 4 && (ra.length ? A.slice(fi, i) : B.slice(fj, j)).map(t => t.key).join(" "),
        });
      }
    }
  }

  function spacing(A, B, i, j, row) {
    const pa = A[i - 1], ta = A[i], pb = B[j - 1], tb = B[j];
    const splitA = pa.b !== ta.b, splitB = pb.b !== tb.b;
    if (splitA && splitB) return;
    const gap = (list, p, t) => list[t.b].text.slice(p.e, t.s).replace(/\s/g, " ");
    const base = { row, kind: "changed", cat: "spacing", ra: [], rb: [], ca: null, cb: null };
    const quote = (list, p, t) => p.b !== t.b
      ? `${p.raw} ¶ ${t.raw}` : p.raw + gap(list, p, t).replace(/ /g, "␣") + t.raw;
    if (!splitA && !splitB) {
      const ga = gap(a, pa, ta), gb = gap(b, pb, tb);
      if (ga === gb || (ga + gb).trim()) return;
      base.note = !ga ? "Space added" : !gb ? "Space removed" : gb.length > ga.length ? "Extra space added" : "Extra space removed";
    } else base.note = splitA ? "Paragraphs joined" : "Paragraph split";
    const mark = (p, t, split, R, C) => {
      if (split) base[C] = { b: t.b, o: t.s, text: "¶" };
      else if (p.e === t.s) base[C] = { b: t.b, o: t.s };
      else base[R] = [{ b: t.b, s: p.e, e: t.s }];
    };
    mark(pa, ta, splitA, "ra", "ca");
    mark(pb, tb, splitB, "rb", "cb");
    items.push({ ...base, ta: quote(a, pa, ta), tb: quote(b, pb, tb) });
  }

  function formatting(ta, tb, row, open) {
    const x = a[ta.b], y = b[tb.b];
    if (!x.fmt || !y.fmt) return;
    const count = (m, n) => m.set(n, (m.get(n) || 0) + 1);
    count(wordsA, ta.b); count(wordsB, tb.b);
    const fa = x.fmt.slice(ta.s, ta.e), fb = y.fmt.slice(tb.s, tb.e);
    if (fa === fb) { open.clear(); return; }
    const pairs = [];
    for (let k = 0; k < Math.min(fa.length, fb.length); k++) {
      if (!k || fa[k] !== fa[k - 1] || fb[k] !== fb[k - 1]) pairs.push([formatProps(fa[k]), formatProps(fb[k])]);
    }
    for (const [prop, cat, say] of properties) {
      const hit = pairs.find(([p, q]) => p[prop] !== undefined && q[prop] !== undefined && p[prop] !== q[prop]);
      if (!hit) { open.delete(prop); continue; }
      const note = say(hit[0][prop], hit[1][prop]);
      let run = open.get(prop);
      if (run && run.note === note && run.ra[0].b === ta.b && run.rb[0].b === tb.b) {
        run.ra[0].e = ta.e; run.rb[0].e = tb.e; run.words++;
      } else {
        run = { row, kind: "changed", cat, note, words: 1, ra: [{ b: ta.b, s: ta.s, e: ta.e }], rb: [{ b: tb.b, s: tb.s, e: tb.e }], ca: null, cb: null };
        open.set(prop, run);
        items.push(run);
      }
      run.ta = joinText(a, run.ra); run.tb = joinText(b, run.rb);
    }
  }

  // Compares how two paragraphs are set, once, when their first matching word is reached.
  function layout(na, nb, row) {
    if (options.ignoreLayout || pairedA.has(na) || pairedB.has(nb)) return;
    pairedA.add(na); pairedB.add(nb);
    const x = a[na].layout, y = b[nb].layout;
    if (!x || !y) return;
    for (const [prop, note] of LAYOUT_PROPERTIES) {
      const values = layoutChange(prop, x[prop], y[prop]);
      if (values) items.push({ row, kind: "changed", cat: "layout", note, ta: values[0], tb: values[1], ra: [], rb: [], ca: null, cb: null, pa: [na], pb: [nb] });
    }
  }

  // A change of font or layout usually runs through a whole document. When the same change covers
  // whole paragraphs, it is listed once with the number of paragraphs.
  const wide = new Map(), kept = [];
  for (const it of items) {
    it.rows = [it.row];
    const whole = it.cat === "layout" || it.words && it.words === wordsA.get(it.ra[0].b) && it.words === wordsB.get(it.rb[0].b);
    delete it.words;
    if (!whole) { kept.push(it); continue; }
    const key = [it.note, ...(it.cat === "layout" ? [it.ta, it.tb] : [])].join("|"), first = wide.get(key);
    if (!first) { wide.set(key, it); it.count = 1; kept.push(it); continue; }
    first.count++;
    first.rows.push(it.row);
    first.ra.push(...it.ra); first.rb.push(...it.rb);
    first.pa?.push(...it.pa); first.pb?.push(...it.pb);
  }

  // The same passage deleted in one place and added in another was moved.
  const removed = new Map();
  for (const it of kept) if (it.kind === "deleted" && it.moveKey) {
    if (!removed.has(it.moveKey)) removed.set(it.moveKey, []);
    removed.get(it.moveKey).push(it);
  }
  for (const it of kept) if (it.kind === "added" && it.moveKey) {
    const from = removed.get(it.moveKey)?.shift();
    if (!from) continue;
    from.cat = it.cat = "moved";
    from.partner = it; it.partner = from;
  }
  kept.forEach((it, id) => { it.id = id; delete it.moveKey; });
  for (const it of kept) if (it.partner) it.partner = it.partner.id;
  return { a, b, rows, items: kept };
}
