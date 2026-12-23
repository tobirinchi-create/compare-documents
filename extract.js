import { formatCode, TEXT_PROPERTIES, LAYOUT_PROPERTIES, layoutChange } from "./formats.js";

// Turns a .docx, .pdf or .txt file into a list of blocks for compare.js.
// Everything runs in the browser: the files are never sent anywhere.
//
// extract(file, hints) resolves to { blocks, warnings, type, pages? }
// Block: { text, sec, fmt?, layout?, group?, scan?, bullet?, heading?, pages?: [[offset, pageNumber], ...] }

const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const SUPER_GAP = "\u200A"; // put before a raised number, so that "word¹" is not read as "word1"

const NO_FORMAT = formatCode({}); // for text whose look is not known

export class ReadError extends Error {}

export async function extract(file, hints = {}) {
  const { kind, data } = await identify(file);
  return kind === "pdf" ? readPdf(data, hints) : kind === "word" ? readDocx(data) : readText(data);
}

export async function identify(file) {
  const ext = file.name.toLowerCase().match(/\.([^.]+)$/)?.[1];
  const data = await file.arrayBuffer();
  const magic = String.fromCharCode(...new Uint8Array(data.slice(0, 4)));
  if (magic === "%PDF" || ext === "pdf") return { kind: "pdf", data };
  if (ext === "txt" || ext === "md") return { kind: "text", data };
  if (magic.startsWith("PK") && (ext === "docx" || ext === "docm" || ext === "dotx")) return { kind: "word", data };
  if (magic === "\xD0\xCF\x11\xE0") {
    throw new ReadError(ext === "docx"
      ? "This Word file is password-protected. Remove the password in Word, then add it again."
      : "This is an older Word format (.doc). Open it in Word, save it as .docx, then add it again.");
  }
  throw new ReadError("This file type can't be read. Use a Word (.docx), PDF or plain text file.");
}

function readText(data) {
  let text;
  const bytes = new Uint8Array(data);
  const utf16 = bytes[0] === 0xFF && bytes[1] === 0xFE ? "utf-16le" : bytes[0] === 0xFE && bytes[1] === 0xFF ? "utf-16be" : null;
  try { text = new TextDecoder(utf16 || "utf-8", { fatal: true }).decode(data); }
  catch { text = new TextDecoder("windows-1252").decode(data); }
  const blocks = text.split(/\r\n?|\n/).map(t => t.trim()).filter(Boolean).map(text => ({ text, sec: "body" }));
  if (!blocks.length) throw new ReadError("This file is empty.");
  return { blocks, warnings: [], type: "text" };
}

// ====================================================================== Word

const kids = (n, name) => n ? [...n.children].filter(c => c.localName === name) : [];
const kid = (n, name) => n ? [...n.children].find(c => c.localName === name) : undefined;
const val = (n, name = "val") => n ? n.getAttributeNS(W, name) ?? n.getAttribute("w:" + name) : null;
const isOn = n => !!n && !["0", "false", "off", "none"].includes(val(n));

function readRunProps(rPr) {
  const p = {};
  for (const [tag, key] of [["b", "b"], ["i", "i"], ["u", "u"], ["strike", "s"], ["dstrike", "s"], ["caps", "caps"], ["vanish", "hidden"]]) {
    const n = kid(rPr, tag);
    if (n) p[key] = isOn(n);
  }
  const v = kid(rPr, "vertAlign"), font = kid(rPr, "rFonts"), size = kid(rPr, "sz"), color = kid(rPr, "color"), light = kid(rPr, "highlight");
  if (v) p.va = val(v) === "baseline" ? "" : val(v);
  if (font) {
    const theme = val(font, "asciiTheme"), name = val(font, "ascii");
    if (theme) p.font = "theme:" + theme.slice(0, 5); // "major" or "minor"
    else if (name) p.font = name;
  }
  if (size) p.size = +val(size) / 2;
  if (color) p.color = /^[0-9a-f]{6}$/i.test(val(color)) && val(color) !== "000000" ? "#" + val(color).toLowerCase() : "";
  if (light) p.highlight = val(light) === "none" ? "" : val(light);
  return p;
}

const PLAIN = { b: false, i: false, u: false, s: false, va: "", size: 10, color: "", highlight: "" };

// Paragraph settings as Word stores them. Lengths are in twentieths of a point.
function readParagraphProps(pPr) {
  const p = {}, jc = kid(pPr, "jc"), ind = kid(pPr, "ind"), sp = kid(pPr, "spacing");
  if (jc) p.jc = val(jc);
  if (ind) {
    const left = val(ind, "left") ?? val(ind, "start"), right = val(ind, "right") ?? val(ind, "end");
    if (left != null) p.left = +left;
    if (right != null) p.right = +right;
    if (val(ind, "hanging") != null) p.first = -val(ind, "hanging");
    else if (val(ind, "firstLine") != null) p.first = +val(ind, "firstLine");
  }
  if (sp) {
    if (val(sp, "before") != null) p.before = +val(sp, "before");
    if (val(sp, "after") != null) p.after = +val(sp, "after");
    if (val(sp, "line") != null) { p.line = +val(sp, "line"); p.rule = val(sp, "lineRule") || "auto"; }
  }
  return p;
}

function describeLayout(p) {
  const inches = v => `${+((v || 0) / 1440).toFixed(2)}"`, points = v => `${+((v || 0) / 20).toFixed(1)} pt`;
  const indent = [];
  if (p.left) indent.push(`left ${inches(p.left)}`);
  if (p.right) indent.push(`right ${inches(p.right)}`);
  if (p.first) indent.push(p.first > 0 ? `first line ${inches(p.first)}` : `hanging ${inches(-p.first)}`);
  const align = { center: "center", right: "right", end: "right", both: "justify", distribute: "justify" }[p.jc] || "left";
  return {
    align: [align], indent: indent.join(", ") || "none",
    line: !p.line ? "1 line" : p.rule === "auto" ? `${+(p.line / 240).toFixed(2)} line${p.line === 240 ? "" : "s"}` : `${p.rule === "exact" ? "exactly" : "at least"} ${points(p.line)}`,
    gap: `${points(p.before)} before, ${points(p.after)} after`,
  };
}

// With `track`, tracked changes and comments are kept as marks on the blocks instead of being
// accepted, for edits.js: block.marks: [{ type, s, e, author, date, note? }], block.end (the change
// that made or removed the paragraph's end), and track.comments.
export async function readDocx(data, track) {
  let zip;
  try { zip = await JSZip.loadAsync(data); }
  catch { throw new ReadError("This Word file is damaged and can't be opened."); }
  const xml = async path => {
    const f = zip.file(path);
    if (!f) return null;
    const d = new DOMParser().parseFromString(await f.async("string"), "application/xml");
    if (d.getElementsByTagName("parsererror").length) throw new ReadError("This Word file is damaged and can't be opened.");
    return d.documentElement;
  };
  const relsOf = async path => {
    const map = new Map(), root = await xml(path.replace(/([^/]+)$/, "_rels/$1.rels"));
    const base = path.includes("/") ? path.replace(/[^/]+$/, "") : "";
    if (root) for (const r of root.children) {
      const t = r.getAttribute("Target");
      map.set(r.getAttribute("Id"), { type: r.getAttribute("Type").split("/").pop(), path: t.startsWith("/") ? t.slice(1) : base + t });
    }
    return map;
  };
  const packageRels = await xml("_rels/.rels");
  const top = [...(packageRels?.children || [])].map(r => ({ type: r.getAttribute("Type").split("/").pop(), path: r.getAttribute("Target").replace(/^\//, "") }));
  const main = top.find(r => r.type === "officeDocument")?.path || "word/document.xml";
  const root = await xml(main);
  if (!root) throw new ReadError("This doesn't look like a Word document.");
  const rels = await relsOf(main);
  const part = async type => { const r = [...rels.values()].find(r => r.type === type); return r ? xml(r.path) : null; };
  const [stylesXml, numberingXml, footnotes, endnotes, settings, theme] = await Promise.all(["styles", "numbering", "footnotes", "endnotes", "settings", "theme"].map(part));

  const styles = readStyles(stylesXml), numbering = readNumbering(numberingXml, styles);
  const seen = { changes: false, hidden: false, comments: false, pictures: 0 };
  if (track) Object.assign(track, { starts: new Map(), ends: new Map(), refs: new Map(), pending: [], last: null });
  const noteOrder = [];
  const hasRendered = root.getElementsByTagNameNS(W, "lastRenderedPageBreak").length > 0;
  const page = { n: 1, known: hasRendered };
  const themeFonts = {};
  for (const name of ["major", "minor"]) themeFonts[name] = [...(theme?.getElementsByTagName("*") || [])].find(n => n.localName === name + "Font")?.children[0]?.getAttribute("typeface") || undefined;
  const ctx = { track, themeFonts, rows: { n: 0 }, styles, numbering, seen, noteOrder, page };

  const blocks = readBlocks(kid(root, "body"), "body", ctx);

  const margin = [], usedMargins = new Set();
  const evenOdd = isOn(kid(settings, "evenAndOddHeaders"));
  for (const want of ["headerReference", "footerReference"]) {
    for (const sect of root.getElementsByTagNameNS(W, "sectPr")) for (const ref of kids(sect, want)) {
      const type = val(ref, "type");
      if (type === "first" && !isOn(kid(sect, "titlePg")) || type === "even" && !evenOdd) continue;
      const id = [...ref.attributes].find(a => a.localName === "id")?.value, r = rels.get(id);
      if (!r || usedMargins.has(r.path)) continue;
      usedMargins.add(r.path);
      const x = await xml(r.path);
      if (x) for (const b of readBlocks(x, "margin", { ...ctx, page: { known: false } })) {
        if (!margin.some(m => m.text === b.text)) margin.push(b);
      }
    }
  }

  const notes = [];
  for (let i = 0; i < noteOrder.length; i++) {
    const { kind, id, label } = noteOrder[i];
    const note = kids(kind === "footnote" ? footnotes : endnotes, kind).find(n => val(n, "id") === id);
    if (!note) continue;
    const bs = readBlocks(note, "notes", { ...ctx, page: { known: false } });
    if (bs[0]) {
      bs[0].text = `${label} ${bs[0].text}`; bs[0].fmt = NO_FORMAT.repeat(label.length + 1) + bs[0].fmt;
      for (const m of bs[0].marks || []) { m.s += label.length + 1; m.e += label.length + 1; }
      bs[0].shift = label.length + 1;
    }
    notes.push(...bs);
  }

  const all = [...blocks, ...margin, ...notes], warnings = [];
  if (!all.length) throw new ReadError("No text was found in this Word file.");
  if (track) {
    track.comments = readComments(await part("comments"), await part("commentsExtended"), track);
    const others = ["sectPrChange", "tblPrChange", "tblGridChange", "trPrChange", "tcPrChange", "cellIns", "cellDel", "cellMerge"];
    const n = others.reduce((sum, name) => sum + root.getElementsByTagNameNS(W, name).length, 0);
    if (n) warnings.push(`${n} tracked change${n > 1 ? "s" : ""} to table or page settings ${n > 1 ? "are" : "is"} not listed. Look at ${n > 1 ? "them" : "it"} in Word.`);
    if (seen.hidden) warnings.push("Has hidden text. Edits in it are not listed.");
    return { blocks: all, warnings, type: "word", pages: hasRendered ? page.n : undefined };
  }
  if (seen.changes) warnings.push("Has tracked changes. They were read as if all were accepted.");
  if (seen.comments) warnings.push("Has comments. They were not compared.");
  if (seen.hidden) warnings.push("Has hidden text. It was not compared.");
  if (seen.pictures) warnings.push(`Has ${seen.pictures} picture${seen.pictures > 1 ? "s" : ""} or drawing${seen.pictures > 1 ? "s" : ""}. Only their text boxes were compared.`);
  return { blocks: all, warnings, type: "word", pages: hasRendered ? page.n : undefined };
}

// Returns [{ text, author, date, done, replies, from, to }] in the file's order. from and to are { block, o }.
function readComments(root, extended, track) {
  const byPara = new Map(), all = [];
  const extra = new Map([...(extended?.children || [])].map(n => {
    const get = name => [...n.attributes].find(a => a.localName === name)?.value;
    return [get("paraId"), { parent: get("paraIdParent"), done: get("done") === "1" }];
  }));
  for (const c of kids(root, "comment")) {
    const id = val(c, "id"), ps = [...c.getElementsByTagNameNS(W, "p")];
    const text = ps.map(p => [...p.getElementsByTagNameNS(W, "*")].map(n => n.localName === "t" ? n.textContent : n.localName === "tab" || n.localName === "br" ? " " : "").join("")).join("\n").trim();
    const last = ps.at(-1), paraId = last && [...last.attributes].find(a => a.localName === "paraId")?.value;
    const place = p => p?.spot.block ? { block: p.spot.block, o: p.o + p.spot.shift + (p.spot.block.shift || 0) } : null;
    const ref = place(track.refs.get(id));
    const comment = {
      text, author: val(c, "author") || "", date: val(c, "date") || "", replies: [], done: !!extra.get(paraId)?.done,
      from: place(track.starts.get(id)) || ref, to: place(track.ends.get(id)) || ref, parent: extra.get(paraId)?.parent,
    };
    byPara.set(paraId, comment);
    all.push(comment);
  }
  return all.filter(c => {
    const parent = c.parent && byPara.get(c.parent);
    if (parent) parent.replies.push(c);
    return !parent;
  });
}

function readStyles(root) {
  const map = new Map(), defaults = {};
  for (const s of kids(root, "style")) {
    const pPr = kid(s, "pPr"), numPr = kid(pPr, "numPr"), id = val(s, "styleId"), type = val(s, "type");
    map.set(id, {
      based: val(kid(s, "basedOn")), run: readRunProps(kid(s, "rPr")), par: readParagraphProps(pPr),
      numId: val(kid(numPr, "numId")), ilvl: val(kid(numPr, "ilvl")),
      parts: new Map(kids(s, "tblStylePr").map(t => [val(t, "type"), readRunProps(kid(t, "rPr"))])),
      heading: /^(heading \d|title)$/i.test(val(kid(s, "name")) || ""),
    });
    if (val(s, "default") === "1" || val(s, "default") === "true") defaults[type] = id;
  }
  const base = readRunProps(kid(kid(kid(root, "docDefaults"), "rPrDefault"), "rPr"));
  const chain = id => { const c = []; while (id && map.has(id) && !c.includes(id)) { c.push(id); id = map.get(id).based; } return c.map(i => map.get(i)); };
  const baseLayout = readParagraphProps(kid(kid(kid(root, "docDefaults"), "pPrDefault"), "pPr"));
  const cache = new Map();
  return {
    defaultParagraph: defaults.paragraph,
    run(id) {
      if (!cache.has(id)) cache.set(id, Object.assign({}, ...chain(id).reverse().map(s => s.run)));
      return cache.get(id);
    },
    base,
    // What a table's style says about the text of one cell: the whole table first, then special rows and columns.
    cell(id, places) {
      const c = chain(id).reverse();
      return Object.assign({}, ...c.map(s => s.run), ...places.flatMap(p => c.map(s => s.parts.get(p) || {})));
    },
    paragraph: id => Object.assign({}, baseLayout, ...chain(id).reverse().map(s => s.par)),
    num(id) {
      const c = chain(id), n = c.find(s => s.numId != null);
      return n && { numId: n.numId, ilvl: c.find(s => s.ilvl != null)?.ilvl ?? null };
    },
    heading: id => chain(id).some(s => s.heading),
  };
}

function readNumbering(root, styles) {
  const abs = new Map(), nums = new Map(), counters = new Map(), started = new Set();
  const level = l => ({
    start: +(val(kid(l, "start")) ?? 1), fmt: val(kid(l, "numFmt")) || "decimal", text: val(kid(l, "lvlText")) || "",
    style: val(kid(l, "pStyle")), legal: isOn(kid(l, "isLgl")), par: readParagraphProps(kid(l, "pPr")), restart: val(kid(l, "lvlRestart")),
  });
  for (const a of kids(root, "abstractNum")) {
    abs.set(val(a, "abstractNumId"), { link: val(kid(a, "numStyleLink")), levels: new Map(kids(a, "lvl").map(l => [+val(l, "ilvl"), level(l)])) });
  }
  for (const n of kids(root, "num")) {
    const over = new Map();
    for (const o of kids(n, "lvlOverride")) {
      const start = val(kid(o, "startOverride")), l = kid(o, "lvl");
      over.set(+val(o, "ilvl"), { start: start == null ? null : +start, level: l && level(l) });
    }
    nums.set(val(n, "numId"), { abs: val(kid(n, "abstractNumId")), over });
  }
  const resolve = numId => {
    const n = nums.get(numId);
    let id = n?.abs, a = abs.get(id);
    if (a?.link) { const linked = nums.get(styles.num(a.link)?.numId); if (linked) { id = linked.abs; a = abs.get(id); } }
    return a && { id, a, over: n.over, get: l => n.over.get(l)?.level || a.levels.get(l) };
  };
  // Returns { label } or { bullet: true } and advances the counters.
  return (numId, ilvl, styleId) => {
    const r = resolve(numId);
    if (!r) return null;
    if (ilvl == null) ilvl = [...r.a.levels].find(([, l]) => l.style && l.style === styleId)?.[0] ?? 0;
    ilvl = +ilvl;
    const lv = r.get(ilvl);
    if (!lv) return null;
    if (lv.fmt === "bullet") return { bullet: true, par: lv.par };
    if (!counters.has(r.id)) counters.set(r.id, []);
    const c = counters.get(r.id), key = numId + "/" + ilvl, forced = r.over.get(ilvl)?.start;
    if (forced != null && !started.has(key)) c[ilvl] = forced;
    else c[ilvl] = c[ilvl] == null ? lv.start : c[ilvl] + 1;
    started.add(key);
    for (let l = 0; l < ilvl; l++) c[l] ??= r.get(l)?.start ?? 1;
    for (let l = ilvl + 1; l < c.length; l++) if (r.get(l)?.restart !== "0") c[l] = undefined;
    return { par: lv.par, label: lv.text.replace(/%(\d)/g, (_, d) => formatNumber(c[d - 1] ?? 1, lv.legal ? "decimal" : r.get(d - 1)?.fmt)).trim() };
  };
}

function formatNumber(n, fmt) {
  const letters = () => String.fromCharCode(97 + (n - 1) % 26).repeat(Math.ceil(n / 26));
  const roman = () => {
    let s = "", v = n;
    for (const [r, x] of [["m", 1000], ["cm", 900], ["d", 500], ["cd", 400], ["c", 100], ["xc", 90], ["l", 50], ["xl", 40], ["x", 10], ["ix", 9], ["v", 5], ["iv", 4], ["i", 1]]) while (v >= x) { s += r; v -= x; }
    return s;
  };
  switch (fmt) {
    case "none": return "";
    case "lowerLetter": return n > 0 ? letters() : "";
    case "upperLetter": return n > 0 ? letters().toUpperCase() : "";
    case "lowerRoman": return roman();
    case "upperRoman": return roman().toUpperCase();
    case "decimalZero": return String(n).padStart(2, "0");
    case "ordinal": return n + (n % 100 > 10 && n % 100 < 14 ? "th" : ["th", "st", "nd", "rd"][n % 10] || "th");
    default: return String(n);
  }
}

function readBlocks(container, sec, ctx) {
  const out = [];
  let cellRun = null; // inside a styled table: gives the style's text properties for a cell
  let row = 0; // a table inside a table cell belongs to the outer row
  const track = ctx.track, changes = []; // the tracked changes that surround the current place, outermost first
  const within = (type, node, walk, more) => { changes.push({ type, author: val(node, "author") || "", date: val(node, "date") || "", ...more }); walk(); changes.pop(); };
  const walk = node => {
    for (const c of node?.children || []) {
      switch (c.localName) {
        case "p": paragraph(c); break;
        case "ins": case "del": case "moveTo": case "moveFrom":
          ctx.seen.changes = true;
          if (track) within(c.localName, c, () => walk(c)); else if (c.localName === "ins" || c.localName === "moveTo") walk(c);
          break;
        case "commentRangeStart": track?.pending.push(val(c, "id")); break;
        case "commentRangeEnd": if (track?.last) track.ends.set(val(c, "id"), track.last); break;
        case "tr":
          if (track) {
            const change = kid(kid(c, "trPr"), "del") || kid(kid(c, "trPr"), "ins");
            if (change) { within(change.localName, change, () => { row ||= ++ctx.rows.n; walk(c); row = 0; }, { row: ctx.rows.n + 1 }); break; }
          } else if (kid(kid(c, "trPr"), "del")) { ctx.seen.changes = true; break; }
          if (!row) { row = ++ctx.rows.n; walk(c); row = 0; } else walk(c);
          break;
        case "AlternateContent": walk(kid(c, "Choice") || kid(c, "Fallback")); break;
        case "tbl": table(c); break;
        case "tc": case "sdt": case "sdtContent": case "customXml": walk(c); break;
      }
    }
  };

  function table(tbl) {
    const outer = cellRun, tblPr = kid(tbl, "tblPr"), style = val(kid(tblPr, "tblStyle")), look = kid(tblPr, "tblLook");
    if (!style) { walk(tbl); return; }
    const bits = parseInt(val(look) || "0", 16);
    const uses = (name, bit) => val(look, name) != null ? ["1", "true", "on"].includes(val(look, name)) : !!(bits & bit);
    const rows = kids(tbl, "tr");
    cellRun = tc => {
      const tr = closest(tc, "tr"), r = rows.indexOf(tr), cells = kids(tr, "tc"), n = cells.indexOf(tc), places = [];
      if (n === 0 && uses("firstColumn", 0x80)) places.push("firstCol");
      if (n === cells.length - 1 && uses("lastColumn", 0x100)) places.push("lastCol");
      if (r === 0 && uses("firstRow", 0x20)) places.push("firstRow");
      if (r === rows.length - 1 && uses("lastRow", 0x40)) places.push("lastRow");
      return ctx.styles.cell(style, places);
    };
    walk(tbl);
    cellRun = outer;
  }

  function paragraph(p) {
    const pPr = kid(p, "pPr"), styleId = val(kid(pPr, "pStyle")) || ctx.styles.defaultParagraph;
    const tc = cellRun && closest(p, "tc");
    const pRun = { ...ctx.styles.base, ...(tc ? cellRun(tc) : {}), ...ctx.styles.run(styleId) };
    const boxes = [], fields = [];
    let text = "", fmt = "";
    const pages = ctx.page.known ? [[0, ctx.page.n]] : undefined;
    const marks = [], spot = { block: null, shift: 0 }; // only filled in when changes are tracked
    const here = () => ({ spot, o: text.length });
    let links = 0;
    if (track) for (const id of track.pending.splice(0)) track.starts.set(id, here());

    const put = (s, props = {}) => {
      if (!s) return;
      const f = fields.find(f => f.isPage && f.result);
      if (f) { if (f.done) return; f.done = true; s = "#"; }
      if (props.hidden) { ctx.seen.hidden = true; return; }
      if (props.caps) s = s.toUpperCase();
      if (props.va === "superscript" && /^\d/.test(s) && !/[\s\u200A]$/.test(text)) s = SUPER_GAP + s;
      const start = text.length;
      text += s;
      if (track && changes.length) marks.push({ ...changes.at(-1), s: start, e: text.length });
      if (track && (links || fields.some(f => /^\s*HYPERLINK/i.test(f.instr || "")))) marks.push({ type: "link", s: start, e: text.length });
      const { hidden, caps, ...look } = { ...PLAIN, ...props };
      if (look.font?.startsWith("theme:")) look.font = ctx.themeFonts[look.font.slice(6)];
      fmt += formatCode(look).repeat(s.length);
    };
    const isPageField = instr => sec === "margin" && /^\s*(PAGE|NUMPAGES|SECTIONPAGES)\b/i.test(instr);

    const inline = node => {
      for (const c of node.children) {
        switch (c.localName) {
          case "r": run(c); break;
          case "ins": case "del": case "moveTo": case "moveFrom":
            ctx.seen.changes = true;
            if (track) within(c.localName, c, () => inline(c)); else if (c.localName === "ins" || c.localName === "moveTo") inline(c);
            break;
          case "commentRangeStart": ctx.seen.comments = true; track?.starts.set(val(c, "id"), here()); break;
          case "commentRangeEnd": track?.ends.set(val(c, "id"), here()); break;
          case "hyperlink": links++; inline(c); links--; break;
          case "fldSimple": {
            const f = { instr: val(c, "instr") || "", isPage: isPageField(val(c, "instr") || ""), result: true };
            fields.push(f); inline(c); fields.pop(); break;
          }
          case "t": put(c.textContent, pRun); break; // text inside an equation
          case "pPr": case "rPr": break;
          case "AlternateContent": inline(kid(c, "Choice") || kid(c, "Fallback") || c); break;
          default: if (c.children.length) inline(c);
        }
      }
    };

    const run = r => {
      const rPr = kid(r, "rPr"), charStyle = val(kid(rPr, "rStyle"));
      const props = { ...pRun, ...(charStyle ? ctx.styles.run(charStyle) : {}), ...readRunProps(rPr) };
      const piece = c => {
        switch (c.localName) {
          case "t": case "delText": put(c.textContent, props); break;
          case "tab": case "ptab": put("\t", props); break;
          case "cr": put("\n", props); break;
          case "br": put("\n", props); break;
          case "noBreakHyphen": put("-", props); break;
          case "sym": put(symbol(c), props); break;
          case "lastRenderedPageBreak":
            if (ctx.page.known) { ctx.page.n++; if (text.trim()) pages.push([text.length, ctx.page.n]); else pages[0][1] = ctx.page.n; }
            break;
          case "commentReference": ctx.seen.comments = true; track?.refs.set(val(c, "id"), here()); break;
          case "fldChar": {
            const type = val(c, "fldCharType"), f = fields[fields.length - 1];
            if (type === "begin") fields.push({ instr: "" });
            else if (type === "separate" && f) { f.result = true; f.isPage = isPageField(f.instr); }
            else if (type === "end") {
              if (f && !f.result && isPageField(f.instr)) { fields.pop(); put("#", props); }
              else fields.pop();
            }
            break;
          }
          case "instrText": { const f = fields[fields.length - 1]; if (f) f.instr = (f.instr || "") + c.textContent; break; }
          case "footnoteReference": case "endnoteReference": {
            const kind = c.localName.replace("Reference", ""), id = val(c, "id");
            const n = ctx.noteOrder.filter(x => x.kind === kind).length + 1;
            const label = kind === "footnote" ? String(n) : formatNumber(n, "lowerRoman");
            ctx.noteOrder.push({ kind, id, label });
            put(SUPER_GAP + label, { ...props, va: "superscript" });
            break;
          }
          case "AlternateContent": for (const x of (kid(c, "Choice") || kid(c, "Fallback") || c).children) piece(x); break;
          case "drawing": case "pict": case "object": {
            const found = [...c.getElementsByTagNameNS(W, "txbxContent")]
              .filter(t => !closest(t.parentNode, "txbxContent", c) && !closest(t, "Fallback", c));
            boxes.push(...found);
            if (!found.length) { ctx.seen.pictures++; if (track) put("[picture]", props); }
            break;
          }
        }
      };
      const start = text.length;
      for (const c of r.children) piece(c);
      const old = track && kid(rPr, "rPrChange");
      if (old && text.length > start) {
        const oldPr = kid(old, "rPr"), oldStyle = val(kid(oldPr, "rStyle"));
        const before = { ...PLAIN, ...pRun, ...(oldStyle ? ctx.styles.run(oldStyle) : {}), ...readRunProps(oldPr) }, after = { ...PLAIN, ...props };
        for (const p of [before, after]) if (p.font?.startsWith("theme:")) p.font = ctx.themeFonts[p.font.slice(6)];
        const note = TEXT_PROPERTIES.filter(([key]) => (before[key] || "") !== (after[key] || "")).map(([key, , say]) => say(before[key], after[key])).join("; ");
        if (note) marks.push({ type: "format", note, s: start, e: text.length, author: val(old, "author") || "", date: val(old, "date") || "" });
      }
    };

    inline(p);
    // A tracked change can consist of the spaces at the end of a paragraph, so those are kept then.
    const lead = track ? 0 : text.match(/^\s*/)[0].length, end = track ? text.length : text.trimEnd().length;
    const body = text.slice(lead, end);
    const own = kid(pPr, "numPr"), fromStyle = ctx.styles.num(styleId);
    const numId = val(kid(own, "numId")) ?? fromStyle?.numId;
    const ilvl = val(kid(own, "ilvl")) ?? fromStyle?.ilvl ?? null;
    const gone = marks.filter(m => m.type === "del" || m.type === "moveFrom").reduce((n, m) => n + m.e - m.s, 0);
    const markDeleted = kid(kid(pPr, "rPr"), "del") && gone === body.length;
    const num = numId && numId !== "0" && !markDeleted ? ctx.numbering(numId, ilvl, styleId) : null;
    const label = num?.label && body ? num.label + " " : "";
    if (body) {
      out.push({
        text: label + body, fmt: NO_FORMAT.repeat(label.length) + fmt.slice(lead, end), sec,
        // An indent set by the list counts, unless the paragraph or its style sets its own.
        layout: describeLayout({ ...(own ? { ...ctx.styles.paragraph(styleId), ...num?.par } : { ...num?.par, ...ctx.styles.paragraph(styleId) }), ...readParagraphProps(pPr) }),
        group: row || undefined, bullet: num?.bullet, heading: ctx.styles.heading(styleId),
        pages: pages?.map(([o, n]) => [o ? Math.max(0, o - lead) + label.length : 0, n]),
      });
      if (track) keepMarks(out.at(-1), label.length);
    }
    for (const b of boxes) walk(b);

    function keepMarks(block, shift) {
      for (const m of marks) { m.s += shift; m.e += shift; }
      const old = kid(pPr, "pPrChange");
      if (old) {
        const oldPr = kid(old, "pPr"), oldStyle = val(kid(oldPr, "pStyle")) || ctx.styles.defaultParagraph;
        const before = describeLayout({ ...ctx.styles.paragraph(oldStyle), ...readParagraphProps(oldPr) });
        const after = describeLayout({ ...ctx.styles.paragraph(styleId), ...readParagraphProps(pPr) });
        const notes = LAYOUT_PROPERTIES.flatMap(([key, name]) => { const c = layoutChange(key, before[key], after[key]); return c ? [`${name}: ${c[0]} → ${c[1]}`] : []; });
        if (oldStyle !== styleId) notes.unshift(`Style: ${oldStyle || "none"} → ${styleId || "none"}`);
        if (val(kid(kid(oldPr, "numPr"), "numId")) !== val(kid(own, "numId"))) notes.push("List numbering or bullets");
        if (notes.length) marks.push({ type: "layout", note: notes.join("; "), s: 0, e: block.text.length, author: val(old, "author") || "", date: val(old, "date") || "" });
      }
      const mark = kid(pPr, "rPr"), end = kid(mark, "ins") || kid(mark, "del") || kid(mark, "moveTo") || kid(mark, "moveFrom");
      if (end) block.end = { type: end.localName, author: val(end, "author") || "", date: val(end, "date") || "" };
      block.marks = marks;
      spot.block = block; spot.shift = shift;
      track.last = { spot, o: body.length };
    }
  }

  walk(container);
  return out;
}

const closest = (n, name, stop) => { for (; n && n !== stop; n = n.parentNode) if (n.localName === name) return n; return null; };

function symbol(c) {
  const code = parseInt(val(c, "char"), 16) & 0xFF, font = val(c, "font") || "";
  if (/symbol/i.test(font) && code === 0xB7 || /wingdings/i.test(font) && code === 0xA7) return "•";
  const known = { 0xFC: "✓", 0xFB: "✗", 0xFE: "☑", 0xA8: "☐", 0xE0: "→" };
  return /wingdings/i.test(font) ? known[code] || "▯" : "▯";
}

// ======================================================================= PDF

let pdfjs;
async function loadPdfjs() {
  if (!pdfjs) {
    pdfjs = await import("./vendor/pdf.min.js");
    pdfjs.GlobalWorkerOptions.workerSrc = new URL("./vendor/pdf.worker.min.js", import.meta.url).href;
  }
  return pdfjs;
}

const LIGATURES = { "ﬀ": "ff", "ﬁ": "fi", "ﬂ": "fl", "ﬃ": "ffi", "ﬄ": "ffl", "ﬅ": "st", "ﬆ": "st" };
const cleanPdfText = s => s.normalize("NFC").replace(/[ﬀ-ﬆ]/g, c => LIGATURES[c]).replace(/\u00AD/g, "").replace(/[\u0000-\u0008\u000B-\u001F]/g, "");
const CJK = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u;
const BULLET = /^[•●○◦▪■□‣⁃➢\uF000-\uF0FF][\s\u200A]*/u;
const LIST_START = /^(?:[•●○◦▪■□‣⁃➢\uF000-\uF0FF–-]\s|\(?(?:\d{1,3}(?:\.\d{1,3})*|[a-zA-Z]|[ivxIVX]{1,5})[.)]\s)/u;

export async function openPdf(data) {
  const lib = await loadPdfjs();
  try {
    const pdf = await lib.getDocument({ data: new Uint8Array(data), isEvalSupported: false, verbosity: 0, fontExtraProperties: true, wasmUrl: new URL("./vendor/wasm/", import.meta.url).href }).promise;
    return { lib, pdf };
  } catch (e) {
    if (e?.name === "PasswordException") throw new ReadError("This PDF is password-protected. Save a copy without the password, then add it again.");
    if (e?.name === "InvalidPDFException") throw new ReadError("This PDF is damaged and can't be opened.");
    throw e;
  }
}

async function readPdf(data, hints) {
  const { lib, pdf } = await openPdf(data);
  const pages = [], scans = [], total = pdf.numPages;
  for (let n = 1; n <= total; n++) {
    const page = await pdf.getPage(n);
    const { items } = await page.getTextContent({ disableNormalization: true });
    const [, y0, , y1] = page.view;
    const lines = toLines(items, await readFonts(page, items));
    // A scan can carry a little real text, such as a stamp or a page number.
    const letters = lines.reduce((sum, l) => sum + l.text.length, 0);
    if (!letters || letters < 200 && await isMostlyImage(lib, page)) scans.push(n);
    pages.push({ n, lines, top: y1, height: y1 - y0, middle: (page.view[0] + page.view[2]) / 2 });
    page.cleanup();
    hints.onProgress?.(`${Math.round(n / total * 100)}%`);
  }
  const warnings = [];
  const fields = await pdf.getFieldObjects().catch(() => null);
  let failed = false;
  const read = [], whole = []; // scanned pages that gave more text, and those that held it all already
  if (scans.length) {
    try {
      const { recognizePages } = await import("./ocr.js");
      const found = await recognizePages(pdf, scans, done =>
        hints.onProgress?.(`recognizing text on scanned pages, ${done} of ${scans.length} done`));
      for (const [n, { lines, height }] of found) {
        if (!lines.length) continue;
        const page = pages[n - 1], real = page.lines;
        // Text that the page really contains is exact, so it wins over what was recognized in the same place.
        const covered = l => real.some(r => Math.abs(r.y - l.y) < Math.max(r.h, l.h) * 0.7
          && Math.min(r.right, l.right) - Math.max(r.x, l.x) > 0.5 * Math.min(r.right - r.x, l.right - l.x));
        const extra = lines.filter(l => !covered(l));
        if (!extra.length) { whole.push(n); continue; }
        page.lines = real.length ? [...real, ...extra].sort((a, b) => b.y - a.y) : extra;
        if (!real.length) page.top = page.height = height;
        read.push(n);
      }
    } catch (e) { console.error(e); failed = true; }
  }
  await pdf.loadingTask.destroy();
  const unread = scans.filter(n => !read.includes(n) && !whole.includes(n));
  if (!pages.some(p => p.lines.length)) {
    throw new ReadError(failed
      ? "This PDF is a scan, and text recognition could not be started in this browser. Try an up-to-date Chrome, Edge, Firefox or Safari."
      : "This PDF is a scan or has no text, and no text could be recognized in it.");
  }
  read.sort((x, y) => x - y);
  const many = ns => ns.length > 1;
  if (read.length) warnings.push(`Page${many(read) ? "s" : ""} ${listPages(read)} ${many(read) ? "are scans" : "is a scan"}, read with text recognition (OCR, English). It can misread characters, so check differences there against the page itself.`);
  if (unread.length) warnings.push(`Page${many(unread) ? "s" : ""} ${listPages(unread)} ha${many(unread) ? "ve" : "s"} ${failed ? "scanned text that could not be recognized" : "no text that could be recognized (blank, or only a picture)"}, so it may not have been compared.`);
  if (fields && Object.keys(fields).length) warnings.push("Has form fields. What is filled in there was not compared.");

  const margin = takeMargins(pages, total, hints.marginTexts || []);
  const blocks = pullNotes(toParagraphs(pages), hints.notes || []);
  return { blocks: [...blocks, ...margin], warnings, type: "pdf", pages: total, scanned: read.length > 0 };
}

// Adds up the area that pictures cover, following the page's drawing commands.
export async function isMostlyImage(lib, page) {
  const { fnArray, argsArray } = await page.getOperatorList();
  const O = lib.OPS, images = [O.paintImageXObject, O.paintInlineImageXObject, O.paintImageMaskXObject];
  const [x0, y0, x1, y1] = page.view, stack = [];
  let scale = 1, covered = 0; // scale: how much the current transformation enlarges areas
  const enlarge = m => { if (m) scale *= Math.abs(m[0] * m[3] - m[1] * m[2]); };
  fnArray.forEach((fn, i) => {
    const args = argsArray[i];
    if (fn === O.save) stack.push(scale);
    else if (fn === O.restore) scale = stack.pop() ?? 1;
    else if (fn === O.transform) enlarge(args);
    else if (fn === O.paintFormXObjectBegin) { stack.push(scale); enlarge(args?.[0]); }
    else if (fn === O.paintFormXObjectEnd) scale = stack.pop() ?? 1;
    else if (images.includes(fn)) covered += scale;
  });
  return covered > 0.4 * (x1 - x0) * (y1 - y0);
}

export function listPages(ns) {
  const out = [];
  for (const n of ns) { const l = out[out.length - 1]; if (l && l[1] === n - 1) l[1] = n; else out.push([n, n]); }
  return out.map(([a, b]) => a === b ? a : `${a}–${b}`).join(", ");
}

// Fonts that have the same measurements and stand in for each other, and names as PDFs spell them.
const FONT_NAMES = {
  carlito: "Calibri", caladea: "Cambria", liberationserif: "Times New Roman", timesnewroman: "Times New Roman", timesnewromanps: "Times New Roman",
  times: "Times New Roman", liberationsans: "Arial", arial: "Arial", helvetica: "Arial", liberationmono: "Courier New", couriernew: "Courier New",
  couriernewps: "Courier New", courier: "Courier New",
};

// Returns what each font of the page says about the text: its name, and whether it is bold or italic.
async function readFonts(page, items) {
  const looks = new Map();
  if (!items.length) return looks;
  await page.getOperatorList(); // this is what makes the fonts available
  for (const id of new Set(items.map(i => i.fontName).filter(Boolean))) {
    if (!page.commonObjs.has(id)) continue;
    const f = page.commonObjs.get(id), full = (f.name || "").replace(/^[A-Z]{6}\+/, "");
    if (!full) continue;
    const [family, style = ""] = full.split(/[-,]/);
    const bare = family.replace(/(?:MT|PSMT)$/, "").replace(/(?:Bold|Italic|Oblique|Regular)+$/, "");
    looks.set(id, {
      font: FONT_NAMES[bare.toLowerCase().replace(/\s/g, "")] || bare.replace(/([a-z])([A-Z])/g, "$1 $2"),
      b: !!(f.bold || f.black) || /bold|black|heavy/i.test(style + family), i: !!f.italic || /italic|oblique/i.test(style + family),
    });
  }
  return looks;
}

function toLines(items, looks = new Map()) {
  const lines = [];
  let cur = null;
  for (const it of items) {
    if (it.str === undefined) continue;
    const str = cleanPdfText(it.str);
    if (!str) continue;
    const [a, b, c, d, x, y] = it.transform;
    const h = Math.hypot(c, d) || it.height || 1, turned = Math.abs(b) > Math.abs(a) * 0.1;
    const w = it.width;
    if (!str.trim()) { if (cur && !cur.turned && Math.abs(y - cur.y) < cur.h * 0.5) cur.space = true; continue; }
    const size = Math.round(h * 2) / 2;
    const look = (small) => formatCode({ ...looks.get(it.fontName), size: small ? undefined : size });
    const raised = cur && h < cur.h * 0.8 && y > cur.y;
    const lowered = cur && cur.h < h * 0.8 && cur.y > y && cur.items === 1; // the line began with a raised number
    const same = cur && !turned && !cur.turned
      && Math.abs(y - cur.y) < 0.5 * Math.max(h, cur.h) && x > cur.right - Math.max(h, cur.h);
    if (same) {
      const gap = x - cur.right, big = Math.max(h, cur.h);
      let sep = "";
      if (gap > big * 2) sep = "\t";
      else if (cur.space || gap > big * 0.18) sep = " ";
      if ((raised && /^\d/.test(str) || lowered) && !sep) sep = SUPER_GAP;
      if (/\s$/.test(cur.text) || /^\s/.test(str)) sep = sep === "\t" ? "\t" : "";
      cur.text += sep + str;
      cur.fmt += look(h < cur.h * 0.8).repeat(sep.length + str.length);
      cur.right = Math.max(cur.right, x + w);
      if (h > cur.h) { cur.h = h; cur.y = y; }
      cur.items++;
    } else {
      cur = { text: str, fmt: look(false).repeat(str.length), x, y, h, right: x + w, turned, items: 1 };
      lines.push(cur);
    }
    cur.space = false;
  }
  for (const l of lines) {
    const lead = l.text.length - l.text.trimStart().length;
    l.text = l.text.trim(); l.fmt = l.fmt.slice(lead, lead + l.text.length);
  }
  return lines.filter(l => l.text);
}

// Running headers, footers and page numbers would otherwise interrupt the text at every page.
// Removes them from the pages and returns each distinct one once.
function takeMargins(pages, total, known) {
  const mask = s => s.replace(/\d+/g, "0").replace(/#/g, "0").replace(/\s+/g, "").toLowerCase();
  const knownMasks = new Set(known.map(mask));
  const groups = new Map();
  for (const p of pages) for (const l of p.lines) {
    const fromTop = (p.top - l.y) / p.height;
    const zone = fromTop < 0.12 ? "top" : fromTop > 0.88 ? "bottom" : null;
    if (!zone) continue;
    const key = zone + mask(l.text);
    if (!groups.has(key)) groups.set(key, { zone, key: mask(l.text), hits: [] });
    groups.get(key).hits.push({ p, l });
  }
  const out = { top: [], bottom: [] };
  for (const { zone, key, hits } of groups.values()) {
    const isKnown = hits[0].l.text.split("\t").every(part => knownMasks.has(mask(part))) || knownMasks.has(key);
    // A number that goes up with the page is a page number, shown as #. Any other number, even one
    // page number out of step with the rest, is left as it is.
    const numbers = hits.map(h => h.l.text.match(/\d+/g)?.map(Number) || []);
    const offsets = numbers[0].map((_, i) => {
      if (hits.length === 1) return isKnown ? 0 : null;
      const count = new Map();
      hits.forEach((h, k) => { const o = numbers[k][i] - h.p.n; count.set(o, (count.get(o) || 0) + 1); });
      const [offset, n] = [...count].sort((x, y) => y[1] - x[1])[0];
      return n > 1 && n > hits.length / 2 ? offset : null;
    });
    const byText = new Map();
    for (const h of hits) {
      let i = 0, before = false;
      const text = h.l.text.replace(/\d+/g, d => {
        const isPage = offsets[i] !== null && +d - h.p.n === offsets[i], isTotal = before && +d === total;
        i++; before = isPage;
        return isPage || isTotal ? "#" : d;
      });
      if (!byText.has(text)) byText.set(text, []);
      byText.get(text).push(h);
    }
    // The wording must really repeat: "Section 8" and "Section 10" at the top of two pages are headings.
    for (const [text, same] of byText) {
      const onPages = new Set(same.map(h => h.p.n)).size;
      if (!isKnown && !(onPages >= 2 && onPages >= Math.min(3, total * 0.4))) continue;
      if (same.every(h => h.p.lines.length === 1)) continue; // the only text on its pages is not a header
      out[zone].push({ text, sec: "margin", fmt: text === same[0].l.text ? same[0].l.fmt : undefined, pages: [[0, same[0].p.n]] });
      for (const { p, l } of same) p.lines.splice(p.lines.indexOf(l), 1);
    }
  }
  return [...out.top, ...out.bottom];
}

// Word keeps footnotes apart from the text; a PDF prints them at the foot of the page.
// Finds the PDF paragraphs that correspond to the Word file's notes so like is compared with like.
function pullNotes(blocks, notes) {
  const words = s => new Set(s.toLowerCase().match(/[\p{L}\p{N}]+/gu) || []);
  const pulled = [];
  for (const note of notes) {
    const w = words(note);
    let best = null, score = 0.6;
    for (const b of blocks) {
      const v = words(b.text);
      let both = 0;
      for (const x of v) if (w.has(x)) both++;
      const s = 2 * both / (v.size + w.size);
      if (s >= score) { best = b; score = s; }
    }
    if (!best) continue;
    blocks = blocks.filter(b => b !== best);
    pulled.push({ ...best, sec: "notes" });
  }
  return [...blocks, ...pulled];
}

// Two lines that share neither their left edge, middle nor right edge are not set in one paragraph.
const elsewhere = (p, l) => Math.abs(p.x - l.x) > 4 * l.h && Math.abs(p.right - l.right) > l.h
  && Math.abs(p.x + p.right - l.x - l.right) > 2 * l.h;

function toParagraphs(pages) {
  const blocks = [];
  let block = null, prev = null;
  const median = a => a.length ? a.sort((x, y) => x - y)[a.length >> 1] : 0;
  const ends = s => /[.!?:;]["”’)\]]*$/.test(s);
  const spacing = median(pages.flatMap(p => p.lines.slice(1).map((l, i) => {
    const q = p.lines[i];
    return Math.abs(q.h - l.h) < 0.5 && q.y > l.y ? (q.y - l.y) / l.h : 0;
  }).filter(r => r > 0.8 && r < 3))) || 1.2;

  for (const p of pages) p.lines.forEach((l, i) => {
    const firstOnPage = i === 0;
    let starts = !block;
    if (block) {
      const sizeChanged = Math.abs(prev.h - l.h) > 0.08 * Math.max(prev.h, l.h);
      const table = prev.text.includes("\t") || l.text.includes("\t");
      if (sizeChanged || table || l.turned || !l.scan !== !prev.scan || elsewhere(prev, l) || LIST_START.test(l.text + " ")) starts = true;
      else if (firstOnPage || l.y >= prev.y - 1) starts = ends(prev.text) || !/^[\p{Ll}\d(]/u.test(l.text);
      else {
        // Would the first word of this line have fitted on the previous one? Then a new paragraph was meant.
        const near = p.lines.filter(q => Math.abs(q.x - prev.x) < 3 * l.h && Math.abs(q.h - prev.h) < 1);
        const margin = Math.max(...near.map(q => q.right));
        const word = l.text.split(/\s/)[0].length / l.text.length * (l.right - l.x);
        starts = (prev.y - l.y) / l.h > spacing * 1.3 || margin - prev.right > word + l.h * 0.6;
      }
    }
    if (starts) {
      block = { text: l.text, sec: "body", pages: [[0, p.n]], h: l.h, scan: l.scan, fmt: l.fmt, lines: [] };
      blocks.push(block);
    } else {
      const last = block.text[block.text.length - 1];
      if (firstOnPage || block.pages[block.pages.length - 1][1] !== p.n) block.pages.push([block.text.length + 1, p.n]);
      if (/[\p{L}\p{N}][-‐]$/u.test(block.text) && /^[\p{L}\p{N}]/u.test(l.text)) {
        block.text = block.text.slice(0, -1) + "-\uE000" + l.text;
        if (block.fmt) block.fmt += block.fmt.at(-1) + l.fmt;
      } else {
        const sep = CJK.test(last) && CJK.test(l.text[0]) ? "" : " ";
        block.text += sep + l.text;
        if (block.fmt) block.fmt += l.fmt ? NO_FORMAT.repeat(sep.length) + l.fmt : NO_FORMAT.repeat(sep.length + l.text.length);
      }
    }
    block.lines.push({ x: l.x, right: l.right, middle: p.middle, odd: l.turned || l.text.includes("\t") });
    prev = l;
  });

  inferAlignment(blocks);
  const bodySize = median(blocks.flatMap(b => Array(Math.ceil(b.text.length / 40)).fill(b.h)));
  for (const b of blocks) {
    const m = b.text.match(BULLET) || b.text.match(/^o\s+(?=\S)/);
    if (m && m[0].length < b.text.length) {
      b.text = b.text.slice(m[0].length); b.fmt = b.fmt?.slice(m[0].length); b.bullet = true;
      b.pages.forEach(q => { q[0] = Math.max(0, q[0] - m[0].length); });
    }
    b.heading = b.h > bodySize * 1.15 && b.text.length < 200;
    delete b.h;
  }
  return blocks;
}

// A PDF doesn't store alignment, so it is worked out from where the lines begin and end.
// Where that isn't clear, nothing is recorded and nothing is reported.
function inferAlignment(blocks) {
  const lines = blocks.filter(b => !b.scan).flatMap(b => b.lines).filter(l => !l.odd);
  const at = (values, share) => values.sort((x, y) => x - y)[Math.floor((values.length - 1) * share)];
  const left = at(lines.map(l => l.x), 0.02);
  // The right margin shows only where enough lines reach it. Otherwise it is taken to equal the left one.
  let right = at(lines.map(l => l.right), 0.98);
  if (lines.length && lines.filter(l => right - l.right < 3).length < 5) right = Math.max(right, 2 * lines[0].middle - left);
  const width = right - left;
  for (const b of blocks) {
    const ls = b.lines;
    delete b.lines;
    if (b.scan || !(width > 0) || ls.some(l => l.odd)) continue;
    const inner = ls.slice(0, -1), edge = Math.max(...ls.map(l => l.right));
    const even = Math.max(...ls.map(l => l.x)) - Math.min(...ls.slice(1).map(l => l.x), ls[0].x) < 2;
    const centered = l => Math.min(Math.abs((l.x + l.right) / 2 - (left + right) / 2), Math.abs((l.x + l.right) / 2 - l.middle)) < 3;
    let align;
    if (ls.every(l => centered(l)) && ls.some(l => l.x - left > width * 0.04) && !(ls.length > 1 && even)) align = ["center"];
    else if (ls.every(l => right - l.right < 2) && (ls.length > 1 ? !even : ls[0].x - left > width * 0.55)) align = ["right"];
    else if (ls.length === 1) align = ls[0].x - left < 2 && right - ls[0].right > width * 0.1 ? ["left", "justify"] : undefined;
    else if (inner.every(l => edge - l.right < 1.5)) {
      // Two lines can end at the same place by chance, unless that place is the margin.
      align = inner.length > 3 || inner.length > 1 && right - edge < 1.5 ? ["justify"] : ["left", "justify"];
    }
    else if (inner.length > 1 || edge - inner[0].right > 4) align = ["left"];
    if (align) b.layout = { align };
  }
}
