import { extract, ReadError } from "./extract.js";
import { compareDocuments } from "./compare.js";
import { formatProps } from "./formats.js";
import { buildReport } from "./report.js";
import { sampleA, sampleB } from "./sample.js";

const $ = id => document.getElementById(id);
const esc = s => s.replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
const plural = (n, word) => `${n.toLocaleString()} ${word}${n === 1 ? "" : "s"}`;
const nextFrame = () => new Promise(r => setTimeout(r, 30));

const CATEGORIES = {
  wording: "Wording", number: "Numbers", punctuation: "Punctuation", capitals: "Capital letters",
  spacing: "Spacing and paragraphs", formatting: "Bold, italic, underline", font: "Font, size, color", layout: "Alignment and layout", moved: "Moved text",
};
const OPTIONS = [
  ["ignoreCase", "Capital letters"], ["ignorePunctuation", "Punctuation"],
  ["ignoreQuotes", "Quote and dash style (“ ” – vs \" \" -)"],
  ["ignoreSpacing", "Spacing and paragraph breaks"], ["ignoreFormatting", "Bold, italic, underline"],
  ["ignoreFont", "Font, size and color"], ["ignoreLayout", "Alignment, indents and line spacing"],
];

const files = { A: null, B: null };
let docs = null;      // what was read from the two files
let result = null;    // what compareDocuments returned
let shown = [];       // items that pass the filter, in reading order
let current = -1;     // index into shown
let checked = new Set(), storeKey = "";

// ---------- Choosing files ----------

function setFile(side, file) {
  files[side] = file;
  $("slot" + side).classList.toggle("has", !!file);
  $("name" + side).textContent = file ? file.name : "Choose a file or drop it here";
  $("err" + side).textContent = "";
  $("compare").disabled = !(files.A && files.B);
  $("swap").disabled = !(files.A || files.B);
}
for (const side of ["A", "B"]) {
  const slot = $("slot" + side), input = $("file" + side);
  input.addEventListener("change", () => { if (input.files[0]) setFile(side, input.files[0]); input.value = ""; });
  slot.addEventListener("dragover", e => { e.preventDefault(); slot.classList.add("over"); });
  slot.addEventListener("dragleave", () => slot.classList.remove("over"));
  slot.addEventListener("drop", e => {
    e.preventDefault(); slot.classList.remove("over");
    const f = [...e.dataTransfer.files];
    if (f.length > 1) { setFile("A", f[0]); setFile("B", f[1]); } else if (f[0]) setFile(side, f[0]);
  });
}
// A file dropped beside the two areas must not make the browser leave the page.
for (const type of ["dragover", "drop"]) addEventListener(type, e => e.preventDefault());

$("swap").addEventListener("click", () => { const { A, B } = files; setFile("A", B); setFile("B", A); });
$("sample").addEventListener("click", () => {
  setFile("A", new File([sampleA], "Lease, first draft.txt"));
  setFile("B", new File([sampleB], "Lease, second draft.txt"));
  start();
});
$("compare").addEventListener("click", start);

async function start() {
  const status = t => { $("status").textContent = t; };
  const busy = on => { for (const id of ["compare", "swap", "sample", "fileA", "fileB"]) $(id).disabled = on; };
  busy(true);
  $("errA").textContent = $("errB").textContent = "";
  const read = { A: null, B: null };
  // A Word file is read first: it tells the PDF reader which lines are headers and notes.
  const order = /\.pdf$/i.test(files.A.name) ? ["B", "A"] : ["A", "B"];
  for (const side of order) {
    const name = files[side].name, other = read[side === "A" ? "B" : "A"];
    status(`Reading ${name}…`);
    try {
      const text = sec => other?.type === "word" ? other.blocks.filter(b => b.sec === sec).map(b => b.text) : [];
      read[side] = await extract(files[side], {
        marginTexts: text("margin"), notes: text("notes"),
        onProgress: p => status(`Reading ${name}: ${p}`),
      });
    } catch (e) {
      if (!(e instanceof ReadError)) console.error(e);
      $("err" + side).textContent = e instanceof ReadError ? e.message : "This file could not be read. It may be damaged. Try saving it again, or as a different type.";
    }
  }
  busy(false);
  status("");
  if (!read.A || !read.B) return;
  docs = { A: { ...read.A, name: files.A.name }, B: { ...read.B, name: files.B.name } };

  const bothWord = docs.A.type === "word" && docs.B.type === "word", pdf = docs.A.type === "pdf" || docs.B.type === "pdf";
  const plain = [docs.A, docs.B].some(d => !d.blocks.some(b => b.fmt)), looks = !plain;
  const scanned = docs.A.scanned || docs.B.scanned;
  $("opts").innerHTML = OPTIONS.filter(([id]) => looks || !["ignoreFormatting", "ignoreFont", "ignoreLayout"].includes(id))
    .map(([id, label]) => `<label><input type="checkbox" id="${id}"${id === "ignoreSpacing" && pdf || id === "ignoreQuotes" && scanned ? " checked" : ""}> ${esc(label)}</label>`).join("");
  const notes = ["A", "B"].flatMap(s => docs[s].warnings.map(w => `${docs[s].name}: ${w}`));
  if (pdf) notes.push("A PDF stores lines, not paragraphs, so spacing and paragraph breaks are ignored. You can turn that off under Ignore.");
  if (scanned) notes.push("Quote and dash styles are ignored, because text recognition often confuses them.");
  if (plain) notes.push("Formatting and alignment were not compared, because a text file or a scan does not contain them.");
  else if (!bothWord) notes.push("A PDF tells less than a Word file about how text looks. Fonts, sizes, bold, italic and alignment were compared; underline, color, indents and line spacing were not.");
  docs.notes = notes;
  $("notes").innerHTML = notes.map(n => `<p>${esc(n)}</p>`).join("");
  $("headA").textContent = docs.A.name; $("headB").textContent = docs.B.name;

  storeKey = "compare:" + hash(JSON.stringify([docs.A.blocks, docs.B.blocks].map(d => d.map(b => b.text))));
  try { checked = new Set(JSON.parse(localStorage.getItem(storeKey)) || []); } catch { checked = new Set(); }

  status("Comparing…");
  await nextFrame();
  $("filter").value = "";
  compare();
  status("");
  $("start").hidden = true; $("result").hidden = false;
  scrollTo(0, 0);
  if (shown.length) go(0);
}

function hash(s) { let h = 5381; for (let i = 0; i < s.length; i++) h = (h * 33 ^ s.charCodeAt(i)) >>> 0; return h.toString(36) + s.length.toString(36); }

// ---------- Showing the comparison ----------

function compare() {
  const options = Object.fromEntries(OPTIONS.map(([id]) => [id, !!$(id)?.checked]));
  result = compareDocuments(docs.A.blocks, docs.B.blocks, options);
  // Named by content, so ticks survive a changed option or a second visit.
  const times = new Map();
  for (const it of result.items) {
    const k = hash([it.cat, it.ta, it.tb, it.note].join("|")), n = times.get(k) || 0;
    times.set(k, n + 1);
    it.key = k + "." + n;
  }
  const n = {};
  for (const it of result.items) if (!isMoveTarget(it)) n[it.cat] = (n[it.cat] || 0) + 1;
  const was = $("filter").value;
  $("filter").innerHTML = `<option value="">All types</option>` + Object.keys(CATEGORIES).filter(c => n[c]).map(c => `<option value="${c}">${CATEGORIES[c]} (${n[c]})</option>`).join("")
    + `<option value="open">Not checked yet</option>`;
  $("filter").value = was;
  if ($("filter").selectedIndex < 0) $("filter").value = "";
  drawRows();
  drawList();
}

// A move is one difference in the list, although it is marked in two places.
const isMoveTarget = it => it.partner !== undefined && it.partner < it.id;

function drawRows() {
  const marks = { a: new Map(), b: new Map() };
  const add = (side, block, m) => { if (!marks[side].has(block)) marks[side].set(block, []); marks[side].get(block).push(m); };
  for (const it of result.items) for (const [side, ranges, caret] of [["a", it.ra, it.ca], ["b", it.rb, it.cb]]) {
    for (const r of ranges) {
      add(side, r.b, { s: r.s, e: r.e, it });
      if (r.focus && r.focus[0] < r.focus[1]) add(side, r.b, { s: r.focus[0], e: r.focus[1], focus: true });
    }
    if (caret) add(side, caret.b, { s: caret.o, e: caret.o, it, caret: caret.text || "‸" });
  }
  const tags = { a: new Map(), b: new Map() }; // paragraphs whose layout changed
  for (const it of result.items) if (it.cat === "layout") for (const [side, list, value] of [["a", it.pa, it.ta], ["b", it.pb, it.tb]]) {
    for (const n of list) tags[side].set(n, (tags[side].get(n) || "") + `<span class="d tag layout" data-d="${it.id}">${esc(it.note)}: ${esc(value)}</span>`);
  }
  const changed = new Set(result.items.flatMap(i => i.rows));
  const lastPage = { a: null, b: null };
  const titles = { margin: "Headers and footers", notes: "Footnotes and endnotes" };
  let sec = "body", html = "";
  result.rows.forEach((r, n) => {
    if (r.sec !== sec) { sec = r.sec; html += `<h2 class="sec">${titles[sec]}</h2>`; }
    const side = (s, from, to) => {
      let h = "";
      for (let i = from; i < to; i++) {
        const block = result[s][i], page = block.sec === "body" && block.pages?.[0][1];
        if (page && page !== lastPage[s]) { h += `<span class="pg">Page ${page}</span>`; lastPage[s] = page; }
        if (tags[s].has(i)) h += `<div class="tags">${tags[s].get(i)}</div>`;
        const align = block.layout?.align.length === 1 ? block.layout.align[0] : "";
        h += `<p class="${block.heading ? "h" : ""}${block.bullet ? " li" : ""}${align === "center" || align === "right" ? " " + align : ""}">${paint(block, marks[s].get(i))}</p>`;
      }
      return `<div class="${s}">${h}</div>`;
    };
    html += `<div class="row${changed.has(n) ? " changed" : ""}">${side("a", r.a0, r.a1)}${side("b", r.b0, r.b1)}</div>`;
  });
  $("rows").innerHTML = (result.items.length ? "" : `<p class="same">No differences were found in the text that was compared.</p>`) + html;
}

const isLook = it => it.cat === "formatting" || it.cat === "font";
const idsOf = el => el.dataset.d.split(" ");

function paint(block, marks = []) {
  const { text, fmt } = block, cuts = new Set([0, text.length]);
  for (const m of marks) { cuts.add(m.s); cuts.add(m.e); }
  if (fmt) for (let i = 1; i < fmt.length; i++) if (fmt[i] !== fmt[i - 1]) cuts.add(i);
  const at = [...cuts].sort((x, y) => x - y);
  let html = "";
  at.forEach((s, k) => {
    for (const m of marks) if (m.caret && m.s === s) html += `<span class="d caret ${m.it.cat}" data-d="${m.it.id}">${m.caret}</span>`;
    const e = at[k + 1];
    if (e === undefined) return;
    const over = marks.filter(m => !m.caret && m.s <= s && m.e >= e);
    // Words can be changed and look different too. The change in the text decides the color.
    const its = over.filter(m => m.it).map(m => m.it).sort((x, y) => isLook(x) - isLook(y));
    const f = fmt ? formatProps(fmt[s]) : {};
    const style = [f.b && "b1", f.i && "i1", f.u && "u1", f.s && "s1"].filter(Boolean).join(" ");
    let t = esc(text.slice(s, e));
    if (style) t = `<i class="${style}">${t}</i>`;
    if (its.length) t = `<span class="d ${its[0].cat}${over.some(m => m.focus) ? " focus" : ""}" data-d="${its.map(i => i.id).join(" ")}">${t}</span>`;
    html += t;
  });
  return html;
}

const typeOf = it => {
  if (it.note) return it.note;
  if (it.cat === "moved") return "Moved";
  const kind = { added: "Added", deleted: "Deleted", changed: "Changed" }[it.kind];
  const what = { number: "number", punctuation: "punctuation", capitals: "capital letters" }[it.cat];
  return what ? `${kind} ${what}` : kind;
};
function placeOf(side, it) {
  const p = side === "a" ? it.pa : it.pb;
  const r = p ? { b: p[0], s: 0 } : side === "a" ? it.ra[0] || (it.ca && { b: it.ca.b, s: it.ca.o }) : it.rb[0] || (it.cb && { b: it.cb.b, s: it.cb.o });
  if (!r) return "";
  const block = result[side][r.b];
  if (block.sec === "margin") return "header or footer";
  if (block.sec === "notes") return "notes";
  if (block.pages) return "page " + block.pages.filter(p => p[0] <= r.s).pop()[1];
  return "paragraph " + (r.b + 1);
}
const isScan = it => it.ra.some(r => result.a[r.b].scan) || it.rb.some(r => result.b[r.b].scan);
function whereOf(it) {
  let a = placeOf("a", it), b = placeOf("b", it);
  if (it.partner !== undefined) { const p = result.items[it.partner]; a ||= placeOf("a", p); b ||= placeOf("b", p); }
  const text = !a || !b || a === b ? a || b : `${a} → ${b}`;
  return text[0].toUpperCase() + text.slice(1) + (isScan(it) ? " (scan)" : "") + (it.count > 1 ? `, and ${plural(it.count - 1, "more paragraph")}` : "");
}

function drawList() {
  const filter = $("filter").value;
  shown = result.items.filter(it => !isMoveTarget(it) && (!filter || (filter === "open" ? !checked.has(it.key) : it.cat === filter)));
  const short = s => s.length > 160 ? s.slice(0, 150) + "…" : s;
  $("list").innerHTML = shown.map(it => `<li data-d="${it.id}"><button><small>${esc(typeOf(it))} · ${esc(whereOf(it))}</small>${isLook(it) ? `<span>${esc(short(it.ta))}</span>` : it.ta ? `<del>${esc(short(it.ta))}</del>` : ""}${it.tb && !isLook(it) ? `<ins>${esc(short(it.tb))}</ins>` : ""}</button><label title="Checked"><input type="checkbox" aria-label="Checked"></label></li>`).join("");
  const visible = new Set(shown.flatMap(i => [i.id, i.partner]).map(String));
  for (const el of $("rows").querySelectorAll(".d")) el.classList.toggle("off", !idsOf(el).some(d => visible.has(d)));
  current = -1;
  drawChecks();
}

function drawChecks() {
  const all = result.items.filter(it => !isMoveTarget(it));
  const done = new Set(all.filter(it => checked.has(it.key)).flatMap(it => [it.id, it.partner]).map(String));
  for (const li of $("list").children) {
    li.classList.toggle("done", done.has(li.dataset.d));
    li.querySelector("input").checked = done.has(li.dataset.d);
  }
  for (const el of $("rows").querySelectorAll(".d")) el.classList.toggle("done", idsOf(el).every(d => done.has(d)));
  const ticked = all.filter(it => checked.has(it.key)).length;
  $("count").textContent = plural(all.length, "difference") + (ticked ? `, ${ticked} checked` : "");
  drawPosition();
}
function drawPosition() {
  const it = shown[current];
  $("pos").textContent = shown.length ? `${current + 1 || "–"} of ${shown.length}` : "None";
  $("prev").disabled = $("next").disabled = !shown.length;
  $("check").disabled = !it;
  $("check").textContent = it && checked.has(it.key) ? "Undo checked" : "Mark checked";
}

function go(i, scroll = true) {
  if (!shown.length) return;
  current = (i + shown.length) % shown.length;
  const it = shown[current];
  for (const el of document.querySelectorAll(".cur")) el.classList.remove("cur");
  const spots = [...$("rows").querySelectorAll(`[data-d~="${it.id}"]${it.partner !== undefined ? `, [data-d~="${it.partner}"]` : ""}`)];
  spots.forEach(el => el.classList.add("cur"));
  const li = $("list").children[current];
  li.classList.add("cur");
  li.scrollIntoView({ block: "nearest" });
  if (scroll) spots[0]?.scrollIntoView({ block: "center" });
  drawPosition();
}

function toggle(it) {
  if (!checked.delete(it.key)) checked.add(it.key);
  try { localStorage.setItem(storeKey, JSON.stringify([...checked])); } catch { /* ticks then last until the page is closed */ }
  drawChecks();
}
function checkCurrent() {
  const it = shown[current];
  if (!it) return;
  toggle(it);
  if (checked.has(it.key) && current < shown.length - 1) go(current + 1);
}

$("prev").addEventListener("click", () => go(current < 0 ? -1 : current - 1));
$("next").addEventListener("click", () => go(current + 1));
$("check").addEventListener("click", checkCurrent);
$("filter").addEventListener("change", () => { drawList(); go(0); });
$("only").addEventListener("change", e => { $("rows").classList.toggle("only", e.target.checked); go(Math.max(0, current)); });
$("opts").addEventListener("change", () => { compare(); go(0, false); });
$("list").addEventListener("click", e => {
  const li = e.target.closest("li");
  if (!li) return;
  const i = [...$("list").children].indexOf(li);
  if (e.target.matches("input")) toggle(shown[i]);
  else if (e.target.closest("button")) { listing(false); go(i); }
});
$("rows").addEventListener("click", e => {
  const el = e.target.closest(".d:not(.off)");
  if (el && !String(getSelection())) {
    // Clicking the same words again goes on to the next thing that changed there.
    const here = shown.flatMap((it, i) => idsOf(el).some(d => +d === it.id || +d === it.partner) ? [i] : []);
    go(here[(here.indexOf(current) + 1) % here.length], false);
  }
});
function listing(on) {
  $("result").style.setProperty("--bar", document.querySelector(".bar").getBoundingClientRect().bottom + "px");
  $("result").classList.toggle("listing", on);
  $("showlist").setAttribute("aria-expanded", on);
}
$("showlist").addEventListener("click", () => listing(!$("result").classList.contains("listing")));
addEventListener("click", e => { if (!$("optbox").contains(e.target)) $("optbox").open = false; });
addEventListener("keydown", e => {
  if (e.key === "Escape") { listing(false); $("optbox").open = false; }
  if ($("result").hidden || e.ctrlKey || e.metaKey || e.altKey || e.target.matches("select")) return;
  const k = e.key.toLowerCase();
  if (k === "j") go(current + 1); else if (k === "k") go(current < 0 ? -1 : current - 1); else if (k === "c") checkCurrent();
});
$("again").addEventListener("click", () => {
  listing(false);
  $("result").hidden = true; $("start").hidden = false;
  setFile("A", null); setFile("B", null);
  docs = result = null; $("rows").innerHTML = $("list").innerHTML = "";
});

// ---------- Report ----------

// On claude.ai a page may not start a download itself; the host offers a way to save instead.
let save = async (name, blob) => {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
};
if (window.claude?.use) {
  $("report").hidden = true;
  window.claude.use("downloads").then(d => {
    if (!d) return;
    save = (filename, data) => d.save({ filename, data });
    $("report").hidden = false;
  });
}
$("report").addEventListener("click", async () => {
  const filter = $("filter");
  const blob = await buildReport({
    nameA: docs.A.name, nameB: docs.B.name, date: new Date().toLocaleString(),
    notes: [...docs.notes,
      ...(filter.value ? [`Shows only: ${filter.selectedOptions[0].textContent}`] : []),
      ...OPTIONS.filter(([id]) => $(id)?.checked).map(([, label]) => `Ignored: ${label}`)],
    rows: shown.map((it, i) => ({
      no: i + 1, type: typeOf(it), where: whereOf(it), checked: checked.has(it.key),
      before: it.ta, after: it.tb || (it.partner !== undefined ? it.ta : ""),
    })),
  });
  try { await save("List of differences.docx", blob); }
  catch (e) { console.warn("The report was not saved", e); }
});
