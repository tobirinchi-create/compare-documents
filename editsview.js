import { ReadError } from "./extract.js";
import { findEdits } from "./edits.js";
import { buildReport } from "./report.js";
import { sampleMarked } from "./sample.js";
import { $, esc, plural, hash, acceptFiles, loadTicks, saveTicks, saveFile } from "./ui.js";

// The "Find edits in one document" tab: shows the document with its edits outlined, and the list.

const KINDS = {
  replace: "Replaced", insert: "Added", delete: "Deleted", move: "Moved", paragraph: "Paragraph break", textbox: "Text box", comment: "Comment", note: "Note",
  format: "Formatting", highlight: "Highlighted", underline: "Underlined", arrow: "Arrow or line", drawing: "Shape or drawing", stamp: "Stamp", bar: "Change bar, no edit found",
};
let file = null, found = null, shown = [], current = -1, checked = new Set(), storeKey = "", watcher = null;

// ---------- Choosing the file ----------

function setFile(f) {
  file = f;
  $("slotE").classList.toggle("has", !!f);
  $("nameE").textContent = f ? f.name : "Choose a file or drop it here";
  $("errE").textContent = "";
  $("eFind").disabled = !f;
}
acceptFiles($("slotE"), $("fileE"), f => setFile(f[0]));
$("eFind").addEventListener("click", start);
$("eSample").addEventListener("click", async () => { setFile(new File([await sampleMarked()], "Newsletter, marked up.docx")); start(); });

async function start() {
  const status = t => { $("eStatus").textContent = t; }, busy = on => { for (const id of ["eFind", "eSample", "fileE"]) $(id).disabled = on; };
  busy(true);
  $("errE").textContent = "";
  status(`Reading ${file.name}…`);
  try {
    found = await findEdits(file, p => status(`Reading ${file.name}: ${p}`));
  } catch (e) {
    if (!(e instanceof ReadError)) console.error(e);
    $("errE").textContent = e instanceof ReadError ? e.message : "This file could not be read. It may be damaged. Try saving it again, or as a different type.";
    return;
  } finally { busy(false); status(""); }

  storeKey = "edits:" + hash(file.name + JSON.stringify(found.edits.map(e => [e.kind, e.before, e.after, e.note, e.target])));
  checked = loadTicks(storeKey);
  const times = new Map();
  for (const e of found.edits) {
    const k = hash([e.kind, e.before, e.after, e.note, e.target, e.page].join("|")), n = times.get(k) || 0;
    times.set(k, n + 1); e.key = k + "." + n;
  }
  const count = {};
  for (const e of found.edits) count[e.kind] = (count[e.kind] || 0) + 1;
  $("eFilter").innerHTML = `<option value="">All types</option>` + Object.keys(KINDS).filter(k => count[k]).map(k => `<option value="${k}">${KINDS[k]} (${count[k]})</option>`).join("") + `<option value="open">Not checked yet</option>`;
  $("eNotes").innerHTML = found.warnings.map(w => `<p>${esc(w)}</p>`).join("");
  $("eHead").textContent = file.name;
  $("eStart").hidden = true; $("eResult").hidden = false;
  if (found.type === "word") drawText(); else drawPages();
  if (!found.edits.length) $("ePaper").insertAdjacentHTML("afterbegin", `<p class="same">No marked edits were found. ${found.type === "word" ? "The file has no tracked changes or comments." : "The PDF has no markups, and no redlines were recognized on its pages."}</p>`);
  drawList();
  scrollTo(0, 0);
  if (shown.length) go(0);
}

// ---------- The document ----------

function drawText() {
  const { blocks, edits } = found, spots = blocks.map(() => []);
  for (const e of edits) for (const s of e.spots) spots[s.b].push({ ...s, e: s.e, id: e.id, look: { ins: "ins", del: "del", from: "from", to: "to" }[s.type] || (e.kind === "paragraph" ? "caret" : e.kind) });
  const titles = { margin: "Headers and footers", notes: "Footnotes and endnotes" };
  let sec = "body", page = null, html = "";
  blocks.forEach((b, i) => {
    if (b.sec !== sec) { sec = b.sec; html += `<h2 class="sec">${titles[sec]}</h2>`; }
    const n = sec === "body" && b.pages?.[0][1];
    if (n && n !== page) { page = n; html += `<span class="pg">Page ${n}</span>`; }
    html += `<p class="${b.heading ? "h" : ""}${b.bullet ? " li" : ""}">${paint(b.text, spots[i])}</p>`;
  });
  $("ePaper").innerHTML = `<div class="text">${html}</div>`;
}

function paint(text, spots) {
  const cuts = [...new Set([0, text.length, ...spots.flatMap(s => [s.s, s.e])])].sort((a, b) => a - b);
  let html = "";
  cuts.forEach((s, k) => {
    for (const p of spots) if (p.s === p.e && p.s === s) html += `<span class="d k-${p.look === "caret" ? "ins" : p.look}" data-d="${p.id}">${p.look === "caret" ? "¶" : "‸"}</span>`;
    const e = cuts[k + 1];
    if (e === undefined) return;
    const over = spots.filter(p => p.s <= s && p.e >= e && p.s < p.e), t = esc(text.slice(s, e));
    html += over.length ? `<span class="d ${[...new Set(over.map(p => "k-" + p.look))].join(" ")}" data-d="${over.map(p => p.id).join(" ")}">${t}</span>` : t;
  });
  return html;
}

function drawPages() {
  const { sizes, edits, pdf } = found;
  $("ePaper").innerHTML = `<div class="sheets">${sizes.map(({ width, height }, i) => {
    const pct = (v, of) => (v / of * 100).toFixed(3) + "%";
    const boxes = edits.filter(e => e.page === i + 1).flatMap(e => e.boxes.map(b =>
      `<span class="d" data-d="${e.id}" style="left:${pct(b.x0 - 1.5, width)};top:${pct(b.y0 - 1, height)};width:${pct(b.x1 - b.x0 + 3, width)};height:${pct(b.y1 - b.y0 + 2, height)}"></span>`)).join("");
    return `<span class="pg">Page ${i + 1}</span><div class="sheet" data-page="${i + 1}" style="aspect-ratio:${width}/${height}">${boxes}</div>`;
  }).join("")}</div>`;
  // Only the pages near the screen are drawn, so that a long document does not fill the memory.
  watcher = new IntersectionObserver(entries => { for (const { target, isIntersecting } of entries) isIntersecting ? drawPage(pdf, target) : clearPage(target); }, { rootMargin: "1200px 0px" });
  for (const s of $("ePaper").querySelectorAll(".sheet")) watcher.observe(s);
}
async function drawPage(pdf, sheet) {
  if (sheet.querySelector("canvas")) return;
  const canvas = document.createElement("canvas");
  sheet.prepend(canvas);
  try {
    const page = await pdf.getPage(+sheet.dataset.page), one = page.getViewport({ scale: 1 });
    const viewport = page.getViewport({ scale: Math.min(sheet.clientWidth * Math.max(1.5, devicePixelRatio) / one.width, 4) });
    canvas.width = Math.round(viewport.width); canvas.height = Math.round(viewport.height);
    if (canvas.isConnected) await page.render({ canvas, viewport }).promise;
  } catch (e) { if (canvas.isConnected) console.error(e); }
}
function clearPage(sheet) {
  const canvas = sheet.querySelector("canvas");
  if (canvas) { canvas.width = canvas.height = 0; canvas.remove(); }
}

// ---------- The list ----------

const visible = s => s.replace(/^\s+$/, m => "␣".repeat(m.length));
const short = (s, n = 220) => s.length > n ? s.slice(0, n * 0.6) + " … " + s.slice(-n * 0.3) : s;
const dateOf = s => { const d = new Date(s); return s && !isNaN(d) ? d.toLocaleDateString(undefined, { day: "numeric", month: "short", year: "numeric" }) : ""; };
const titleOf = e => e.kind === "textbox" && e.aimed ? "Text box with arrow" : e.kind === "comment" && e.label ? `Comment ${e.label}` : KINDS[e.kind];
const byline = e => [e.author, dateOf(e.date)].filter(Boolean).join(", ");
const statusOf = e => e.done ? "Resolved" : e.status || "";
function whereOf(e) {
  if (e.page) return `Page ${e.page}`;
  const s = e.spots[0];
  if (!s) return "";
  const b = found.blocks[s.b];
  if (b.sec !== "body") return b.sec === "margin" ? "Header or footer" : "Notes";
  return b.pages ? `Page ${b.pages.filter(p => p[0] <= s.s).pop()[1]}` : `Paragraph ${s.b + 1}`;
}

function describe(e) {
  const pre = e.pre ? esc(e.pre.slice(-45)) : "", post = e.post ? esc(e.post.slice(0, 45)) : "";
  const del = e.before && e.kind !== "move" ? `<del>${esc(short(visible(e.before)))}</del>` : "", ins = e.after && e.kind !== "move" ? `<ins>${esc(short(visible(e.after)))}</ins>` : "";
  const gap = e.aimed && /^\S/.test(post) && !/^[,.;:!?)]/.test(e.after) ? " " : "";
  const said = [e.note, ...e.replies.map(r => `↳ ${[r.author, r.text].filter(Boolean).join(": ")}`)].filter(Boolean).join("\n");
  let html = "";
  if (e.kind === "move") html += `<span>${esc(short(e.before || e.after))}</span>`;
  else if (e.kind === "textbox" && !e.aimed) html += ins;
  else if (del || ins) html += `<span class="ctx">${pre}${del}${ins}${gap}${post}</span>`;
  else if (e.target) html += `<span class="ctx">${pre}<mark>${esc(short(e.target))}</mark>${post}</span>`;
  else if (e.kind === "paragraph") html += `<span class="ctx">${pre}<ins>¶</ins>${post}</span>`;
  if (e.near) html += `<span class="ctx">Beside: ${esc(short(e.near, 120))}</span>`;
  if (said) html += `<span class="said">${esc(said)}</span>`;
  return html;
}

function drawList() {
  const filter = $("eFilter").value;
  shown = found.edits.filter(e => !filter || (filter === "open" ? !checked.has(e.key) : e.kind === filter));
  $("eList").innerHTML = shown.map(e => `<li data-d="${e.id}"><button><small>${esc([titleOf(e), whereOf(e), byline(e), statusOf(e)].filter(Boolean).join(" · "))}</small>${describe(e)}</button><label title="Checked"><input type="checkbox" aria-label="Checked"></label></li>`).join("");
  const on = new Set(shown.map(e => String(e.id)));
  for (const el of marks()) el.classList.toggle("off", !idsOf(el).some(d => on.has(d)));
  current = -1;
  drawChecks();
}
const marks = () => $("ePaper").querySelectorAll(".d"), idsOf = el => el.dataset.d.split(" ");

function drawChecks() {
  const done = new Set(found.edits.filter(e => checked.has(e.key)).map(e => String(e.id)));
  for (const li of $("eList").children) { li.classList.toggle("done", done.has(li.dataset.d)); li.querySelector("input").checked = done.has(li.dataset.d); }
  for (const el of marks()) el.classList.toggle("done", idsOf(el).every(d => done.has(d)));
  $("eCount").textContent = plural(found.edits.length, "edit") + (done.size ? `, ${done.size} checked` : "");
  drawPosition();
}
function drawPosition() {
  const e = shown[current];
  $("ePos").textContent = shown.length ? `${current + 1 || "–"} of ${shown.length}` : "None";
  $("ePrev").disabled = $("eNext").disabled = !shown.length;
  $("eCheck").disabled = !e;
  $("eCheck").textContent = e && checked.has(e.key) ? "Undo checked" : "Mark checked";
}

function go(i, scroll = true) {
  if (!shown.length) return;
  current = (i + shown.length) % shown.length;
  for (const el of $("eResult").querySelectorAll(".cur")) el.classList.remove("cur");
  const spots = [...$("ePaper").querySelectorAll(`[data-d~="${shown[current].id}"]`)];
  spots.forEach(el => el.classList.add("cur"));
  const li = $("eList").children[current];
  li.classList.add("cur"); li.scrollIntoView({ block: "nearest" });
  if (scroll) spots[0]?.scrollIntoView({ block: "center" });
  drawPosition();
}
function toggle(e) {
  if (!checked.delete(e.key)) checked.add(e.key);
  saveTicks(storeKey, checked);
  drawChecks();
}
function checkCurrent() {
  const e = shown[current];
  if (!e) return;
  toggle(e);
  if (checked.has(e.key) && current < shown.length - 1) go(current + 1);
}
const back = () => go(current < 0 ? -1 : current - 1), on = () => go(current + 1);

$("ePrev").addEventListener("click", back);
$("eNext").addEventListener("click", on);
$("eCheck").addEventListener("click", checkCurrent);
$("eFilter").addEventListener("change", () => { drawList(); go(0); });
$("eList").addEventListener("click", ev => {
  const li = ev.target.closest("li");
  if (!li) return;
  const i = [...$("eList").children].indexOf(li);
  if (ev.target.matches("input")) toggle(shown[i]);
  else if (ev.target.closest("button")) { listing(false); go(i); }
});
$("ePaper").addEventListener("click", ev => {
  const el = ev.target.closest(".d:not(.off)");
  if (!el || String(getSelection())) return;
  // Clicking the same place again goes on to the next edit there.
  const here = shown.flatMap((e, i) => idsOf(el).includes(String(e.id)) ? [i] : []);
  go(here[(here.indexOf(current) + 1) % here.length], false);
});
function listing(open) {
  $("eResult").style.setProperty("--bar", $("eResult").querySelector(".bar").getBoundingClientRect().bottom + "px");
  $("eResult").classList.toggle("listing", open);
  $("eShowlist").setAttribute("aria-expanded", open);
}
$("eShowlist").addEventListener("click", () => listing(!$("eResult").classList.contains("listing")));
addEventListener("keydown", ev => {
  if (ev.key === "Escape") listing(false);
  if ($("eResult").hidden || $("editsTab").hidden || ev.ctrlKey || ev.metaKey || ev.altKey || ev.target.matches("select")) return;
  const k = ev.key.toLowerCase();
  if (k === "j") on(); else if (k === "k") back(); else if (k === "c") checkCurrent();
});
$("eAgain").addEventListener("click", () => {
  listing(false);
  watcher?.disconnect(); watcher = null;
  found.pdf?.loadingTask.destroy();
  $("eResult").hidden = true; $("eStart").hidden = false;
  $("ePaper").innerHTML = $("eList").innerHTML = "";
  found = null; shown = []; setFile(null);
});

$("eReport").addEventListener("click", async () => {
  const filter = $("eFilter");
  const blob = await buildReport({
    title: "List of edits", columns: ["No.", "Edit", "Where", "Text in the document", "New text or comment", "Checked"],
    lines: [`Document: ${file.name}`, new Date().toLocaleString(), ...found.warnings, ...(filter.value ? [`Shows only: ${filter.selectedOptions[0].textContent}`] : [])],
    rows: shown.map((e, i) => {
      const marked = e.before || e.target || "";
      return {
        no: i + 1, type: [titleOf(e), byline(e), statusOf(e)].filter(Boolean).join(" · "), where: whereOf(e), checked: checked.has(e.key),
        before: marked || (e.near ? `Beside: ${e.near}` : `${e.pre || ""} ‸ ${e.post || ""}`),
        after: [e.kind === "move" ? "" : e.after, e.note, ...e.replies.map(r => `Reply${r.author ? ` from ${r.author}` : ""}: ${r.text}`)].filter(Boolean).join(" / "),
      };
    }),
  });
  await saveFile("List of edits.docx", blob);
});
