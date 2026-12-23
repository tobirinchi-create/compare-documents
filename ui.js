// Small things that both tabs use.

export const $ = id => document.getElementById(id);
export const esc = s => s.replace(/[&<>"']/g, c => `&#${c.charCodeAt(0)};`);
export const plural = (n, word) => `${n.toLocaleString()} ${word}${n === 1 ? "" : "s"}`;
export function hash(s) { let h = 5381; for (let i = 0; i < s.length; i++) h = (h * 33 ^ s.charCodeAt(i)) >>> 0; return h.toString(36) + s.length.toString(36); }

// Lets a file be dropped on `slot` or chosen with the input inside it.
export function acceptFiles(slot, input, take) {
  input.addEventListener("change", () => { if (input.files[0]) take([input.files[0]]); input.value = ""; });
  slot.addEventListener("dragover", e => { e.preventDefault(); slot.classList.add("over"); });
  slot.addEventListener("dragleave", () => slot.classList.remove("over"));
  slot.addEventListener("drop", e => {
    e.preventDefault(); slot.classList.remove("over");
    if (e.dataTransfer.files.length) take([...e.dataTransfer.files]);
  });
}

// The items that were ticked off, remembered in this browser.
export const loadTicks = key => { try { return new Set(JSON.parse(localStorage.getItem(key)) || []); } catch { return new Set(); } };
export const saveTicks = (key, ticks) => { try { localStorage.setItem(key, JSON.stringify([...ticks])); } catch { /* ticks then last until the page is closed */ } };

// On claude.ai a page may not start a download itself; the host offers a way to save instead.
let save = async (name, blob) => {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob); a.download = name; a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
};
export function setUpSaving(buttons) {
  if (!window.claude?.use) return;
  for (const b of buttons) b.hidden = true;
  window.claude.use("downloads").then(d => {
    if (!d) return;
    save = (filename, data) => d.save({ filename, data });
    for (const b of buttons) b.hidden = false;
  });
}
export async function saveFile(name, blob) {
  try { await save(name, blob); } catch (e) { console.warn("The report was not saved", e); }
}
