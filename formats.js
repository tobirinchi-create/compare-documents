// How a piece of text looks. A block's `fmt` string has one character per character of its text,
// and each of those characters stands for one set of properties registered here. That way the
// formatting can be cut and joined together with the text.
//
// Properties: b, i, u, s (booleans), va ("superscript" | "subscript" | ""), font, size (points),
// color and highlight ("" for none). A property that the file does not tell is left undefined,
// and is then not compared.

const codes = new Map(), sets = [];

export function formatCode(props) {
  const key = JSON.stringify([props.b, props.i, props.u, props.s, props.va, props.font, props.size, props.color, props.highlight].map(v => v ?? null));
  if (!codes.has(key)) { codes.set(key, String.fromCharCode(0x100 + sets.length)); sets.push({ ...props }); }
  return codes.get(key);
}
export const formatProps = code => sets[code.charCodeAt(0) - 0x100] || {};

const switched = (name, on) => `${name} ${on ? "added" : "removed"}`;
const vertical = (from, to) => to ? switched(to[0].toUpperCase() + to.slice(1), true) : switched(from[0].toUpperCase() + from.slice(1), false);
const change = (name, unit = "") => (from, to) => `${name}: ${from || "none"}${from ? unit : ""} → ${to || "none"}${to ? unit : ""}`;

// What is compared, the group it belongs to, and how a change is worded.
export const TEXT_PROPERTIES = [
  ["b", "formatting", (from, to) => switched("Bold", to)],
  ["i", "formatting", (from, to) => switched("Italic", to)],
  ["u", "formatting", (from, to) => switched("Underline", to)],
  ["s", "formatting", (from, to) => switched("Strikethrough", to)],
  ["va", "formatting", vertical],
  ["font", "font", change("Font")],
  ["size", "font", change("Size", " pt")],
  ["color", "font", (from, to) => `Color: ${from || "automatic"} → ${to || "automatic"}`],
  ["highlight", "font", change("Highlight")],
];

// A block's `layout` has some of these. Each value is a string, apart from align: a list of
// alignments that the paragraph may have, because one short line of a PDF looks the same
// whether it is set left or justified.
export const LAYOUT_PROPERTIES = [
  ["align", "Alignment"], ["indent", "Indent"], ["line", "Line spacing"], ["gap", "Space before and after"],
];
const ALIGN_NAMES = { left: "Left", center: "Centered", right: "Right", justify: "Justified" };

// Returns null if the two are the same or can't be compared, otherwise both values as text.
export function layoutChange(prop, from, to) {
  if (from === undefined || to === undefined) return null;
  if (prop !== "align") return from === to ? null : [from, to];
  return from.some(x => to.includes(x)) ? null : [ALIGN_NAMES[from[0]], ALIGN_NAMES[to[0]]];
}
