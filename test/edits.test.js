import test from "node:test";
import assert from "node:assert/strict";
import { formatCode } from "../formats.js";
import { wordEdits, pageEdits } from "../edits.js";
import { traceDrawing, toLines, pdfDate } from "../pdfmarks.js";

// ---------- Word ----------

// Builds a block from pieces: "text" or ["ins" | "del" | …, "text", more].
const block = (...pieces) => {
  const b = { text: "", sec: "body", marks: [] };
  for (const p of pieces) {
    const [type, text, more] = Array.isArray(p) ? p : [null, p];
    if (type) b.marks.push({ type, s: b.text.length, e: b.text.length + text.length, author: "Ed", ...more });
    b.text += text;
  }
  return b;
};
const brief = edits => edits.map(e => [e.kind, e.before ?? null, e.after ?? null]);

test("a deletion next to an addition is one replacement, in either order", () => {
  assert.deepEqual(brief(wordEdits([block("We ", ["del", "recieve"], ["ins", "receive"], " it")])), [["replace", "recieve", "receive"]]);
  assert.deepEqual(brief(wordEdits([block("Buy ", ["ins", "ten"], ["del", "six"], " pots")])), [["replace", "six", "ten"]]);
  assert.deepEqual(brief(wordEdits([block(["del", "old"], " kept ", ["ins", "new"])])), [["delete", "old", null], ["insert", null, "new"]]);
  assert.equal(wordEdits([block(["del", "old"], ["ins", "new", { author: "Other" }])]).length, 2);
});
test("an edit over several paragraphs is one edit", () => {
  const first = block("Kept. ", ["ins", "New end."]), second = block(["ins", "New paragraph."]);
  first.end = { type: "ins", author: "Ed" };
  assert.deepEqual(brief(wordEdits([first, second])), [["insert", null, "New end. ¶ New paragraph."]]);
  assert.equal(wordEdits([block(["ins", "One"]), block(["ins", "Two"])]).length, 2);
});
test("moves, split paragraphs and marks made by hand", () => {
  assert.deepEqual(brief(wordEdits([block(["moveFrom", "A line."]), block("Middle"), block(["moveTo", "A line."])])), [["move", "A line.", "A line."]]);
  const split = block("First half."); split.end = { type: "ins", author: "Ed" };
  assert.deepEqual(brief(wordEdits([split, block("Second half.")])), [["paragraph", null, null]]);
  const hand = block("old new red");
  hand.fmt = formatCode({ s: true }).repeat(4) + formatCode({ u: true, color: "#0070c0" }).repeat(3) + formatCode({ color: "#c00000" }).repeat(4);
  assert.deepEqual(brief(wordEdits([hand])), [["replace", "old ", "new"]]);
});
test("a comment has the text it belongs to", () => {
  const b = block("Pay £12 a year.");
  const [e] = wordEdits([b], [{ text: "Not £15?", author: "Ed", replies: [], from: { block: b, o: 4 }, to: { block: b, o: 14 } }]);
  assert.deepEqual([e.target, e.note, e.pre, e.post], ["£12 a year", "Not £15?", "Pay ", "."]);
});

// ---------- PDF ----------

const OPS = Object.fromEntries(["save", "restore", "beginText", "setTextMatrix", "setFont", "setFillRGBColor", "setStrokeRGBColor", "showText", "constructPath", "stroke", "fill"].map((n, i) => [n, i + 1]));
const H = 800, base = [1, 0, 0, -1, 0, H], W = 6; // every glyph is 6 points wide

function page(draw) {
  const fnArray = [], argsArray = [], op = (n, ...a) => { fnArray.push(OPS[n]); argsArray.push(a); };
  draw({
    // Writes pieces ["text", color, "strike" | "under"] on one line; y counts from the top.
    line(x, y, ...pieces) {
      for (const [text, color = "#000000", rule] of pieces) {
        op("setFillRGBColor", color); op("beginText"); op("setTextMatrix", [1, 0, 0, 1, x, H - y]); op("setFont", "f", 12);
        op("showText", [...text].map(unicode => ({ unicode, width: 500, isSpace: unicode === " " })));
        const end = x + text.length * W, ry = H - y + (rule === "strike" ? 3.5 : -1.5);
        if (rule) { op("setStrokeRGBColor", color); op("constructPath", OPS.stroke, [[0, x, ry, 1, end, ry]], null); }
        x = end;
      }
    },
    area(x0, y0, x1, y1, color) { op("setFillRGBColor", color); op("constructPath", OPS.fill, [[0, x0, H - y0, 1, x1, H - y0, 1, x1, H - y1, 1, x0, H - y1, 4]], null); },
    rule(x0, y0, x1, y1, color) { op("setStrokeRGBColor", color); op("constructPath", OPS.stroke, [[0, x0, H - y0, 1, x1, H - y1]], null); },
  });
  return traceDrawing(OPS, { fnArray, argsArray }, base, () => null);
}
const find = (drawn, annotations = []) => pageEdits({ drawn, lines: toLines(drawn.glyphs), size: { width: 600, height: H }, annotations, base });
const RED = "#c00000", BLUE = "#0070c0";

test("redlines printed into a PDF page", () => {
  const { list } = find(page(p => {
    p.line(60, 100, ["The pears are "], ["rype", RED, "strike"], ["ripe", BLUE, "under"], [" now."]);
    p.line(60, 130, ["Sold in", undefined], [" the", BLUE, "under"], [" shop", undefined], [" on Monday and", RED, "strike"]);
    p.line(60, 145, ["on Friday", RED, "strike"], [" at noon."]);
  }));
  assert.deepEqual(brief(list), [["replace", "rype", "ripe"], ["insert", null, " the"], ["delete", " on Monday and on Friday", null]]);
  assert.deepEqual([list[1].pre.trim(), list[1].post.startsWith(" shop at noon.")], ["Sold in", true]);
});
test("colored headings, links and table rules are not edits", () => {
  const drawn = page(p => {
    p.line(60, 100, ["A red heading", RED]);
    p.line(60, 130, ["Purple in a table", "#6030c0"]); p.rule(50, 133, 500, 133, "#0000a0");
    p.line(60, 160, ["Underlined title", "#000000", "under"]);
    p.line(60, 190, ["www.example.com", BLUE, "under"]);
  });
  assert.deepEqual(brief(find(drawn).list), []);
});
test("a comment balloon belongs to the text shaded in its color", () => {
  const { list } = find(page(p => {
    p.line(60, 80, ["Another line"]);
    p.area(60 + 5 * W, 109, 60 + 14 * W, 123, "#ffd8d8"); p.line(60, 120, ["Sell all pears now"]);
    p.area(400, 100, 590, 140, "#ffe5e5"); p.line(405, 112, ["Commented [AB1]: Apples"]); p.line(405, 126, ["too?"]);
  }));
  assert.deepEqual(list.map(e => [e.kind, e.author, e.label, e.target, e.note]), [["comment", "AB", "AB1", "all pears", "Apples too?"]]);
});
test("a change bar is reported where no edit was found", () => {
  const { bars } = find(page(p => {
    p.line(60, 100, ["Changed ", undefined], ["here", RED, "strike"]); p.rule(40, 90, 40, 103, "#000000");
    p.line(60, 140, ["Something moved"]); p.rule(40, 130, 40, 143, "#000000");
  }));
  assert.deepEqual(bars.map(b => b.near), ["Something moved"]);
});
test("markups added in a PDF program", () => {
  const drawn = page(p => { p.line(60, 100, ["Picking starts at dawn"]); p.line(60, 130, ["Bring a basket."]); });
  const quad = (x0, x1, y) => [x0, H - y + 10, x1, H - y + 10, x0, H - y - 3, x1, H - y - 3];
  const at = (from, to) => [60 + from * W, 60 + to * W];
  const common = { annotationFlags: 4, rect: [0, 0, 10, 10] };
  const { list } = find(drawn, [
    { ...common, id: "1", subtype: "Caret", rect: [185, 690, 195, 700], contentsObj: { str: "noon" }, titleObj: { str: "Kim" } },
    { ...common, id: "2", subtype: "StrikeOut", quadPoints: quad(...at(18, 22), 100), inReplyTo: "1", replyType: "Group" },
    { ...common, id: "3", subtype: "Highlight", quadPoints: quad(...at(8, 14), 130), contentsObj: { str: "Or a bag?" } },
    { ...common, id: "4", subtype: "Text", inReplyTo: "3", replyType: "R", contentsObj: { str: "Yes" }, titleObj: { str: "Lee" } },
    { ...common, id: "5", subtype: "Popup" }, { ...common, id: "6", subtype: "Link" },
  ]);
  assert.deepEqual(list.map(e => [e.kind, e.before ?? null, e.after ?? null, e.target ?? null, e.note]), [["replace", "dawn", "noon", null, ""], ["highlight", null, null, "basket", "Or a bag?"]]);
  assert.deepEqual(list[1].replies.map(r => [r.author, r.text]), [["Lee", "Yes"]]);
});
test("PDF dates", () => {
  assert.equal(pdfDate("D:20260201103000+05'30'"), "2026-02-01T10:30:00+05:30");
  assert.equal(pdfDate("nonsense"), "");
});
