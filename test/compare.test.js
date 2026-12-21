import test from "node:test";
import assert from "node:assert/strict";
import { compareDocuments, align } from "../compare.js";

const doc = (...texts) => texts.map(text => ({ text, sec: "body" }));
const run = (a, b, opt) => compareDocuments(doc(...[a].flat()), doc(...[b].flat()), opt).items
  .map(i => [i.kind, i.cat, i.ta, i.tb]);

test("identical documents have no differences", () => {
  assert.deepEqual(run(["One two.", "Three."], ["One two.", "Three."]), []);
});
test("a changed word, number, capital and comma are each categorized", () => {
  assert.deepEqual(run("We will recieve it soon", "We will receive it soon"), [["changed", "wording", "recieve", "receive"]]);
  assert.deepEqual(run("Pay $1,250.00 now", "Pay $1,520.00 now"), [["changed", "number", "1,250.00", "1,520.00"]]);
  assert.deepEqual(run("the Board met", "the board met"), [["changed", "capitals", "Board", "board"]]);
  assert.deepEqual(run("Yes, we can", "Yes we can"), [["deleted", "punctuation", ",", ""]]);
});
test("options hide what they say they hide", () => {
  assert.deepEqual(run("the Board met", "the board met", { ignoreCase: true }), []);
  assert.deepEqual(run("Yes, we can", "Yes we can", { ignorePunctuation: true }), []);
  assert.deepEqual(run("“Yes” – it’s", '"Yes" - it\'s', { ignoreQuotes: true }), []);
  assert.equal(run("“Yes” – it’s", '"Yes" - it\'s').length > 0, true);
});
test("spacing and paragraph breaks", () => {
  assert.deepEqual(run("one  two", "one two"), [["changed", "spacing", "one␣␣two", "one␣two"]]);
  assert.deepEqual(run("every one", "every one", {}), []);
  assert.deepEqual(run(["One two.", "Three four."], "One two. Three four."), [["changed", "spacing", ". ¶ Three", ".␣Three"]]);
  assert.deepEqual(run(["One two.", "Three four."], "One  two. Three four.", { ignoreSpacing: true }), []);
});
test("the edges of a deletion are put where a person would put them", () => {
  assert.deepEqual(run("sent by post, by email", "sent by email"), [["deleted", "wording", "by post,", ""]]);
  assert.deepEqual(run("sent by email", "sent by post, by email"), [["added", "wording", "", "by post,"]]);
});
test("a joined word is a wording difference even when spacing is ignored", () => {
  assert.equal(run("see it every day here", "see it everyday here", { ignoreSpacing: true }).length, 1);
});
test("a moved paragraph is reported as moved", () => {
  const p = ["Alpha paragraph has several words here.", "Beta paragraph is quite different and longer than that.", "Gamma closes."];
  const got = run(p, [p[1], p[0], p[2]]);
  assert.deepEqual(got.map(g => g[1]), ["moved", "moved"]);
});
test("line-end hyphens follow the spelling used elsewhere", () => {
  assert.deepEqual(run("a compar-\uE000ison of well-\uE000known texts", "a comparison of well-known texts"), []);
});
test("formatting changes", () => {
  const a = [{ text: "This is final now", sec: "body", fmt: "00000000000000000" }];
  const b = [{ text: "This is final now", sec: "body", fmt: "00000000111110000" }];
  const { items } = compareDocuments(a, b);
  assert.deepEqual(items.map(i => [i.cat, i.note, i.ta]), [["formatting", "Bold added", "final"]]);
  assert.equal(compareDocuments(a, b, { ignoreFormatting: true }).items.length, 0);
});

// The promise a proofreader relies on: whatever is not reported really is the same.
test("random edits are never lost, and unreported text is identical", () => {
  let seed = 7; const rnd = n => (seed = (seed * 1103515245 + 12345) % 2147483648) % n;
  const vocab = "the of a report board council budget year 2024 12.5 , . costs rise fall new old".split(" ");
  for (let round = 0; round < 300; round++) {
    const a = Array.from({ length: 1 + rnd(8) }, () => Array.from({ length: 1 + rnd(25) }, () => vocab[rnd(vocab.length)]));
    const b = a.map(p => p.flatMap(w => { const r = rnd(12); return r === 0 ? [] : r === 1 ? [vocab[rnd(vocab.length)]] : r === 2 ? [w, vocab[rnd(vocab.length)]] : [w]; }));
    if (rnd(3) === 0) b.splice(rnd(b.length), 1);
    if (rnd(3) === 0) b.reverse();
    const r = compareDocuments(doc(...a.map(p => p.join(" "))), doc(...b.map(p => p.join(" "))), { ignoreSpacing: true });
    const rest = (blocks, side) => blocks.map((bl, n) => {
      const cs = [...bl.text];
      for (const it of r.items) for (const g of it[side]) if (g.b === n) cs.fill(" ", g.s, g.e);
      return cs.join("");
    }).join(" ").split(/\s+/).filter(Boolean).join(" ");
    assert.equal(rest(r.a, "ra"), rest(r.b, "rb"));
  }
});
test("a 100,000-word document compares in reasonable time", () => {
  const a = Array.from({ length: 100000 }, (_, i) => "w" + (i * 7919 % 5003));
  const b = a.map((w, i) => i % 97 ? w : "changed" + i);
  const m = align(a, b);
  assert.equal(m.filter(x => x < 0).length, Math.ceil(100000 / 97));
});
