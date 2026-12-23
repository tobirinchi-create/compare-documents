// Finds the edits that are marked in a PDF. There are two kinds:
//  - markups that a PDF program added on top of the page (strikeouts, notes, text boxes with arrows…)
//  - redlines and comment balloons printed into the page, as when Word saves a document with its
//    tracked changes showing. Those are nothing but colored text and lines, so they are recognized
//    from what is drawn where.
//
// All positions are in points on the page as it is displayed, with y growing downwards.

const multiply = (m, n) => [
  m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
  m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5],
];
const apply = (m, x, y) => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]];
const boxOf = points => ({
  x0: Math.min(...points.map(p => p[0])), y0: Math.min(...points.map(p => p[1])),
  x1: Math.max(...points.map(p => p[0])), y1: Math.max(...points.map(p => p[1])),
});
const inside = (b, x, y, by = 0) => x >= b.x0 - by && x <= b.x1 + by && y >= b.y0 - by && y <= b.y1 + by;
const rgb = c => /^#[0-9a-f]{6}/i.test(c) ? [1, 3, 5].map(i => parseInt(c.slice(i, i + 2), 16)) : [0, 0, 0];
const isColored = c => { const v = rgb(c); return Math.max(...v) - Math.min(...v) > 45; };

// ---------- What is drawn on the page ----------

// Follows the page's drawing commands. Returns { glyphs, shapes, notes }:
// glyph: { t, x0, x1, y (baseline), h (font size), color }
// shape: { points, x0, y0, x1, y1, color, filled, closed, blend }
// notes: Map from a markup's id to the { glyphs, shapes } that show it
export function traceDrawing(OPS, { fnArray, argsArray }, base, fontOf) {
  const name = Object.fromEntries(Object.entries(OPS).map(([k, v]) => [v, k]));
  const page = { glyphs: [], shapes: [], notes: new Map() };
  let into = page;
  let st = {
    m: base, tm: [1, 0, 0, 1, 0, 0], x: 0, y: 0, lx: 0, ly: 0, size: 0, dir: 1, unit: 0.001, char: 0, word: 0, scale: 1, rise: 0, lead: 0,
    fill: "#000000", stroke: "#000000", width: 1, blend: "", hidden: false,
  };
  const stack = [];
  const save = () => stack.push({ ...st });
  const restore = () => { if (stack.length) st = stack.pop(); };
  const move = (x, y) => { st.x = st.lx += x; st.y = st.ly += y; };

  const show = items => {
    if (!items) return;
    const m = multiply(st.m, st.tm), up = Math.hypot(m[2], m[3]) * st.size, straight = Math.abs(m[1]) < Math.abs(m[0]) * 0.1 && m[0] > 0;
    let x = 0; // before horizontal scaling
    for (const g of items) {
      if (typeof g === "number") { x -= g * st.size / 1000; continue; }
      if (!g) continue;
      const w = g.width * st.unit * st.size, wide = w + ((g.isSpace ? st.word : 0) + st.char) * st.dir;
      if (straight && g.unicode && !st.hidden) {
        const [x0, y] = apply(m, st.x + x * st.scale, st.y + st.rise), [x1] = apply(m, st.x + (x + w) * st.scale, st.y + st.rise);
        into.glyphs.push({ t: g.unicode, x0: Math.min(x0, x1), x1: Math.max(x0, x1), y, h: up, color: st.fill });
      }
      x += wide;
    }
    st.x += x * st.scale;
  };

  const path = ([op, data]) => {
    const how = name[op] || "", fills = /fill/i.test(how), strokes = /stroke/i.test(how);
    if (!fills && !strokes || !data?.[0]) return;
    const d = data[0], parts = [];
    let cur = null;
    const add = (x, y) => (cur ||= (parts.push({ points: [], closed: false }), parts.at(-1))).points.push(apply(st.m, x, y));
    for (let i = 0; i < d.length;) {
      switch (d[i++]) {
        case 0: cur = null; add(d[i], d[i + 1]); i += 2; break;
        case 1: add(d[i], d[i + 1]); i += 2; break;
        case 2: add(d[i], d[i + 1]); add(d[i + 2], d[i + 3]); add(d[i + 4], d[i + 5]); i += 6; break;
        case 3: add(d[i], d[i + 1]); add(d[i + 2], d[i + 3]); i += 4; break;
        case 4: if (cur) cur.closed = true; break;
        default: return; // a command this code does not know
      }
    }
    const width = strokes ? st.width * Math.sqrt(Math.abs(st.m[0] * st.m[3] - st.m[1] * st.m[2])) : 0;
    for (const p of parts) into.shapes.push({ ...p, ...boxOf(p.points), width, color: fills ? st.fill : st.stroke, border: strokes ? st.stroke : "", filled: fills, blend: st.blend });
  };

  fnArray.forEach((fn, i) => {
    const a = argsArray[i];
    switch (name[fn]) {
      case "save": save(); break;
      case "restore": restore(); break;
      case "transform": st.m = multiply(st.m, a); break;
      case "paintFormXObjectBegin": save(); if (a?.[0]) st.m = multiply(st.m, a[0]); break;
      case "paintFormXObjectEnd": restore(); break;
      case "beginGroup": save(); break;
      case "endGroup": restore(); break;
      case "beginAnnotation":
        save();
        st = { ...st, m: multiply(multiply(base, a[2] || [1, 0, 0, 1, 0, 0]), a[3] || [1, 0, 0, 1, 0, 0]), fill: "#000000", stroke: "#000000", width: 1, char: 0, word: 0, scale: 1, rise: 0, blend: "", hidden: false };
        into = { glyphs: [], shapes: [] }; page.notes.set(a[0], into); break;
      case "endAnnotation": restore(); into = page; break;
      case "beginText": st.tm = [1, 0, 0, 1, 0, 0]; st.x = st.y = st.lx = st.ly = 0; break;
      case "setTextMatrix": st.tm = [...(a.length === 6 ? a : a[0])]; st.x = st.y = st.lx = st.ly = 0; break;
      case "moveText": move(a[0], a[1]); break;
      case "setLeadingMoveText": st.lead = -a[1]; move(a[0], a[1]); break;
      case "setLeading": st.lead = a[0]; break;
      case "nextLine": move(0, -st.lead); break;
      case "setCharSpacing": st.char = a[0]; break;
      case "setWordSpacing": st.word = a[0]; break;
      case "setHScale": st.scale = a[0] / 100; break;
      case "setTextRise": st.rise = a[0]; break;
      case "setTextRenderingMode": st.hidden = a[0] === 3; break;
      case "setFont": st.size = Math.abs(a[1]); st.dir = a[1] < 0 ? -1 : 1; st.unit = fontOf(a[0])?.fontMatrix?.[0] || 0.001; break;
      case "showText": show(a[0]); break;
      case "nextLineShowText": move(0, -st.lead); show(a[0]); break;
      case "setFillRGBColor": st.fill = a[0]; break;
      case "setStrokeRGBColor": st.stroke = a[0]; break;
      case "setLineWidth": st.width = a[0]; break;
      case "setGState":
        for (const [key, v] of a[0] || []) {
          if (key === "BM") st.blend = v;
          else if (key === "LW") st.width = v;
          else if (key === "Font") { st.size = Math.abs(v[1]); st.unit = fontOf(v[0])?.fontMatrix?.[0] || 0.001; }
        }
        break;
      case "constructPath": path(a); break;
    }
  });
  return page;
}

// ---------- Lines of text ----------

// Joins the glyphs into lines, in the order in which they are drawn: { chars, text, x0, x1, y, h }.
// Each char is { t, x0, x1, y, h, color }; a space that the PDF leaves out is added.
export function toLines(glyphs) {
  const lines = [];
  let cur = null;
  for (const g of glyphs) {
    if (!(g.h > 0)) continue;
    const big = cur && Math.max(cur.h, g.h);
    if (cur && Math.abs(g.y - cur.y) < 0.5 * big && g.x0 > cur.x1 - big && g.x0 - cur.x1 < 2 * big) add(cur, g);
    else { cur = { chars: [], x0: g.x0, x1: g.x0, y: g.y, h: g.h }; lines.push(cur); add(cur, g); }
  }
  // Pieces of one line can be drawn at different times.
  const filled = lines.filter(l => l.chars.some(c => c.t.trim()));
  const byPlace = [...filled], used = new Set();
  byPlace.sort((a, b) => a.x0 - b.x0);
  for (const l of byPlace) {
    if (used.has(l)) continue;
    for (const r of byPlace) {
      if (r === l || used.has(r) || Math.abs(r.y - l.y) > 0.35 * Math.max(r.h, l.h)) continue;
      const gap = r.x0 - l.x1;
      if (gap > -0.3 * l.h && gap < l.h) { for (const g of r.chars) add(l, g); used.add(r); }
    }
  }
  const out = filled.filter(l => !used.has(l));
  for (const l of out) l.text = l.chars.map(c => c.t).join("");
  return out;

  function add(line, g) {
    const last = line.chars.at(-1), gap = last ? g.x0 - last.x1 : 0;
    if (last && gap > 0.18 * Math.max(last.h, g.h) && last.t.trim() && g.t.trim()) {
      line.chars.push({ t: " ", x0: last.x1, x1: g.x0, y: last.y, h: last.h, color: last.color === g.color ? g.color : "", added: true });
    }
    for (const t of g.t.normalize("NFKC")) line.chars.push({ ...g, t }); // ligatures become letters
    line.x1 = Math.max(line.x1, g.x1);
    if (g.h > line.h) { line.h = g.h; line.y = g.y; }
  }
}

const top = l => l.y - 0.8 * l.h, bottom = l => l.y + 0.25 * l.h;
const clean = s => s.replace(/\s+/g, " ").trim();
const boxesFor = chars => { // one box for each line
  const boxes = [];
  for (const c of chars) {
    const b = boxes.at(-1);
    if (b && Math.abs(b.y - c.y) < 0.5 * c.h && c.x0 >= b.x0) { b.x1 = Math.max(b.x1, c.x1); b.y0 = Math.min(b.y0, top(c)); b.y1 = Math.max(b.y1, bottom(c)); }
    else boxes.push({ x0: c.x0, x1: c.x1, y0: top(c), y1: bottom(c), y: c.y });
  }
  return boxes.map(({ x0, x1, y0, y1 }) => ({ x0, y0, x1, y1 }));
};

const AROUND = 45; // how many characters before and after an edit are shown with it
const kept = (l, s, e) => l.gone ? l.chars.slice(s, e).filter((_, i) => !l.gone[s + i]).map(c => c.t).join("") : l.text.slice(s, e); // without deleted text
const before = (lines, n, i) => {
  let s = kept(lines[n], 0, i);
  if (s.length < AROUND && follows(lines[n - 1], lines[n])) s = kept(lines[n - 1], 0) + " " + s;
  s = s.replace(/\s+/g, " ");
  return s.length > AROUND ? "…" + s.slice(-AROUND).replace(/^\S*\s/, "") : s;
};
const after = (lines, n, i) => {
  let s = kept(lines[n], i);
  if (s.length < AROUND && follows(lines[n], lines[n + 1])) s = s + " " + kept(lines[n + 1], 0);
  s = s.replace(/\s+/g, " ");
  return s.length > AROUND ? s.slice(0, AROUND).replace(/\s\S*$/, "") + "…" : s;
};
const follows = (a, b) => !!a && !!b && b.y > a.y && b.y - a.y < 2.2 * Math.max(a.h, b.h) && b.x0 < a.x1 && b.x1 > a.x0;

// The place in the text that is nearest to a point: { n: line, i: character }.
export function placeAt(lines, x, y) {
  let best = null, least = Infinity;
  lines.forEach((l, n) => {
    const dy = Math.max(0, top(l) - y, y - bottom(l)), dx = Math.max(0, l.x0 - x, x - l.x1);
    if (dy * 2 + dx < least) { least = dy * 2 + dx; best = n; }
  });
  if (best === null || least > 60) return null;
  const l = lines[best], edges = l.chars.map(c => c.x0).concat(l.x1);
  const near = ok => edges.reduce((b, e, i) => ok(i) && (b < 0 || Math.abs(e - x) < Math.abs(edges[b] - x)) ? i : b, -1);
  // An arrow is rarely exact, so a gap between two words wins if one is close.
  const word = near(i => i === 0 || i === l.chars.length || !l.text[i - 1]?.trim() !== !l.text[i]?.trim());
  return { n: best, i: Math.abs(edges[word] - x) < 0.7 * l.h ? word : near(() => true) };
}

// ---------- Redlines printed into the page ----------

const MARKUP_LABEL = /^\s*(Comment(?:ed)?)\s*\[\s*([^\]]*?)\s*(\d+)\s*(?:R\s*\d+)?\s*\]\s*:?\s*/i;
const OTHER_LABEL = /^\s*(Formatted|Deleted|Inserted|Moved(?: up| down)?(?: \[\d+\])?|Moved \(insertion\)(?: \[\d+\])?)\s*:\s*/;
const HIGHLIGHTS = new Set(["#ffff00", "#00ff00", "#00ffff", "#ff00ff"]);

// Returns { runs, edits }. Runs are pieces of added, deleted and unchanged text for joinRuns in
// edits.js; edits are finished ones. `links`: boxes of the page's links. `style.color`: the color
// that added text has in this document, learned as the pages are read.
export function findRedlines({ shapes }, allLines, size, links, style = {}) {
  const flat = shapes.filter(s => s.x1 - s.x0 > 1 && (s.y1 - s.y0) < 0.5 && s.border && !s.filled || s.filled && s.x1 - s.x0 > 1 && s.y1 - s.y0 < 2.5)
    .map(s => ({ x0: s.x0, x1: s.x1, y: (s.y0 + s.y1) / 2, color: s.color }));
  const edits = [];

  // Balloons first, so that their text is not taken for text of the page.
  const { lines, balloons } = takeBalloons(allLines, shapes, size);

  // What each character looks like.
  const state = lines.map(l => {
    const near = flat.filter(r => r.y > top(l) && r.y < l.y + 0.35 * l.h && r.x1 > l.x0 && r.x0 < l.x1 && r.x0 > l.x0 - l.h && r.x1 < l.x1 + l.h);
    return l.chars.map((c, i) => {
      const mid = (c.x0 + c.x1) / 2, on = near.filter(r => r.x0 - 0.5 <= mid && r.x1 + 0.5 >= mid);
      const strike = on.some(r => r.y < c.y - 0.12 * c.h && r.y > c.y - 0.55 * c.h);
      if (strike) return "del";
      const under = on.find(r => r.y > c.y - 0.02 * c.h);
      if (!under) return "";
      if (isColored(c.color)) {
        const word = l.text.slice(0, i).match(/\S*$/)[0] + l.text.slice(i).match(/^\S*/)[0];
        const link = links.some(b => inside(b, mid, c.y - 0.3 * c.h, 1)) || /^\(?(https?:|www\.)|\S@\S+\.\w/i.test(word);
        return link ? "link:" + c.color : "ins:" + c.color;
      }
      return isColored(under.color) ? "" : "black";
    });
  });
  const count = {};
  for (const s of state.flat()) if (s.startsWith("ins:")) count[s.slice(4)] = (count[s.slice(4)] || 0) + 1;
  style.color ||= Object.keys(count).sort((a, b) => count[b] - count[a])[0];
  state.forEach((s, n) => { if (s.includes("del")) { style.strikes = true; lines[n].gone = s.map(x => x === "del"); } });

  const runs = [];
  lines.forEach((l, n) => {
    const kinds = state[n].map(s => {
      if (s.startsWith("link:")) s = s.slice(5) === style.color ? "ins" : "";
      if (s === "black") s = style.strikes && !style.color ? "ins" : ""; // a redline in black and white
      if (s.startsWith("ins:")) s = "ins";
      return s;
    });
    // A space that the PDF left out belongs to what is on both sides of it.
    l.chars.forEach((c, i) => { if (c.added && kinds[i - 1] === kinds[i + 1]) kinds[i] = kinds[i - 1] || ""; });
    for (let i = 0; i < kinds.length;) {
      let e = i;
      while (e < kinds.length && kinds[e] === kinds[i]) e++;
      runs.push({
        type: kinds[i] || null, text: l.text.slice(i, e), boxes: boxesFor(l.chars.slice(i, e)), first: i === 0, last: e === kinds.length,
        wraps: i === 0 && follows(lines[n - 1], l), pre: before(lines, n, i), post: after(lines, n, e),
      });
      i = e;
    }
  });

  edits.push(...anchorBalloons(balloons, lines, shapes));

  // Highlighting that was printed into the page.
  const marked = shapes.filter(s => s.filled && !s.used && s.y1 - s.y0 > 4 && (s.blend === "multiply" || HIGHLIGHTS.has(s.color.toLowerCase())) && rgb(s.color).some(v => v < 250) && isColored(s.color));
  for (const group of rowsOf(marked)) {
    const t = textIn(lines, group);
    if (t.text) edits.push({ kind: "highlight", target: t.text, boxes: group.map(plainBox), pre: t.pre, post: t.post });
  }
  return { runs, edits, lines };
}

const plainBox = ({ x0, y0, x1, y1 }) => ({ x0, y0, x1, y1 });

// Colored areas of the same color on lines that follow each other belong together.
function rowsOf(shapes) {
  const groups = [];
  for (const s of [...shapes].sort((a, b) => a.y0 - b.y0 || a.x0 - b.x0)) {
    const g = groups.find(g => g.at(-1).color === s.color && s.y0 - g.at(-1).y1 < 0.6 * (s.y1 - s.y0) && (Math.abs(s.y0 - g.at(-1).y0) < 2 ? s.x0 - g.at(-1).x1 < 6 : true));
    if (g) g.push(s); else groups.push([s]);
  }
  return groups;
}

// The text that lies in the given boxes, and the text around it.
export function textIn(lines, boxes) {
  const parts = [];
  let first = null, last = null;
  lines.forEach((l, n) => {
    const mid = l.y - 0.3 * l.h;
    const hit = l.chars.map(c => boxes.some(b => mid > b.y0 && mid < b.y1 && (c.x0 + c.x1) / 2 > b.x0 && (c.x0 + c.x1) / 2 < b.x1));
    const s = hit.indexOf(true), e = hit.lastIndexOf(true) + 1;
    if (s < 0) return;
    parts.push(l.text.slice(s, e));
    first ||= [n, s]; last = [n, e];
  });
  return { text: parts.join(" ").trim(), pre: first ? before(lines, ...first) : "", post: last ? after(lines, ...last) : "" };
}

function takeBalloons(lines, shapes, size) {
  const balloons = [], used = new Set();
  const frames = shapes.filter(s => s.points.length > 3 && s.x1 - s.x0 > 40 && s.x1 - s.x0 < 0.5 * size.width && s.y1 - s.y0 > 8);
  for (const l of lines) {
    if (used.has(l)) continue;
    const comment = l.text.match(MARKUP_LABEL), other = !comment && l.text.match(OTHER_LABEL);
    if (!comment && !other) continue;
    const around = frames.filter(f => inside(f, l.x0 + 1, l.y - 0.3 * l.h, 2) && l.x1 < f.x1 + 6)
      .sort((a, b) => (a.x1 - a.x0) * (a.y1 - a.y0) - (b.x1 - b.x0) * (b.y1 - b.y0));
    const frame = around[0];
    if (other && !frame || !frame && l.x0 < 0.5 * size.width) continue;
    const balloon = { label: comment ? "comment" : other[1], who: comment?.[2] || "", no: comment?.[3] || "", y: l.y, frames: around, lines: [l] };
    used.add(l);
    let prev = l, text = l.text.slice((comment || other)[0].length);
    for (const m of [...lines].sort((a, b) => a.y - b.y)) {
      if (used.has(m) || m.y <= prev.y || MARKUP_LABEL.test(m.text) || OTHER_LABEL.test(m.text)) {
        if (m.y > prev.y && !used.has(m) && Math.abs(m.x0 - l.x0) < 12) break; // the next balloon starts here
        continue;
      }
      const fits = frame && frame.y1 - frame.y0 > 1.6 * l.h && !(frame.y1 - l.y < l.h && follows(l, m)) ? inside(frame, m.x0, m.y - 0.3 * m.h, 2) && m.x0 > l.x0 - 4 * l.h
        : Math.abs(m.x0 - l.x0) < 1.5 * l.h && m.y - prev.y < 2.6 * l.h;
      if (!fits) continue;
      text += (m.y - prev.y > 1.7 * l.h ? "\n" : " ") + m.text;
      balloon.lines.push(m); used.add(m); prev = m;
    }
    balloon.text = text.split("\n").map(clean).join("\n").trim();
    balloon.box = boxOf(balloon.lines.flatMap(m => [[m.x0, top(m)], [m.x1, bottom(m)]]));
    balloons.push(balloon);
  }
  return { lines: lines.filter(l => !used.has(l)), balloons };
}

// A balloon belongs to the text that is shaded in its color or that its line leads to.
function anchorBalloons(balloons, lines, shapes) {
  const taken = new Set();
  return balloons.sort((a, b) => a.y - b.y).map(b => {
    const base = { kind: b.label === "comment" ? "comment" : b.label.startsWith("Formatted") ? "format" : b.label.startsWith("Deleted") ? "delete" : b.label.startsWith("Inserted") ? "insert" : "move", author: b.who, boxes: [b.box] };
    if (b.no) base.label = `${b.who}${b.no}`;
    if (base.kind === "delete") base.before = b.text; else if (base.kind === "insert") base.after = b.text; else base.note = b.text;

    // The far end of the connecting line.
    const box = { x0: b.box.x0 - 8, x1: b.box.x1 + 8, y0: b.box.y0 - 8, y1: b.box.y1 + 8 };
    const ends = shapes.filter(s => !s.filled && !s.closed && s.points.length >= 2 && !b.frames.includes(s)).filter(s => s.points.some(p => inside(box, ...p, 4)));
    let tip = null, seen = new Set(ends);
    for (let queue = [...ends]; queue.length;) { // it can be drawn in several pieces
      const s = queue.pop();
      for (const p of s.points) {
        if (p[0] < box.x0 && (!tip || p[0] < tip[0])) tip = p;
        if (p[0] < box.x0) for (const o of shapes) if (!seen.has(o) && !o.filled && !o.closed && o.points.some(q => Math.hypot(q[0] - p[0], q[1] - p[1]) < 3)) { seen.add(o); queue.push(o); }
      }
    }
    const tints = b.frames.filter(f => f.filled).map(f => rgb(f.color)); // the shading can be a little darker or lighter than the balloon
    const similar = c => Math.max(...c) - Math.min(...c) > 8 && tints.some(t => c.every((v, i) => Math.abs(v - t[i]) < 40));
    const shades = rowsOf(shapes.filter(s => s.filled && similar(rgb(s.color)) && !b.frames.includes(s) && s.y1 - s.y0 > 4 && s.x1 < box.x0 + 8))
      .filter(g => !taken.has(g[0]) && textIn(lines, g).text);
    const aim = tip?.[1] ?? b.box.y0;
    const best = shades.sort((p, q) => Math.abs(p.at(-1).y1 - aim) - Math.abs(q.at(-1).y1 - aim))[0];
    if (best) {
      for (const s of best) { taken.add(s); s.used = true; }
      const t = textIn(lines, best);
      return { ...base, target: t.text, pre: t.pre, post: t.post, boxes: [...best.map(plainBox), b.box] };
    }
    const place = tip && placeAt(lines, tip[0], tip[1] - 2);
    const beside = lines.reduce((best, l) => l.x0 < b.box.x0 && (!best || Math.abs(l.y - b.y) < Math.abs(best.y - b.y)) ? l : best, null);
    const line = place ? lines[place.n] : beside && Math.abs(beside.y - b.y) < 40 ? beside : null;
    return line ? { ...base, near: clean(line.text), boxes: tip ? [{ x0: line.x0, x1: line.x1, y0: top(line), y1: bottom(line) }, b.box] : [b.box] } : base;
  });
}

// Lines in the margin that say "something changed here", next to text where no edit was found.
export function findChangeBars(shapes, lines, edits, size) {
  if (!lines.length) return [];
  const x0s = lines.map(l => l.x0).sort((a, b) => a - b), left = x0s[Math.floor(x0s.length * 0.05)];
  const bars = shapes.filter(s => s.x1 - s.x0 < 2.5 && s.y1 - s.y0 > 6 && s.y1 - s.y0 < 0.7 * size.height && s.x1 < left - 4
    && !shapes.some(o => o !== s && o.x1 - o.x0 > 20 && o.y1 - o.y0 < 3 && o.x0 < s.x1 + 3 && o.x1 > s.x0 - 3 && o.y1 > s.y0 - 3 && o.y0 < s.y1 + 3));
  const joined = [];
  for (const b of bars.sort((p, q) => p.y0 - q.y0)) {
    const last = joined.at(-1);
    if (last && b.y0 - last.y1 < 3) last.y1 = Math.max(last.y1, b.y1); else joined.push(plainBox(b));
  }
  return joined.flatMap(b => {
    if (edits.some(e => e.boxes.some(r => r.y0 < b.y1 + 2 && r.y1 > b.y0 - 2))) return [];
    const beside = lines.filter(l => l.y - 0.3 * l.h > b.y0 - 1 && l.y - 0.3 * l.h < b.y1 + 1);
    return beside.length ? [{ kind: "bar", near: clean(beside.map(l => l.text).join(" ")), boxes: [b, ...beside.map(l => ({ x0: l.x0, x1: l.x1, y0: top(l), y1: bottom(l) }))] }] : [];
  });
}

// ---------- Markups added with a PDF program ----------

const SKIP = new Set(["Popup", "Link", "Widget", "Movie", "Screen", "Sound", "3D", "RichMedia", "Watermark", "PrinterMark", "TrapNet"]);
const textOf = v => (typeof v === "string" ? v : v?.str || "").replace(/\r\n?/g, "\n").trim();

export function readMarkups(annotations, notes, lines, base) {
  const list = annotations.filter(a => !SKIP.has(a.subtype) && !(a.annotationFlags & 2));
  const byId = new Map(), made = [];
  const inPage = r => boxOf([apply(base, r[0], r[1]), apply(base, r[2], r[3])]);

  for (const a of list) {
    const drawn = notes.get(a.id) || { glyphs: [], shapes: [] };
    const e = {
      kind: "drawing", author: textOf(a.titleObj), date: pdfDate(a.modificationDate || a.creationDate), note: textOf(a.contentsObj) || textOf(a.richText),
      boxes: [inPage(a.rect)], replies: [], markup: a.subtype, parent: a.inReplyTo, grouped: a.replyType === "Group", state: a.stateModel ? a.state : "",
    };
    if (a.quadPoints?.length) {
      const q = a.quadPoints;
      e.boxes = [];
      for (let i = 0; i + 7 < q.length; i += 8) e.boxes.push(boxOf([0, 2, 4, 6].map(k => apply(base, q[i + k], q[i + k + 1]))));
      const t = textIn(lines, e.boxes);
      e.target = t.text || clean(a.overlaidText || ""); e.pre = t.pre; e.post = t.post;
      if (clean(e.note) === clean(e.target)) e.note = ""; // some programs copy the marked words into the note
    }
    switch (a.subtype) {
      case "StrikeOut": e.kind = "delete"; e.before = e.target; break;
      case "Highlight": e.kind = "highlight"; break;
      case "Underline": case "Squiggly": e.kind = "underline"; break;
      case "Caret": {
        e.kind = "insert"; e.after = e.note; e.note = "";
        const b = e.boxes[0]; at(e, placeAt(lines, (b.x0 + b.x1) / 2, b.y0 + 1)); break;
      }
      case "FreeText": {
        e.kind = "textbox"; e.after = textOf((a.textContent || []).join("\n")) || e.note; e.note = "";
        const box = drawn.glyphs.length ? boxOf(drawn.glyphs.flatMap(g => [[g.x0, g.y - 0.8 * g.h], [g.x1, g.y + 0.2 * g.h]])) : null;
        e.tip = box && tipOf(drawn.shapes, box);
        e.box = box || e.boxes[0];
        // The markup's own area also covers its arrow and much of the page, so outline its two ends.
        if (e.tip) e.boxes = [endOf(e.tip), frameOf(drawn.shapes, box)];
        break;
      }
      case "Text": { e.kind = "note"; const b = e.boxes[0]; nearTo(e, placeAt(lines, b.x0, (b.y0 + b.y1) / 2)); break; }
      case "Line": case "PolyLine": e.kind = "arrow"; e.points = drawn.shapes.flatMap(s => s.points); break;
      case "Stamp": e.kind = "stamp"; e.note ||= textOf(a.name); break;
      case "FileAttachment": e.kind = "note"; e.note = ["Attached file: " + (a.file?.filename || "unnamed"), e.note].filter(Boolean).join("\n"); break;
      case "Redact": e.kind = "delete"; e.before = textIn(lines, e.boxes).text; break;
      default: { const t = textIn(lines, e.boxes); if (t.text.length <= 300) Object.assign(e, { target: t.text, pre: t.pre, post: t.post }); }
    }
    byId.set(a.id, e); made.push(e);
  }

  const gone = new Set();
  for (const e of made) {
    const parent = e.parent && byId.get(e.parent);
    if (!parent || parent === e) continue;
    gone.add(e);
    if (e.state) { if (e.state !== "None" && e.state !== "Unmarked") parent.status = e.state; continue; }
    if (e.grouped) { // "Replace text" is stored as a caret together with a strikeout
      const caret = [parent, e].find(x => x.markup === "Caret"), strike = [parent, e].find(x => x.markup === "StrikeOut");
      if (caret && strike) Object.assign(parent, { kind: "replace", before: strike.before, after: caret.after, boxes: [...strike.boxes, ...caret.boxes], pre: strike.pre, post: strike.post, note: [strike.note, caret.note].filter(n => n && n !== caret.after).join("\n") });
      else { parent.boxes.push(...e.boxes); if (e.note) parent.note = [parent.note, e.note].filter(Boolean).join("\n"); }
    } else parent.replies.push({ text: e.note || e.after || "", author: e.author, date: e.date });
  }

  // An arrow drawn by itself beside a text box shows where the text goes.
  for (const arrow of made.filter(e => e.kind === "arrow" && !gone.has(e))) {
    const box = made.find(e => e.kind === "textbox" && !e.tip && arrow.points.some(p => inside(e.boxes[0], ...p, 14)));
    if (box) { box.tip = farthest(arrow.points, box.box); box.boxes.unshift(endOf(box.tip)); gone.add(arrow); }
    else if (arrow.points.length) nearTo(arrow, placeAt(lines, ...headOf(arrow.points)));
  }
  for (const e of made.filter(e => e.kind === "textbox" && !gone.has(e))) point(e, made.filter(s => s.kind === "delete" && !gone.has(s)), lines, s => gone.add(s));

  return made.filter(e => !gone.has(e)).map(({ parent, grouped, state, points, markup, box, tip, ...e }) => e);

  function at(e, place) { if (place) { e.pre = before(lines, place.n, place.i); e.post = after(lines, place.n, place.i); } }
  function nearTo(e, place) { if (place) e.near = clean(lines[place.n].text); }
}

// Works out what a text box with an arrow points to. If that is struck out, the box replaces it.
function point(e, strikes, lines, take) {
  if (!e.tip) { const b = e.box; const p = placeAt(lines, b.x0, b.y0); if (p) e.near = clean(lines[p.n].text); return; }
  const struck = strikes.filter(s => !s.note && s.boxes.some(b => inside(b, ...e.tip, 9)));
  if (struck.length === 1) {
    const s = struck[0];
    Object.assign(e, { kind: "replace", before: s.before, pre: s.pre, post: s.post, boxes: [...s.boxes, ...e.boxes], author: e.author || s.author });
    take(s);
    return;
  }
  // The tip stops just short of the text, so look a little further in the same direction.
  const mid = [(e.box.x0 + e.box.x1) / 2, (e.box.y0 + e.box.y1) / 2], [x, y] = e.tip, d = Math.hypot(x - mid[0], y - mid[1]) || 1;
  const place = placeAt(lines, x + 1 * (x - mid[0]) / d, y + 4 * (y - mid[1]) / d);
  if (!place) return;
  const text = lines[place.n].text, sign = /^[,.;:!?)]/.test(e.after); // punctuation goes before the space, words after it
  if (sign && text[place.i - 1] === " ") place.i--; else if (!sign && text[place.i] === " ") place.i++;
  e.pre = before(lines, place.n, place.i); e.post = after(lines, place.n, place.i); e.aimed = true;
}

const away = (b, [x, y]) => Math.hypot(Math.max(0, b.x0 - x, x - b.x1), Math.max(0, b.y0 - y, y - b.y1));
const farthest = (points, box) => points.reduce((f, p) => away(box, p) > away(box, f) ? p : f, points[0]);
const endOf = ([x, y]) => ({ x0: x - 7, y0: y - 7, x1: x + 7, y1: y + 7 });
const frameOf = (shapes, box) => plainBox(shapes.filter(s => s.closed && inside(s, (box.x0 + box.x1) / 2, (box.y0 + box.y1) / 2)).sort((a, b) => (b.x1 - b.x0) - (a.x1 - a.x0))[0] || box);
// The end of a callout's arrow: the point farthest from its text, if that is outside the frame around the text.
function tipOf(shapes, box) {
  const points = shapes.flatMap(s => s.points);
  if (!points.length) return null;
  const frame = frameOf(shapes, box), tip = farthest(points, frame);
  return away(frame, tip) > 6 ? tip : null;
}
// The end of a line at which more is drawn has the arrowhead.
function headOf(points) {
  const a = points[0], b = farthest(points, { x0: a[0], x1: a[0], y0: a[1], y1: a[1] }), near = q => points.filter(p => Math.hypot(p[0] - q[0], p[1] - q[1]) < 20).length;
  return near(a) > near(b) ? a : b;
}

// Text boxes and arrows that were printed into the page: colored text in a frame of the same color.
export function findPrintedBoxes({ shapes }, lines, strikes) {
  const edits = [], used = new Set();
  const strokes = shapes.filter(s => !s.filled && s.border && isColored(s.border));
  const isRed = c => { const [r, g, b] = rgb(c); return r > 150 && r - Math.max(g, b) > 90; };
  for (const f of strokes) {
    if (!f.closed || f.points.length < 4 || !isRed(f.border) || f.x1 - f.x0 < 8 || f.y1 - f.y0 < 8) continue;
    const text = lines.filter(l => !used.has(l) && inside(f, l.x0, l.y - 0.3 * l.h, 1) && l.x1 < f.x1 + 2);
    if (!text.length || !text.every(l => l.chars.every(c => !c.t.trim() || isRed(c.color)))) continue;
    text.forEach(l => used.add(l));
    // The arrow can be drawn as several lines that touch each other.
    const near = strokes.filter(s => s !== f && s.border === f.border && !s.closed), chain = [];
    for (let grown = true; grown;) {
      grown = false;
      for (const s of near) if (!chain.includes(s) && s.points.some(p => away(f, p) < 4 || chain.some(c => c.points.some(q => Math.hypot(p[0] - q[0], p[1] - q[1]) < 3)))) { chain.push(s); grown = true; }
    }
    const points = chain.flatMap(s => s.points), tip = points.length ? farthest(points, f) : null;
    edits.push({ kind: "textbox", after: text.map(l => clean(l.text)).join(" "), boxes: [...(tip && away(f, tip) > 6 ? [endOf(tip)] : []), plainBox(f)], box: f, tip: tip && away(f, tip) > 6 ? tip : null });
  }
  const rest = lines.filter(l => !used.has(l));
  for (const e of edits) { point(e, strikes, rest, s => { s.taken = true; }); delete e.box; delete e.tip; }
  return { edits, lines: rest };
}

export function pdfDate(s) {
  const m = /^D?:?(\d{4})(\d\d)?(\d\d)?(\d\d)?(\d\d)?(\d\d)?(?:([+\-Z])(\d\d)?'?(\d\d)?)?/.exec(s || "");
  if (!m || m[1] === "0000") return "";
  const [, y, mo = "01", d = "01", h = "00", mi = "00", se = "00", sign, zh = "00", zm = "00"] = m;
  return `${y}-${mo}-${d}T${h}:${mi}:${se}${!sign ? "" : sign === "Z" ? "Z" : `${sign}${zh}:${zm}`}`;
}
