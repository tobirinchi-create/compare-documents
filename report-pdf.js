import { PDFDocument, rgb } from "./vendor/report/pdf-lib.esm.min.js";
import "./vendor/report/fontkit.umd.min.js"; // sets window.fontkit

// Builds the list of differences or edits as a PDF. Loaded only when a PDF is asked for.
// The font is put into the file, so accents, Greek, Cyrillic and proofreading signs show everywhere.

const WIDTH = 842, HEIGHT = 595, MARGIN = 40, SIZE = 9, LINE = 12.5, PAD = 5; // A4 on its side, in points
const COLUMNS = [30, 98, 98, 240, 240, 56];
const INK = rgb(0.09, 0.09, 0.1), SOFT = rgb(0.4, 0.4, 0.43), RULE = rgb(0.75, 0.75, 0.77), HEAD = rgb(0.93, 0.93, 0.94);
const RED = rgb(0.7, 0.08, 0.12), BLUE = rgb(0.09, 0.27, 0.72);

export async function buildPdf({ title, lines, columns, rows }) {
  const pdf = await PDFDocument.create();
  pdf.registerFontkit(window.fontkit);
  const load = async name => {
    const r = await fetch(new URL(`./vendor/report/${name}.ttf`, import.meta.url));
    if (!r.ok) throw new Error(`The font could not be loaded (${r.status})`);
    return pdf.embedFont(await r.arrayBuffer(), { subset: true });
  };
  const [plain, bold] = await Promise.all([load("DejaVuSansCondensed"), load("DejaVuSansCondensed-Bold")]);
  pdf.setTitle(title); pdf.setCreator("Compare documents");

  const known = new Set(plain.getCharacterSet());
  let missing = false;
  const clean = s => [...String(s).normalize("NFC").replace(/[\t\u2000-\u200A\u202F]/g, " ").replace(/[\u0000-\u0009\u000B-\u001F\u200B-\u200F\u2028-\u202E\uFEFF\uE000]/g, "")]
    .map(c => c === "\n" || known.has(c.codePointAt(0)) ? c : (missing = true, "▯")).join("");

  const widths = new Map([[plain, new Map()], [bold, new Map()]]); // of single characters, for size 1
  const measure = (s, font) => {
    let w = 0;
    for (const c of s) {
      if (!widths.get(font).has(c)) widths.get(font).set(c, font.widthOfTextAtSize(c, 1));
      w += widths.get(font).get(c);
    }
    return w;
  };
  const wrap = (text, width, size = SIZE, font = plain) => {
    const out = [];
    for (const paragraph of clean(text).split("\n")) {
      let line = "";
      for (let word of paragraph.match(/\s*\S+|\s+$/g) || [""]) {
        if (line && measure(line + word, font) * size > width) { out.push(line); line = ""; word = word.trimStart(); }
        while (measure(word, font) * size > width) { // a word longer than the column
          let n = 1;
          const chars = [...word];
          while (n < chars.length && measure(chars.slice(0, n + 1).join(""), font) * size <= width) n++;
          if (n >= chars.length) break;
          out.push(chars.slice(0, n).join("")); word = chars.slice(n).join("");
        }
        line += word;
      }
      out.push(line);
    }
    return out;
  };

  const body = rows.map(r => [r.no, r.type, r.where, r.before, r.after, r.checked ? "Yes" : ""].map((t, i) => wrap(t ?? "", COLUMNS[i] - 2 * PAD)));
  const top = lines.map(l => wrap(l, WIDTH - 2 * MARGIN));
  if (missing) top.push(wrap("Some characters are not in this PDF’s font and are shown as ▯. The Excel and Word reports have them.", WIDTH - 2 * MARGIN));

  let page, y;
  const write = (text, x, at, { font = plain, size = SIZE, color = INK } = {}) => { if (text) page.drawText(text, { x, y: at, size, font, color }); };
  const newPage = () => { page = pdf.addPage([WIDTH, HEIGHT]); y = HEIGHT - MARGIN; };
  const heads = columns.map((c, i) => wrap(c, COLUMNS[i] - 2 * PAD, SIZE, bold)), colors = [INK, INK, INK, RED, BLUE, INK];

  // Draws one row, or as much of it as fits, and returns the lines that are left.
  const drawRow = (cells, look = {}) => {
    const fits = Math.max(1, Math.floor((y - MARGIN - 2 * PAD) / LINE)), n = Math.min(fits, Math.max(...cells.map(c => c.length)));
    const height = n * LINE + 2 * PAD;
    let x = MARGIN;
    cells.forEach((c, i) => {
      page.drawRectangle({ x, y: y - height, width: COLUMNS[i], height, borderColor: RULE, borderWidth: 0.5, color: look.fill });
      c.slice(0, n).forEach((l, k) => write(l, x + PAD, y - PAD - SIZE - k * LINE, { font: look.font, color: colors[i] && !look.fill ? colors[i] : INK }));
      x += COLUMNS[i];
    });
    y -= height;
    const rest = cells.map(c => c.slice(n));
    return rest.some(c => c.length) ? rest : null;
  };
  const drawHead = () => drawRow(heads, { font: bold, fill: HEAD });

  newPage();
  write(clean(title), MARGIN, y - 18, { font: bold, size: 18 });
  y -= 36;
  for (const l of top.flat()) { if (y < MARGIN + LINE) newPage(); write(l, MARGIN, y - SIZE); y -= LINE; }
  y -= 10;
  if (y < MARGIN + 80) newPage();
  drawHead();
  const full = HEIGHT - 2 * MARGIN - 40;
  for (let cells of body) {
    const height = Math.max(...cells.map(c => c.length)) * LINE + 2 * PAD;
    if (height > y - MARGIN && (height < full || y - MARGIN < 60)) { newPage(); drawHead(); }
    while ((cells = drawRow(cells))) { newPage(); drawHead(); }
  }
  pdf.getPages().forEach((p, i, all) => {
    const text = `Page ${i + 1} of ${all.length}`;
    p.drawText(text, { x: WIDTH - MARGIN - measure(text, plain) * 8, y: 22, size: 8, font: plain, color: SOFT });
  });
  return new Blob([await pdf.save()], { type: "application/pdf" });
}
