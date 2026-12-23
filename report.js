// Builds the list of differences or edits as an Excel, PDF or Word file.

const x = s => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uE000]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

const para = (text, { bold, color, size } = {}) =>
  `<w:p><w:pPr><w:spacing w:after="60"/></w:pPr><w:r><w:rPr>${bold ? "<w:b/>" : ""}${color ? `<w:color w:val="${color}"/>` : ""}${size ? `<w:sz w:val="${size}"/>` : ""}</w:rPr><w:t xml:space="preserve">${x(text)}</w:t></w:r></w:p>`;

// lines: what stands above the table. columns: six headings. rows: [{ no, type, where, before, after, checked }]
export async function buildReport(report, format) {
  if (format === "xlsx") return buildExcel(report);
  if (format === "pdf") return (await import("./report-pdf.js")).buildPdf(report);
  return buildWord(report);
}

function buildWord({ title, lines, columns, rows }) {
  const widths = [600, 1900, 1900, 4700, 4700, 1100];
  const cell = (i, inner, fill) => `<w:tc><w:tcPr><w:tcW w:w="${widths[i]}" w:type="dxa"/>${fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ""}</w:tcPr>${inner}</w:tc>`;
  const table = `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b)}" w:type="dxa"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(b => `<w:${b} w:val="single" w:sz="4" w:space="0" w:color="BBBBBB"/>`).join("")}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="100" w:type="dxa"/><w:right w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${widths.map(w => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`
    + `<w:tr><w:trPr><w:tblHeader/></w:trPr>${columns.map((h, i) => cell(i, para(h, { bold: true }), "EEEEEE")).join("")}</w:tr>`
    + rows.map(r => `<w:tr><w:trPr><w:cantSplit/></w:trPr>${[para(r.no), para(r.type), para(r.where), para(r.before, { color: "B3151F" }), para(r.after, { color: "1746B8" }), para(r.checked ? "Yes" : "")].map((c, i) => cell(i, c)).join("")}</w:tr>`).join("")
    + "</w:tbl>";
  const body = para(title, { bold: true, size: 36 }) + lines.map(l => para(l)).join("") + table + "<w:p/>";
  const zip = new JSZip();
  zip.file("[Content_Types].xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
  zip.file("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
  zip.file("word/_rels/document.xml.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  zip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="20"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`);
  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${body}<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/><w:pgMar w:top="1000" w:right="960" w:bottom="1000" w:left="960" w:header="500" w:footer="500" w:gutter="0"/></w:sectPr></w:body></w:document>`);
  return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
}

// Two sheets: the list, which can be sorted and filtered, and what the list was made from.
function buildExcel({ title, lines, columns, rows }) {
  const S = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"', R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", P = "http://schemas.openxmlformats.org/package/2006";
  const xml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
  // Written as text, never as a formula. A cell holds at most 32,767 characters, and _x000A_ would be read as a code.
  const text = (ref, s, style) => {
    s = String(s ?? "").replace(/_(?=x[0-9A-Fa-f]{4}_)/g, "_x005F_");
    if (s.length > 32000) s = s.slice(0, 32000) + "…";
    return s ? `<c r="${ref}" s="${style}" t="inlineStr"><is><t xml:space="preserve">${x(s)}</t></is></c>` : `<c r="${ref}" s="${style}"/>`;
  };
  const letters = "ABCDEF", styles = [2, 2, 2, 3, 4, 2]; // see cellXfs below
  const list = `<row r="1">${columns.map((c, i) => text(letters[i] + 1, c, 1)).join("")}</row>` + rows.map((r, n) => {
    const at = n + 2;
    return `<row r="${at}"><c r="A${at}" s="2"><v>${r.no}</v></c>${[r.type, r.where, r.before, r.after, r.checked ? "Yes" : ""].map((v, i) => text(letters[i + 1] + at, v, styles[i + 1])).join("")}</row>`;
  }).join("");
  const range = `A1:F${rows.length + 1}`, widths = [6, 26, 22, 60, 60, 11];
  const zip = new JSZip();
  zip.file("[Content_Types].xml", `${xml}<Types xmlns="${P}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`);
  zip.file("_rels/.rels", `${xml}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file("xl/_rels/workbook.xml.rels", `${xml}<Relationships xmlns="${P}/relationships"><Relationship Id="rId1" Type="${R}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${R}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="${R}/styles" Target="styles.xml"/></Relationships>`);
  zip.file("xl/workbook.xml", `${xml}<workbook ${S} xmlns:r="${R}"><sheets><sheet name="${x(title)}" sheetId="1" r:id="rId1"/><sheet name="About" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">'${x(title)}'!$A$1:$F$${rows.length + 1}</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">'${x(title)}'!$1:$1</definedName></definedNames></workbook>`);
  const font = (more = "") => `<font>${more}<sz val="11"/><name val="Calibri"/><family val="2"/></font>`;
  const xf = (f, fill = 0) => `<xf numFmtId="0" fontId="${f}" fillId="${fill}" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>`;
  zip.file("xl/styles.xml", `${xml}<styleSheet ${S}><fonts count="4">${font()}${font("<b/>")}<font><sz val="11"/><color rgb="FFB3151F"/><name val="Calibri"/><family val="2"/></font><font><sz val="11"/><color rgb="FF1746B8"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFEEEEEE"/><bgColor indexed="64"/></patternFill></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${xf(1, 2)}${xf(0)}${xf(2)}${xf(3)}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`);
  zip.file("xl/worksheets/sheet1.xml", `${xml}<worksheet ${S}><sheetPr><pageSetUpPr fitToPage="1"/></sheetPr><sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>${widths.map((w, i) => `<col min="${i + 1}" max="${i + 1}" width="${w}" customWidth="1"/>`).join("")}</cols><sheetData>${list}</sheetData><autoFilter ref="${range}"/><pageSetup orientation="landscape" fitToWidth="1" fitToHeight="0"/></worksheet>`);
  zip.file("xl/worksheets/sheet2.xml", `${xml}<worksheet ${S}><cols><col min="1" max="1" width="110" customWidth="1"/></cols><sheetData>${[title, ...lines].map((l, i) => `<row r="${i + 1}">${text("A" + (i + 1), l, i ? 2 : 1)}</row>`).join("")}</sheetData></worksheet>`);
  return zip.generateAsync({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", compression: "DEFLATE" });
}
