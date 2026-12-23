# Compare two documents

A web page for proofreaders. Add an original and a revised document and see every difference side by side.
Everything runs in the browser, so the documents are never uploaded.

- **Files:** Word (`.docx`), PDF, including scans in English, and plain text, in any combination.
- **Finds:** changed, added, deleted and moved text; numbers; punctuation; capital letters; spacing and
  paragraph breaks.
- **Also finds changes of look:** bold, italic, underline, strikethrough, superscript, font, size, color,
  highlight, alignment, indents, line spacing, and space before and after paragraphs. The same change to many
  whole paragraphs is listed once.
- **Also compares:** automatic list numbers, tables, headers and footers, footnotes, endnotes and text boxes.
- **Review:** step through with the arrows (or `J` / `K`), tick off with `C`, filter by type, choose what to
  ignore, and download the list as a Word file.

## Limits

- Scanned pages are read with text recognition (OCR), which can misread characters. Check differences marked
  "(scan)" against the page. Only English is included, and handwriting is not read.
- A PDF does not store everything a Word file does. With a PDF on either side, only font, size, bold, italic and
  alignment are compared, and alignment is worked out from the lines, so it is left out where it is unclear.
  Scans and text files have no formatting to compare.
- From a Word table style, only the text of the whole table and of its first and last rows and columns is read.
- Pictures, comments and filled-in PDF form fields are not compared. The page says so when it finds them.
- Tracked changes in a Word file are read as if they were all accepted.
- Old `.doc` files must be saved as `.docx` first.

## Run it

Browsers only load the page's modules from a web address, so opening `index.html` as a file does not work.

    python3 -m http.server 8000

Then open <http://localhost:8000>. The live version is at <https://tobirinchi-create.github.io/compare-documents/>.

Tests for the comparison itself: `npm test` (Node 22 or later, nothing to install).

## Files

- `extract.js` reads each file into paragraphs
- `ocr.js` reads scanned PDF pages, and loads only when there are any
- `compare.js` finds the differences
- `formats.js` says which properties of text and paragraphs are compared, and how they are worded
- `app.js`, `index.html`, `styles.css` are the page
- `report.js` writes the Word report
- `vendor/` holds [PDF.js](https://github.com/mozilla/pdf.js) 6.5.438 and [JSZip](https://github.com/Stuk/jszip) 3.10.1,
  and [Tesseract.js](https://github.com/naptha/tesseract.js) 7.0.0 with its English data
