// Text recognition (OCR) for scanned PDF pages. It runs in the browser like everything else:
// the engine and its English language data are in vendor/ocr, and no page image is sent anywhere.
// Loaded only when a PDF has a scanned page.

const here = path => new URL(path, import.meta.url).href;
const DPI = 300, MAX_PIXELS = 16e6;

// Returns a Map from page number to { lines, height } in the shape that extract.js uses.
export async function recognizePages(pdf, pageNumbers, onProgress) {
  const { default: Tesseract } = await import("./vendor/ocr/tesseract.esm.min.js");
  const queue = [...pageNumbers], result = new Map();
  const count = Math.max(1, Math.min(3, (navigator.hardwareConcurrency || 2) - 1, queue.length));
  onProgress(0);
  const workers = [];
  try {
    for (let i = 0; i < count; i++) {
      const worker = await Tesseract.createWorker("eng", Tesseract.OEM.LSTM_ONLY, {
        workerPath: here("./vendor/ocr/worker.min.js"), workerBlobURL: false,
        corePath: here("./vendor/ocr/tesseract-core-simd-lstm.wasm.js"),
        langPath: here("./vendor/ocr"), cacheMethod: "none",
      });
      workers.push(worker);
      // By default the page is taken for one block of text, which loses headings and table columns.
      await worker.setParameters({ tessedit_pageseg_mode: Tesseract.PSM.AUTO, user_defined_dpi: String(DPI) });
    }
    await Promise.all(workers.map(async worker => {
      for (let n; (n = queue.shift()) !== undefined;) {
        result.set(n, await recognizePage(worker, await pdf.getPage(n)));
        onProgress(result.size);
      }
    }));
  } finally {
    await Promise.all(workers.map(w => w.terminate()));
  }
  return result;
}

async function recognizePage(worker, page) {
  const base = page.getViewport({ scale: 1 });
  const scale = Math.min(DPI / 72, Math.sqrt(MAX_PIXELS / (base.width * base.height)));
  const viewport = page.getViewport({ scale });
  const canvas = document.createElement("canvas");
  canvas.width = Math.ceil(viewport.width); canvas.height = Math.ceil(viewport.height);
  await page.render({ canvas, viewport }).promise;
  page.cleanup();
  const { data } = await worker.recognize(canvas, { rotateAuto: true }, { blocks: true, text: false });
  canvas.width = canvas.height = 0; // frees the memory at once
  return { lines: toLines(data.blocks || [], base.height, scale), height: base.height };
}

function toLines(blocks, pageHeight, scale) {
  const lines = [];
  for (const line of blocks.flatMap(b => b.paragraphs).flatMap(p => p.lines)) {
    const h = (line.rowAttributes?.rowHeight || line.bbox.y1 - line.bbox.y0) / scale;
    let text = "", right = null;
    for (const w of line.words) {
      if (right !== null) text += (w.bbox.x0 - right) / scale > h * 2 ? "\t" : " ";
      text += w.text; right = w.bbox.x1;
    }
    text = text.trim();
    // Dirt and ruled lines come out as stray marks.
    if (!text || !/[\p{L}\p{N}]/u.test(text) && line.confidence < 60) continue;
    text = text.replace(/^[e«°¢©®*]\s+(?=\S)/, "• "); // how a round bullet is usually misread
    lines.push({
      text, h, scan: true, turned: false,
      x: line.bbox.x0 / scale, right: line.bbox.x1 / scale,
      y: pageHeight - (line.baseline.y0 + line.baseline.y1) / 2 / scale,
    });
  }
  // Measured heights vary from line to line. Only a clearly different size means another font size.
  const sorted = lines.map(l => l.h).sort((a, b) => a - b), usual = sorted[sorted.length >> 1];
  for (const l of lines) if (l.h > usual * 0.7 && l.h < usual * 1.35) l.h = usual;
  return lines;
}
