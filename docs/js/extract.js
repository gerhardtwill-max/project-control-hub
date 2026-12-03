// Read text out of contract files in the add-in itself (nothing is uploaded except to the AI).

export async function readFileText(file) {
  const name = file.name.toLowerCase();
  if (name.endsWith(".pdf")) return readPdf(file);
  if (name.endsWith(".docx")) return readDocx(file);
  if (name.endsWith(".txt") || name.endsWith(".md")) return file.text();
  throw new Error(`${file.name}: only PDF, Word (.docx) and text files can be read.`);
}

async function readPdf(file) {
  const pdfjs = await import("../vendor/pdf.min.mjs?b=mx7k5am8");
  pdfjs.GlobalWorkerOptions.workerSrc = new URL("../vendor/pdf.worker.min.mjs", import.meta.url).href;
  const doc = await pdfjs.getDocument({ data: await file.arrayBuffer() }).promise;
  const pages = [];
  for (let i = 1; i <= doc.numPages; i++) {
    const page = await doc.getPage(i);
    const content = await page.getTextContent();
    pages.push(`[Page ${i}]\n` + content.items.map((it) => it.str + (it.hasEOL ? "\n" : " ")).join(""));
  }
  const text = pages.join("\n\n");
  if (text.replace(/\[Page \d+\]|\s/g, "").length < 200) {
    throw new Error(`${file.name} seems to be a scanned image with no readable text. Run it through OCR (for example in Adobe Acrobat) and try again.`);
  }
  return text;
}

async function readDocx(file) {
  if (!window.mammoth) {
    await new Promise((resolve, reject) => {
      const s = document.createElement("script");
      s.src = new URL("../vendor/mammoth.browser.min.js", import.meta.url).href;
      s.onload = resolve;
      s.onerror = () => reject(new Error("Could not load the Word reader."));
      document.head.appendChild(s);
    });
  }
  const out = await window.mammoth.extractRawText({ arrayBuffer: await file.arrayBuffer() });
  return out.value;
}
