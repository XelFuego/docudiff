pdfjsLib.GlobalWorkerOptions.workerSrc =
  "https://cdn.jsdelivr.net/npm/pdfjs-dist@3.11.174/build/pdf.worker.min.js";

export async function parsePdf(file) {
  const buffer = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
  const sections = [];

  for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
    const page = await pdf.getPage(pageNum);
    const content = await page.getTextContent();

    // Kelompokkan teks berdasarkan posisi vertikal (koordinat Y) agar tiap baris rapi
    const lines = [];
    let currentLine = [];
    let lastY = null;

    for (const item of content.items) {
      const text = item.str;
      if (!text || !text.trim()) continue;

      const y = item.transform ? item.transform[5] : 0;
      if (lastY !== null && Math.abs(y - lastY) > 4) {
        lines.push(currentLine.join(" ").trim());
        currentLine = [];
      }
      currentLine.push(text.trim());
      lastY = y;
    }

    if (currentLine.length > 0) {
      lines.push(currentLine.join(" ").trim());
    }

    sections.push({
      title: `Halaman ${pageNum}`,
      lines: lines.filter(Boolean)
    });
  }

  return {
    kind: "sections",
    fileName: file.name,
    formatLabel: "PDF (.pdf)",
    sections
  };
}