export async function parseWord(file) {
  const buffer = await file.arrayBuffer();
  const result = await mammoth.extractRawText({ arrayBuffer: buffer });
  const raw = result.value || "";
  const lines = raw
    .split(/\r?\n+/)
    .map((line) => line.trim())
    .filter(Boolean);

  return {
    kind: "sections",
    fileName: file.name,
    formatLabel: "Word (.docx)",
    sections: [
      {
        title: "Konten Dokumen Word",
        lines
      }
    ]
  };
}