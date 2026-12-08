export async function parseText(file) {
  const raw = await file.text();
  const lines = raw.split(/\r?\n/);

  return {
    kind: "sections",
    fileName: file.name,
    formatLabel: `Teks (${file.name.split(".").pop().toUpperCase()})`,
    sections: [
      {
        title: "Isi File Teks",
        lines
      }
    ]
  };
}