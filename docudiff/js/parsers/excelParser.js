export async function parseExcel(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array" });
  const sheets = {};

  workbook.SheetNames.forEach((name) => {
    const ws = workbook.Sheets[name];
    sheets[name] = XLSX.utils.sheet_to_json(ws, {
      header: 1,
      defval: ""
    });
  });

  return {
    kind: "spreadsheet",
    fileName: file.name,
    formatLabel: "Excel / Spreadsheet",
    sheets
  };
}