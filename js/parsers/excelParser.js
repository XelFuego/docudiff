export async function parseExcel(file) {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: "array", cellFormula: true });
  const sheets = {};

  workbook.SheetNames.forEach((name) => {
    const ws = workbook.Sheets[name];
    if (!ws || !ws["!ref"]) {
      sheets[name] = [];
      return;
    }

    const range = XLSX.utils.decode_range(ws["!ref"]);
    const rows = [];

    for (let r = 0; r <= range.e.r; r++) {
      const row = [];
      for (let c = 0; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) {
          row.push({ v: "", f: "" });
        } else {
          const val = cell.v !== undefined && cell.v !== null ? String(cell.v) : "";
          const formula = cell.f ? String(cell.f) : "";
          row.push({ v: val, f: formula });
        }
      }
      rows.push(row);
    }

    sheets[name] = rows;
  });

  return {
    kind: "spreadsheet",
    fileName: file.name,
    formatLabel: "Excel / Spreadsheet",
    sheets
  };
}
