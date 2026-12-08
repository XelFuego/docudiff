import { parseExcel } from "./parsers/excelParser.js";
import { parseWord } from "./parsers/wordParser.js";
import { parsePdf } from "./parsers/pdfParser.js";
import { parsePptx } from "./parsers/pptParser.js";
import { parseText } from "./parsers/textParser.js";
import { compareDocuments, colIndexToLetter } from "./diffEngine.js";

const state = {
  oldFile: null,
  newFile: null,
  parsedOld: null,
  parsedNew: null,
  lastDiff: null,
  viewMode: "inline",
  navTargets: [],
  navIndex: -1
};

const els = {
  dropOld: document.getElementById("dropOld"),
  dropNew: document.getElementById("dropNew"),
  fileOld: document.getElementById("fileOld"),
  fileNew: document.getElementById("fileNew"),
  infoOld: document.getElementById("infoOld"),
  infoNew: document.getElementById("infoNew"),
  btnSwap: document.getElementById("btnSwap"),
  btnCompare: document.getElementById("btnCompare"),
  btnClear: document.getElementById("btnClear"),
  btnDemoExcel: document.getElementById("btnDemoExcel"),
  btnDemoDoc: document.getElementById("btnDemoDoc"),
  btnExportCsv: document.getElementById("btnExportCsv"),
  btnPrintPdf: document.getElementById("btnPrintPdf"),
  docViewGroup: document.getElementById("docViewGroup"),
  viewModeGroup: document.getElementById("viewModeGroup"),
  excelToolsGroup: document.getElementById("excelToolsGroup"),
  keyColSelect: document.getElementById("keyColSelect"),
  optCheckFormula: document.getElementById("optCheckFormula"),
  optOnlyChanged: document.getElementById("optOnlyChanged"),
  optIgnoreSpace: document.getElementById("optIgnoreSpace"),
  optIgnoreCase: document.getElementById("optIgnoreCase"),
  searchInput: document.getElementById("searchInput"),
  statusBox: document.getElementById("statusBox"),
  summaryBar: document.getElementById("summaryBar"),
  resultArea: document.getElementById("resultArea"),
  printMeta: document.getElementById("printMeta"),
  printStats: document.getElementById("printStats"),
  changeNav: document.getElementById("changeNav"),
  btnPrevChange: document.getElementById("btnPrevChange"),
  btnNextChange: document.getElementById("btnNextChange"),
  changeCounter: document.getElementById("changeCounter"),
  btnCoffee: document.getElementById("btnCoffee"),
  coffeeModal: document.getElementById("coffeeModal"),
  btnCloseModal: document.getElementById("btnCloseModal")
};

function showStatus(msg, isError = false) {
  els.statusBox.textContent = msg;
  els.statusBox.classList.toggle("status-error", isError);
  els.statusBox.classList.remove("hidden");
}

function getOptions() {
  return {
    viewMode: state.viewMode,
    keyCol: els.keyColSelect.value,
    checkFormula: els.optCheckFormula.checked,
    onlyChanged: els.optOnlyChanged.checked,
    ignoreSpace: els.optIgnoreSpace.checked,
    ignoreCase: els.optIgnoreCase.checked
  };
}

function populateKeyColumns() {
  const isExcel =
    state.parsedOld?.kind === "spreadsheet" && state.parsedNew?.kind === "spreadsheet";

  els.excelToolsGroup.classList.toggle("hidden", !isExcel);
  els.docViewGroup.classList.toggle("hidden", isExcel);

  if (!isExcel) return;

  const firstSheetName =
    Object.keys(state.parsedNew.sheets)[0] || Object.keys(state.parsedOld.sheets)[0];
  const sampleRows =
    state.parsedNew.sheets[firstSheetName] || state.parsedOld.sheets[firstSheetName] || [];
  const headerRow = sampleRows[0] || [];
  const colCount = Math.max(headerRow.length, 6);

  const currentVal = els.keyColSelect.value;
  let optsHtml = `<option value="-1">Urutan Baris (Default)</option>`;

  for (let c = 0; c < colCount; c++) {
    const letter = colIndexToLetter(c);
    const headerLabel = headerRow[c]?.v ? ` — ${headerRow[c].v}` : "";
    optsHtml += `<option value="${c}">Kolom ${letter}${headerLabel}</option>`;
  }

  els.keyColSelect.innerHTML = optsHtml;
  if ([...els.keyColSelect.options].some((o) => o.value === currentVal)) {
    els.keyColSelect.value = currentVal;
  }
}

function refreshChangeNavigator() {
  state.navTargets = Array.from(els.resultArea.querySelectorAll(".diff-target")).filter(
    (el) => !el.closest(".hidden")
  );
  state.navIndex = -1;

  if (state.navTargets.length === 0) {
    els.changeNav.classList.add("hidden");
  } else {
    els.changeNav.classList.remove("hidden");
    els.changeCounter.textContent = `0 / ${state.navTargets.length} Perubahan`;
  }
}

function jumpToChange(step) {
  if (state.navTargets.length === 0) return;

  state.navTargets.forEach((el) => el.classList.remove("active-diff-target"));

  if (state.navIndex === -1) {
    state.navIndex = step > 0 ? 0 : state.navTargets.length - 1;
  } else {
    state.navIndex = (state.navIndex + step + state.navTargets.length) % state.navTargets.length;
  }

  const target = state.navTargets[state.navIndex];
  target.classList.add("active-diff-target");
  target.scrollIntoView({ behavior: "smooth", block: "center" });
  els.changeCounter.textContent = `${state.navIndex + 1} / ${state.navTargets.length} Perubahan`;
}

function applySearchFilter() {
  const query = els.searchInput.value.trim().toLowerCase();
  const rows = els.resultArea.querySelectorAll("[data-searchable='1']");

  rows.forEach((row) => {
    if (!query) {
      row.classList.remove("hidden");
    } else {
      const match = row.textContent.toLowerCase().includes(query);
      row.classList.toggle("hidden", !match);
    }
  });

  refreshChangeNavigator();
}

function renderComparison() {
  if (!state.parsedOld || !state.parsedNew) return;

  populateKeyColumns();
  const result = compareDocuments(state.parsedOld, state.parsedNew, getOptions());
  state.lastDiff = result;

  els.summaryBar.innerHTML = result.stats
    .map(
      (s) => `
      <div class="stat-card ${s.cls}">
        <div class="stat-value">${s.value}</div>
        <div class="stat-label">${s.label}</div>
      </div>
    `
    )
    .join("");
  els.summaryBar.classList.remove("hidden");

  els.resultArea.innerHTML = result.html;
  els.resultArea.classList.remove("hidden");

  els.btnExportCsv.classList.toggle("hidden", result.changes.length === 0);
  els.btnPrintPdf.classList.remove("hidden");

  // Siapkan header cetak PDF
  const nowStr = new Date().toLocaleString("id-ID");
  els.printMeta.textContent = `File Lama: ${state.parsedOld.fileName} | File Baru: ${state.parsedNew.fileName} | Dicetak: ${nowStr}`;
  els.printStats.innerHTML = result.stats
    .map((s) => `<span>${s.label}: ${s.value}</span>`)
    .join("");

  applySearchFilter();
}

async function parseFile(file) {
  const ext = file.name.split(".").pop().toLowerCase();
  switch (ext) {
    case "xlsx":
    case "xls":
    case "csv":
      return parseExcel(file);
    case "docx":
      return parseWord(file);
    case "pdf":
      return parsePdf(file);
    case "pptx":
      return parsePptx(file);
    case "txt":
    case "md":
    case "json":
    case "xml":
    case "log":
      return parseText(file);
    default:
      throw new Error(`Format .${ext} belum didukung. Gunakan Excel, Word, PDF, PowerPoint, atau Teks.`);
  }
}

function updateFileLabels() {
  if (state.oldFile) {
    els.infoOld.textContent = `✅ ${state.oldFile.name} (${(state.oldFile.size / 1024).toFixed(1)} KB)`;
  } else if (state.parsedOld) {
    els.infoOld.textContent = `📊 ${state.parsedOld.fileName}`;
  } else {
    els.infoOld.textContent = "Belum ada file dipilih";
  }

  if (state.newFile) {
    els.infoNew.textContent = `✅ ${state.newFile.name} (${(state.newFile.size / 1024).toFixed(1)} KB)`;
  } else if (state.parsedNew) {
    els.infoNew.textContent = `📊 ${state.parsedNew.fileName}`;
  } else {
    els.infoNew.textContent = "Belum ada file dipilih";
  }

  els.btnCompare.disabled = !(state.oldFile && state.newFile);
}

function handleFilePick(side, file) {
  if (!file) return;
  if (side === "old") {
    state.oldFile = file;
    state.parsedOld = null;
  } else {
    state.newFile = file;
    state.parsedNew = null;
  }
  updateFileLabels();
}

function bindDropzone(zoneEl, inputEl, side) {
  zoneEl.addEventListener("click", () => inputEl.click());
  inputEl.addEventListener("change", (e) => handleFilePick(side, e.target.files?.[0]));

  zoneEl.addEventListener("dragover", (e) => {
    e.preventDefault();
    zoneEl.classList.add("dragover");
  });

  zoneEl.addEventListener("dragleave", () => {
    zoneEl.classList.remove("dragover");
  });

  zoneEl.addEventListener("drop", (e) => {
    e.preventDefault();
    zoneEl.classList.remove("dragover");
    handleFilePick(side, e.dataTransfer.files?.[0]);
  });
}

// Tombol Tukar Posisi File Lama <-> Baru
els.btnSwap.addEventListener("click", () => {
  [state.oldFile, state.newFile] = [state.newFile, state.oldFile];
  [state.parsedOld, state.parsedNew] = [state.parsedNew, state.parsedOld];
  updateFileLabels();

  if (state.parsedOld && state.parsedNew) {
    renderComparison();
    showStatus("Posisi File Lama dan File Baru berhasil ditukar.");
  }
});

els.btnCompare.addEventListener("click", async () => {
  try {
    showStatus("Sedang membaca dan menganalisis perbedaan dokumen...");
    els.btnCompare.disabled = true;

    const [oldDoc, newDoc] = await Promise.all([
      parseFile(state.oldFile),
      parseFile(state.newFile)
    ]);

    state.parsedOld = oldDoc;
    state.parsedNew = newDoc;
    els.keyColSelect.value = "-1";
    renderComparison();

    showStatus(`Selesai membandingkan ${oldDoc.fileName} vs ${newDoc.fileName}.`);
  } catch (err) {
    showStatus(err.message || "Gagal memproses file. Pastikan file tidak terkunci password.", true);
  } finally {
    els.btnCompare.disabled = !(state.oldFile && state.newFile);
  }
});

// Demo Excel (Sudah termasuk contoh baris disisipkan + perubahan rumus)
els.btnDemoExcel.addEventListener("click", () => {
  state.oldFile = null;
  state.newFile = null;
  els.btnCompare.disabled = true;

  state.parsedOld = {
    kind: "spreadsheet",
    fileName: "Laporan_Anggaran_Q3.xlsx",
    formatLabel: "Excel",
    sheets: {
      "Rekap Divisi": [
        [{ v: "Kode" }, { v: "Divisi" }, { v: "Anggaran" }, { v: "Realisasi" }, { v: "Sisa" }],
        [{ v: "D-01" }, { v: "Operasional" }, { v: "15000000" }, { v: "14200000" }, { v: "800000", f: "C2-D2" }],
        [{ v: "D-02" }, { v: "Pemasaran" }, { v: "12000000" }, { v: "11500000" }, { v: "500000", f: "C3-D3" }],
        [{ v: "D-03" }, { v: "IT & Jaringan" }, { v: "20000000" }, { v: "18000000" }, { v: "2000000", f: "C4-D4" }]
      ]
    }
  };

  state.parsedNew = {
    kind: "spreadsheet",
    fileName: "Laporan_Anggaran_Q3_Revisi.xlsx",
    formatLabel: "Excel",
    sheets: {
      "Rekap Divisi": [
        [{ v: "Kode" }, { v: "Divisi" }, { v: "Anggaran" }, { v: "Realisasi" }, { v: "Sisa" }],
        [{ v: "D-01" }, { v: "Operasional" }, { v: "15000000" }, { v: "14200000" }, { v: "800000", f: "C2-D2" }],
        [{ v: "D-04" }, { v: "HR & Pelatihan" }, { v: "8000000" }, { v: "7500000" }, { v: "500000", f: "C3-D3" }],
        [{ v: "D-02" }, { v: "Pemasaran" }, { v: "13500000" }, { v: "13100000" }, { v: "400000", f: "" }],
        [{ v: "D-03" }, { v: "IT & Jaringan" }, { v: "20000000" }, { v: "19500000" }, { v: "500000", f: "C5-D5" }]
      ]
    }
  };

  updateFileLabels();
  els.keyColSelect.value = "0";
  renderComparison();
  showStatus("Mode Demo Excel aktif! Baris D-04 disisipkan di tengah & rumus pada D-02 diubah menjadi angka manual.");
});

// Demo Dokumen / Slide
els.btnDemoDoc.addEventListener("click", () => {
  state.oldFile = null;
  state.newFile = null;
  els.btnCompare.disabled = true;

  state.parsedOld = {
    kind: "sections",
    fileName: "Proposal_Kerjasama_v1.pptx",
    formatLabel: "PowerPoint",
    sections: [
      {
        title: "Slide 1 — Ringkasan Proyek",
        lines: [
          "Sistem Digitalisasi Arsip Administrasi Kantor",
          "Target implementasi selesai dalam waktu 6 minggu kerja.",
          "Anggaran estimasi sebesar Rp 25.000.000."
        ]
      },
      {
        title: "Slide 2 — Ruang Lingkup",
        lines: [
          "Pembuatan database arsip surat masuk dan keluar.",
          "Pelatihan staf administrasi selama 2 hari."
        ]
      }
    ]
  };

  state.parsedNew = {
    kind: "sections",
    fileName: "Proposal_Kerjasama_Final.pptx",
    formatLabel: "PowerPoint",
    sections: [
      {
        title: "Slide 1 — Ringkasan Proyek",
        lines: [
          "Sistem Digitalisasi Arsip Administrasi Kantor",
          "Target implementasi selesai dalam waktu 4 minggu kerja.",
          "Anggaran estimasi sebesar Rp 22.500.000."
        ]
      },
      {
        title: "Slide 2 — Ruang Lingkup",
        lines: [
          "Pembuatan database arsip surat masuk dan keluar.",
          "Pelatihan staf administrasi selama 3 hari.",
          "Garansi pemeliharaan sistem gratis selama 6 bulan."
        ]
      }
    ]
  };

  updateFileLabels();
  renderComparison();
  showStatus("Mode Demo Dokumen aktif! Coba klik 'Berdampingan' atau gunakan tombol ↑ ↓ di pojok kanan bawah.");
});

// Export CSV & Cetak PDF
els.btnExportCsv.addEventListener("click", () => {
  if (!state.lastDiff || state.lastDiff.changes.length === 0) return;

  const header = ["Lokasi", "Status Perubahan", "Nilai Lama", "Nilai Baru"];
  const rows = state.lastDiff.changes.map((c) => [
    `"${c.location.replaceAll('"', '""')}"`,
    `"${c.type}"`,
    `"${c.oldValue.replaceAll('"', '""')}"`,
    `"${c.newValue.replaceAll('"', '""')}"`
  ]);

  const csvContent = "\uFEFF" + [header.join(","), ...rows.map((r) => r.join(","))].join("\n");
  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);

  const a = document.createElement("a");
  a.href = url;
  a.download = "Laporan_Perubahan_DocuDiff.csv";
  a.click();
  URL.revokeObjectURL(url);
});

els.btnPrintPdf.addEventListener("click", () => {
  window.print();
});

// Event Toolbar & Navigasi Perubahan
els.viewModeGroup.addEventListener("click", (e) => {
  const btn = e.target.closest(".seg-btn");
  if (!btn) return;
  els.viewModeGroup.querySelectorAll(".seg-btn").forEach((b) => b.classList.remove("active"));
  btn.classList.add("active");
  state.viewMode = btn.dataset.mode;
  renderComparison();
});

[
  els.keyColSelect,
  els.optCheckFormula,
  els.optOnlyChanged,
  els.optIgnoreSpace,
  els.optIgnoreCase
].forEach((control) => {
  control.addEventListener("change", renderComparison);
});

els.searchInput.addEventListener("input", applySearchFilter);
els.btnPrevChange.addEventListener("click", () => jumpToChange(-1));
els.btnNextChange.addEventListener("click", () => jumpToChange(1));

document.addEventListener("keydown", (e) => {
  if (e.altKey && e.key === "ArrowDown") {
    e.preventDefault();
    jumpToChange(1);
  } else if (e.altKey && e.key === "ArrowUp") {
    e.preventDefault();
    jumpToChange(-1);
  } else if (e.key === "Escape" && !els.coffeeModal.classList.contains("hidden")) {
    els.coffeeModal.classList.add("hidden");
  }
});

// Modal Traktir Kopi
els.btnCoffee.addEventListener("click", () => {
  els.coffeeModal.classList.remove("hidden");
});

els.btnCloseModal.addEventListener("click", () => {
  els.coffeeModal.classList.add("hidden");
});

els.coffeeModal.addEventListener("click", (e) => {
  if (e.target === els.coffeeModal) {
    els.coffeeModal.classList.add("hidden");
  }
});

// Reset Semua
els.btnClear.addEventListener("click", () => {
  state.oldFile = null;
  state.newFile = null;
  state.parsedOld = null;
  state.parsedNew = null;
  state.lastDiff = null;
  state.navTargets = [];
  state.navIndex = -1;

  els.fileOld.value = "";
  els.fileNew.value = "";
  els.searchInput.value = "";
  updateFileLabels();

  els.statusBox.classList.add("hidden");
  els.summaryBar.classList.add("hidden");
  els.resultArea.classList.add("hidden");
  els.btnExportCsv.classList.add("hidden");
  els.btnPrintPdf.classList.add("hidden");
  els.excelToolsGroup.classList.add("hidden");
  els.docViewGroup.classList.remove("hidden");
  els.changeNav.classList.add("hidden");
  els.resultArea.innerHTML = "";
});

bindDropzone(els.dropOld, els.fileOld, "old");
bindDropzone(els.dropNew, els.fileNew, "new");
