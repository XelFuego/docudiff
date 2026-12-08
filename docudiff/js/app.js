import { parseExcel } from "./parsers/excelParser.js";
import { parseWord } from "./parsers/wordParser.js";
import { parsePdf } from "./parsers/pdfParser.js";
import { parsePptx } from "./parsers/pptParser.js";
import { parseText } from "./parsers/textParser.js";
import { compareDocuments } from "./diffEngine.js";

const state = {
  oldFile: null,
  newFile: null,
  parsedOld: null,
  parsedNew: null,
  lastDiff: null,
  viewMode: "inline"
};

const els = {
  dropOld: document.getElementById("dropOld"),
  dropNew: document.getElementById("dropNew"),
  fileOld: document.getElementById("fileOld"),
  fileNew: document.getElementById("fileNew"),
  infoOld: document.getElementById("infoOld"),
  infoNew: document.getElementById("infoNew"),
  btnCompare: document.getElementById("btnCompare"),
  btnClear: document.getElementById("btnClear"),
  btnDemoExcel: document.getElementById("btnDemoExcel"),
  btnDemoDoc: document.getElementById("btnDemoDoc"),
  btnExportCsv: document.getElementById("btnExportCsv"),
  viewModeGroup: document.getElementById("viewModeGroup"),
  optOnlyChanged: document.getElementById("optOnlyChanged"),
  optIgnoreSpace: document.getElementById("optIgnoreSpace"),
  optIgnoreCase: document.getElementById("optIgnoreCase"),
  statusBox: document.getElementById("statusBox"),
  summaryBar: document.getElementById("summaryBar"),
  resultArea: document.getElementById("resultArea")
};

function showStatus(msg, isError = false) {
  els.statusBox.textContent = msg;
  els.statusBox.classList.toggle("status-error", isError);
  els.statusBox.classList.remove("hidden");
}

function getOptions() {
  return {
    viewMode: state.viewMode,
    onlyChanged: els.optOnlyChanged.checked,
    ignoreSpace: els.optIgnoreSpace.checked,
    ignoreCase: els.optIgnoreCase.checked
  };
}

function renderComparison() {
  if (!state.parsedOld || !state.parsedNew) return;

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

function handleFilePick(side, file) {
  if (!file) return;
  const sizeKb = (file.size / 1024).toFixed(1);

  if (side === "old") {
    state.oldFile = file;
    state.parsedOld = null;
    els.infoOld.textContent = `✅ ${file.name} (${sizeKb} KB)`;
  } else {
    state.newFile = file;
    state.parsedNew = null;
    els.infoNew.textContent = `✅ ${file.name} (${sizeKb} KB)`;
  }

  els.btnCompare.disabled = !(state.oldFile && state.newFile);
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
    renderComparison();

    showStatus(`Selesai membandingkan ${oldDoc.fileName} vs ${newDoc.fileName}.`);
  } catch (err) {
    showStatus(err.message || "Gagal memproses file. Pastikan file tidak terkunci password.", true);
  } finally {
    els.btnCompare.disabled = !(state.oldFile && state.newFile);
  }
});

// Fitur Demo 1: Simulasi Perbandingan Excel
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
        ["Kode", "Divisi", "Anggaran", "Realisasi", "Status"],
        ["D-01", "Operasional", 15000000, 14200000, "Selesai"],
        ["D-02", "Pemasaran", 12000000, 11500000, "Proses"],
        ["D-03", "IT & Infrastruktur", 20000000, 18000000, "Proses"]
      ]
    }
  };

  state.parsedNew = {
    kind: "spreadsheet",
    fileName: "Laporan_Anggaran_Q3_Revisi.xlsx",
    formatLabel: "Excel",
    sheets: {
      "Rekap Divisi": [
        ["Kode", "Divisi", "Anggaran", "Realisasi", "Status"],
        ["D-01", "Operasional", 15000000, 14200000, "Selesai"],
        ["D-02", "Pemasaran", 13500000, 13100000, "Selesai"],
        ["D-03", "IT & Infrastruktur", 20000000, 19500000, "Selesai"],
        ["D-04", "HR & Pelatihan", 8000000, 7500000, "Baru"]
      ]
    }
  };

  els.infoOld.textContent = "📊 Demo: Laporan_Anggaran_Q3.xlsx";
  els.infoNew.textContent = "📊 Demo: Laporan_Anggaran_Q3_Revisi.xlsx";
  renderComparison();
  showStatus("Mode Demo Excel aktif! Silakan coba ubah filter atau mode tampilan.");
});

// Fitur Demo 2: Simulasi Perbandingan Slide / Dokumen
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

  els.infoOld.textContent = "📽️ Demo: Proposal_Kerjasama_v1.pptx";
  els.infoNew.textContent = "📽️ Demo: Proposal_Kerjasama_Final.pptx";
  renderComparison();
  showStatus("Mode Demo Dokumen/Slide aktif! Coba klik 'Berdampingan' di toolbar.");
});

// Export Laporan Perubahan ke CSV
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

// Switch Mode Tampilan & Filter Real-Time
els.viewModeGroup.addEventListener("click", (e) => {
  const btn = e.target.closest(".seg-btn");
  if (!btn) return;
  els.viewModeGroup.querySelectorAll(".seg-btn").forEach((b) => b.classList.remove("active"));
  btn.classList.add("active");
  state.viewMode = btn.dataset.mode;
  renderComparison();
});

[els.optOnlyChanged, els.optIgnoreSpace, els.optIgnoreCase].forEach((checkbox) => {
  checkbox.addEventListener("change", renderComparison);
});

// Reset Semua
els.btnClear.addEventListener("click", () => {
  state.oldFile = null;
  state.newFile = null;
  state.parsedOld = null;
  state.parsedNew = null;
  state.lastDiff = null;

  els.fileOld.value = "";
  els.fileNew.value = "";
  els.infoOld.textContent = "Belum ada file dipilih";
  els.infoNew.textContent = "Belum ada file dipilih";
  els.btnCompare.disabled = true;

  els.statusBox.classList.add("hidden");
  els.summaryBar.classList.add("hidden");
  els.resultArea.classList.add("hidden");
  els.btnExportCsv.classList.add("hidden");
  els.resultArea.innerHTML = "";
});

bindDropzone(els.dropOld, els.fileOld, "old");
bindDropzone(els.dropNew, els.fileNew, "new");