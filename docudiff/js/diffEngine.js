function escapeHtml(value = "") {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function colIndexToLetter(colIndex) {
  let letter = "";
  let temp = colIndex;
  while (temp >= 0) {
    letter = String.fromCharCode((temp % 26) + 65) + letter;
    temp = Math.floor(temp / 26) - 1;
  }
  return letter;
}

function normalizeValue(val, options) {
  let str = String(val ?? "");
  if (options.ignoreSpace) {
    str = str.replace(/\s+/g, " ").trim();
  }
  if (options.ignoreCase) {
    str = str.toLowerCase();
  }
  return str;
}

export function compareDocuments(oldDoc, newDoc, options) {
  if (oldDoc.kind === "spreadsheet" && newDoc.kind === "spreadsheet") {
    return compareSpreadsheets(oldDoc, newDoc, options);
  }
  return compareSectionDocs(oldDoc, newDoc, options);
}

/* =========================================================
   1. PEMBANDING EXCEL / SPREADSHEET
========================================================= */
function compareSpreadsheets(oldDoc, newDoc, options) {
  const sheetNames = Array.from(
    new Set([...Object.keys(oldDoc.sheets), ...Object.keys(newDoc.sheets)])
  );

  let addedCount = 0;
  let removedCount = 0;
  let modifiedCount = 0;
  const changes = [];
  let htmlParts = "";

  sheetNames.forEach((sheetName) => {
    const oldRows = oldDoc.sheets[sheetName] || [];
    const newRows = newDoc.sheets[sheetName] || [];
    const maxRows = Math.max(oldRows.length, newRows.length);

    let maxCols = 0;
    for (let r = 0; r < maxRows; r++) {
      maxCols = Math.max(maxCols, (oldRows[r] || []).length, (newRows[r] || []).length);
    }

    let sheetChanges = 0;
    let bodyRowsHtml = "";

    for (let r = 0; r < maxRows; r++) {
      let rowHasChange = false;
      let cellsHtml = `<td class="row-num">${r + 1}</td>`;

      for (let c = 0; c < maxCols; c++) {
        const coord = `${colIndexToLetter(c)}${r + 1}`;
        const rawOld = oldRows[r]?.[c] ?? "";
        const rawNew = newRows[r]?.[c] ?? "";

        const normOld = normalizeValue(rawOld, options);
        const normNew = normalizeValue(rawNew, options);

        if (normOld === normNew) {
          cellsHtml += `<td>${escapeHtml(rawNew)}</td>`;
        } else if (normOld === "" && normNew !== "") {
          rowHasChange = true;
          sheetChanges++;
          addedCount++;
          changes.push({
            location: `${sheetName}!${coord}`,
            type: "Ditambah",
            oldValue: "",
            newValue: String(rawNew)
          });
          cellsHtml += `<td class="cell-add"><span class="cell-coord">${coord}</span>${escapeHtml(rawNew)}</td>`;
        } else if (normOld !== "" && normNew === "") {
          rowHasChange = true;
          sheetChanges++;
          removedCount++;
          changes.push({
            location: `${sheetName}!${coord}`,
            type: "Dihapus",
            oldValue: String(rawOld),
            newValue: ""
          });
          cellsHtml += `<td class="cell-del"><span class="cell-coord">${coord}</span>${escapeHtml(rawOld)}</td>`;
        } else {
          rowHasChange = true;
          sheetChanges++;
          modifiedCount++;
          changes.push({
            location: `${sheetName}!${coord}`,
            type: "Diubah",
            oldValue: String(rawOld),
            newValue: String(rawNew)
          });
          cellsHtml += `
            <td class="cell-mod">
              <span class="cell-coord">${coord}</span><strong>${escapeHtml(rawNew)}</strong>
              <span class="cell-old-note">Sebelumnya: ${escapeHtml(rawOld)}</span>
            </td>
          `;
        }
      }

      if (!options.onlyChanged || rowHasChange) {
        bodyRowsHtml += `<tr>${cellsHtml}</tr>`;
      }
    }

    if (options.onlyChanged && sheetChanges === 0) {
      return;
    }

    let headColsHtml = `<th class="row-num">#</th>`;
    for (let c = 0; c < maxCols; c++) {
      headColsHtml += `<th>${colIndexToLetter(c)}</th>`;
    }

    htmlParts += `
      <article class="section-card glass-card">
        <div class="section-head">
          <h2>Sheet: ${escapeHtml(sheetName)}</h2>
          <span class="pill-tag ${sheetChanges > 0 ? "tag-changed" : "tag-same"}">
            ${sheetChanges > 0 ? `${sheetChanges} sel berubah` : "Tidak ada perubahan"}
          </span>
        </div>
        <div class="table-scroll">
          <table class="excel-table">
            <thead><tr>${headColsHtml}</tr></thead>
            <tbody>${bodyRowsHtml || `<tr><td colspan="${maxCols + 1}" class="empty-note">Tidak ada baris yang berubah pada sheet ini.</td></tr>`}</tbody>
          </table>
        </div>
      </article>
    `;
  });

  if (!htmlParts) {
    htmlParts = `<div class="section-card glass-card empty-note">Semua sheet dan sel identik — tidak ditemukan perbedaan.</div>`;
  }

  return {
    stats: [
      { label: "Total Perubahan", value: addedCount + removedCount + modifiedCount, cls: "stat-mod" },
      { label: "Sel Diubah", value: modifiedCount, cls: "stat-mod" },
      { label: "Sel Ditambah", value: addedCount, cls: "stat-add" },
      { label: "Sel Dihapus", value: removedCount, cls: "stat-del" }
    ],
    changes,
    html: htmlParts
  };
}

/* =========================================================
   2. PEMBANDING WORD, PDF, POWERPOINT & TEKS
========================================================= */
function buildWordInlineDiff(oldText, newText) {
  const parts = Diff.diffWordsWithSpace(oldText, newText);
  return parts
    .map((part) => {
      const safe = escapeHtml(part.value);
      if (part.added) return `<span class="inline-add">${safe}</span>`;
      if (part.removed) return `<span class="inline-del">${safe}</span>`;
      return safe;
    })
    .join("");
}

function compareSectionDocs(oldDoc, newDoc, options) {
  const maxSections = Math.max(oldDoc.sections.length, newDoc.sections.length);
  let addedCount = 0;
  let removedCount = 0;
  let modifiedCount = 0;
  const changes = [];
  let htmlParts = "";

  for (let i = 0; i < maxSections; i++) {
    const oldSec = oldDoc.sections[i] || { title: `Bagian ${i + 1} (Baru)`, lines: [] };
    const newSec = newDoc.sections[i] || { title: `Bagian ${i + 1} (Dihapus)`, lines: [] };
    const sectionTitle = newSec.title || oldSec.title;

    const normOldLines = oldSec.lines.map((l) => normalizeValue(l, options));
    const normNewLines = newSec.lines.map((l) => normalizeValue(l, options));

    const diffChunks = Diff.diffArrays(normOldLines, normNewLines);

    let oldCursor = 0;
    let newCursor = 0;
    let sectionChanges = 0;
    const items = [];

    for (let c = 0; c < diffChunks.length; c++) {
      const chunk = diffChunks[c];
      const nextChunk = diffChunks[c + 1];

      // Jika blok dihapus langsung diikuti blok ditambah dengan panjang sama, anggap baris dimodifikasi
      if (chunk.removed && nextChunk && nextChunk.added && chunk.count === nextChunk.count) {
        for (let k = 0; k < chunk.count; k++) {
          const origOld = oldSec.lines[oldCursor + k] ?? "";
          const origNew = newSec.lines[newCursor + k] ?? "";
          sectionChanges++;
          modifiedCount++;
          changes.push({
            location: `${sectionTitle} (Baris ${newCursor + k + 1})`,
            type: "Diubah",
            oldValue: origOld,
            newValue: origNew
          });
          items.push({
            type: "mod",
            oldText: origOld,
            newText: origNew
          });
        }
        oldCursor += chunk.count;
        newCursor += nextChunk.count;
        c++; // Lewati nextChunk karena sudah dipasangkan
      } else if (chunk.removed) {
        for (let k = 0; k < chunk.count; k++) {
          const origOld = oldSec.lines[oldCursor + k] ?? "";
          sectionChanges++;
          removedCount++;
          changes.push({
            location: `${sectionTitle} (Baris Lama ${oldCursor + k + 1})`,
            type: "Dihapus",
            oldValue: origOld,
            newValue: ""
          });
          items.push({ type: "del", oldText: origOld, newText: "" });
        }
        oldCursor += chunk.count;
      } else if (chunk.added) {
        for (let k = 0; k < chunk.count; k++) {
          const origNew = newSec.lines[newCursor + k] ?? "";
          sectionChanges++;
          addedCount++;
          changes.push({
            location: `${sectionTitle} (Baris Baru ${newCursor + k + 1})`,
            type: "Ditambah",
            oldValue: "",
            newValue: origNew
          });
          items.push({ type: "add", oldText: "", newText: origNew });
        }
        newCursor += chunk.count;
      } else {
        for (let k = 0; k < chunk.count; k++) {
          const origSame = newSec.lines[newCursor + k] ?? "";
          items.push({ type: "same", oldText: origSame, newText: origSame });
        }
        oldCursor += chunk.count;
        newCursor += chunk.count;
      }
    }

    if (options.onlyChanged && sectionChanges === 0) {
      continue;
    }

    const visibleItems = options.onlyChanged
      ? items.filter((item) => item.type !== "same")
      : items;

    let bodyHtml = "";
    if (options.viewMode === "side") {
      const leftHtml = visibleItems
        .map((item) => {
          if (item.type === "add") return `<div class="diff-row" style="opacity:0.35;">—</div>`;
          if (item.type === "del") return `<div class="diff-row row-del">- ${escapeHtml(item.oldText)}</div>`;
          if (item.type === "mod") return `<div class="diff-row row-del">~ ${escapeHtml(item.oldText)}</div>`;
          return `<div class="diff-row">${escapeHtml(item.oldText)}</div>`;
        })
        .join("");

      const rightHtml = visibleItems
        .map((item) => {
          if (item.type === "del") return `<div class="diff-row" style="opacity:0.35;">—</div>`;
          if (item.type === "add") return `<div class="diff-row row-add">+ ${escapeHtml(item.newText)}</div>`;
          if (item.type === "mod") return `<div class="diff-row row-add">~ ${escapeHtml(item.newText)}</div>`;
          return `<div class="diff-row">${escapeHtml(item.newText)}</div>`;
        })
        .join("");

      bodyHtml = `
        <div class="side-grid">
          <div class="side-pane">
            <div class="side-pane-title">Lama • ${escapeHtml(oldDoc.fileName)}</div>
            <div class="line-list">${leftHtml || `<div class="empty-note">Kosong</div>`}</div>
          </div>
          <div class="side-pane">
            <div class="side-pane-title">Baru • ${escapeHtml(newDoc.fileName)}</div>
            <div class="line-list">${rightHtml || `<div class="empty-note">Kosong</div>`}</div>
          </div>
        </div>
      `;
    } else {
      const inlineListHtml = visibleItems
        .map((item) => {
          if (item.type === "add") {
            return `<div class="diff-row row-add">+ ${escapeHtml(item.newText)}</div>`;
          }
          if (item.type === "del") {
            return `<div class="diff-row row-del">- ${escapeHtml(item.oldText)}</div>`;
          }
          if (item.type === "mod") {
            return `<div class="diff-row row-mod">~ ${buildWordInlineDiff(item.oldText, item.newText)}</div>`;
          }
          return `<div class="diff-row">${escapeHtml(item.newText)}</div>`;
        })
        .join("");

      bodyHtml = `<div class="line-list">${inlineListHtml || `<div class="empty-note">Tidak ada baris yang berubah.</div>`}</div>`;
    }

    htmlParts += `
      <article class="section-card glass-card">
        <div class="section-head">
          <h2>${escapeHtml(sectionTitle)}</h2>
          <span class="pill-tag ${sectionChanges > 0 ? "tag-changed" : "tag-same"}">
            ${sectionChanges > 0 ? `${sectionChanges} perubahan` : "Identik"}
          </span>
        </div>
        ${bodyHtml}
      </article>
    `;
  }

  if (!htmlParts) {
    htmlParts = `<div class="section-card glass-card empty-note">Kedua dokumen identik — tidak ditemukan perbedaan konten.</div>`;
  }

  return {
    stats: [
      { label: "Total Perubahan", value: addedCount + removedCount + modifiedCount, cls: "stat-mod" },
      { label: "Baris Diubah", value: modifiedCount, cls: "stat-mod" },
      { label: "Baris Ditambah", value: addedCount, cls: "stat-add" },
      { label: "Baris Dihapus", value: removedCount, cls: "stat-del" }
    ],
    changes,
    html: htmlParts
  };
}