function escapeHtml(value = "") {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

export function colIndexToLetter(colIndex) {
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

function toCellObj(raw) {
  if (raw && typeof raw === "object" && "v" in raw) {
    return { v: String(raw.v ?? ""), f: String(raw.f ?? "") };
  }
  return { v: String(raw ?? ""), f: "" };
}

export function compareDocuments(oldDoc, newDoc, options) {
  if (oldDoc.kind === "spreadsheet" && newDoc.kind === "spreadsheet") {
    return compareSpreadsheets(oldDoc, newDoc, options);
  }
  return compareSectionDocs(oldDoc, newDoc, options);
}

/* =========================================================
   1. PEMBANDING EXCEL (SMART ROW MATCHING & FORMULA CHECK)
========================================================= */
function buildPairedRows(oldRows, newRows, options) {
  const keyCol = Number(options.keyCol ?? -1);
  const maxRows = Math.max(oldRows.length, newRows.length);

  // Mode Urutan Baris Biasa
  if (keyCol < 0 || maxRows <= 1) {
    const pairs = [];
    for (let r = 0; r < maxRows; r++) {
      pairs.push({
        oldRow: oldRows[r] || [],
        newRow: newRows[r] || [],
        oldRowNum: r < oldRows.length ? r + 1 : null,
        newRowNum: r < newRows.length ? r + 1 : null,
        rowStatus: r >= oldRows.length ? "added" : r >= newRows.length ? "removed" : "matched"
      });
    }
    return pairs;
  }

  // Mode Smart Row Matching (Baris 1 dianggap header, Baris 2+ dicocokkan berdasarkan kolom kunci)
  const pairs = [
    {
      oldRow: oldRows[0] || [],
      newRow: newRows[0] || [],
      oldRowNum: oldRows.length > 0 ? 1 : null,
      newRowNum: newRows.length > 0 ? 1 : null,
      rowStatus: "matched"
    }
  ];

  const oldMap = new Map();
  const unmatchedOldNoKey = [];

  for (let r = 1; r < oldRows.length; r++) {
    const row = oldRows[r] || [];
    const keyVal = normalizeValue(toCellObj(row[keyCol]).v, options);
    if (keyVal !== "") {
      if (!oldMap.has(keyVal)) oldMap.set(keyVal, []);
      oldMap.get(keyVal).push({ origIndex: r, row });
    } else {
      unmatchedOldNoKey.push({ origIndex: r, row });
    }
  }

  for (let r = 1; r < newRows.length; r++) {
    const newRow = newRows[r] || [];
    const keyVal = normalizeValue(toCellObj(newRow[keyCol]).v, options);

    if (keyVal !== "" && oldMap.has(keyVal) && oldMap.get(keyVal).length > 0) {
      const match = oldMap.get(keyVal).shift();
      pairs.push({
        oldRow: match.row,
        newRow,
        oldRowNum: match.origIndex + 1,
        newRowNum: r + 1,
        rowStatus: "matched"
      });
    } else {
      pairs.push({
        oldRow: [],
        newRow,
        oldRowNum: null,
        newRowNum: r + 1,
        rowStatus: "added"
      });
    }
  }

  // Sisa baris lama yang tidak ada di file baru -> Dihapus
  for (const queue of oldMap.values()) {
    for (const leftover of queue) {
      pairs.push({
        oldRow: leftover.row,
        newRow: [],
        oldRowNum: leftover.origIndex + 1,
        newRowNum: null,
        rowStatus: "removed"
      });
    }
  }

  for (const leftover of unmatchedOldNoKey) {
    pairs.push({
      oldRow: leftover.row,
      newRow: [],
      oldRowNum: leftover.origIndex + 1,
      newRowNum: null,
      rowStatus: "removed"
    });
  }

  return pairs;
}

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
    const pairs = buildPairedRows(oldRows, newRows, options);

    let maxCols = 0;
    pairs.forEach((p) => {
      maxCols = Math.max(maxCols, p.oldRow.length, p.newRow.length);
    });

    let sheetChanges = 0;
    let bodyRowsHtml = "";

    pairs.forEach((pair) => {
      let rowHasChange = false;
      const displayRowNum = pair.newRowNum ?? pair.oldRowNum ?? "-";
      const shifted =
        pair.rowStatus === "matched" &&
        pair.oldRowNum !== null &&
        pair.newRowNum !== null &&
        pair.oldRowNum !== pair.newRowNum;

      let rowBadge = "";
      if (pair.rowStatus === "added") {
        rowBadge = `<span class="row-shift-badge">+ Baru</span>`;
      } else if (pair.rowStatus === "removed") {
        rowBadge = `<span class="row-shift-badge" style="color:#fca5a5;">- Hapus</span>`;
      } else if (shifted) {
        rowBadge = `<span class="row-shift-badge">← B.${pair.oldRowNum}</span>`;
      }

      let cellsHtml = `<td class="row-num">${displayRowNum}${rowBadge}</td>`;

      for (let c = 0; c < maxCols; c++) {
        const colLetter = colIndexToLetter(c);
        const coord = `${colLetter}${displayRowNum}`;
        const oldCell = toCellObj(pair.oldRow[c]);
        const newCell = toCellObj(pair.newRow[c]);

        const normOld = normalizeValue(oldCell.v, options);
        const normNew = normalizeValue(newCell.v, options);

        const oldF = oldCell.f.trim();
        const newF = newCell.f.trim();
        const formulaChanged =
          Boolean(options.checkFormula) &&
          pair.rowStatus === "matched" &&
          oldF.toLowerCase() !== newF.toLowerCase();

        if (normOld === normNew && !formulaChanged) {
          const titleAttr = newF ? ` title="Rumus: =${escapeHtml(newF)}"` : "";
          const fxTag = options.checkFormula && newF ? `<span class="cell-formula-note">fx</span>` : "";
          cellsHtml += `<td${titleAttr}>${escapeHtml(newCell.v)}${fxTag}</td>`;
        } else if (normOld === "" && normNew !== "") {
          rowHasChange = true;
          sheetChanges++;
          addedCount++;
          changes.push({
            location: `${sheetName}!${coord}`,
            type: "Ditambah",
            oldValue: "",
            newValue: newF ? `${newCell.v} (=${newF})` : newCell.v
          });
          const fxNote = newF ? `<span class="cell-formula-note">=${escapeHtml(newF)}</span>` : "";
          cellsHtml += `<td class="cell-add diff-target"><span class="cell-coord">${coord}</span>${escapeHtml(newCell.v)}${fxNote}</td>`;
        } else if (normOld !== "" && normNew === "") {
          rowHasChange = true;
          sheetChanges++;
          removedCount++;
          changes.push({
            location: `${sheetName}!${coord}`,
            type: "Dihapus",
            oldValue: oldF ? `${oldCell.v} (=${oldF})` : oldCell.v,
            newValue: ""
          });
          cellsHtml += `<td class="cell-del diff-target"><span class="cell-coord">${coord}</span>${escapeHtml(oldCell.v)}</td>`;
        } else if (normOld === normNew && formulaChanged) {
          rowHasChange = true;
          sheetChanges++;
          modifiedCount++;
          const oldFxLabel = oldF ? `=${oldF}` : "angka manual";
          const newFxLabel = newF ? `=${newF}` : "angka manual";
          changes.push({
            location: `${sheetName}!${coord}`,
            type: "Rumus Diubah",
            oldValue: `${oldCell.v} [${oldFxLabel}]`,
            newValue: `${newCell.v} [${newFxLabel}]`
          });
          cellsHtml += `
            <td class="cell-mod diff-target">
              <span class="cell-coord">${coord}</span><strong>${escapeHtml(newCell.v)}</strong>
              <span class="cell-formula-note">Rumus baru: ${escapeHtml(newFxLabel)}</span>
              <span class="cell-old-note">Sebelumnya: ${escapeHtml(oldFxLabel)}</span>
            </td>
          `;
        } else {
          rowHasChange = true;
          sheetChanges++;
          modifiedCount++;
          changes.push({
            location: `${sheetName}!${coord}`,
            type: "Diubah",
            oldValue: oldF ? `${oldCell.v} (=${oldF})` : oldCell.v,
            newValue: newF ? `${newCell.v} (=${newF})` : newCell.v
          });
          const fxDiff =
            options.checkFormula && (oldF || newF) && oldF !== newF
              ? `<span class="cell-formula-note">fx: ${newF ? "=" + escapeHtml(newF) : "manual"} (dulu: ${oldF ? "=" + escapeHtml(oldF) : "manual"})</span>`
              : "";
          cellsHtml += `
            <td class="cell-mod diff-target">
              <span class="cell-coord">${coord}</span><strong>${escapeHtml(newCell.v)}</strong>
              ${fxDiff}
              <span class="cell-old-note">Sebelumnya: ${escapeHtml(oldCell.v)}</span>
            </td>
          `;
        }
      }

      if (!options.onlyChanged || rowHasChange) {
        bodyRowsHtml += `<tr data-searchable="1">${cellsHtml}</tr>`;
      }
    });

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
      { label: "Sel / Rumus Diubah", value: modifiedCount, cls: "stat-mod" },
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
          items.push({ type: "mod", oldText: origOld, newText: origNew });
        }
        oldCursor += chunk.count;
        newCursor += nextChunk.count;
        c++;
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
      const pairsHtml = visibleItems
        .map((item) => {
          const isDiff = item.type !== "same";
          const targetCls = isDiff ? " diff-target" : "";
          let leftCell = `<div class="diff-row">${escapeHtml(item.oldText)}</div>`;
          let rightCell = `<div class="diff-row">${escapeHtml(item.newText)}</div>`;

          if (item.type === "add") {
            leftCell = `<div class="diff-row" style="opacity:0.35;">—</div>`;
            rightCell = `<div class="diff-row row-add">+ ${escapeHtml(item.newText)}</div>`;
          } else if (item.type === "del") {
            leftCell = `<div class="diff-row row-del">- ${escapeHtml(item.oldText)}</div>`;
            rightCell = `<div class="diff-row" style="opacity:0.35;">—</div>`;
          } else if (item.type === "mod") {
            leftCell = `<div class="diff-row row-del">~ ${escapeHtml(item.oldText)}</div>`;
            rightCell = `<div class="diff-row row-add">~ ${escapeHtml(item.newText)}</div>`;
          }

          return `<div class="side-pair${targetCls}" data-searchable="1">${leftCell}${rightCell}</div>`;
        })
        .join("");

      bodyHtml = `
        <div class="side-header-row">
          <div class="side-col-title">Lama • ${escapeHtml(oldDoc.fileName)}</div>
          <div class="side-col-title">Baru • ${escapeHtml(newDoc.fileName)}</div>
        </div>
        <div class="line-list">${pairsHtml || `<div class="empty-note">Tidak ada baris yang berubah.</div>`}</div>
      `;
    } else {
      const inlineListHtml = visibleItems
        .map((item) => {
          if (item.type === "add") {
            return `<div class="diff-row row-add diff-target" data-searchable="1">+ ${escapeHtml(item.newText)}</div>`;
          }
          if (item.type === "del") {
            return `<div class="diff-row row-del diff-target" data-searchable="1">- ${escapeHtml(item.oldText)}</div>`;
          }
          if (item.type === "mod") {
            return `<div class="diff-row row-mod diff-target" data-searchable="1">~ ${buildWordInlineDiff(item.oldText, item.newText)}</div>`;
          }
          return `<div class="diff-row" data-searchable="1">${escapeHtml(item.newText)}</div>`;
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
