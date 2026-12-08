/* SheetStudio Smart Multi-Row & Multi-Column Excel Copy-Paste Importer
 * Allows users to copy any range of cells (multiple columns & rows, with or without headers)
 * from an external Microsoft Excel / Google Sheets / CSV table and paste it directly into
 * the currently open worksheet — automatically matching existing columns and adding any new columns!
 */

(function () {
  "use strict";

  function parseDelimited(text, delimiter) {
    const rows = [];
    let row = [];
    let cell = "";
    let inQuotes = false;
    const len = text.length;

    for (let i = 0; i < len; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"') {
          if (i + 1 < len && text[i + 1] === '"') {
            cell += '"';
            i += 1;
          } else {
            inQuotes = false;
          }
        } else {
          cell += ch;
        }
      } else if (ch === '"' && cell === "") {
        inQuotes = true;
      } else if (ch === delimiter) {
        row.push(cell);
        cell = "";
      } else if (ch === "\r" || ch === "\n") {
        if (ch === "\r" && i + 1 < len && text[i + 1] === "\n") i += 1;
        row.push(cell);
        rows.push(row);
        row = [];
        cell = "";
      } else {
        cell += ch;
      }
    }
    if (cell !== "" || row.length > 0) {
      row.push(cell);
      rows.push(row);
    }
    return rows;
  }

  function detectBestDelimiter(raw) {
    // Standard Excel / Google Sheets / Numbers clipboard always uses Tab (\t)
    if (raw.includes("\t")) return "\t";
    const sampleLines = raw
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean)
      .slice(0, 10);
    if (!sampleLines.length) return "\t";

    for (const cand of [";", ","]) {
      const counts = sampleLines.map((l) => l.split(cand).length);
      if (counts[0] > 1 && counts.every((c) => c === counts[0])) {
        return cand;
      }
    }
    if (sampleLines[0].includes(",")) return ",";
    if (sampleLines[0].includes(";")) return ";";
    return "\t";
  }

  function parseClipboardGrid(rawText) {
    const raw = String(rawText ?? "").replace(/^\uFEFF/, "");
    if (!raw.trim()) return [];
    const delim = detectBestDelimiter(raw);
    const parsed = parseDelimited(raw, delim).map((r) => r.map((c) => String(c ?? "").trim()));

    // Drop trailing completely blank rows
    while (parsed.length && parsed[parsed.length - 1].every((c) => c === "")) {
      parsed.pop();
    }
    // Drop leading completely blank rows
    while (parsed.length && parsed[0].every((c) => c === "")) {
      parsed.shift();
    }
    if (!parsed.length) return [];

    const maxWidth = Math.max(...parsed.map((r) => r.length), 1);
    let effectiveWidth = 0;
    for (let c = 0; c < maxWidth; c++) {
      if (parsed.some((r) => (r[c] ?? "") !== "")) {
        effectiveWidth = c + 1;
      }
    }
    effectiveWidth = Math.max(effectiveWidth, 1);

    return parsed
      .filter((r) => r.slice(0, effectiveWidth).some((c) => c !== ""))
      .map((r) => {
        const out = [];
        for (let c = 0; c < effectiveWidth; c++) out.push(r[c] ?? "");
        return out;
      });
  }

  function looksNumericOrDate(s) {
    const clean = String(s || "").trim();
    if (!clean) return false;
    if (/^\d{4}-\d{2}-\d{2}/.test(clean) || /^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$/.test(clean)) return true;
    const numClean = clean.replace(/[,٬$€£%\s]/g, "").replace(/[٠-٩]/g, (d) => "٠١٢٣٤٥٦٧٨٩".indexOf(d));
    return numClean !== "" && !/^0\d+$/.test(clean) && Number.isFinite(Number(numClean));
  }

  function normCol(name) {
    return String(name || "")
      .trim()
      .toLowerCase()
      .replace(/[\s_\-]+/g, " ");
  }

  function autoDetectHasHeader(grid, existingColumns) {
    if (!grid.length) return true;
    const firstRow = grid[0];
    const existingNorm = new Set((existingColumns || []).map(normCol));
    const matchCount = firstRow.filter((cell) => cell && existingNorm.has(normCol(cell))).length;
    if (matchCount >= 1) return true;
    if (grid.length < 2) return false;

    const nonEmptyFirst = firstRow.filter(Boolean);
    if (!nonEmptyFirst.length) return false;
    const firstHasNums = nonEmptyFirst.some(looksNumericOrDate);
    const secondHasNums = grid[1].some(looksNumericOrDate);
    const allUnique = new Set(nonEmptyFirst.map(normCol)).size === nonEmptyFirst.length;
    if (!firstHasNums && allUnique && (secondHasNums || nonEmptyFirst.length >= 2)) {
      return true;
    }
    return false;
  }

  function buildInitialMappings(grid, hasHeader, existingColumns, ar) {
    const colCount = grid.length ? grid[0].length : 0;
    const existingByNorm = new Map();
    (existingColumns || []).forEach((col) => {
      const nk = normCol(col);
      if (nk && !existingByNorm.has(nk)) existingByNorm.set(nk, col);
    });

    const usedExisting = new Set();
    const mappings = [];
    for (let j = 0; j < colCount; j++) {
      const rawHdr = hasHeader ? String(grid[0][j] || "").trim() : "";
      const fallbackNewName = rawHdr || (ar ? `حقل جديد ${j + 1}` : `New Column ${j + 1}`);

      if (hasHeader && rawHdr) {
        const matched = existingByNorm.get(normCol(rawHdr));
        if (matched && !usedExisting.has(matched)) {
          usedExisting.add(matched);
          mappings.push({ mode: "existing", targetCol: matched, newName: rawHdr });
          continue;
        }
        mappings.push({ mode: "new", targetCol: "", newName: fallbackNewName });
      } else if (j < (existingColumns || []).length) {
        const posCol = existingColumns[j];
        usedExisting.add(posCol);
        mappings.push({ mode: "existing", targetCol: posCol, newName: fallbackNewName });
      } else {
        mappings.push({ mode: "new", targetCol: "", newName: fallbackNewName });
      }
    }
    return mappings;
  }

  function openStudioPasteModal(initialText = "") {
    const app = window.SheetStudioApp;
    if (!app || !app.state.activeSheet) return;
    const { state, api, escapeHtml, showToast, openModal, svgIcon, refreshAfterWorkbookMutation } = app;
    const ar = state.lang === "ar";
    const sheetName = state.activeSheet;
    const meta = app.getSheetMeta(sheetName);
    if (!meta) return;
    const existingCols = [...(meta.columns || [])];

    const pasteState = {
      rawText: initialText || "",
      grid: [],
      hasHeader: true,
      userToggledHeader: false,
      replaceExisting: false,
      mappings: [],
    };

    function recomputeFromText(resetMappings = true) {
      pasteState.grid = parseClipboardGrid(pasteState.rawText);
      if (!pasteState.userToggledHeader) {
        pasteState.hasHeader = autoDetectHasHeader(pasteState.grid, existingCols);
      }
      if (resetMappings) {
        pasteState.mappings = buildInitialMappings(pasteState.grid, pasteState.hasHeader, existingCols, ar);
      }
    }

    recomputeFromText(true);

    const sampleColumns = existingCols.slice(0, 3);
    const extraSampleCol = ar ? "ملاحظات إضافية" : "Extra Notes";
    const sampleHeader = [...sampleColumns, extraSampleCol].join("\t");
    const sampleRow1 = [...sampleColumns.map((_, i) => (i === 0 ? "A-501" : i === 1 ? (ar ? "بيانات تجريبية 1" : "Sample 1") : "1250")), ar ? "مستورد من إكسل" : "Pasted from Excel"].join("\t");
    const sampleRow2 = [...sampleColumns.map((_, i) => (i === 0 ? "A-502" : i === 1 ? (ar ? "بيانات تجريبية 2" : "Sample 2") : "3400")), ar ? "سطر ثاني جاهز" : "Second row"].join("\t");
    const sampleTsv = `${sampleHeader}\n${sampleRow1}\n${sampleRow2}`;

    openModal({
      title: ar
        ? `لصق سجلات وحقول متعددة من Excel ← «${sheetName}»`
        : `Paste Multi-Row & Multi-Column Data from Excel → '${sheetName}'`,
      wide: true,
      bodyHtml: `
        <div class="ep-paste-studio">
          <div class="ep-paste-top-bar">
            <div class="ep-paste-hint">
              ${ar
                ? "انسخ أي جدول من ملف Excel خارجي (<strong>Ctrl+C</strong>) ثم الصقه بالأسفل (<strong>Ctrl+V</strong>) — سيتم مطابقة الأعمدة الحالية وإضافة أي حقول جديدة تلقائياً!"
                : "Copy any range of cells from an external Excel sheet (<strong>Ctrl+C</strong>) and paste below (<strong>Ctrl+V</strong>) — existing columns match automatically and extra columns are added as new fields!"}
            </div>
            <div class="ep-paste-top-actions">
              <button type="button" id="epReadClipboardBtn" class="btn btn-secondary btn-sm">
                ${svgIcon("file", 14)}
                <span>${ar ? "لصق من الحافظة تلقائياً" : "Paste from Clipboard"}</span>
              </button>
              <button type="button" id="epLoadSampleBtn" class="btn btn-ghost btn-sm">
                <span>${ar ? "تجربة مثال" : "Try Sample"}</span>
              </button>
              <button type="button" id="epClearBtn" class="btn btn-ghost btn-sm">
                <span>${ar ? "مسح" : "Clear"}</span>
              </button>
            </div>
          </div>

          <textarea
            id="epRawTextarea"
            class="input ep-paste-textarea"
            rows="4"
            placeholder="${escapeHtml(
              ar
                ? "اضغط هنا ثم اضغط Ctrl+V (أو Cmd+V على الماك) للصق السطور والأعمدة المنسوخة من Excel..."
                : "Click here and press Ctrl+V (or Cmd+V on Mac) to paste rows & columns copied from Excel..."
            )}"
          >${escapeHtml(pasteState.rawText)}</textarea>

          <div class="ep-options-bar">
            <label class="ep-check-option">
              <input type="checkbox" id="epHasHeaderChk" ${pasteState.hasHeader ? "checked" : ""} />
              <span>${ar ? "الصف الأول يحتوي على أسماء الحقول (الأعمدة)" : "First row contains column headers"}</span>
            </label>

            <div class="ep-mode-pills">
              <label class="check-pill">
                <input type="radio" name="epInsertMode" value="append" checked />
                <span>${ar ? "إضافة لنهاية الشيت" : "Append to sheet"}</span>
              </label>
              <label class="check-pill">
                <input type="radio" name="epInsertMode" value="replace" />
                <span>${ar ? "استبدال السجلات الحالية" : "Replace existing rows"}</span>
              </label>
            </div>
          </div>

          <div id="epPreviewSection" class="ep-preview-section"></div>
        </div>
      `,
      onMount: (body, close) => {
        const ta = body.querySelector("#epRawTextarea");
        const hdrChk = body.querySelector("#epHasHeaderChk");
        const previewSec = body.querySelector("#epPreviewSection");
        const submitBtn = document.querySelector("#modalFooter .btn-primary");

        function getDataRows() {
          if (!pasteState.grid.length) return [];
          return pasteState.hasHeader ? pasteState.grid.slice(1) : pasteState.grid;
        }

        function computeSummary() {
          const dataRows = getDataRows();
          const activeMaps = pasteState.mappings.filter((m) => m.mode !== "skip");
          const matchedCnt = activeMaps.filter((m) => m.mode === "existing").length;
          const newCnt = activeMaps.filter((m) => m.mode === "new" && String(m.newName || "").trim() !== "").length;
          return { dataRows, matchedCnt, newCnt, activeCnt: activeMaps.length };
        }

        function renderPreview() {
          const { dataRows, matchedCnt, newCnt } = computeSummary();
          if (submitBtn) {
            submitBtn.disabled = dataRows.length === 0 || (matchedCnt === 0 && newCnt === 0);
            submitBtn.textContent = dataRows.length
              ? ar
                ? `إدراج ${dataRows.length} سطر${newCnt ? ` (+${newCnt} حقل جديد)` : ""}`
                : `Import ${dataRows.length} Row(s)${newCnt ? ` (+${newCnt} New Col)` : ""}`
              : ar
                ? "إدراج البيانات"
                : "Import Data";
          }

          if (!pasteState.grid.length) {
            previewSec.innerHTML = `
              <div class="ep-empty-preview">
                ${ar
                  ? "لم يتم لصق بيانات بعد — انسخ خلايا من أي ملف إكسل واضغط <strong>Ctrl+V</strong> في المربع أعلاه لرؤية المعاينة ومطابقة الحقول."
                  : "No data pasted yet — copy cells from any Excel sheet and press <strong>Ctrl+V</strong> above to preview and map columns."}
              </div>
            `;
            return;
          }

          const colCount = pasteState.grid[0].length;
          const previewRows = dataRows.slice(0, 7);

          const headerCellsHtml = [];
          for (let j = 0; j < colCount; j++) {
            const map = pasteState.mappings[j] || { mode: "new", targetCol: "", newName: `Col ${j + 1}` };
            const srcLabel = pasteState.hasHeader
              ? pasteState.grid[0][j] || (ar ? `عمود ${j + 1}` : `Col ${j + 1}`)
              : ar
                ? `عمود منسوخ ${j + 1}`
                : `Pasted Col ${j + 1}`;

            const existingOpts = existingCols
              .map((ec) => {
                const isSel = map.mode === "existing" && map.targetCol === ec;
                return `<option value="existing:${escapeHtml(ec)}" ${isSel ? "selected" : ""}>↳ ${escapeHtml(ec)}</option>`;
              })
              .join("");

            const badgeHtml =
              map.mode === "new"
                ? `<span class="ep-col-badge new">+ ${ar ? "حقل جديد" : "New Field"}</span>`
                : map.mode === "existing"
                  ? `<span class="ep-col-badge match">✓ ${ar ? "عمود مطابق" : "Matched"}</span>`
                  : `<span class="ep-col-badge skip">${ar ? "مستبعد" : "Skipped"}</span>`;

            headerCellsHtml.push(`
              <th class="ep-map-th ${map.mode === "skip" ? "is-skipped" : ""}">
                <div class="ep-map-th-top">
                  <span class="ep-src-col-name" title="${escapeHtml(srcLabel)}">${escapeHtml(srcLabel)}</span>
                  ${badgeHtml}
                </div>
                <select class="select-sm ep-col-map-sel" data-col-idx="${j}">
                  <option value="__new__" ${map.mode === "new" ? "selected" : ""}>+ ${ar ? "إضافة كحقل جديد" : "Add as New Column"}</option>
                  ${existingOpts}
                  <option value="__skip__" ${map.mode === "skip" ? "selected" : ""}>— ${ar ? "تجاهل هذا العمود" : "Skip Column"} —</option>
                </select>
                ${
                  map.mode === "new"
                    ? `<input type="text" class="input ep-new-col-input" data-new-col-idx="${j}" value="${escapeHtml(map.newName)}" placeholder="${ar ? "اسم الحقل الجديد..." : "New column name..."}" />`
                    : ""
                }
              </th>
            `);
          }

          const rowsHtml = previewRows.length
            ? previewRows
                .map(
                  (r, rIdx) => `
                  <tr>
                    <td class="row-num">${rIdx + 1}</td>
                    ${r
                      .map(
                        (cell, cIdx) =>
                          `<td class="${pasteState.mappings[cIdx]?.mode === "skip" ? "ep-cell-skipped" : ""}">${escapeHtml(cell)}</td>`
                      )
                      .join("")}
                  </tr>`
                )
                .join("")
            : `<tr><td colspan="${colCount + 1}" style="text-align:center;padding:18px;" class="muted-text">${
                ar
                  ? "يوجد صف عناوين فقط بدون سطور بيانات — ألغِ خيار «الصف الأول عناوين» إذا كان هذا الصف يمثل بيانات."
                  : "Only 1 header row detected — uncheck 'First row contains column headers' if it is a data row."
              }</td></tr>`;

          const moreNote =
            dataRows.length > previewRows.length
              ? `<div class="ep-more-note">${
                  ar
                    ? `معاينة أول ${previewRows.length} سطور من أصل ${dataRows.length} سطر جاهز للإدراج.`
                    : `Showing first ${previewRows.length} of ${dataRows.length} rows ready to import.`
                }</div>`
              : "";

          previewSec.innerHTML = `
            <div class="ep-stats-strip">
              <span class="ep-stat-chip accent">${ar ? `السطور المرصودة: ${dataRows.length}` : `Rows: ${dataRows.length}`}</span>
              <span class="ep-stat-chip">${ar ? `حقول مطابقة للشيت: ${matchedCnt}` : `Matched Columns: ${matchedCnt}`}</span>
              ${
                newCnt > 0
                  ? `<span class="ep-stat-chip new">+ ${ar ? `حقول جديدة ستُضاف للشيت: ${newCnt}` : `New Columns to Create: ${newCnt}`}</span>`
                  : ""
              }
            </div>
            <div class="table-scroll ep-preview-table-wrap">
              <table class="data-table ep-preview-table">
                <thead>
                  <tr>
                    <th class="row-num">#</th>
                    ${headerCellsHtml.join("")}
                  </tr>
                </thead>
                <tbody>${rowsHtml}</tbody>
              </table>
            </div>
            ${moreNote}
          `;

          if (window.SheetStudioCustomSelect) {
            window.SheetStudioCustomSelect.scanAndEnhance(previewSec);
          }

          previewSec.querySelectorAll(".ep-col-map-sel").forEach((sel) => {
            sel.addEventListener("change", () => {
              const idx = Number(sel.dataset.colIdx);
              const val = sel.value;
              const cur = pasteState.mappings[idx];
              if (val === "__new__") {
                cur.mode = "new";
                cur.targetCol = "";
              } else if (val === "__skip__") {
                cur.mode = "skip";
                cur.targetCol = "";
              } else if (val.startsWith("existing:")) {
                cur.mode = "existing";
                cur.targetCol = val.slice("existing:".length);
              }
              renderPreview();
            });
          });

          previewSec.querySelectorAll(".ep-new-col-input").forEach((inp) => {
            inp.addEventListener("input", () => {
              const idx = Number(inp.dataset.newColIdx);
              if (pasteState.mappings[idx]) {
                pasteState.mappings[idx].newName = inp.value;
                const { dataRows: dr, matchedCnt: mc, newCnt: nc } = computeSummary();
                if (submitBtn) {
                  submitBtn.disabled = dr.length === 0 || (mc === 0 && nc === 0);
                }
              }
            });
          });
        }

        ta.addEventListener("input", () => {
          pasteState.rawText = ta.value;
          recomputeFromText(true);
          hdrChk.checked = pasteState.hasHeader;
          renderPreview();
        });

        hdrChk.addEventListener("change", () => {
          pasteState.userToggledHeader = true;
          pasteState.hasHeader = hdrChk.checked;
          pasteState.mappings = buildInitialMappings(pasteState.grid, pasteState.hasHeader, existingCols, ar);
          renderPreview();
        });

        body.querySelectorAll('input[name="epInsertMode"]').forEach((rad) => {
          rad.addEventListener("change", () => {
            pasteState.replaceExisting = rad.value === "replace" && rad.checked;
          });
        });

        body.querySelector("#epReadClipboardBtn").addEventListener("click", async () => {
          if (navigator.clipboard && typeof navigator.clipboard.readText === "function") {
            try {
              const clip = await navigator.clipboard.readText();
              if (clip && clip.trim()) {
                ta.value = clip;
                pasteState.rawText = clip;
                pasteState.userToggledHeader = false;
                recomputeFromText(true);
                hdrChk.checked = pasteState.hasHeader;
                renderPreview();
                return;
              }
            } catch {
              // Fall back to focusing textarea for Ctrl+V
            }
          }
          ta.focus();
          showToast(
            ar
              ? "اضغط Ctrl+V (أو Cmd+V) داخل مربع النص للصق البيانات مباشرة."
              : "Press Ctrl+V (or Cmd+V) inside the box to paste directly.",
            "warn"
          );
        });

        body.querySelector("#epLoadSampleBtn").addEventListener("click", () => {
          ta.value = sampleTsv;
          pasteState.rawText = sampleTsv;
          pasteState.userToggledHeader = false;
          recomputeFromText(true);
          hdrChk.checked = pasteState.hasHeader;
          renderPreview();
        });

        body.querySelector("#epClearBtn").addEventListener("click", () => {
          ta.value = "";
          pasteState.rawText = "";
          pasteState.userToggledHeader = false;
          recomputeFromText(true);
          renderPreview();
          ta.focus();
        });

        renderPreview();
        if (!pasteState.rawText) {
          setTimeout(() => ta.focus(), 40);
        }

        // Attach submit handler onto modal state
        pasteState.executeImport = async () => {
          const dataRows = getDataRows();
          if (!dataRows.length) return;

          const newColumns = [];
          const takenNames = new Set(existingCols);
          const resolvedCols = pasteState.mappings.map((m, idx) => {
            if (m.mode === "skip") return null;
            if (m.mode === "existing" && m.targetCol) return m.targetCol;
            if (m.mode === "new") {
              let base = String(m.newName || "").trim() || (ar ? `حقل ${idx + 1}` : `Column ${idx + 1}`);
              if (existingCols.includes(base)) {
                // If user typed an existing column name, map into it seamlessly
                return base;
              }
              let unique = base;
              let k = 2;
              while (takenNames.has(unique)) {
                unique = `${base} (${k++})`;
              }
              takenNames.add(unique);
              newColumns.push(unique);
              return unique;
            }
            return null;
          });

          if (resolvedCols.every((c) => c === null)) {
            showToast(ar ? "اختر حقلاً واحداً على الأقل للإدراج." : "Map at least one column to import.", "warn");
            return;
          }

          const rowPayloads = dataRows.map((cells) => {
            const obj = {};
            resolvedCols.forEach((colName, cIdx) => {
              if (!colName) return;
              const val = cells[cIdx] ?? "";
              if (colName in obj && obj[colName] !== "" && val === "") return;
              obj[colName] = val;
            });
            return obj;
          });

          try {
            const res = await api(`/api/sheet/${encodeURIComponent(sheetName)}/paste`, {
              method: "POST",
              body: {
                rows: rowPayloads,
                new_columns: newColumns,
                replace_existing: pasteState.replaceExisting,
              },
            });
            close();
            refreshAfterWorkbookMutation(res.workbook, { sheet: res.sheet, refreshView: true });
            showToast(
              ar
                ? `تم لصق ${res.added_rows} سطر بنجاح${res.added_columns?.length ? ` وإضافة ${res.added_columns.length} حقل جديد` : ""}!`
                : `Imported ${res.added_rows} row(s)${res.added_columns?.length ? ` and added ${res.added_columns.length} new column(s)` : ""}!`
            );
          } catch (err) {
            showToast(err.message || String(err), "error");
          }
        };
      },
      footerButtons: [
        { label: ar ? "إلغاء" : "Cancel", variant: "btn-ghost", onClick: (c) => c() },
        {
          label: ar ? "إدراج البيانات" : "Import Data",
          variant: "btn-primary",
          onClick: async () => {
            if (typeof pasteState.executeImport === "function") {
              await pasteState.executeImport();
            }
          },
        },
      ],
    });
  }

  function initGlobalPasteShortcut() {
    document.addEventListener("paste", (e) => {
      const app = window.SheetStudioApp;
      if (!app || app.state.view !== "sheet" || app.state.activeTab !== "data" || !app.state.activeSheet) return;
      const modalBackdrop = document.getElementById("modalBackdrop");
      if (modalBackdrop && !modalBackdrop.classList.contains("hidden")) return;

      const active = document.activeElement;
      if (active) {
        const tag = (active.tagName || "").toUpperCase();
        if (tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || active.isContentEditable) return;
      }

      const clipText = e.clipboardData ? e.clipboardData.getData("text/plain") : "";
      if (!clipText || !clipText.trim()) return;
      e.preventDefault();
      openStudioPasteModal(clipText);
    });
  }

  if (typeof document !== "undefined") {
    if (document.readyState === "loading") {
      document.addEventListener("DOMContentLoaded", initGlobalPasteShortcut);
    } else {
      initGlobalPasteShortcut();
    }
  }

  window.ExcelPasteUI = {
    open: openStudioPasteModal,
    parseClipboardGrid,
    autoDetectHasHeader,
    buildInitialMappings,
  };
})();
