/* SheetStudio v2 — Column Data Type & Formatting Editor Modal
 * Entry points:
 *  1) Clickable type/format pill in every Data Table column header
 *  2) "Type & Format" button inside Manage Columns modal
 * Uses POST /api/sheet/{name}/columns/format/preview and /columns/format
 */

window.ColumnFormatUI = (function () {
  const DEFAULT_CURRENCIES = [
    { symbol: "$", label_ar: "دولار ($)", label_en: "USD ($)", defaultPos: "prefix" },
    { symbol: "د.ع", label_ar: "دينار عراقي (د.ع)", label_en: "IQD (د.ع)", defaultPos: "suffix" },
    { symbol: "ر.س", label_ar: "ريال سعودي (ر.س)", label_en: "SAR (ر.س)", defaultPos: "suffix" },
    { symbol: "€", label_ar: "يورو (€)", label_en: "EUR (€)", defaultPos: "prefix" },
    { symbol: "د.إ", label_ar: "درهم إماراتي (د.إ)", label_en: "AED (د.إ)", defaultPos: "suffix" },
    { symbol: "£", label_ar: "جنيه (£)", label_en: "GBP (£)", defaultPos: "prefix" },
  ];

  const TYPE_DEFS = [
    { id: "text", badge: "Aa", ar: "نص", en: "Text" },
    { id: "number", badge: "123", ar: "رقم عشري", en: "Number" },
    { id: "integer", badge: "#", ar: "عدد صحيح", en: "Integer" },
    { id: "currency", badge: "$", ar: "عملة", en: "Currency" },
    { id: "percentage", badge: "%", ar: "نسبة مئوية", en: "Percentage" },
    { id: "date", badge: "📅", ar: "تاريخ", en: "Date" },
    { id: "datetime", badge: "⏱", ar: "تاريخ ووقت", en: "Date & Time" },
    { id: "boolean", badge: "✓", ar: "منطقي", en: "Boolean" },
  ];

  function getCurrencyPresets() {
    if (window.SheetFormat && Array.isArray(window.SheetFormat.CURRENCY_PRESETS) && window.SheetFormat.CURRENCY_PRESETS.length) {
      return window.SheetFormat.CURRENCY_PRESETS.map((p) => ({
        symbol: p.symbol,
        label_ar: p.label_ar || p.symbol,
        label_en: p.label_en || p.symbol,
        defaultPos: /[\u0600-\u06FF]/.test(p.symbol) ? "suffix" : "prefix",
      }));
    }
    return DEFAULT_CURRENCIES;
  }

  function buildInitialSpec(meta, col) {
    const existing = (meta && meta.column_formats && meta.column_formats[col]) || {};
    const inferred = (meta && meta.column_types && meta.column_types[col]) || "text";
    const allowedTypes = TYPE_DEFS.map((d) => d.id);
    const initialType = allowedTypes.includes(existing.type)
      ? existing.type
      : allowedTypes.includes(inferred)
        ? inferred
        : "text";

    return {
      type: initialType,
      decimals: existing.decimals != null ? Number(existing.decimals) : initialType === "integer" ? 0 : initialType === "percentage" ? 1 : 2,
      thousands: existing.thousands != null ? Boolean(existing.thousands) : true,
      currency_symbol: existing.currency_symbol || "$",
      currency_position: existing.currency_position || (/[\u0600-\u06FF]/.test(existing.currency_symbol || "") ? "suffix" : "prefix"),
      negative_style: existing.negative_style || "minus",
      percent_scale: existing.percent_scale || "auto",
      date_format: existing.date_format || "YYYY-MM-DD",
      bool_style: existing.bool_style || "yes_no",
      custom_prefix: existing.custom_prefix || "",
      custom_suffix: existing.custom_suffix || "",
    };
  }

  function open(sheetName, columnName) {
    const app = window.SheetStudioApp;
    if (!app || !sheetName || !columnName) return;
    const { state, t, api, escapeHtml, showToast, openModal, refreshAfterWorkbookMutation, getSheetMeta } = app;
    const meta = getSheetMeta(sheetName);
    if (!meta) return;
    const ar = state.lang === "ar";
    const presets = getCurrencyPresets();

    const spec = buildInitialSpec(meta, columnName);
    let convertValues = true;
    let onError = "keep";
    let defaultValue = "";
    let previewSeq = 0;
    let previewTimer = null;

    const typeCardsHtml = TYPE_DEFS.map(
      (td) => `
      <button type="button" class="cf-type-card ${spec.type === td.id ? "active" : ""}" data-cf-type="${td.id}">
        <span class="cf-type-badge">${escapeHtml(td.badge)}</span>
        <span class="cf-type-name">${escapeHtml(ar ? td.ar : td.en)}</span>
      </button>`
    ).join("");

    const currencyChipsHtml = presets
      .map(
        (p) => `
        <button type="button" class="cf-preset-chip ${spec.currency_symbol === p.symbol ? "active" : ""}" data-cf-cur="${escapeHtml(p.symbol)}" data-cf-pos="${p.defaultPos}">
          ${escapeHtml(ar ? p.label_ar : p.label_en)}
        </button>`
      )
      .join("");

    const bodyHtml = `
      <div class="cf-modal-layout">
        <div class="cf-col-banner">
          <div class="cf-col-banner-meta">
            <span class="cf-col-chip">${escapeHtml(sheetName)}</span>
            <span class="muted-text">/</span>
            <strong>${escapeHtml(columnName)}</strong>
          </div>
          <span class="muted-text">${ar ? "النوع المكتشف:" : "Inferred:"} <strong id="cfInferredBadge">${escapeHtml(t(`type_${(meta.column_types || {})[columnName] || "text"}`))}</strong></span>
        </div>

        <!-- Step 1: Data Type Picker -->
        <div class="cf-section">
          <div class="cf-section-title">${escapeHtml(t("colFormatDataType"))}</div>
          <div class="cf-type-grid" id="cfTypeGrid">${typeCardsHtml}</div>
        </div>

        <!-- Step 2: Format Options (context-aware) -->
        <div class="cf-section" id="cfOptionsSection">
          <div class="cf-section-title">${escapeHtml(t("colFormatOptions"))}</div>

          <!-- Currency block -->
          <div id="cfCurrencyBlock" class="cf-sub-block">
            <div class="form-group">
              <label>${escapeHtml(t("colFormatCurrencySymbol"))}</label>
              <div class="cf-preset-row" id="cfCurrencyPresets">${currencyChipsHtml}</div>
            </div>
            <div class="form-grid-2">
              <div class="form-group">
                <label>${escapeHtml(t("colFormatCustomSymbol"))}</label>
                <input id="cfCurrencyInput" class="input" value="${escapeHtml(spec.currency_symbol)}" placeholder="$ / د.ع / €" />
              </div>
              <div class="form-group">
                <label>${escapeHtml(t("colFormatCurrencyPos"))}</label>
                <div id="cfCurrencyPosSeg" class="segmented-control">
                  <button type="button" class="segmented-btn ${spec.currency_position === "prefix" ? "active" : ""}" data-val="prefix">${escapeHtml(t("colFormatPrefix"))}</button>
                  <button type="button" class="segmented-btn ${spec.currency_position === "suffix" ? "active" : ""}" data-val="suffix">${escapeHtml(t("colFormatSuffix"))}</button>
                </div>
              </div>
            </div>
          </div>

          <!-- Numeric / Currency / Percentage / Integer block -->
          <div id="cfNumericBlock" class="cf-sub-block">
            <div class="form-grid-3">
              <div class="form-group" id="cfDecimalsGroup">
                <label>${escapeHtml(t("colFormatDecimals"))} (0–6)</label>
                <select id="cfDecimalsSelect" class="input">
                  ${[0, 1, 2, 3, 4, 5, 6]
                    .map((d) => `<option value="${d}" ${spec.decimals === d ? "selected" : ""}>${d}</option>`)
                    .join("")}
                </select>
              </div>
              <div class="form-group">
                <label>${escapeHtml(t("colFormatNegativeStyle"))}</label>
                <select id="cfNegStyleSelect" class="input">
                  <option value="minus" ${spec.negative_style === "minus" ? "selected" : ""}>${escapeHtml(t("colFormatNegMinus"))}</option>
                  <option value="parens" ${spec.negative_style === "parens" ? "selected" : ""}>${escapeHtml(t("colFormatNegParens"))}</option>
                </select>
              </div>
              <div class="form-group">
                <label>${escapeHtml(t("colFormatThousands"))}</label>
                <label class="toggle-row" style="padding:7px 11px;min-height:38px;">
                  <span class="toggle-row-title" style="font-size:12.5px;">1,234</span>
                  <span class="toggle-switch">
                    <input type="checkbox" id="cfThousandsChk" ${spec.thousands ? "checked" : ""} />
                    <span class="toggle-slider"></span>
                  </span>
                </label>
              </div>
            </div>
          </div>

          <!-- Percentage scale block -->
          <div id="cfPercentBlock" class="cf-sub-block">
            <div class="form-group">
              <label>${escapeHtml(t("colFormatPercentScale"))}</label>
              <select id="cfPercentScaleSelect" class="input">
                <option value="auto" ${spec.percent_scale === "auto" ? "selected" : ""}>${escapeHtml(t("colFormatPercentAuto"))}</option>
                <option value="fraction" ${spec.percent_scale === "fraction" ? "selected" : ""}>${escapeHtml(t("colFormatPercentFraction"))}</option>
                <option value="whole" ${spec.percent_scale === "whole" ? "selected" : ""}>${escapeHtml(t("colFormatPercentWhole"))}</option>
              </select>
            </div>
          </div>

          <!-- Date / Datetime block -->
          <div id="cfDateBlock" class="cf-sub-block">
            <div class="form-group">
              <label>${escapeHtml(t("colFormatDatePattern"))}</label>
              <select id="cfDateFormatSelect" class="input">
                <option value="YYYY-MM-DD" ${spec.date_format === "YYYY-MM-DD" ? "selected" : ""}>YYYY-MM-DD (2026-04-15)</option>
                <option value="DD/MM/YYYY" ${spec.date_format === "DD/MM/YYYY" ? "selected" : ""}>DD/MM/YYYY (15/04/2026)</option>
                <option value="MM/DD/YYYY" ${spec.date_format === "MM/DD/YYYY" ? "selected" : ""}>MM/DD/YYYY (04/15/2026)</option>
                <option value="YYYY/MM/DD" ${spec.date_format === "YYYY/MM/DD" ? "selected" : ""}>YYYY/MM/DD (2026/04/15)</option>
              </select>
            </div>
          </div>

          <!-- Boolean block -->
          <div id="cfBoolBlock" class="cf-sub-block">
            <div class="form-group">
              <label>${escapeHtml(t("colFormatBoolStyle"))}</label>
              <select id="cfBoolStyleSelect" class="input">
                <option value="yes_no" ${spec.bool_style === "yes_no" ? "selected" : ""}>${escapeHtml(t("colFormatBoolYesNo"))}</option>
                <option value="true_false" ${spec.bool_style === "true_false" ? "selected" : ""}>${escapeHtml(t("colFormatBoolTrueFalse"))}</option>
                <option value="check" ${spec.bool_style === "check" ? "selected" : ""}>${escapeHtml(t("colFormatBoolCheck"))}</option>
              </select>
            </div>
          </div>

          <!-- Optional Custom Prefix/Suffix for general numbers/integers/text -->
          <div id="cfCustomAffixBlock" class="form-grid-2">
            <div class="form-group">
              <label>${escapeHtml(t("colFormatCustomPrefix"))}</label>
              <input id="cfCustomPrefix" class="input" value="${escapeHtml(spec.custom_prefix)}" placeholder="${ar ? "اختياري (مثال: #)" : "Optional (e.g. #)"}" />
            </div>
            <div class="form-group">
              <label>${escapeHtml(t("colFormatCustomSuffix"))}</label>
              <input id="cfCustomSuffix" class="input" value="${escapeHtml(spec.custom_suffix)}" placeholder="${ar ? "اختياري (مثال: كغم)" : "Optional (e.g. kg)"}" />
            </div>
          </div>
        </div>

        <!-- Step 3: Conversion Policy -->
        <div class="cf-section">
          <label class="toggle-row">
            <span class="toggle-row-text">
              <span class="toggle-row-title">${escapeHtml(t("colFormatConvertStored"))}</span>
              <span class="toggle-row-sub">${escapeHtml(t("colFormatConvertHint"))}</span>
            </span>
            <span class="toggle-switch">
              <input type="checkbox" id="cfConvertValuesChk" checked />
              <span class="toggle-slider"></span>
            </span>
          </label>
          <div id="cfOnErrorRow" class="form-grid-2" style="margin-top:4px;">
            <div class="form-group">
              <label>${escapeHtml(t("colFormatOnError"))}</label>
              <select id="cfOnErrorSelect" class="input">
                <option value="keep">${escapeHtml(t("colFormatErrKeep"))}</option>
                <option value="blank">${escapeHtml(t("colFormatErrBlank"))}</option>
                <option value="default">${escapeHtml(t("colFormatErrDefault"))}</option>
              </select>
            </div>
            <div class="form-group hidden" id="cfDefaultValGroup">
              <label>${escapeHtml(t("colFormatDefaultVal"))}</label>
              <input id="cfDefaultValInput" class="input" placeholder="0" />
            </div>
          </div>
        </div>

        <!-- Step 4: Live Preview -->
        <div class="cf-section cf-preview-section">
          <div class="cf-preview-head">
            <div class="cf-section-title" style="margin:0;">${escapeHtml(t("colFormatPreviewTitle"))}</div>
            <div class="cf-excel-fmt-wrap">
              <span class="muted-text">${escapeHtml(t("colFormatExcelFmt"))}:</span>
              <code id="cfExcelFmtCode" class="cf-code-pill" dir="ltr">General</code>
            </div>
          </div>
          <div id="cfPreviewStats" class="cf-preview-stats"></div>
          <div id="cfPreviewTableWrap" class="cf-preview-table-wrap">
            <div class="muted-text" style="padding:14px;text-align:center;">${ar ? "جاري تحميل المعاينة..." : "Loading live preview..."}</div>
          </div>
          <div id="cfFailedBox" class="cf-failed-box hidden"></div>
        </div>
      </div>
    `;

    openModal({
      title: `${t("colFormatTitle")} — ${columnName}`,
      wide: true,
      bodyHtml,
      onMount: (body) => {
        const typeGrid = body.querySelector("#cfTypeGrid");
        const curBlock = body.querySelector("#cfCurrencyBlock");
        const numBlock = body.querySelector("#cfNumericBlock");
        const decGroup = body.querySelector("#cfDecimalsGroup");
        const pctBlock = body.querySelector("#cfPercentBlock");
        const dateBlock = body.querySelector("#cfDateBlock");
        const boolBlock = body.querySelector("#cfBoolBlock");
        const affixBlock = body.querySelector("#cfCustomAffixBlock");

        const curInput = body.querySelector("#cfCurrencyInput");
        const curPosSeg = body.querySelector("#cfCurrencyPosSeg");
        const decSelect = body.querySelector("#cfDecimalsSelect");
        const negSelect = body.querySelector("#cfNegStyleSelect");
        const thouChk = body.querySelector("#cfThousandsChk");
        const pctScaleSel = body.querySelector("#cfPercentScaleSelect");
        const dateFmtSel = body.querySelector("#cfDateFormatSelect");
        const boolStyleSel = body.querySelector("#cfBoolStyleSelect");
        const prefixInp = body.querySelector("#cfCustomPrefix");
        const suffixInp = body.querySelector("#cfCustomSuffix");

        const convertChk = body.querySelector("#cfConvertValuesChk");
        const onErrorRow = body.querySelector("#cfOnErrorRow");
        const onErrorSel = body.querySelector("#cfOnErrorSelect");
        const defaultValGroup = body.querySelector("#cfDefaultValGroup");
        const defaultValInp = body.querySelector("#cfDefaultValInput");

        function syncVisibility() {
          const tp = spec.type;
          const isNum = tp === "number" || tp === "integer" || tp === "currency" || tp === "percentage";
          curBlock.classList.toggle("hidden", tp !== "currency");
          numBlock.classList.toggle("hidden", !isNum);
          decGroup.classList.toggle("hidden", tp === "integer");
          pctBlock.classList.toggle("hidden", tp !== "percentage");
          dateBlock.classList.toggle("hidden", tp !== "date" && tp !== "datetime");
          boolBlock.classList.toggle("hidden", tp !== "boolean");
          affixBlock.classList.toggle("hidden", tp === "currency" || tp === "date" || tp === "datetime" || tp === "boolean");
          onErrorRow.classList.toggle("hidden", !convertValues);
          defaultValGroup.classList.toggle("hidden", !convertValues || onError !== "default");
        }

        function readSpecFromControls() {
          spec.decimals = spec.type === "integer" ? 0 : Number(decSelect.value) || 0;
          spec.thousands = Boolean(thouChk.checked);
          spec.currency_symbol = curInput.value.trim() || "$";
          spec.negative_style = negSelect.value;
          spec.percent_scale = pctScaleSel.value;
          spec.date_format = dateFmtSel.value;
          spec.bool_style = boolStyleSel.value;
          spec.custom_prefix = prefixInp.value;
          spec.custom_suffix = suffixInp.value;
          convertValues = Boolean(convertChk.checked);
          onError = onErrorSel.value;
          defaultValue = defaultValInp.value;
        }

        async function runPreview() {
          readSpecFromControls();
          const seq = ++previewSeq;
          const statsEl = body.querySelector("#cfPreviewStats");
          const tableWrap = body.querySelector("#cfPreviewTableWrap");
          const excelCode = body.querySelector("#cfExcelFmtCode");
          const failedBox = body.querySelector("#cfFailedBox");

          try {
            const res = await api(`/api/sheet/${encodeURIComponent(sheetName)}/columns/format/preview`, {
              method: "POST",
              body: {
                column: columnName,
                format: { ...spec },
                convert_values: convertValues,
                on_error: onError,
                default_value: defaultValue,
                lang: state.lang,
              },
            });
            if (seq !== previewSeq) return;

            if (res.inferred_type && body.querySelector("#cfInferredBadge")) {
              body.querySelector("#cfInferredBadge").textContent = t(`type_${res.inferred_type}`);
            }
            excelCode.textContent = res.excel_num_fmt || "General";

            const convCount = res.convertible_count ?? 0;
            const failCount = res.failed_count ?? 0;
            const nonEmpty = res.non_empty_rows ?? 0;
            statsEl.innerHTML = `
              <span class="cf-stat-pill ok">✓ ${escapeHtml(t("colFormatConvertible"))}: <strong>${convCount}</strong> / ${nonEmpty}</span>
              <span class="cf-stat-pill ${failCount > 0 ? "warn" : "neutral"}">${failCount > 0 ? "⚠" : "•"} ${escapeHtml(t("colFormatFailed"))}: <strong>${failCount}</strong></span>
              <span class="cf-stat-pill neutral">${escapeHtml(t("totalRows"))}: <strong>${res.total_rows ?? 0}</strong></span>
            `;

            const samples = res.samples || [];
            if (!samples.length) {
              tableWrap.innerHTML = `<div class="muted-text" style="padding:14px;text-align:center;">${ar ? "لا توجد بيانات للمعاينة في هذا العمود" : "No sample values in this column"}</div>`;
            } else {
              tableWrap.innerHTML = `
                <table class="data-table cf-preview-table">
                  <thead>
                    <tr>
                      <th style="width:52px;">#</th>
                      <th>${escapeHtml(t("colFormatBefore"))}</th>
                      <th style="width:34px;text-align:center;">→</th>
                      <th>${escapeHtml(t("colFormatAfter"))}</th>
                      <th style="width:74px;text-align:center;">${escapeHtml(t("colFormatStatus"))}</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${samples
                      .slice(0, 8)
                      .map(
                        (s) => `
                        <tr>
                          <td class="muted-text">${escapeHtml(s.row_id ?? "")}</td>
                          <td><code class="cf-raw-val">${escapeHtml(s.before === "" || s.before == null ? "—" : String(s.before))}</code></td>
                          <td style="text-align:center;color:var(--accent);font-weight:800;">→</td>
                          <td><strong class="cf-after-val">${escapeHtml(s.after_display === "" || s.after_display == null ? "—" : String(s.after_display))}</strong></td>
                          <td style="text-align:center;">
                            <span class="status-badge ${s.ok ? "ok" : "warn"}">${s.ok ? "✓" : "!"}</span>
                          </td>
                        </tr>`
                      )
                      .join("")}
                  </tbody>
                </table>
              `;
            }

            const failed = res.failed_samples || [];
            if (failed.length > 0) {
              failedBox.classList.remove("hidden");
              failedBox.innerHTML = `
                <div class="cf-failed-title">⚠ ${ar ? `أمثلة قيم غير قابلة للتحويل (${failCount})` : `Sample unconvertible values (${failCount})`}</div>
                <div class="cf-failed-list">
                  ${failed
                    .slice(0, 5)
                    .map(
                      (f) => `<div class="cf-failed-item"><span>#${escapeHtml(f.row_id)}</span> <code>${escapeHtml(String(f.raw ?? ""))}</code> <span class="muted-text">— ${escapeHtml(f.reason || "")}</span></div>`
                    )
                    .join("")}
                </div>
              `;
            } else {
              failedBox.classList.add("hidden");
              failedBox.innerHTML = "";
            }
          } catch (err) {
            if (seq !== previewSeq) return;
            tableWrap.innerHTML = `<div class="muted-text" style="padding:12px;color:var(--danger);">${escapeHtml(err.message)}</div>`;
          }
        }

        function schedulePreview() {
          clearTimeout(previewTimer);
          previewTimer = setTimeout(runPreview, 140);
        }

        // Bind type cards
        typeGrid.querySelectorAll("[data-cf-type]").forEach((btn) => {
          btn.addEventListener("click", () => {
            const newType = btn.dataset.cfType;
            spec.type = newType;
            typeGrid.querySelectorAll("[data-cf-type]").forEach((b) => b.classList.toggle("active", b === btn));
            if (newType === "integer") decSelect.value = "0";
            else if (newType === "currency" || newType === "number") {
              if (decSelect.value === "0") decSelect.value = "2";
            } else if (newType === "percentage") {
              decSelect.value = "1";
            }
            syncVisibility();
            schedulePreview();
          });
        });

        // Currency presets
        body.querySelectorAll("[data-cf-cur]").forEach((chip) => {
          chip.addEventListener("click", () => {
            const sym = chip.dataset.cfCur;
            const pos = chip.dataset.cfPos || "prefix";
            curInput.value = sym;
            spec.currency_symbol = sym;
            spec.currency_position = pos;
            body.querySelectorAll("[data-cf-cur]").forEach((c) => c.classList.toggle("active", c === chip));
            curPosSeg.querySelectorAll(".segmented-btn").forEach((b) => b.classList.toggle("active", b.dataset.val === pos));
            schedulePreview();
          });
        });

        curPosSeg.querySelectorAll(".segmented-btn").forEach((btn) => {
          btn.addEventListener("click", () => {
            spec.currency_position = btn.dataset.val;
            curPosSeg.querySelectorAll(".segmented-btn").forEach((b) => b.classList.toggle("active", b === btn));
            schedulePreview();
          });
        });

        curInput.addEventListener("input", () => {
          body.querySelectorAll("[data-cf-cur]").forEach((c) => c.classList.toggle("active", c.dataset.cfCur === curInput.value.trim()));
          schedulePreview();
        });

        [decSelect, negSelect, thouChk, pctScaleSel, dateFmtSel, boolStyleSel, convertChk, onErrorSel].forEach((el) => {
          el.addEventListener("change", () => {
            readSpecFromControls();
            syncVisibility();
            schedulePreview();
          });
        });

        [prefixInp, suffixInp, defaultValInp].forEach((el) => {
          el.addEventListener("input", schedulePreview);
        });

        syncVisibility();
        runPreview();
      },
      footerButtons: [
        { label: t("cancel"), variant: "btn-ghost", onClick: (close) => close() },
        {
          label: t("colFormatApply"),
          variant: "btn-primary",
          onClick: async (close) => {
            try {
              const res = await api(`/api/sheet/${encodeURIComponent(sheetName)}/columns/format`, {
                method: "POST",
                body: {
                  column: columnName,
                  format: { ...spec },
                  convert_values: convertValues,
                  on_error: onError,
                  default_value: defaultValue,
                },
              });
              close();
              refreshAfterWorkbookMutation(res.workbook, { sheet: res.sheet, refreshView: true });
              showToast(
                t("colFormatAppliedToast", {
                  col: columnName,
                  converted: res.converted_count ?? 0,
                })
              );
            } catch (err) {
              showToast(err.message, "error");
            }
          },
        },
      ],
    });
  }

  return { open };
})();
