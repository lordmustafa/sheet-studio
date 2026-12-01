/* Zero-dependency HiDPI Canvas Chart Renderer (Bar, Horizontal Bar, Line/Area, Donut)
 * Works 100% offline, supports Dark/Light theme, Arabic/English labels, nice axis ticks,
 * bidi-safe legends, hover tooltips & PNG export.
 */

window.ExcelCharts = (function () {
  const PALETTE = [
    "#10b981", "#3b82f6", "#8b5cf6", "#f59e0b", "#ec4899",
    "#06b6d4", "#f97316", "#6366f1", "#14b8a6", "#ef4444",
    "#84cc16", "#a855f7",
  ];

  function fmtNum(n) {
    if (n === null || n === undefined || Number.isNaN(Number(n))) return "0";
    const num = Number(n);
    if (Math.abs(num) >= 1e9) return (num / 1e9).toFixed(2) + "B";
    if (Math.abs(num) >= 1e6) return (num / 1e6).toFixed(2) + "M";
    if (Math.abs(num) >= 1e4) return Math.round(num).toLocaleString("en-US");
    const rounded = Math.round(num * 100) / 100;
    return rounded.toLocaleString("en-US", { maximumFractionDigits: 2 });
  }

  function truncate(str, max = 16) {
    const s = String(str ?? "");
    return s.length > max ? s.slice(0, max - 1) + "…" : s;
  }

  // Compute human-friendly round tick intervals (1, 2, 5 * 10^n) so integer counts never show decimals
  function computeNiceScale(minVal, maxVal, maxTicks = 4) {
    const lo = Math.min(0, minVal);
    let hi = Math.max(maxVal, 1);
    const allIntegers = Number.isInteger(lo) && Number.isInteger(maxVal);
    if (hi === lo) hi = lo + 1;

    const rawStep = (hi - lo) / maxTicks;
    const mag = Math.pow(10, Math.floor(Math.log10(rawStep)));
    const residual = rawStep / mag;
    let niceStep;
    if (residual <= 1) niceStep = 1 * mag;
    else if (residual <= 2) niceStep = 2 * mag;
    else if (residual <= 2.5 && !allIntegers) niceStep = 2.5 * mag;
    else if (residual <= 5) niceStep = 5 * mag;
    else niceStep = 10 * mag;

    if (allIntegers && niceStep < 1) niceStep = 1;

    const niceMin = Math.floor(lo / niceStep) * niceStep;
    const niceMax = Math.ceil((hi * 1.04) / niceStep) * niceStep;
    const ticks = [];
    for (let v = niceMin; v <= niceMax + niceStep * 0.001; v += niceStep) {
      ticks.push(Math.round(v * 1e6) / 1e6);
    }
    return { min: niceMin, max: ticks[ticks.length - 1] || niceMax, ticks };
  }

  function getThemeColors() {
    const style = getComputedStyle(document.documentElement);
    return {
      text: style.getPropertyValue("--text").trim() || "#f1f5f9",
      muted: style.getPropertyValue("--text-muted").trim() || "#94a3b8",
      grid: style.getPropertyValue("--border").trim() || "rgba(148,163,184,0.16)",
      bg: style.getPropertyValue("--surface").trim() || "#111c33",
      font: style.getPropertyValue("--font-family").trim() || "sans-serif",
      isAr: document.documentElement.lang === "ar",
    };
  }

  function render(container, { type = "bar", items = [] } = {}) {
    if (!container) return null;
    container.innerHTML = "";

    if (!items || !items.length) {
      container.innerHTML = `<div style="height:100%;display:flex;align-items:center;justify-content:center;color:var(--text-muted);font-size:13px;">—</div>`;
      return null;
    }

    const canvas = document.createElement("canvas");
    canvas.className = "chart-canvas";
    canvas.dir = "ltr";
    const tooltip = document.createElement("div");
    tooltip.className = "chart-tooltip";
    container.appendChild(canvas);
    container.appendChild(tooltip);

    const dpr = Math.max(window.devicePixelRatio || 1, 2);
    const rect = container.getBoundingClientRect();
    const width = Math.max(rect.width || 520, 260);
    const height = Math.max(rect.height || 260, 210);

    canvas.width = Math.round(width * dpr);
    canvas.height = Math.round(height * dpr);
    canvas.style.width = `${width}px`;
    canvas.style.height = `${height}px`;

    const ctx = canvas.getContext("2d");
    ctx.scale(dpr, dpr);

    const colors = getThemeColors();
    const hitAreas = [];

    function drawBackground() {
      ctx.clearRect(0, 0, width, height);
    }

    function drawBar() {
      drawBackground();
      const pad = { top: 26, right: 20, bottom: 56, left: 64 };
      const plotW = width - pad.left - pad.right;
      const plotH = height - pad.top - pad.bottom;
      const rawMax = Math.max(...items.map((d) => Math.max(0, Number(d.value) || 0)), 1);
      const scale = computeNiceScale(0, rawMax, 4);
      const niceMax = Math.max(scale.max, 1);

      ctx.font = `600 11px ${colors.font}`;
      ctx.textAlign = "right";
      ctx.textBaseline = "middle";
      scale.ticks.forEach((val) => {
        const y = pad.top + plotH - (val / niceMax) * plotH;
        ctx.strokeStyle = colors.grid;
        ctx.lineWidth = 1;
        ctx.beginPath();
        ctx.moveTo(pad.left, y);
        ctx.lineTo(width - pad.right, y);
        ctx.stroke();

        ctx.fillStyle = colors.muted;
        ctx.fillText(fmtNum(val), pad.left - 8, y);
      });

      const slotW = plotW / items.length;
      const barW = Math.min(Math.max(slotW * 0.6, 10), 54);

      items.forEach((d, idx) => {
        const val = Math.max(0, Number(d.value) || 0);
        const barH = (val / niceMax) * plotH;
        const x = pad.left + idx * slotW + (slotW - barW) / 2;
        const y = pad.top + plotH - barH;
        const color = PALETTE[idx % PALETTE.length];

        const r = Math.min(6, barW / 2, barH);
        ctx.fillStyle = color;
        ctx.beginPath();
        ctx.moveTo(x, pad.top + plotH);
        ctx.lineTo(x, y + r);
        ctx.quadraticCurveTo(x, y, x + r, y);
        ctx.lineTo(x + barW - r, y);
        ctx.quadraticCurveTo(x + barW, y, x + barW, y + r);
        ctx.lineTo(x + barW, pad.top + plotH);
        ctx.closePath();
        ctx.fill();

        if (items.length <= 12) {
          ctx.fillStyle = colors.text;
          ctx.font = `700 11px ${colors.font}`;
          ctx.textAlign = "center";
          ctx.textBaseline = "bottom";
          ctx.fillText(fmtNum(val), x + barW / 2, y - 4);
        }

        ctx.save();
        ctx.translate(x + barW / 2, pad.top + plotH + 10);
        if (items.length > 6) ctx.rotate(-0.4);
        ctx.fillStyle = colors.muted;
        ctx.font = `600 11px ${colors.font}`;
        ctx.textAlign = items.length > 6 ? "right" : "center";
        ctx.textBaseline = "top";
        ctx.fillText(truncate(d.label, 14), 0, 0);
        ctx.restore();

        hitAreas.push({ kind: "rect", x, y, w: barW, h: Math.max(barH, 8), item: d, color });
      });
    }

    function drawHBar() {
      drawBackground();
      const shown = items.slice(0, 12);
      const labelW = Math.min(125, Math.round(width * 0.3));
      const valPadRight = 72;
      const pad = { top: 14, right: valPadRight, bottom: 18, left: labelW };
      const plotW = Math.max(width - pad.left - pad.right, 70);
      const plotH = height - pad.top - pad.bottom;
      const maxVal = Math.max(...shown.map((d) => Math.max(0, Number(d.value) || 0)), 1);
      const slotH = plotH / shown.length;
      const barH = Math.min(Math.max(slotH * 0.6, 10), 26);

      shown.forEach((d, idx) => {
        const val = Math.max(0, Number(d.value) || 0);
        const barW = (val / maxVal) * plotW;
        const y = pad.top + idx * slotH + (slotH - barH) / 2;
        const x = pad.left;
        const color = PALETTE[idx % PALETTE.length];

        ctx.fillStyle = colors.grid;
        ctx.beginPath();
        ctx.roundRect(x, y, plotW, barH, 5);
        ctx.fill();

        ctx.fillStyle = color;
        ctx.beginPath();
        ctx.roundRect(x, y, Math.max(barW, 4), barH, 5);
        ctx.fill();

        ctx.fillStyle = colors.text;
        ctx.font = `600 11.5px ${colors.font}`;
        ctx.textAlign = "right";
        ctx.textBaseline = "middle";
        ctx.fillText(truncate(d.label, 15), pad.left - 8, y + barH / 2);

        ctx.fillStyle = colors.muted;
        ctx.font = `700 11px ${colors.font}`;
        ctx.textAlign = "left";
        ctx.fillText(fmtNum(val), x + Math.max(barW, 4) + 8, y + barH / 2);

        hitAreas.push({ kind: "rect", x, y, w: Math.max(barW, 20), h: barH, item: d, color });
      });
    }

    function drawLine() {
      drawBackground();
      const pad = { top: 26, right: 24, bottom: 54, left: 64 };
      const plotW = width - pad.left - pad.right;
      const plotH = height - pad.top - pad.bottom;
      const rawMax = Math.max(...items.map((d) => Number(d.value) || 0), 1);
      const rawMin = Math.min(...items.map((d) => Number(d.value) || 0), 0);
      const scale = computeNiceScale(rawMin, rawMax, 4);
      const range = Math.max(scale.max - scale.min, 1);

      ctx.font = `600 11px ${colors.font}`;
      ctx.textAlign = "right";
      ctx.textBaseline = "middle";
      scale.ticks.forEach((val) => {
        const y = pad.top + plotH - ((val - scale.min) / range) * plotH;
        ctx.strokeStyle = colors.grid;
        ctx.beginPath();
        ctx.moveTo(pad.left, y);
        ctx.lineTo(width - pad.right, y);
        ctx.stroke();
        ctx.fillStyle = colors.muted;
        ctx.fillText(fmtNum(val), pad.left - 8, y);
      });

      const pts = items.map((d, idx) => {
        const x = items.length === 1
          ? pad.left + plotW / 2
          : pad.left + (idx / (items.length - 1)) * plotW;
        const y = pad.top + plotH - (((Number(d.value) || 0) - scale.min) / range) * plotH;
        return { x, y, item: d };
      });

      const grad = ctx.createLinearGradient(0, pad.top, 0, pad.top + plotH);
      grad.addColorStop(0, "rgba(16, 185, 129, 0.34)");
      grad.addColorStop(1, "rgba(16, 185, 129, 0.0)");

      ctx.beginPath();
      ctx.moveTo(pts[0].x, pad.top + plotH);
      pts.forEach((p) => ctx.lineTo(p.x, p.y));
      ctx.lineTo(pts[pts.length - 1].x, pad.top + plotH);
      ctx.closePath();
      ctx.fillStyle = grad;
      ctx.fill();

      ctx.beginPath();
      pts.forEach((p, idx) => (idx === 0 ? ctx.moveTo(p.x, p.y) : ctx.lineTo(p.x, p.y)));
      ctx.strokeStyle = "#10b981";
      ctx.lineWidth = 2.8;
      ctx.lineJoin = "round";
      ctx.stroke();

      pts.forEach((p, idx) => {
        ctx.fillStyle = "#10b981";
        ctx.beginPath();
        ctx.arc(p.x, p.y, 4.5, 0, Math.PI * 2);
        ctx.fill();
        ctx.strokeStyle = colors.bg;
        ctx.lineWidth = 2;
        ctx.stroke();

        const stepLabel = Math.max(1, Math.ceil(items.length / 10));
        if (idx % stepLabel === 0 || idx === items.length - 1) {
          ctx.save();
          ctx.translate(p.x, pad.top + plotH + 10);
          if (items.length > 6) ctx.rotate(-0.38);
          ctx.fillStyle = colors.muted;
          ctx.font = `600 11px ${colors.font}`;
          ctx.textAlign = items.length > 6 ? "right" : "center";
          ctx.textBaseline = "top";
          ctx.fillText(truncate(p.item.label, 14), 0, 0);
          ctx.restore();
        }

        hitAreas.push({ kind: "circle", x: p.x, y: p.y, r: 12, item: p.item, color: "#10b981" });
      });
    }

    function drawDonut() {
      drawBackground();
      const shown = items.slice(0, 10);
      const total = shown.reduce((s, d) => s + Math.max(0, Number(d.value) || 0), 0) || 1;
      const legendW = width > 370 ? Math.min(185, Math.round(width * 0.44)) : 0;
      const cx = (width - legendW) / 2;
      const cy = height / 2;
      const outerR = Math.max(40, Math.min((width - legendW) * 0.4, height * 0.4));
      const innerR = outerR * 0.58;

      let startAngle = -Math.PI / 2;
      shown.forEach((d, idx) => {
        const val = Math.max(0, Number(d.value) || 0);
        const slice = (val / total) * Math.PI * 2;
        const endAngle = startAngle + slice;
        const color = PALETTE[idx % PALETTE.length];

        ctx.beginPath();
        ctx.arc(cx, cy, outerR, startAngle, endAngle);
        ctx.arc(cx, cy, innerR, endAngle, startAngle, true);
        ctx.closePath();
        ctx.fillStyle = color;
        ctx.fill();

        hitAreas.push({
          kind: "arc",
          cx,
          cy,
          innerR,
          outerR,
          startAngle,
          endAngle,
          item: { ...d, share_pct: ((val / total) * 100).toFixed(1) },
          color,
        });

        startAngle = endAngle;
      });

      ctx.fillStyle = colors.text;
      ctx.font = `800 17px ${colors.font}`;
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillText(fmtNum(total), cx, cy - 6);
      ctx.fillStyle = colors.muted;
      ctx.font = `600 11px ${colors.font}`;
      ctx.fillText(colors.isAr ? "الإجمالي" : "Total", cx, cy + 14);

      if (legendW > 0) {
        const lx = width - legendW + 8;
        let ly = Math.max(16, (height - shown.length * 23) / 2);
        shown.forEach((d, idx) => {
          const pct = ((Math.max(0, Number(d.value) || 0) / total) * 100).toFixed(1);
          ctx.fillStyle = PALETTE[idx % PALETTE.length];
          ctx.beginPath();
          ctx.roundRect(lx, ly, 10, 10, 3);
          ctx.fill();

          ctx.fillStyle = colors.text;
          ctx.font = `600 11px ${colors.font}`;
          ctx.textAlign = "left";
          ctx.textBaseline = "middle";
          // Use Unicode LTR isolate (\u2066...\u2069) so percentages never bidi-flip next to Arabic text
          ctx.fillText(`\u2066${pct}%\u2069 — ${truncate(d.label, 12)}`, lx + 16, ly + 5);
          ly += 23;
        });
      }
    }

    if (type === "hbar") drawHBar();
    else if (type === "line") drawLine();
    else if (type === "donut") drawDonut();
    else drawBar();

    canvas.addEventListener("mousemove", (e) => {
      const r = canvas.getBoundingClientRect();
      const mx = e.clientX - r.left;
      const my = e.clientY - r.top;

      let hit = null;
      for (const area of hitAreas) {
        if (area.kind === "rect") {
          if (mx >= area.x && mx <= area.x + area.w && my >= area.y && my <= area.y + area.h) {
            hit = area;
            break;
          }
        } else if (area.kind === "circle") {
          if (Math.hypot(mx - area.x, my - area.y) <= area.r) {
            hit = area;
            break;
          }
        } else if (area.kind === "arc") {
          const dist = Math.hypot(mx - area.cx, my - area.cy);
          if (dist >= area.innerR && dist <= area.outerR) {
            let ang = Math.atan2(my - area.cy, mx - area.cx);
            if (ang < -Math.PI / 2) ang += Math.PI * 2;
            if (ang >= area.startAngle && ang <= area.endAngle) {
              hit = area;
              break;
            }
          }
        }
      }

      if (hit) {
        const pctText = hit.item.share_pct != null ? ` <bdi>(${hit.item.share_pct}%)</bdi>` : "";
        tooltip.innerHTML = `<span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:${hit.color};margin-inline-end:6px;"></span><bdi>${hit.item.label}</bdi>: <strong dir="ltr">${fmtNum(hit.item.value)}</strong>${pctText}`;
        tooltip.style.opacity = "1";
        tooltip.style.left = `${Math.min(mx + 12, Math.max(8, width - 175))}px`;
        tooltip.style.top = `${Math.max(my - 36, 8)}px`;
      } else {
        tooltip.style.opacity = "0";
      }
    });

    canvas.addEventListener("mouseleave", () => {
      tooltip.style.opacity = "0";
    });

    return {
      downloadPng(filename = "chart.png") {
        const exportCanvas = document.createElement("canvas");
        exportCanvas.width = canvas.width;
        exportCanvas.height = canvas.height;
        const ectx = exportCanvas.getContext("2d");
        ectx.fillStyle = colors.bg;
        ectx.fillRect(0, 0, exportCanvas.width, exportCanvas.height);
        ectx.drawImage(canvas, 0, 0);
        const link = document.createElement("a");
        link.download = filename;
        link.href = exportCanvas.toDataURL("image/png");
        link.click();
      },
    };
  }

  return { render, fmtNum, PALETTE };
})();
