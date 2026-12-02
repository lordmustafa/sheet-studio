// HiDPI Canvas rendering. Hit regions and drawing share logical CSS-pixel coordinates.
window.ExcelCharts = (function () {
  "use strict";
  const PALETTE = ["#10b981", "#3b82f6", "#8b5cf6", "#f59e0b", "#ec4899", "#06b6d4",
    "#f97316", "#6366f1", "#14b8a6", "#ef4444", "#84cc16", "#a855f7"];
  const instances = new WeakMap(), tau = 2 * Math.PI;
  const color = i => PALETTE[i % PALETTE.length];
  const numeric = n => Number.isFinite(Number(n)) ? Number(n) : 0;
  const fmtNum = n => numeric(n).toLocaleString("en-US", { maximumSignificantDigits: 6 });
  const extent = values => values.reduce(([lo, hi], v) => [Math.min(lo, v), Math.max(hi, v)], [Infinity, -Infinity]);
  function computeNiceScale(lo, hi, includeZero = true) {
    if (!Number.isFinite(lo) || !Number.isFinite(hi)) [lo, hi] = [0, 1];
    if (includeZero) { lo = Math.min(lo, 0); hi = Math.max(hi, 0); }
    if (hi === lo) {
      const delta = Math.abs(hi) * .1 || 1;
      hi += delta;
      if (!includeZero) lo -= delta;
    }
    const rough = (hi - lo) / 4, magnitude = 10 ** Math.floor(Math.log10(rough));
    let step = ([1, 2, 2.5, 5, 10].find(n => n * magnitude >= rough) || 10) * magnitude;
    if (includeZero && Number.isInteger(hi) && Number.isInteger(lo)) step = Math.max(step, 1);
    const start = Math.floor(lo / step), end = Math.ceil(hi / step);
    const ticks = Array.from({ length: end - start + 1 }, (_, i) => Number(((start + i) * step).toPrecision(12)));
    return { min: start * step, max: end * step, ticks };
  }

  function render(container, options = {}) {
    if (!container) return null;
    instances.get(container)?.destroy();
    const { type = "bar", onSelect, activeLabel } = options;
    const format = options.formatValue || fmtNum;
    const canvas = document.createElement("canvas"), tip = document.createElement("div");
    canvas.className = "chart-canvas";
    canvas.dir = "ltr";
    canvas.setAttribute("role", "img");
    canvas.setAttribute("aria-label", options.title || type);
    tip.className = "chart-tooltip";
    tip.style.maxWidth = "95%";
    tip.style.overflow = "hidden";
    tip.style.textOverflow = "ellipsis";
    container.replaceChildren(canvas, tip);
    const ctx = canvas.getContext("2d");
    let width, height, dpr, theme, hits = [], destroyed = false;
    const rawItems = options.items || [];
    const items = type === "histogram" && options.bins?.length ? options.bins.map(b => ({ ...b, value: b.count })) : rawItems;

    function text(label, x, y, align = "center", maxWidth = width, ink = theme.text, size = 11) {
      ctx.globalAlpha = 1;
      ctx.font = "600 " + size + "px " + theme.font;
      ctx.fillStyle = ink;
      ctx.direction = /[\u0590-\u08ff]/.test(label) ? "rtl" : "ltr";
      ctx.textBaseline = "middle";
      ctx.textAlign = align;
      const s = String(label ?? "");
      if (maxWidth <= 0) return;
      if (ctx.measureText(s).width <= maxWidth) ctx.fillText(s, x, y);
      else {
        let lo = 0, hi = s.length;
        while (lo < hi) {
          const mid = Math.ceil((lo + hi) / 2);
          if (ctx.measureText(s.slice(0, mid) + "…").width <= maxWidth) lo = mid;
          else hi = mid - 1;
        }
        ctx.fillText(s.slice(0, lo) + "…", x, y, maxWidth);
      }
    }
    function path(points, closed = false) {
      ctx.beginPath();
      points.forEach(([x, y], i) => i ? ctx.lineTo(x, y) : ctx.moveTo(x, y));
      if (closed) ctx.closePath();
    }
    function stroke(points, ink = theme.grid, lineWidth = 1) {
      path(points);
      ctx.strokeStyle = ink;
      ctx.lineWidth = lineWidth;
      ctx.stroke();
    }
    function paint(label, ink) {
      ctx.globalAlpha = activeLabel != null && activeLabel !== "" && String(activeLabel) !== String(label) ? .35 : 1;
      ctx.fillStyle = ink;
    }
    function register(item, contains) {
      const payload = { label: String(item.label ?? ""), value: numeric(item.value) };
      for (const prop of ["seriesName", "min", "max", "rowId"]) if (item[prop] != null) payload[prop] = item[prop];
      hits.push({ payload, contains, share: item.share_pct });
    }
    function rectangle(x1, y1, x2, y2, item, ink) {
      const x = Math.min(x1, x2), y = Math.min(y1, y2), w = Math.abs(x2 - x1), h = Math.abs(y2 - y1);
      paint(item.label, ink);
      ctx.fillRect(x, y, w, h);
      ctx.globalAlpha = 1;
      register(item, (mx, my) => mx >= x && mx <= x + Math.max(1, w) && my >= y && my <= y + Math.max(1, h));
    }
    function dot(x, y, item, ink) {
      paint(item.label, ink);
      ctx.beginPath(); ctx.arc(x, y, 4, 0, tau); ctx.fill();
      ctx.globalAlpha = 1;
      register(item, (mx, my) => Math.hypot(mx - x, my - y) <= 8);
    }
    function empty() { text(theme.ar ? "لا توجد بيانات" : "No data", width / 2, height / 2, "center", width, theme.muted, 13); }

    function cartesian() {
      const scatter = type === "scatter", horizontal = type === "hbar";
      const series = ["stacked_bar", "grouped_bar"].includes(type) && options.series?.length ? options.series : null;
      const labels = series ? options.labels || [] : items.map(i => i.label);
      const points = options.points || [];
      if (scatter ? !points.length : !labels.length) return empty();
      let top = 16;
      if (series) {
        const cols = Math.max(1, Math.floor(width / 100)), slot = width / cols;
        const shown = Math.min(series.length, cols * Math.max(1, Math.floor(height / 65)));
        for (let i = 0; i < shown; i++) {
          const x = (i % cols) * slot + 4, y = Math.floor(i / cols) * 17 + 9;
          ctx.fillStyle = color(i); ctx.fillRect(x, y - 4, 8, 8);
          text(i === shown - 1 && shown < series.length ? series[i].name + " (+" + (series.length - shown) + ")" : series[i].name, x + 12, y, "left", slot - 18);
        }
        top += Math.ceil(shown / cols) * 17;
      }
      const left = horizontal ? Math.min(115, width * .28) : Math.min(scatter ? 78 : 65, width * .25);
      const right = width - 16, bottom = height - (scatter ? 45 : 33);
      const w = Math.max(1, right - left), h = Math.max(1, bottom - top);
      let lo, hi;
      if (series) {
        lo = 0; hi = 0;
        labels.forEach((_, i) => {
          let pos = 0, neg = 0;
          for (const s of series) {
            const n = numeric(s.values[i]);
            if (type === "stacked_bar") { pos += Math.max(0, n); neg += Math.min(0, n); }
            else { pos = Math.max(pos, n); neg = Math.min(neg, n); }
          }
          lo = Math.min(lo, neg); hi = Math.max(hi, pos);
        });
      } else [lo, hi] = extent(scatter ? points.map(p => numeric(p.y)) : items.map(d => numeric(d.value)));
      const scale = computeNiceScale(lo, hi, !scatter);
      const y = v => bottom - h * (v - scale.min) / (scale.max - scale.min);
      const horizontalX = v => left + w * (v - scale.min) / (scale.max - scale.min);
      for (const tick of scale.ticks) {
        const ink = tick === 0 ? theme.muted : theme.grid;
        if (horizontal) {
          const x = horizontalX(tick);
          stroke([[x, top], [x, bottom]], ink);
          text(format(tick), x, bottom + 15, "center", w / scale.ticks.length, theme.muted);
        } else {
          const yy = y(tick);
          stroke([[left, yy], [right, yy]], ink);
          text(format(tick), left - 5, yy, "right", left - (scatter ? 20 : 5), theme.muted);
        }
      }
      if (scatter) {
        const xs = points.map(p => numeric(p.x)), ys = points.map(p => numeric(p.y));
        const xscale = computeNiceScale(...extent(xs), false);
        const x = v => left + w * (v - xscale.min) / (xscale.max - xscale.min);
        xscale.ticks.forEach(t => text(fmtNum(t), x(t), bottom + 11, "center", w / xscale.ticks.length, theme.muted));
        text(options.xLabel || options.x_label, (left + right) / 2, height - 7, "center", w);
        ctx.save(); ctx.translate(9, (top + bottom) / 2); ctx.rotate(-Math.PI / 2);
        text(options.yLabel || options.y_label, 0, 0, "center", h); ctx.restore();
        const meanX = xs.reduce((a, b) => a + b, 0) / xs.length, meanY = ys.reduce((a, b) => a + b, 0) / ys.length;
        let xx = 0, xy = 0;
        xs.forEach((v, i) => { xx += (v - meanX) ** 2; xy += (v - meanX) * (ys[i] - meanY); });
        if (xx > 0) {
          ctx.save(); ctx.beginPath(); ctx.rect(left, top, w, h); ctx.clip(); ctx.setLineDash([5, 4]);
          stroke(extent(xs).map(v => [x(v), y(meanY + xy / xx * (v - meanX))]), color(2), 1.6); ctx.restore();
        }
        points.forEach((p, i) => dot(x(xs[i]), y(ys[i]), { label: p.label ?? xs[i], value: ys[i], rowId: p.row_id }, color(0)));
        return;
      }

      const slot = (horizontal ? h : w) / labels.length, bar = Math.min(54, slot * (type === "histogram" ? .94 : .72));
      const center = i => (horizontal ? top : left) + slot * (i + .5);
      const skip = Math.max(1, Math.ceil((horizontal ? 17 : 46) / slot));
      labels.forEach((label, i) => {
        if (i % skip) return;
        if (horizontal) text(label, left - 6, center(i), "right", left - 10);
        else text(label, center(i), bottom + 15, "center", slot * skip - 3, theme.muted);
      });
      if (type === "line" || type === "area") {
        const coords = items.map((it, i) => [center(i), y(numeric(it.value))]);
        if (type === "area") {
          const gradient = ctx.createLinearGradient(0, top, 0, bottom);
          gradient.addColorStop(0, "#10b98180"); gradient.addColorStop(1, "#10b98120");
          path([[center(0), y(0)], ...coords, [center(coords.length - 1), y(0)]], true);
          ctx.fillStyle = gradient; ctx.fill();
        }
        stroke(coords, color(0), 2.5);
        items.forEach((item, i) => dot(...coords[i], item, color(0)));
      } else if (series) {
        labels.forEach((label, i) => {
          let positive = 0, negative = 0;
          series.forEach((s, j) => {
            const v = numeric(s.values[i]), item = { label, value: v, seriesName: s.name };
            let start = 0, x = center(i) - bar / 2, sw = bar;
            if (type === "grouped_bar") { sw /= series.length; x += j * sw; }
            else if (v < 0) { start = negative; negative += v; }
            else { start = positive; positive += v; }
            rectangle(x, y(start), x + sw, y(start + v), item, color(j));
          });
        });
      } else items.forEach((item, i) => {
        const c = center(i), v = numeric(item.value);
        if (horizontal) rectangle(horizontalX(0), c - bar / 2, horizontalX(v), c + bar / 2, item, color(i));
        else rectangle(c - bar / 2, y(0), c + bar / 2, y(v), item, type === "histogram" ? color(0) : color(i));
      });
    }

    function circular() {
      const positive = items.filter(i => numeric(i.value) > 0);
      const total = positive.reduce((s, i) => s + numeric(i.value), 0);
      if (!total) return empty();
      const side = width >= 350, columns = Math.max(1, Math.floor(width / 100));
      const cap = side ? Math.min(10, Math.max(2, Math.floor(height / 18))) : Math.min(8, 2 * columns);
      const shown = positive.slice(0, cap);
      if (positive.length > cap) shown[cap - 1] = { label: theme.ar ? "أخرى" : "Other", value: positive.slice(cap - 1).reduce((s, i) => s + numeric(i.value), 0) };
      const plotW = side ? width * .56 : width, plotH = side ? height : height - Math.ceil(shown.length / columns) * 18 - 8;
      const cx = plotW / 2, cy = plotH / 2, radius = Math.max(1, Math.min(plotW, plotH) * .42);
      const inner = type === "donut" ? radius * .58 : 0;
      let start = -Math.PI / 2;
      shown.forEach((item, i) => {
        const fraction = numeric(item.value) / total, end = start + fraction * tau, begin = start;
        paint(item.label, color(i));
        ctx.beginPath(); ctx.arc(cx, cy, radius, start, end);
        if (inner) ctx.arc(cx, cy, inner, end, start, true); else ctx.lineTo(cx, cy);
        ctx.closePath(); ctx.fill(); ctx.globalAlpha = 1;
        const share = Math.round(fraction * 100) + "%";
        if (!inner && fraction >= .075) text(share, cx + Math.cos((start + end) / 2) * radius * .65, cy + Math.sin((start + end) / 2) * radius * .65, "center", radius * .6, "#101827");
        const lx = side ? plotW + 2 : (i % columns) * width / columns + 3;
        const ly = side ? (height - shown.length * 18) / 2 + i * 18 + 9 : plotH + Math.floor(i / columns) * 18 + 9;
        ctx.fillStyle = color(i); ctx.fillRect(lx, ly - 4, 8, 8);
        text(item.label + " \u2066" + share + "\u2069", lx + 12, ly, "left", (side ? width - plotW : width / columns) - 16);
        register({ ...item, share_pct: +(fraction * 100).toFixed(1) }, (x, y) => {
          const d = Math.hypot(x - cx, y - cy);
          let angle = Math.atan2(y - cy, x - cx);
          if (angle < -Math.PI / 2) angle += tau;
          return d >= inner && d <= radius && angle >= begin && angle <= end;
        });
        start = end;
      });
      if (inner) { text(format(total), cx, cy - 7, "center", inner * 1.8, theme.text, 17); text(theme.ar ? "الإجمالي" : "Total", cx, cy + 11, "center", inner * 1.8, theme.muted); }
    }

    function funnel() {
      const values = items.map(i => Math.max(0, numeric(i.value))), peak = extent(values)[1];
      if (!peak) return empty();
      const slot = (height - 16) / items.length, col = Math.min(width * .33, 160), half = (width - col - 12) / 2, cx = col + half;
      values.forEach((v, i) => {
        const y = 8 + i * slot, nextY = y + slot * .9;
        const a = half * v / peak, b = half * (values[i + 1] ?? v * .8) / peak;
        paint(items[i].label, color(i)); path([[cx - a, y], [cx + a, y], [cx + b, nextY], [cx - b, nextY]], true); ctx.fill();
        const conversion = values[0] ? Math.round(100 * v / values[0]) + "%" : "—";
        text(items[i].label + " \u2066" + conversion + "\u2069", col - 5, (y + nextY) / 2, "right", col - 7);
        register(items[i], (x, yy) => yy >= y && yy <= nextY && Math.abs(x - cx) <= a + (b - a) * (yy - y) / (nextY - y));
      });
    }

    function radar() {
      const n = items.length, [lo, hi] = extent(items.map(i => numeric(i.value)));
      const scale = computeNiceScale(lo, hi), cx = width / 2, cy = height / 2, radius = Math.min(width * .3, height * .34);
      const vertex = (i, ratio) => { const ang = tau * i / n - Math.PI / 2; return [cx + Math.cos(ang) * radius * ratio, cy + Math.sin(ang) * radius * ratio]; };
      for (const ring of [.25, .5, .75, 1]) { path(items.map((_, i) => vertex(i, ring)), true); ctx.strokeStyle = theme.grid; ctx.lineWidth = 1; ctx.stroke(); }
      items.forEach((it, i) => {
        stroke([[cx, cy], vertex(i, 1)]);
        const [x, y] = vertex(i, 1.16);
        text(it.label, x, y, Math.abs(x - cx) < 1 ? "center" : x > cx ? "left" : "right", Math.max(25, width / 2 - radius));
      });
      const coords = items.map((it, i) => vertex(i, (numeric(it.value) - scale.min) / (scale.max - scale.min)));
      path(coords, true); ctx.fillStyle = "#10b98144"; ctx.fill(); ctx.strokeStyle = color(0); ctx.lineWidth = 2; ctx.stroke();
      items.forEach((it, i) => dot(...coords[i], it, color(i)));
    }

    function draw() {
      if (destroyed) return;
      const rect = container.getBoundingClientRect();
      width = Math.max(1, rect.width || 480); height = Math.max(1, rect.height || 240);
      dpr = Math.max(window.devicePixelRatio || 1, 1);
      canvas.width = Math.round(width * dpr); canvas.height = Math.round(height * dpr);
      canvas.style.width = "100%"; canvas.style.height = "100%";
      ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
      const css = getComputedStyle(document.documentElement);
      const prop = (name, fallback) => css.getPropertyValue(name).trim() || fallback;
      theme = { text: prop("--text", "#334155"), muted: prop("--text-muted", "#64748b"), grid: prop("--border", "#94a3b844"),
        bg: prop("--surface", "#ffffff"), font: prop("--font-family", "sans-serif"), ar: document.documentElement.lang === "ar" };
      hits = [];
      tip.style.opacity = "0";
      if (type === "scatter" || options.series?.length) cartesian();
      else if (!items.length) empty();
      else if (type === "donut" || type === "pie") circular();
      else if (type === "funnel") funnel();
      else if (type === "radar") radar();
      else cartesian();
    }

    function locate(event) {
      const box = canvas.getBoundingClientRect();
      const x = (event.clientX - box.left) * width / (box.width || width), y = (event.clientY - box.top) * height / (box.height || height);
      for (let i = hits.length - 1; i >= 0; i--) if (hits[i].contains(x, y)) return { ...hits[i], x, y };
      return null;
    }
    function leave() { tip.style.opacity = "0"; canvas.style.cursor = ""; }
    function hover(e) {
      const hit = locate(e);
      if (!hit) return leave();
      const label = document.createElement("bdi"), value = document.createElement("strong");
      label.textContent = hit.payload.label + (hit.payload.seriesName == null ? "" : " · " + hit.payload.seriesName);
      value.dir = "auto"; value.textContent = String(format(hit.payload.value));
      tip.replaceChildren(label, document.createTextNode(" · "), value);
      if (hit.share != null) {
        const share = document.createElement("bdi"); share.textContent = " (" + hit.share + "%)"; tip.appendChild(share);
      }
      tip.style.opacity = "1";
      tip.style.left = Math.max(0, Math.min(hit.x + 10, width - tip.offsetWidth)) + "px";
      tip.style.top = Math.max(0, Math.min(hit.y - tip.offsetHeight - 6, height - tip.offsetHeight)) + "px";
      if (onSelect) canvas.style.cursor = "pointer";
    }
    function click(event) { const hit = locate(event); if (hit && onSelect) onSelect(hit.payload); }
    canvas.addEventListener("mousemove", hover);
    canvas.addEventListener("mouseleave", leave);
    canvas.addEventListener("click", click);
    draw();
    const observer = typeof ResizeObserver !== "undefined" ? new ResizeObserver(draw) : null;
    observer?.observe(container);
    const api = {
      downloadPng(filename = "chart.png", title = options.title) {
        if (destroyed) return;
        const out = document.createElement("canvas"), head = title ? Math.round(38 * dpr) : 0;
        out.width = canvas.width; out.height = canvas.height + head;
        const c = out.getContext("2d"); c.fillStyle = theme.bg; c.fillRect(0, 0, out.width, out.height);
        if (title) {
          c.fillStyle = theme.text; c.textAlign = "center"; c.textBaseline = "middle"; c.font = "600 " + 16 * dpr + "px " + theme.font;
          c.direction = theme.ar ? "rtl" : "ltr"; c.fillText(title, out.width / 2, head / 2, out.width - 16 * dpr);
        }
        c.drawImage(canvas, 0, head);
        const a = document.createElement("a"); a.download = filename; a.href = out.toDataURL("image/png"); a.click();
      },
      destroy() {
        if (destroyed) return;
        destroyed = true; observer?.disconnect();
        canvas.removeEventListener("mousemove", hover); canvas.removeEventListener("mouseleave", leave); canvas.removeEventListener("click", click);
        canvas.remove(); tip.remove(); hits = []; instances.delete(container);
      },
    };
    instances.set(container, api);
    return api;
  }
  return { render, fmtNum, PALETTE };
})();
