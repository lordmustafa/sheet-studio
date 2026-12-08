/* SheetStudio Universal Custom Select Dropdown Enhancer
 * Replaces inconsistent browser/WebView native <select> chrome (which can render double
 * arrows or top-stuck text in offscreen/Electron WebViews) with a pixel-perfect, accessible,
 * RTL/LTR & Dark/Light-aware custom dropdown while keeping the real <select> 100% synced.
 */

(function () {
  "use strict";

  if (typeof window === "undefined" || typeof document === "undefined") return;

  const CHEVRON_SVG =
    '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg>';
  const CHECK_SVG =
    '<svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"><polyline points="20 6 9 17 4 12"/></svg>';

  const nativeValueDesc = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, "value");
  const nativeIndexDesc = Object.getOwnPropertyDescriptor(HTMLSelectElement.prototype, "selectedIndex");

  let activeSelect = null;
  let activeTrigger = null;
  let popoverEl = null;

  function ensurePopover() {
    if (popoverEl && document.body.contains(popoverEl)) return popoverEl;
    popoverEl = document.createElement("div");
    popoverEl.id = "ssSelectPopover";
    popoverEl.className = "ss-select-popover hidden";
    popoverEl.setAttribute("role", "listbox");
    document.body.appendChild(popoverEl);
    return popoverEl;
  }

  function closePopover() {
    if (!popoverEl) return;
    popoverEl.classList.add("hidden");
    popoverEl.innerHTML = "";
    if (activeTrigger) {
      activeTrigger.classList.remove("open");
      activeTrigger.setAttribute("aria-expanded", "false");
    }
    activeSelect = null;
    activeTrigger = null;
  }

  function positionPopover(trigger) {
    const pop = ensurePopover();
    const rect = trigger.getBoundingClientRect();
    const vw = window.innerWidth || document.documentElement.clientWidth;
    const vh = window.innerHeight || document.documentElement.clientHeight;

    const minW = Math.max(rect.width, 148);
    const maxW = Math.min(Math.max(rect.width, 280), vw - 16);
    pop.style.minWidth = `${Math.round(minW)}px`;
    pop.style.maxWidth = `${Math.round(maxW)}px`;

    const isRtl = (document.documentElement.dir || "rtl").toLowerCase() === "rtl";
    if (isRtl) {
      const rightEdge = Math.max(8, Math.min(rect.right, vw - 8));
      pop.style.left = "auto";
      pop.style.right = `${Math.round(vw - rightEdge)}px`;
    } else {
      const leftEdge = Math.max(8, Math.min(rect.left, vw - minW - 8));
      pop.style.right = "auto";
      pop.style.left = `${Math.round(leftEdge)}px`;
    }

    const spaceBelow = vh - rect.bottom - 10;
    const spaceAbove = rect.top - 10;
    const openUp = spaceBelow < 180 && spaceAbove > spaceBelow;
    const maxH = Math.max(120, Math.min(276, openUp ? spaceAbove - 6 : spaceBelow - 6));
    pop.style.maxHeight = `${Math.round(maxH)}px`;

    if (openUp) {
      pop.style.top = "auto";
      pop.style.bottom = `${Math.round(vh - rect.top + 5)}px`;
    } else {
      pop.style.bottom = "auto";
      pop.style.top = `${Math.round(rect.bottom + 5)}px`;
    }
  }

  function openPopover(select, trigger, syncTrigger) {
    if (select.disabled) return;
    if (activeSelect === select) {
      closePopover();
      return;
    }
    closePopover();

    const pop = ensurePopover();
    pop.innerHTML = "";

    const options = Array.from(select.options || []);
    if (!options.length) return;

    options.forEach((opt, idx) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "ss-select-opt" + (idx === select.selectedIndex ? " selected" : "");
      btn.disabled = Boolean(opt.disabled);
      btn.setAttribute("role", "option");
      btn.setAttribute("aria-selected", idx === select.selectedIndex ? "true" : "false");

      const lbl = document.createElement("span");
      lbl.className = "ss-select-opt-text";
      lbl.textContent = opt.textContent || opt.label || opt.value || "";

      const chk = document.createElement("span");
      chk.className = "ss-select-opt-check";
      if (idx === select.selectedIndex) chk.innerHTML = CHECK_SVG;

      btn.appendChild(lbl);
      btn.appendChild(chk);

      btn.addEventListener("click", (e) => {
        e.preventDefault();
        e.stopPropagation();
        if (opt.disabled) return;
        const changed = select.selectedIndex !== idx;
        if (nativeIndexDesc && nativeIndexDesc.set) {
          nativeIndexDesc.set.call(select, idx);
        } else {
          select.selectedIndex = idx;
        }
        syncTrigger();
        closePopover();
        trigger.focus();
        if (changed) {
          select.dispatchEvent(new Event("input", { bubbles: true }));
          select.dispatchEvent(new Event("change", { bubbles: true }));
        }
      });

      pop.appendChild(btn);
    });

    activeSelect = select;
    activeTrigger = trigger;
    trigger.classList.add("open");
    trigger.setAttribute("aria-expanded", "true");
    pop.classList.remove("hidden");
    positionPopover(trigger);

    const selEl = pop.querySelector(".ss-select-opt.selected");
    if (selEl && typeof selEl.scrollIntoView === "function") {
      selEl.scrollIntoView({ block: "nearest" });
    }
  }

  function enhanceSelect(select) {
    if (!select || select.tagName !== "SELECT") return;
    if (select.dataset.ssEnhanced === "1") return;
    if (select.multiple || Number(select.size) > 1 || select.hasAttribute("data-native-select")) return;
    if (!select.parentNode) return;

    select.dataset.ssEnhanced = "1";

    const wrap = document.createElement("div");
    const isSm = select.classList.contains("select-sm");
    wrap.className = "ss-select-wrap " + (isSm ? "ss-select-sm" : "ss-select-block");

    const trigger = document.createElement("button");
    trigger.type = "button";
    trigger.className = "ss-select-trigger";
    trigger.setAttribute("aria-haspopup", "listbox");
    trigger.setAttribute("aria-expanded", "false");

    const labelSpan = document.createElement("span");
    labelSpan.className = "ss-select-label";

    const chevronSpan = document.createElement("span");
    chevronSpan.className = "ss-select-chevron";
    chevronSpan.innerHTML = CHEVRON_SVG;

    trigger.appendChild(labelSpan);
    trigger.appendChild(chevronSpan);

    select.parentNode.insertBefore(wrap, select);
    wrap.appendChild(select);
    wrap.appendChild(trigger);
    select.classList.add("ss-native-select-sr");
    select.tabIndex = -1;

    function syncTrigger() {
      const opt = select.options && select.selectedIndex >= 0 ? select.options[select.selectedIndex] : null;
      const text = opt ? opt.textContent || opt.label || opt.value : "";
      labelSpan.textContent = text || "—";
      trigger.disabled = Boolean(select.disabled);
      if (select.title) trigger.title = select.title;
      const isHidden = select.classList.contains("hidden") || select.style.display === "none";
      wrap.classList.toggle("hidden", isHidden);
    }

    // Intercept programmatic .value and .selectedIndex writes so UI updates synchronously
    if (nativeValueDesc && nativeValueDesc.get && nativeValueDesc.set) {
      try {
        Object.defineProperty(select, "value", {
          configurable: true,
          enumerable: true,
          get() {
            return nativeValueDesc.get.call(this);
          },
          set(v) {
            nativeValueDesc.set.call(this, v);
            syncTrigger();
          },
        });
      } catch {
        // ignore
      }
    }
    if (nativeIndexDesc && nativeIndexDesc.get && nativeIndexDesc.set) {
      try {
        Object.defineProperty(select, "selectedIndex", {
          configurable: true,
          enumerable: true,
          get() {
            return nativeIndexDesc.get.call(this);
          },
          set(v) {
            nativeIndexDesc.set.call(this, v);
            syncTrigger();
          },
        });
      } catch {
        // ignore
      }
    }

    select.addEventListener("change", syncTrigger);
    select.addEventListener("input", syncTrigger);

    trigger.addEventListener("click", (e) => {
      e.preventDefault();
      e.stopPropagation();
      openPopover(select, trigger, syncTrigger);
    });

    trigger.addEventListener("keydown", (e) => {
      if (select.disabled) return;
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        openPopover(select, trigger, syncTrigger);
      } else if (e.key === "Escape" && activeSelect === select) {
        e.preventDefault();
        closePopover();
      } else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        const opts = Array.from(select.options || []);
        if (!opts.length) return;
        const delta = e.key === "ArrowDown" ? 1 : -1;
        let next = select.selectedIndex;
        for (let step = 0; step < opts.length; step++) {
          next = (next + delta + opts.length) % opts.length;
          if (!opts[next].disabled) break;
        }
        if (next !== select.selectedIndex && opts[next] && !opts[next].disabled) {
          if (nativeIndexDesc && nativeIndexDesc.set) nativeIndexDesc.set.call(select, next);
          else select.selectedIndex = next;
          syncTrigger();
          select.dispatchEvent(new Event("input", { bubbles: true }));
          select.dispatchEvent(new Event("change", { bubbles: true }));
          if (activeSelect === select) {
            closePopover();
            openPopover(select, trigger, syncTrigger);
          }
        }
      }
    });

    const obs = new MutationObserver(() => syncTrigger());
    obs.observe(select, {
      childList: true,
      subtree: true,
      characterData: true,
      attributes: true,
      attributeFilter: ["disabled", "class", "title", "style"],
    });

    syncTrigger();
  }

  function scanAndEnhance(root = document) {
    if (!root) return;
    if (root.nodeType === 1 && root.tagName === "SELECT") {
      enhanceSelect(root);
      return;
    }
    if (typeof root.querySelectorAll === "function") {
      root.querySelectorAll("select").forEach(enhanceSelect);
    }
  }

  function init() {
    scanAndEnhance(document);

    const domObserver = new MutationObserver((mutations) => {
      for (const m of mutations) {
        for (const node of m.addedNodes) {
          if (node.nodeType === 1) scanAndEnhance(node);
        }
      }
    });
    domObserver.observe(document.body, { childList: true, subtree: true });

    document.addEventListener("click", (e) => {
      if (!activeSelect) return;
      if (popoverEl && popoverEl.contains(e.target)) return;
      if (activeTrigger && activeTrigger.contains(e.target)) return;
      closePopover();
    });

    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && activeSelect) {
        closePopover();
      }
    });

    window.addEventListener(
      "scroll",
      (e) => {
        if (!activeSelect || !activeTrigger) return;
        if (popoverEl && e.target && popoverEl.contains(e.target)) return;
        positionPopover(activeTrigger);
      },
      true
    );

    window.addEventListener("resize", () => {
      if (activeSelect && activeTrigger) positionPopover(activeTrigger);
    });
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", init);
  } else {
    init();
  }

  window.SheetStudioCustomSelect = { enhanceSelect, scanAndEnhance, closePopover };
})();
