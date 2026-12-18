/* SlideFrame — live web page on a PowerPoint slide with a controllable viewport. */
(function () {
  "use strict";

  const DEFAULTS = {
    url: "",
    preset: "1920x1080",
    vw: 1920,
    vh: 1080,
    fit: "contain",
    zoom: 100,
    ox: 0,
    oy: 0,
    interactive: true,
    refresh: 0,
    bg: "#ffffff",
  };
  const KEY = "slideframe";

  const $ = (id) => document.getElementById(id);
  const el = {
    stage: $("stage"), clip: $("clip"), frame: $("frame"),
    toolbar: $("toolbar"), dimLabel: $("dimLabel"),
    form: $("settings"), url: $("url"), preset: $("preset"), customDims: $("customDims"),
    vw: $("vw"), vh: $("vh"), fit: $("fit"), zoom: $("zoom"), zoomOut: $("zoomOut"),
    zoomRow: $("zoomRow"), ox: $("ox"), oy: $("oy"), interactive: $("interactive"),
    refresh: $("refresh"), bg: $("bg"),
  };

  let cfg = { ...DEFAULTS };
  let view = "edit"; // "edit" | "read" (slideshow)
  let refreshTimer = null;
  let inOffice = false;

  /* ---------------- Storage ---------------- */
  function load() {
    let saved = null;
    try {
      saved = inOffice
        ? Office.context.document.settings.get(KEY)
        : JSON.parse(localStorage.getItem(KEY) || "null");
    } catch (_) { /* ignore */ }
    cfg = { ...DEFAULTS, ...(saved || {}) };
  }

  function save() {
    if (!inOffice) {
      localStorage.setItem(KEY, JSON.stringify(cfg));
      return;
    }
    Office.context.document.settings.set(KEY, cfg);
    Office.context.document.settings.saveAsync((r) => {
      if (r.status !== Office.AsyncResultStatus.Succeeded) console.warn("Save failed", r.error);
    });
  }

  /* ---------------- Helpers ---------------- */
  function normalizeUrl(raw) {
    let s = (raw || "").trim();
    if (!s) return "";
    if (!/^[a-z][a-z0-9+.-]*:/i.test(s)) s = "https://" + s;
    let u;
    try { u = new URL(s); } catch (_) { return null; }
    if (u.protocol === "http:") u.protocol = "https:"; // Office requires HTTPS content
    return u.protocol === "https:" ? u.href : null;
  }

  const clamp = (n, lo, hi) => Math.min(hi, Math.max(lo, n));

  /** Virtual browser-window size in CSS px. */
  function virtualSize(W, H) {
    if (cfg.preset === "auto") return { vw: Math.max(200, Math.round(W)), vh: Math.max(200, Math.round(H)) };
    return { vw: clamp(+cfg.vw || 1920, 200, 7680), vh: clamp(+cfg.vh || 1080, 200, 7680) };
  }

  /* ---------------- Layout ---------------- */
  function layout() {
    if (!cfg.url) return;
    const W = window.innerWidth, H = window.innerHeight;
    const { vw, vh } = virtualSize(W, H);
    const ox = clamp(+cfg.ox || 0, 0, vw - 100);
    const oy = Math.max(0, +cfg.oy || 0);

    // Region of the page we want to show (page px).
    const rw = vw - ox, rh = vh;

    let s;
    switch (cfg.preset === "auto" ? "auto" : cfg.fit) {
      case "auto":  s = 1; break;
      case "width": s = W / rw; break;
      case "cover": s = Math.max(W / rw, H / rh); break;
      case "zoom":  s = clamp(+cfg.zoom || 100, 10, 300) / 100; break;
      default:      s = Math.min(W / rw, H / rh); // contain
    }

    // Visible clip box on the slide.
    const cw = Math.min(W, rw * s), ch = Math.min(H, rh * s);
    const topAligned = cfg.fit === "width" || cfg.fit === "zoom";
    const cx = topAligned && cfg.fit === "zoom" ? 0 : (W - cw) / 2;
    const cy = topAligned ? 0 : (H - ch) / 2;

    // Center-crop when filling.
    const dx = cfg.fit === "cover" ? (cw - rw * s) / 2 : 0;
    const dy = cfg.fit === "cover" ? (ch - rh * s) / 2 : 0;

    Object.assign(el.clip.style, { left: cx + "px", top: cy + "px", width: cw + "px", height: ch + "px" });
    // Iframe keeps the chosen layout width; it is made taller so content below the top offset is rendered.
    Object.assign(el.frame.style, {
      width: vw + "px",
      height: vh + oy + "px",
      transform: `translate(${dx}px, ${dy}px) scale(${s}) translate(${-ox}px, ${-oy}px)`,
    });

    el.dimLabel.textContent = `${vw}×${vh} · ${Math.round(s * 100)}%`;
  }

  /* ---------------- Rendering ---------------- */
  function render(reloadFrame) {
    document.documentElement.style.setProperty("--bg", cfg.bg);
    document.body.classList.toggle("static", !cfg.interactive);

    const hasUrl = !!cfg.url;
    el.stage.hidden = !hasUrl;
    el.toolbar.hidden = !hasUrl || view !== "edit";
    if (!hasUrl) { openSettings(); return; }

    if (reloadFrame || el.frame.dataset.src !== cfg.url) {
      el.frame.dataset.src = cfg.url;
      el.frame.src = cfg.url;
    }
    layout();
    scheduleRefresh();
  }

  function reload() {
    if (!cfg.url) return;
    el.frame.src = "about:blank";
    requestAnimationFrame(() => { el.frame.src = cfg.url; });
  }

  function scheduleRefresh() {
    clearInterval(refreshTimer);
    const sec = +cfg.refresh || 0;
    if (sec > 0) refreshTimer = setInterval(reload, sec * 1000);
  }

  /* ---------------- Settings form ---------------- */
  function syncFormVisibility() {
    const auto = el.preset.value === "auto";
    el.customDims.hidden = el.preset.value !== "custom";
    el.fit.disabled = auto;
    el.zoomRow.hidden = auto || el.fit.value !== "zoom";
    el.zoomOut.textContent = el.zoom.value + "%";
  }

  function openSettings() {
    el.url.value = cfg.url;
    el.preset.value = cfg.preset;
    el.vw.value = cfg.vw; el.vh.value = cfg.vh;
    el.fit.value = cfg.fit;
    el.zoom.value = cfg.zoom;
    el.ox.value = cfg.ox; el.oy.value = cfg.oy;
    el.interactive.checked = cfg.interactive;
    el.refresh.value = String(cfg.refresh);
    el.bg.value = cfg.bg;
    syncFormVisibility();
    el.form.hidden = false;
    el.url.focus();
  }

  function closeSettings() { el.form.hidden = true; }

  function applySettings(e) {
    e.preventDefault();
    const url = normalizeUrl(el.url.value);
    if (!url) {
      el.url.setCustomValidity("Enter a valid https:// address.");
      el.url.reportValidity();
      return;
    }
    el.url.setCustomValidity("");

    const preset = el.preset.value;
    let vw = +el.vw.value, vh = +el.vh.value;
    if (/^\d+x\d+$/.test(preset)) [vw, vh] = preset.split("x").map(Number);

    const changedUrl = url !== cfg.url;
    cfg = {
      url,
      preset,
      vw: clamp(vw || 1920, 200, 7680),
      vh: clamp(vh || 1080, 200, 7680),
      fit: el.fit.value,
      zoom: +el.zoom.value,
      ox: Math.max(0, +el.ox.value || 0),
      oy: Math.max(0, +el.oy.value || 0),
      interactive: el.interactive.checked,
      refresh: +el.refresh.value,
      bg: el.bg.value,
    };
    save();
    closeSettings();
    render(changedUrl);
  }

  function openExternal() {
    if (!cfg.url) return;
    try {
      if (inOffice && Office.context.ui && Office.context.ui.openBrowserWindow) {
        Office.context.ui.openBrowserWindow(cfg.url);
        return;
      }
    } catch (_) { /* fall through */ }
    window.open(cfg.url, "_blank", "noopener");
  }

  /* ---------------- View (edit vs slideshow) ---------------- */
  function setView(v) {
    view = v === "read" ? "read" : "edit";
    if (view === "read") closeSettings();
    render(false);
  }

  /* ---------------- Wire up ---------------- */
  function wire() {
    el.form.addEventListener("submit", applySettings);
    $("btnCancel").addEventListener("click", () => { if (cfg.url) closeSettings(); });
    el.url.addEventListener("input", () => el.url.setCustomValidity(""));
    $("btnSettings").addEventListener("click", openSettings);
    $("btnReload").addEventListener("click", reload);
    $("btnOpen").addEventListener("click", openExternal);
    [el.preset, el.fit, el.zoom].forEach((c) => c.addEventListener("input", syncFormVisibility));
    window.addEventListener("resize", layout);
  }

  function start() {
    wire();
    load();
    render(true);
  }

  if (window.Office && Office.onReady) {
    Office.onReady((info) => {
      inOffice = !!info.host;
      start();
      if (!inOffice) return;
      const doc = Office.context.document;
      if (doc.getActiveViewAsync) {
        doc.getActiveViewAsync((r) => { if (r.status === Office.AsyncResultStatus.Succeeded) setView(r.value); });
        doc.addHandlerAsync(Office.EventType.ActiveViewChanged, (a) => setView(a.activeView));
      }
    });
  } else {
    document.addEventListener("DOMContentLoaded", start);
  }
})();
