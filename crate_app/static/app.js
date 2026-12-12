import { renderLumberDiagrams, renderSheetDiagrams, groupLumberBoards } from "/static/diagrams.js";
import { CrateViewer3D, LAYER_KEYS, bodyLayerKey } from "/static/viewer3d.js";

const state = {
  defaultJob: {},
  job: {},
  config: {},
  catalog: { lumber: [], sheets: [] },
  branding: {
    company_name: "",
    shop_contact: "",
    logo_data_url: "",
    ispm15_enabled: false,
    ispm15_stamp: "",
  },
  preferences: {
    recent_jobs: [],
    drawing_template: "",
    sw_visible: true,
    preferred_cad: "",
    workspace_dir: "",
  },
  optionLists: {},
  swAvailable: false,
  fcAvailable: false,
  fcCmd: "",
  cadBackends: [],
  activeCadId: "",
  selectedCadId: "",
  lastCadHubPath: "",
  lastCadHubBackendId: "",
  workspaceDir: "",
  currentJobFile: "",
  currentJobPath: "",
  dirty: false,
  stockDirty: false,
  bannerUserOpen: false,
  activeView: "iso",
  design: null,
  designReqSeq: 0,
  designAbort: null,
  cadHubBuilding: false,
  timer: null,
  lastRevealPath: "",
  lastFcPath: "",
  savedDesigns: [],
  activeSavedDesignId: "",
};

let refreshSavedDesignsUi = () => {};

const CAD_SHORT_NAMES = {
  solidworks: "SolidWorks",
  freecad: "FreeCAD",
  inventor: "Inventor",
  solidedge: "Solid Edge",
  autocad: "AutoCAD",
  rhino_3dm: "Rhino",
  step_assembly: "STEP Assembly",
  dxf_3d: "3D DXF",
};

let viewer = null;

function desktopApi() {
  return window.pywebview && window.pywebview.api ? window.pywebview.api : null;
}

function esc(s) {
  return String(s ?? "")
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

function fmtNum(v, dec = 2) {
  const n = Number(v || 0);
  return Number.isInteger(n) ? String(n) : n.toFixed(dec).replace(/\.?0+$/, "");
}

function formatApiError(data, fallback) {
  const det = data?.detail;
  if (typeof det === "string" && det.trim()) return det;
  if (Array.isArray(det) && det.length) {
    return det.map((e) => e?.msg || (typeof e === "string" ? e : JSON.stringify(e))).join("; ");
  }
  if (det && typeof det === "object") return det.message || JSON.stringify(det);
  return fallback;
}

function showToast(msg, revealPath = "", ms = 3600) {
  const el = document.getElementById("toast");
  el.innerHTML = `<span>${esc(msg)}</span>`;
  if (revealPath && desktopApi()) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "btn-xs";
    btn.textContent = "Show in Explorer";
    btn.addEventListener("click", () => desktopApi().reveal_in_explorer(revealPath));
    el.appendChild(btn);
  }
  el.hidden = false;
  clearTimeout(el._tid);
  el._tid = setTimeout(() => { el.hidden = true; }, ms);
}

function setDirty(isDirty) {
  state.dirty = Boolean(isDirty);
  document.getElementById("dirty-indicator").hidden = !state.dirty;
  const api = desktopApi();
  if (api && typeof api.set_window_title === "function") {
    const label = state.currentJobFile || state.job.job_no || "Untitled Crate";
    api.set_window_title(`Crate Designer Studio — ${label}${state.dirty ? " *" : ""}`);
  }
  updateStatusBar();
}

function updateClearanceSummary() {
  const el = document.getElementById("clearances-summary");
  if (!el) return;
  const air = fmtNum(state.job.air_gap_in || 0);
  const kerf = fmtNum(state.job.kerf_in ?? 0.125, 3);
  const extra = state.job.allow_lay_down ? " · Lay-down" : "";
  el.textContent = `${air}" gap · ${kerf}" kerf${extra}`;
}

function updateAutoOptsIndicator() {
  const btn = document.getElementById("btn-reset-auto-opts");
  if (!btn) return;
  const form = document.getElementById("design-form");
  const hasOverride = [...form.querySelectorAll("select[data-opt]")].some((s) => {
    const defVal = String(state.defaultJob?.[s.name] ?? "");
    return s.value !== defVal;
  });
  btn.hidden = !hasOverride;
}

function syncLayerPills() {
  if (!viewer) return;
  document.querySelectorAll(".layer-pill").forEach((p) => {
    const on = Boolean(viewer.visibleLayers[p.dataset.layer]);
    p.classList.toggle("active", on);
    p.setAttribute("aria-pressed", String(on));
  });
}

function syncUnhideButton() {
  const btn = document.getElementById("btn-unhide-parts");
  if (!btn || !viewer) return;
  const cnt = viewer.hiddenIds.size;
  btn.hidden = cnt === 0;
  if (cnt > 0) btn.textContent = `Show Hidden (${cnt})`;
}

function setStockDirty(isDirty) {
  state.stockDirty = Boolean(isDirty);
  const badge = document.getElementById("stock-dirty-badge");
  if (badge) badge.hidden = !state.stockDirty;
}

function updateStatusBar() {
  const jobEl = document.getElementById("sb-job");
  const wsEl = document.getElementById("sb-workspace");
  const bodiesEl = document.getElementById("sb-bodies");
  const cadEl = document.getElementById("sb-cad-status");
  if (jobEl) {
    const label = state.currentJobFile || state.job.job_no || "Untitled Crate";
    jobEl.textContent = `${label}${state.dirty ? " *" : ""}`;
  }
  if (wsEl) {
    wsEl.textContent = state.workspaceDir ? `Workspace: ${state.workspaceDir}` : "Workspace: —";
    wsEl.title = state.workspaceDir || "";
  }
  if (bodiesEl) {
    const cnt = state.design?.viewer_bodies?.length ?? 0;
    bodiesEl.textContent = `${cnt} 3D parts`;
  }
  if (cadEl) {
    const backends = state.cadBackends || [];
    const nativeReady = backends.filter((b) => b.available && b.capabilities?.native_live);
    const offlineReady = backends.filter((b) => b.available && !b.capabilities?.native_live);
    if (nativeReady.length) {
      const names = nativeReady.map((b) => b.id.replace("_3dm", "").toUpperCase()).join(", ");
      cadEl.innerHTML = `<span class="cad-dot on"></span>CAD: ${esc(names)} · +${offlineReady.length} universal`;
    } else {
      const swCls = state.swAvailable ? "on" : "off";
      const fcCls = state.fcAvailable ? "on" : "off";
      cadEl.innerHTML =
        `<span><span class="cad-dot ${swCls}"></span>SW</span>` +
        `<span><span class="cad-dot ${fcCls}"></span>FreeCAD</span>` +
        `<span>· ${offlineReady.length} universal</span>`;
    }
    cadEl.title = "Click to open Multi-CAD Auto-Builder Hub";
    cadEl.style.cursor = "pointer";
  }
}

function updateBomTableFooter(tableId, label, visibleQty, visibleLines, totalLines, isFiltered, suffix = "") {
  const tfoot = document.querySelector(`${tableId} tfoot`);
  if (!tfoot) return;
  if (!totalLines) {
    tfoot.innerHTML = "";
    return;
  }
  const colSpan = tableId === "#tbl-panel-bom" ? 4 : tableId === "#tbl-lumber-bom" ? 3 : 1;
  const lineSummary = isFiltered
    ? `${visibleLines} of ${totalLines} lines matching`
    : `${totalLines} line${totalLines === 1 ? "" : "s"}`;
  const qtyText = visibleQty == null ? "—" : `${visibleQty}${suffix}`;
  tfoot.innerHTML = `<tr><td colspan="${colSpan}">${esc(label)}</td><td class="num">${esc(qtyText)}</td><td>${esc(lineSummary)}</td></tr>`;
}

function applyBomFilter() {
  const inp = document.getElementById("bom-filter");
  const q = (inp ? inp.value : "").trim().toLowerCase();
  const statusEl = document.getElementById("bom-filter-status");
  let totalRows = 0;
  let visibleRows = 0;

  const tables = [
    { sel: "#tbl-lumber-bom", colSpan: 5, label: "Lumber Total" },
    { sel: "#tbl-panel-bom", colSpan: 6, label: "Panel Total" },
    { sel: "#tbl-hw-bom", colSpan: 3, label: "Hardware Total" },
  ];

  for (const tbl of tables) {
    const tbody = document.querySelector(`${tbl.sel} tbody`);
    if (!tbody) continue;
    tbody.querySelectorAll("tr.bom-filter-empty").forEach((r) => r.remove());

    const dataRows = Array.from(tbody.querySelectorAll("tr.bom-data-row"));
    let tblVisible = 0;
    let tblQty = 0;
    let hasTbd = false;
    for (const tr of dataRows) {
      const txt = (tr.textContent || "").toLowerCase();
      const show = !q || txt.includes(q);
      tr.hidden = !show;
      if (show) {
        tblVisible += 1;
        const rawQty = tr.dataset.bomQty;
        if (rawQty === "" || rawQty == null) {
          hasTbd = true;
        } else {
          const n = Number(rawQty);
          if (Number.isFinite(n)) tblQty += n;
        }
      }
    }
    totalRows += dataRows.length;
    visibleRows += tblVisible;

    if (q && dataRows.length > 0 && tblVisible === 0) {
      const emptyTr = document.createElement("tr");
      emptyTr.className = "bom-empty-row bom-filter-empty";
      emptyTr.innerHTML = `<td colspan="${tbl.colSpan}">No matching rows for "${esc(inp ? inp.value.trim() : q)}"</td>`;
      tbody.appendChild(emptyTr);
    }

    const allTbd = tbl.sel === "#tbl-hw-bom" && tblVisible > 0 && tblQty === 0 && hasTbd;
    const qtyVal = allTbd ? null : tblQty;
    const suffix = tbl.sel === "#tbl-hw-bom" && hasTbd && tblQty > 0 ? " (+ TBD)" : "";
    updateBomTableFooter(
      tbl.sel,
      q ? "Filtered Total" : tbl.label,
      qtyVal,
      tblVisible,
      dataRows.length,
      Boolean(q),
      suffix,
    );
  }

  if (statusEl) {
    statusEl.textContent = q && totalRows > 0 ? `Showing ${visibleRows} of ${totalRows} BOM lines` : "";
  }
}

function highlightBomIn3D(ids, meta = {}) {
  if (!viewer || !state.design) return;
  const cleanIds = (ids || []).filter(Boolean);
  viewer.setHighlightedIds(cleanIds);
  if (cleanIds.length) {
    document.getElementById("tab-overview").click();
    if (meta.unsplicedHint) {
      showToast(
        `Highlighted ${cleanIds.length} unsplit 3D member${cleanIds.length === 1 ? "" : "s"} (splice not designed)`,
        "",
        2800,
      );
    } else {
      showToast(`Highlighted ${cleanIds.length} matching part${cleanIds.length === 1 ? "" : "s"} in 3D`, "", 2800);
    }
  } else {
    showToast("No matching 3D geometry for that BOM line", "", 2400);
  }
}

function initDialogPolyfills() {
  for (const dlg of document.querySelectorAll("dialog")) {
    dlg.addEventListener("close", () => {
      dlg.returnValue = "";
    });
  }
  if (!("commandForElement" in HTMLButtonElement.prototype)) {
    document.querySelectorAll('button[command="show-modal"][commandfor]').forEach((btn) => {
      btn.addEventListener("click", () => {
        const target = document.getElementById(btn.getAttribute("commandfor"));
        if (target && !target.open) target.showModal();
      });
    });
  }
  if (!("closedBy" in HTMLDialogElement.prototype)) {
    const outside = (e, dlg) => {
      const r = dlg.getBoundingClientRect();
      return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
    };
    for (const dlg of document.querySelectorAll('dialog[closedby="any"]')) {
      let downOut = false;
      dlg.addEventListener("pointerdown", (e) => { downOut = outside(e, dlg); });
      dlg.addEventListener("pointerup", (e) => { if (downOut && outside(e, dlg)) dlg.close(); });
    }
  }
}

function initMenuPopovers() {
  const supportsAnchor = CSS.supports("position-area", "block-end");
  for (const pop of document.querySelectorAll(".xp-menu-popover")) {
    const trigger = document.querySelector(`[popovertarget="${pop.id}"]`);
    pop.addEventListener("toggle", (e) => {
      const isOpen = e.newState === "open";
      if (trigger) trigger.setAttribute("aria-expanded", String(isOpen));
      if (isOpen && !supportsAnchor && trigger) {
        const t = trigger.getBoundingClientRect();
        const m = pop.getBoundingClientRect();
        const below = t.bottom + m.height <= innerHeight;
        pop.style.top = `${below ? t.bottom + 2 : Math.max(0, t.top - m.height - 2)}px`;
        const desiredLeft = pop.classList.contains("cad-picker-popover") ? (t.right - m.width) : t.left;
        pop.style.left = `${Math.max(0, Math.min(desiredLeft, innerWidth - m.width - 4))}px`;
      }
    });
    pop.querySelectorAll(".xp-menu-item").forEach((item) => {
      item.addEventListener("click", () => {
        if (typeof pop.hidePopover === "function") pop.hidePopover();
      });
    });
  }

  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || e.altKey || e.shiftKey) return;
    if (document.querySelector("dialog[open]")) return;
    const k = e.key.toLowerCase();
    if (k === "n") {
      e.preventDefault();
      document.getElementById("btn-new-job").click();
    } else if (k === "o") {
      e.preventDefault();
      document.getElementById("btn-open-job").click();
    } else if (k === "s") {
      e.preventDefault();
      document.getElementById("btn-save-active").click();
    }
  });
}

function initTabs() {
  const tablist = document.getElementById("main-tablist");
  const tabs = [...tablist.querySelectorAll('[role="tab"]')];
  const panels = new Map(
    tabs.map((t) => [t, document.querySelector(`[role="tabpanel"][aria-labelledby="${t.id}"]`)])
  );

  function activate(tab, moveFocus = false) {
    for (const t of tabs) {
      const selected = t === tab;
      t.setAttribute("aria-selected", selected ? "true" : "false");
      t.tabIndex = selected ? 0 : -1;
      const p = panels.get(t);
      if (p) p.hidden = !selected;
    }
    tab.scrollIntoView({ block: "nearest", inline: "nearest" });
    if (moveFocus) tab.focus();
    if (tab.id === "tab-overview" && viewer) {
      requestAnimationFrame(() => viewer._resize());
    }
    if (tab.id === "tab-traveler") {
      renderTraveler(state.design);
    }
  }

  tabs.forEach((tab, idx) => {
    tab.addEventListener("click", () => activate(tab, false));
    tab.addEventListener("keydown", (e) => {
      let next = null;
      if (e.key === "ArrowRight") next = tabs[(idx + 1) % tabs.length];
      else if (e.key === "ArrowLeft") next = tabs[(idx - 1 + tabs.length) % tabs.length];
      else if (e.key === "Home") next = tabs[0];
      else if (e.key === "End") next = tabs[tabs.length - 1];
      if (next) {
        e.preventDefault();
        activate(next, true);
      }
    });
  });
}

function populateSelects() {
  document.querySelectorAll("select[data-opt]").forEach((sel) => {
    const key = sel.getAttribute("data-opt");
    const baseItems = state.optionLists[key] || [];
    const items = [...baseItems];
    if (key === "opt_wallsheath" || key === "opt_lidsheath") {
      const seen = new Set(items.map((x) => String(x).toLowerCase()));
      for (const sh of state.catalog?.sheets || []) {
        const mat = String(sh?.material || "").trim();
        if (sh?.active !== false && mat && !seen.has(mat.toLowerCase())) {
          seen.add(mat.toLowerCase());
          items.push(mat);
        }
      }
      const curVal = String(state.job?.[sel.name] || "").trim();
      if (curVal && !seen.has(curVal.toLowerCase())) {
        items.push(curVal);
      }
    }
    sel.innerHTML = "";
    const autoOpt = document.createElement("option");
    autoOpt.value = "";
    if (key === "opt_wallframe") {
      autoOpt.textContent = items.length ? `Default (${items[0]})` : "Default";
    } else {
      autoOpt.textContent = items.length ? `Auto (${items[0]})` : "Auto";
    }
    sel.appendChild(autoOpt);
    for (const item of items) {
      const opt = document.createElement("option");
      opt.value = item;
      if (key === "opt_strprof" && item === "(none)") {
        opt.textContent = "(none) — Deck on Skids";
      } else if (key === "opt_wallframe" && item === "Auto") {
        opt.textContent = "Auto (size by crate)";
      } else {
        opt.textContent = item;
      }
      sel.appendChild(opt);
    }
  });
}

function syncStringerOrientState() {
  const profSel = document.querySelector('select[name="opt_str_prof"]');
  const orientSel = document.querySelector('select[name="opt_str_orient"]');
  if (!profSel || !orientSel) return;
  const noStr = profSel.value === "(none)";
  orientSel.disabled = noStr;
  if (noStr) {
    orientSel.value = "";
    state.job.opt_str_orient = "";
  }
}

function writeFormFromState() {
  const form = document.getElementById("design-form");
  for (const el of form.elements) {
    if (!el.name || !(el.name in state.job)) continue;
    const val = state.job[el.name];
    if (el.type === "checkbox") {
      el.checked = Boolean(val);
    } else {
      el.value = val ?? "";
    }
  }
  const sform = document.getElementById("settings-form");
  for (const el of sform.elements) {
    if (!el.name || !(el.name in state.config)) continue;
    if (el.type === "checkbox") el.checked = Boolean(state.config[el.name]);
    else el.value = state.config[el.name] ?? "";
  }
  const bform = document.getElementById("branding-form");
  for (const el of bform.elements) {
    if (!el.name || !(el.name in state.branding)) continue;
    if (el.type === "checkbox") el.checked = Boolean(state.branding[el.name]);
    else el.value = state.branding[el.name] ?? "";
  }
  document.getElementById("sw-drawing-template").value = state.preferences.drawing_template || "";
  document.getElementById("sw-visible-check").checked = state.preferences.sw_visible !== false;
  updateClearanceSummary();
  updateAutoOptsIndicator();
  syncStringerOrientState();
}

function readFormToState() {
  const form = document.getElementById("design-form");
  for (const el of form.elements) {
    if (!el.name) continue;
    if (el.type === "checkbox") {
      state.job[el.name] = el.checked;
    } else if (el.type === "number") {
      state.job[el.name] = el.value === "" ? (el.name === "top_gap_in" ? null : 0) : Number(el.value);
    } else {
      state.job[el.name] = el.value;
    }
  }
  syncStringerOrientState();
  updateClearanceSummary();
  updateAutoOptsIndicator();
}

function readBrandingForm() {
  const bform = document.getElementById("branding-form");
  for (const el of bform.elements) {
    if (!el.name) continue;
    state.branding[el.name] = el.type === "checkbox" ? el.checked : el.value;
  }
}

function scheduleDesign() {
  readFormToState();
  setDirty(true);
  clearTimeout(state.timer);
  state.timer = setTimeout(() => runDesign(), 120);
}

async function runDesign() {
  clearTimeout(state.timer);
  if (state.designAbort) {
    try { state.designAbort.abort(); } catch { /* ignore */ }
  }
  const seq = ++state.designReqSeq;
  const ctrl = typeof AbortController !== "undefined" ? new AbortController() : null;
  state.designAbort = ctrl;
  try {
    const res = await fetch("/api/design", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      signal: ctrl ? ctrl.signal : undefined,
      body: JSON.stringify({
        job: state.job,
        config: state.config,
        catalog: state.catalog,
        compute_efficiency: true,
      }),
    });
    if (seq !== state.designReqSeq) return;
    if (!res.ok) {
      showToast(`Calculation error (${res.status})`);
      return;
    }
    const nextDesign = await res.json();
    if (seq !== state.designReqSeq) return;
    state.design = nextDesign;
    renderDesign(state.design);
  } catch (err) {
    if (err && err.name === "AbortError") return;
    if (seq === state.designReqSeq) {
      showToast(`Calculation failed: ${err?.message || err}`);
    }
  }
}

function renderInspector(body) {
  const host = document.getElementById("inspector-body");
  const clearBtn = document.getElementById("btn-clear-selection");
  if (!body) {
    clearBtn.hidden = true;
    host.className = "inspector-empty";
    host.textContent = "Click any board or panel in 3D to inspect, isolate, or hide it.";
    return;
  }
  clearBtn.hidden = false;
  host.className = "inspector-grid";
  const verts = body.vertices || [];
  const xs = verts.length ? verts.map((v) => v[0]) : [0];
  const ys = verts.length ? verts.map((v) => v[1]) : [0];
  const zs = verts.length ? verts.map((v) => v[2]) : [0];
  const dx = Math.max(...xs) - Math.min(...xs);
  const dy = Math.max(...ys) - Math.min(...ys);
  const dz = Math.max(...zs) - Math.min(...zs);
  const row = (state.design?.placement_rows || []).find((r) => r.member_id === body.id);
  const dimsSorted = [dx, dy, dz].sort((a, b) => b - a);
  const sizeLabel = body.is_panel ? "Panel Size (in)" : "Cut Length (in)";
  const sizeVal = body.is_panel
    ? `${fmtNum(dimsSorted[0], 4)}" × ${fmtNum(dimsSorted[1], 4)}"`
    : (row ? fmtNum(row.length, 3) + '"' : "—");
  host.innerHTML = `
    <div><strong>Member ID</strong>${esc(body.id)}</div>
    <div><strong>Group</strong>${esc(body.group)}</div>
    <div><strong>Profile / Mat</strong>${esc(body.profile)}</div>
    <div><strong>Description</strong>${esc(body.desc)}</div>
    <div><strong>BBox L×H×W (in)</strong>${fmtNum(dx)}" × ${fmtNum(dy)}" × ${fmtNum(dz)}"</div>
    <div><strong>Center (X, Y, Z)</strong>${(body.center || [0, 0, 0]).map((n) => fmtNum(n, 1)).join(", ")}</div>
    <div><strong>${sizeLabel}</strong>${sizeVal}</div>
    <div><strong>Splice / Notch ID</strong>${row && row.splice_id ? esc(row.splice_id) : "None"}</div>
    <div class="inspector-actions">
      <button type="button" class="btn-xs" id="btn-part-isolate">Isolate Layer</button>
      <button type="button" class="btn-xs" id="btn-part-hide">Hide Part</button>
      <button type="button" class="btn-xs" id="btn-part-copy">Copy Spec</button>
    </div>
  `;
  document.getElementById("btn-part-isolate").addEventListener("click", () => {
    if (!viewer) return;
    viewer.isolateLayer(bodyLayerKey(body.group));
    syncLayerPills();
  });
  document.getElementById("btn-part-hide").addEventListener("click", () => {
    if (!viewer) return;
    viewer.hideBody(body.id);
    syncUnhideButton();
  });
  document.getElementById("btn-part-copy").addEventListener("click", async () => {
    const spec = `${body.id}\t${body.profile}\t${sizeVal}\t${body.desc}\t(${body.group})`;
    try {
      await navigator.clipboard.writeText(spec);
      showToast(`Copied ${body.id} spec`, "", 2200);
    } catch {
      showToast(spec, "", 3500);
    }
  });
}

function renderRecentDrawer() {
  document.getElementById("workspace-label").textContent = state.workspaceDir ? `Workspace: ${state.workspaceDir}` : "";
  const strip = document.getElementById("recent-jobs-strip");
  const recents = state.preferences.recent_jobs || [];
  if (!recents.length) {
    strip.innerHTML = '<span class="muted-small">No recent jobs yet. Open or save a job to pin it here.</span>';
    return;
  }
  strip.innerHTML = recents.map((item) => `
    <button type="button" class="recent-chip" data-recent-path="${esc(item.path || "")}" data-recent-file="${esc(item.filename || "")}">
      <strong>${esc(item.job_no || item.filename)}</strong>
      <span>${esc(item.customer || "—")} · ${esc(item.dims || "")}</span>
    </button>
  `).join("");

  strip.querySelectorAll("[data-recent-file]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const api = desktopApi();
      const fpath = btn.dataset.recentPath;
      const fname = btn.dataset.recentFile;
      if (api && fpath) {
        const res = await api.open_job_path(fpath);
        if (res) {
          applyLoadedJob(res);
          return;
        }
      }
      const r = await fetch(`/api/jobs/${encodeURIComponent(fname)}`);
      if (!r.ok) return showToast("Recent job file could not be found");
      applyLoadedJob(await r.json());
    });
  });
}

function applyLoadedJob(loaded) {
  state.job = { ...state.defaultJob, ...loaded.job };
  state.currentJobFile = loaded.filename || "";
  state.currentJobPath = loaded.path || "";
  state.activeSavedDesignId = "";
  refreshSavedDesignsUi();
  if (loaded.recent_jobs) {
    state.preferences.recent_jobs = loaded.recent_jobs;
    renderRecentDrawer();
  }
  populateSelects();
  writeFormFromState();
  setDirty(false);
  runDesign();
  showToast(`Loaded ${loaded.filename || "job"}`);
}

function _roundVerboseNums(str) {
  return String(str || "").replace(/\b(\d+\.\d{3,})\b/g, (m) => {
    const n = Number(m);
    return Number.isFinite(n) ? String(Number(n.toFixed(2))) : m;
  });
}

function parseStatusMessage(rawMsg) {
  const full = String(rawMsg || "").trim();
  if (!full) return { headline: "Ready", notes: [] };

  let headline = full;
  const noteChunks = [];
  const firstSep = full.search(/\s*(?:-\s*NOTE:\s*|\|\s*(?:NOTE:\s*)?)/i);
  if (firstSep >= 0) {
    headline = full.slice(0, firstSep).trim();
    const rest = full.slice(firstSep).replace(/^\s*(?:-\s*NOTE:\s*|\|\s*(?:NOTE:\s*)?)/i, "");
    for (const part of rest.split(/\s*\|\s*(?:NOTE:\s*)?/i)) {
      const cleaned = part.trim();
      if (cleaned) noteChunks.push(cleaned);
    }
  }

  const cleanText = (s) =>
    _roundVerboseNums(
      s.replace(/\s*\((?:[A-Z]{1,3}\d+(?:\s*,\s*[A-Z]{1,3}\d+)*)\)/g, "").replace(/\s{2,}/g, " ").trim()
    );

  const items = noteChunks.map((raw) => {
    let text = cleanText(raw);
    let tag = "Rule";
    let tagCls = "rule";
    let action = null;
    let actionLabel = "";
    let focusField = "";

    if (/fastener/i.test(text)) {
      tag = "Setup";
      tagCls = "setup";
      text = "Fastener type & spacing not set — sheathing fasteners omitted from BOM.";
      action = "standards";
      actionLabel = "Set in Shop Standards…";
      focusField = "fast_type";
    } else if (/species\s*\/\s*grade/i.test(text)) {
      tag = "Setup";
      tagCls = "setup";
      text = "Lumber species / grade not specified.";
      action = "standards";
      actionLabel = "Set in Shop Standards…";
      focusField = "species_grade";
    } else if (/stackable:\s*unknown/i.test(text)) {
      tag = "Setup";
      tagCls = "setup";
      text = "Stackable status unknown (product weight is blank).";
      action = "weight";
      actionLabel = "Enter Weight";
      focusField = "product_weight_lb";
    } else if (/chamfer skid ends|shop default|confirm/i.test(text)) {
      tag = "Shop";
      tagCls = "shop";
    } else if (/^rule\s*1\s*panel\s*span:/i.test(text)) {
      tag = "Rule";
      tagCls = "rule";
      const pcsMatch = text.match(/(\+\d+\s+pieces)/i);
      const bayMatch = text.match(/with rule 1:\s*([^)]+)\)/i);
      if (pcsMatch || bayMatch) {
        const bits = [];
        if (pcsMatch) bits.push(pcsMatch[1]);
        if (bayMatch) bits.push(bayMatch[1].trim());
        text = `Rule 1 span support added (${bits.join(" · ")}).`;
      }
    }

    return { tag, tagCls, text, action, actionLabel, focusField };
  });

  const order = { Setup: 0, Shop: 1, Rule: 2 };
  items.sort((a, b) => (order[a.tag] ?? 9) - (order[b.tag] ?? 9));
  return { headline: cleanText(headline) || "Ready", notes: items };
}

function renderStatusBanner(d) {
  const banner = document.getElementById("t10-banner");
  const headEl = document.getElementById("t10-headline");
  const countEl = document.getElementById("t10-count");
  const notesEl = document.getElementById("t10-notes");
  if (!banner || !headEl || !countEl || !notesEl) return;

  const level = d.t10_level || "ok";
  const icon = level === "error" ? "✖" : level === "warn" ? "⚠" : "✔";
  const { headline, notes } = parseStatusMessage(d.t10_message);

  banner.className = `status-banner ${level} sticky-status`;
  headEl.textContent = `${icon} ${headline}`;
  headEl.title = headline;

  const updateCarets = () => {
    if (!notes.length) {
      countEl.hidden = true;
      return;
    }
    countEl.hidden = false;
    countEl.textContent = `${notes.length} note${notes.length === 1 ? "" : "s"} ${banner.open ? "▴" : "▾"}`;
  };

  if (!notes.length) {
    notesEl.innerHTML = `<div class="t10-note-item">No warnings or additional shop notes.</div>`;
  } else {
    notesEl.innerHTML = notes
      .map(
        (n, i) => `
      <div class="t10-note-item">
        <div class="t10-note-top">
          <span class="t10-note-tag ${n.tagCls}">${esc(n.tag)}</span>
          <span>${esc(n.text)}</span>
        </div>
        ${n.action ? `<div class="t10-note-actions"><button type="button" class="link-btn" data-note-act="${i}">${esc(n.actionLabel)}</button></div>` : ""}
      </div>`
      )
      .join("");

    notesEl.querySelectorAll("[data-note-act]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const item = notes[Number(btn.dataset.noteAct)];
        if (!item) return;
        if (item.action === "standards") {
          const dlg = document.getElementById("settings-dialog");
          if (dlg && !dlg.open) dlg.showModal();
          const field = document.querySelector(`#settings-form [name="${item.focusField}"]`);
          if (field) field.focus();
        } else if (item.action === "weight") {
          const field = document.querySelector('#design-form [name="product_weight_lb"]');
          if (field) {
            field.focus();
            field.select();
          }
        }
      });
    });
  }

  banner.open = level === "error" ? true : Boolean(state.bannerUserOpen);
  updateCarets();
}

function renderDesign(d) {
  if (!d) return;
  document.getElementById("status-short").textContent = d.status_short || "Ready";
  renderStatusBanner(d);

  const g = d.geom || {};
  const p = d.purchase || {};
  const kpi = document.getElementById("kpi-strip");
  const rawWtLine = String(d.rules?.weight_line || "").trim();
  const wtLine = rawWtLine ? rawWtLine[0].toUpperCase() + rawWtLine.slice(1) : `Tier ${g.tier || "A"}`;
  const kpis = [
    ["Outside Dims (OD)", `${fmtNum(g.od_l)}" × ${fmtNum(g.od_w)}" × ${fmtNum(g.od_h)}"`, g.pallet_only ? "Pallet / Open Base" : "Enclosed Crate"],
    ["Internal Clear", `${fmtNum(g.l)}" × ${fmtNum(g.w)}" × ${fmtNum(g.h)}"`, `Prod ${fmtNum(g.prod_l)}×${fmtNum(g.prod_w)}×${fmtNum(g.prod_h)}`],
    ["Estimated Cost", `$${Number(p.total_cost || 0).toFixed(2)}`, `${p.total_boards || 0} boards · ${p.total_sheets || 0} sheets`],
    ["Lumber Volume", `${Number(p.total_board_feet || 0).toFixed(1)} BF`, `Margin ${Number(d.strength_margin || 0).toFixed(2)}× (${d.strength_gov || "—"})`],
    ["Load / Fork", wtLine, g.fork_text || (g.four_way ? "4-Way Notched" : "2-Way")],
  ];
  kpi.innerHTML = kpis.map(([lbl, val, sub]) => `
    <div class="kpi-card">
      <div class="kpi-label">${esc(lbl)}</div>
      <div class="kpi-val">${esc(val)}</div>
      <div class="kpi-sub">${esc(sub)}</div>
    </div>
  `).join("");

  if (viewer) {
    viewer.setScene(d.viewer_bodies || [], [g.od_l || 60, g.od_w || 40, g.od_h || 40]);
    syncUnhideButton();
  }

  const r = d.rules || {};
  const ruleRows = [
    ["Rule 1 · Cleats & Spans", r.cleats_stat, r.cleats_det],
    ["Rule 2 · Fork Entry", r.fork_stat, r.fork_det],
    ["Rule 3 · Stacking & Tip", r.stack_stat, r.stack_det],
    ["Rule 4 · Shop Cuts", r.cuts_stat, r.cuts_det],
  ];
  document.getElementById("rules-list").innerHTML = ruleRows.map(([title, stat, det]) => {
    const s = String(stat || "");
    const cls = /fail|do not/i.test(s) ? "fail" : /warn|near/i.test(s) ? "warn" : "pass";
    const openAttr = cls === "pass" ? "" : " open";
    return `<details class="rule-row"${openAttr}>
      <summary><span>${esc(title)}</span><span class="rule-pill ${cls}">${esc(s || "—")}</span></summary>
      <div class="rule-det">${esc(det || "No notes.")}</div>
    </details>`;
  }).join("");

  const eff = d.efficiency;
  const effBox = document.getElementById("efficiency-box");
  if (eff && eff.baseline_ok) {
    const dBrd = Number(eff.design_boards || 0) - Number(eff.base_boards || 0);
    const dSht = Number(eff.design_sheets || 0) - Number(eff.base_sheets || 0);
    const dCost = Number(eff.design_cost || 0) - Number(eff.base_cost || 0);
    const pillCls = (n) => (n < -0.005 ? "save" : n > 0.005 ? "add" : "flat");
    const signStr = (n, suf = "") => (n > 0 ? `+${n}${suf}` : `${n}${suf}`);
    const costStr = (dCost >= 0 ? "+$" : "-$") + Math.abs(dCost).toFixed(2);
    effBox.innerHTML = `<div><strong>${esc(eff.change_text)}</strong></div>
      <div class="eff-pills">
        <span class="eff-pill ${pillCls(dBrd)}">Boards: ${eff.design_boards} (${signStr(dBrd)})</span>
        <span class="eff-pill ${pillCls(dSht)}">Sheets: ${eff.design_sheets} (${signStr(dSht)})</span>
        <span class="eff-pill ${pillCls(dCost)}">Cost: $${eff.design_cost.toFixed(2)} (${costStr})</span>
      </div>`;
  } else {
    effBox.textContent = "Efficiency delta unavailable (failed baseline or disabled).";
  }

  const isDesignError = d.t10_level === "error" || Boolean(d.failed);
  const lumRows = d.lumber_bom || [];
  const panRows = d.panel_bom || [];
  const hwRows = d.hardware_bom || [];

  const lumTbody = document.querySelector("#tbl-lumber-bom tbody");
  if (lumRows.length) {
    lumTbody.innerHTML = lumRows.map((ln, idx) => {
      const ids = Array.isArray(ln.member_ids) ? ln.member_ids : [];
      const pickable = ids.length > 0;
      const cls = pickable ? "bom-data-row bom-pickable" : "bom-data-row bom-non-pickable";
      const attrs = pickable
        ? `tabindex="0" role="button" data-bom-ids="${esc(ids.join(","))}" data-bom-unspliced="${ln.note === "splice not designed" ? "1" : ""}" title="Click or press Enter to highlight in 3D"`
        : `title="BOM-only item (not modeled as a 3D body)"`;
      const badge = pickable ? "" : `<span class="bom-only-tag">BOM only</span>`;
      return `
        <tr class="${cls}" data-bom-idx="${idx}" data-bom-qty="${Number(ln.qty || 0)}" ${attrs}>
          <td data-label="Description">${esc(ln.desc)}${badge}</td>
          <td data-label="Profile">${esc(ln.profile)}</td>
          <td data-label="Cut (in)" class="num">${fmtNum(ln.cut_in, 4)}</td>
          <td data-label="Qty" class="num">${ln.qty}</td>
          <td data-label="Notes">${esc(ln.note)}</td>
        </tr>
      `;
    }).join("");
    lumTbody.querySelectorAll("tr.bom-pickable").forEach((tr) => {
      const activate = () => {
        document.querySelectorAll("#panel-bom tr.bom-selected").forEach((x) => x.classList.remove("bom-selected"));
        tr.classList.add("bom-selected");
        const ids = (tr.dataset.bomIds || "").split(",").filter(Boolean);
        highlightBomIn3D(ids, { unsplicedHint: tr.dataset.bomUnspliced === "1" });
      };
      tr.addEventListener("click", activate);
      tr.addEventListener("keydown", (e) => {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          activate();
        }
      });
    });
  } else {
    const emptyMsg = isDesignError
      ? "Fix design validation error to generate Lumber BOM."
      : "No lumber parts for this configuration.";
    lumTbody.innerHTML = `<tr class="bom-empty-row"><td colspan="5">${esc(emptyMsg)}</td></tr>`;
  }

  const panTbody = document.querySelector("#tbl-panel-bom tbody");
  if (panRows.length) {
    panTbody.innerHTML = panRows.map((pn, idx) => {
      const ids = Array.isArray(pn.member_ids) ? pn.member_ids : [];
      const pickable = ids.length > 0;
      const cls = pickable ? "bom-data-row bom-pickable" : "bom-data-row bom-non-pickable";
      const attrs = pickable
        ? `tabindex="0" role="button" data-bom-ids="${esc(ids.join(","))}" title="Click or press Enter to highlight in 3D"`
        : `title="BOM-only item (not modeled as a 3D body)"`;
      const badge = pickable ? "" : `<span class="bom-only-tag">BOM only</span>`;
      return `
        <tr class="${cls}" data-bom-idx="${idx}" data-bom-qty="${Number(pn.qty || 0)}" ${attrs}>
          <td data-label="Description">${esc(pn.desc)}${badge}</td>
          <td data-label="Material">${esc(pn.material)}</td>
          <td data-label="W (in)" class="num">${fmtNum(pn.w_in, 4)}</td>
          <td data-label="H (in)" class="num">${fmtNum(pn.h_in, 4)}</td>
          <td data-label="Qty" class="num">${pn.qty}</td>
          <td data-label="Notes">${esc(pn.note)}</td>
        </tr>
      `;
    }).join("");
    panTbody.querySelectorAll("tr.bom-pickable").forEach((tr) => {
      const activate = () => {
        document.querySelectorAll("#panel-bom tr.bom-selected").forEach((x) => x.classList.remove("bom-selected"));
        tr.classList.add("bom-selected");
        const ids = (tr.dataset.bomIds || "").split(",").filter(Boolean);
        highlightBomIn3D(ids, {});
      };
      tr.addEventListener("click", activate);
      tr.addEventListener("keydown", (e) => {
        if (e.key === "Enter" || e.key === " ") {
          e.preventDefault();
          activate();
        }
      });
    });
  } else {
    const emptyMsg = isDesignError
      ? "Fix design validation error to generate Panel BOM."
      : "No sheathing panels (open-frame or lumber-deck configuration).";
    panTbody.innerHTML = `<tr class="bom-empty-row"><td colspan="6">${esc(emptyMsg)}</td></tr>`;
  }

  const hwTbody = document.querySelector("#tbl-hw-bom tbody");
  if (hwRows.length) {
    hwTbody.innerHTML = hwRows.map((hw, idx) => `
      <tr class="bom-data-row" data-bom-idx="${idx}" data-bom-qty="${hw.qty == null ? "" : Number(hw.qty)}">
        <td data-label="Item">${esc(hw.item)}</td>
        <td data-label="Qty" class="num">${hw.qty ?? "—"}</td>
        <td data-label="Notes">${esc(hw.note)}</td>
      </tr>
    `).join("");
  } else {
    const emptyMsg = isDesignError
      ? "Fix design validation error to generate Hardware BOM."
      : "No hardware lines — configure fastener type & spacing in Shop Standards (or enable splice design).";
    hwTbody.innerHTML = `<tr class="bom-empty-row"><td colspan="3">${esc(emptyMsg)}</td></tr>`;
  }

  const lumPcs = lumRows.reduce((s, r) => s + Number(r.qty || 0), 0);
  const panPcs = panRows.reduce((s, r) => s + Number(r.qty || 0), 0);
  const hwKnownPcs = hwRows.reduce((s, r) => s + (r.qty == null ? 0 : Number(r.qty)), 0);
  const hwHasTbd = hwRows.some((r) => r.qty == null);
  const hwSummaryTxt = hwRows.length === 0
    ? "0 lines"
    : hwHasTbd && hwKnownPcs === 0
      ? `${hwRows.length} line${hwRows.length === 1 ? "" : "s"} (TBD)`
      : `${hwRows.length} line${hwRows.length === 1 ? "" : "s"} (${hwKnownPcs}${hwHasTbd ? "+ TBD" : ""} pcs)`;
  const bomSummaryEl = document.getElementById("bom-summary");
  if (bomSummaryEl) {
    bomSummaryEl.textContent =
      `Lumber: ${lumRows.length} line${lumRows.length === 1 ? "" : "s"} (${lumPcs} pcs) · ` +
      `Panels: ${panRows.length} line${panRows.length === 1 ? "" : "s"} (${panPcs} pcs) · ` +
      `Hardware: ${hwSummaryTxt}`;
  }
  applyBomFilter();

  const resolvedKerf = Math.max(0, Number(d.job?.kerf_in ?? state.job.kerf_in ?? 0.125));
  const groupBoards = Boolean(document.getElementById("cuts-group-boards")?.checked ?? true);
  renderLumberDiagrams(document.getElementById("lumber-diagrams"), d.lumber_nest, resolvedKerf, {
    failed: isDesignError,
    groupIdentical: groupBoards,
  });
  renderSheetDiagrams(document.getElementById("sheet-diagrams"), d.panel_nest, {
    failed: isDesignError,
    kerfIn: resolvedKerf,
  });

  const purTotalsEl = document.getElementById("purchase-totals");
  if (purTotalsEl) {
    purTotalsEl.textContent =
      `Total: $${Number(p.total_cost || 0).toFixed(2)} (Lumber $${Number(p.lumber_cost || 0).toFixed(2)} · Sheets $${Number(p.sheet_cost || 0).toFixed(2)}) · ` +
      `${p.total_boards || 0} Boards (${Number(p.total_board_feet || 0).toFixed(1)} BF) · ${p.total_sheets || 0} Sheets`;
  }

  const purWarnEl = document.getElementById("purchase-warn");
  if (purWarnEl) {
    const warnMsgs = [];
    if (p.unplaced_note) warnMsgs.push(p.unplaced_note);
    if (p.tbd_exclusion_note) warnMsgs.push(p.tbd_exclusion_note);
    if (warnMsgs.length) {
      purWarnEl.hidden = false;
      purWarnEl.textContent = warnMsgs.join(" | ");
    } else {
      purWarnEl.hidden = true;
      purWarnEl.textContent = "";
    }
  }

  const purLines = p.lines || [];
  const purTbody = document.querySelector("#tbl-purchase tbody");
  const purTfoot = document.querySelector("#tbl-purchase tfoot");
  if (purLines.length) {
    purTbody.innerHTML = purLines.map((pl) => {
      const kindLabel = pl.kind === "sheet" ? "Sheet" : pl.kind === "lumber" ? "Lumber" : String(pl.kind || "");
      return `
        <tr>
          <td data-label="Kind">${esc(kindLabel)}</td>
          <td data-label="Item">${esc(pl.item)}</td>
          <td data-label="Size">${esc(pl.size_label)}</td>
          <td data-label="Qty" class="num">${pl.qty}</td>
          <td data-label="Unit Cost" class="num">${pl.is_tbd || pl.unit_cost == null ? "TBD" : "$" + Number(pl.unit_cost).toFixed(2)}</td>
          <td data-label="Extended" class="num">${pl.is_tbd || pl.extended_cost == null ? "TBD" : "$" + Number(pl.extended_cost).toFixed(2)}</td>
        </tr>
      `;
    }).join("");
    if (purTfoot) {
      const tbdTag = (p.tbd_items || []).length ? " (excl. TBD)" : "";
      purTfoot.innerHTML =
        `<tr><td colspan="3">Total${esc(tbdTag)}</td>` +
        `<td class="num">${(p.total_boards || 0) + (p.total_sheets || 0)}</td>` +
        `<td>Lumber $${Number(p.lumber_cost || 0).toFixed(2)} · Sheets $${Number(p.sheet_cost || 0).toFixed(2)}</td>` +
        `<td class="num">$${Number(p.total_cost || 0).toFixed(2)}</td></tr>`;
    }
  } else {
    const emptyMsg = isDesignError
      ? "Fix design or validation errors to generate the purchase order."
      : "No purchase items (check active stock lengths & sheets below).";
    purTbody.innerHTML = `<tr class="bom-empty-row"><td colspan="6">${esc(emptyMsg)}</td></tr>`;
    if (purTfoot) purTfoot.innerHTML = "";
  }

  renderTraveler(d);
  updateStatusBar();
}

function renderStockTables() {
  const lumBody = document.querySelector("#tbl-stock-lumber tbody");
  lumBody.innerHTML = state.catalog.lumber.map((row, idx) => `
    <tr class="stock-data-row">
      <td data-label="Active"><input type="checkbox" data-lum-idx="${idx}" data-field="active" aria-label="Lumber row ${idx + 1} active" ${row.active ? "checked" : ""}></td>
      <td data-label="Profile"><input type="text" class="stock-txt-inp" data-lum-idx="${idx}" data-field="profile" aria-label="Lumber row ${idx + 1} profile" value="${esc(row.profile)}"></td>
      <td data-label="Len (in)"><input type="number" class="stock-num-inp" step="0.5" min="1" data-lum-idx="${idx}" data-field="length_in" aria-label="Lumber row ${idx + 1} length inches" value="${row.length_in}"></td>
      <td data-label="Supplier"><input type="text" class="stock-txt-inp" data-lum-idx="${idx}" data-field="supplier" aria-label="Lumber row ${idx + 1} supplier" value="${esc(row.supplier || "")}"></td>
      <td data-label="Cost ($)"><input type="number" class="stock-num-inp" step="0.01" min="0" data-lum-idx="${idx}" data-field="unit_cost" aria-label="Lumber row ${idx + 1} cost dollars" value="${row.unit_cost ?? ""}" placeholder="TBD"></td>
      <td><button type="button" class="btn-xs" data-del-lum="${idx}" title="Delete lumber row" aria-label="Delete lumber row ${idx + 1}">&times;</button></td>
    </tr>
  `).join("");

  const shBody = document.querySelector("#tbl-stock-sheets tbody");
  shBody.innerHTML = state.catalog.sheets.map((row, idx) => `
    <tr class="stock-data-row">
      <td data-label="Active"><input type="checkbox" data-sh-idx="${idx}" data-field="active" aria-label="Sheet row ${idx + 1} active" ${row.active ? "checked" : ""}></td>
      <td data-label="Material"><input type="text" class="stock-txt-inp" data-sh-idx="${idx}" data-field="material" aria-label="Sheet row ${idx + 1} material" value="${esc(row.material)}"></td>
      <td data-label="W (in)"><input type="number" class="stock-num-inp" step="0.5" min="1" data-sh-idx="${idx}" data-field="width_in" aria-label="Sheet row ${idx + 1} width inches" value="${row.width_in}"></td>
      <td data-label="H (in)"><input type="number" class="stock-num-inp" step="0.5" min="1" data-sh-idx="${idx}" data-field="height_in" aria-label="Sheet row ${idx + 1} height inches" value="${row.height_in}"></td>
      <td data-label="Supplier"><input type="text" class="stock-txt-inp" data-sh-idx="${idx}" data-field="supplier" aria-label="Sheet row ${idx + 1} supplier" value="${esc(row.supplier || "")}"></td>
      <td data-label="Cost ($)"><input type="number" class="stock-num-inp" step="0.01" min="0" data-sh-idx="${idx}" data-field="unit_cost" aria-label="Sheet row ${idx + 1} cost dollars" value="${row.unit_cost ?? ""}" placeholder="TBD"></td>
      <td><button type="button" class="btn-xs" data-del-sh="${idx}" title="Delete sheet row" aria-label="Delete sheet row ${idx + 1}">&times;</button></td>
    </tr>
  `).join("");

  lumBody.querySelectorAll("[data-del-lum]").forEach((btn) => {
    btn.addEventListener("click", () => {
      collectStockFromTables();
      state.catalog.lumber.splice(Number(btn.dataset.delLum), 1);
      renderStockTables();
      setStockDirty(true);
      scheduleStockPreview();
    });
  });
  shBody.querySelectorAll("[data-del-sh]").forEach((btn) => {
    btn.addEventListener("click", () => {
      collectStockFromTables();
      state.catalog.sheets.splice(Number(btn.dataset.delSh), 1);
      renderStockTables();
      setStockDirty(true);
      scheduleStockPreview();
    });
  });
  applyStockFilter();
}

function applyStockFilter() {
  const inp = document.getElementById("stock-filter");
  const q = (inp ? inp.value : "").trim().toLowerCase();
  const statusEl = document.getElementById("stock-filter-status");
  let total = 0;
  let visible = 0;
  for (const sel of ["#tbl-stock-lumber tbody tr.stock-data-row", "#tbl-stock-sheets tbody tr.stock-data-row"]) {
    document.querySelectorAll(sel).forEach((tr) => {
      total += 1;
      let txt = "";
      tr.querySelectorAll("input").forEach((el) => {
        if (el.type === "checkbox") txt += el.checked ? " active " : " inactive ";
        else txt += " " + (el.value || "");
      });
      const show = !q || txt.toLowerCase().includes(q);
      tr.hidden = !show;
      if (show) visible += 1;
    });
  }
  if (statusEl) {
    statusEl.textContent = q && total > 0 ? `Showing ${visible} of ${total} stock rows` : "";
  }
}

function collectStockFromTables() {
  document.querySelectorAll("[data-lum-idx]").forEach((inp) => {
    const idx = Number(inp.dataset.lumIdx);
    const field = inp.dataset.field;
    if (!state.catalog.lumber[idx]) return;
    if (field === "active") {
      state.catalog.lumber[idx].active = inp.checked;
    } else if (field === "unit_cost") {
      if (inp.value === "") {
        state.catalog.lumber[idx].unit_cost = null;
      } else {
        const n = Number(inp.value);
        state.catalog.lumber[idx].unit_cost = Number.isFinite(n) ? n : NaN;
      }
    } else if (field === "length_in") {
      const n = Number(inp.value);
      state.catalog.lumber[idx].length_in = inp.value === "" || !Number.isFinite(n) ? 0 : n;
    } else {
      state.catalog.lumber[idx][field] = inp.value;
    }
  });
  document.querySelectorAll("[data-sh-idx]").forEach((inp) => {
    const idx = Number(inp.dataset.shIdx);
    const field = inp.dataset.field;
    if (!state.catalog.sheets[idx]) return;
    if (field === "active") {
      state.catalog.sheets[idx].active = inp.checked;
    } else if (field === "unit_cost") {
      if (inp.value === "") {
        state.catalog.sheets[idx].unit_cost = null;
      } else {
        const n = Number(inp.value);
        state.catalog.sheets[idx].unit_cost = Number.isFinite(n) ? n : NaN;
      }
    } else if (field === "width_in" || field === "height_in") {
      const n = Number(inp.value);
      state.catalog.sheets[idx][field] = inp.value === "" || !Number.isFinite(n) ? 0 : n;
    } else {
      state.catalog.sheets[idx][field] = inp.value;
    }
  });
}

function validateStockCatalog(cat) {
  const lumber = cat?.lumber || [];
  const sheets = cat?.sheets || [];
  if (!lumber.length && !sheets.length) {
    return { ok: false, error: "Stock catalog cannot be empty; keep at least one item or reset defaults." };
  }
  for (let i = 0; i < lumber.length; i += 1) {
    const r = lumber[i];
    if (!String(r.profile || "").trim()) return { ok: false, error: `Lumber row #${i + 1}: Profile cannot be blank.` };
    if (!Number.isFinite(Number(r.length_in)) || Number(r.length_in) <= 0) {
      return { ok: false, error: `Lumber row #${i + 1} (${r.profile}): Length must be > 0.` };
    }
    if (r.unit_cost != null && (!Number.isFinite(Number(r.unit_cost)) || Number(r.unit_cost) < 0)) {
      return { ok: false, error: `Lumber row #${i + 1} (${r.profile}): Cost cannot be negative or invalid.` };
    }
  }
  for (let i = 0; i < sheets.length; i += 1) {
    const r = sheets[i];
    if (!String(r.material || "").trim()) return { ok: false, error: `Sheet row #${i + 1}: Material cannot be blank.` };
    if (!Number.isFinite(Number(r.width_in)) || Number(r.width_in) <= 0 || !Number.isFinite(Number(r.height_in)) || Number(r.height_in) <= 0) {
      return { ok: false, error: `Sheet row #${i + 1} (${r.material}): Width and Height must be > 0.` };
    }
    if (r.unit_cost != null && (!Number.isFinite(Number(r.unit_cost)) || Number(r.unit_cost) < 0)) {
      return { ok: false, error: `Sheet row #${i + 1} (${r.material}): Cost cannot be negative or invalid.` };
    }
  }
  return { ok: true, error: "" };
}

function scheduleStockPreview() {
  if (!validateStockCatalog(state.catalog).ok) return;
  clearTimeout(state.timer);
  state.timer = setTimeout(() => runDesign(), 180);
}

function localIsoDate() {
  const now = new Date();
  const y = now.getFullYear();
  const m = String(now.getMonth() + 1).padStart(2, "0");
  const d = String(now.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

function renderTraveler(d) {
  const host = document.getElementById("print-traveler");
  if (!d) {
    host.innerHTML = "<p>Design pending...</p>";
    return;
  }
  if (d.failed || d.t10_level === "error") {
    host.innerHTML = `
      <div class="traveler-error-box">
        <strong>Shop Traveler Unavailable — Design Validation Error</strong>
        <p style="margin:6px 0 0">${esc(d.t10_message || "Fix design or input errors before printing the Shop Traveler.")}</p>
      </div>
    `;
    return;
  }
  const g = d.geom || {};
  const j = d.job || state.job || {};
  const cfg = d.config || state.config || {};
  const br = state.branding || {};
  const pur = d.purchase || {};
  const lumRows = d.lumber_bom || [];
  const panRows = d.panel_bom || [];
  const hwRows = d.hardware_bom || [];
  const lumPcs = lumRows.reduce((s, ln) => s + Number(ln.qty || 0), 0);
  const snapUrl = viewer ? viewer.toDataURL() : "";
  const ispmHtml = br.ispm15_enabled ? `
    <div class="ispm15-box" aria-label="ISPM-15 Heat Treated Certification">
      <div class="ispm15-ippc">IPPC</div>
      <div class="ispm15-body">
        <div>ISPM-15 CERTIFIED</div>
        <div>${esc(br.ispm15_stamp || "US-00000 HT DB")}</div>
      </div>
    </div>
  ` : "";

  const rawLogo = String(br.logo_data_url || "").trim();
  const safeLogoUrl = /^data:image\/[a-z0-9.+-]+;base64,[a-z0-9+/=\s]+$/i.test(rawLogo) ? rawLogo : "";

  const shopWarns = [];
  const pushWarn = (msg) => {
    const t = String(msg || "").trim();
    if (t && !shopWarns.includes(t)) shopWarns.push(t);
  };
  (d.splice_warnings || []).forEach(pushWarn);
  if (pur.unplaced_note) pushWarn(pur.unplaced_note);
  if (pur.tbd_exclusion_note) pushWarn(pur.tbd_exclusion_note);
  if (d.t10_level === "warn" && d.t10_message) {
    const core = d.t10_message.replace(/^WARNING:\s*/i, "");
    core.split("|").forEach((part) => {
      const seg = part.trim();
      if (seg && !/^NOTE:/i.test(seg)) pushWarn(seg);
    });
  }

  const warnHtml = shopWarns.length
    ? `<div class="traveler-warn-box"><strong>Shop Notes &amp; Warnings:</strong><ul>${shopWarns.map((w) => `<li>${esc(w)}</li>`).join("")}</ul></div>`
    : "";

  const kerfVal = Math.max(0, Number(j.kerf_in ?? state.job?.kerf_in ?? 0.125));
  const species = String(cfg.species_grade || "").trim() || "Shop standard";
  const poLines = (pur.lines || []).map((l) => `${esc(l.qty)}× ${esc(l.item)} (${esc(l.size_label)})`).join(" · ");
  const poSummary = poLines
    ? `${poLines} — <b>Est. Material Total: $${Number(pur.total_cost || 0).toFixed(2)}</b>`
    : "No stock items nested — check Shop Notes &amp; Warnings above.";

  const panHwBody = [
    ...panRows.map((pn) => `<tr><td>${esc(pn.desc)}</td><td>${esc(pn.material)}</td><td>${fmtNum(pn.w_in, 4)}×${fmtNum(pn.h_in, 4)}</td><td class="num">${pn.qty}</td></tr>`),
    ...hwRows.map((hw) => `<tr><td>${esc(hw.item)}</td><td>Hardware</td><td>${esc(hw.note || "—")}</td><td class="num">${hw.qty ?? "—"}</td></tr>`),
  ].join("");

  host.innerHTML = `
    ${d.do_not_stack_banner ? '<div class="dns-banner">DO NOT STACK</div>' : ""}
    <div class="traveler-hdr">
      <div class="traveler-brand">
        ${safeLogoUrl ? `<img class="traveler-logo" src="${esc(safeLogoUrl)}" alt="Company logo">` : ""}
        <div>
          <h2 style="margin:0">${esc(br.company_name || "CRATE SHOP TRAVELER")}</h2>
          ${br.shop_contact ? `<div style="font-size:12px;color:#475569">${esc(br.shop_contact)}</div>` : ""}
          <div>Job: <b>${esc(j.job_no || "Unassigned")}</b> · Customer: <b>${esc(j.customer || "—")}</b> · Product: <b>${esc(j.product || "—")}</b></div>
          <div>Designed By: ${esc(j.designed_by || "—")} · Date: ${esc(j.date || localIsoDate())}</div>
        </div>
      </div>
      <div style="text-align:right">
        ${ispmHtml}
        <div><b>OD: ${fmtNum(g.od_l, 4)}" × ${fmtNum(g.od_w, 4)}" × ${fmtNum(g.od_h, 4)}"</b></div>
        <div>Internal Clear: ${fmtNum(g.l, 4)}" × ${fmtNum(g.w, 4)}" × ${fmtNum(g.h, 4)}"</div>
        <div>${esc(d.rules?.weight_line || "")} · ${esc(g.fork_text || "")}</div>
      </div>
    </div>
    <div class="traveler-spec-strip">
      <span><strong>Species / Grade:</strong> ${esc(species)}</span>
      <span><strong>Saw Kerf:</strong> ${fmtNum(kerfVal, 4)}"</span>
      <span><strong>Stock:</strong> ${pur.total_boards || 0} boards (${Number(pur.total_board_feet || 0).toFixed(1)} BF) · ${pur.total_sheets || 0} sheets</span>
      <span><strong>Est. Material Cost:</strong> $${Number(pur.total_cost || 0).toFixed(2)}</span>
    </div>
    ${warnHtml}
    <div class="traveler-grid">
      <div>
        <h3 style="margin:0 0 6px">Lumber Cut List (${lumRows.length} line${lumRows.length === 1 ? "" : "s"} · ${lumPcs} pcs)</h3>
        <table class="traveler-table">
          <thead><tr><th>Description</th><th>Profile</th><th class="num">Cut (in)</th><th class="num">Qty</th><th>Notes</th></tr></thead>
          <tbody>
            ${lumRows.length
              ? lumRows.map((ln) => `<tr><td>${esc(ln.desc)}</td><td>${esc(ln.profile)}</td><td class="num">${fmtNum(ln.cut_in, 4)}</td><td class="num">${ln.qty}</td><td>${esc(ln.note)}</td></tr>`).join("")
              : `<tr><td colspan="5" style="text-align:center;color:#64748b;font-style:italic">No lumber cuts for this configuration.</td></tr>`}
          </tbody>
        </table>
      </div>
      <div>
        ${snapUrl ? `<img class="traveler-snap" src="${snapUrl}" alt="3D Crate Preview Snapshot">` : ""}
        <h3 style="margin:10px 0 6px">Panels &amp; Hardware</h3>
        <table class="traveler-table">
          <thead><tr><th>Panel / Item</th><th>Material</th><th>Size / Spec</th><th class="num">Qty</th></tr></thead>
          <tbody>
            ${panHwBody || `<tr><td colspan="4" style="text-align:center;color:#64748b;font-style:italic">None (open-frame / no sheathing or fasteners configured).</td></tr>`}
          </tbody>
        </table>
        <div class="traveler-po-box"><strong>Purchase Order:</strong> ${poSummary}</div>
      </div>
    </div>
    <div class="signoff-row">
      <div class="signoff-box">Cut By / Saw Op</div>
      <div class="signoff-box">Assembled By</div>
      <div class="signoff-box">QC Inspected By</div>
      <div class="signoff-box">Ship Date / Carrier</div>
    </div>
  `;
}

function printShopTraveler() {
  if (!state.design || state.design.failed || state.design.t10_level === "error") {
    showToast("Fix design validation errors before printing the Shop Traveler", "", 4000);
    return;
  }
  readBrandingForm();
  renderTraveler(state.design);
  window.print();
}

async function handleExport(fmt) {
  readFormToState();
  collectStockFromTables();
  const payload = { job: state.job, config: state.config, catalog: state.catalog };
  const suggested = state.job.job_no || state.job.product || "crate_design";
  const api = desktopApi();

  if (api && typeof api.export_file_dialog === "function") {
    try {
      const saved = await api.export_file_dialog(fmt, suggested, payload);
      if (saved) showToast(`Saved ${saved.filename}`, saved.path);
    } catch (err) {
      showToast(String(err || `Export ${fmt.toUpperCase()} failed`), "", 4500);
    }
    return;
  }

  const res = await fetch(`/api/export/${fmt}`, {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify(payload),
  });
  if (!res.ok) {
    const err = await res.json().catch(() => ({}));
    showToast(formatApiError(err, `Export ${fmt.toUpperCase()} failed`), "", 4500);
    return;
  }
  const blob = await res.blob();
  const disp = res.headers.get("Content-Disposition") || "";
  const match = disp.match(/filename="([^"]+)"/);
  const fname = match ? match[1] : `crate_design.${fmt === "obj" ? "zip" : fmt}`;
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = fname;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
  showToast(`Downloaded ${fname}`);
}

async function handleOpenJob() {
  const api = desktopApi();
  if (api && typeof api.open_job_dialog === "function") {
    const loaded = await api.open_job_dialog();
    if (loaded) applyLoadedJob(loaded);
    return;
  }
  await refreshJobsDialog();
  document.getElementById("jobs-dialog").showModal();
}

async function handleSaveJob(saveAs = false) {
  readFormToState();
  collectStockFromTables();
  const payload = { job: state.job, config: state.config, catalog: state.catalog };
  const suggested = state.currentJobFile || state.job.job_no || state.job.product || "crate_job";
  const api = desktopApi();

  if (api && !saveAs && state.currentJobPath && typeof api.save_job_path === "function") {
    const res = await api.save_job_path(state.currentJobPath, payload);
    if (res) {
      state.currentJobFile = res.filename;
      state.currentJobPath = res.path;
      if (res.recent_jobs) {
        state.preferences.recent_jobs = res.recent_jobs;
        renderRecentDrawer();
      }
      setDirty(false);
      showToast(`Saved ${res.filename}`, res.path);
    }
    return;
  }

  if (api && (saveAs || !state.currentJobFile)) {
    const res = await api.save_job_dialog(suggested, payload);
    if (res) {
      state.currentJobFile = res.filename;
      state.currentJobPath = res.path || "";
      if (res.recent_jobs) {
        state.preferences.recent_jobs = res.recent_jobs;
        renderRecentDrawer();
      }
      setDirty(false);
      showToast(`Saved ${res.filename}`, res.path);
    }
    return;
  }

  if (!saveAs && state.currentJobFile) {
    const r = await fetch("/api/jobs", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ filename: state.currentJobFile, ...payload }),
    });
    if (r.ok) {
      const saved = await r.json();
      if (saved.recent_jobs) {
        state.preferences.recent_jobs = saved.recent_jobs;
        renderRecentDrawer();
      }
      setDirty(false);
      showToast(`Saved ${saved.filename}`, saved.path);
    }
    return;
  }

  await refreshJobsDialog();
  document.getElementById("jobs-dialog").showModal();
}

async function refreshJobsDialog() {
  const res = await fetch("/api/jobs");
  const data = await res.json();
  const listEl = document.getElementById("jobs-list");
  if (!data.jobs || !data.jobs.length) {
    listEl.innerHTML = "<p>No saved jobs yet in Jobs/.</p>";
    return;
  }
  listEl.innerHTML = data.jobs.map((j) => `
    <div class="job-item">
      <div>
        <strong>${esc(j.filename)}</strong>
        <div style="font-size:12px;color:var(--xp-muted)">${esc(j.job_no || "—")} · ${esc(j.customer || "—")} · ${esc(j.dims)}</div>
      </div>
      <button type="button" class="btn btn-secondary" data-load-job="${esc(j.filename)}">Load</button>
    </div>
  `).join("");

  listEl.querySelectorAll("[data-load-job]").forEach((btn) => {
    btn.addEventListener("click", async () => {
      const r = await fetch(`/api/jobs/${encodeURIComponent(btn.dataset.loadJob)}`);
      if (!r.ok) return showToast("Failed to load job");
      applyLoadedJob(await r.json());
      document.getElementById("jobs-dialog").close();
    });
  });
}

function wireDesktopPresence() {
  const api = desktopApi();
  document.getElementById("btn-choose-ws").hidden = !api;
  const sep = document.getElementById("sep-choose-ws");
  if (sep) sep.hidden = !api;
  setDirty(state.dirty);
}

async function bootstrap() {
  initDialogPolyfills();
  initMenuPopovers();
  initTabs();

  const canvas = document.getElementById("crate-canvas");
  viewer = new CrateViewer3D(canvas, document.getElementById("viewer-hover"), renderInspector);

  const res = await fetch("/api/defaults");
  const defs = await res.json();
  state.defaultJob = { ...defs.job };
  state.job = { ...defs.job };
  state.config = defs.config;
  state.catalog = defs.catalog;
  state.branding = { ...state.branding, ...(defs.branding || {}) };
  state.preferences = { ...state.preferences, ...(defs.preferences || {}) };
  state.savedDesigns = Array.isArray(defs.saved_designs) ? defs.saved_designs : [];
  state.optionLists = defs.option_lists || {};
  state.workspaceDir = defs.workspace_dir || "";
  const applyCadDetection = (info) => {
    const probing = Boolean(info.cad_probing);
    state.swAvailable = Boolean(info.sw_available);
    state.fcAvailable = Boolean(info.fc_available);
    state.fcCmd = info.fc_cmd || "";
    state.cadBackends = Array.isArray(info.cad_backends) ? info.cad_backends : [];
    if (!state.selectedCadId && state.cadBackends.length) {
      const firstReady = state.cadBackends.find((b) => b.available) || state.cadBackends[0];
      state.selectedCadId = firstReady.id;
    }

    const swBanner = document.getElementById("sw-detect-banner");
    if (probing && !state.cadBackends.length) {
      swBanner.className = "status-banner warn";
      swBanner.textContent = "Checking SolidWorks COM availability…";
    } else if (state.swAvailable) {
      swBanner.className = "status-banner ok";
      swBanner.textContent = "SolidWorks COM detected — ready to generate .SLDPRT (SW 2020–2026+)";
    } else {
      swBanner.className = "status-banner warn";
      swBanner.textContent = "SolidWorks not detected on this PC — use STEP/DXF/STL export for cross-CAD portability";
    }

    const fcBanner = document.getElementById("fc-detect-banner");
    if (probing && !state.cadBackends.length) {
      fcBanner.className = "status-banner warn";
      fcBanner.textContent = "Checking FreeCAD CLI availability…";
    } else if (state.fcAvailable) {
      fcBanner.className = "status-banner ok";
      fcBanner.textContent = `FreeCAD detected (${state.fcCmd}) — ready to build native .FCStd`;
    } else {
      fcBanner.className = "status-banner warn";
      fcBanner.textContent = "FreeCAD (freecadcmd) not detected — export AP214 .step instead";
    }

    renderAdaptiveCadControl();
    updateStatusBar();
    if (document.getElementById("cad-hub-dialog")?.open) {
      renderCadHub();
    }
  };

  applyCadDetection(defs);
  populateSelects();
  writeFormFromState();
  renderStockTables();
  renderRecentDrawer();
  renderSavedDesigns();
  wireDesktopPresence();
  window.addEventListener("pywebviewready", wireDesktopPresence);

  refreshSavedDesignsUi = renderSavedDesigns;

  const designFormEl = document.getElementById("design-form");
  const handleFormChange = (e) => {
    if (e.target && e.target.closest("#saved-designs-card")) return;
    scheduleDesign();
  };
  designFormEl.addEventListener("input", handleFormChange);
  designFormEl.addEventListener("change", handleFormChange);
  const t10Banner = document.getElementById("t10-banner");
  t10Banner.addEventListener("toggle", () => {
    if ((state.design?.t10_level || "ok") !== "error") {
      state.bannerUserOpen = t10Banner.open;
    }
    const countEl = document.getElementById("t10-count");
    if (countEl && !countEl.hidden) {
      countEl.textContent = countEl.textContent.replace(/[▾▴]$/, t10Banner.open ? "▴" : "▾");
    }
  });

  function renderSavedDesigns() {
    const grid = document.getElementById("saved-designs-grid");
    const filterInp = document.getElementById("saved-designs-filter");
    if (!grid) return;

    const all = state.savedDesigns || [];
    if (filterInp) {
      filterInp.hidden = all.length <= 6;
      if (all.length <= 6) filterInp.value = "";
    }
    const q = (filterInp ? filterInp.value : "").trim().toLowerCase();
    const shown = q
      ? all.filter((it) => `${it.name} ${it.dims} ${it.summary}`.toLowerCase().includes(q))
      : all;

    if (!all.length) {
      grid.innerHTML = '<div class="saved-designs-empty">No saved designs yet — configure a crate below and click <strong>+ Save Current</strong>.</div>';
      return;
    }
    if (!shown.length) {
      grid.innerHTML = '<div class="saved-designs-empty">No saved designs match filter.</div>';
      return;
    }

    grid.innerHTML = shown.map((it) => {
      const isAct = it.id === state.activeSavedDesignId;
      return `<div class="saved-design-tile${isAct ? " active" : ""}">` +
        `<button type="button" class="chip-btn saved-design-btn" data-saved-id="${esc(it.id)}" title="${esc(it.name)} — ${esc(it.dims)} (${esc(it.summary)})">` +
        `<span class="sd-name">${esc(it.name)}</span>` +
        `<span class="sd-meta">${esc(it.dims)} · ${esc(it.summary)}</span>` +
        `</button>` +
        `<button type="button" class="sd-del" data-del-saved="${esc(it.id)}" aria-label="Remove ${esc(it.name)}" title="Remove ${esc(it.name)}">&times;</button>` +
        `</div>`;
    }).join("");

    grid.querySelectorAll("[data-saved-id]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const picked = (state.savedDesigns || []).find((it) => it.id === btn.dataset.savedId);
        if (!picked) return;
        const keepMeta = {
          job_no: state.job.job_no || "",
          customer: state.job.customer || "",
          date: state.job.date || "",
          designed_by: state.job.designed_by || "",
        };
        state.job = { ...state.defaultJob, ...keepMeta, ...(picked.job || {}) };
        state.activeSavedDesignId = picked.id;
        populateSelects();
        writeFormFromState();
        renderSavedDesigns();
        setDirty(true);
        runDesign();
        showToast(`Loaded "${picked.name}"`, "", 2500);
      });
    });

    grid.querySelectorAll("[data-del-saved]").forEach((btn) => {
      btn.addEventListener("click", async (e) => {
        e.stopPropagation();
        const id = btn.dataset.delSaved;
        const target = (state.savedDesigns || []).find((it) => it.id === id);
        const r = await fetch(`/api/saved-designs/${encodeURIComponent(id)}`, { method: "DELETE" });
        if (!r.ok) return showToast("Failed to remove saved design", "", 3000);
        const data = await r.json();
        state.savedDesigns = data.designs || [];
        if (state.activeSavedDesignId === id) state.activeSavedDesignId = "";
        renderSavedDesigns();
        showToast(`Removed "${target?.name || "design"}"`, "", 2400);
      });
    });
  }

  const saveBar = document.getElementById("save-design-bar");
  const saveNameInp = document.getElementById("save-design-name");
  const saveFilterInp = document.getElementById("saved-designs-filter");
  if (saveFilterInp) saveFilterInp.addEventListener("input", renderSavedDesigns);

  function closeSaveDesignBar() {
    if (saveBar) saveBar.hidden = true;
    if (saveNameInp) saveNameInp.value = "";
  }

  async function confirmSaveDesign() {
    readFormToState();
    const rawName = (saveNameInp?.value || "").trim();
    if (!rawName) {
      showToast("Enter a name for this crate design", "", 2800);
      saveNameInp?.focus();
      return;
    }
    const r = await fetch("/api/saved-designs", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name: rawName, job: state.job }),
    });
    const data = await r.json().catch(() => ({}));
    if (!r.ok) {
      showToast(formatApiError(data, "Failed to save design"), "", 3500);
      return;
    }
    state.savedDesigns = data.designs || [];
    state.activeSavedDesignId = data.design?.id || "";
    closeSaveDesignBar();
    renderSavedDesigns();
    showToast(`Saved "${data.design?.name || rawName}"`, "", 2600);
  }

  document.getElementById("btn-save-design-toggle").addEventListener("click", () => {
    if (!saveBar) return;
    if (!saveBar.hidden) {
      closeSaveDesignBar();
      return;
    }
    readFormToState();
    const l = fmtNum(state.job.product_length_in || 0);
    const w = fmtNum(state.job.product_width_in || 0);
    const h = fmtNum(state.job.product_height_in || 0);
    const dimDef = Number(state.job.product_height_in || 0) <= 0 ? `Pallet ${l}x${w}` : `Crate ${l}x${w}x${h}`;
    saveNameInp.value = (state.job.product || state.job.job_no || dimDef).trim();
    saveBar.hidden = false;
    saveNameInp.focus();
    saveNameInp.select();
  });
  document.getElementById("btn-save-design-confirm").addEventListener("click", confirmSaveDesign);
  document.getElementById("btn-save-design-cancel").addEventListener("click", closeSaveDesignBar);
  saveNameInp.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      confirmSaveDesign();
    } else if (e.key === "Escape") {
      e.preventDefault();
      closeSaveDesignBar();
    }
  });

  // 3D Controls & Layers
  const viewBtns = [...document.querySelectorAll("[data-view]")];
  viewBtns.forEach((btn) => {
    btn.addEventListener("click", () => {
      state.activeView = btn.dataset.view || "iso";
      viewer.setView(state.activeView);
      viewBtns.forEach((b) => {
        const active = b === btn;
        b.classList.toggle("active-toggle", active);
        b.setAttribute("aria-pressed", String(active));
      });
    });
  });
  document.getElementById("btn-view-fit").addEventListener("click", () => {
    viewer.setView(state.activeView || "iso");
  });
  const explodeSlider = document.getElementById("explode-slider");
  const explodeVal = document.getElementById("explode-val");
  explodeSlider.addEventListener("input", (e) => {
    const v = Number(e.target.value || 0);
    viewer.setExplode(v);
    explodeVal.textContent = `${Math.round(v * 100)}%`;
  });
  explodeVal.addEventListener("click", () => {
    explodeSlider.value = "0";
    viewer.setExplode(0);
    explodeVal.textContent = "0%";
  });

  const panelsBtn = document.getElementById("btn-panels-mode");
  const frameOnlyBtn = document.getElementById("btn-frame-only");
  const syncPanelsUI = (mode) => {
    panelsBtn.textContent = `Panels: ${mode[0].toUpperCase()}${mode.slice(1)}`;
    const isFrameOnly = mode === "hidden";
    frameOnlyBtn.classList.toggle("active-toggle", isFrameOnly);
    frameOnlyBtn.setAttribute("aria-pressed", String(isFrameOnly));
  };
  panelsBtn.addEventListener("click", () => {
    syncPanelsUI(viewer.cyclePanelsMode());
  });
  frameOnlyBtn.addEventListener("click", () => {
    const next = viewer.panelsMode === "hidden" ? "translucent" : "hidden";
    syncPanelsUI(viewer.setPanelsMode(next));
  });

  document.getElementById("btn-wireframe").addEventListener("click", (e) => {
    const btn = e.currentTarget;
    const on = viewer.toggleWireframe();
    btn.classList.toggle("active-toggle", on);
    btn.setAttribute("aria-pressed", String(on));
  });
  document.getElementById("btn-dims-toggle").addEventListener("click", (e) => {
    const btn = e.currentTarget;
    const on = viewer.toggleDims();
    btn.setAttribute("aria-pressed", String(on));
    btn.classList.toggle("active-toggle", on);
  });
  document.querySelectorAll(".layer-pill").forEach((pill) => {
    pill.addEventListener("click", () => {
      const k = pill.dataset.layer;
      const next = !viewer.visibleLayers[k];
      viewer.setLayerVisible(k, next);
      if (next && (k === "wall_panels" || k === "lid") && viewer.panelsMode === "hidden") {
        syncPanelsUI(viewer.setPanelsMode("translucent"));
      }
      pill.classList.toggle("active", next);
      pill.setAttribute("aria-pressed", String(next));
    });
  });
  document.getElementById("btn-layers-all").addEventListener("click", () => {
    viewer.showAllLayers();
    if (viewer.panelsMode === "hidden") {
      syncPanelsUI(viewer.setPanelsMode("translucent"));
    }
    syncLayerPills();
  });
  document.getElementById("btn-unhide-parts").addEventListener("click", () => {
    viewer.unhideAll();
    if (viewer.panelsMode === "hidden") {
      syncPanelsUI(viewer.setPanelsMode("translucent"));
    }
    syncLayerPills();
    syncUnhideButton();
  });
  document.getElementById("btn-clear-selection").addEventListener("click", () => viewer.selectBody(null));
  document.getElementById("btn-reset-auto-opts").addEventListener("click", () => {
    const form = document.getElementById("design-form");
    form.querySelectorAll("select[data-opt]").forEach((sel) => {
      const defVal = String(state.defaultJob?.[sel.name] ?? "");
      sel.value = defVal;
      state.job[sel.name] = defVal;
    });
    syncStringerOrientState();
    updateAutoOptsIndicator();
    setDirty(true);
    runDesign();
    showToast("Reset construction options to Auto", "", 2200);
  });

  // BOM Search & Copy
  document.getElementById("bom-filter").addEventListener("input", applyBomFilter);
  document.getElementById("btn-copy-bom").addEventListener("click", async () => {
    const d = state.design;
    if (!d) return;
    const tsvCell = (v) => String(v ?? "").replace(/[\t\r\n]+/g, " ").trim();
    const isFiltered = Boolean((document.getElementById("bom-filter")?.value || "").trim());
    const lines = ["Section\tDescription\tProfile/Mat\tSize/Cut\tQty\tNotes"];
    const lumRows = d.lumber_bom || [];
    const panRows = d.panel_bom || [];
    const hwRows = d.hardware_bom || [];

    document.querySelectorAll("#tbl-lumber-bom tbody tr.bom-data-row").forEach((tr) => {
      if (tr.hidden) return;
      const ln = lumRows[Number(tr.dataset.bomIdx)];
      if (!ln) return;
      lines.push(
        `Lumber\t${tsvCell(ln.desc)}\t${tsvCell(ln.profile)}\t${fmtNum(ln.cut_in, 4)}\t${ln.qty}\t${tsvCell(ln.note)}`,
      );
    });
    document.querySelectorAll("#tbl-panel-bom tbody tr.bom-data-row").forEach((tr) => {
      if (tr.hidden) return;
      const pn = panRows[Number(tr.dataset.bomIdx)];
      if (!pn) return;
      lines.push(
        `Panel\t${tsvCell(pn.desc)}\t${tsvCell(pn.material)}\t${fmtNum(pn.w_in, 4)}x${fmtNum(pn.h_in, 4)}\t${pn.qty}\t${tsvCell(pn.note)}`,
      );
    });
    document.querySelectorAll("#tbl-hw-bom tbody tr.bom-data-row").forEach((tr) => {
      if (tr.hidden) return;
      const hw = hwRows[Number(tr.dataset.bomIdx)];
      if (!hw) return;
      const qtyTxt = hw.qty == null ? "TBD" : String(hw.qty);
      lines.push(
        `Hardware\t${tsvCell(hw.item)}\t-\t-\t${qtyTxt}\t${tsvCell(hw.note)}`,
      );
    });

    const copiedCount = lines.length - 1;
    if (copiedCount === 0) {
      showToast("No visible BOM rows to copy", "", 2400);
      return;
    }
    try {
      await navigator.clipboard.writeText(lines.join("\n"));
      const label = isFiltered ? " filtered" : "";
      showToast(`Copied ${copiedCount}${label} BOM line${copiedCount === 1 ? "" : "s"} (TSV) to clipboard`, "", 2800);
    } catch {
      showToast("Clipboard unavailable in this browser context", "", 3000);
    }
  });

  // Cut Plan Grouping & Copy Cut List
  document.getElementById("cuts-group-boards")?.addEventListener("change", () => {
    const d = state.design;
    if (!d) return;
    const isErr = d.t10_level === "error" || Boolean(d.failed);
    const k = Math.max(0, Number(d.job?.kerf_in ?? state.job.kerf_in ?? 0.125));
    const grp = Boolean(document.getElementById("cuts-group-boards")?.checked ?? true);
    renderLumberDiagrams(document.getElementById("lumber-diagrams"), d.lumber_nest, k, {
      failed: isErr,
      groupIdentical: grp,
    });
  });

  document.getElementById("btn-copy-cuts")?.addEventListener("click", async () => {
    const d = state.design;
    if (!d) return;
    const tsvCell = (v) => String(v ?? "").replace(/[\t\r\n]+/g, " ").trim();
    const grouped = Boolean(document.getElementById("cuts-group-boards")?.checked ?? true);
    const lines = ["Section\tProfile/Material\tBoard/Sheet #\tQty\tStock Size\tCuts / Piece (Coord)\tUsed\tRemnant\tNotes"];

    for (const [prof, res] of Object.entries(d.lumber_nest || {})) {
      const boards = res.boards || [];
      if (grouped) {
        for (const row of groupLumberBoards(boards)) {
          const b = row.brd;
          const ref = row.count > 1 ? `#${row.startIdx}-#${row.endIdx}` : `#${row.startIdx}`;
          const cutsTxt = (b.cuts || []).map((c) => fmtNum(c, 4)).join(", ");
          lines.push(
            `Lumber\t${tsvCell(prof)}\t${ref}\t${row.count}\t${fmtNum(b.stock_len_in, 4)} in\t${tsvCell(cutsTxt)}\t${fmtNum(b.used_in, 4)}\t${fmtNum(b.remnant_in, 4)}\t${tsvCell(res.method || "")}`,
          );
        }
      } else {
        boards.forEach((b, idx) => {
          const cutsTxt = (b.cuts || []).map((c) => fmtNum(c, 4)).join(", ");
          lines.push(
            `Lumber\t${tsvCell(prof)}\t#${idx + 1}\t1\t${fmtNum(b.stock_len_in, 4)} in\t${tsvCell(cutsTxt)}\t${fmtNum(b.used_in, 4)}\t${fmtNum(b.remnant_in, 4)}\t${tsvCell(res.method || "")}`,
          );
        });
      }
      for (const exc of res.exceeds_cuts || []) {
        lines.push(
          `Lumber (Unplaced)\t${tsvCell(prof)}\t-\t${exc[2]}\tExceeds active stock\t${tsvCell(exc[0])} (${fmtNum(exc[1], 4)} in)\t-\t-\tExceeds longest active board`,
        );
      }
    }

    for (const [mat, res] of Object.entries(d.panel_nest || {})) {
      for (const sh of res.sheets || []) {
        const note = res.lock_relaxed ? `${res.method || "shelf"} (strong-axis relaxed)` : (res.method || "");
        (sh.cuts || []).forEach((cut, idx) => {
          lines.push(
            `Sheet Cut\t${tsvCell(mat)}\tSheet #${sh.sheet_no}\t1\t${fmtNum(sh.sheet_w_in, 4)}x${fmtNum(sh.sheet_h_in, 4)} in\t#${idx + 1} ${tsvCell(cut.desc)}: ${fmtNum(cut.w_in, 4)}x${fmtNum(cut.h_in, 4)} @ (${fmtNum(cut.x_in, 4)}, ${fmtNum(cut.y_in, 4)})\t${fmtNum(sh.used_area_in2, 1)} in2\t${fmtNum(sh.remnant_in2, 1)} in2\t${tsvCell(note)}`,
          );
        });
      }
      for (const unp of res.unplaced_cuts || []) {
        lines.push(
          `Sheet (Unplaced)\t${tsvCell(mat)}\t-\t${unp[3]}\tNo fitting active sheet\t${tsvCell(unp[0])} (${fmtNum(unp[1], 4)}x${fmtNum(unp[2], 4)} in)\t-\t-\tExceeds active sheet sizes`,
        );
      }
    }

    if (lines.length <= 1) {
      showToast("No cut plan rows to copy", "", 2400);
      return;
    }
    try {
      await navigator.clipboard.writeText(lines.join("\n"));
      showToast(`Copied ${lines.length - 1} cut plan row${lines.length - 1 === 1 ? "" : "s"} (TSV) to clipboard`, "", 2800);
    } catch {
      showToast("Clipboard unavailable in this browser context", "", 3000);
    }
  });

  // File Command Bar
  document.getElementById("btn-new-job").addEventListener("click", () => {
    state.job = { ...state.defaultJob };
    state.currentJobFile = "";
    state.currentJobPath = "";
    state.activeSavedDesignId = "";
    refreshSavedDesignsUi();
    populateSelects();
    writeFormFromState();
    setDirty(false);
    runDesign();
    showToast("Started new crate job");
  });
  document.getElementById("btn-open-job").addEventListener("click", handleOpenJob);
  document.getElementById("btn-save-active").addEventListener("click", () => handleSaveJob(false));
  document.getElementById("btn-save-as").addEventListener("click", () => handleSaveJob(true));
  const closeRecentDrawer = () => {
    const drawer = document.getElementById("recent-drawer");
    const toggleBtn = document.getElementById("btn-toggle-recent");
    if (drawer) drawer.hidden = true;
    if (toggleBtn) toggleBtn.setAttribute("aria-expanded", "false");
  };
  document.getElementById("btn-toggle-recent").addEventListener("click", (e) => {
    const drawer = document.getElementById("recent-drawer");
    drawer.hidden = !drawer.hidden;
    e.currentTarget.setAttribute("aria-expanded", String(!drawer.hidden));
  });
  document.getElementById("btn-close-recent")?.addEventListener("click", closeRecentDrawer);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !document.querySelector("dialog[open]")) {
      const drawer = document.getElementById("recent-drawer");
      if (drawer && !drawer.hidden) closeRecentDrawer();
    }
  });
  document.getElementById("btn-choose-ws").addEventListener("click", async () => {
    const api = desktopApi();
    if (!api) return;
    const picked = await api.choose_workspace_folder();
    if (picked) {
      const wr = await fetch("/api/workspace", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ workspace_dir: picked.workspace_dir }),
      });
      if (wr.ok) {
        const wsData = await wr.json();
        state.workspaceDir = wsData.workspace_dir;
        state.catalog = wsData.catalog;
        state.branding = { ...state.branding, ...(wsData.branding || {}) };
        state.preferences = { ...state.preferences, ...(wsData.preferences || {}) };
        state.savedDesigns = Array.isArray(wsData.saved_designs) ? wsData.saved_designs : [];
        state.activeSavedDesignId = "";
        renderStockTables();
        setStockDirty(false);
        renderSavedDesigns();
        populateSelects();
        writeFormFromState();
        renderAdaptiveCadControl();
        await runDesign();
      } else {
        state.workspaceDir = picked.workspace_dir;
      }
      renderRecentDrawer();
      showToast(`Workspace set to ${picked.workspace_dir}`);
    }
  });

  // Exports & Print
  document.querySelectorAll("[data-export]").forEach((btn) => {
    btn.addEventListener("click", () => handleExport(btn.dataset.export));
  });
  document.getElementById("btn-print-traveler").addEventListener("click", printShopTraveler);
  document.getElementById("btn-print-traveler-tab")?.addEventListener("click", printShopTraveler);
  window.addEventListener("beforeprint", () => {
    if (state.design) {
      readBrandingForm();
      renderTraveler(state.design);
    }
  });

  document.getElementById("save-job-filename")?.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      document.getElementById("btn-save-job")?.click();
    }
  });
  // Jobs modal save
  document.getElementById("btn-save-job").addEventListener("click", async () => {
    readFormToState();
    const fname = document.getElementById("save-job-filename").value.trim() || state.job.job_no || "crate_job";
    const r = await fetch("/api/jobs", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ filename: fname, job: state.job, config: state.config, catalog: state.catalog }),
    });
    if (r.ok) {
      const saved = await r.json();
      state.currentJobFile = saved.filename;
      if (saved.recent_jobs) {
        state.preferences.recent_jobs = saved.recent_jobs;
        renderRecentDrawer();
      }
      setDirty(false);
      showToast(`Saved ${saved.filename}`, saved.path);
      await refreshJobsDialog();
    }
  });

  // SolidWorks modal actions
  document.getElementById("btn-browse-sw-out").addEventListener("click", async () => {
    const api = desktopApi();
    if (!api || typeof api.pick_solidworks_output !== "function") {
      showToast("Enter output file path directly in browser mode");
      return;
    }
    readFormToState();
    const suggested = state.job.job_no || state.job.product || "crate_design";
    const picked = await api.pick_solidworks_output(suggested);
    if (picked && picked.path) {
      document.getElementById("sw-output-path").value = picked.path;
    }
  });
  document.getElementById("btn-browse-template").addEventListener("click", async () => {
    const api = desktopApi();
    if (!api) return showToast("Enter template path directly in browser mode");
    const remember = document.getElementById("sw-remember-template").checked;
    const picked = await api.pick_drawing_template(remember);
    if (picked) {
      document.getElementById("sw-drawing-template").value = picked.path;
      if (remember) state.preferences.drawing_template = picked.path;
    }
  });
  document.getElementById("btn-clear-template").addEventListener("click", async () => {
    document.getElementById("sw-drawing-template").value = "";
    state.preferences.drawing_template = "";
    await fetch("/api/preferences", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ drawing_template: "" }),
    });
  });
  document.getElementById("btn-run-sw-build").addEventListener("click", async () => {
    readFormToState();
    const outPath = document.getElementById("sw-output-path").value.trim();
    const tplPath = document.getElementById("sw-drawing-template").value.trim();
    const visible = document.getElementById("sw-visible-check").checked;
    const remember = document.getElementById("sw-remember-template").checked;

    const runBtn = document.getElementById("btn-run-sw-build");
    const resBox = document.getElementById("sw-build-result");
    const revBtn = document.getElementById("btn-sw-reveal");
    const origLabel = runBtn.textContent;
    runBtn.disabled = true;
    runBtn.textContent = "Building…";
    resBox.hidden = false;
    resBox.textContent = "Building SolidWorks part...";
    revBtn.hidden = true;

    try {
      if (remember) {
        state.preferences.drawing_template = tplPath;
        state.preferences.sw_visible = visible;
        await fetch("/api/preferences", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ drawing_template: tplPath, sw_visible: visible }),
        });
      }
      const r = await fetch("/api/export/solidworks", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          job: state.job,
          config: state.config,
          catalog: state.catalog,
          output_path: outPath || undefined,
          drawing_template: tplPath || undefined,
          visible,
        }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) {
        resBox.textContent = formatApiError(data, "SolidWorks build failed.");
        return;
      }
      const details = [
        `Built ${data.built_count} bodies`,
        `Extrude fallback: ${data.extrude_fallback_count || 0}`,
        `Notches OK: ${data.notch_ok_count || 0}`,
      ];
      if (data.failed_count) details.push(`Failed bodies: ${data.failed_count}`);
      if (data.notch_fail_count) details.push(`Notch fails: ${data.notch_fail_count}`);
      resBox.innerHTML =
        `<strong>${esc(data.status)}</strong> · ${details.join(" · ")}` +
        `<br>Part: <code>${esc(data.part_path)}</code>` +
        (data.drawing_path ? `<br>Drawing: <code>${esc(data.drawing_path)}</code>` : "") +
        (data.warnings && data.warnings.length ? `<br>Warnings: ${esc(data.warnings.join("; "))}` : "") +
        (data.errors && data.errors.length ? `<br>Errors: ${esc(data.errors.join("; "))}` : "");
      state.lastRevealPath = data.part_path;
      if (desktopApi() && data.part_path) revBtn.hidden = false;
    } catch (err) {
      resBox.textContent = `SolidWorks build error: ${err?.message || err}`;
    } finally {
      runBtn.disabled = false;
      runBtn.textContent = origLabel;
    }
  });
  document.getElementById("btn-sw-reveal").addEventListener("click", () => {
    if (desktopApi() && state.lastRevealPath) desktopApi().reveal_in_explorer(state.lastRevealPath);
  });

  // FreeCAD modal actions
  document.getElementById("btn-browse-fc-out").addEventListener("click", async () => {
    const api = desktopApi();
    if (!api || typeof api.pick_freecad_output !== "function") {
      showToast("Enter output file path directly in browser mode");
      return;
    }
    readFormToState();
    const suggested = state.job.job_no || state.job.product || "crate_design";
    const picked = await api.pick_freecad_output(suggested);
    if (picked && picked.path) {
      document.getElementById("fc-output-path").value = picked.path;
    }
  });
  document.getElementById("btn-run-fc-build").addEventListener("click", async () => {
    readFormToState();
    const outPath = document.getElementById("fc-output-path").value.trim();
    const createGroups = document.getElementById("fc-groups-check").checked;
    const includeBom = document.getElementById("fc-bom-check").checked;
    const includeDrawing = document.getElementById("fc-drawing-check").checked;
    const openGui = document.getElementById("fc-open-gui-check").checked;

    const runBtn = document.getElementById("btn-run-fc-build");
    const resBox = document.getElementById("fc-build-result");
    const revBtn = document.getElementById("btn-fc-reveal");
    const openBtn = document.getElementById("btn-fc-open-gui");
    const origLabel = runBtn.textContent;
    runBtn.disabled = true;
    runBtn.textContent = "Building…";
    resBox.hidden = false;
    resBox.textContent = "Building FreeCAD (.FCStd) assembly...";
    revBtn.hidden = true;
    openBtn.hidden = true;

    try {
      const r = await fetch("/api/export/freecad", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          job: state.job,
          config: state.config,
          catalog: state.catalog,
          output_path: outPath || undefined,
          create_groups: createGroups,
          include_bom_sheet: includeBom,
          include_drawing: includeDrawing,
          open_in_gui: openGui,
        }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) {
        resBox.textContent = formatApiError(data, "FreeCAD build failed.");
        return;
      }
      resBox.innerHTML =
        `<strong>${esc(data.status)}</strong> · FreeCAD ${esc(data.freecad_version)} · Built ${data.built_count} solids` +
        ` (BOM sheet: ${data.bom_sheet_created ? "Yes" : "No"}, Drawing: ${data.drawing_created ? "Yes" : "No"})` +
        `<br>File: <code>${esc(data.fcstd_path)}</code>` +
        (openGui ? `<br>Launching FreeCAD ${esc(data.freecad_version || "")} GUI…` : "") +
        (data.warnings && data.warnings.length ? `<br>Notes: ${esc(data.warnings.join("; "))}` : "");
      state.lastFcPath = data.fcstd_path;
      if (data.fcstd_path) {
        openBtn.hidden = false;
        if (desktopApi()) revBtn.hidden = false;
      }
    } catch (err) {
      resBox.textContent = `FreeCAD build error: ${err?.message || err}`;
    } finally {
      runBtn.disabled = false;
      runBtn.textContent = origLabel;
    }
  });
  document.getElementById("btn-fc-reveal").addEventListener("click", () => {
    if (desktopApi() && state.lastFcPath) desktopApi().reveal_in_explorer(state.lastFcPath);
  });
  document.getElementById("btn-fc-open-gui").addEventListener("click", async () => {
    if (!state.lastFcPath) return;
    const api = desktopApi();
    try {
      if (api && typeof api.open_in_freecad === "function") {
        const ok = await api.open_in_freecad(state.lastFcPath);
        showToast(ok ? "Launching FreeCAD…" : "FreeCAD GUI executable not found", "", 3500);
        return;
      }
      const r = await fetch("/api/freecad/open", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ path: state.lastFcPath }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) {
        showToast(formatApiError(data, "Failed to launch FreeCAD"), "", 4000);
        return;
      }
      showToast("Launching FreeCAD…", "", 3500);
    } catch (err) {
      showToast(`Failed to launch FreeCAD: ${err?.message || err}`, "", 4000);
    }
  });

  // Multi-CAD Auto-Build Hub
  function selectCadBackend(backendId) {
    const backends = state.cadBackends || [];
    const chosen = backends.find((b) => b.id === backendId) || backends[0];
    if (!chosen) return;
    state.selectedCadId = chosen.id;

    document.querySelectorAll(".cad-backend-card").forEach((el) => {
      const isActive = el.dataset.backendId === chosen.id;
      el.classList.toggle("active", isActive);
      el.setAttribute("aria-selected", String(isActive));
    });

    document.getElementById("cad-sel-name").textContent = chosen.name;
    document.getElementById("cad-sel-mode").textContent = `${chosen.mode} · ${chosen.file_ext}`;
    const badge = document.getElementById("cad-sel-badge");
    badge.className = chosen.available ? "cad-badge-ok" : "cad-badge-off";
    badge.textContent = chosen.available ? "Ready" : "Not Detected";
    document.getElementById("cad-sel-notes").textContent = chosen.notes || "";

    const caps = chosen.capabilities || {};
    const capLabels = [];
    if (caps.folders) capLabels.push("Grouped Layers/Folders");
    if (caps.colors) capLabels.push("Wood RGB Colors");
    if (caps.panel_transparency) capLabels.push("45% Translucent Panels");
    if (caps.drawing) capLabels.push("2D Drawing Sheet");
    if (caps.bom_sheet) capLabels.push("Embedded BOM Table");
    if (caps.headless) capLabels.push("Headless Safe");
    document.getElementById("cad-sel-caps").innerHTML = capLabels
      .map((lbl) => `<span class="cad-cap-pill">${esc(lbl)}</span>`)
      .join("");

    const outInp = document.getElementById("cad-hub-output");
    const invMode = document.getElementById("cad-opt-mode").value;
    const effExt =
      chosen.id === "inventor" && invMode === "assembly"
        ? ".iam"
        : chosen.file_ext;
    const stem = state.job.job_no || "crate_design";
    outInp.placeholder =
      chosen.id === "dxf_3d"
        ? `Exports/${stem}_3d.dxf`
        : `Exports/${stem}${effExt}`;
    outInp.value = "";

    const showUnits = ["autocad", "rhino_3dm", "step_assembly", "dxf_3d"].includes(chosen.id);
    const unitsRow = document.getElementById("cad-opt-units-row");
    unitsRow.hidden = !showUnits && chosen.id !== "inventor";
    document.getElementById("cad-opt-units").parentElement.hidden = !showUnits;
    document.getElementById("cad-opt-units").value = chosen.id === "step_assembly" ? "mm" : "in";
    document.getElementById("cad-opt-mode-wrap").hidden = chosen.id !== "inventor";
    document.getElementById("cad-opt-open-wrap").hidden = !["freecad", "rhino_3dm"].includes(chosen.id);
    document.getElementById("cad-opt-visible-wrap").hidden = !["solidworks", "inventor", "solidedge", "autocad"].includes(chosen.id);

    const runBtn = document.getElementById("btn-run-cad-hub");
    runBtn.disabled = !chosen.available;
    runBtn.textContent = `Build ${effExt.toUpperCase()}`;
    document.getElementById("cad-hub-result").hidden = true;
    document.getElementById("btn-cad-reveal").hidden = true;
    document.getElementById("btn-cad-open").hidden = true;
  }

  function renderCadHub() {
    const backends = state.cadBackends || [];
    const readyCount = backends.filter((b) => b.available).length;
    const nativeCount = backends.filter((b) => b.available && b.capabilities?.native_live).length;
    const sumEl = document.getElementById("cad-hub-summary");
    sumEl.className = readyCount ? "status-banner ok" : "status-banner warn";
    sumEl.textContent = `${readyCount} of ${backends.length} CAD targets ready (${nativeCount} live desktop CAD app${nativeCount === 1 ? "" : "s"} detected on this PC)`;

    const listEl = document.getElementById("cad-hub-list");
    listEl.innerHTML = backends.map((b) => `
      <button type="button" class="cad-backend-card ${b.id === state.selectedCadId ? "active" : ""}" role="option" aria-selected="${b.id === state.selectedCadId}" data-backend-id="${esc(b.id)}">
        <div class="cad-card-top">
          <span>${esc(b.name)}</span>
          <span class="${b.available ? "cad-badge-ok" : "cad-badge-off"}">${b.available ? "Ready" : "Off"}</span>
        </div>
        <div class="cad-card-sub">
          <span>${esc(b.file_ext)}</span>
          <span>${esc(b.mode)}</span>
        </div>
      </button>
    `).join("");

    listEl.querySelectorAll(".cad-backend-card").forEach((btn) => {
      btn.addEventListener("click", () => selectCadBackend(btn.dataset.backendId));
    });
    selectCadBackend(state.selectedCadId || (backends[0] && backends[0].id));
  }

  function openCadDialog(backendId) {
    if (backendId === "solidworks") {
      document.getElementById("sw-dialog").showModal();
      return;
    }
    if (backendId === "freecad") {
      document.getElementById("fc-dialog").showModal();
      return;
    }
    if (backendId) state.selectedCadId = backendId;
    renderCadHub();
    document.getElementById("cad-hub-dialog").showModal();
  }

  function renderAdaptiveCadControl() {
    const backends = state.cadBackends || [];
    const nativeDetected = backends.filter((b) => b.available && b.capabilities?.native_live);
    const readyCount = backends.filter((b) => b.available).length;
    const splitGroup = document.getElementById("cad-split-group");
    const mainBtn = document.getElementById("btn-cad-primary");
    const caretBtn = document.getElementById("btn-cad-menu");
    const menuEl = document.getElementById("menu-cad-picker");
    const sumEl = document.getElementById("settings-cad-summary");

    if (sumEl) {
      if (nativeDetected.length) {
        const names = nativeDetected.map((b) => CAD_SHORT_NAMES[b.id] || b.name).join(", ");
        sumEl.textContent = `Detected on this PC: ${names} · ${readyCount} of ${backends.length} targets ready`;
      } else {
        sumEl.textContent = `No live CAD app detected · ${readyCount} universal exporters ready`;
      }
    }

    if (!mainBtn || !caretBtn || !splitGroup || !menuEl) return;

    if (nativeDetected.length === 0) {
      state.activeCadId = backends.some((b) => b.id === "step_assembly" && b.available) ? "step_assembly" : "rhino_3dm";
      mainBtn.textContent = "Export 3D CAD…";
      caretBtn.hidden = true;
      splitGroup.classList.remove("has-menu");
      menuEl.innerHTML = "";
      return;
    }

    if (nativeDetected.length === 1) {
      const only = nativeDetected[0];
      state.activeCadId = only.id;
      mainBtn.textContent = `Build in ${CAD_SHORT_NAMES[only.id] || only.name}…`;
      caretBtn.hidden = true;
      splitGroup.classList.remove("has-menu");
      menuEl.innerHTML = "";
      return;
    }

    const pref = state.preferences.preferred_cad;
    const active = nativeDetected.find((b) => b.id === pref) || nativeDetected[0];
    state.activeCadId = active.id;
    mainBtn.textContent = `Build in ${CAD_SHORT_NAMES[active.id] || active.name}…`;
    caretBtn.hidden = false;
    splitGroup.classList.add("has-menu");

    menuEl.innerHTML =
      nativeDetected.map((b) => {
        const isSel = b.id === active.id;
        return `<button type="button" class="xp-menu-item" role="menuitemradio" aria-checked="${isSel}" data-pick-cad="${esc(b.id)}">` +
          `<span><span class="cad-menu-check">${isSel ? "✓" : ""}</span><span class="cad-dot on"></span>${esc(CAD_SHORT_NAMES[b.id] || b.name)}</span>` +
          `<span class="xp-menu-hint">${esc(b.file_ext)}</span>` +
          `</button>`;
      }).join("") +
      `<hr class="xp-menu-sep">` +
      `<button type="button" class="xp-menu-item" id="btn-menu-all-cad"><span><span class="cad-menu-check"></span>All CAD &amp; Formats…</span><span class="xp-menu-hint">Settings</span></button>`;

    menuEl.querySelectorAll("[data-pick-cad]").forEach((btn) => {
      btn.addEventListener("click", async () => {
        const id = btn.dataset.pickCad;
        if (typeof menuEl.hidePopover === "function") menuEl.hidePopover();
        state.activeCadId = id;
        state.preferences.preferred_cad = id;
        renderAdaptiveCadControl();
        fetch("/api/preferences", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ preferred_cad: id }),
        }).catch(() => {});
        openCadDialog(id);
      });
    });
    const allItem = document.getElementById("btn-menu-all-cad");
    if (allItem) {
      allItem.addEventListener("click", () => {
        if (typeof menuEl.hidePopover === "function") menuEl.hidePopover();
        renderCadHub();
        document.getElementById("cad-hub-dialog").showModal();
      });
    }
  }

  document.getElementById("btn-cad-primary").addEventListener("click", () => {
    openCadDialog(state.activeCadId);
  });

  document.getElementById("btn-open-cad-hub").addEventListener("click", () => {
    const settingsDlg = document.getElementById("settings-dialog");
    if (settingsDlg && settingsDlg.open) settingsDlg.close();
    renderCadHub();
    document.getElementById("cad-hub-dialog").showModal();
  });
  document.getElementById("sb-cad-status").addEventListener("click", () => {
    renderCadHub();
    document.getElementById("cad-hub-dialog").showModal();
  });
  document.getElementById("cad-opt-mode").addEventListener("change", () => {
    if (state.selectedCadId !== "inventor") return;
    const invMode = document.getElementById("cad-opt-mode").value;
    const effExt = invMode === "assembly" ? ".iam" : ".ipt";
    const stem = state.job.job_no || "crate_design";
    document.getElementById("cad-hub-output").placeholder = `Exports/${stem}${effExt}`;
    const runBtn = document.getElementById("btn-run-cad-hub");
    runBtn.textContent = `Build ${effExt.toUpperCase()}`;
  });
  document.getElementById("btn-browse-cad-out").addEventListener("click", async () => {
    const chosen = (state.cadBackends || []).find((b) => b.id === state.selectedCadId);
    if (!chosen) return;
    const api = desktopApi();
    if (!api || typeof api.pick_cad_output !== "function") {
      showToast("Enter output file path directly in browser mode");
      return;
    }
    readFormToState();
    const suggested = state.job.job_no || state.job.product || "crate_design";
    const invMode = document.getElementById("cad-opt-mode").value;
    const effExt = chosen.id === "inventor" && invMode === "assembly" ? ".iam" : chosen.file_ext;
    const picked = await api.pick_cad_output(suggested, effExt, chosen.name);
    if (picked && picked.path) {
      document.getElementById("cad-hub-output").value = picked.path;
    }
  });
  document.getElementById("btn-run-cad-hub").addEventListener("click", async () => {
    const chosen = (state.cadBackends || []).find((b) => b.id === state.selectedCadId);
    if (!chosen || state.cadHubBuilding) return;
    readFormToState();
    const buildId = chosen.id;
    const outPath = document.getElementById("cad-hub-output").value.trim();
    const units = document.getElementById("cad-opt-units").value;
    const mode = document.getElementById("cad-opt-mode").value;
    const openGui = document.getElementById("cad-opt-open").checked;
    const visible = document.getElementById("cad-opt-visible").checked;

    const runBtn = document.getElementById("btn-run-cad-hub");
    const resBox = document.getElementById("cad-hub-result");
    const revBtn = document.getElementById("btn-cad-reveal");
    const openBtn = document.getElementById("btn-cad-open");
    state.cadHubBuilding = true;
    runBtn.disabled = true;
    runBtn.textContent = "Building…";
    resBox.hidden = false;
    resBox.textContent = `Building ${chosen.name}…`;
    revBtn.hidden = true;
    openBtn.hidden = true;

    try {
      const r = await fetch(`/api/cad/build/${encodeURIComponent(buildId)}`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          job: state.job,
          config: state.config,
          catalog: state.catalog,
          output_path: outPath || undefined,
          units,
          mode,
          open_in_gui: openGui,
          visible,
        }),
      });
      const data = await r.json().catch(() => ({}));
      if (state.selectedCadId !== buildId) {
        showToast(r.ok ? `${chosen.name} build completed` : formatApiError(data, `${chosen.name} build failed`), "", 3200);
        return;
      }
      if (!r.ok) {
        resBox.textContent = formatApiError(data, `${chosen.name} build failed.`);
        return;
      }
      state.lastCadHubPath = data.path || "";
      state.lastCadHubBackendId = buildId;
      resBox.innerHTML =
        `<strong>OK</strong> · ${esc(data.backend_name || chosen.name)}` +
        (data.cad_version ? ` (${esc(data.cad_version)})` : "") +
        ` · ${data.bodies_created || 0} bodies` +
        `<br>Output: <code>${esc(data.path)}</code>` +
        (data.drawing_path ? `<br>Drawing: <code>${esc(data.drawing_path)}</code>` : "") +
        (() => {
          const allNotes = [...(data.warnings || []), ...(data.notes || [])];
          return allNotes.length ? `<br>Notes: ${esc(allNotes.join("; "))}` : "";
        })();
      if (desktopApi() && data.path) revBtn.hidden = false;
      if (data.can_open && data.path) openBtn.hidden = false;
    } catch (err) {
      if (state.selectedCadId === buildId) {
        resBox.textContent = `CAD build error: ${err?.message || err}`;
      }
    } finally {
      state.cadHubBuilding = false;
      const cur = (state.cadBackends || []).find((b) => b.id === state.selectedCadId) || chosen;
      const curMode = document.getElementById("cad-opt-mode").value;
      const curExt = cur.id === "inventor" && curMode === "assembly" ? ".iam" : cur.file_ext;
      runBtn.disabled = !cur.available;
      runBtn.textContent = `Build ${curExt.toUpperCase()}`;
    }
  });
  document.getElementById("btn-cad-reveal").addEventListener("click", () => {
    if (desktopApi() && state.lastCadHubPath) desktopApi().reveal_in_explorer(state.lastCadHubPath);
  });
  document.getElementById("btn-cad-open").addEventListener("click", async () => {
    if (!state.lastCadHubPath || !state.lastCadHubBackendId) return;
    try {
      const r = await fetch("/api/cad/open", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ backend_id: state.lastCadHubBackendId, path: state.lastCadHubPath }),
      });
      const data = await r.json().catch(() => ({}));
      if (!r.ok) {
        showToast(formatApiError(data, "Unable to open in CAD GUI"), "", 4000);
        return;
      }
      showToast("Launched native CAD application", "", 3500);
    } catch (err) {
      showToast(`CAD launch error: ${err?.message || err}`, "", 4000);
    }
  });

  // Shop Standards Modal
  document.getElementById("settings-dialog").addEventListener("close", () => {
    const sform = document.getElementById("settings-form");
    for (const el of sform.elements) {
      if (!el.name || !(el.name in state.config)) continue;
      if (el.type === "checkbox") el.checked = Boolean(state.config[el.name]);
      else el.value = state.config[el.name] ?? "";
    }
  });
  document.getElementById("btn-cancel-settings")?.addEventListener("click", () => {
    document.getElementById("settings-dialog").close();
  });
  document.getElementById("btn-apply-settings").addEventListener("click", async () => {
    const sform = document.getElementById("settings-form");
    for (const el of sform.elements) {
      if (!el.name) continue;
      if (el.type === "checkbox") state.config[el.name] = el.checked;
      else if (el.type === "number") state.config[el.name] = el.value === "" ? null : Number(el.value);
      else state.config[el.name] = el.value;
    }
    await runDesign();
    document.getElementById("settings-dialog").close();
    showToast("Shop standards applied");
  });
  document.getElementById("btn-reset-settings").addEventListener("click", async () => {
    const r = await fetch("/api/defaults");
    const defsNew = await r.json();
    state.config = defsNew.config;
    writeFormFromState();
    await runDesign();
    showToast("Reset to Rev AF shop defaults");
  });

  // Purchase Order Copy & Stock Catalog CRUD
  document.getElementById("btn-copy-purchase")?.addEventListener("click", async () => {
    const d = state.design;
    const p = d?.purchase;
    if (!p || !(p.lines || []).length) {
      showToast("No purchase order rows to copy", "", 2400);
      return;
    }
    const tsvCell = (v) => String(v ?? "").replace(/[\t\r\n]+/g, " ").trim();
    const lines = ["Kind\tItem\tSize\tQty\tUnit Cost\tExtended"];
    for (const pl of p.lines) {
      const kind = pl.kind === "sheet" ? "Sheet" : pl.kind === "lumber" ? "Lumber" : String(pl.kind || "");
      const uc = pl.is_tbd || pl.unit_cost == null ? "TBD" : `$${Number(pl.unit_cost).toFixed(2)}`;
      const ext = pl.is_tbd || pl.extended_cost == null ? "TBD" : `$${Number(pl.extended_cost).toFixed(2)}`;
      lines.push(`${tsvCell(kind)}\t${tsvCell(pl.item)}\t${tsvCell(pl.size_label)}\t${pl.qty}\t${uc}\t${ext}`);
    }
    lines.push(`Total\tLumber & Sheets (excl. hardware)\t-\t${(p.total_boards || 0) + (p.total_sheets || 0)}\t-\t$${Number(p.total_cost || 0).toFixed(2)}`);
    if (p.unplaced_note) lines.push(`Warning\t${tsvCell(p.unplaced_note)}\t-\t-\t-\t-`);
    if (p.tbd_exclusion_note) lines.push(`Note\t${tsvCell(p.tbd_exclusion_note)}\t-\t-\t-\t-`);
    try {
      await navigator.clipboard.writeText(lines.join("\n"));
      showToast(`Copied ${p.lines.length} purchase line${p.lines.length === 1 ? "" : "s"} (TSV) to clipboard`, "", 2800);
    } catch {
      showToast("Clipboard unavailable in this browser context", "", 3000);
    }
  });

  document.getElementById("stock-filter")?.addEventListener("input", applyStockFilter);

  const onStockTableEdit = () => {
    collectStockFromTables();
    setStockDirty(true);
    applyStockFilter();
    scheduleStockPreview();
  };
  document.getElementById("tbl-stock-lumber").addEventListener("input", onStockTableEdit);
  document.getElementById("tbl-stock-lumber").addEventListener("change", onStockTableEdit);
  document.getElementById("tbl-stock-sheets").addEventListener("input", onStockTableEdit);
  document.getElementById("tbl-stock-sheets").addEventListener("change", onStockTableEdit);

  document.getElementById("btn-add-lumber").addEventListener("click", () => {
    collectStockFromTables();
    const filterEl = document.getElementById("stock-filter");
    if (filterEl && filterEl.value) filterEl.value = "";
    state.catalog.lumber.push({ profile: "2x4", length_in: 96, active: true, supplier: "", notes: "", unit_cost: null, grade: "" });
    renderStockTables();
    setStockDirty(true);
    const rows = document.querySelectorAll("#tbl-stock-lumber tbody tr.stock-data-row");
    const lastRow = rows[rows.length - 1];
    if (lastRow) {
      lastRow.scrollIntoView({ block: "nearest" });
      lastRow.querySelector('input[data-field="profile"]')?.focus();
    }
  });
  document.getElementById("btn-add-sheet").addEventListener("click", () => {
    collectStockFromTables();
    const filterEl = document.getElementById("stock-filter");
    if (filterEl && filterEl.value) filterEl.value = "";
    state.catalog.sheets.push({ material: "OSB 7/16", width_in: 48, height_in: 96, active: true, supplier: "", notes: "", unit_cost: null });
    renderStockTables();
    setStockDirty(true);
    const rows = document.querySelectorAll("#tbl-stock-sheets tbody tr.stock-data-row");
    const lastRow = rows[rows.length - 1];
    if (lastRow) {
      lastRow.scrollIntoView({ block: "nearest" });
      lastRow.querySelector('input[data-field="material"]')?.focus();
    }
  });
  document.getElementById("btn-save-stock").addEventListener("click", async () => {
    collectStockFromTables();
    const check = validateStockCatalog(state.catalog);
    if (!check.ok) {
      showToast(check.error, "", 4200);
      return;
    }
    try {
      const r = await fetch("/api/stock", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(state.catalog),
      });
      if (!r.ok) {
        const err = await r.json().catch(() => ({}));
        showToast(formatApiError(err, `Failed to save stock catalog (${r.status})`), "", 4200);
        return;
      }
      state.catalog = await r.json();
      renderStockTables();
      populateSelects();
      writeFormFromState();
      setStockDirty(false);
      await runDesign();
      showToast("Stock catalog saved");
    } catch (err) {
      showToast(`Failed to save stock catalog: ${err?.message || err}`, "", 4200);
    }
  });
  document.getElementById("btn-reset-stock").addEventListener("click", async () => {
    if (!window.confirm("Reset the entire Stock Catalog to Rev AF defaults? Custom suppliers and prices will be replaced.")) {
      return;
    }
    try {
      const r = await fetch("/api/stock/reset", { method: "POST" });
      if (!r.ok) {
        const err = await r.json().catch(() => ({}));
        showToast(formatApiError(err, `Failed to reset stock catalog (${r.status})`), "", 4200);
        return;
      }
      state.catalog = await r.json();
      const filterEl = document.getElementById("stock-filter");
      if (filterEl) filterEl.value = "";
      renderStockTables();
      populateSelects();
      writeFormFromState();
      setStockDirty(false);
      await runDesign();
      showToast("Reset stock catalog to Rev AF defaults");
    } catch (err) {
      showToast(`Failed to reset stock catalog: ${err?.message || err}`, "", 4200);
    }
  });

  // Branding & ISPM-15
  const previewBranding = () => {
    readBrandingForm();
    if (state.design) renderTraveler(state.design);
  };
  document.getElementById("branding-form")?.addEventListener("input", previewBranding);
  document.getElementById("branding-form")?.addEventListener("change", previewBranding);

  document.getElementById("btn-save-branding").addEventListener("click", async () => {
    readBrandingForm();
    try {
      const r = await fetch("/api/branding", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(state.branding),
      });
      if (!r.ok) {
        const err = await r.json().catch(() => ({}));
        showToast(formatApiError(err, `Failed to save branding (${r.status})`), "", 4200);
        return;
      }
      state.branding = await r.json();
      renderTraveler(state.design);
      showToast("Traveler branding saved");
    } catch (err) {
      showToast(`Failed to save branding: ${err?.message || err}`, "", 4200);
    }
  });
  document.getElementById("btn-upload-logo").addEventListener("click", async () => {
    const api = desktopApi();
    if (api && typeof api.pick_company_logo === "function") {
      try {
        const picked = await api.pick_company_logo();
        if (picked) {
          state.branding.logo_data_url = picked.logo_data_url;
          renderTraveler(state.design);
          showToast(`Logo set (${picked.filename})`);
        }
      } catch (err) {
        showToast(String(err || "Logo upload failed"), "", 4200);
      }
      return;
    }
    document.getElementById("input-logo-file").click();
  });
  document.getElementById("input-logo-file").addEventListener("change", (e) => {
    const inp = e.target;
    const file = inp.files?.[0];
    if (!file) return;
    if (!String(file.type || "").toLowerCase().startsWith("image/")) {
      showToast("Please select a valid image file (PNG, JPG, SVG, or WebP).", "", 4000);
      inp.value = "";
      return;
    }
    if (file.size > 5 * 1024 * 1024) {
      showToast("Logo image exceeds 5 MB limit.", "", 4000);
      inp.value = "";
      return;
    }
    const prevLogo = state.branding.logo_data_url || "";
    const reader = new FileReader();
    reader.onerror = () => {
      showToast("Failed to read logo image file.", "", 4000);
      inp.value = "";
    };
    reader.onload = async () => {
      try {
        readBrandingForm();
        state.branding.logo_data_url = String(reader.result || "");
        const r = await fetch("/api/branding", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(state.branding),
        });
        if (!r.ok) {
          const err = await r.json().catch(() => ({}));
          state.branding.logo_data_url = prevLogo;
          showToast(formatApiError(err, `Logo upload failed (${r.status})`), "", 4200);
          return;
        }
        state.branding = await r.json();
        renderTraveler(state.design);
        showToast(`Logo uploaded (${file.name})`);
      } catch (err) {
        state.branding.logo_data_url = prevLogo;
        showToast(`Logo upload failed: ${err?.message || err}`, "", 4200);
      } finally {
        inp.value = "";
      }
    };
    reader.readAsDataURL(file);
  });
  document.getElementById("btn-clear-logo").addEventListener("click", async () => {
    readBrandingForm();
    const prevLogo = state.branding.logo_data_url || "";
    state.branding.logo_data_url = "";
    const inpLogo = document.getElementById("input-logo-file");
    if (inpLogo) inpLogo.value = "";
    try {
      const r = await fetch("/api/branding", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ logo_data_url: "" }),
      });
      if (!r.ok) {
        const err = await r.json().catch(() => ({}));
        state.branding.logo_data_url = prevLogo;
        showToast(formatApiError(err, `Failed to remove logo (${r.status})`), "", 4200);
        return;
      }
      state.branding = await r.json();
      renderTraveler(state.design);
      showToast("Logo removed");
    } catch (err) {
      state.branding.logo_data_url = prevLogo;
      showToast(`Failed to remove logo: ${err?.message || err}`, "", 4200);
    }
  });

  if (defs.cad_probing || !state.cadBackends.length) {
    fetch("/api/cad/backends")
      .then((r) => (r.ok ? r.json() : null))
      .then((info) => {
        if (!info) return;
        applyCadDetection({
          cad_probing: false,
          cad_backends: info.backends,
          sw_available: info.sw_available,
          fc_available: info.fc_available,
          fc_cmd: info.fc_cmd,
        });
      })
      .catch(() => {});
  }

  if (defs.initial_design) {
    state.design = defs.initial_design;
    renderDesign(state.design);
  } else {
    await runDesign();
    updateStatusBar();
  }
}

bootstrap();
