"use strict";

const state = {
  page: 1,
  pages: 1,
  total: 0,
  pageSize: 30,
  items: [],
  preview: null,
  view: "list",
  role: "",
  selecting: false,
  selected: new Set(),
  suppressClick: false,
  longPressTimer: null,
  pressX: 0,
  pressY: 0,
};

const STATUS_OPTIONS = ["囤货中", "部分已出", "已卖出"];
const FILTER_LABELS = {
  filterIp: "全部 IP",
  filterCategory: "全部分类",
  filterAttribute: "全部属性",
  filterStatus: "全部状态",
};

const $ = (sel, root = document) => root.querySelector(sel);
const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

function escapeHtml(value) {
  return String(value ?? "").replace(/[&<>"']/g, (ch) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;",
  }[ch]));
}

function money(n) {
  return "¥" + Number(n || 0).toFixed(2);
}

function statusClass(s) {
  if (s === "囤货中") return "st-keep";
  if (s === "部分已出") return "st-part";
  if (s === "已卖出") return "st-sold";
  return "";
}

function badge(s) {
  if (!s) return '<span class="badge">未设置</span>';
  return '<span class="badge ' + statusClass(s) + '">' + escapeHtml(s) + "</span>";
}

async function api(url, options = {}) {
  const res = await fetch(url, options);
  let data = null;
  try { data = await res.json(); } catch (_) { data = null; }
  if (!res.ok) throw new Error((data && data.error) || ("请求失败（" + res.status + "）"));
  return data;
}

let toastTimer = null;
function toast(message, type = "info") {
  const el = $("#toast");
  el.textContent = message;
  el.className = "toast" + (type === "error" ? " error" : "");
  el.hidden = false;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.hidden = true; }, 2800);
}

document.addEventListener("DOMContentLoaded", () => {
  bindTheme();
  bindView();
  bindSelection();
  bindTabs();
  bindFilters();
  bindPager();
  bindIpTree();
  bindBackground();
  bindNewItem();
  bindDetailModal();
  bindCustomFields();
  bindImport();
  initTagFields();
  bindKeyboard();
  bindHelp();
  bindToTop();
  bindDesktopWindow();
  $("#exportBtn").addEventListener("click", exportArchive);
  loadMeta();
  loadItems();
  loadCustomFields();
  loadBackgrounds();
  loadNodeThemes();
  loadThemeEffect();
});

/* ---------- 桌面窗口（无边框） ---------- */

let desktopBound = false;

function bindDesktopWindow() {
  if (desktopBound || !window.pywebview || !$("#winControls")) return;  desktopBound = true;
  document.documentElement.classList.add("desktop");
  $("#winControls").hidden = false;
  const api = window.pywebview.api;
  $("#winMin").addEventListener("click", () => { api.minimize().catch(() => {}); });
  $("#winMax").addEventListener("click", () => {
    api.toggle_max()
      .then((maxed) => document.documentElement.classList.toggle("win-maxed", !!maxed))
      .catch(() => {});
  });
  $("#winClose").addEventListener("click", () => { api.close().catch(() => {}); });
  bindWindowDrag();
  bindWindowResize();
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape") return;
    if ($(".modal-mask:not([hidden])")) return;
    if (state.selecting) return;
    api.toggle_fullscreen()
      .then((fs) => document.documentElement.classList.toggle("win-maxed", !!fs))
      .catch(() => {});
  }, true);
}

function windowIsMaxed() {
  return document.documentElement.classList.contains("win-maxed")
    || window.outerWidth >= screen.availWidth;
}

function bindWindowDrag() {
  const bar = $(".topbar");
  const api = window.pywebview.api;
  let drag = null;
  bar.addEventListener("mousedown", (event) => {
    if (event.button !== 0 || windowIsMaxed()) return;
    if (event.target.closest("button, a, input, select, textarea")) return;
    drag = { sx: event.screenX, sy: event.screenY, wx: window.screenX, wy: window.screenY };
    event.preventDefault();
  });
  window.addEventListener("mousemove", (event) => {
    if (!drag) return;
    api.move_to(drag.wx + event.screenX - drag.sx, drag.wy + event.screenY - drag.sy).catch(() => {});
  });
  window.addEventListener("mouseup", () => { drag = null; });
}

function bindWindowResize() {
  const api = window.pywebview.api;
  const MIN_W = 1024;
  const MIN_H = 700;
  const EDGE = 6;
  let resizing = null;

  const edgeAt = (x, y) => {
    let edge = "";
    if (y < EDGE) edge += "n";
    else if (y > window.innerHeight - EDGE) edge += "s";
    if (x < EDGE) edge += "w";
    else if (x > window.innerWidth - EDGE) edge += "e";
    return edge;
  };

  const cursorFor = (edge) => {
    if (!edge) return "";
    if (edge === "n" || edge === "s") return "ns-resize";
    if (edge === "e" || edge === "w") return "ew-resize";
    if (edge === "ne" || edge === "sw") return "nesw-resize";
    return "nwse-resize";
  };

  document.addEventListener("mousemove", (e) => {
    if (resizing || windowIsMaxed()) return;
    document.body.style.cursor = cursorFor(edgeAt(e.clientX, e.clientY));
  });

  document.addEventListener("mousedown", (e) => {
    if (e.button !== 0 || windowIsMaxed()) return;
    if (e.target && e.target.closest && e.target.closest("button, a, input, select, textarea")) return;
    const edge = edgeAt(e.clientX, e.clientY);
    if (!edge) return;
    e.preventDefault();
    e.stopPropagation();
    document.documentElement.style.setProperty("--win-cursor", cursorFor(edge));
    document.documentElement.classList.add("win-resizing");
    resizing = {
      edge,
      sx: e.screenX,
      sy: e.screenY,
      wx: window.screenX,
      wy: window.screenY,
      ww: window.outerWidth,
      wh: window.outerHeight,
    };
  }, true);

  window.addEventListener("mousemove", (e) => {
    if (!resizing) return;
    const dx = e.screenX - resizing.sx;
    const dy = e.screenY - resizing.sy;
    let nw = resizing.ww;
    let nh = resizing.wh;
    let nx = resizing.wx;
    let ny = resizing.wy;
    if (resizing.edge.indexOf("e") !== -1) nw = resizing.ww + dx;
    if (resizing.edge.indexOf("s") !== -1) nh = resizing.wh + dy;
    if (resizing.edge.indexOf("w") !== -1) {
      nw = resizing.ww - dx;
      nx = resizing.wx + dx;
    }
    if (resizing.edge.indexOf("n") !== -1) {
      nh = resizing.wh - dy;
      ny = resizing.wy + dy;
    }
    if (nw < MIN_W) {
      if (resizing.edge.indexOf("w") !== -1) nx = resizing.wx + resizing.ww - MIN_W;
      nw = MIN_W;
    }
    if (nh < MIN_H) {
      if (resizing.edge.indexOf("n") !== -1) ny = resizing.wy + resizing.wh - MIN_H;
      nh = MIN_H;
    }
    api.resize_to(nx, ny, nw, nh).catch(() => {});
  });

  window.addEventListener("mouseup", () => {
    resizing = null;
    document.body.style.cursor = "";
    document.documentElement.classList.remove("win-resizing");
    document.documentElement.style.removeProperty("--win-cursor");
  });
}

window.addEventListener("pywebviewready", bindDesktopWindow);

async function saveTemplate() {
  const bridge = window.pywebview && window.pywebview.api;
  if (!bridge || !bridge.save_template) {
    toast("请在桌面应用中使用", "error");
    return;
  }
  const btn = $("#templateBtn");
  btn.disabled = true;
  try {
    const res = await bridge.save_template();
    if (res && res.cancelled) return;
    if (res && res.error) {
      toast(res.error, "error");
      return;
    }
    toast("模板已保存：" + res.path);
  } catch (e) {
    toast("保存失败：" + e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

async function exportArchive() {
  const bridge = window.pywebview && window.pywebview.api;
  if (!bridge || !bridge.export_zip) {
    toast("请在桌面应用中使用", "error");
    return;
  }
  const btn = $("#exportBtn");
  btn.disabled = true;
  toast("正在打包导出…");
  try {
    const res = await bridge.export_zip();
    if (res && res.cancelled) {
      toast("已取消导出");
    } else if (res && res.error) {
      toast(res.error, "error");
    } else {
      toast("已导出：" + res.path);
    }
  } catch (e) {
    toast("导出失败：" + e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

/* ---------- 主题 ---------- */

const THEMES = ["light", "dark", "yellow", "pink", "blue", "green", "purple", "brown"];

let baseTheme = "yellow";
let visualTheme = "";
let themeEffect = false;
let themeFadeTimer = null;

function bindTheme() {
  const saved = localStorage.getItem("guzi-theme");
  applyTheme(THEMES.includes(saved) ? saved : "yellow", false);
  $$(".topbar .theme-dot").forEach((btn) => {
    btn.addEventListener("click", () => applyTheme(btn.dataset.theme, true, true));
  });
  syncServerTheme();
}

function applyTheme(theme, persist = true, animate = false) {
  baseTheme = theme;
  localStorage.setItem("guzi-theme", theme);
  $$(".topbar .theme-dot").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.theme === theme);
  });
  switchThemeVisual(theme, animate);
  if (persist) {
    fetch("/api/theme", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ theme }),
    }).catch(() => {});
  }
}

function switchThemeVisual(theme, animate) {
  if (theme === visualTheme) return;
  const fade = $("#themeFade");
  if (!animate || !themeEffect || !visualTheme) {
    clearTimeout(themeFadeTimer);
    fade.hidden = true;
    document.documentElement.dataset.theme = theme;
    visualTheme = theme;
    return;
  }
  const oldColor = getComputedStyle(document.body).backgroundColor;
  fade.style.transition = "none";
  fade.style.background = "linear-gradient(to bottom right, transparent 46%, " + oldColor + " 58%)";
  fade.style.backgroundRepeat = "no-repeat";
  fade.style.backgroundSize = "300% 300%";
  fade.style.backgroundPosition = "100% 100%";
  fade.hidden = false;
  void fade.offsetWidth;
  document.documentElement.dataset.theme = theme;
  visualTheme = theme;
  fade.style.transition = "background-position 1.5s ease";
  fade.style.backgroundPosition = "0% 0%";
  clearTimeout(themeFadeTimer);
  themeFadeTimer = setTimeout(() => { fade.hidden = true; }, 1600);
}

async function syncServerTheme() {
  try {
    const data = await api("/api/theme");
    if (THEMES.includes(data.theme)) {
      applyTheme(data.theme, false);
      return;
    }
    const local = localStorage.getItem("guzi-theme");
    if (THEMES.includes(local)) applyTheme(local);
  } catch (_) {}
}

async function loadThemeEffect() {
  try {
    const data = await api("/api/theme_effect");
    themeEffect = data.enabled !== false;
  } catch (_) {}
  $("#themeEffectToggle").checked = themeEffect;
}

/* ---------- 视图切换 ---------- */

function bindView() {
  state.view = localStorage.getItem("guzi-view") === "card" ? "card" : "list";
  const colsSel = $("#cardCols");
  const savedCols = localStorage.getItem("guzi-card-cols");
  if (savedCols && colsSel.querySelector('option[value="' + savedCols + '"]')) {
    colsSel.value = savedCols;
  }
  colsSel.addEventListener("change", () => {
    saveCardCols(colsSel.value);
    applyCardCols();
  });
  $$(".view-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (state.view === btn.dataset.view) return;
      if (state.selecting) exitSelection();
      state.view = btn.dataset.view;
      localStorage.setItem("guzi-view", state.view);
      applyView();
      renderItems();
    });
  });
  applyView();
  syncServerCardCols();
}

function saveCardCols(cols) {
  localStorage.setItem("guzi-card-cols", cols);
  fetch("/api/card_cols", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ cols }),
  }).catch(() => {});
}

async function syncServerCardCols() {
  try {
    const data = await api("/api/card_cols");
    const colsSel = $("#cardCols");
    if (data.cols === null) {
      saveCardCols(colsSel.value);
      return;
    }
    if (data.cols !== colsSel.value) {
      colsSel.value = data.cols;
      applyCardCols();
    }
    localStorage.setItem("guzi-card-cols", colsSel.value);
  } catch (_) {}
}

function applyView() {
  $$(".view-btn").forEach((btn) => btn.classList.toggle("active", btn.dataset.view === state.view));
  $("#listWrap").hidden = state.view !== "list";
  $("#cardGrid").hidden = state.view !== "card";
  $("#cardCols").hidden = state.view !== "card";
  applyCardCols();
}

function applyCardCols() {
  const n = Number($("#cardCols").value);
  $("#cardGrid").style.gridTemplateColumns = n > 0 ? "repeat(" + n + ", minmax(0, 1fr))" : "";
}

/* ---------- 页签 ---------- */

function bindTabs() {
  $$(".tab").forEach((btn) => {
    btn.addEventListener("click", () => switchTab(btn.dataset.tab));
  });
}

function switchTab(name) {
  if (name !== "library") exitSelection();
  $$(".tab").forEach((b) => b.classList.toggle("active", b.dataset.tab === name));
  $("#tab-library").hidden = name !== "library";
  $("#tab-import").hidden = name !== "import";
}

/* ---------- 筛选与分页 ---------- */

function bindFilters() {
  let timer = null;
  $("#searchInput").addEventListener("input", () => {
    clearTimeout(timer);
    timer = setTimeout(() => { state.page = 1; loadItems(); }, 300);
  });
  Object.keys(FILTER_LABELS).forEach((id) => {
    $("#" + id).addEventListener("change", () => {
      if (id === "filterIp") state.role = "";
      state.page = 1;
      loadItems();
      if (id === "filterIp") renderIpTree();
    });
  });
  $("#resetFilters").addEventListener("click", () => {
    $("#searchInput").value = "";
    Object.keys(FILTER_LABELS).forEach((id) => { $("#" + id).value = ""; });
    state.role = "";
    state.page = 1;
    loadItems();
    renderIpTree();
  });
}

function bindPager() {
  $("#prevPage").addEventListener("click", () => goPageRelative(-1));
  $("#nextPage").addEventListener("click", () => goPageRelative(1));
}

function goPageRelative(delta) {
  const target = state.page + delta;
  if (target < 1 || target > state.pages) return;
  state.page = target;
  loadItems();
  window.scrollTo({ top: 0, behavior: "smooth" });
}

/* ---------- 键盘滚动与翻页 ---------- */

function isEditableTarget(target) {
  if (!target) return false;
  if (target.isContentEditable) return true;
  return ["INPUT", "TEXTAREA", "SELECT"].includes(target.tagName);
}

function bindKeyboard() {
  document.addEventListener("keydown", (e) => {
    if (e.altKey || e.ctrlKey || e.metaKey || e.isComposing) return;
    if ($(".modal-mask:not([hidden])")) return;
    if (isEditableTarget(e.target)) return;
    if (e.key === "ArrowDown") {
      e.preventDefault();
      window.scrollBy(0, 120);
    } else if (e.key === "ArrowUp") {
      e.preventDefault();
      window.scrollBy(0, -120);
    } else if (e.key === "ArrowRight" || e.key === "ArrowLeft") {
      if ($("#tab-library").hidden) return;
      e.preventDefault();
      goPageRelative(e.key === "ArrowRight" ? 1 : -1);
    }
  });
}

/* ---------- 使用教程 ---------- */

function bindHelp() {
  const mask = $("#helpMask");
  const toc = $("#helpToc");
  const content = $("#helpContent");
  const sections = $$(".help-section", content);

  sections.forEach((section, index) => {
    section.id = "help-sec-" + index;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.textContent = $("h3", section).textContent;
    if (index === 0) btn.classList.add("active");
    btn.addEventListener("click", () => {
      content.scrollTo({ top: section.offsetTop, behavior: "smooth" });
      $$("button", toc).forEach((b) => b.classList.toggle("active", b === btn));
    });
    toc.appendChild(btn);
  });

  const closeHelp = () => { mask.hidden = true; };
  $("#helpBtn").addEventListener("click", () => { mask.hidden = false; });
  $("#closeHelp").addEventListener("click", closeHelp);
  mask.addEventListener("click", (e) => {
    if (e.target === mask) closeHelp();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && !mask.hidden) closeHelp();
  });
}

/* ---------- 回到顶部 ---------- */

function bindToTop() {
  const btn = $("#toTop");
  const sync = () => { btn.hidden = window.scrollY < 400; };
  window.addEventListener("scroll", sync, { passive: true });
  btn.addEventListener("click", () => window.scrollTo({ top: 0, behavior: "smooth" }));
  sync();
}

/* ---------- 数据加载 ---------- */

async function loadMeta() {
  try {
    const data = await api("/api/meta");
    fillSelect("#filterIp", data.ip);
    fillSelect("#filterCategory", data.category);
    fillSelect("#filterAttribute", data.attribute);
    fillSelect("#filterStatus", data.status);
  } catch (e) {
    console.error(e);
  }
  loadIpTree();
}

function fillSelect(sel, values) {
  const el = $(sel);
  const current = el.value;
  const first = FILTER_LABELS[el.id] || "全部";
  el.innerHTML = '<option value="">' + first + "</option>" +
    values.map((v) => '<option value="' + escapeHtml(v) + '">' + escapeHtml(v) + "</option>").join("");
  // 从树上选中的柜子不在真实 IP 列表里，保留当前选项，避免下拉显示与实际筛选不一致
  if (sel === "#filterIp" && current && !values.includes(current)) {
    const opt = document.createElement("option");
    opt.value = current;
    opt.textContent = current;
    el.appendChild(opt);
  }
  el.value = current;
}

/* ---------- IP 结构树 ---------- */

let ipTree = [];
const treeOpen = new Set();

async function loadIpTree() {
  try {
    ipTree = await api("/api/ip_tree");
    renderIpTree();
  } catch (e) {
    $("#ipTree").innerHTML = '<div class="tree-empty">结构树加载失败</div>';
  }
}

function renderIpTree() {
  const activeIp = $("#filterIp").value;
  const activeRole = state.role;
  const names = new Set(ipTree.map((n) => n.ip));
  const byParent = new Map();
  ipTree.forEach((n) => {
    const p = n.parent && n.parent !== n.ip && names.has(n.parent) ? n.parent : "";
    if (!byParent.has(p)) byParent.set(p, []);
    byParent.get(p).push(n);
  });

  const rows = [];
  const seen = new Set();
  const walk = (parent) => {
    (byParent.get(parent) || []).forEach((node) => {
      if (seen.has(node.ip)) return;
      seen.add(node.ip);
      const children = byParent.get(node.ip) || [];
      const roles = node.roles || [];
      const open = treeOpen.has(node.ip);
      const isActive = activeIp === node.ip;
      rows.push('<div class="tree-node">');
      rows.push(
        '<div class="tree-row' + (isActive && !activeRole ? " active" : "") + '" data-ip="' +
        escapeHtml(node.ip) + '" draggable="true" title="' + escapeHtml(node.ip) + '">' +
        '<button type="button" class="tree-caret' + (open ? " open" : "") + '" data-toggle="1" aria-label="展开">▸</button>' +
        '<span class="tree-name">' + escapeHtml(node.ip) + "</span>" +
        '<span class="tree-count">' + node.count + "</span>" +
        "</div>"
      );
      rows.push('<div class="tree-children"' + (open ? "" : " hidden") + ">");
      walk(node.ip);
      roles.forEach((role) => {
        rows.push('<div class="tree-role' + (isActive && activeRole === role.name ? " active" : "") +
          '" data-ip="' + escapeHtml(node.ip) + '" data-role="' + escapeHtml(role.name) + '">' +
          '<span class="tree-role-name">' + escapeHtml(role.name) + "</span>" +
          '<span class="tree-count">' + role.count + "</span></div>");
      });
      if (!roles.length && !children.length) rows.push('<div class="tree-note">暂无角色</div>');
      rows.push("</div>");
      rows.push("</div>");
    });
  };
  walk("");
  $("#ipTree").innerHTML = rows.join("");
  $(".tree-root").classList.toggle("active", !activeIp);
  $("#clearAllBtn").hidden = !!activeIp;
  applyNodeBackground();
  applyNodeTheme();
}

function bindIpTree() {
  const tree = $(".sidebar");
  $("#addIpBtn").addEventListener("click", (e) => {
    e.stopPropagation();
    openCabinetDialog();
  });
  $("#clearAllBtn").addEventListener("click", openClearDialog);
  $("#closeCabinet").addEventListener("click", closeCabinetDialog);
  $("#cancelCabinet").addEventListener("click", closeCabinetDialog);
  $("#confirmCabinet").addEventListener("click", createCabinet);
  $("#cabinetMask").addEventListener("click", (e) => {
    if (e.target === $("#cabinetMask")) closeCabinetDialog();
  });
  $("#cabinetName").addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      createCabinet();
    }
  });
  $("#closeClear").addEventListener("click", closeClearDialog);
  $("#cancelClear").addEventListener("click", closeClearDialog);
  $("#confirmClear").addEventListener("click", confirmClearAll);
  $("#clearMask").addEventListener("click", (e) => {
    if (e.target === $("#clearMask")) closeClearDialog();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape") return;
    if (!$("#cabinetMask").hidden) closeCabinetDialog();
    if (!$("#clearMask").hidden) closeClearDialog();
    if (!$("#bgMask").hidden) closeBgDialog();
    if (!$("#newMask").hidden) closeNewDialog();
  });

  tree.addEventListener("click", (e) => {
    const caret = e.target.closest("[data-toggle]");
    if (caret) {
      const ip = caret.closest(".tree-row").dataset.ip;
      if (treeOpen.has(ip)) treeOpen.delete(ip);
      else treeOpen.add(ip);
      renderIpTree();
      return;
    }
    const roleEl = e.target.closest(".tree-role");
    if (roleEl) {
      applyTreeFilter(roleEl.dataset.ip, roleEl.dataset.role);
      return;
    }
    const row = e.target.closest(".tree-row");
    if (row) {
      treeOpen.add(row.dataset.ip);
      applyTreeFilter(row.dataset.ip, "");
      return;
    }
    if (e.target.closest(".tree-root")) applyTreeFilter("", "");
  });

  let dragIp = "";
  tree.addEventListener("dragstart", (e) => {
    const row = e.target.closest(".tree-row");
    if (!row) return;
    dragIp = row.dataset.ip;
    e.dataTransfer.effectAllowed = "move";
    e.dataTransfer.setData("text/plain", dragIp);
    row.classList.add("dragging");
  });
  tree.addEventListener("dragend", () => {
    dragIp = "";
    $$(".tree-row.dragging, .drop-target").forEach((el) => el.classList.remove("dragging", "drop-target"));
  });
  const canDrop = (target) => dragIp && target !== dragIp && !isTreeDescendant(target, dragIp);
  tree.addEventListener("dragover", (e) => {
    const target = e.target.closest(".tree-row, .tree-root");
    if (!target || !canDrop(target.dataset.ip)) return;
    e.preventDefault();
    target.classList.add("drop-target");
  });
  tree.addEventListener("dragleave", (e) => {
    const target = e.target.closest(".tree-row, .tree-root");
    if (target) target.classList.remove("drop-target");
  });
  tree.addEventListener("drop", (e) => {
    const target = e.target.closest(".tree-row, .tree-root");
    if (!target) return;
    e.preventDefault();
    target.classList.remove("drop-target");
    const parent = target.dataset.ip || "";
    if (!canDrop(parent)) return;
    moveIpNode(dragIp, parent);
  });
}

/* ---------- 页面背景 ---------- */

const nodeBackgrounds = {};
const BG_DEFAULTS = { scale: 100, rotate: 0, x: 0, y: 0, blur: 0, opacity: 0 };
let bgIp = "";
let bgEdit = null;
let bgDrag = null;

async function loadBackgrounds() {
  try {
    const data = await api("/api/backgrounds");
    Object.keys(nodeBackgrounds).forEach((k) => delete nodeBackgrounds[k]);
    Object.assign(nodeBackgrounds, data);
  } catch (_) {}
  applyNodeBackground();
}

function bgUrl(path) {
  if (!path) return "";
  return "/images/" + encodeURIComponent(path.split("/").pop());
}

function bgStyle(bg) {
  return {
    transform: "translate(" + bg.x + "%, " + bg.y + "%) scale(" + bg.scale / 100 + ") rotate(" + bg.rotate + "deg)",
    filter: bg.blur > 0 ? "blur(" + bg.blur + "px)" : "",
    opacity: String(Math.max(0, 1 - bg.opacity / 100)),
  };
}

function applyNodeBackground() {
  const bg = nodeBackgrounds[$("#filterIp").value];
  const img = $("#pageBg");
  if (!bg || !bg.image) {
    img.hidden = true;
    img.removeAttribute("src");
    return;
  }
  const s = bgStyle(bg);
  img.src = bgUrl(bg.image);
  img.style.transform = s.transform;
  img.style.filter = s.filter;
  img.style.opacity = s.opacity;
  img.hidden = false;
}

const nodeThemes = {};

async function loadNodeThemes() {
  try {
    const data = await api("/api/ip_themes");
    Object.keys(nodeThemes).forEach((k) => delete nodeThemes[k]);
    Object.assign(nodeThemes, data);
  } catch (_) {}
  applyNodeTheme();
}

function applyNodeTheme() {
  const ip = $("#filterIp").value;
  switchThemeVisual(ip ? (nodeThemes[ip] || baseTheme) : baseTheme, true);
}

function syncBgPreviewAspect() {
  const box = $("#bgPreviewBox");
  box.style.aspectRatio = document.documentElement.clientWidth + " / " + window.innerHeight;
}

function openBgDialog() {
  bgIp = $("#filterIp").value;
  $("#bgNodeName").textContent = bgIp ? "当前页面：" + bgIp : "当前页面：全部藏品";
  $("#bgThemeField").hidden = !bgIp;
  refreshBgTheme();
  syncBgPreviewAspect();
  bgEdit = nodeBackgrounds[bgIp] ? Object.assign({}, BG_DEFAULTS, nodeBackgrounds[bgIp]) : null;
  refreshBgEditor();
  $("#bgMask").hidden = false;
}

function closeBgDialog() {
  bgEdit = null;
  $("#bgMask").hidden = true;
}

function refreshBgEditor() {
  const img = $("#bgPreview");
  const has = !!(bgEdit && bgEdit.image);
  $("#bgPreviewTip").hidden = has;
  $("#bgDragTip").hidden = !has;
  $("#bgControls").hidden = !has;
  $("#bgSave").disabled = !has;
  $("#bgRemove").disabled = !has;
  if (!has) {
    img.hidden = true;
    img.removeAttribute("src");
    return;
  }
  img.src = bgUrl(bgEdit.image);
  img.hidden = false;
  $("#bgScale").value = bgEdit.scale;
  $("#bgRotate").value = bgEdit.rotate;
  $("#bgBlur").value = bgEdit.blur;
  $("#bgOpacity").value = bgEdit.opacity;
  refreshBgLabels();
  applyBgPreview();
}

function refreshBgLabels() {
  $("#bgScaleVal").textContent = bgEdit.scale + "%";
  $("#bgRotateVal").textContent = bgEdit.rotate + "°";
  $("#bgBlurVal").textContent = bgEdit.blur + "px";
  $("#bgOpacityVal").textContent = bgEdit.opacity + "%";
}

function applyBgPreview() {
  const img = $("#bgPreview");
  if (!bgEdit || !bgEdit.image) return;
  const s = bgStyle(bgEdit);
  img.style.transform = s.transform;
  img.style.filter = s.filter;
  img.style.opacity = s.opacity;
}

function bindBgDrag() {
  const box = $("#bgPreviewBox");
  box.addEventListener("pointerdown", (e) => {
    if (!bgEdit || !bgEdit.image) return;
    bgDrag = { x: e.clientX, y: e.clientY, ox: bgEdit.x, oy: bgEdit.y, w: box.clientWidth, h: box.clientHeight };
    box.setPointerCapture(e.pointerId);
  });
  box.addEventListener("pointermove", (e) => {
    if (!bgDrag) return;
    const dx = ((e.clientX - bgDrag.x) / bgDrag.w) * 100;
    const dy = ((e.clientY - bgDrag.y) / bgDrag.h) * 100;
    bgEdit.x = Math.max(-100, Math.min(100, Math.round((bgDrag.ox + dx) * 10) / 10));
    bgEdit.y = Math.max(-100, Math.min(100, Math.round((bgDrag.oy + dy) * 10) / 10));
    applyBgPreview();
  });
  const end = () => { bgDrag = null; };
  box.addEventListener("pointerup", end);
  box.addEventListener("pointercancel", end);
}

async function uploadBg(file) {
  const form = new FormData();
  form.append("ip", bgIp);
  form.append("file", file);
  try {
    const res = await api("/api/node_bg", { method: "POST", body: form });
    nodeBackgrounds[bgIp] = Object.assign({}, BG_DEFAULTS, res);
    bgEdit = Object.assign({}, nodeBackgrounds[bgIp]);
    applyNodeBackground();
    refreshBgEditor();
    toast("背景已上传，可调整后保存");
  } catch (e) {
    toast(e.message, "error");
  }
}

async function saveBgConfig() {
  if (!bgEdit || !bgEdit.image) return;
  const btn = $("#bgSave");
  btn.disabled = true;
  try {
    const res = await api("/api/node_bg_config", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(Object.assign({ ip: bgIp }, bgEdit)),
    });
    nodeBackgrounds[bgIp] = Object.assign({}, BG_DEFAULTS, res);
    bgEdit = Object.assign({}, nodeBackgrounds[bgIp]);
    applyNodeBackground();
    toast("背景设置已保存");
  } catch (e) {
    toast(e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

async function removeBg() {
  try {
    await api("/api/node_bg?ip=" + encodeURIComponent(bgIp), { method: "DELETE" });
    delete nodeBackgrounds[bgIp];
    bgEdit = null;
    applyNodeBackground();
    refreshBgEditor();
    toast("背景已移除");
  } catch (e) {
    toast(e.message, "error");
  }
}

function bindBackground() {
  $("#bgBtn").addEventListener("click", openBgDialog);
  $("#bgChoose").addEventListener("click", () => $("#bgFile").click());
  $("#bgFile").addEventListener("change", () => {
    const file = $("#bgFile").files[0];
    $("#bgFile").value = "";
    if (file) uploadBg(file);
  });
  $("#bgRemove").addEventListener("click", removeBg);
  $("#bgSave").addEventListener("click", saveBgConfig);
  [["bgScale", "scale"], ["bgRotate", "rotate"], ["bgBlur", "blur"], ["bgOpacity", "opacity"]].forEach(([id, key]) => {
    $("#" + id).addEventListener("input", () => {
      if (!bgEdit) return;
      bgEdit[key] = Number($("#" + id).value);
      refreshBgLabels();
      applyBgPreview();
    });
  });
  bindBgDrag();
  window.addEventListener("resize", () => {
    if (!$("#bgMask").hidden) syncBgPreviewAspect();
  });
  $("#closeBg").addEventListener("click", closeBgDialog);
  $("#bgCancel").addEventListener("click", closeBgDialog);
  $("#bgMask").addEventListener("click", (e) => {
    if (e.target === $("#bgMask")) closeBgDialog();
  });
  $$("#bgThemeGroup .theme-dot").forEach((btn) => {
    btn.addEventListener("click", () => saveNodeTheme(btn.dataset.theme));
  });
  $("#bgThemeReset").addEventListener("click", () => saveNodeTheme(""));
  $("#themeEffectToggle").addEventListener("change", () => {
    themeEffect = $("#themeEffectToggle").checked;
    if (!themeEffect) {
      clearTimeout(themeFadeTimer);
      $("#themeFade").hidden = true;
    }
    fetch("/api/theme_effect", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ enabled: themeEffect }),
    }).catch(() => {});
  });
}

function refreshBgTheme() {
  const current = bgIp ? (nodeThemes[bgIp] || "") : "";
  $$("#bgThemeGroup .theme-dot").forEach((btn) => {
    btn.classList.toggle("active", btn.dataset.theme === current);
  });
  $("#bgThemeReset").disabled = !current;
}

async function saveNodeTheme(theme) {
  try {
    await api("/api/node_theme", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ip: bgIp, theme }),
    });
    if (theme) nodeThemes[bgIp] = theme;
    else delete nodeThemes[bgIp];
    refreshBgTheme();
    applyNodeTheme();
    toast("主题已更新");
  } catch (e) {
    toast(e.message, "error");
  }
}

/* ---------- 新建谷子 ---------- */

let editedBlob = null;
let editedUrl = "";
let cropSourceUrl = "";
let cropFresh = true;
let cropTarget = "new";
let detailOriginalFile = null;
let newExtras = [];
let extraQueue = [];
let extraCropTarget = "detailExtra";
let extraEditId = 0;
let cropSourceFile = null;
const cropState = { img: null, x: 0, y: 0, scale: 100, rotate: 0, drag: null };

function openNewDialog() {
  $("#newForm").reset();
  $("#newQty").value = 1;
  refreshTagField("#newIp");
  refreshTagField("#newCategory");
  refreshTagField("#newRole");
  resetNewImages();
  $("#newMask").hidden = false;
  $("#newName").focus();
}

function resetNewImages() {
  if (editedUrl) URL.revokeObjectURL(editedUrl);
  editedBlob = null;
  editedUrl = "";
  [1, 2].forEach((k) => {
    const img = $("#newImg" + k);
    img.removeAttribute("src");
    img.classList.add("empty");
    img.closest("figure").classList.add("no-img");
  });
  $("#newEdit2").disabled = true;
  newExtras.forEach((x) => URL.revokeObjectURL(x.url));
  newExtras = [];
  renderNewExtras();
}

function closeNewDialog() {
  $("#newMask").hidden = true;
  extraQueue = [];
}

function selectOriginal() {
  const file = $("#newFile1").files[0];
  if (!file) return;
  cropTarget = "new";
  if (editedUrl) URL.revokeObjectURL(editedUrl);
  editedBlob = null;
  editedUrl = "";
  const img = $("#newImg2");
  img.removeAttribute("src");
  img.classList.add("empty");
  img.closest("figure").classList.add("no-img");
  const src = $("#newImg1");
  src.src = URL.createObjectURL(file);
  src.classList.remove("empty");
  src.closest("figure").classList.remove("no-img");
  $("#newEdit2").disabled = false;
  cropFresh = true;
  openCropEditor(file);
}

function openCropEditor(file) {
  if (!file) return toast("请先选择原图", "error");
  $("#cropTitle").textContent = cropTarget === "new" ? "编辑图" : "调整照片";
  if (cropSourceUrl && cropSourceUrl.startsWith("blob:")) URL.revokeObjectURL(cropSourceUrl);
  cropSourceUrl = typeof file === "string" ? file : URL.createObjectURL(file);
  const img = new Image();
  img.onload = () => {
    cropState.img = img;
    $("#cropMask").hidden = false;
    if (cropFresh) {
      cropFresh = false;
      resetCrop();
    } else {
      renderCrop();
    }
  };
  img.onerror = () => toast("原图加载失败", "error");
  img.src = cropSourceUrl;
}

function resetCrop() {
  cropState.x = 0;
  cropState.y = 0;
  cropState.scale = 100;
  cropState.rotate = 0;
  renderCrop();
}

function renderCrop() {
  const img = cropState.img;
  if (!img) return;
  const box = $("#cropBox");
  const size = box.clientWidth || 280;
  const base = Math.max(size / img.naturalWidth, size / img.naturalHeight);
  const el = $("#cropImg");
  if (el.getAttribute("src") !== cropSourceUrl) el.src = cropSourceUrl;
  el.style.width = img.naturalWidth * base + "px";
  el.style.height = img.naturalHeight * base + "px";
  el.style.transform = "translate(-50%, -50%) translate(" + cropState.x + "px, " + cropState.y + "px) rotate(" +
    cropState.rotate + "deg) scale(" + cropState.scale / 100 + ")";
  $("#cropScale").value = cropState.scale;
  $("#cropRotate").value = cropState.rotate;
  $("#cropScaleVal").textContent = cropState.scale + "%";
  $("#cropRotateVal").textContent = cropState.rotate + "°";
}

function bindCropDrag() {
  const box = $("#cropBox");
  box.addEventListener("pointerdown", (e) => {
    if (!cropState.img) return;
    cropState.drag = { x: e.clientX, y: e.clientY, ox: cropState.x, oy: cropState.y };
    box.setPointerCapture(e.pointerId);
  });
  box.addEventListener("pointermove", (e) => {
    if (!cropState.drag) return;
    const limit = box.clientWidth * 2;
    cropState.x = Math.max(-limit, Math.min(limit, cropState.drag.ox + (e.clientX - cropState.drag.x)));
    cropState.y = Math.max(-limit, Math.min(limit, cropState.drag.oy + (e.clientY - cropState.drag.y)));
    renderCrop();
  });
  const end = () => { cropState.drag = null; };
  box.addEventListener("pointerup", end);
  box.addEventListener("pointercancel", end);
}

function confirmCrop() {
  const img = cropState.img;
  if (!img) return;
  const box = $("#cropBox");
  const size = 1000;
  const bw = box.clientWidth || 280;
  const k = size / bw;
  const base = k * Math.max(bw / img.naturalWidth, bw / img.naturalHeight);
  const canvas = document.createElement("canvas");
  canvas.width = size;
  canvas.height = size;
  const ctx = canvas.getContext("2d");
  ctx.translate(size / 2 + cropState.x * k, size / 2 + cropState.y * k);
  ctx.rotate((cropState.rotate * Math.PI) / 180);
  ctx.scale(base * (cropState.scale / 100), base * (cropState.scale / 100));
  ctx.drawImage(img, -img.naturalWidth / 2, -img.naturalHeight / 2);
  canvas.toBlob((blob) => {
    if (!blob) return toast("生成编辑图失败", "error");
    if (cropTarget === "detail") {
      const file = detailOriginalFile;
      closeCropEditor();
      if (file) uploadDetailCrop(file, blob);
      return;
    }
    if (cropTarget === "newExtra") {
      $("#cropMask").hidden = true;
      cropTarget = "new";
      addNewExtra(blob, cropSourceFile);
      openNextExtraCrop();
      return;
    }
    if (cropTarget === "detailExtra") {
      $("#cropMask").hidden = true;
      cropTarget = "new";
      uploadExtraBlob(blob, cropSourceFile).then(openNextExtraCrop);
      return;
    }
    if (cropTarget === "detailExtraEdit") {
      $("#cropMask").hidden = true;
      cropTarget = "new";
      uploadExtraEdit(extraEditId, blob);
      return;
    }
    if (editedUrl) URL.revokeObjectURL(editedUrl);
    editedBlob = blob;
    editedUrl = URL.createObjectURL(blob);
    const el = $("#newImg2");
    el.src = editedUrl;
    el.classList.remove("empty");
    el.closest("figure").classList.remove("no-img");
    $("#cropMask").hidden = true;
  }, "image/png");
}

function closeCropEditor() {
  $("#cropMask").hidden = true;
  extraQueue = [];
  if (cropTarget === "detail") detailOriginalFile = null;
  cropTarget = "new";
}

async function createItem() {
  const name = $("#newName").value.trim();
  const ip = $("#newIp").value.trim();
  const qty = Number($("#newQty").value);
  const file1 = $("#newFile1").files[0];
  const file2 = editedBlob ? new File([editedBlob], "edited.png", { type: "image/png" }) : null;
  if (!name) return toast("请填写谷子名称", "error");
  if (!ip) return toast("请填写 IP", "error");
  if (!(qty > 0)) return toast("数量必须大于 0", "error");
  const form = new FormData();
  form.append("name", name);
  form.append("ip", ip);
  form.append("qty", qty);
  form.append("price", $("#newPrice").value);
  form.append("status", $("#newStatus").value);
  form.append("category", $("#newCategory").value.trim());
  form.append("attribute", $("#newAttribute").value.trim());
  form.append("role", $("#newRole").value.trim());
  form.append("entry_date", $("#newDate").value);
  form.append("note", $("#newNote").value.trim());
  if (file1) form.append("image1", file1);
  if (file2) form.append("image2", file2);
  newExtras.forEach((x) => {
    form.append("extra_images", new File([x.blob], "extra.png", { type: "image/png" }));
    if (x.source) form.append("extra_sources", x.source);
  });
  const btn = $("#saveNew");
  btn.disabled = true;
  try {
    await api("/api/items", { method: "POST", body: form });
    toast("已新建谷子");
    closeNewDialog();
    await loadMeta();
    await loadItems();
  } catch (e) {
    toast(e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

function bindNewItem() {
  $("#newItemBtn").addEventListener("click", openNewDialog);
  $("#newPick1").addEventListener("click", () => $("#newFile1").click());
  $("#newFile1").addEventListener("change", selectOriginal);
  $("#newExtraBtn").addEventListener("click", () => $("#newExtraInput").click());
  $("#newExtraInput").addEventListener("change", (e) => selectNewExtraFiles(e.target));
  $("#newExtraList").addEventListener("click", (e) => {
    const btn = e.target.closest(".extra-del");
    if (!btn) return;
    const i = Number(btn.dataset.i);
    if (Number.isInteger(i) && newExtras[i]) {
      URL.revokeObjectURL(newExtras[i].url);
      newExtras.splice(i, 1);
      renderNewExtras();
    }
  });
  $("#newEdit2").addEventListener("click", () => {
    cropTarget = "new";
    openCropEditor($("#newFile1").files[0]);
  });
  $("#saveNew").addEventListener("click", createItem);
  $("#closeNew").addEventListener("click", closeNewDialog);
  $("#cancelNew").addEventListener("click", closeNewDialog);
  $("#newMask").addEventListener("click", (e) => {
    if (e.target === $("#newMask")) closeNewDialog();
  });
  $("#cropScale").addEventListener("input", () => {
    cropState.scale = Number($("#cropScale").value);
    renderCrop();
  });
  $("#cropRotate").addEventListener("input", () => {
    cropState.rotate = Number($("#cropRotate").value);
    renderCrop();
  });
  $("#cropReset").addEventListener("click", resetCrop);
  $("#cropRotate90").addEventListener("click", () => {
    let r = cropState.rotate + 90;
    if (r > 180) r -= 360;
    cropState.rotate = r;
    renderCrop();
  });
  $("#cropConfirm").addEventListener("click", confirmCrop);
  $("#closeCrop").addEventListener("click", closeCropEditor);
  $("#cropCancel").addEventListener("click", closeCropEditor);
  $("#cropMask").addEventListener("click", (e) => {
    if (e.target === $("#cropMask")) closeCropEditor();
  });
  bindCropDrag();
}

function isTreeDescendant(ip, ancestor) {
  const parents = new Map(ipTree.map((n) => [n.ip, n.parent || ""]));
  let cur = ip;
  const seen = new Set();
  while (cur && !seen.has(cur)) {
    if (cur === ancestor) return true;
    seen.add(cur);
    cur = parents.get(cur) || "";
  }
  return false;
}

function applyTreeFilter(ip, role) {
  switchTab("library");
  const sel = $("#filterIp");
  if (ip && !Array.from(sel.options).some((o) => o.value === ip)) {
    const opt = document.createElement("option");
    opt.value = ip;
    opt.textContent = ip;
    sel.appendChild(opt);
  }
  sel.value = ip;
  state.role = role || "";
  state.page = 1;
  loadItems();
  renderIpTree();
}

function openCabinetDialog() {
  $("#cabinetName").value = "";
  $("#cabinetMask").hidden = false;
  $("#cabinetName").focus();
}

function closeCabinetDialog() {
  $("#cabinetMask").hidden = true;
}

async function createCabinet() {
  const ip = $("#cabinetName").value.trim();
  if (!ip) {
    toast("柜子名称不能为空", "error");
    return;
  }
  const btn = $("#confirmCabinet");
  btn.disabled = true;
  try {
    await api("/api/ip_nodes", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ip, parent: "" }),
    });
    closeCabinetDialog();
    toast("已新建柜子「" + ip + "」");
    await loadMeta();
  } catch (e) {
    toast(e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

async function moveIpNode(ip, parent) {
  try {
    await api("/api/ip_nodes/" + encodeURIComponent(ip), {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ parent }),
    });
    toast(parent ? "已把「" + ip + "」移入「" + parent + "」" : "已把「" + ip + "」移到顶层");
    if (parent) treeOpen.add(parent);
    await loadIpTree();
  } catch (e) {
    toast(e.message, "error");
  }
}

function openClearDialog() {
  $("#clearMask").hidden = false;
  $("#confirmClear").focus();
}

function closeClearDialog() {
  $("#clearMask").hidden = true;
}

async function confirmClearAll() {
  const btn = $("#confirmClear");
  btn.disabled = true;
  try {
    const res = await api("/api/items", { method: "DELETE" });
    toast("已删除 " + (res.deleted || 0) + " 条谷子记录");
    closeClearDialog();
    $("#searchInput").value = "";
    Object.keys(FILTER_LABELS).forEach((id) => { $("#" + id).value = ""; });
    state.role = "";
    state.page = 1;
    await loadMeta();
    await loadItems();
  } catch (e) {
    toast(e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

async function loadItems() {
  if (state.selecting) exitSelection();
  if (state.view === "card") {
    $("#cardGrid").innerHTML = '<div class="empty">加载中…</div>';
  } else {
    $("#itemBody").innerHTML = '<tr><td colspan="11" class="empty">加载中…</td></tr>';
  }
  const params = new URLSearchParams({ page: state.page, page_size: state.pageSize });
  const q = $("#searchInput").value.trim();
  if (q) params.set("q", q);
  const map = { ip: "#filterIp", category: "#filterCategory", attribute: "#filterAttribute", status: "#filterStatus" };
  Object.keys(map).forEach((key) => {
    const v = $(map[key]).value;
    if (v) params.set(key, v);
  });
  if (state.role) params.set("role", state.role);
  try {
    const data = await api("/api/items?" + params.toString());
    if (data.page > data.pages && data.pages >= 1) {
      state.page = data.pages;
      return loadItems();
    }
    state.total = data.total;
    state.pages = data.pages;
    state.page = data.page;
    state.items = data.items;
    renderItems();
  } catch (e) {
    const msg = "加载失败：" + escapeHtml(e.message);
    if (state.view === "card") $("#cardGrid").innerHTML = '<div class="empty">' + msg + "</div>";
    else $("#itemBody").innerHTML = '<tr><td colspan="11" class="empty">' + msg + "</td></tr>";
  }
}

function renderItems() {
  if (state.view === "card") renderCards();
  else renderTable();
  $("#pageInfo").textContent = "第 " + state.page + " / " + state.pages + " 页 · 共 " + state.total + " 条";
  $("#prevPage").disabled = state.page <= 1;
  $("#nextPage").disabled = state.page >= state.pages;
}

function renderTable() {
  const tbody = $("#itemBody");
  if (!state.items.length) {
    tbody.innerHTML = '<tr><td colspan="11" class="empty">没有找到匹配的藏品</td></tr>';
  } else {
    tbody.innerHTML = state.items.map((item) => {
      const cover = item.cover || item.url2 || item.url1;
      return '<tr data-id="' + item.id + '">' +
        "<td>" + (cover
          ? '<div class="thumb"><span class="pick-dot"></span><img src="' + cover + '" alt="" loading="lazy"></div>'
          : '<div class="thumb"><span class="pick-dot"></span><span class="noimg">无图</span></div>') + "</td>" +
        '<td class="name-cell" data-act="view">' + escapeHtml(item.name) + "</td>" +
        "<td>" + (escapeHtml(item.ip) || "—") + "</td>" +
        "<td>" + (escapeHtml(item.category) || "—") + "</td>" +
        "<td>" + (escapeHtml(item.attribute) || "—") + "</td>" +
        "<td>" + (escapeHtml(item.role) || "—") + "</td>" +
        '<td class="num">' + item.qty + "</td>" +
        '<td class="num price">' + money(item.price) + "</td>" +
        "<td>" + badge(item.status) + "</td>" +
        "<td>" + (escapeHtml(item.entry_date) || "—") + "</td>" +
        '<td><div class="row-actions">' +
          '<button class="btn ghost sm" data-act="view">查看</button>' +
          '<button class="btn danger ghost sm" data-act="del">删除</button>' +
        "</div></td>" +
      "</tr>";
    }).join("");
  }
}

function renderCards() {
  const grid = $("#cardGrid");
  if (!state.items.length) {
    grid.innerHTML = '<div class="empty">没有找到匹配的藏品</div>';
    return;
  }
  grid.innerHTML = state.items.map((item) => {
    const cover = item.cover || item.url2 || item.url1;
    const meta = [item.ip, item.category, item.role].filter(Boolean).map(escapeHtml).join(" · ");
    return '<article class="item-card" data-id="' + item.id + '">' +
      '<div class="item-cover">' +
        '<span class="pick-dot"></span>' +
        (cover
          ? '<img src="' + cover + '" alt="" loading="lazy">'
          : '<span class="noimg">无图</span>') +
      "</div>" +
      '<div class="item-card-body">' +
        '<h3 class="item-card-name">' + escapeHtml(item.name) + "</h3>" +
        '<div class="item-card-meta">' + (meta || "—") + "</div>" +
        '<div class="item-card-foot">' +
          badge(item.status) +
          '<span class="item-card-qty">× ' + item.qty + "</span>" +
          '<span class="item-card-price">' + money(item.price) + "</span>" +
        "</div>" +
      "</div>" +
    "</article>";
  }).join("");
}

$("#itemBody").addEventListener("click", (e) => {
  const tr = e.target.closest("tr[data-id]");
  if (!tr) return;
  if (state.suppressClick) { state.suppressClick = false; return; }
  if (state.selecting) { toggleSelected(Number(tr.dataset.id)); return; }
  const item = state.items.find((x) => x.id === Number(tr.dataset.id));
  if (!item) return;
  const act = e.target.closest("[data-act]");
  if (act && act.dataset.act === "del") { deleteItem(item); return; }
  if (act && act.dataset.act === "view") openDetail(item);
});

$("#cardGrid").addEventListener("click", (e) => {
  const card = e.target.closest(".item-card[data-id]");
  if (!card) return;
  if (state.suppressClick) { state.suppressClick = false; return; }
  if (state.selecting) { toggleSelected(Number(card.dataset.id)); return; }
  const item = state.items.find((x) => x.id === Number(card.dataset.id));
  if (item) openDetail(item);
});

/* ---------- 长按多选 ---------- */

function bindSelection() {
  $("#batchCancel").addEventListener("click", exitSelection);
  $("#batchDelete").addEventListener("click", deleteSelected);
  $("#batchAll").addEventListener("click", () => {
    if (state.selected.size === state.items.length) state.selected.clear();
    else state.items.forEach((item) => state.selected.add(item.id));
    syncSelectionUI();
  });

  ["#itemBody", "#cardGrid"].forEach((sel) => {
    $(sel).addEventListener("pointerdown", onPressStart);
    $(sel).addEventListener("contextmenu", (e) => {
      if (state.selecting) e.preventDefault();
    });
  });

  document.addEventListener("pointermove", (e) => {
    if (!state.longPressTimer) return;
    if (Math.abs(e.clientX - state.pressX) > 8 || Math.abs(e.clientY - state.pressY) > 8) clearLongPress();
  });
  document.addEventListener("pointerup", clearLongPress);
  document.addEventListener("pointercancel", clearLongPress);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape" && state.selecting) exitSelection();
  });
}

function clearLongPress() {
  clearTimeout(state.longPressTimer);
  state.longPressTimer = null;
}

function onPressStart(e) {
  if (e.button !== 0 || state.selecting) return;
  const el = e.target.closest("#itemBody tr[data-id], #cardGrid .item-card[data-id]");
  if (!el) return;
  state.pressX = e.clientX;
  state.pressY = e.clientY;
  clearLongPress();
  const id = Number(el.dataset.id);
  state.longPressTimer = setTimeout(() => {
    state.longPressTimer = null;
    state.suppressClick = true;
    setTimeout(() => { state.suppressClick = false; }, 600);
    enterSelection(id);
  }, 480);
}

function enterSelection(id) {
  state.selecting = true;
  state.selected = new Set([id]);
  $("#tab-library").classList.add("selecting");
  $("#batchBar").hidden = false;
  if (window.getSelection) window.getSelection().removeAllRanges();
  if (navigator.vibrate) navigator.vibrate(12);
  syncSelectionUI();
}

function exitSelection() {
  clearLongPress();
  state.selecting = false;
  state.selected.clear();
  $("#tab-library").classList.remove("selecting");
  $("#batchBar").hidden = true;
  $$("#itemBody tr.picked, #cardGrid .picked").forEach((el) => el.classList.remove("picked"));
}

function syncSelectionUI() {
  const count = state.selected.size;
  $$("#itemBody tr[data-id], #cardGrid .item-card[data-id]").forEach((el) => {
    el.classList.toggle("picked", state.selected.has(Number(el.dataset.id)));
  });
  $("#batchCount").textContent = "已选 " + count + " 项";
  $("#batchDelete").disabled = count === 0;
  $("#batchAll").textContent = count > 0 && count === state.items.length ? "取消全选" : "全选本页";
}

function toggleSelected(id) {
  if (state.selected.has(id)) state.selected.delete(id);
  else state.selected.add(id);
  syncSelectionUI();
}

async function deleteSelected() {
  const ids = Array.from(state.selected);
  if (!ids.length) return;
  if (!confirm("确定删除选中的 " + ids.length + " 条藏品吗？\n删除后不可恢复。")) return;
  const btn = $("#batchDelete");
  btn.disabled = true;
  try {
    const res = await api("/api/items/batch_delete", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ ids }),
    });
    toast("已删除 " + (res.deleted || ids.length) + " 条藏品");
    exitSelection();
    await Promise.all([loadItems(), loadMeta()]);
  } catch (e) {
    toast(e.message, "error");
    btn.disabled = false;
  }
}

/* ---------- 详情与编辑 ---------- */

let currentItem = null;

function bindDetailModal() {
  $("#closeDetail").addEventListener("click", closeDetail);
  $("#cancelEdit").addEventListener("click", closeDetail);
  $("#detailMask").addEventListener("click", (e) => {
    if (e.target === $("#detailMask")) closeDetail();
  });
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Escape") return;
    if (!$("#cropMask").hidden) {
      closeCropEditor();
      return;
    }
    if (!$("#detailMask").hidden) closeDetail();
  });
  $("#saveBtn").addEventListener("click", saveItem);
  $("#editForm").addEventListener("submit", (e) => e.preventDefault());
  $("#deleteBtn").addEventListener("click", () => { if (currentItem) deleteItem(currentItem); });
  $("#detailImg1").addEventListener("click", () => {
    if (currentItem && currentItem.url1) window.open(currentItem.url1, "_blank");
  });
  $("#detailImg2").addEventListener("click", () => {
    if (currentItem && currentItem.url2) window.open(currentItem.url2, "_blank");
  });
  $("#replaceImg1").addEventListener("click", () => $("#imgFile1").click());
  $("#imgFile1").addEventListener("change", (e) => selectDetailOriginal(e.target));
  $("#addExtraBtn").addEventListener("click", () => $("#extraFileInput").click());
  $("#extraFileInput").addEventListener("change", (e) => uploadExtraImages(e.target));
  $("#extraList").addEventListener("click", (e) => {
    const del = e.target.closest(".extra-del");
    if (del) {
      deleteExtraImage(Number(del.dataset.id));
      return;
    }
    const edit = e.target.closest(".extra-edit");
    if (edit) {
      editExtraImage(Number(edit.dataset.id));
      return;
    }
    const img = e.target.closest("img");
    if (img) window.open(img.src, "_blank");
  });
}

function renderExtraImages(list) {
  $("#extraList").innerHTML = list.map((img) =>
    '<div class="extra-item"><img src="' + img.url + '" alt="附加照片">' +
    '<button class="icon-btn extra-edit" type="button" data-id="' + img.id + '" title="重新调整这张照片">✎</button>' +
    '<button class="icon-btn extra-del" type="button" data-id="' + img.id + '" title="删除这张照片">×</button></div>'
  ).join("");
}

function uploadExtraImages(input) {
  const files = Array.from(input.files || []);
  input.value = "";
  if (!files.length || !currentItem) return;
  const remain = 4 - ((currentItem.extra || []).length);
  if (files.length > remain) {
    toast(remain > 0
      ? "最多支持 5 张图片，还能添加 " + remain + " 张"
      : "最多支持 5 张图片（含首图）", "error");
    return;
  }
  extraQueue = files.map((f) => ({ file: f, source: f }));
  extraCropTarget = "detailExtra";
  openNextExtraCrop();
}

async function uploadExtraBlob(blob, source) {
  if (!currentItem) return;
  const fd = new FormData();
  fd.append("images", new File([blob], "extra.png", { type: "image/png" }));
  if (source) fd.append("sources", source);
  try {
    const data = await api("/api/items/" + currentItem.id + "/extras", { method: "POST", body: fd });
    currentItem.extra = data.extra;
    renderExtraImages(data.extra);
    toast("已添加 1 张照片");
  } catch (e) {
    toast(e.message, "error");
  }
}

async function uploadExtraEdit(id, blob) {
  if (!currentItem || !id) return;
  const fd = new FormData();
  fd.append("image", new File([blob], "extra.png", { type: "image/png" }));
  try {
    const data = await api("/api/items/" + currentItem.id + "/extras/" + id + "/edit", {
      method: "POST",
      body: fd,
    });
    currentItem.extra = data.extra;
    renderExtraImages(data.extra);
    toast("照片已更新");
  } catch (e) {
    toast(e.message, "error");
  }
}

function editExtraImage(id) {
  const img = (currentItem && currentItem.extra || []).find((x) => x.id === id);
  if (!img) return;
  extraEditId = id;
  cropTarget = "detailExtraEdit";
  cropFresh = true;
  openCropEditor(img.source || img.url);
}

/* ---------- 附加照片裁剪队列 ---------- */

function openNextExtraCrop() {
  const next = extraQueue.shift();
  if (!next) return;
  cropSourceFile = next.source;
  cropTarget = extraCropTarget;
  cropFresh = true;
  openCropEditor(next.file);
}

function selectNewExtraFiles(input) {
  const files = Array.from(input.files || []);
  input.value = "";
  if (!files.length) return;
  const remain = 4 - newExtras.length;
  if (files.length > remain) {
    toast(remain > 0
      ? "附加照片最多 4 张，还能添加 " + remain + " 张"
      : "附加照片最多 4 张", "error");
    return;
  }
  extraQueue = files.map((f) => ({ file: f, source: f }));
  extraCropTarget = "newExtra";
  openNextExtraCrop();
}

function addNewExtra(blob, source) {
  newExtras.push({ blob, source, url: URL.createObjectURL(blob) });
  renderNewExtras();
}

function renderNewExtras() {
  $("#newExtraList").innerHTML = newExtras.map((x, i) =>
    '<div class="extra-item"><img src="' + x.url + '" alt="附加照片">' +
    '<button class="icon-btn extra-del" type="button" data-i="' + i + '" title="删除这张照片">×</button></div>'
  ).join("");
  $("#newExtraBtn").disabled = newExtras.length >= 4;
}

async function deleteExtraImage(imageId) {
  if (!currentItem) return;
  try {
    const data = await api("/api/items/" + currentItem.id + "/extras/" + imageId, { method: "DELETE" });
    currentItem.extra = data.extra;
    renderExtraImages(data.extra);
  } catch (e) {
    toast(e.message, "error");
  }
}

function selectDetailOriginal(input) {
  const file = input.files && input.files[0];
  input.value = "";
  if (!file || !currentItem) return;
  detailOriginalFile = file;
  cropTarget = "detail";
  cropFresh = true;
  openCropEditor(file);
}

async function uploadDetailCrop(file, blob) {
  const item = currentItem;
  if (!item) return;
  const fd = new FormData();
  fd.append("image1", file);
  fd.append("image2", new File([blob], "edited.png", { type: "image/png" }));
  toast("图片上传中…");
  try {
    const data = await api("/api/items/" + item.id + "/images", { method: "POST", body: fd });
    const inList = state.items.find((x) => x.id === item.id);
    if (inList) Object.assign(inList, data);
    if (currentItem && currentItem.id === item.id) {
      Object.assign(currentItem, data);
      setImage($("#detailImg1"), data.url1);
      setImage($("#detailImg2"), data.url2);
    }
    renderItems();
    toast("图片已更新");
  } catch (e) {
    toast(e.message, "error");
  }
}

function openDetail(item) {
  currentItem = item;
  $("#detailTitle").textContent = item.name;
  setImage($("#detailImg1"), item.url1);
  setImage($("#detailImg2"), item.url2);
  $("#fName").value = item.name;
  $("#fQty").value = item.qty;
  $("#fPrice").value = item.price;
  $("#fDate").value = item.entry_date || "";
  $("#fIp").value = item.ip;
  refreshTagField("#fIp");
  $("#fCategory").value = item.category;
  refreshTagField("#fCategory");
  $("#fAttribute").value = item.attribute;
  $("#fRole").value = item.role;
  refreshTagField("#fRole");
  $("#fNote").value = item.note;
  fillStatusSelect(item.status);
  renderExtraImages(item.extra || []);
  renderCustomFields(item.custom || {});
  $("#detailMask").hidden = false;
  document.body.style.overflow = "hidden";
}

function setImage(img, url) {
  const fig = img.closest("figure");
  if (url) {
    img.src = url;
    img.classList.remove("empty");
    fig.classList.remove("no-img");
  } else {
    img.removeAttribute("src");
    img.classList.add("empty");
    fig.classList.add("no-img");
  }
}

function fillStatusSelect(status) {
  const options = [""].concat(STATUS_OPTIONS);
  if (status && options.indexOf(status) === -1) options.push(status);
  $("#fStatus").innerHTML = options.map((v) =>
    '<option value="' + escapeHtml(v) + '">' + (v ? escapeHtml(v) : "未设置") + "</option>").join("");
  $("#fStatus").value = status || "";
}

function closeDetail() {
  $("#detailMask").hidden = true;
  document.body.style.overflow = "";
  currentItem = null;
}

async function saveItem() {
  if (!currentItem) return;
  const payload = {
    name: $("#fName").value.trim(),
    qty: Number($("#fQty").value || 0),
    price: Number($("#fPrice").value || 0),
    status: $("#fStatus").value,
    ip: $("#fIp").value.trim(),
    category: $("#fCategory").value.trim(),
    attribute: $("#fAttribute").value.trim(),
    role: $("#fRole").value.trim(),
    entry_date: $("#fDate").value,
    note: $("#fNote").value.trim(),
    custom: collectCustomValues(),
  };
  if (!payload.name) { toast("谷子名称不能为空", "error"); return; }
  const btn = $("#saveBtn");
  btn.disabled = true;
  try {
    await api("/api/items/" + currentItem.id, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    toast("已保存修改");
    closeDetail();
    await Promise.all([loadItems(), loadMeta()]);
  } catch (e) {
    toast(e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

async function deleteItem(item) {
  if (!confirm('确定删除「' + item.name + '」吗？\n删除后不可恢复。')) return;
  try {
    await api("/api/items/" + item.id, { method: "DELETE" });
    toast("已删除");
    closeDetail();
    await Promise.all([loadItems(), loadMeta()]);
  } catch (e) {
    toast(e.message, "error");
  }
}

/* ---------- 自定义字段 ---------- */

let customFields = [];
let choiceMenu = null;

async function loadCustomFields() {
  try {
    const data = await api("/api/custom_fields");
    customFields = data.fields || [];
  } catch (_) {
    customFields = [];
  }
  renderCustomFields(currentItem ? currentItem.custom : {});
}

function renderCustomFields(values) {
  const box = $("#customFieldList");
  if (!box) return;
  if (!customFields.length) {
    box.innerHTML = '<p class="cf-empty">还没有自定义字段，点击「设置字段」添加（最多 3 个）</p>';
    return;
  }
  box.innerHTML = customFields.map((f) => {
    const val = (values && values[String(f.id)]) || "";
    if (f.type === "text") {
      return '<div class="field"><label>' + escapeHtml(f.name) + '</label>' +
        '<input class="cf-input" data-fid="' + f.id + '" value="' + escapeHtml(val) + '"></div>';
    }
    return '<div class="field"><label>' + escapeHtml(f.name) + '</label>' +
      '<button class="cf-choice" type="button" data-fid="' + f.id + '"' +
      ' data-value="' + escapeHtml(val) + '">' +
      (val ? escapeHtml(val) : '<span class="cf-placeholder">点击选择</span>') + '</button></div>';
  }).join("");
}

function collectCustomValues() {
  const out = {};
  $$("#customFieldList [data-fid]").forEach((el) => {
    const value = el.classList.contains("cf-choice")
      ? (el.dataset.value || "")
      : el.value.trim();
    if (value) out[el.dataset.fid] = value;
  });
  return out;
}

function closeChoiceMenu() {
  if (choiceMenu) {
    choiceMenu.remove();
    choiceMenu = null;
  }
}

function openChoiceMenu(anchor, options, multi) {
  closeChoiceMenu();
  const menu = document.createElement("div");
  menu.className = "status-menu";
  menu.style.position = "fixed";
  menu.style.zIndex = "60";
  const chosen = new Set(
    multi
      ? (anchor.dataset.value || "").split("、").filter(Boolean)
      : [anchor.dataset.value || ""].filter(Boolean)
  );
  menu.innerHTML = options.map((o) =>
    '<div class="status-option' + (chosen.has(o) ? " active" : "") + '" data-v="' + escapeHtml(o) + '">' +
    (multi ? '<span class="cf-check">' + (chosen.has(o) ? "✓" : "") + "</span>" : "") +
    escapeHtml(o) + "</div>").join("");
  const rect = anchor.getBoundingClientRect();
  menu.style.left = rect.left + "px";
  menu.style.minWidth = rect.width + "px";
  menu.style.top = (rect.bottom + 4) + "px";
  document.body.appendChild(menu);
  choiceMenu = menu;
  menu.addEventListener("click", (e) => {
    const opt = e.target.closest(".status-option");
    if (!opt) return;
    const v = opt.dataset.v;
    if (multi) {
      if (chosen.has(v)) chosen.delete(v);
      else chosen.add(v);
      opt.classList.toggle("active");
      const check = opt.querySelector(".cf-check");
      if (check) check.textContent = chosen.has(v) ? "✓" : "";
    } else {
      anchor.dataset.value = v;
      anchor.textContent = v;
      closeChoiceMenu();
    }
  });
  setTimeout(() => {
    const handler = (ev) => {
      if (menu.contains(ev.target)) return;
      document.removeEventListener("mousedown", handler);
      if (multi && choiceMenu === menu) {
        const out = [...chosen].join("、");
        anchor.dataset.value = out;
        anchor.innerHTML = out || '<span class="cf-placeholder">点击选择</span>';
      }
      closeChoiceMenu();
    };
    document.addEventListener("mousedown", handler);
  }, 0);
}

function cfRowHtml(f) {
  const id = f && f.id ? f.id : "";
  const name = f ? f.name : "";
  const type = f ? f.type : "text";
  const opts = f ? (f.options || []).join("、") : "";
  return '<div class="cf-row" data-id="' + id + '">' +
    '<input class="cf-name" placeholder="字段名称" value="' + escapeHtml(name) + '">' +
    '<select class="cf-type">' +
    '<option value="text"' + (type === "text" ? " selected" : "") + '>填空</option>' +
    '<option value="single"' + (type === "single" ? " selected" : "") + '>单选</option>' +
    '<option value="multi"' + (type === "multi" ? " selected" : "") + '>多选</option>' +
    '</select>' +
    '<input class="cf-options" placeholder="选项，用「、」分隔" value="' + escapeHtml(opts) + '"' +
    (type === "text" ? " disabled" : "") + '>' +
    '<button class="icon-btn cf-del" type="button" title="删除字段">×</button>' +
    '</div>';
}

function renderCfRows(fields) {
  $("#cfRows").innerHTML = fields.map(cfRowHtml).join("");
  $("#cfAddRow").disabled = fields.length >= 3;
}

function openCfDialog() {
  renderCfRows(customFields);
  $("#cfMask").hidden = false;
}

async function saveCfDialog() {
  const fields = [];
  $$("#cfRows .cf-row").forEach((row) => {
    const name = row.querySelector(".cf-name").value.trim();
    if (!name) return;
    fields.push({
      id: row.dataset.id || null,
      name,
      type: row.querySelector(".cf-type").value,
      options: row.querySelector(".cf-options").value,
    });
  });
  if (!fields.length) {
    toast("请至少填写一个字段名称", "error");
    return;
  }
  const btn = $("#cfSave");
  btn.disabled = true;
  try {
    const data = await api("/api/custom_fields", {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ fields }),
    });
    customFields = data.fields || [];
    $("#cfMask").hidden = true;
    renderCustomFields(currentItem ? currentItem.custom : {});
    toast("字段已保存");
  } catch (e) {
    toast(e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

function bindCustomFields() {
  $("#cfSetupBtn").addEventListener("click", openCfDialog);
  $("#cfClose").addEventListener("click", () => { $("#cfMask").hidden = true; });
  $("#cfCancel").addEventListener("click", () => { $("#cfMask").hidden = true; });
  $("#cfAddRow").addEventListener("click", () => {
    const count = $$("#cfRows .cf-row").length;
    if (count >= 3) return;
    $("#cfRows").insertAdjacentHTML("beforeend", cfRowHtml(null));
    $("#cfAddRow").disabled = count + 1 >= 3;
  });
  $("#cfRows").addEventListener("click", (e) => {
    const del = e.target.closest(".cf-del");
    if (!del) return;
    del.closest(".cf-row").remove();
    $("#cfAddRow").disabled = $$("#cfRows .cf-row").length >= 3;
  });
  $("#cfRows").addEventListener("change", (e) => {
    if (!e.target.classList.contains("cf-type")) return;
    const opt = e.target.closest(".cf-row").querySelector(".cf-options");
    opt.disabled = e.target.value === "text";
  });
  $("#cfSave").addEventListener("click", saveCfDialog);
  $("#customFieldList").addEventListener("click", (e) => {
    const btn = e.target.closest(".cf-choice");
    if (!btn) return;
    const field = customFields.find((f) => String(f.id) === btn.dataset.fid);
    if (!field) return;
    if (!(field.options || []).length) {
      toast("这个字段还没有选项，请先在「设置字段」里填写", "error");
      return;
    }
    openChoiceMenu(btn, field.options, field.type === "multi");
  });
  window.addEventListener("scroll", closeChoiceMenu, true);
  window.addEventListener("resize", closeChoiceMenu);
}

/* ---------- 导入 ---------- */

function bindImport() {
  const dz = $("#dropzone");
  const input = $("#fileInput");
  dz.addEventListener("click", () => input.click());
  input.addEventListener("change", () => {
    if (input.files[0]) handleFile(input.files[0]);
    input.value = "";
  });
  ["dragenter", "dragover"].forEach((ev) => {
    dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.add("drag"); });
  });
  ["dragleave", "drop"].forEach((ev) => {
    dz.addEventListener(ev, (e) => { e.preventDefault(); dz.classList.remove("drag"); });
  });
  dz.addEventListener("drop", (e) => {
    const f = e.dataTransfer.files[0];
    if (f) handleFile(f);
  });
  $("#templateBtn").addEventListener("click", saveTemplate);
  $("#zipUrlBtn").addEventListener("click", importFromUrl);
  $("#shopLink").addEventListener("click", openShopLink);
  bindEntryTable();
}

async function openShopLink(e) {
  e.preventDefault();
  const url = $("#shopLink").href;
  const bridge = window.pywebview && window.pywebview.api;
  if (bridge && bridge.open_url) {
    bridge.open_url(url).catch(() => {});
    return;
  }
  window.open(url, "_blank");
}

async function importFromUrl() {
  const url = $("#zipUrlInput").value.trim();
  if (!url.toLowerCase().split("?")[0].endsWith(".zip")) {
    toast("链接错误", "error");
    return;
  }
  const btn = $("#zipUrlBtn");
  btn.disabled = true;
  $("#previewWrap").hidden = true;
  setImportStatus("正在下载并解析压缩包，请稍候…");
  try {
    const data = await api("/api/import/preview_url", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ url }),
    });
    state.preview = data;
    renderPreview(data);
    setImportStatus("");
  } catch (e) {
    setImportStatus(e.message, true);
  } finally {
    btn.disabled = false;
  }
}

const ENTRY_FIELDS = ["name", "qty", "price", "status", "ip", "category", "attribute", "role", "entry_date", "note"];

function bindEntryTable() {
  const body = $("#entryBody");
  body.innerHTML = "";
  for (let i = 0; i < 5; i += 1) addEntryRow();
  $("#addEntryRow").addEventListener("click", () => {
    const tr = addEntryRow();
    tr.querySelector("input").focus();
  });
  $("#resetEntryRows").addEventListener("click", () => {
    body.innerHTML = "";
    for (let i = 0; i < 5; i += 1) addEntryRow();
  });
  $("#submitEntryRows").addEventListener("click", submitEntryRows);
  body.addEventListener("paste", handleEntryPaste);
  body.addEventListener("focusout", handleEntryBlur);
  body.addEventListener("keydown", handleEntryTab);
  body.addEventListener("keydown", handleEntryStatus);
  body.addEventListener("focusout", (e) => {
    if (e.target.closest && e.target.closest('input[data-field="status"]')) closeStatusMenu();
  });
  body.addEventListener("click", (e) => {
    const input = e.target.closest('input[data-field="status"]');
    if (input) openStatusMenu(input);
  });
  body.addEventListener("click", (e) => {
    const btn = e.target.closest(".entry-del");
    if (!btn) return;
    btn.closest("tr").remove();
    if (!body.children.length) addEntryRow();
  });
}

function entryCellInput(td) {
  if (!td) return null;
  return td.querySelector(".tag-compose") || td.querySelector("input");
}

let statusMenuEl = null;
let statusMenuInput = null;
let statusMenuIndex = 0;

function ensureStatusMenu() {
  if (statusMenuEl) return statusMenuEl;
  statusMenuEl = document.createElement("div");
  statusMenuEl.className = "status-menu";
  statusMenuEl.hidden = true;
  statusMenuEl.addEventListener("mousedown", (e) => {
    const option = e.target.closest(".status-option");
    if (!option) return;
    e.preventDefault();
    pickStatusOption(option.dataset.value);
  });
  document.body.appendChild(statusMenuEl);
  return statusMenuEl;
}

function highlightStatusOption(index) {
  const items = statusMenuEl.querySelectorAll(".status-option");
  if (!items.length) return;
  statusMenuIndex = (index + items.length) % items.length;
  items.forEach((el, i) => el.classList.toggle("active", i === statusMenuIndex));
  items[statusMenuIndex].scrollIntoView({ block: "nearest" });
}

function openStatusMenu(input) {
  const menu = ensureStatusMenu();
  statusMenuInput = input;
  menu.innerHTML = STATUS_OPTIONS.map((value) =>
    '<div class="status-option" data-value="' + escapeHtml(value) + '">' + escapeHtml(value) + "</div>").join("");
  highlightStatusOption(Math.max(0, STATUS_OPTIONS.indexOf(input.value)));
  menu.hidden = false;
  const rect = input.getBoundingClientRect();
  menu.style.minWidth = Math.max(Math.round(rect.width), 120) + "px";
  menu.style.left = Math.round(rect.left) + "px";
  menu.style.top = Math.round(rect.bottom + 6) + "px";
  const height = menu.offsetHeight;
  if (rect.bottom + 6 + height > window.innerHeight) {
    menu.style.top = Math.round(Math.max(8, rect.top - 6 - height)) + "px";
  }
}

function closeStatusMenu() {
  if (!statusMenuEl || statusMenuEl.hidden) return;
  statusMenuEl.hidden = true;
  statusMenuInput = null;
}

function pickStatusOption(value) {
  if (!statusMenuInput) return;
  statusMenuInput.value = value;
  closeStatusMenu();
  statusMenuInput.focus();
}

function handleEntryStatus(e) {
  const input = e.target.closest('input[data-field="status"]');
  if (!input) return;
  const opened = statusMenuEl && !statusMenuEl.hidden && statusMenuInput === input;
  if (e.key === "Enter") {
    e.preventDefault();
    if (opened) pickStatusOption(STATUS_OPTIONS[statusMenuIndex]);
    else openStatusMenu(input);
  } else if (e.key === "ArrowDown" || e.key === "ArrowUp") {
    e.preventDefault();
    if (!opened) openStatusMenu(input);
    else highlightStatusOption(statusMenuIndex + (e.key === "ArrowDown" ? 1 : -1));
  } else if (e.key === "Escape" && opened) {
    e.preventDefault();
    e.stopPropagation();
    closeStatusMenu();
  }
}

document.addEventListener("mousedown", (e) => {
  if (!statusMenuEl || statusMenuEl.hidden) return;
  if (e.target.closest(".status-menu") || e.target === statusMenuInput) return;
  closeStatusMenu();
});
window.addEventListener("resize", closeStatusMenu);
window.addEventListener("scroll", closeStatusMenu, true);

function handleEntryTab(e) {
  if (e.key !== "Tab" || e.shiftKey) return;
  const input = e.target.closest("input");
  if (!input) return;
  const tr = input.closest("tr");
  if (!tr) return;
  const cells = Array.from(tr.children).filter((td) => !td.querySelector(".entry-del"));
  const index = cells.indexOf(input.closest("td"));
  if (index < 0) return;
  let next = null;
  for (let i = index + 1; i < cells.length && !next; i += 1) next = entryCellInput(cells[i]);
  if (!next) next = tr.nextElementSibling ? entryCellInput(tr.nextElementSibling.children[0]) : null;
  if (!next) return;
  e.preventDefault();
  next.focus();
}

function addEntryRow() {
  const tr = document.createElement("tr");
  tr.innerHTML =
    '<td><input data-field="name" placeholder="必填"></td>' +
    '<td><input data-field="qty" type="number" min="0" step="1" placeholder="1"></td>' +
    '<td><input data-field="price" type="number" min="0" step="0.01" placeholder="0.00"></td>' +
    '<td><input data-field="status" placeholder="囤货中 / 部分已出 / 已卖出"></td>' +
    '<td><div class="tag-field tag-field-sm"><div class="tag-list"></div><input class="tag-compose" placeholder="、或回车"><input class="tag-store" data-field="ip"></div></td>' +
    '<td><div class="tag-field tag-field-sm"><div class="tag-list"></div><input class="tag-compose" placeholder="、或回车"><input class="tag-store" data-field="category"></div></td>' +
    '<td><input data-field="attribute" placeholder="官方 / 同人"></td>' +
    '<td><div class="tag-field tag-field-sm"><div class="tag-list"></div><input class="tag-compose" placeholder="、或回车"><input class="tag-store" data-field="role"></div></td>' +
    '<td><input data-field="entry_date" placeholder="2026-01-01"></td>' +
    '<td><input data-field="note"></td>' +
    '<td><button class="icon-btn entry-del" type="button" title="删除此行">×</button></td>';
  tr.querySelectorAll(".tag-field").forEach(initTagField);
  $("#entryBody").appendChild(tr);
  return tr;
}

function collectEntryRows() {
  const rows = [];
  $$("#entryBody tr").forEach((tr) => {
    const data = readEntryRow(tr);
    if (ENTRY_FIELDS.some((field) => data[field])) rows.push(data);
  });
  return rows;
}

function readEntryRow(tr) {
  const data = {};
  ENTRY_FIELDS.forEach((field) => {
    const el = tr.querySelector('[data-field="' + field + '"]');
    data[field] = el ? el.value.trim() : "";
  });
  return data;
}

const ENTRY_LABELS = {
  name: "谷子名称",
  qty: "数量",
  price: "价格",
  status: "状态",
  entry_date: "入库日期",
};

function isValidNumber(value) {
  return /^\d+(\.\d+)?$/.test(value.replace(/,/g, ""));
}

function normalizeEntryDate(value) {
  const m = String(value).trim().match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/);
  if (!m) return "";
  const year = Number(m[1]);
  const month = Number(m[2]);
  const day = Number(m[3]);
  const date = new Date(year, month - 1, day);
  if (date.getFullYear() !== year || date.getMonth() !== month - 1 || date.getDate() !== day) return "";
  return m[1] + "-" + String(month).padStart(2, "0") + "-" + String(day).padStart(2, "0");
}

function markEntryInvalid(tr, field) {
  const td = tr.children[ENTRY_FIELDS.indexOf(field)];
  if (!td) return;
  const el = td.querySelector(".tag-field") || td.querySelector("input, select");
  if (el) el.classList.add("cell-invalid");
}

function clearEntryInvalid(tr) {
  tr.querySelectorAll(".cell-invalid").forEach((el) => el.classList.remove("cell-invalid"));
}

function validateEntryTable() {
  const issues = [];
  $$("#entryBody tr").forEach((tr, index) => {
    clearEntryInvalid(tr);
    const data = readEntryRow(tr);
    if (!ENTRY_FIELDS.some((field) => data[field])) return;
    const add = (field, message) => {
      markEntryInvalid(tr, field);
      issues.push({ row: index + 1, field, message });
    };
    if (!data.name) add("name", "谷子名称必填");
    if (data.qty && !/^\d+$/.test(data.qty.replace(/,/g, ""))) add("qty", "数量需为非负整数");
    if (data.price && !isValidNumber(data.price)) add("price", "价格需为非负数字");
    if (data.status && STATUS_OPTIONS.indexOf(data.status) === -1) {
      add("status", "状态只能是囤货中 / 部分已出 / 已卖出");
    }
    if (data.entry_date && !normalizeEntryDate(data.entry_date)) add("entry_date", "入库日期格式应为 2026-01-01");
  });
  return issues;
}

function setEntryCell(tr, field, value) {
  const td = tr.children[ENTRY_FIELDS.indexOf(field)];
  if (!td) return;
  const store = td.querySelector(".tag-store");
  if (store) {
    const parts = String(value).split(/[、,，;；]/).map((s) => s.trim()).filter(Boolean);
    store.value = parts.join("、");
    refreshTagField(store);
    return;
  }
  const el = td.querySelector("input, select");
  if (el) el.value = String(value).trim();
}

function handleEntryPaste(e) {
  const target = e.target.closest("input, select");
  if (!target) return;
  const text = (e.clipboardData || window.clipboardData).getData("text");
  if (!text || !/[\t\n]/.test(text)) return;
  e.preventDefault();
  const lines = text.replace(/\r\n?/g, "\n").split("\n");
  while (lines.length && !lines[lines.length - 1].trim()) lines.pop();
  if (!lines.length) return;
  const grid = lines.map((line) => line.split("\t"));
  const first = (grid[0][0] || "").trim();
  if (first === "谷子名称" || first === "名称") grid.shift();
  if (!grid.length) return;

  const body = $("#entryBody");
  const sourceTr = target.closest("tr");
  const sourceTd = target.closest("td");
  const startRow = Array.prototype.indexOf.call(body.children, sourceTr);
  const startCol = Array.prototype.indexOf.call(sourceTr.children, sourceTd);
  if (startRow < 0 || startCol < 0) return;

  grid.forEach((cells, r) => {
    while (body.children.length <= startRow + r) addEntryRow();
    const tr = body.children[startRow + r];
    cells.forEach((value, c) => {
      const col = startCol + c;
      if (col >= ENTRY_FIELDS.length) return;
      setEntryCell(tr, ENTRY_FIELDS[col], value);
    });
  });
  validateEntryTable();
}

function handleEntryBlur(e) {
  const target = e.target.closest("input, select");
  if (!target) return;
  const tr = target.closest("tr");
  if (!tr) return;
  const dateEl = tr.querySelector('[data-field="entry_date"]');
  if (dateEl) {
    const iso = normalizeEntryDate(dateEl.value);
    if (iso) dateEl.value = iso;
  }
  validateEntryTable();
}

async function submitEntryRows() {
  const issues = validateEntryTable();
  if (issues.length) {
    const first = issues[0];
    toast("第 " + first.row + " 行" + ENTRY_LABELS[first.field] + "：" + first.message, "error");
    return;
  }
  const rows = collectEntryRows();
  if (!rows.length) {
    toast("请先填写至少一行", "error");
    return;
  }
  const btn = $("#submitEntryRows");
  btn.disabled = true;
  try {
    const data = await api("/api/import/rows", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ rows }),
    });
    state.preview = data;
    renderPreview(data);
    toast("已生成导入预览");
  } catch (e) {
    toast(e.message, "error");
  } finally {
    btn.disabled = false;
  }
}

/* ---------- IP / 角色 标签输入 ---------- */
const TAG_SEPARATORS = /[、,，]/;
const TAG_COLOR_COUNT = 6;

function initTagFields() {
  $$(".tag-field").forEach(initTagField);
}

function initTagField(wrap) {
  if (wrap.dataset.tagReady) return;
  wrap.dataset.tagReady = "1";
  const store = wrap.querySelector(".tag-store");
  const list = wrap.querySelector(".tag-list");
  const compose = wrap.querySelector(".tag-compose");
  if (!store || !list || !compose) return;

  const tags = () => store.value.split("、").map((s) => s.trim()).filter(Boolean);
  const render = () => {
    const values = tags();
    store.value = values.join("、");
    list.innerHTML = values.map((tag, index) =>
      '<span class="tag-chip ' + tagColor(tag) + '">' + escapeHtml(tag) +
      '<button type="button" class="tag-x" data-index="' + index + '" aria-label="移除">×</button></span>'
    ).join("");
  };
  const add = (raw) => {
    const parts = String(raw || "").split(TAG_SEPARATORS).map((s) => s.trim()).filter(Boolean);
    if (!parts.length) return;
    const values = tags();
    parts.forEach((part) => {
      if (values.indexOf(part) === -1) values.push(part);
    });
    store.value = values.join("、");
    render();
  };
  const commit = () => {
    if (!compose.value) return;
    add(compose.value);
    compose.value = "";
  };

  compose.addEventListener("input", () => {
    if (!TAG_SEPARATORS.test(compose.value)) return;
    const parts = compose.value.split(TAG_SEPARATORS);
    const rest = parts.pop();
    add(parts.join("、"));
    compose.value = rest;
  });
  compose.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      commit();
    } else if (e.key === "Backspace" && !compose.value) {
      const values = tags();
      if (!values.length) return;
      values.pop();
      store.value = values.join("、");
      render();
    }
  });
  compose.addEventListener("blur", commit);
  list.addEventListener("click", (e) => {
    const btn = e.target.closest(".tag-x");
    if (!btn) return;
    const values = tags();
    values.splice(Number(btn.dataset.index), 1);
    store.value = values.join("、");
    render();
  });
  wrap.addEventListener("click", (e) => {
    if (e.target === wrap || e.target === list) compose.focus();
  });

  wrap.refreshTagValues = render;
  render();
}

function tagColor(text) {
  let hash = 0;
  for (let i = 0; i < text.length; i += 1) hash = (hash * 31 + text.charCodeAt(i)) % 9973;
  return "tag-c" + (hash % TAG_COLOR_COUNT);
}

function refreshTagField(field) {
  const el = typeof field === "string" ? $(field) : field;
  const wrap = el && el.closest(".tag-field");
  if (wrap && wrap.refreshTagValues) wrap.refreshTagValues();
}

function setImportStatus(message, isError = false) {
  const el = $("#importStatus");
  if (!message) {
    el.hidden = true;
    el.textContent = "";
    return;
  }
  el.hidden = false;
  el.className = "import-status" + (isError ? " error" : "");
  el.textContent = message;
}

async function handleFile(file) {
  if (!/\.(zip|xlsx|xlsm)$/i.test(file.name)) {
    toast("仅支持 .zip 压缩包或 .xlsx 表格", "error");
    return;
  }
  setImportStatus('正在解析「' + file.name + '」并抽取图片，请稍候…');
  $("#previewWrap").hidden = true;
  const fd = new FormData();
  fd.append("file", file);
  try {
    const data = await api("/api/import/preview", { method: "POST", body: fd });
    state.preview = data;
    renderPreview(data);
    setImportStatus("");
  } catch (e) {
    setImportStatus(e.message, true);
  }
}

function renderPreview(data) {
  const wrap = $("#previewWrap");
  const summary = data.summary;
  const rows = data.rows.map((row) => {
    const thumbs = [];
    if (row.url1) thumbs.push('<div class="thumb"><img src="' + row.url1 + '" alt="" loading="lazy"></div>');
    if (row.url2) thumbs.push('<div class="thumb"><img src="' + row.url2 + '" alt="" loading="lazy"></div>');
    (row.urlExtra || []).forEach((u) => thumbs.push('<div class="thumb"><img src="' + u + '" alt="" loading="lazy"></div>'));
    if (!thumbs.length) thumbs.push('<div class="thumb"><span class="noimg">无图</span></div>');
    return '<tr class="' + (row.dup ? "dup" : "") + '">' +
      '<td><input type="checkbox" data-id="' + row.id + '"' + (row.dup ? "" : " checked") + "></td>" +
      "<td>" + row.row_no + "</td>" +
      '<td><div class="preview-thumbs">' + thumbs.join("") + "</div></td>" +
      "<td>" + escapeHtml(row.name) + "</td>" +
      "<td>" + (escapeHtml(row.ip) || "—") + "</td>" +
      "<td>" + (escapeHtml(row.category) || "—") + "</td>" +
      "<td>" + (escapeHtml(row.attribute) || "—") + "</td>" +
      "<td>" + (escapeHtml(row.role) || "—") + "</td>" +
      '<td class="num">' + row.qty + "</td>" +
      '<td class="num">' + money(row.price) + "</td>" +
      "<td>" + (escapeHtml(row.entry_date) || "—") + "</td>" +
      "<td>" + (row.dup ? '<span class="dup-tag">重复</span>' : '<span class="new-tag">新增</span>') + "</td>" +
    "</tr>";
  }).join("");

  wrap.innerHTML =
    '<div class="card preview-card">' +
      '<div class="preview-head">' +
        "<div>" +
          "<h2>导入预览</h2>" +
          '<p class="muted">文件：' + escapeHtml(data.filename) + " · 共 " + summary.total + " 行，其中重复 " +
            summary.duplicates + " 行" + (summary.no_image ? "，无图 " + summary.no_image + " 行" : "") + "</p>" +
        "</div>" +
        '<div class="preview-actions">' +
          '<button class="btn ghost sm" data-sel="all">全选</button>' +
          '<button class="btn ghost sm" data-sel="nondup">仅选非重复</button>' +
          '<button class="btn ghost sm" data-sel="invert">反选</button>' +
          '<button class="btn ghost sm" id="cancelImport">取消</button>' +
          '<button class="btn primary sm" id="commitBtn">追加所选</button>' +
        "</div>" +
      "</div>" +
      (summary.duplicates
        ? '<div class="dup-banner">检测到 ' + summary.duplicates + ' 行与现有藏品同名（黄色行），默认未勾选；如需仍然追加，请手动勾选。</div>'
        : "") +
      '<div class="table-card">' +
        '<div class="table-scroll">' +
        '<table class="preview-table">' +
          "<thead><tr><th></th><th>行号</th><th>图片</th><th>谷子名称</th><th>IP</th><th>分类</th><th>属性</th><th>角色</th>" +
          '<th class="num">数量</th><th class="num">价格</th><th>入库日期</th><th>判定</th></tr></thead>' +
          '<tbody id="previewBody">' + rows + "</tbody>" +
        "</table>" +
        "</div>" +
      "</div>" +
      '<div class="preview-foot"><span id="selCount"></span><span>追加不会覆盖现有数据</span></div>' +
    "</div>";

  wrap.hidden = false;
  bindPreviewEvents();
  updateSelCount();
  wrap.scrollIntoView({ behavior: "smooth", block: "start" });
}

function bindPreviewEvents() {
  const wrap = $("#previewWrap");
  wrap.onchange = (e) => {
    if (e.target.matches('input[type="checkbox"][data-id]')) updateSelCount();
  };
  wrap.onclick = (e) => {
    const sel = e.target.closest("[data-sel]");
    if (sel) {
      const boxes = $$("#previewBody input[type=checkbox]");
      if (sel.dataset.sel === "all") boxes.forEach((cb) => { cb.checked = true; });
      if (sel.dataset.sel === "invert") boxes.forEach((cb) => { cb.checked = !cb.checked; });
      if (sel.dataset.sel === "nondup") {
        boxes.forEach((cb) => { cb.checked = !cb.closest("tr").classList.contains("dup"); });
      }
      updateSelCount();
      return;
    }
    if (e.target.id === "commitBtn") commitImport();
    if (e.target.id === "cancelImport") cancelPreview();
  };
}

function selectedIds() {
  return $$("#previewBody input[type=checkbox]:checked").map((cb) => Number(cb.dataset.id));
}

function updateSelCount() {
  const n = selectedIds().length;
  const el = $("#selCount");
  if (el) el.textContent = "已选择 " + n + " 行";
  const btn = $("#commitBtn");
  if (btn) btn.disabled = n === 0;
}

async function commitImport() {
  if (!state.preview) return;
  const ids = selectedIds();
  if (!ids.length) { toast("请至少选择一行", "error"); return; }
  const btn = $("#commitBtn");
  btn.disabled = true;
  try {
    const data = await api("/api/import/commit", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ token: state.preview.token, row_ids: ids }),
    });
    toast("已追加 " + data.inserted + " 条藏品");
    state.preview = null;
    $("#previewWrap").hidden = true;
    $("#previewWrap").innerHTML = "";
    await Promise.all([loadItems(), loadMeta()]);
    switchTab("library");
  } catch (e) {
    toast(e.message, "error");
    btn.disabled = false;
  }
}

function cancelPreview() {
  state.preview = null;
  $("#previewWrap").hidden = true;
  $("#previewWrap").innerHTML = "";
  setImportStatus("");
}
