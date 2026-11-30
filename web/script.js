// 全局状态
let wsplit_recommended = null;
let lastOutputPath = "";
let lastRelayPath = "";
let cachedLogDir = "";
let sessionCompletedCount = 0;
let currentViewId = "dashboard";
let dragDepth = 0;
const runningTasks = new Set();

const PRIMARY_INPUT_BY_VIEW = {
  p2w: "p2w-path",
  rmblank: "rmblank-path",
  pdfclean: "pdfclean-path",
  pdfreplace: "pdfreplace-target",
  split: "split-path",
  wsplit: "wsplit-path",
  wmerge: "wmerge-dir",
  unlock: "unlock-path",
  comp: "comp-path",
  ocr: "ocr-path",
  i2p: "i2p-path",
  w2p: "w2p-path",
  p2i: "p2i-path",
  inv: "inv-path",
  diff: "diff-f1",
};

const PERSISTED_FIELD_IDS = [
  "p2w-mode",
  "p2w-dpi",
  "split-mode",
  "split-val",
  "comp-size",
  "comp-unit",
  "comp-smart",
  "unlock-empty",
  "unlock-suffix",
  "unlock-retry",
  "unlock-mode",
  "w2p-doc",
  "w2p-xls",
  "w2p-pdfa",
  "p2i-edge",
  "p2i-q",
  "inv-rec",
  "diff-strict",
  "pdfreplace-recursive",
  "pdfreplace-source-folder-mode",
];

const TASK_LABELS = {
  p2w: "PDF 提取 Word",
  rmblank: "空白页智能清理",
  pdfclean: "扫描件去黑边",
  pdfreplace: "PDF 精准换页",
  split: "PDF 精准拆分",
  wsplit: "Word 目录拆解",
  wmerge: "Word 批量合并",
  unlock: "PDF 权限解密",
  comp: "文档极限瘦身",
  ocr: "PDF OCR 增强",
  i2p: "图像转 PDF",
  w2p: "Office 转 PDF",
  p2i: "PDF 转图片",
  inv: "发票自动提取",
  diff: "文档差异比对",
};

const REQUIRED_PATH_FIELDS = {
  p2w: ["p2w-path"],
  rmblank: ["rmblank-path"],
  pdfclean: ["pdfclean-path"],
  pdfreplace: ["pdfreplace-target", "pdfreplace-source"],
  split: ["split-path"],
  wsplit: ["wsplit-path", "wsplit-out"],
  wmerge: ["wmerge-dir"],
  unlock: ["unlock-path"],
  comp: ["comp-path"],
  ocr: ["ocr-path"],
  i2p: ["i2p-path"],
  w2p: ["w2p-path"],
  p2i: ["p2i-path"],
  inv: ["inv-path"],
  diff: ["diff-f1", "diff-f2"],
};

const VIEW_META = {
  dashboard: ["运行概览", "百宝箱引擎状态、快捷入口与运行诊断", ["全离线处理", "原文件防覆盖保护"]],
  rmblank: ["空白页智能清理", "自动识别并安全清理 Word / PDF 空白页面", ["Word / PDF", "自动独立备份"]],
  pdfclean: ["扫描件去黑边", "基于 OpenCV 轮廓分析智能识别并遮盖扫描仪黑边", ["PDF 扫描件", "边界不确定自动保底"]],
  pdfreplace: ["PDF 精准换页", "指定页码或按文件名映射替换，自动保留目录与内链", ["支持批量", "保留书签与链接"]],
  p2w: ["PDF 提取 Word", "支持可编辑排版还原与纯图高保真双模式", ["单文件 / 文件夹", "防覆盖安全输出"]],
  split: ["PDF 精准拆分", "定长拆分、平均拆分与精准页码范围提取", ["五级容错打开", "独立输出目录"]],
  wsplit: ["Word 目录拆解", "极速扫描大纲标题层级并一键无损拆分为独立文档", ["保留排版样式", "推荐层级自动定位"]],
  wmerge: ["Word 批量合并", "按自然数字顺序批量合并多个 Word 文档", ["自然排序", "禁用宏安全模式"]],
  unlock: ["PDF 权限解密", "子进程隔离执行，安全解除打印、复制及编辑限制", ["支持批量", "独立进程隔离"]],
  comp: ["文档极限瘦身", "按单图清晰度智能分级压缩，高清多压、低清保护", ["PDF / Word", "智能分级 + 防膨胀"]],
  ocr: ["PDF OCR 增强", "离线中英文强制 OCR，生成透明可搜索文本层", ["Tesseract 本地", "自动跳过已识别"]],
  i2p: ["图像转 PDF", "按自然数字顺序合并图片生成高保真 PDF", ["支持 7 种格式", "透明 PNG 补白"]],
  w2p: ["Office 转 PDF", "调用本地 Office 原生引擎批量导出 Word / Excel", ["Word / Excel", "支持 PDF/A"]],
  p2i: ["PDF 转图片", "遵循裁剪框与旋转角度精准渲染为高清 JPG", ["真实 DPI 写入", "独立目录输出"]],
  inv: ["发票自动提取", "解析电子发票与 OCR 扫描件并去重汇总为 Excel", ["支持红字负发票", "自动去重"]],
  diff: ["文档差异比对", "深度比对 Word 段落表格或 Excel 数值与公式差异", ["Word / Excel", "公式纯文本安全输出"]],
};

// ==================== pywebview API 桥接 ====================
let pyApiReadyResolve = null;
const pyApiReady = new Promise((resolve) => {
  pyApiReadyResolve = resolve;
  if (window.pywebview && window.pywebview.api) {
    resolve(window.pywebview.api);
  }
});

window.addEventListener(
  "pywebviewready",
  () => {
    if (pyApiReadyResolve) {
      pyApiReadyResolve(window.pywebview.api);
    }
    refreshSystemStatus();
  },
  { once: true }
);

async function getApi() {
  if (window.pywebview && window.pywebview.api) {
    return window.pywebview.api;
  }
  return await pyApiReady;
}

async function invoke(funcName, ...args) {
  const api = await getApi();
  if (!api || typeof api.invoke !== "function") {
    throw new Error("桌面桥接尚未就绪");
  }
  return await api.invoke(funcName, args, {});
}

// ==================== Toast 通知系统 ====================
function showToast(message, type = "info") {
  const container = document.getElementById("toast-container");
  if (!container) return;

  const icons = {
    success: "✓",
    error: "✕",
    info: "i",
    warning: "!",
  };

  while (container.childElementCount >= 5) {
    container.removeChild(container.firstElementChild);
  }

  const toast = document.createElement("div");
  toast.className = `toast ${type}`;

  const icon = document.createElement("span");
  icon.className = "toast-icon";
  icon.textContent = icons[type] || icons.info;

  const text = document.createElement("span");
  text.className = "toast-message";
  text.textContent = message;

  toast.appendChild(icon);
  toast.appendChild(text);
  container.appendChild(toast);

  setTimeout(() => {
    if (toast.parentNode) toast.remove();
  }, 4000);
}

// ==================== 终端日志输出 ====================
function classifyLogLine(msg) {
  const text = String(msg || "");
  if (text.includes("[√]") || text.includes("[✓]") || text.includes("✅")) {
    return "log-success";
  }
  if (text.includes("[x]") || text.includes("❌") || text.includes("[致命异常]") || text.includes("[!] 引擎返回失败")) {
    return "log-error";
  }
  if (text.includes("⚠️") || text.includes("[!]") || text.includes("[部分完成]")) {
    return "log-warn";
  }
  if (text.includes("⏳") || text.includes("[心跳]")) {
    return "log-heartbeat";
  }
  return "";
}

function update_terminal(msg, notificationType) {
  const term = document.getElementById("terminal");
  if (term) {
    const div = document.createElement("div");
    const cls = classifyLogLine(msg);
    div.className = cls ? `log-line ${cls}` : "log-line";
    div.textContent = `[${new Date().toLocaleTimeString()}] ${msg}`;
    term.appendChild(div);
    while (term.childElementCount > 1000) {
      term.removeChild(term.firstElementChild);
    }
    term.scrollTop = term.scrollHeight;
  }

  // 仅当显式指定 notificationType 时弹出 Toast，避免批量任务刷屏弹窗
  if (notificationType) {
    showToast(String(msg || "").replace(/^\[[^\]]+\]\s*/, "").trim(), notificationType);
  }
}

window.update_terminal = update_terminal;

function clearTerminalLogs() {
  const term = document.getElementById("terminal");
  if (!term) return;
  term.innerHTML = "";
  update_terminal("[✓] 日志面板已清空。");
}

async function copyTerminalLogs() {
  const term = document.getElementById("terminal");
  if (!term) return;
  const text = Array.from(term.children)
    .map((el) => el.textContent)
    .join("\n");
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
      showToast("日志已复制到剪贴板", "success");
    } else {
      const ta = document.createElement("textarea");
      ta.value = text;
      document.body.appendChild(ta);
      ta.select();
      document.execCommand("copy");
      ta.remove();
      showToast("日志已复制到剪贴板", "success");
    }
  } catch (err) {
    console.error(err);
    showToast("复制日志失败", "error");
  }
}

function cycleTerminalSize() {
  const box = document.getElementById("terminal-container");
  const btn = document.getElementById("term-size-btn");
  if (!box || !btn) return;
  if (box.classList.contains("expanded")) {
    box.classList.remove("expanded");
    box.classList.add("collapsed");
    btn.textContent = "恢复";
  } else if (box.classList.contains("collapsed")) {
    box.classList.remove("collapsed");
    btn.textContent = "展开";
  } else {
    box.classList.add("expanded");
    btn.textContent = "收起";
  }
}

// ==================== 进度条 & 任务停止 ====================
function update_progress(current, total, text) {
  const wrap = document.getElementById("progress-bar-wrap");
  const fill = document.getElementById("progress-fill");
  const pctEl = document.getElementById("progress-pct");
  const lblEl = document.getElementById("progress-label");
  if (!wrap || !fill || !pctEl || !lblEl) return;

  if (!total || total <= 0) {
    wrap.classList.remove("visible");
    fill.style.width = "0%";
    pctEl.textContent = "0%";
    return;
  }

  const ratio = Math.max(0, Math.min(1, Number(current || 0) / Number(total)));
  const pct = Math.round(ratio * 100);
  wrap.classList.add("visible");
  fill.style.width = `${pct}%`;
  pctEl.textContent = `${pct}%`;
  if (text) lblEl.textContent = text;
}

window.update_progress = update_progress;

async function cancelActiveTask() {
  const btn = document.getElementById("stop-task-btn");
  if (btn) {
    btn.disabled = true;
    btn.textContent = "正在停止...";
  }
  try {
    await invoke("cancel_current_task");
    showToast("已发送停止指令，等待当前步骤安全退出", "warning");
  } catch (err) {
    console.error(err);
    showToast("发送停止指令失败", "error");
  } finally {
    setTimeout(() => {
      if (btn) {
        btn.disabled = false;
        btn.textContent = "停止任务";
      }
    }, 1500);
  }
}

// ==================== 结果横幅、打开输出 & 一键接力 ====================
function showResultBanner(status, message, openPath, relayPath = "") {
  const banner = document.getElementById("result-banner");
  const badge = document.getElementById("result-banner-badge");
  const msgEl = document.getElementById("result-banner-msg");
  const openBtn = document.getElementById("result-open-btn");
  const relaySel = document.getElementById("result-relay-select");
  if (!banner || !badge || !msgEl || !openBtn) return;

  const visualStatus = status === "cancelled" ? "partial" : status;
  banner.className = `result-banner visible ${visualStatus}`;
  badge.textContent =
    status === "success" ? "已完成" :
    status === "partial" ? "部分完成" :
    status === "cancelled" ? "已中止" : "失败";
  msgEl.textContent = message || "";
  msgEl.title = message || "";

  lastOutputPath = openPath || "";
  lastRelayPath = relayPath || "";
  openBtn.style.display = lastOutputPath ? "inline-flex" : "none";
  if (relaySel) {
    relaySel.value = "";
    relaySel.style.display = lastRelayPath && status !== "error" ? "inline-block" : "none";
  }
}

function relayOutputToTool(selectEl) {
  const targetView = selectEl?.value;
  if (!targetView || !lastRelayPath) return;
  const inputId = PRIMARY_INPUT_BY_VIEW[targetView];
  if (!inputId) return;

  const navItem = document.querySelector(`.nav-item[data-view="${targetView}"]`);
  switchView(targetView, navItem);
  const inputEl = document.getElementById(inputId);
  if (inputEl) {
    inputEl.value = lastRelayPath;
    inspectPathForInput(inputId, lastRelayPath);
    if (targetView === "wsplit") {
      analyzeWordOutlinePath(lastRelayPath);
    }
  }
  selectEl.value = "";
  showToast(`已将输出带入「${TASK_LABELS[targetView] || targetView}」`, "info");
}

function hideResultBanner() {
  const banner = document.getElementById("result-banner");
  if (banner) banner.classList.remove("visible");
}

async function openLastOutput() {
  if (!lastOutputPath) return;
  try {
    const res = await invoke("open_path", lastOutputPath);
    if (res && res.status === "error") {
      showToast(res.msg || "无法打开输出目录", "error");
    }
  } catch (err) {
    console.error(err);
    showToast("无法打开输出目录", "error");
  }
}

async function openLogsDir() {
  if (!cachedLogDir) {
    await refreshSystemStatus();
  }
  if (!cachedLogDir) {
    showToast("未获取到日志目录路径", "warning");
    return;
  }
  try {
    const res = await invoke("open_path", cachedLogDir);
    if (res && res.status === "error") {
      showToast(res.msg || "日志目录尚未生成", "info");
    }
  } catch (err) {
    console.error(err);
    showToast("打开日志目录失败", "error");
  }
}

// ==================== 系统状态与运行环境自检 ====================
async function refreshSystemStatus() {
  if (!window.pywebview || !window.pywebview.api) return;
  try {
    const res = await invoke("get_system_status");
    const data = res && res.data ? res.data : null;
    if (!data) return;

    if (data.version) {
      const vEl = document.getElementById("app-version");
      if (vEl) vEl.textContent = `v${data.version}`;
    }
    if (data.log_dir) {
      cachedLogDir = data.log_dir;
    }

    const runtimes = data.runtimes || {};
    ["office", "ghostscript", "pymupdf", "ocr"].forEach((key) => {
      const info = runtimes[key];
      if (!info) return;
      const dot = document.getElementById(`rt-dot-${key}`);
      const desc = document.getElementById(`rt-desc-${key}`);
      if (dot) {
        dot.classList.remove("ok", "warn");
        dot.classList.add(info.ok ? "ok" : "warn");
      }
      if (desc) {
        desc.textContent = info.detail || (info.ok ? "已就绪" : "未检测到");
      }
    });
  } catch (err) {
    console.error("Failed to fetch system status:", err);
  }
}

function updateGlobalRunningState() {
  const bar = document.getElementById("sys-status-bar");
  const textEl = document.getElementById("sys-status-text");
  const countEl = document.getElementById("sys-status-count");

  document.querySelectorAll(".nav-item[data-view]").forEach((el) => {
    const v = el.getAttribute("data-view");
    el.classList.toggle("is-running", runningTasks.has(v));
  });

  if (!bar || !textEl || !countEl) return;
  if (runningTasks.size > 0) {
    bar.classList.add("busy");
    textEl.textContent = "引擎任务执行中";
    countEl.textContent = `${runningTasks.size} 进行中`;
  } else {
    bar.classList.remove("busy");
    textEl.textContent = "本地引擎已就绪";
    countEl.textContent = "15 工具";
  }
}

// ==================== 主题与搜索 ====================
function applyTheme(theme) {
  const isLight = theme === "light";
  document.body.classList.toggle("theme-light", isLight);
  const btn = document.getElementById("theme-toggle-btn");
  if (btn) btn.textContent = isLight ? "深色模式" : "浅色模式";
  try {
    localStorage.setItem("qq_toolbox_theme", isLight ? "light" : "dark");
  } catch (_) {}
}

function toggleTheme() {
  const isLight = document.body.classList.contains("theme-light");
  applyTheme(isLight ? "dark" : "light");
}

function filterSidebarTools(query) {
  const q = String(query || "").trim().toLowerCase();
  const items = document.querySelectorAll("#nav-menu .nav-item");
  items.forEach((item) => {
    if (!q) {
      item.classList.remove("hidden-by-search");
      return;
    }
    const label = (item.querySelector(".nav-label")?.textContent || "").toLowerCase();
    const keywords = (item.getAttribute("data-keywords") || "").toLowerCase();
    const matched = label.includes(q) || keywords.includes(q);
    item.classList.toggle("hidden-by-search", !matched);
  });
}

// ==================== 视图切换 & 表单联动 ====================
function switchView(viewId, element) {
  currentViewId = viewId;
  document.querySelectorAll(".tool-view").forEach((v) => v.classList.remove("active"));
  document.querySelectorAll(".nav-item").forEach((i) => i.classList.remove("active"));

  const targetView = document.getElementById("view-" + viewId);
  if (targetView) {
    targetView.classList.add("active");
    if (element) {
      element.classList.add("active");
    } else {
      const navItem = document.querySelector(`.nav-item[data-view="${viewId}"]`);
      if (navItem) navItem.classList.add("active");
    }
  }

  const meta = VIEW_META[viewId];
  if (meta) {
    const titleEl = document.getElementById("page-title");
    const subtitleEl = document.getElementById("page-subtitle");
    const tagsEl = document.getElementById("page-tags");
    if (titleEl) titleEl.textContent = meta[0];
    if (subtitleEl) subtitleEl.textContent = meta[1];
    if (tagsEl && Array.isArray(meta[2])) {
      tagsEl.innerHTML = meta[2].map((t) => `<span class="tag-chip">${t}</span>`).join("");
    }
  }
}

function openDashboardTool(viewId) {
  const navItem = document.querySelector(`.nav-item[data-view="${viewId}"]`);
  switchView(viewId, navItem);
}

function toggleSplitInputs() {
  const mode = document.getElementById("split-mode")?.value;
  const valWrap = document.getElementById("split-val-wrap");
  const valLabel = document.getElementById("split-val-label");
  const rangeWrap = document.getElementById("split-range-wrap");
  if (!valWrap || !rangeWrap) return;
  if (mode === "extract") {
    valWrap.style.display = "none";
    rangeWrap.style.display = "inline-flex";
  } else {
    valWrap.style.display = "inline-flex";
    rangeWrap.style.display = "none";
    if (valLabel) {
      valLabel.textContent = mode === "split_avg" ? "拆分份数" : "每份页数";
    }
  }
}

function syncP2WModeUI() {
  const mode = document.getElementById("p2w-mode")?.value;
  const dpiWrap = document.getElementById("p2w-dpi-wrap");
  const hint = document.getElementById("p2w-mode-hint");
  const isImage = mode === "image";
  if (dpiWrap) dpiWrap.style.display = isImage ? "inline-flex" : "none";
  if (hint) {
    hint.textContent = isImage
      ? "推荐 150 ~ 200 DPI，兼顾清晰度与文件体积"
      : "可编辑模式自动解析矢量文本，无需设定 DPI";
  }
}

function syncPdfReplaceUI() {
  const autoName = document.getElementById("pdfreplace-auto-name")?.checked;
  const pagesInput = document.getElementById("pdfreplace-pages");
  if (!pagesInput) return;
  pagesInput.disabled = Boolean(autoName);
  pagesInput.placeholder = autoName
    ? "已开启文件名识别，将自动解析替换来源文件名中的页码"
    : "例如 1、3,5 或 5-7；开启文件名识别时自动留空";
}

function setCompressPreset(size, unit) {
  const sizeEl = document.getElementById("comp-size");
  const unitEl = document.getElementById("comp-unit");
  if (sizeEl) sizeEl.value = String(size);
  if (unitEl) unitEl.value = unit;
  savePreferences();
}

function togglePasswordVisibility(inputId, btnEl) {
  const el = document.getElementById(inputId);
  if (!el) return;
  const isPwd = el.type === "password";
  el.type = isPwd ? "text" : "password";
  if (btnEl) btnEl.textContent = isPwd ? "隐藏" : "显示";
}

function clearField(id) {
  const el = document.getElementById(id);
  if (el) el.value = "";
  const metaEl = document.getElementById(`meta-${id}`);
  if (metaEl) {
    metaEl.textContent = "";
    metaEl.classList.remove("visible", "warn");
  }
}

// ==================== 文件元数据秒览 ====================
async function inspectPathForInput(inputId, pathStr) {
  const metaEl = document.getElementById(`meta-${inputId}`);
  if (!metaEl) return;
  if (!pathStr || !window.pywebview || !window.pywebview.api) {
    metaEl.classList.remove("visible", "warn");
    return;
  }
  try {
    const res = await invoke("inspect_path", pathStr);
    const info = res && res.data ? res.data : null;
    if (!info || !info.summary) {
      metaEl.classList.remove("visible", "warn");
      return;
    }
    metaEl.textContent = info.summary;
    metaEl.classList.add("visible");
    metaEl.classList.toggle("warn", Boolean(info.needs_pass || info.encrypted));

    if (inputId === "split-path" && info.pages) {
      const startEl = document.getElementById("split-start");
      const endEl = document.getElementById("split-end");
      if (startEl) {
        startEl.max = String(info.pages);
        if (Number(startEl.value) > info.pages) startEl.value = "1";
      }
      if (endEl) {
        endEl.max = String(info.pages);
        if (!endEl.value || Number(endEl.value) === 1 || Number(endEl.value) > info.pages) {
          endEl.value = String(info.pages);
        }
      }
    }
  } catch (err) {
    metaEl.classList.remove("visible", "warn");
  }
}

// ==================== 拖放文件接收 ====================
function hide_drop_overlay() {
  dragDepth = 0;
  const overlay = document.getElementById("drop-overlay");
  if (overlay) overlay.classList.remove("visible");
}

window.hide_drop_overlay = hide_drop_overlay;

function handle_dropped_paths(paths) {
  hide_drop_overlay();
  if (!Array.isArray(paths) || paths.length === 0) return;
  const first = String(paths[0] || "").trim();
  if (!first) return;

  // 若当前在概览页，按扩展名自动跳转至最常用的对应工具
  let targetView = currentViewId;
  if (targetView === "dashboard") {
    const lower = first.toLowerCase();
    if (lower.endsWith(".pdf")) targetView = "comp";
    else if (lower.endsWith(".docx") || lower.endsWith(".doc")) targetView = "w2p";
    else if (lower.endsWith(".xlsx") || lower.endsWith(".xls")) targetView = "w2p";
    else targetView = "comp";
    const navItem = document.querySelector(`.nav-item[data-view="${targetView}"]`);
    switchView(targetView, navItem);
  }

  const inputId = PRIMARY_INPUT_BY_VIEW[targetView];
  if (!inputId) return;

  // 若是 diff 页面且主路径已填、第二个路径空着，自动填进修改后文件
  let resolvedId = inputId;
  if (targetView === "diff" && document.getElementById("diff-f1")?.value.trim() && !document.getElementById("diff-f2")?.value.trim()) {
    resolvedId = "diff-f2";
  }

  const el = document.getElementById(resolvedId);
  if (el) {
    el.value = first;
    inspectPathForInput(resolvedId, first);
    showToast(`已拖入: ${first.split(/[\\/]/).pop()}`, "info");
    if (targetView === "wsplit") {
      analyzeWordOutlinePath(first);
    }
  }
}

window.handle_dropped_paths = handle_dropped_paths;

// ==================== 偏好持久化 ====================
function savePreferences() {
  try {
    const data = {};
    PERSISTED_FIELD_IDS.forEach((id) => {
      const el = document.getElementById(id);
      if (!el) return;
      data[id] = el.type === "checkbox" ? el.checked : el.value;
    });
    localStorage.setItem("qq_toolbox_prefs_v1", JSON.stringify(data));
  } catch (_) {}
}

function loadPreferences() {
  try {
    const raw = localStorage.getItem("qq_toolbox_prefs_v1");
    if (!raw) return;
    const data = JSON.parse(raw);
    if (!data || typeof data !== "object") return;
    PERSISTED_FIELD_IDS.forEach((id) => {
      if (!(id in data)) return;
      const el = document.getElementById(id);
      if (!el) return;
      if (el.type === "checkbox") el.checked = Boolean(data[id]);
      else if (data[id] !== undefined && data[id] !== null) el.value = String(data[id]);
    });
  } catch (_) {}
}

// ==================== 文件 / 文件夹选择 ====================
async function selectFile(id, fileFilter = "") {
  try {
    let p = fileFilter ? await invoke("ask_file", fileFilter) : await invoke("ask_file");
    if (p && typeof p === "object" && p.data) {
      p = p.data;
    }
    if (p && typeof p === "string") {
      document.getElementById(id).value = p;
      showToast(`已选择: ${p.split(/[\\/]/).pop()}`, "info");
      inspectPathForInput(id, p);
    }
  } catch (err) {
    console.error(err);
    showToast("选择文件失败", "error");
  }
}

async function selectFolder(id) {
  try {
    let p = await invoke("ask_folder");
    if (p && typeof p === "object" && p.data) {
      p = p.data;
    }
    if (p && typeof p === "string") {
      document.getElementById(id).value = p;
      showToast(`已选择目录: ${p.split(/[\\/]/).pop()}`, "info");
      inspectPathForInput(id, p);
    }
  } catch (err) {
    console.error(err);
    showToast("选择文件夹失败", "error");
  }
}

// ==================== Word 拆分大纲分析 ====================
async function analyzeWordOutlinePath(p) {
  try {
    let linkage = await invoke("handle_file_selection", p);
    if (linkage && linkage.data) {
      linkage = linkage.data;
    }
    if (linkage && linkage.out_dir) {
      document.getElementById("wsplit-out").value = linkage.out_dir;
    }

    const statusLbl = document.getElementById("wsplit-status");
    const levelCb = document.getElementById("wsplit-level");

    if (statusLbl) {
      statusLbl.textContent = "正在分析大纲...";
      statusLbl.style.color = "var(--accent)";
    }
    if (levelCb) {
      levelCb.innerHTML = "<option>分析中...</option>";
    }

    let rawRes = await invoke("get_word_outline", p);
    const scanRes = rawRes && rawRes.data && rawRes.data.options ? rawRes.data : rawRes;
    const isOk = (rawRes?.status === "success") && (scanRes?.status !== "error");

    if (scanRes && Array.isArray(scanRes.options) && scanRes.options.length > 0 && isOk) {
      levelCb.innerHTML = "";
      scanRes.options.forEach((opt) => {
        const el = document.createElement("option");
        el.value = opt;
        el.textContent = opt;
        if (scanRes.recommended && opt.startsWith(`级别 ${scanRes.recommended} `)) {
          el.selected = true;
        }
        levelCb.appendChild(el);
      });

      if (statusLbl) {
        statusLbl.textContent = scanRes.status_text || "大纲分析完成";
        statusLbl.style.color = "var(--emerald)";
      }
      wsplit_recommended = scanRes.recommended;
      showToast(`已识别大纲：${scanRes.status_text || "就绪"}`, "success");
    } else {
      wsplit_recommended = null;
      if (statusLbl) {
        statusLbl.textContent = scanRes?.status_text || "未识别到有效标题级别";
        statusLbl.style.color = "var(--rose)";
      }
      if (levelCb) {
        levelCb.innerHTML = "<option value='手动尝试 1 级'>手动尝试 1 级</option>";
      }
      showToast("未识别到标准大纲标题，请检查文档样式", "warning");
    }
  } catch (err) {
    const statusLbl = document.getElementById("wsplit-status");
    if (statusLbl) {
      statusLbl.textContent = "引擎通讯失败";
      statusLbl.style.color = "var(--rose)";
    }
    console.error(err);
    showToast("Word 大纲分析失败", "error");
  }
}

async function selectWordFileForSplit(id) {
  try {
    let p = await invoke("ask_file", "word");
    if (p && typeof p === "object" && p.data) {
      p = p.data;
    }
    if (!p || typeof p !== "string") return;

    document.getElementById(id).value = p;
    inspectPathForInput(id, p);
    await analyzeWordOutlinePath(p);
  } catch (err) {
    console.error(err);
    showToast("选择 Word 文件失败", "error");
  }
}

// ==================== 输出路径推断 ====================
function resolveExplicitOutputPath(res) {
  if (res && res.data) {
    if (typeof res.data === "string" && res.data.trim()) return res.data.trim();
    if (typeof res.data === "object") {
      if (res.data.output_path) return String(res.data.output_path);
      if (res.data.output_dir) return String(res.data.output_dir);
    }
  }
  return "";
}

function resolveOpenPath(type, res) {
  const explicit = resolveExplicitOutputPath(res);
  if (explicit) return explicit;
  const fallbackField = (REQUIRED_PATH_FIELDS[type] || [])[0];
  if (fallbackField) {
    const val = document.getElementById(fallbackField)?.value?.trim();
    if (val) return val;
  }
  return "";
}

// ==================== 核心任务分发器 ====================
async function execTask(type, btnElement) {
  if (runningTasks.size > 0) {
    showToast("当前已有任务正在运行，请等待完成或先点击「停止任务」", "warning");
    return;
  }

  const requiredPaths = REQUIRED_PATH_FIELDS[type] || [];
  if (requiredPaths.some((id) => !document.getElementById(id)?.value.trim())) {
    showToast("请先选择此工具所需的文件或文件夹", "warning");
    return;
  }

  let originalText = "执行任务";
  if (btnElement) {
    originalText = btnElement.textContent;
    btnElement.disabled = true;
    btnElement.innerHTML = `<span class="loading-spinner"></span> 引擎运转中...`;
    btnElement.style.cursor = "wait";
  }

  const taskLabel = TASK_LABELS[type] || type;
  runningTasks.add(type);
  updateGlobalRunningState();
  update_terminal(`[*] 正在启动「${taskLabel}」核心引擎...`);

  let res = null;
  const taskStartedAt = Date.now();
  const uiHeartbeatTimer = setInterval(() => {
    const elapsed = Math.floor((Date.now() - taskStartedAt) / 1000);
    update_terminal(`[心跳] ${taskLabel} 仍在运行... 已耗时 ${elapsed}s`);
  }, 10000);

  try {
    if (type === "p2w") {
      res = await invoke(
        "run_pdf2word",
        document.getElementById("p2w-path").value,
        document.getElementById("p2w-mode").value,
        document.getElementById("p2w-dpi").value
      );
    } else if (type === "rmblank") {
      res = await invoke("run_rm_blank", document.getElementById("rmblank-path").value);
    } else if (type === "pdfclean") {
      res = await invoke("run_pdf_cleaner", document.getElementById("pdfclean-path").value);
    } else if (type === "pdfreplace") {
      res = await invoke(
        "run_pdf_replace",
        document.getElementById("pdfreplace-target").value,
        document.getElementById("pdfreplace-pages").value,
        document.getElementById("pdfreplace-source").value,
        document.getElementById("pdfreplace-source-pages").value,
        document.getElementById("pdfreplace-recursive").checked,
        document.getElementById("pdfreplace-auto-name").checked,
        document.getElementById("pdfreplace-source-folder-mode").value
      );
    } else if (type === "split") {
      const val = document.getElementById("split-val").value;
      const startPage = document.getElementById("split-start")?.value || 1;
      const endPage = document.getElementById("split-end")?.value || 1;
      res = await invoke(
        "run_split",
        document.getElementById("split-path").value,
        document.getElementById("split-mode").value,
        val,
        val,
        startPage,
        endPage
      );
    } else if (type === "wsplit") {
      res = await invoke(
        "run_word_split",
        document.getElementById("wsplit-path").value,
        document.getElementById("wsplit-out").value,
        document.getElementById("wsplit-level").value,
        wsplit_recommended
      );
    } else if (type === "wmerge") {
      res = await invoke(
        "run_word_merge",
        document.getElementById("wmerge-dir").value,
        document.getElementById("wmerge-name").value
      );
    } else if (type === "unlock") {
      res = await invoke(
        "run_unlock",
        document.getElementById("unlock-path").value,
        document.getElementById("unlock-pwd").value,
        document.getElementById("unlock-empty").checked,
        document.getElementById("unlock-suffix").checked,
        parseInt(document.getElementById("unlock-mode").value, 10),
        document.getElementById("unlock-retry").checked
      );
    } else if (type === "comp") {
      res = await invoke(
        "run_compress",
        document.getElementById("comp-path").value,
        document.getElementById("comp-size").value,
        document.getElementById("comp-unit").value,
        document.getElementById("comp-smart")?.checked ?? true
      );
    } else if (type === "ocr") {
      res = await invoke("run_ocr", document.getElementById("ocr-path").value);
    } else if (type === "i2p") {
      res = await invoke("run_img2pdf", document.getElementById("i2p-path").value, true, true);
    } else if (type === "w2p") {
      res = await invoke(
        "run_word2pdf",
        document.getElementById("w2p-path").value,
        true,
        document.getElementById("w2p-doc").checked,
        document.getElementById("w2p-xls").checked,
        "标题",
        document.getElementById("w2p-pdfa").checked
      );
    } else if (type === "p2i") {
      res = await invoke(
        "run_pdf2img",
        document.getElementById("p2i-path").value,
        document.getElementById("p2i-edge").value,
        document.getElementById("p2i-q").value
      );
    } else if (type === "inv") {
      res = await invoke(
        "run_invoice",
        document.getElementById("inv-path").value,
        document.getElementById("inv-rec").checked
      );
    } else if (type === "diff") {
      res = await invoke(
        "run_diff",
        document.getElementById("diff-f1").value,
        document.getElementById("diff-f2").value,
        document.getElementById("diff-strict").checked
      );
    } else {
      throw new Error(`未知任务类型: ${type}`);
    }

    const elapsedSec = ((Date.now() - taskStartedAt) / 1000).toFixed(1);
    const openPath = resolveOpenPath(type, res);
    const relayPath = resolveExplicitOutputPath(res);

    if (res && res.status === "success") {
      sessionCompletedCount += 1;
      const statEl = document.getElementById("stat-completed");
      if (statEl) statEl.textContent = String(sessionCompletedCount);
      const summary = res.msg || "任务执行成功";
      update_terminal(`[√] ${taskLabel} 完成 (${elapsedSec}s): ${summary}`, "success");
      showResultBanner("success", `${taskLabel}：${summary}（耗时 ${elapsedSec}s）`, openPath, relayPath);
    } else if (res && res.status === "partial") {
      sessionCompletedCount += 1;
      const statEl = document.getElementById("stat-completed");
      if (statEl) statEl.textContent = String(sessionCompletedCount);
      const summary = res.msg || "部分文件已处理";
      update_terminal(`[部分完成] ${taskLabel} (${elapsedSec}s): ${summary}`, "warning");
      showResultBanner("partial", `${taskLabel}：${summary}（耗时 ${elapsedSec}s）`, openPath, relayPath);
    } else if (res && res.status === "cancelled") {
      const summary = res.msg || "任务已中止";
      update_terminal(`[!] ${taskLabel} 已中止 (${elapsedSec}s): ${summary}`, "warning");
      showResultBanner("cancelled", `${taskLabel}：${summary}`, openPath, "");
    } else {
      const msg = res?.msg || "未知错误";
      update_terminal(`[!] 引擎返回失败: ${msg}`, "error");
      showResultBanner("error", `${taskLabel}失败：${msg}`, "", "");
    }
  } catch (e) {
    const errorMsg = e && e.message ? e.message : String(e);
    update_terminal(`[致命异常] ${errorMsg}`, "error");
    showResultBanner("error", `${taskLabel}异常：${errorMsg}`, "", "");
    console.error(e);
  } finally {
    clearInterval(uiHeartbeatTimer);
    runningTasks.delete(type);
    if (runningTasks.size === 0) {
      update_progress(0, 0, "");
    }
    updateGlobalRunningState();

    if (btnElement) {
      btnElement.disabled = false;
      btnElement.textContent = originalText;
      btnElement.style.cursor = "pointer";
    }
  }
}

// ==================== 初始化 ====================
document.addEventListener("DOMContentLoaded", () => {
  try {
    const savedTheme = localStorage.getItem("qq_toolbox_theme");
    if (savedTheme === "light") applyTheme("light");
  } catch (_) {}

  loadPreferences();
  PERSISTED_FIELD_IDS.forEach((id) => {
    const el = document.getElementById(id);
    if (el) {
      el.addEventListener("change", savePreferences);
    }
  });

  const defaultNav = document.querySelector(".nav-item.active");
  if (defaultNav) {
    switchView("dashboard", defaultNav);
  }
  toggleSplitInputs();
  syncP2WModeUI();
  syncPdfReplaceUI();

  // 拖拽视觉遮罩联动（仅在拖入文件时显示，多通道兜底避免卡死）
  const dropOverlay = document.getElementById("drop-overlay");
  const isFileDrag = (e) => {
    const types = e.dataTransfer && e.dataTransfer.types;
    if (!types) return false;
    return Array.from(types).includes("Files");
  };
  document.addEventListener("dragenter", (e) => {
    if (!isFileDrag(e)) return;
    e.preventDefault();
    dragDepth += 1;
    if (dropOverlay) dropOverlay.classList.add("visible");
  }, true);
  document.addEventListener("dragover", (e) => {
    if (!isFileDrag(e)) return;
    e.preventDefault();
  }, true);
  document.addEventListener("dragleave", () => {
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) hide_drop_overlay();
  }, true);
  document.addEventListener("drop", (e) => {
    e.preventDefault();
    hide_drop_overlay();
  }, true);
  window.addEventListener("blur", hide_drop_overlay);
  document.addEventListener("keydown", (e) => {
    if (e.key === "Escape") hide_drop_overlay();
  });

  const searchInput = document.getElementById("tool-search");
  if (searchInput) {
    searchInput.addEventListener("input", (e) => filterSidebarTools(e.target.value));
    searchInput.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        searchInput.value = "";
        filterSidebarTools("");
        searchInput.blur();
      } else if (e.key === "Enter") {
        const firstVisible = document.querySelector("#nav-menu .nav-item:not(.hidden-by-search)");
        if (firstVisible) firstVisible.click();
      }
    });
  }

  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "k") {
      e.preventDefault();
      if (searchInput) {
        searchInput.focus();
        searchInput.select();
      }
    }
  });

  if (window.pywebview && window.pywebview.api) {
    refreshSystemStatus();
  }
});
