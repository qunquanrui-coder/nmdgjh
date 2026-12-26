// 全局状态
let wsplit_recommended = null;
let lastOutputPath = "";
let lastRelayPath = "";
let cachedLogDir = "";
let sessionCompletedCount = 0;
let currentViewId = "dashboard";
let dragDepth = 0;
let stopBtnResetTimer = null;
const runningTasks = new Set();
const inspectTokens = {};
let outlineRequestToken = 0;
let wfmtPreviewToken = 0;

const VALID_OCR_ENGINES = new Set(["rapidocr", "tesseract"]);
const VALID_OCR_ENHANCE = new Set(["auto", "blur", "fast"]);
const VALID_OCR_DPIS = new Set(["150", "220", "300"]);

const PRIMARY_INPUT_BY_VIEW = {
  tender: "tender-path",
  wfmt: "wfmt-path",
  pdfwm: "pdfwm-path",
  ocrextract: "ocrextract-path",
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
  "w2p-rec",
  "w2p-bookmark",
  "w2p-doc",
  "w2p-xls",
  "w2p-xls-fit",
  "w2p-markup",
  "w2p-pdfa",
  "p2i-edge",
  "p2i-q",
  "inv-rec",
  "diff-strict",
  "rmblank-scanned",
  "wmerge-break-type",
  "wmerge-insert-heading",
  "wmerge-update-fields",
  "pdfreplace-recursive",
  "pdfreplace-source-folder-mode",
  "ocr-engine",
  "ocr-enhance",
  "ocr-dpi",
  "ocr-skip-text",
  "ocr-parallel",
  "ocr-deskew",
  "ocr-invert",
  "pdfmerge-rot",
  "pdfmerge-bookmarks",
  "pdfmerge-pad-even",
  "pdfwm-mode",
  "pdfwm-opacity",
  "pdfwm-fontsize",
  "pdfwm-angle",
  "pdfwm-tiled",
  "pdfwm-stamp-pos",
  "pdfwm-underlay",
  "pdfwm-add-pagenum",
  "pdfwm-skip-pages",
  "pdfwm-skip-wm",
  "pdfwm-pn-pos",
  "pdfwm-pn-size",
  "ocrextract-format",
  "ocrextract-enhance",
  "ocrextract-dpi",
  "ocrextract-deskew",
  "ocrextract-invert",
  "pipe-comp-mb",
  "pipe-ocr-enh",
  "pipe-p2i-edge",
  "pipe-p2i-q",
  "pipe-wfmt-preset",
  "pipe-wm-skip-pages",
  "pipe-wm-sync-panel",
  "wfmt-batch-cn",
  "wfmt-batch-en",
  "wfmt-line-preset",
  "wfmt-sync-num",
  "wfmt-detect-fake",
  "wfmt-format-body",
  "wfmt-format-tables",
  "wfmt-format-images",
  "wfmt-format-hf",
  "wfmt-update-fields",
  "wfmt-body-cn",
  "wfmt-body-en",
  "wfmt-body-size",
  "wfmt-body-color",
  "wfmt-body-indent",
  "wfmt-body-line",
  "wfmt-tbl-cn",
  "wfmt-tbl-en",
  "wfmt-tbl-size",
  "wfmt-tbl-color",
  "wfmt-tbl-bold-hdr",
  "wfmt-tbl-repeat-hdr",
  "wfmt-tbl-cant-split",
  "wfmt-tbl-autofit",
  "wfmt-img-pct",
  "wfmt-img-mode",
  "wfmt-img-center",
  "wfmt-hf-align",
  "wfmt-hf-pn",
  "wfmt-hf-skip-first",
  "tender-chk-ph",
  "tender-chk-markup",
  "tender-chk-meta",
  "tender-chk-img",
  "tender-min-dpi",
  "tender-chk-blank",
  "tender-export-xlsx",
  "tender-san-meta",
  "tender-san-rev",
  "tender-san-cm",
  "tender-san-pdf-annot",
];

const TASK_LABELS = {
  pipeline: "自动化流水线",
  tender: "标书防废标体检",
  tendersan: "标书防串标脱敏清理",
  wfmt: "Word 排版规整",
  pdfmerge: "PDF 合并与整理",
  pdfwm: "PDF 水印与页码",
  ocrextract: "通用 OCR 文字提取",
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
  tender: ["tender-path"],
  tendersan: ["tender-path"],
  wfmt: ["wfmt-path"],
  pdfwm: ["pdfwm-path"],
  ocrextract: ["ocrextract-path"],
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
  dashboard: ["运行概览", "本地文档处理工作台 · 全离线零上传 · 原文件防覆盖保护", ["全离线处理", "原文件防覆盖"]],
  pipeline: ["自动化流水线", "将 Word 排版、转 PDF、去黑边、OCR、合并、页码、瘦身与脱敏串联为离线工作流", ["隔离临时区", "Word COM 批复用", "原文件零污染"]],
  tender: ["标书防废标体检与脱敏", "排查旧项目串标残留、未填占位符、未接受修订/批注、低清图与元数据，支持一键纯净脱敏", ["防废标预检", "纯本地脱敏", "原文件零改动"]],
  wfmt: ["Word 排版规整", "交付级批量排版：多级标题、正文、表格防断页/重复表头、插图等比居中与动态页眉页码", ["OOXML 原生规整", "标书级表格/图片", "防覆盖安全输出"]],
  pdfmerge: ["PDF 合并与整理", "跨目录多选 PDF 自由拖拽排序合并，实时预估页数/体积，支持双面装订偶数页补白", ["真拖拽排序", "页数/MB 预估", "自动书签"]],
  pdfwm: ["PDF 水印与页码", "标书快捷预设、角标/底层水印与跳过前 N 页（封面/目录）精准矢量页码装订", ["跳过前 N 页", "旋转页精准适配", "防覆盖安全输出"]],
  ocrextract: ["通用 OCR 文字提取", "批量识别图片与扫描 PDF，一键导出 TXT / Markdown / Word 并支持在线复制", ["PP-OCRv5/v6 AI", "模糊增强"]],
  rmblank: ["空白页智能清理", "自动识别并安全清理 Word / PDF 空白页面，支持扫描件空白背面检测与缩略图复核", ["Word / PDF", "缩略图复核", "自动独立备份"]],
  pdfclean: ["扫描件去黑边", "基于 OpenCV 轮廓分析智能识别并遮盖扫描仪黑边", ["PDF 扫描件", "边界不确定自动保底"]],
  pdfreplace: ["PDF 精准换页", "指定页码、缩略图点选或文件名映射替换，自动保留目录与内链", ["缩略图选页", "保留书签与链接"]],
  p2w: ["PDF 提取 Word", "支持可编辑排版还原与纯图高保真双模式", ["单文件 / 文件夹", "防覆盖安全输出"]],
  split: ["PDF 精准拆分", "支持按体积上限(MB)自动分卷、定长/平均拆分与缩略图范围提取，全程保留书签", ["按 MB 分卷", "保留目录书签", "缩略图选页"]],
  wsplit: ["Word 目录拆解", "极速扫描大纲标题层级并一键无损拆分为独立文档", ["保留排版样式", "推荐层级自动定位"]],
  wmerge: ["Word 批量合并", "按自然数字顺序批量合并多个 Word 文档，支持分页符/分节符与可选文件名标题", ["自然排序", "分节保横向页", "禁用宏安全模式"]],
  unlock: ["PDF 权限解密", "子进程隔离执行，安全解除打印、复制及编辑限制", ["支持批量", "独立进程隔离"]],
  comp: ["文档极限瘦身", "按单图清晰度智能分级压缩，高清多压、低清保护，支持中文路径与内存极速估算", ["PDF / Word", "智能分级 + 防膨胀"]],
  ocr: ["PDF OCR 增强", "PP-OCRv5/v6 多进程页级并发 + OpenCV 模糊/纠偏增强，无损嵌入透明文本层", ["PP-OCRv5/v6 多进程", "自动纠偏", "原版面无损"]],
  i2p: ["图像转 PDF", "按自然数字顺序合并图片生成高保真 PDF", ["支持 7 种格式", "透明 PNG 补白"]],
  w2p: ["Office 转 PDF", "调用本地 Office / WPS 引擎批量导出，支持修订预警、内审带批注及 Excel 一页宽", ["Word / Excel / WPS", "支持 PDF/A"]],
  p2i: ["PDF 转图片", "遵循裁剪框与旋转角度精准渲染为高清 JPG", ["真实 DPI 写入", "独立目录输出"]],
  inv: ["发票自动提取", "解析电子发票与 OCR 扫描件并去重汇总为 Excel", ["支持红字负发票", "自动去重"]],
  diff: ["文档差异比对", "深度比对 Word（含页眉页脚）、Excel（值与公式）及 PDF（招标初版 vs 补遗澄清）", ["Word / Excel / PDF", "着色换行报告"]],
};

const fileQueues = {
  pdfmerge: [],
  pipeline: [],
};
const queueMetaCache = new Map();
let queueDragState = { queueId: "", fromIdx: -1 };
let tenderLastIssues = [];
let tenderActiveFilter = "all";

const thumbStates = {
  split: { path: "", startPage: 1, limit: 24, totalPages: 0, selected: [], reqToken: 0 },
  pdfreplace: { path: "", startPage: 1, limit: 24, totalPages: 0, selected: new Set(), reqToken: 0 },
  rmblank: { path: "", candidates: [], selected: new Set(), reqToken: 0 },
};

const PIPELINE_STEP_ORDER = [
  "unlock",
  "wordformat",
  "word2pdf",
  "rmblank",
  "pdf2img",
  "img2pdf",
  "pdfclean",
  "pdfmerge",
  "watermark",
  "ocr",
  "compress",
  "sanitize",
];
const PIPELINE_STEP_LABELS = {
  unlock: "PDF 权限解密",
  wordformat: "Word 排版规整",
  word2pdf: "Office 转 PDF",
  rmblank: "空白页智能清理",
  pdf2img: "PDF 转图片",
  img2pdf: "图片合成 PDF",
  pdfclean: "扫描件去黑边",
  pdfmerge: "PDF 合并整理",
  watermark: "页码 / 水印装订",
  ocr: "RapidOCR AI 增强",
  compress: "文档极限瘦身",
  sanitize: "标书脱敏清理",
};

const WFMT_SIZE_OPTIONS = [
  { val: "42", label: "初号 (42pt)" },
  { val: "36", label: "小初 (36pt)" },
  { val: "26", label: "一号 (26pt)" },
  { val: "24", label: "小一 (24pt)" },
  { val: "22", label: "二号 (22pt)" },
  { val: "18", label: "小二 (18pt)" },
  { val: "16", label: "三号 (16pt)" },
  { val: "15", label: "小三 (15pt)" },
  { val: "14", label: "四号 (14pt)" },
  { val: "12", label: "小四 (12pt)" },
  { val: "10.5", label: "五号 (10.5pt)" },
  { val: "9", label: "小五 (9pt)" },
  { val: "7.5", label: "六号 (7.5pt)" },
  { val: "5.5", label: "七号 (5.5pt)" },
];

const WFMT_FALLBACK_CN_FONTS = [
  "宋体",
  "黑体",
  "微软雅黑",
  "仿宋",
  "楷体",
  "仿宋_GB2312",
  "楷体_GB2312",
  "等线",
  "新宋体",
  "方正小标宋简体",
  "方正仿宋_GBK",
  "方正黑体_GBK",
  "方正楷体_GBK",
  "华文中宋",
  "华文宋体",
  "华文仿宋",
  "华文楷体",
  "华文黑体",
  "思源黑体 CN",
  "思源宋体 CN",
];

const WFMT_FALLBACK_EN_FONTS = [
  "Times New Roman",
  "Arial",
  "Calibri",
  "Cambria",
  "Segoe UI",
  "Consolas",
  "Helvetica",
  "Verdana",
  "Georgia",
  "Tahoma",
  "Courier New",
  "SimSun",
  "Microsoft YaHei",
];

const WFMT_DEFAULT_CONFIG = {
  linePreset: "multiple:1.5",
  headings: {
    1: { enabled: true, cn_font: "黑体", en_font: "Times New Roman", size_pt: "16", bold: true, italic: false, color: "#000000", align: "left", space_before: 12, space_after: 6 },
    2: { enabled: true, cn_font: "黑体", en_font: "Times New Roman", size_pt: "14", bold: true, italic: false, color: "#000000", align: "left", space_before: 10, space_after: 4 },
    3: { enabled: true, cn_font: "黑体", en_font: "Times New Roman", size_pt: "12", bold: true, italic: false, color: "#000000", align: "left", space_before: 6, space_after: 4 },
    4: { enabled: true, cn_font: "黑体", en_font: "Times New Roman", size_pt: "12", bold: true, italic: false, color: "#000000", align: "left", space_before: 4, space_after: 2 },
    5: { enabled: true, cn_font: "宋体", en_font: "Times New Roman", size_pt: "12", bold: true, italic: false, color: "#000000", align: "left", space_before: 2, space_after: 2 },
    6: { enabled: true, cn_font: "宋体", en_font: "Times New Roman", size_pt: "12", bold: false, italic: false, color: "#000000", align: "left", space_before: 2, space_after: 2 },
  },
  body: { cn: "宋体", en: "Times New Roman", size: "12", color: "#000000", indent: 2, line: "multiple:1.5", spaceAfter: 0 },
  table: { cn: "宋体", en: "Times New Roman", size: "10.5", color: "#000000", boldHeader: true },
};

let wfmtHeadingsState = JSON.parse(JSON.stringify(WFMT_DEFAULT_CONFIG.headings));
let wfmtUserSchemes = [];
let activeWfmtSchemeId = "";
let wfmtFontCatalog = {
  installedCn: [],
  installedEn: [],
  commonCn: [...WFMT_FALLBACK_CN_FONTS],
  commonEn: [...WFMT_FALLBACK_EN_FONTS],
};
let wfmtCustomFonts = { cn: [], en: [] };
let systemFontsLoaded = false;
let systemFontsLoading = false;
let wfmtInputModalCallback = null;
const PIPELINE_PRESETS = {
  word_raster_ocr: ["word2pdf", "pdf2img", "img2pdf", "ocr", "compress"],
  scan_archive: ["pdfclean", "ocr", "compress"],
  tender_delivery: ["wordformat", "word2pdf", "rmblank", "pdfmerge", "watermark", "compress", "sanitize"],
  unlock_ocr: ["unlock", "ocr"],
};
let pipelineActiveSteps = new Set(["word2pdf", "pdf2img", "img2pdf", "ocr", "compress"]);

let cmdPaletteActiveIdx = 0;
let cmdPaletteItems = [];
let favoriteViews = new Set();
let recentViews = [];

const OCR_ENHANCE_HINTS = {
  auto: "自动检测清晰度，模糊页智能二次修复择优",
  blur: "强制超分 + 双边去噪 + CLAHE 对比度拉伸，专攻极模糊/发灰件",
  fast: "单通道直出识别，适合清晰扫描件追求最快速度",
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
    loadSystemFonts();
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
  if (text.includes("⏳") || text.includes("[心跳]") || text.includes("▶")) {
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
  if (stopBtnResetTimer) {
    clearTimeout(stopBtnResetTimer);
    stopBtnResetTimer = null;
  }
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
    stopBtnResetTimer = setTimeout(() => {
      stopBtnResetTimer = null;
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

  const navItem = document.querySelector(`.nav-item[data-view="${targetView}"]`);
  switchView(targetView, navItem);

  if (targetView === "pdfmerge" || targetView === "pipeline") {
    appendPathsToQueue(targetView, [lastRelayPath]);
    selectEl.value = "";
    showToast(`已将输出加入「${TASK_LABELS[targetView] || targetView}」队列`, "info");
    return;
  }

  const inputId = PRIMARY_INPUT_BY_VIEW[targetView];
  if (!inputId) return;
  const inputEl = document.getElementById(inputId);
  if (inputEl) {
    inputEl.value = lastRelayPath;
    onPathInputChanged(inputId);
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
      const kEl = document.getElementById("hero-version-kicker");
      if (kEl) kEl.textContent = `QUANMODOC WORKBENCH · v${data.version}`;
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
    const isRunning = runningTasks.has(v) || (v === "tender" && runningTasks.has("tendersan"));
    el.classList.toggle("is-running", isRunning);
  });

  if (!bar || !textEl || !countEl) return;
  if (runningTasks.size > 0) {
    bar.classList.add("busy");
    textEl.textContent = "引擎任务执行中";
    countEl.textContent = `${runningTasks.size} 进行中`;
  } else {
    bar.classList.remove("busy");
    textEl.textContent = "本地引擎已就绪";
    countEl.textContent = "21 工具";
  }
}

// ==================== 主题与搜索 ====================
function applyTheme(theme) {
  const isLight = theme === "light";
  document.body.classList.toggle("theme-light", isLight);
  const btn = document.getElementById("theme-toggle-btn");
  const label = document.getElementById("theme-toggle-label");
  const nextLabel = isLight ? "深色模式" : "浅色模式";
  if (label) {
    label.textContent = nextLabel;
  } else if (btn) {
    btn.textContent = nextLabel;
  }
  if (btn) {
    btn.title = `切换${nextLabel}`;
  }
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
  let visibleCount = 0;

  items.forEach((item) => {
    if (!q) {
      item.classList.remove("hidden-by-search");
      visibleCount += 1;
      return;
    }
    const label = (item.querySelector(".nav-label")?.textContent || "").toLowerCase();
    const keywords = (item.getAttribute("data-keywords") || "").toLowerCase();
    const matched = label.includes(q) || keywords.includes(q);
    item.classList.toggle("hidden-by-search", !matched);
    if (matched) visibleCount += 1;
  });

  // 搜索时隐藏无可见工具的分组标题
  document.querySelectorAll("#nav-menu .nav-group").forEach((groupEl) => {
    if (!q) {
      groupEl.classList.remove("hidden-by-search");
      return;
    }
    const groupKey = groupEl.getAttribute("data-group");
    const hasVisible = Boolean(
      document.querySelector(`#nav-menu .nav-item[data-group="${groupKey}"]:not(.hidden-by-search)`)
    );
    groupEl.classList.toggle("hidden-by-search", !hasVisible);
  });

  const emptyHint = document.getElementById("nav-empty-hint");
  if (emptyHint) {
    emptyHint.classList.toggle("visible", Boolean(q) && visibleCount === 0);
  }
}

// ==================== OCR 面板交互联动 ====================
function syncOcrUI() {
  const engineEl = document.getElementById("ocr-engine");
  const enhanceEl = document.getElementById("ocr-enhance");
  const dpiEl = document.getElementById("ocr-dpi");

  let engine = String(engineEl?.value || "rapidocr").trim().toLowerCase();
  if (!VALID_OCR_ENGINES.has(engine)) {
    engine = "rapidocr";
    if (engineEl) engineEl.value = engine;
  }

  let enhance = String(enhanceEl?.value || "auto").trim().toLowerCase();
  if (!VALID_OCR_ENHANCE.has(enhance)) {
    enhance = "auto";
    if (enhanceEl) enhanceEl.value = enhance;
  }

  let dpi = String(dpiEl?.value || "220").trim();
  if (!VALID_OCR_DPIS.has(dpi)) {
    dpi = "220";
    if (dpiEl) dpiEl.value = dpi;
  }

  document.querySelectorAll(".engine-card[data-ocr-engine]").forEach((card) => {
    card.classList.toggle("active", card.getAttribute("data-ocr-engine") === engine);
  });
  document.querySelectorAll(".segment-btn[data-ocr-enhance]").forEach((btn) => {
    btn.classList.toggle("active", btn.getAttribute("data-ocr-enhance") === enhance);
  });
  document.querySelectorAll(".segment-btn[data-ocr-dpi]").forEach((btn) => {
    btn.classList.toggle("active", btn.getAttribute("data-ocr-dpi") === dpi);
  });

  const rapidOpts = document.getElementById("ocr-rapid-options");
  const tessNote = document.getElementById("ocr-tesseract-note");
  const isTesseract = engine === "tesseract";
  if (rapidOpts) rapidOpts.classList.toggle("muted-for-tesseract", isTesseract);
  if (tessNote) tessNote.classList.toggle("visible", isTesseract);

  ["ocr-parallel", "ocr-deskew", "ocr-invert"].forEach((id) => {
    const cb = document.getElementById(id);
    if (!cb) return;
    cb.disabled = isTesseract;
    const pill = cb.closest(".checkbox-pill");
    if (pill) pill.classList.toggle("disabled-opt", isTesseract);
  });

  const hintEl = document.getElementById("ocr-enhance-hint");
  if (hintEl) {
    hintEl.textContent = OCR_ENHANCE_HINTS[enhance] || OCR_ENHANCE_HINTS.auto;
  }

  const submitBtn = document.getElementById("ocr-submit-btn");
  if (submitBtn && !runningTasks.has("ocr")) {
    submitBtn.textContent = isTesseract ? "使用 Tesseract 生成双层 PDF" : "开始高精度 OCR 识别";
  }
}

function selectOcrEngine(engine) {
  const el = document.getElementById("ocr-engine");
  if (el) el.value = engine;
  syncOcrUI();
  savePreferences();
}

function selectOcrEnhance(mode) {
  const el = document.getElementById("ocr-enhance");
  if (el) el.value = mode;
  syncOcrUI();
  savePreferences();
}

function selectOcrDpi(dpi) {
  const el = document.getElementById("ocr-dpi");
  if (el) el.value = String(dpi);
  syncOcrUI();
  savePreferences();
}

// ==================== 视图切换 & 表单联动 ====================
function switchView(viewId, element) {
  currentViewId = viewId;
  if (viewId && viewId !== "dashboard") {
    recordRecentView(viewId);
  }
  document.querySelectorAll(".tool-view").forEach((v) => v.classList.remove("active"));
  document.querySelectorAll(".nav-item").forEach((i) => i.classList.remove("active"));

  const targetView = document.getElementById("view-" + viewId);
  if (targetView) {
    targetView.classList.add("active");
    const navItem = element || document.querySelector(`.nav-item[data-view="${viewId}"]`);
    if (navItem) {
      if (navItem.classList.contains("hidden-by-search")) {
        const searchInput = document.getElementById("tool-search");
        if (searchInput) searchInput.value = "";
        filterSidebarTools("");
      }
      navItem.classList.add("active");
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
      tagsEl.textContent = "";
      meta[2].forEach((tagText, idx) => {
        const chip = document.createElement("span");
        chip.className = idx === 0 ? "tag-chip accent-chip" : "tag-chip";
        chip.textContent = tagText;
        tagsEl.appendChild(chip);
      });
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
  const valInput = document.getElementById("split-val");
  const rangeWrap = document.getElementById("split-range-wrap");
  const sizePresets = document.getElementById("split-size-presets");
  if (!valWrap || !rangeWrap) return;
  if (mode === "extract") {
    valWrap.style.display = "none";
    rangeWrap.style.display = "inline-flex";
  } else {
    valWrap.style.display = "inline-flex";
    rangeWrap.style.display = "none";
    const isSize = mode === "split_size";
    if (sizePresets) sizePresets.style.display = isSize ? "inline-flex" : "none";
    if (valLabel) {
      valLabel.textContent = isSize ? "每卷上限(MB)" : (mode === "split_avg" ? "拆分份数" : "每份页数");
    }
    if (valInput) {
      valInput.min = isSize ? "0.2" : "1";
      valInput.step = isSize ? "any" : "1";
      const curNum = Number(valInput.value);
      if (isSize) {
        if (!valInput.value || !Number.isFinite(curNum) || curNum < 0.2) {
          valInput.value = "50";
        }
      } else if (valInput.value && (!Number.isInteger(curNum) || curNum < 1)) {
        valInput.value = String(Math.max(1, Math.round(Number.isFinite(curNum) ? curNum : 10)));
      }
    }
  }
}

function setSplitSizePreset(mb) {
  const el = document.getElementById("split-val");
  if (el) {
    el.value = String(mb);
    savePreferences();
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
  inspectTokens[id] = (inspectTokens[id] || 0) + 1;
  const el = document.getElementById(id);
  if (el) el.value = "";
  const metaEl = document.getElementById(`meta-${id}`);
  if (metaEl) {
    metaEl.textContent = "";
    metaEl.classList.remove("visible", "warn");
  }
  if (id === "split-path") {
    const startEl = document.getElementById("split-start");
    const endEl = document.getElementById("split-end");
    if (startEl) startEl.removeAttribute("max");
    if (endEl) endEl.removeAttribute("max");
    resetThumbState("split");
  }
  if (id === "pdfreplace-target") {
    resetThumbState("pdfreplace");
  }
  if (id === "rmblank-path") {
    resetThumbState("rmblank");
  }
  if (id === "wfmt-path") {
    wfmtPreviewToken += 1;
    const pBox = document.getElementById("wfmt-preview-box");
    if (pBox) pBox.classList.remove("visible");
  }
  if (id === "tender-path") {
    closeTenderReport();
  }
  if (id === "wsplit-path") {
    outlineRequestToken += 1;
    wsplit_recommended = null;
    const statusLbl = document.getElementById("wsplit-status");
    const levelCb = document.getElementById("wsplit-level");
    if (statusLbl) {
      statusLbl.textContent = "待分析";
      statusLbl.style.color = "";
    }
    if (levelCb) {
      levelCb.innerHTML = "<option value=''>请先选择文档分析大纲</option>";
    }
  }
}

// ==================== 文件元数据秒览 ====================
async function inspectPathForInput(inputId, pathStr) {
  const token = (inspectTokens[inputId] || 0) + 1;
  inspectTokens[inputId] = token;
  const metaEl = document.getElementById(`meta-${inputId}`);
  if (!metaEl) return;
  if (!pathStr || !window.pywebview || !window.pywebview.api) {
    metaEl.classList.remove("visible", "warn");
    return;
  }
  try {
    const res = await invoke("inspect_path", pathStr);
    if (inspectTokens[inputId] !== token) return;
    const curVal = document.getElementById(inputId)?.value;
    if (curVal !== pathStr) return;

    const info = res && res.data ? res.data : null;
    if (!info || !info.summary) {
      metaEl.classList.remove("visible", "warn");
      return;
    }
    metaEl.textContent = info.summary;
    metaEl.classList.add("visible");
    metaEl.classList.toggle("warn", Boolean(info.needs_pass || info.encrypted));

    if (inputId === "split-path") {
      const startEl = document.getElementById("split-start");
      const endEl = document.getElementById("split-end");
      if (info.pages) {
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
      } else {
        if (startEl) startEl.removeAttribute("max");
        if (endEl) endEl.removeAttribute("max");
      }
    }
  } catch (err) {
    if (inspectTokens[inputId] === token) {
      metaEl.classList.remove("visible", "warn");
    }
  }
}

// ==================== 侧边栏折叠、命令面板、多文件队列、缩略图与流水线 ====================
function applySidebarCollapsed(collapsed) {
  const sidebar = document.getElementById("app-sidebar");
  if (!sidebar) return;
  sidebar.classList.toggle("collapsed", Boolean(collapsed));
  try {
    localStorage.setItem("qq_toolbox_sidebar_collapsed", collapsed ? "1" : "0");
  } catch (_) {}
}

function toggleSidebarCollapse() {
  const sidebar = document.getElementById("app-sidebar");
  if (!sidebar) return;
  applySidebarCollapsed(!sidebar.classList.contains("collapsed"));
}

function loadNavHistoryAndFavorites() {
  try {
    const favRaw = localStorage.getItem("qq_toolbox_favorites_v1");
    if (favRaw) {
      const parsed = JSON.parse(favRaw);
      if (Array.isArray(parsed)) favoriteViews = new Set(parsed.map(String));
    }
    const recRaw = localStorage.getItem("qq_toolbox_recent_v1");
    if (recRaw) {
      const parsed = JSON.parse(recRaw);
      if (Array.isArray(parsed)) recentViews = parsed.map(String).slice(0, 8);
    }
  } catch (_) {}
}

function recordRecentView(viewId) {
  recentViews = [viewId, ...recentViews.filter((v) => v !== viewId)].slice(0, 8);
  try {
    localStorage.setItem("qq_toolbox_recent_v1", JSON.stringify(recentViews));
  } catch (_) {}
}

function toggleFavoriteView(viewId, ev) {
  if (ev) ev.stopPropagation();
  if (favoriteViews.has(viewId)) favoriteViews.delete(viewId);
  else favoriteViews.add(viewId);
  try {
    localStorage.setItem("qq_toolbox_favorites_v1", JSON.stringify(Array.from(favoriteViews)));
  } catch (_) {}
  renderCommandPalette(document.getElementById("cmd-palette-input")?.value || "");
}

function getAllToolEntries() {
  const entries = [];
  document.querySelectorAll("#nav-menu .nav-item[data-view]").forEach((el) => {
    const view = el.getAttribute("data-view");
    const label = el.querySelector(".nav-label")?.textContent?.trim() || view;
    const keywords = el.getAttribute("data-keywords") || "";
    const desc = (VIEW_META[view] && VIEW_META[view][1]) || "";
    entries.push({ view, label, keywords, desc });
  });
  return entries;
}

function openCommandPalette() {
  const backdrop = document.getElementById("cmd-palette-backdrop");
  const input = document.getElementById("cmd-palette-input");
  if (!backdrop || !input) return;
  backdrop.classList.add("visible");
  input.value = "";
  cmdPaletteActiveIdx = 0;
  renderCommandPalette("");
  setTimeout(() => input.focus(), 20);
}

function closeCommandPalette() {
  const backdrop = document.getElementById("cmd-palette-backdrop");
  if (backdrop) backdrop.classList.remove("visible");
}

function renderCommandPalette(query) {
  const listEl = document.getElementById("cmd-palette-list");
  if (!listEl) return;
  const q = String(query || "").trim().toLowerCase();
  const all = getAllToolEntries();

  let filtered = all.filter((item) => {
    if (!q) return true;
    return (
      item.label.toLowerCase().includes(q) ||
      item.keywords.toLowerCase().includes(q) ||
      item.desc.toLowerCase().includes(q) ||
      item.view.toLowerCase().includes(q)
    );
  });

  // 排序：收藏优先 -> 最近使用优先 -> 原顺序
  filtered.sort((a, b) => {
    const fa = favoriteViews.has(a.view) ? 0 : 1;
    const fb = favoriteViews.has(b.view) ? 0 : 1;
    if (fa !== fb) return fa - fb;
    const ra = recentViews.indexOf(a.view);
    const rb = recentViews.indexOf(b.view);
    if (ra !== rb) {
      if (ra === -1) return 1;
      if (rb === -1) return -1;
      return ra - rb;
    }
    return 0;
  });

  cmdPaletteItems = filtered;
  if (cmdPaletteActiveIdx >= filtered.length) cmdPaletteActiveIdx = Math.max(0, filtered.length - 1);

  listEl.textContent = "";
  if (filtered.length === 0) {
    const empty = document.createElement("div");
    empty.className = "file-queue-empty";
    empty.textContent = "未找到匹配工具，请尝试其他关键词";
    listEl.appendChild(empty);
    return;
  }

  filtered.forEach((item, idx) => {
    const row = document.createElement("div");
    row.className = idx === cmdPaletteActiveIdx ? "cmd-palette-item active" : "cmd-palette-item";
    row.onclick = () => {
      closeCommandPalette();
      openDashboardTool(item.view);
    };
    row.onmouseenter = () => {
      cmdPaletteActiveIdx = idx;
      listEl.querySelectorAll(".cmd-palette-item").forEach((n, i) => n.classList.toggle("active", i === idx));
    };

    const left = document.createElement("div");
    left.className = "cmd-item-left";
    const strong = document.createElement("strong");
    strong.textContent = item.label;
    const sub = document.createElement("span");
    sub.textContent = item.desc;
    left.appendChild(strong);
    left.appendChild(sub);

    const starBtn = document.createElement("button");
    starBtn.type = "button";
    const isFav = favoriteViews.has(item.view);
    starBtn.className = isFav ? "cmd-fav-btn favored" : "cmd-fav-btn";
    starBtn.title = isFav ? "取消收藏" : "收藏到置顶";
    starBtn.textContent = isFav ? "★" : "☆";
    starBtn.onclick = (e) => toggleFavoriteView(item.view, e);

    row.appendChild(left);
    row.appendChild(starBtn);
    listEl.appendChild(row);
  });
}

function updateCmdPaletteActiveVisual() {
  const listEl = document.getElementById("cmd-palette-list");
  if (!listEl) return;
  const rows = listEl.querySelectorAll(".cmd-palette-item");
  rows.forEach((n, i) => {
    const isAct = i === cmdPaletteActiveIdx;
    n.classList.toggle("active", isAct);
    if (isAct && typeof n.scrollIntoView === "function") {
      n.scrollIntoView({ block: "nearest" });
    }
  });
}

function getPathBasename(p) {
  const cleaned = String(p || "").trim().replace(/[\\/]+$/, "");
  if (!cleaned) return "";
  return cleaned.split(/[\\/]/).pop() || cleaned;
}

function normalizeQueuePathKey(p) {
  return String(p || "").trim().replace(/[\\/]+$/, "").replace(/\//g, "\\").toLowerCase();
}

function setGridMessage(grid, message) {
  if (!grid) return;
  grid.textContent = "";
  const div = document.createElement("div");
  div.className = "file-queue-empty";
  div.style.gridColumn = "1 / -1";
  div.textContent = String(message || "");
  grid.appendChild(div);
}

function onPathInputChanged(inputId) {
  if (inputId === "split-path") resetThumbState("split");
  else if (inputId === "pdfreplace-target") resetThumbState("pdfreplace");
  else if (inputId === "rmblank-path") resetThumbState("rmblank");
  else if (inputId === "tender-path") closeTenderReport();
  else if (inputId === "wfmt-path") {
    wfmtPreviewToken += 1;
    const pBox = document.getElementById("wfmt-preview-box");
    if (pBox) pBox.classList.remove("visible");
  }
}

function resetThumbState(viewKey) {
  const st = thumbStates[viewKey];
  if (!st) return;
  st.reqToken += 1;
  st.path = "";
  if (viewKey === "split") {
    st.startPage = 1;
    st.totalPages = 0;
    st.selected = [];
  } else if (viewKey === "pdfreplace") {
    st.startPage = 1;
    st.totalPages = 0;
    st.selected = new Set();
  } else if (viewKey === "rmblank") {
    st.candidates = [];
    st.selected = new Set();
  }
  const grid = document.getElementById(`thumb-grid-${viewKey}`);
  if (grid) grid.textContent = "";
  closeThumbDrawer(viewKey);
}

function resetTaskProgressAndStopBtn() {
  if (runningTasks.size !== 0) return;
  update_progress(0, 0, "");
  if (stopBtnResetTimer) {
    clearTimeout(stopBtnResetTimer);
    stopBtnResetTimer = null;
  }
  const stopBtn = document.getElementById("stop-task-btn");
  if (stopBtn) {
    stopBtn.disabled = false;
    stopBtn.textContent = "停止任务";
  }
}

// ---------- 多文件队列管理（PDF 合并 / 自动化流水线） ----------
const KNOWN_NON_PIPELINE_FILE_EXT_RE = /\.(txt|md|csv|json|xml|yaml|yml|ini|cfg|log|gif|svg|ico|heic|mp3|mp4|wav|avi|mov|mkv|zip|rar|7z|tar|gz|exe|dll|msi|bat|cmd|ps1|sh|py|js|ts|html|htm|css|ppt|pptx|rtf|wps|et|dps|epub|mobi)$/i;
const KNOWN_IMG_FILE_EXT_RE = /\.(jpg|jpeg|png|bmp|webp|tif|tiff)$/i;

function appendPathsToQueue(queueId, paths, options = {}) {
  const list = fileQueues[queueId];
  if (!Array.isArray(list)) return 0;
  const isFolder = Boolean(options && options.isFolder);
  const existing = new Set(list.map(normalizeQueuePathKey));
  const officeExtRe = /\.(docx|doc|xlsx|xls)$/i;
  let added = 0;
  let skipped = 0;

  (paths || []).forEach((raw) => {
    const p = String(raw || "").trim();
    if (!p) return;
    if (!isFolder) {
      const base = getPathBasename(p);
      // 仅过滤已知的非支持文件后缀，彻底避免误杀含小数点的文件夹（如 2026.05、项目.v2）
      const looksLikeUnsupportedFile =
        KNOWN_NON_PIPELINE_FILE_EXT_RE.test(base) ||
        (queueId === "pdfmerge" && (officeExtRe.test(base) || KNOWN_IMG_FILE_EXT_RE.test(base)));
      if (looksLikeUnsupportedFile) {
        skipped += 1;
        return;
      }
    }
    const key = normalizeQueuePathKey(p);
    if (!existing.has(key)) {
      existing.add(key);
      list.push(p);
      added += 1;
    }
  });
  renderFileQueue(queueId);
  if (options && options.stats && typeof options.stats === "object") {
    options.stats.skipped = skipped;
  }
  if (skipped > 0 && added === 0 && !(options && options.silentSkipToast)) {
    showToast(
      queueId === "pdfmerge" ? "已忽略非 PDF 文件（仅支持 PDF 或文件夹）" : "已忽略不支持的文件格式（仅支持 PDF / Office / 图片）",
      "warning"
    );
  }
  return added;
}

const pendingQueueHydrateRender = new Set();

function naturalCompareNames(a, b) {
  const an = getPathBasename(a).toLowerCase();
  const bn = getPathBasename(b).toLowerCase();
  return an.localeCompare(bn, "zh-CN", { numeric: true, sensitivity: "base" });
}

function sortFileQueueNatural(queueId) {
  const list = fileQueues[queueId];
  if (!Array.isArray(list) || list.length < 2) return;
  list.sort(naturalCompareNames);
  renderFileQueue(queueId);
  showToast("已按自然数字顺序重排队列", "info");
}

function formatBytesCompact(bytes) {
  const b = Number(bytes || 0);
  if (!Number.isFinite(b) || b <= 0) return "";
  if (b >= 1024 * 1024) return `${(b / (1024 * 1024)).toFixed(1)} MB`;
  if (b >= 1024) return `${Math.round(b / 1024)} KB`;
  return `${b} B`;
}

function evictUnusedQueueMeta(paths) {
  const activeKeys = new Set();
  Object.values(fileQueues).forEach((arr) => {
    if (Array.isArray(arr)) {
      arr.forEach((p) => activeKeys.add(normalizeQueuePathKey(p)));
    }
  });
  (paths || []).forEach((p) => {
    const k = normalizeQueuePathKey(p);
    if (!activeKeys.has(k)) queueMetaCache.delete(k);
  });
}

function updateQueueSummary(queueId) {
  const sumEl = document.getElementById(`${queueId}-summary`);
  const list = fileQueues[queueId] || [];
  if (!sumEl) return;
  if (list.length === 0) {
    sumEl.textContent = "";
    return;
  }
  let totalPages = 0;
  let totalBytes = 0;
  let hasDir = false;
  list.forEach((p) => {
    const info = queueMetaCache.get(normalizeQueuePathKey(p));
    if (!info) return;
    if (info.kind === "dir") hasDir = true;
    if (Number.isFinite(info.pages) && info.pages > 0) totalPages += info.pages;
    if (Number.isFinite(info.size_bytes) && info.size_bytes > 0) totalBytes += info.size_bytes;
  });
  const parts = [];
  if (totalPages > 0) parts.push(`约 ${totalPages} 页`);
  if (totalBytes > 0) parts.push(formatBytesCompact(totalBytes));
  if (hasDir && parts.length > 0) parts.push("不含目录内文件");
  sumEl.textContent = parts.length ? `· ${parts.join(" · ")}` : "";
}

async function hydrateQueueMeta(queueId, paths) {
  if (!window.pywebview || !window.pywebview.api) return;
  const missing = paths.filter((p) => !queueMetaCache.has(normalizeQueuePathKey(p)));
  if (missing.length === 0) {
    updateQueueSummary(queueId);
    return;
  }
  let updated = false;
  for (const p of missing) {
    const key = normalizeQueuePathKey(p);
    const inQueue = (fileQueues[queueId] || []).some((x) => normalizeQueuePathKey(x) === key);
    if (!inQueue) continue;
    try {
      const res = await invoke("inspect_path", p);
      if (res && res.data) {
        if (queueMetaCache.size >= 500) {
          const oldest = queueMetaCache.keys().next().value;
          if (oldest !== undefined) queueMetaCache.delete(oldest);
        }
        queueMetaCache.set(key, res.data);
        updated = true;
      }
    } catch (_) {}
  }
  if (updated && (fileQueues[queueId] || []).length > 0) {
    if (queueDragState.fromIdx >= 0) {
      pendingQueueHydrateRender.add(queueId);
      updateQueueSummary(queueId);
    } else {
      renderFileQueue(queueId, true);
    }
  }
}

function renderFileQueue(queueId, skipHydrate = false) {
  const list = fileQueues[queueId] || [];
  const listEl = document.getElementById(`queue-list-${queueId}`);
  const countEl = document.getElementById(`${queueId}-count`);
  if (countEl) countEl.textContent = `(${list.length} 份)`;
  updateQueueSummary(queueId);
  if (!listEl) return;

  listEl.textContent = "";
  if (list.length === 0) {
    const empty = document.createElement("div");
    empty.className = "file-queue-empty";
    empty.textContent =
      queueId === "pdfmerge"
        ? "暂无文件：点击上方添加多个 PDF，或直接将多个 PDF 拖入窗口（支持拖拽列表行自由排序）"
        : "点击上方添加 PDF / Word / Excel / 图片，或直接拖入多份文档或文件夹（支持拖拽列表行排序）";
    listEl.appendChild(empty);
    return;
  }

  list.forEach((p, idx) => {
    const row = document.createElement("div");
    row.className = "file-queue-item";
    row.draggable = true;
    row.setAttribute("data-queue-idx", String(idx));

    row.addEventListener("dragstart", (e) => {
      queueDragState = { queueId, fromIdx: idx };
      row.classList.add("is-dragging");
      if (e.dataTransfer) {
        e.dataTransfer.effectAllowed = "move";
        // 仅写入 text/plain（绝不含 Files），与全局文件拖放遮罩完全隔离
        e.dataTransfer.setData("text/plain", String(idx));
      }
    });
    row.addEventListener("dragend", () => {
      queueDragState = { queueId: "", fromIdx: -1 };
      row.classList.remove("is-dragging");
      listEl.querySelectorAll(".drag-over").forEach((el) => el.classList.remove("drag-over"));
      if (pendingQueueHydrateRender.size > 0) {
        const pending = Array.from(pendingQueueHydrateRender);
        pendingQueueHydrateRender.clear();
        pending.forEach((qid) => renderFileQueue(qid, true));
      }
    });
    row.addEventListener("dragover", (e) => {
      if (queueDragState.queueId !== queueId || queueDragState.fromIdx < 0) return;
      e.preventDefault();
      if (e.dataTransfer) e.dataTransfer.dropEffect = "move";
      row.classList.add("drag-over");
    });
    row.addEventListener("dragleave", () => {
      row.classList.remove("drag-over");
    });
    row.addEventListener("drop", (e) => {
      if (queueDragState.queueId !== queueId || queueDragState.fromIdx < 0) return;
      e.preventDefault();
      e.stopPropagation();
      row.classList.remove("drag-over");
      const fromIdx = queueDragState.fromIdx;
      queueDragState = { queueId: "", fromIdx: -1 };
      pendingQueueHydrateRender.delete(queueId);
      if (fromIdx === idx || fromIdx < 0 || fromIdx >= list.length) return;
      const [moved] = list.splice(fromIdx, 1);
      list.splice(idx, 0, moved);
      renderFileQueue(queueId, true);
    });

    const handle = document.createElement("span");
    handle.className = "queue-drag-handle";
    handle.textContent = "⋮⋮";
    handle.title = "按住拖拽排序";

    const nameEl = document.createElement("span");
    nameEl.className = "file-queue-name";
    nameEl.title = p;
    nameEl.textContent = `${idx + 1}. ${getPathBasename(p)}`;

    row.appendChild(handle);
    row.appendChild(nameEl);

    const metaInfo = queueMetaCache.get(normalizeQueuePathKey(p));
    if (metaInfo) {
      const mParts = [];
      if (metaInfo.kind === "dir") {
        mParts.push("目录");
      } else {
        if (metaInfo.pages) mParts.push(`${metaInfo.pages}页`);
        if (metaInfo.size_bytes) mParts.push(formatBytesCompact(metaInfo.size_bytes));
      }
      if (mParts.length) {
        const badge = document.createElement("span");
        badge.className = "queue-item-meta";
        badge.textContent = mParts.join(" · ");
        row.appendChild(badge);
      }
    }

    const actions = document.createElement("div");
    actions.className = "file-queue-actions";

    const upBtn = document.createElement("button");
    upBtn.type = "button";
    upBtn.className = "queue-mini-btn";
    upBtn.textContent = "↑";
    upBtn.disabled = idx === 0;
    upBtn.onclick = () => moveQueueItem(queueId, idx, -1);

    const dnBtn = document.createElement("button");
    dnBtn.type = "button";
    dnBtn.className = "queue-mini-btn";
    dnBtn.textContent = "↓";
    dnBtn.disabled = idx === list.length - 1;
    dnBtn.onclick = () => moveQueueItem(queueId, idx, 1);

    const rmBtn = document.createElement("button");
    rmBtn.type = "button";
    rmBtn.className = "queue-mini-btn";
    rmBtn.textContent = "✕";
    rmBtn.onclick = () => removeQueueItem(queueId, idx);

    actions.appendChild(upBtn);
    actions.appendChild(dnBtn);
    actions.appendChild(rmBtn);
    row.appendChild(actions);
    listEl.appendChild(row);
  });

  if (!skipHydrate) {
    hydrateQueueMeta(queueId, list);
  }
}

async function addFilesToQueue(queueId, fileFilter) {
  try {
    let paths = await invoke("ask_files", fileFilter || "");
    if (paths && typeof paths === "object" && !Array.isArray(paths) && Array.isArray(paths.data)) {
      paths = paths.data;
    }
    if (!Array.isArray(paths) || paths.length === 0) return;
    const added = appendPathsToQueue(queueId, paths);
    if (added > 0) showToast(`已添加 ${added} 个文件到队列`, "info");
  } catch (err) {
    console.error(err);
    showToast("选择多个文件失败", "error");
  }
}

async function addFolderToQueue(queueId) {
  try {
    let p = await invoke("ask_folder");
    if (p && typeof p === "object" && p.data) p = p.data;
    if (!p || typeof p !== "string") return;
    const added = appendPathsToQueue(queueId, [p], { isFolder: true });
    if (added > 0) showToast(`已添加文件夹: ${getPathBasename(p)}`, "info");
  } catch (err) {
    console.error(err);
    showToast("选择文件夹失败", "error");
  }
}

function removeQueueItem(queueId, idx) {
  const list = fileQueues[queueId];
  if (!Array.isArray(list) || idx < 0 || idx >= list.length) return;
  const removed = list.splice(idx, 1);
  evictUnusedQueueMeta(removed);
  renderFileQueue(queueId);
}

function moveQueueItem(queueId, idx, delta) {
  const list = fileQueues[queueId];
  const target = idx + delta;
  if (!Array.isArray(list) || target < 0 || target >= list.length) return;
  const tmp = list[idx];
  list[idx] = list[target];
  list[target] = tmp;
  renderFileQueue(queueId);
}

function clearFileQueue(queueId) {
  if (!Array.isArray(fileQueues[queueId])) return;
  const prev = fileQueues[queueId];
  fileQueues[queueId] = [];
  evictUnusedQueueMeta(prev);
  renderFileQueue(queueId);
}

// ---------- PDF 可视化缩略图选页（拆分 / 换页 / 空白页复核） ----------
function formatCompactPageList(nums) {
  const sorted = Array.from(new Set(nums)).sort((a, b) => a - b);
  if (sorted.length === 0) return "";
  const parts = [];
  let start = sorted[0];
  let prev = sorted[0];
  for (let i = 1; i < sorted.length; i += 1) {
    if (sorted[i] === prev + 1) {
      prev = sorted[i];
    } else {
      parts.push(start === prev ? `${start}` : `${start}-${prev}`);
      start = sorted[i];
      prev = sorted[i];
    }
  }
  parts.push(start === prev ? `${start}` : `${start}-${prev}`);
  return parts.join(",");
}

function closeThumbDrawer(viewKey) {
  const drawer = document.getElementById(`thumb-drawer-${viewKey}`);
  if (drawer) drawer.classList.remove("visible");
}

function clearThumbSelection(viewKey) {
  const st = thumbStates[viewKey];
  if (!st) return;
  if (viewKey === "split") {
    st.selected = [];
    const startEl = document.getElementById("split-start");
    const endEl = document.getElementById("split-end");
    if (startEl) startEl.value = "1";
    if (endEl) endEl.value = String(st.totalPages || 1);
    const infoEl = document.getElementById("thumb-info-split");
    if (infoEl) {
      infoEl.textContent = st.totalPages
        ? `点击两页缩略图自动填入起止页范围（共 ${st.totalPages} 页）`
        : "点击两页缩略图自动填入起止页范围（自动切至范围提取模式）";
    }
  } else if (st.selected instanceof Set) {
    st.selected.clear();
  }
  if (viewKey === "pdfreplace") {
    const pagesInput = document.getElementById("pdfreplace-pages");
    if (pagesInput) pagesInput.value = "";
    const infoEl = document.getElementById("thumb-info-pdfreplace");
    if (infoEl && st.totalPages) {
      infoEl.textContent = `点击下方缩略图勾选目标页（共 ${st.totalPages} 页）`;
    }
  }
  updateThumbSelectionClasses(viewKey);
}

function updateThumbSelectionClasses(viewKey) {
  const grid = document.getElementById(`thumb-grid-${viewKey}`);
  const st = thumbStates[viewKey];
  if (!grid || !st) return;
  grid.querySelectorAll(".thumb-card[data-page]").forEach((card) => {
    const pno = parseInt(card.getAttribute("data-page"), 10);
    let isSel = false;
    if (viewKey === "split") {
      if (st.selected.length === 1) isSel = pno === st.selected[0];
      else if (st.selected.length >= 2) {
        const lo = Math.min(st.selected[0], st.selected[1]);
        const hi = Math.max(st.selected[0], st.selected[1]);
        isSel = pno >= lo && pno <= hi;
      }
    } else if (st.selected instanceof Set) {
      isSel = st.selected.has(pno);
    }
    card.classList.toggle("selected", isSel);
  });
}

function toggleThumbSelect(viewKey, pageNo) {
  const st = thumbStates[viewKey];
  if (!st) return;

  if (viewKey === "split") {
    if (st.selected.length === 0 || st.selected.length >= 2) {
      st.selected = [pageNo];
    } else {
      st.selected = [st.selected[0], pageNo];
    }
    const lo = Math.min(...st.selected);
    const hi = Math.max(...st.selected);
    const modeEl = document.getElementById("split-mode");
    const startEl = document.getElementById("split-start");
    const endEl = document.getElementById("split-end");
    if (modeEl) modeEl.value = "extract";
    toggleSplitInputs();
    if (startEl) startEl.value = String(lo);
    if (endEl) endEl.value = String(hi);
    const infoEl = document.getElementById("thumb-info-split");
    if (infoEl) infoEl.textContent = `已选提取范围：第 ${lo} ~ ${hi} 页（共 ${st.totalPages} 页）`;
  } else if (viewKey === "pdfreplace") {
    if (st.selected.has(pageNo)) st.selected.delete(pageNo);
    else st.selected.add(pageNo);
    const autoNameEl = document.getElementById("pdfreplace-auto-name");
    if (autoNameEl && autoNameEl.checked) {
      autoNameEl.checked = false;
      syncPdfReplaceUI();
    }
    const pagesInput = document.getElementById("pdfreplace-pages");
    const formatted = formatCompactPageList(Array.from(st.selected));
    if (pagesInput) pagesInput.value = formatted;
    const infoEl = document.getElementById("thumb-info-pdfreplace");
    if (infoEl) {
      infoEl.textContent = formatted
        ? `已勾选目标页：${formatted}（共 ${st.totalPages} 页）`
        : `点击下方缩略图勾选目标页（共 ${st.totalPages} 页）`;
    }
  } else if (viewKey === "rmblank") {
    if (st.selected.has(pageNo)) st.selected.delete(pageNo);
    else st.selected.add(pageNo);
    const infoEl = document.getElementById("thumb-info-rmblank");
    if (infoEl) {
      infoEl.textContent = `已勾选 ${st.selected.size}/${st.candidates.length} 个空白页待删除`;
    }
  }
  updateThumbSelectionClasses(viewKey);
}

async function loadThumbBatch(viewKey, startPage) {
  const st = thumbStates[viewKey];
  const drawer = document.getElementById(`thumb-drawer-${viewKey}`);
  const grid = document.getElementById(`thumb-grid-${viewKey}`);
  const infoEl = document.getElementById(`thumb-info-${viewKey}`);
  if (!st || !drawer || !grid) return;

  const prevStart = st.startPage;
  st.startPage = startPage;
  const token = ++st.reqToken;
  drawer.classList.add("visible");
  setGridMessage(grid, "正在渲染页面缩略图...");

  try {
    const res = await invoke("render_pdf_thumbnails", st.path, startPage, st.limit, 160);
    if (token !== st.reqToken) return;
    if (!res || res.status !== "success" || !res.data) {
      st.startPage = prevStart;
      setGridMessage(grid, res?.msg || "无法加载缩略图");
      showToast(res?.msg || "无法加载缩略图", "warning");
      return;
    }

    st.startPage = res.data.start_page;
    st.totalPages = res.data.total_pages;
    if (infoEl) {
      infoEl.textContent = `当前显示第 ${res.data.start_page}-${res.data.end_page} 页 / 共 ${res.data.total_pages} 页`;
    }

    grid.textContent = "";
    (res.data.thumbnails || []).forEach((item) => {
      const card = document.createElement("button");
      card.type = "button";
      card.className = "thumb-card";
      card.setAttribute("data-page", String(item.page));
      card.onclick = () => toggleThumbSelect(viewKey, item.page);

      const img = document.createElement("img");
      img.src = item.data_url;
      img.alt = `第 ${item.page} 页`;

      const lbl = document.createElement("span");
      lbl.className = "thumb-page-no";
      lbl.textContent = `第 ${item.page} 页`;

      card.appendChild(img);
      card.appendChild(lbl);
      grid.appendChild(card);
    });
    updateThumbSelectionClasses(viewKey);
  } catch (err) {
    if (token !== st.reqToken) return;
    st.startPage = prevStart;
    setGridMessage(grid, "渲染缩略图异常");
    showToast("渲染缩略图失败", "error");
  }
}

async function openPdfThumbnailPicker(viewKey) {
  const inputId = viewKey === "split" ? "split-path" : "pdfreplace-target";
  const pathVal = document.getElementById(inputId)?.value?.trim() || "";
  if (!pathVal) {
    showToast("请先选择一个单个 PDF 文件", "warning");
    return;
  }
  const st = thumbStates[viewKey];
  if (st.path !== pathVal) {
    st.path = pathVal;
    st.startPage = 1;
    st.totalPages = 0;
    if (viewKey === "split") st.selected = [];
    else st.selected = new Set();
  }
  await loadThumbBatch(viewKey, st.startPage || 1);
}

async function changeThumbPage(viewKey, delta) {
  const st = thumbStates[viewKey];
  if (!st || !st.path || !st.totalPages) return;
  const nextStart = st.startPage + delta * st.limit;
  if (nextStart < 1 || nextStart > st.totalPages) return;
  await loadThumbBatch(viewKey, nextStart);
}

async function previewBlankPdfPages(btnElement) {
  if (runningTasks.size > 0) {
    showToast("当前已有任务正在运行，请稍后再试", "warning");
    return;
  }
  const pathVal = document.getElementById("rmblank-path")?.value?.trim() || "";
  if (!pathVal) {
    showToast("请先选择一个单个 PDF 文件", "warning");
    return;
  }
  const st = thumbStates.rmblank;
  const drawer = document.getElementById("thumb-drawer-rmblank");
  const grid = document.getElementById("thumb-grid-rmblank");
  const infoEl = document.getElementById("thumb-info-rmblank");
  if (!drawer || !grid) return;

  const token = ++st.reqToken;
  st.path = pathVal;
  st.candidates = [];
  st.selected = new Set();
  drawer.classList.add("visible");
  setGridMessage(grid, "正在扫描疑似空白页并生成缩略图...");

  let originalText = btnElement ? btnElement.textContent : "";
  if (btnElement) {
    btnElement.disabled = true;
    btnElement.textContent = "扫描中...";
  }
  runningTasks.add("rmblank");
  updateGlobalRunningState();

  try {
    const detectScanned = Boolean(document.getElementById("rmblank-scanned")?.checked);
    const res = await invoke("preview_pdf_blank_pages", pathVal, 160, detectScanned);
    if (token !== st.reqToken) return;
    if (!res || res.status !== "success" || !res.data) {
      setGridMessage(grid, res?.msg || "预览扫描失败");
      showToast(res?.msg || "预览扫描失败", "warning");
      return;
    }

    const candidates = res.data.candidates || [];
    st.candidates = candidates;
    st.selected = new Set(candidates.map((c) => c.page));

    if (candidates.length === 0) {
      if (infoEl) infoEl.textContent = `扫描完成（共 ${res.data.total_pages} 页），未检测到疑似空白页`;
      setGridMessage(grid, "文档未发现疑似空白页，无需删除");
      showToast("未检测到疑似空白页", "info");
      return;
    }

    if (infoEl) infoEl.textContent = `已勾选 ${st.selected.size}/${candidates.length} 个疑似空白页待删除（点击卡片可取消勾选）`;
    grid.textContent = "";
    candidates.forEach((c) => {
      const card = document.createElement("button");
      card.type = "button";
      card.className = "thumb-card selected";
      card.setAttribute("data-page", String(c.page));
      card.onclick = () => toggleThumbSelect("rmblank", c.page);

      const img = document.createElement("img");
      img.src = c.data_url;
      img.alt = `第 ${c.page} 页`;

      const lbl = document.createElement("span");
      lbl.className = "thumb-page-no";
      lbl.textContent = `第 ${c.page} 页 · ${c.reason || "空白"}`;

      card.appendChild(img);
      card.appendChild(lbl);
      grid.appendChild(card);
    });
  } catch (err) {
    if (token !== st.reqToken) return;
    setGridMessage(grid, "空白页预览扫描失败");
    showToast("空白页预览扫描失败", "error");
  } finally {
    runningTasks.delete("rmblank");
    resetTaskProgressAndStopBtn();
    updateGlobalRunningState();
    if (btnElement) {
      btnElement.disabled = false;
      btnElement.textContent = originalText;
    }
  }
}

async function deleteSelectedBlankPages(btnElement) {
  if (runningTasks.size > 0) {
    showToast("当前已有任务正在运行，请等待完成", "warning");
    return;
  }
  const st = thumbStates.rmblank;
  const currentPath = document.getElementById("rmblank-path")?.value?.trim() || "";
  if (!st.path || st.path !== currentPath) {
    showToast("目标文件已变更，请重新点击「PDF 预览确认」", "warning");
    resetThumbState("rmblank");
    return;
  }
  const pages = Array.from(st.selected || []).sort((a, b) => a - b);
  if (pages.length === 0) {
    showToast("请先预览并至少勾选 1 个空白页", "warning");
    return;
  }
  let originalText = btnElement ? btnElement.textContent : "";
  if (btnElement) {
    btnElement.disabled = true;
    btnElement.textContent = "正在删除...";
  }
  runningTasks.add("rmblank");
  updateGlobalRunningState();
  try {
    const res = await invoke("run_rm_blank_selected_pages", st.path, pages);
    if (res && res.status === "success") {
      sessionCompletedCount += 1;
      const statEl = document.getElementById("stat-completed");
      if (statEl) statEl.textContent = String(sessionCompletedCount);
      update_terminal(`[√] ${res.msg}`, "success");
      showResultBanner("success", res.msg, st.path, st.path);
      const refreshedPath = st.path;
      resetThumbState("rmblank");
      inspectPathForInput("rmblank-path", refreshedPath);
    } else {
      update_terminal(`[!] ${res?.msg || "精准删除失败"}`, "error");
      showResultBanner("error", res?.msg || "精准删除失败", "", "");
    }
  } catch (err) {
    showToast("精准删除失败", "error");
  } finally {
    runningTasks.delete("rmblank");
    resetTaskProgressAndStopBtn();
    updateGlobalRunningState();
    if (btnElement) {
      btnElement.disabled = false;
      btnElement.textContent = originalText;
    }
  }
}

// ---------- 水印 UI 联动、OCR 提取复制、流水线交互 ----------
function applyWatermarkPreset(presetKey) {
  const modeEl = document.getElementById("pdfwm-mode");
  const txtEl = document.getElementById("pdfwm-text");
  const colEl = document.getElementById("pdfwm-color");
  const opEl = document.getElementById("pdfwm-opacity");
  const fsEl = document.getElementById("pdfwm-fontsize");
  const angEl = document.getElementById("pdfwm-angle");
  const tiledEl = document.getElementById("pdfwm-tiled");
  const posEl = document.getElementById("pdfwm-stamp-pos");
  if (modeEl) modeEl.value = "text";

  if (presetKey === "tender") {
    if (txtEl) txtEl.value = "仅供本项目投标使用 复印无效";
    if (colEl) colEl.value = "#64748b";
    if (opEl) opEl.value = "0.16";
    if (fsEl) fsEl.value = "28";
    if (angEl) angEl.value = "35";
    if (tiledEl) tiledEl.checked = true;
    if (posEl) posEl.value = "center";
  } else if (presetKey === "original" || presetKey === "copy") {
    if (txtEl) txtEl.value = presetKey === "original" ? "正  本" : "副  本";
    if (colEl) colEl.value = presetKey === "original" ? "#dc2626" : "#2563eb";
    if (opEl) opEl.value = "0.75";
    if (fsEl) fsEl.value = "34";
    if (angEl) angEl.value = "0";
    if (tiledEl) tiledEl.checked = false;
    if (posEl) posEl.value = "top_right";
  } else {
    if (txtEl) txtEl.value = "内部审阅 严禁外传";
    if (colEl) colEl.value = "#64748b";
    if (opEl) opEl.value = "0.18";
    if (fsEl) fsEl.value = "30";
    if (angEl) angEl.value = "35";
    if (tiledEl) tiledEl.checked = true;
    if (posEl) posEl.value = "center";
  }
  syncWatermarkUI();
  savePreferences();
}

function syncWatermarkUI() {
  const mode = document.getElementById("pdfwm-mode")?.value || "text";
  const addPn = Boolean(document.getElementById("pdfwm-add-pagenum")?.checked);
  const tiled = Boolean(document.getElementById("pdfwm-tiled")?.checked);
  const showPageNum = mode === "pagenum" || addPn;
  const textOpts = document.getElementById("pdfwm-text-opts");
  const imgOpts = document.getElementById("pdfwm-image-opts");
  const styleOpts = document.getElementById("pdfwm-style-opts");
  const fsWrap = document.getElementById("pdfwm-fontsize-wrap");
  const posWrap = document.getElementById("pdfwm-pos-wrap");
  const addPnWrap = document.getElementById("pdfwm-add-pagenum-wrap");
  const skipWmWrap = document.getElementById("pdfwm-skip-wm-wrap");
  const pnOpts = document.getElementById("pdfwm-pagenum-opts");

  if (textOpts) textOpts.style.display = mode === "text" ? "grid" : "none";
  if (imgOpts) imgOpts.style.display = mode === "image" ? "grid" : "none";
  if (styleOpts) styleOpts.style.display = mode === "pagenum" ? "none" : "flex";
  if (fsWrap) fsWrap.style.display = mode === "text" ? "inline-flex" : "none";
  if (posWrap) posWrap.style.display = mode !== "pagenum" && !tiled ? "inline-flex" : "none";
  if (addPnWrap) addPnWrap.style.display = mode === "pagenum" ? "none" : "inline-flex";
  if (skipWmWrap) skipWmWrap.style.display = mode === "pagenum" ? "none" : "inline-flex";
  if (pnOpts) pnOpts.style.display = showPageNum ? "flex" : "none";
}

async function copyExtractedText() {
  const text = document.getElementById("ocrextract-preview-text")?.value || "";
  if (!text) {
    showToast("当前暂无可复制的识别文本", "warning");
    return;
  }
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) {
      await navigator.clipboard.writeText(text);
    } else {
      const ta = document.getElementById("ocrextract-preview-text");
      ta.select();
      document.execCommand("copy");
    }
    showToast("识别文本已复制到剪贴板", "success");
  } catch (_) {
    showToast("复制失败", "error");
  }
}

function savePipelineStepsState() {
  try {
    localStorage.setItem(
      "qq_toolbox_pipeline_steps_v1",
      JSON.stringify(PIPELINE_STEP_ORDER.filter((s) => pipelineActiveSteps.has(s)))
    );
  } catch (_) {}
}

function loadPipelineStepsState() {
  try {
    const raw = localStorage.getItem("qq_toolbox_pipeline_steps_v1");
    if (!raw) return;
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed)) {
      const valid = parsed.filter((s) => PIPELINE_STEP_ORDER.includes(s));
      if (valid.length > 0) {
        pipelineActiveSteps = new Set(valid);
        document.querySelectorAll(".pipeline-preset-card[data-preset]").forEach((card) => {
          const pSteps = PIPELINE_PRESETS[card.getAttribute("data-preset")] || [];
          const same = pSteps.length === valid.length && pSteps.every((x) => pipelineActiveSteps.has(x));
          card.classList.toggle("active", same);
        });
      }
    }
  } catch (_) {}
}

function syncPipelineUI() {
  document.querySelectorAll(".pipeline-step-chip[data-step]").forEach((btn) => {
    const step = btn.getAttribute("data-step");
    btn.classList.toggle("active", pipelineActiveSteps.has(step));
  });
  const ordered = PIPELINE_STEP_ORDER.filter((s) => pipelineActiveSteps.has(s));
  const preview = document.getElementById("pipeline-chain-preview");
  if (preview) {
    preview.textContent = ordered.length
      ? `执行链路：${ordered.map((s) => PIPELINE_STEP_LABELS[s]).join(" → ")}`
      : "请至少点击启用 1 个流水线步骤";
  }
  const p2iOpts = document.getElementById("pipe-p2i-opts");
  if (p2iOpts) {
    p2iOpts.style.display = pipelineActiveSteps.has("pdf2img") ? "flex" : "none";
  }
  const wmOpts = document.getElementById("pipe-wm-opts");
  if (wmOpts) {
    wmOpts.style.display = pipelineActiveSteps.has("watermark") ? "flex" : "none";
  }
  const wfmtOpts = document.getElementById("pipe-wfmt-opts");
  if (wfmtOpts) {
    const showWfmt = pipelineActiveSteps.has("wordformat");
    wfmtOpts.style.display = showWfmt ? "flex" : "none";
    const pPreset = document.getElementById("pipe-wfmt-preset")?.value || "custom";
    const cHint = document.getElementById("pipe-wfmt-custom-hint");
    if (cHint) {
      cHint.textContent = pPreset.startsWith("scheme:")
        ? "将直接按所选自定义方案的标题/正文/表格/插图/页眉参数执行排版"
        : "可在「Word 排版规整」页面自由下拉选字体或保存多个自定义方案后在此切换";
    }
  }
}

// ---------- Word 多级标题与正文批量排版 UI（自由下拉选字体 + 个人方案管理） ----------
const WFMT_CUSTOM_SENTINEL = "__custom__";
const WFMT_CUSTOM_SIZE_SENTINEL = "__custom_size__";
const WFMT_ILLEGAL_FONT_RE = /[\x00-\x1f\x7f]/;

function isValidFontName(raw) {
  const s = String(raw || "").trim();
  return Boolean(s && s !== WFMT_CUSTOM_SENTINEL && s.length <= 80 && !WFMT_ILLEGAL_FONT_RE.test(s));
}

function loadWfmtCustomFonts() {
  try {
    const raw = localStorage.getItem("qq_toolbox_wfmt_custom_fonts_v1");
    if (!raw) return;
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === "object") {
      wfmtCustomFonts.cn = Array.isArray(parsed.cn) ? parsed.cn.filter(isValidFontName).slice(0, 50) : [];
      wfmtCustomFonts.en = Array.isArray(parsed.en) ? parsed.en.filter(isValidFontName).slice(0, 50) : [];
    }
  } catch (_) {}
}

function saveWfmtCustomFonts() {
  try {
    localStorage.setItem("qq_toolbox_wfmt_custom_fonts_v1", JSON.stringify(wfmtCustomFonts));
  } catch (_) {}
}

function registerCustomFont(kind, name) {
  const k = kind === "en" ? "en" : "cn";
  const cleaned = String(name || "").trim();
  if (!isValidFontName(cleaned)) return false;
  const low = cleaned.toLowerCase();
  const builtIn = k === "en"
    ? [...wfmtFontCatalog.commonEn, ...wfmtFontCatalog.installedEn]
    : [...wfmtFontCatalog.installedCn, ...wfmtFontCatalog.commonCn];
  if (builtIn.some((x) => String(x || "").toLowerCase() === low)) {
    return true;
  }
  const list = wfmtCustomFonts[k];
  if (!list.some((x) => x.toLowerCase() === low)) {
    list.unshift(cleaned);
    if (list.length > 50) list.pop();
    saveWfmtCustomFonts();
  }
  return true;
}

function openWfmtInputModal({ title, desc, placeholder, initialValue, onConfirm }) {
  const backdrop = document.getElementById("wfmt-input-backdrop");
  const titleEl = document.getElementById("wfmt-modal-title");
  const descEl = document.getElementById("wfmt-modal-desc");
  const inputEl = document.getElementById("wfmt-modal-input");
  if (!backdrop || !inputEl) return;
  if (titleEl) titleEl.textContent = title || "请输入";
  if (descEl) {
    descEl.textContent = desc || "";
    descEl.style.display = desc ? "block" : "none";
  }
  inputEl.placeholder = placeholder || "";
  inputEl.value = initialValue || "";
  wfmtInputModalCallback = typeof onConfirm === "function" ? onConfirm : null;
  backdrop.classList.add("visible");
  setTimeout(() => {
    inputEl.focus();
    inputEl.select();
  }, 10);
}

function closeWfmtInputModal() {
  const backdrop = document.getElementById("wfmt-input-backdrop");
  if (backdrop) backdrop.classList.remove("visible");
  wfmtInputModalCallback = null;
}

function confirmWfmtInputModal() {
  const inputEl = document.getElementById("wfmt-modal-input");
  const val = inputEl ? inputEl.value.trim() : "";
  const cb = wfmtInputModalCallback;
  if (!cb) {
    closeWfmtInputModal();
    return;
  }
  const keepOpen = cb(val) === false;
  if (!keepOpen) {
    closeWfmtInputModal();
  } else if (inputEl) {
    inputEl.focus();
  }
}

function populateFontSelect(selectEl, kind, desiredValue) {
  if (!selectEl) return;
  const isEn = kind === "en";
  const fallback = isEn ? "Times New Roman" : "黑体";
  const targetVal = isValidFontName(desiredValue) ? String(desiredValue).trim() : fallback;
  const seen = new Set();

  const appendGroup = (label, items) => {
    const unique = [];
    (items || []).forEach((item) => {
      const f = String(item || "").trim();
      if (!isValidFontName(f)) return;
      const key = f.toLowerCase();
      if (seen.has(key)) return;
      seen.add(key);
      unique.push(f);
    });
    if (unique.length === 0) return;
    const og = document.createElement("optgroup");
    og.label = label;
    unique.forEach((f) => {
      const opt = document.createElement("option");
      opt.value = f;
      opt.textContent = f;
      og.appendChild(opt);
    });
    selectEl.appendChild(og);
  };

  selectEl.textContent = "";
  if (isEn) {
    appendGroup("常用西文 / 数字字体", wfmtFontCatalog.commonEn);
    if (wfmtFontCatalog.installedEn.length > 0) {
      appendGroup("本机已安装其他字体", wfmtFontCatalog.installedEn);
    }
    appendGroup("我添加的字体", wfmtCustomFonts.en);
  } else {
    if (wfmtFontCatalog.installedCn.length > 0) {
      appendGroup("本机已安装中文字体", wfmtFontCatalog.installedCn);
    }
    appendGroup("常用办公 / 公文字体", wfmtFontCatalog.commonCn);
    appendGroup("我添加的字体", wfmtCustomFonts.cn);
  }

  // 若当前值尚未在系统字体或常用列表中，单独补项以防刷新时丢失已选字体
  if (!seen.has(targetVal.toLowerCase())) {
    const ogCur = document.createElement("optgroup");
    ogCur.label = "当前已选";
    const optCur = document.createElement("option");
    optCur.value = targetVal;
    optCur.textContent = targetVal;
    ogCur.appendChild(optCur);
    selectEl.insertBefore(ogCur, selectEl.firstChild);
  }

  const ogCustom = document.createElement("optgroup");
  ogCustom.label = "其他字体";
  const optCustom = document.createElement("option");
  optCustom.value = WFMT_CUSTOM_SENTINEL;
  optCustom.textContent = "＋ 手动输入其他字体...";
  ogCustom.appendChild(optCustom);
  selectEl.appendChild(ogCustom);

  // 忽略大小写回匹配真实 option value
  const matchedOpt = Array.from(selectEl.options).find(
    (o) => o.value !== WFMT_CUSTOM_SENTINEL && o.value.toLowerCase() === targetVal.toLowerCase()
  );
  selectEl.value = matchedOpt ? matchedOpt.value : targetVal;
  selectEl.dataset.prevValue = selectEl.value;
}

function handleFontSelectChange(selectEl, kind, onApplied) {
  if (!selectEl) return;
  const fallback = kind === "en" ? "Times New Roman" : "黑体";
  const prev = isValidFontName(selectEl.dataset.prevValue) ? selectEl.dataset.prevValue : fallback;
  if (selectEl.value === WFMT_CUSTOM_SENTINEL) {
    selectEl.value = prev;
    openWfmtInputModal({
      title: kind === "en" ? "手动输入西文 / 数字字体名" : "手动输入中文字体名",
      desc: "输入 Word 可识别的字体名称（如：方正小标宋简体、思源黑体 CN、Calibri），确认后会自动加入下拉列表。",
      placeholder: kind === "en" ? "例如：Calibri / Garamond" : "例如：方正小标宋简体 / 仿宋_GB2312",
      initialValue: "",
      onConfirm: (val) => {
        if (!isValidFontName(val)) {
          showToast("请输入有效的字体名称（不可包含控制字符）", "warning");
          return false;
        }
        registerCustomFont(kind, val);
        // 先在当前下拉框解析规范大小写值，再回调写入状态（例如 H1~H6 wfmtHeadingsState），最后统一刷新全页面下拉框
        populateFontSelect(selectEl, kind, val);
        const resolved = selectEl.value;
        selectEl.dataset.prevValue = resolved;
        if (typeof onApplied === "function") onApplied(resolved);
        refreshAllWfmtFontSelects();
        showToast(`已添加并选用字体：${resolved}`, "info");
        return true;
      },
    });
    return;
  }
  const chosen = isValidFontName(selectEl.value) ? selectEl.value : prev;
  selectEl.dataset.prevValue = chosen;
  if (typeof onApplied === "function") onApplied(chosen);
}

function refreshAllWfmtFontSelects() {
  const staticPairs = [
    ["wfmt-batch-cn", "cn", "黑体"],
    ["wfmt-batch-en", "en", "Times New Roman"],
    ["wfmt-body-cn", "cn", WFMT_DEFAULT_CONFIG.body.cn],
    ["wfmt-body-en", "en", WFMT_DEFAULT_CONFIG.body.en],
    ["wfmt-tbl-cn", "cn", WFMT_DEFAULT_CONFIG.table.cn],
    ["wfmt-tbl-en", "en", WFMT_DEFAULT_CONFIG.table.en],
  ];
  staticPairs.forEach(([id, kind, fallback]) => {
    const el = document.getElementById(id);
    if (!el) return;
    const cur = isValidFontName(el.value) ? el.value : (isValidFontName(el.dataset.prevValue) ? el.dataset.prevValue : fallback);
    populateFontSelect(el, kind, cur);
  });
  renderWordFormatHeadingRows();
}

async function loadSystemFonts() {
  if (systemFontsLoaded || systemFontsLoading || !window.pywebview || !window.pywebview.api) return;
  systemFontsLoading = true;
  try {
    const res = await invoke("get_system_fonts");
    const data = res && res.data ? res.data : null;
    if (!data) return;
    systemFontsLoaded = true;
    wfmtFontCatalog = {
      installedCn: Array.isArray(data.installed_cn) ? data.installed_cn : [],
      installedEn: Array.isArray(data.installed_en) ? data.installed_en : [],
      commonCn: Array.isArray(data.common_cn) && data.common_cn.length ? data.common_cn : [...WFMT_FALLBACK_CN_FONTS],
      commonEn: Array.isArray(data.common_en) && data.common_en.length ? data.common_en : [...WFMT_FALLBACK_EN_FONTS],
    };
    const badge = document.getElementById("wfmt-font-count-badge");
    if (badge) {
      if (wfmtFontCatalog.installedCn.length > 0 || wfmtFontCatalog.installedEn.length > 0) {
        badge.textContent = `本机已装 中文 ${wfmtFontCatalog.installedCn.length} 款 · 西文 ${wfmtFontCatalog.installedEn.length} 款`;
      } else {
        badge.textContent = "内置常用字体";
      }
    }
    refreshAllWfmtFontSelects();
  } catch (err) {
    console.warn("Failed to load system fonts:", err);
  } finally {
    systemFontsLoading = false;
  }
}

function applyBatchWfmtFonts(includeBodyAndTable) {
  const cnEl = document.getElementById("wfmt-batch-cn");
  const enEl = document.getElementById("wfmt-batch-en");
  const cnFont = cnEl && isValidFontName(cnEl.value) ? cnEl.value : "";
  const enFont = enEl && isValidFontName(enEl.value) ? enEl.value : "";
  if (!cnFont && !enFont) {
    showToast("请先在上方下拉框选择要批量应用的中文字体或西文字体", "warning");
    return;
  }
  for (let lvl = 1; lvl <= 6; lvl += 1) {
    if (!wfmtHeadingsState[lvl]) {
      wfmtHeadingsState[lvl] = JSON.parse(JSON.stringify(WFMT_DEFAULT_CONFIG.headings[lvl]));
    }
    if (cnFont) wfmtHeadingsState[lvl].cn_font = cnFont;
    if (enFont) wfmtHeadingsState[lvl].en_font = enFont;
  }
  if (includeBodyAndTable) {
    if (cnFont) {
      populateFontSelect(document.getElementById("wfmt-body-cn"), "cn", cnFont);
      populateFontSelect(document.getElementById("wfmt-tbl-cn"), "cn", cnFont);
    }
    if (enFont) {
      populateFontSelect(document.getElementById("wfmt-body-en"), "en", enFont);
      populateFontSelect(document.getElementById("wfmt-tbl-en"), "en", enFont);
    }
  }
  renderWordFormatHeadingRows();
  saveWfmtHeadingsState();
  savePreferences();
  const label = [cnFont, enFont].filter(Boolean).join(" + ");
  showToast(
    includeBodyAndTable
      ? `已将「${label}」同步应用到标题 1~6、正文与表格`
      : `已将「${label}」批量应用到全部标题 1~6`,
    "success"
  );
}

function saveWfmtHeadingsState() {
  try {
    localStorage.setItem(
      "qq_toolbox_wfmt_headings_v1",
      JSON.stringify({ schemeId: activeWfmtSchemeId, headings: wfmtHeadingsState })
    );
  } catch (_) {}
}

const WFMT_VALID_ALIGNS = new Set(["left", "center", "right", "keep"]);

function sanitizeWfmtHeadingRule(lvl, item, fallbackRule) {
  const base = fallbackRule || WFMT_DEFAULT_CONFIG.headings[lvl];
  const src = item && typeof item === "object" ? item : {};
  const cn = isValidFontName(src.cn_font) ? String(src.cn_font).trim() : base.cn_font;
  const en = isValidFontName(src.en_font) ? String(src.en_font).trim() : base.en_font;
  const rawSz = parseFloat(src.size_pt);
  const sz = Number.isFinite(rawSz) && rawSz >= 5 && rawSz <= 96 ? String(Number(rawSz.toFixed(2))) : String(base.size_pt);
  const col = typeof src.color === "string" && /^#[0-9a-fA-F]{6}$/.test(src.color.trim()) ? src.color.trim() : base.color;
  const al = typeof src.align === "string" && WFMT_VALID_ALIGNS.has(src.align) ? src.align : base.align;
  const rawSb = parseFloat(src.space_before);
  const sb = Number.isFinite(rawSb) && rawSb >= 0 ? Math.min(120, Math.round(rawSb * 100) / 100) : base.space_before;
  const rawSa = parseFloat(src.space_after);
  const sa = Number.isFinite(rawSa) && rawSa >= 0 ? Math.min(120, Math.round(rawSa * 100) / 100) : base.space_after;
  return {
    enabled: typeof src.enabled === "boolean" ? src.enabled : Boolean(base.enabled),
    cn_font: cn,
    en_font: en,
    size_pt: sz,
    bold: typeof src.bold === "boolean" ? src.bold : Boolean(base.bold),
    italic: typeof src.italic === "boolean" ? src.italic : Boolean(base.italic),
    color: col,
    align: al,
    space_before: sb,
    space_after: sa,
  };
}

function loadWfmtHeadingsState() {
  try {
    const raw = localStorage.getItem("qq_toolbox_wfmt_headings_v1");
    if (!raw) return;
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === "object") {
      if (typeof parsed.schemeId === "string") {
        activeWfmtSchemeId = parsed.schemeId;
      }
      const baseHeadings = WFMT_DEFAULT_CONFIG.headings;
      wfmtHeadingsState = JSON.parse(JSON.stringify(baseHeadings));
      if (parsed.headings && typeof parsed.headings === "object") {
        for (let lvl = 1; lvl <= 6; lvl += 1) {
          const item = parsed.headings[lvl] || parsed.headings[String(lvl)];
          wfmtHeadingsState[lvl] = sanitizeWfmtHeadingRule(lvl, item, baseHeadings[lvl]);
        }
      }
    }
  } catch (_) {}
}

function loadWfmtUserSchemes() {
  try {
    const raw = localStorage.getItem("qq_toolbox_wfmt_schemes_v1");
    if (!raw) {
      wfmtUserSchemes = [];
      return;
    }
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) {
      wfmtUserSchemes = [];
      return;
    }
    wfmtUserSchemes = parsed
      .filter((s) => s && typeof s === "object" && typeof s.id === "string" && typeof s.name === "string" && s.name.trim() && s.config && typeof s.config === "object")
      .slice(0, 30);
  } catch (_) {
    wfmtUserSchemes = [];
  }
}

function saveWfmtUserSchemes() {
  try {
    localStorage.setItem("qq_toolbox_wfmt_schemes_v1", JSON.stringify(wfmtUserSchemes));
  } catch (_) {}
}

function renderWfmtSchemeSelects() {
  const schemeSel = document.getElementById("wfmt-scheme-select");
  const delBtn = document.getElementById("wfmt-del-scheme-btn");
  if (schemeSel) {
    const hasActive = wfmtUserSchemes.some((s) => s.id === activeWfmtSchemeId);
    if (!hasActive) activeWfmtSchemeId = "";
    schemeSel.textContent = "";
    const defOpt = document.createElement("option");
    defOpt.value = "";
    defOpt.textContent = "自由自定义（自动记忆当前配置）";
    schemeSel.appendChild(defOpt);
    if (wfmtUserSchemes.length > 0) {
      const og = document.createElement("optgroup");
      og.label = "我保存的方案";
      wfmtUserSchemes.forEach((s) => {
        const opt = document.createElement("option");
        opt.value = s.id;
        opt.textContent = s.name;
        og.appendChild(opt);
      });
      schemeSel.appendChild(og);
    }
    schemeSel.value = activeWfmtSchemeId;
  }
  if (delBtn) {
    delBtn.disabled = !activeWfmtSchemeId;
  }

  const pipeSel = document.getElementById("pipe-wfmt-preset");
  if (pipeSel) {
    const prev = pipeSel.value || "custom";
    pipeSel.textContent = "";
    const curOpt = document.createElement("option");
    curOpt.value = "custom";
    curOpt.textContent = "同步「Word 排版规整」面板当前配置（推荐）";
    pipeSel.appendChild(curOpt);
    if (wfmtUserSchemes.length > 0) {
      const og = document.createElement("optgroup");
      og.label = "我保存的排版方案";
      wfmtUserSchemes.forEach((s) => {
        const opt = document.createElement("option");
        opt.value = `scheme:${s.id}`;
        opt.textContent = `方案：${s.name}`;
        og.appendChild(opt);
      });
      pipeSel.appendChild(og);
    }
    const stillValid = Array.from(pipeSel.options).some((o) => o.value === prev);
    pipeSel.value = stillValid ? prev : "custom";
  }
}

function openWfmtSaveSchemeModal() {
  const currentScheme = wfmtUserSchemes.find((s) => s.id === activeWfmtSchemeId);
  openWfmtInputModal({
    title: "保存当前配置为个人排版方案",
    desc: "将当前标题 1~6、正文、表格、插图与页眉页码全部设置保存下来，下次可直接下拉切换（同名将覆盖更新）。",
    placeholder: "例如：某省招投标技术标 / 内部汇报格式",
    initialValue: currentScheme ? currentScheme.name : "",
    onConfirm: (rawName) => {
      const name = String(rawName || "").trim();
      if (!name || name.length > 40 || WFMT_ILLEGAL_FONT_RE.test(name)) {
        showToast("请输入 1 ~ 40 字的有效方案名称", "warning");
        return false;
      }
      const snapshot = collectWordFormatConfig();
      const existing = wfmtUserSchemes.find((s) => s.name === name);
      if (existing) {
        existing.config = snapshot;
        existing.updatedAt = Date.now();
        activeWfmtSchemeId = existing.id;
      } else {
        if (wfmtUserSchemes.length >= 30) {
          showToast("最多支持保存 30 个自定义方案，请先删除不再使用的旧方案", "warning");
          return false;
        }
        const id = `u_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`;
        wfmtUserSchemes.unshift({ id, name, config: snapshot, updatedAt: Date.now() });
        activeWfmtSchemeId = id;
      }
      saveWfmtUserSchemes();
      saveWfmtHeadingsState();
      renderWfmtSchemeSelects();
      showToast(`已保存排版方案：「${name}」`, "success");
      return true;
    },
  });
}

function formatLinePresetKey(rule, value) {
  const r = String(rule || "multiple");
  const v = Number(value);
  if (r === "keep") return "keep:0";
  if (r === "exact") return `exact:${Number.isFinite(v) ? v : 28}`;
  if (r === "multiple" && Number.isFinite(v) && Math.abs(v - 1.0) < 1e-6) return "multiple:1.0";
  return `${r}:${Number.isFinite(v) ? v : 1.5}`;
}

function applyWordFormatConfigObject(cfg, shouldSave = true) {
  if (!cfg || typeof cfg !== "object") return;
  const baseH = WFMT_DEFAULT_CONFIG.headings;
  for (let lvl = 1; lvl <= 6; lvl += 1) {
    const item = cfg.headings ? (cfg.headings[lvl] || cfg.headings[String(lvl)]) : null;
    wfmtHeadingsState[lvl] = sanitizeWfmtHeadingRule(lvl, item, baseH[lvl]);
  }
  const setVal = (id, v) => {
    const el = document.getElementById(id);
    if (!el || v === undefined || v === null) return;
    const s = String(v);
    if (el.tagName === "SELECT") {
      if (Array.from(el.options).some((o) => o.value === s)) el.value = s;
    } else {
      el.value = s;
    }
  };
  const setChk = (id, v) => {
    const el = document.getElementById(id);
    if (el && typeof v === "boolean") el.checked = v;
  };
  const lineKey = cfg.line_rule ? formatLinePresetKey(cfg.line_rule, cfg.line_value ?? 1.5) : WFMT_DEFAULT_CONFIG.linePreset;
  setVal("wfmt-line-preset", lineKey);
  setChk("wfmt-sync-num", cfg.sync_numbering !== undefined ? Boolean(cfg.sync_numbering) : true);
  setChk("wfmt-detect-fake", Boolean(cfg.detect_fake_headings));
  setChk("wfmt-update-fields", Boolean(cfg.update_fields));

  if (cfg.body && typeof cfg.body === "object") {
    setChk("wfmt-format-body", Boolean(cfg.body.enabled));
    populateFontSelect(document.getElementById("wfmt-body-cn"), "cn", cfg.body.cn_font || WFMT_DEFAULT_CONFIG.body.cn);
    populateFontSelect(document.getElementById("wfmt-body-en"), "en", cfg.body.en_font || WFMT_DEFAULT_CONFIG.body.en);
    setVal("wfmt-body-size", cfg.body.size_pt ?? WFMT_DEFAULT_CONFIG.body.size);
    setVal("wfmt-body-color", cfg.body.color || WFMT_DEFAULT_CONFIG.body.color);
    setVal("wfmt-body-indent", cfg.body.first_line_chars ?? WFMT_DEFAULT_CONFIG.body.indent);
    const bLine = cfg.body.line_rule ? formatLinePresetKey(cfg.body.line_rule, cfg.body.line_value ?? 1.5) : WFMT_DEFAULT_CONFIG.body.line;
    setVal("wfmt-body-line", bLine);
  }
  if (cfg.tables && typeof cfg.tables === "object") {
    setChk("wfmt-format-tables", Boolean(cfg.tables.enabled));
    populateFontSelect(document.getElementById("wfmt-tbl-cn"), "cn", cfg.tables.cn_font || WFMT_DEFAULT_CONFIG.table.cn);
    populateFontSelect(document.getElementById("wfmt-tbl-en"), "en", cfg.tables.en_font || WFMT_DEFAULT_CONFIG.table.en);
    setVal("wfmt-tbl-size", cfg.tables.size_pt ?? WFMT_DEFAULT_CONFIG.table.size);
    setVal("wfmt-tbl-color", cfg.tables.color || WFMT_DEFAULT_CONFIG.table.color);
    setChk("wfmt-tbl-bold-hdr", cfg.tables.bold_header !== undefined ? Boolean(cfg.tables.bold_header) : true);
    setChk("wfmt-tbl-repeat-hdr", cfg.tables.repeat_header !== undefined ? Boolean(cfg.tables.repeat_header) : true);
    setChk("wfmt-tbl-cant-split", cfg.tables.prevent_row_split !== undefined ? Boolean(cfg.tables.prevent_row_split) : true);
    setChk("wfmt-tbl-autofit", cfg.tables.autofit_width !== undefined ? Boolean(cfg.tables.autofit_width) : true);
  }
  if (cfg.images && typeof cfg.images === "object") {
    setChk("wfmt-format-images", Boolean(cfg.images.enabled));
    setVal("wfmt-img-pct", cfg.images.max_width_pct ?? 88);
    setVal("wfmt-img-mode", cfg.images.scale_mode || "shrink_only");
    setChk("wfmt-img-center", cfg.images.center_align !== undefined ? Boolean(cfg.images.center_align) : true);
  }
  if (cfg.header_footer && typeof cfg.header_footer === "object") {
    setChk("wfmt-format-hf", Boolean(cfg.header_footer.enabled));
    setVal("wfmt-hf-text", cfg.header_footer.header_text || "");
    setVal("wfmt-hf-align", cfg.header_footer.header_align || "center");
    setVal("wfmt-hf-pn", cfg.header_footer.page_number_format || "x_of_y");
    setChk("wfmt-hf-skip-first", cfg.header_footer.skip_first_page !== undefined ? Boolean(cfg.header_footer.skip_first_page) : true);
  }

  renderWordFormatHeadingRows();
  syncWordFormatUI();
  if (shouldSave) {
    saveWfmtHeadingsState();
    savePreferences();
  }
}

function onWfmtSchemeSelected(schemeId) {
  activeWfmtSchemeId = String(schemeId || "");
  const delBtn = document.getElementById("wfmt-del-scheme-btn");
  if (delBtn) delBtn.disabled = !activeWfmtSchemeId;
  if (!activeWfmtSchemeId) {
    saveWfmtHeadingsState();
    return;
  }
  const found = wfmtUserSchemes.find((s) => s.id === activeWfmtSchemeId);
  if (!found) {
    activeWfmtSchemeId = "";
    renderWfmtSchemeSelects();
    return;
  }
  applyWordFormatConfigObject(found.config, true);
  showToast(`已切换至方案：「${found.name}」`, "info");
}

function deleteSelectedWfmtScheme() {
  if (!activeWfmtSchemeId) return;
  const idx = wfmtUserSchemes.findIndex((s) => s.id === activeWfmtSchemeId);
  if (idx < 0) return;
  const removed = wfmtUserSchemes.splice(idx, 1)[0];
  activeWfmtSchemeId = "";
  saveWfmtUserSchemes();
  saveWfmtHeadingsState();
  renderWfmtSchemeSelects();
  syncPipelineUI();
  savePreferences();
  showToast(`已删除方案：「${removed.name}」`, "info");
}

function resetWordFormatDefaults() {
  activeWfmtSchemeId = "";
  const d = WFMT_DEFAULT_CONFIG;
  wfmtHeadingsState = JSON.parse(JSON.stringify(d.headings));
  populateFontSelect(document.getElementById("wfmt-batch-cn"), "cn", "黑体");
  populateFontSelect(document.getElementById("wfmt-batch-en"), "en", "Times New Roman");
  populateFontSelect(document.getElementById("wfmt-body-cn"), "cn", d.body.cn);
  populateFontSelect(document.getElementById("wfmt-body-en"), "en", d.body.en);
  populateFontSelect(document.getElementById("wfmt-tbl-cn"), "cn", d.table.cn);
  populateFontSelect(document.getElementById("wfmt-tbl-en"), "en", d.table.en);
  const setVal = (id, v) => { const el = document.getElementById(id); if (el) el.value = String(v); };
  setVal("wfmt-line-preset", d.linePreset);
  setVal("wfmt-body-size", d.body.size);
  setVal("wfmt-body-color", d.body.color);
  setVal("wfmt-body-indent", d.body.indent);
  setVal("wfmt-body-line", d.body.line);
  setVal("wfmt-tbl-size", d.table.size);
  setVal("wfmt-tbl-color", d.table.color);
  const tblHdr = document.getElementById("wfmt-tbl-bold-hdr");
  if (tblHdr) tblHdr.checked = true;
  renderWfmtSchemeSelects();
  renderWordFormatHeadingRows();
  syncWordFormatUI();
  saveWfmtHeadingsState();
  savePreferences();
  showToast("已恢复初始默认排版参数", "info");
}

function parseLinePresetValue(raw) {
  const parts = String(raw || "multiple:1.5").split(":");
  const rule = parts[0] || "multiple";
  const val = parseFloat(parts[1] || "1.5");
  return { line_rule: rule, line_value: Number.isFinite(val) ? val : 1.5 };
}

function renderWordFormatHeadingRows() {
  const tbody = document.getElementById("wfmt-heading-tbody");
  if (!tbody) return;
  tbody.textContent = "";

  for (let lvl = 1; lvl <= 6; lvl += 1) {
    const rule = wfmtHeadingsState[lvl] || WFMT_DEFAULT_CONFIG.headings[lvl];
    const baseDefaultH = WFMT_DEFAULT_CONFIG.headings[lvl];
    const tr = document.createElement("tr");
    if (!rule.enabled) tr.classList.add("is-disabled");

    // 1. 级别复选框
    const tdLvl = document.createElement("td");
    const lbl = document.createElement("label");
    lbl.className = "wfmt-lvl-label";
    const chk = document.createElement("input");
    chk.type = "checkbox";
    chk.checked = Boolean(rule.enabled);
    chk.onchange = () => {
      rule.enabled = chk.checked;
      tr.classList.toggle("is-disabled", !rule.enabled);
      saveWfmtHeadingsState();
    };
    const sp = document.createElement("span");
    sp.textContent = `标题 ${lvl}`;
    lbl.appendChild(chk);
    lbl.appendChild(sp);
    tdLvl.appendChild(lbl);
    tr.appendChild(tdLvl);

    // 2. 中文字体（真下拉菜单）
    const tdCn = document.createElement("td");
    const selCn = document.createElement("select");
    selCn.className = "wfmt-font-select";
    selCn.setAttribute("data-font-kind", "cn");
    selCn.setAttribute("aria-label", `标题 ${lvl} 中文字体`);
    selCn.style.width = "100%";
    populateFontSelect(selCn, "cn", rule.cn_font || baseDefaultH.cn_font);
    selCn.onchange = () => {
      handleFontSelectChange(selCn, "cn", (chosen) => {
        rule.cn_font = chosen;
        saveWfmtHeadingsState();
      });
    };
    tdCn.appendChild(selCn);
    tr.appendChild(tdCn);

    // 3. 西文 / 数字字体（真下拉菜单）
    const tdEn = document.createElement("td");
    const selEn = document.createElement("select");
    selEn.className = "wfmt-font-select";
    selEn.setAttribute("data-font-kind", "en");
    selEn.setAttribute("aria-label", `标题 ${lvl} 西文字体`);
    selEn.style.width = "100%";
    populateFontSelect(selEn, "en", rule.en_font || baseDefaultH.en_font);
    selEn.onchange = () => {
      handleFontSelectChange(selEn, "en", (chosen) => {
        rule.en_font = chosen;
        saveWfmtHeadingsState();
      });
    };
    tdEn.appendChild(selEn);
    tr.appendChild(tdEn);

    // 4. 字号（完整中式字号 + 自定义磅值）
    const tdSz = document.createElement("td");
    const selSz = document.createElement("select");
    selSz.style.width = "100%";
    let matchedSz = false;
    WFMT_SIZE_OPTIONS.forEach((opt) => {
      const o = document.createElement("option");
      o.value = opt.val;
      o.textContent = opt.label;
      if (String(rule.size_pt) === opt.val) {
        o.selected = true;
        matchedSz = true;
      }
      selSz.appendChild(o);
    });
    if (!matchedSz) {
      const customOpt = document.createElement("option");
      customOpt.value = String(rule.size_pt);
      customOpt.textContent = `自定义 (${rule.size_pt}pt)`;
      customOpt.selected = true;
      selSz.appendChild(customOpt);
    }
    const customSzOpt = document.createElement("option");
    customSzOpt.value = WFMT_CUSTOM_SIZE_SENTINEL;
    customSzOpt.textContent = "＋ 自定义磅值...";
    selSz.appendChild(customSzOpt);
    selSz.dataset.prevValue = String(rule.size_pt);
    selSz.onchange = () => {
      if (selSz.value === WFMT_CUSTOM_SIZE_SENTINEL) {
        selSz.value = selSz.dataset.prevValue || String(rule.size_pt);
        openWfmtInputModal({
          title: `设置标题 ${lvl} 自定义字号 (pt)`,
          desc: "输入 5 ~ 96 之间的磅值（支持小数，如 13.5 或 15）。",
          placeholder: "例如：13.5",
          initialValue: String(rule.size_pt),
          onConfirm: (val) => {
            const num = parseFloat(val);
            if (!Number.isFinite(num) || num < 5 || num > 96) {
              showToast("字号磅值必须在 5 ~ 96 之间", "warning");
              return false;
            }
            rule.size_pt = String(Number(num.toFixed(2)));
            saveWfmtHeadingsState();
            renderWordFormatHeadingRows();
            return true;
          },
        });
        return;
      }
      rule.size_pt = selSz.value;
      selSz.dataset.prevValue = selSz.value;
      saveWfmtHeadingsState();
    };
    tdSz.appendChild(selSz);
    tr.appendChild(tdSz);

    // 5. 加粗 / 斜体切换按钮
    const tdBi = document.createElement("td");
    tdBi.style.whiteSpace = "nowrap";
    const btnB = document.createElement("button");
    btnB.type = "button";
    btnB.className = "wfmt-style-toggle" + (rule.bold ? " active" : "");
    btnB.title = "加粗";
    btnB.textContent = "B";
    btnB.onclick = () => {
      rule.bold = !rule.bold;
      btnB.classList.toggle("active", rule.bold);
      saveWfmtHeadingsState();
    };
    const btnI = document.createElement("button");
    btnI.type = "button";
    btnI.className = "wfmt-style-toggle" + (rule.italic ? " active" : "");
    btnI.style.marginLeft = "4px";
    btnI.style.fontStyle = "italic";
    btnI.title = "斜体";
    btnI.textContent = "I";
    btnI.onclick = () => {
      rule.italic = !rule.italic;
      btnI.classList.toggle("active", rule.italic);
      saveWfmtHeadingsState();
    };
    tdBi.appendChild(btnB);
    tdBi.appendChild(btnI);
    tr.appendChild(tdBi);

    // 6. 颜色
    const tdCol = document.createElement("td");
    const inCol = document.createElement("input");
    inCol.type = "color";
    inCol.value = /^#[0-9a-fA-F]{6}$/.test(rule.color || "") ? rule.color : "#000000";
    inCol.onchange = () => {
      rule.color = inCol.value;
      saveWfmtHeadingsState();
    };
    tdCol.appendChild(inCol);
    tr.appendChild(tdCol);

    // 7. 对齐
    const tdAl = document.createElement("td");
    const selAl = document.createElement("select");
    selAl.style.width = "100%";
    [
      ["left", "左对齐"],
      ["center", "居中"],
      ["right", "右对齐"],
      ["keep", "保持"],
    ].forEach(([v, t]) => {
      const o = document.createElement("option");
      o.value = v;
      o.textContent = t;
      if ((rule.align || "left") === v) o.selected = true;
      selAl.appendChild(o);
    });
    selAl.onchange = () => {
      rule.align = selAl.value;
      saveWfmtHeadingsState();
    };
    tdAl.appendChild(selAl);
    tr.appendChild(tdAl);

    // 8. 段前
    const tdSb = document.createElement("td");
    const inSb = document.createElement("input");
    inSb.type = "number";
    inSb.min = "0";
    inSb.max = "120";
    inSb.step = "1";
    inSb.style.width = "54px";
    inSb.value = String(rule.space_before ?? 6);
    inSb.onchange = () => {
      const v = parseFloat(inSb.value);
      rule.space_before = Number.isFinite(v) && v >= 0 ? Math.min(120, v) : 0;
      inSb.value = String(rule.space_before);
      saveWfmtHeadingsState();
    };
    tdSb.appendChild(inSb);
    tr.appendChild(tdSb);

    // 9. 段后
    const tdSa = document.createElement("td");
    const inSa = document.createElement("input");
    inSa.type = "number";
    inSa.min = "0";
    inSa.max = "120";
    inSa.step = "1";
    inSa.style.width = "54px";
    inSa.value = String(rule.space_after ?? 4);
    inSa.onchange = () => {
      const v = parseFloat(inSa.value);
      rule.space_after = Number.isFinite(v) && v >= 0 ? Math.min(120, v) : 0;
      inSa.value = String(rule.space_after);
      saveWfmtHeadingsState();
    };
    tdSa.appendChild(inSa);
    tr.appendChild(tdSa);

    tbody.appendChild(tr);
  }
}

function closeWordFormatPreview() {
  wfmtPreviewToken += 1;
  const box = document.getElementById("wfmt-preview-box");
  if (box) box.classList.remove("visible");
}

function normalizeWfmtFontFields() {
  const d = WFMT_DEFAULT_CONFIG;
  [
    ["wfmt-batch-cn", "cn", "黑体"],
    ["wfmt-batch-en", "en", "Times New Roman"],
    ["wfmt-body-cn", "cn", d.body.cn],
    ["wfmt-body-en", "en", d.body.en],
    ["wfmt-tbl-cn", "cn", d.table.cn],
    ["wfmt-tbl-en", "en", d.table.en],
  ].forEach(([id, kind, fallback]) => {
    const el = document.getElementById(id);
    if (el && !isValidFontName(el.value)) {
      populateFontSelect(el, kind, fallback);
    }
  });
}

function syncWordFormatUI() {
  normalizeWfmtFontFields();
  const bodyBox = document.getElementById("wfmt-body-opts");
  const tblBox = document.getElementById("wfmt-table-opts");
  const imgBox = document.getElementById("wfmt-image-opts");
  const hfBox = document.getElementById("wfmt-hf-opts");
  const bodyOn = Boolean(document.getElementById("wfmt-format-body")?.checked);
  const tblOn = Boolean(document.getElementById("wfmt-format-tables")?.checked);
  const imgOn = Boolean(document.getElementById("wfmt-format-images")?.checked);
  const hfOn = Boolean(document.getElementById("wfmt-format-hf")?.checked);
  if (bodyBox) bodyBox.classList.toggle("visible", bodyOn);
  if (tblBox) tblBox.classList.toggle("visible", tblOn);
  if (imgBox) imgBox.classList.toggle("visible", imgOn);
  if (hfBox) hfBox.classList.toggle("visible", hfOn);
}

function collectWordFormatConfig() {
  normalizeWfmtFontFields();
  const defObj = WFMT_DEFAULT_CONFIG;
  const lineCfg = parseLinePresetValue(document.getElementById("wfmt-line-preset")?.value || defObj.linePreset);
  const bodyLineCfg = parseLinePresetValue(document.getElementById("wfmt-body-line")?.value || defObj.body.line);
  const headingsPayload = {};
  for (let lvl = 1; lvl <= 6; lvl += 1) {
    const cleanH = sanitizeWfmtHeadingRule(lvl, wfmtHeadingsState[lvl], defObj.headings[lvl]);
    headingsPayload[String(lvl)] = {
      enabled: cleanH.enabled,
      cn_font: cleanH.cn_font,
      en_font: cleanH.en_font,
      size_pt: parseFloat(cleanH.size_pt),
      bold: cleanH.bold,
      italic: cleanH.italic,
      color: cleanH.color,
      align: cleanH.align,
      space_before: cleanH.space_before,
      space_after: cleanH.space_after,
    };
  }
  const bodyEnabled = Boolean(document.getElementById("wfmt-format-body")?.checked);
  const indentRaw = parseFloat(document.getElementById("wfmt-body-indent")?.value || "");
  const safeIndent = bodyEnabled
    ? (Number.isFinite(indentRaw) ? Math.min(10, Math.max(0, indentRaw)) : defObj.body.indent)
    : defObj.body.indent;

  const imgEnabled = Boolean(document.getElementById("wfmt-format-images")?.checked);
  const imgPctRaw = parseFloat(document.getElementById("wfmt-img-pct")?.value || "88");
  const safeImgPct = imgEnabled && Number.isFinite(imgPctRaw) ? Math.min(100, Math.max(20, imgPctRaw)) : 88;

  const pickFont = (id, fallback) => {
    const v = document.getElementById(id)?.value;
    return isValidFontName(v) ? String(v).trim() : fallback;
  };

  return {
    preset: "tender",
    line_rule: lineCfg.line_rule,
    line_value: lineCfg.line_value,
    headings: headingsPayload,
    detect_fake_headings: Boolean(document.getElementById("wfmt-detect-fake")?.checked),
    promote_fake_outline: true,
    sync_numbering: Boolean(document.getElementById("wfmt-sync-num")?.checked ?? true),
    clear_heading_indent: true,
    update_fields: Boolean(document.getElementById("wfmt-update-fields")?.checked),
    body: {
      enabled: bodyEnabled,
      cn_font: pickFont("wfmt-body-cn", defObj.body.cn),
      en_font: pickFont("wfmt-body-en", defObj.body.en),
      size_pt: parseFloat(document.getElementById("wfmt-body-size")?.value || defObj.body.size),
      bold: false,
      italic: false,
      color: document.getElementById("wfmt-body-color")?.value || defObj.body.color,
      align: "both",
      first_line_chars: safeIndent,
      line_rule: bodyLineCfg.line_rule,
      line_value: bodyLineCfg.line_value,
      space_before: 0,
      space_after: Number(defObj.body.spaceAfter || 0),
    },
    tables: {
      enabled: Boolean(document.getElementById("wfmt-format-tables")?.checked),
      cn_font: pickFont("wfmt-tbl-cn", defObj.table.cn),
      en_font: pickFont("wfmt-tbl-en", defObj.table.en),
      size_pt: parseFloat(document.getElementById("wfmt-tbl-size")?.value || defObj.table.size),
      color: document.getElementById("wfmt-tbl-color")?.value || defObj.table.color,
      bold_header: Boolean(document.getElementById("wfmt-tbl-bold-hdr")?.checked ?? true),
      repeat_header: Boolean(document.getElementById("wfmt-tbl-repeat-hdr")?.checked ?? true),
      prevent_row_split: Boolean(document.getElementById("wfmt-tbl-cant-split")?.checked ?? true),
      autofit_width: Boolean(document.getElementById("wfmt-tbl-autofit")?.checked ?? true),
    },
    images: {
      enabled: imgEnabled,
      max_width_pct: safeImgPct,
      scale_mode: document.getElementById("wfmt-img-mode")?.value || "shrink_only",
      center_align: Boolean(document.getElementById("wfmt-img-center")?.checked ?? true),
    },
    header_footer: {
      enabled: Boolean(document.getElementById("wfmt-format-hf")?.checked),
      header_text: document.getElementById("wfmt-hf-text")?.value?.trim() || "",
      header_align: document.getElementById("wfmt-hf-align")?.value || "center",
      page_number_format: document.getElementById("wfmt-hf-pn")?.value || "x_of_y",
      skip_first_page: Boolean(document.getElementById("wfmt-hf-skip-first")?.checked ?? true),
    },
  };
}

function validateWordFormatConfigObject(cfg, fromPipeline = false, checkLiveInputs = true) {
  if (!cfg || typeof cfg !== "object") {
    showToast("Word 排版配置无效，请重新配置", "warning");
    return false;
  }
  const anyH = Object.values(cfg.headings || {}).some((h) => h && h.enabled);
  const body = cfg.body || {};
  const tables = cfg.tables || {};
  const images = cfg.images || {};
  const hf = cfg.header_footer || {};
  if (
    !anyH &&
    !body.enabled &&
    !tables.enabled &&
    !images.enabled &&
    !hf.enabled &&
    !cfg.update_fields
  ) {
    showToast(
      fromPipeline
        ? "所选 Word 排版方案未启用任何排版项，请前往「Word 排版规整」面板勾选至少一项"
        : "请至少启用 1 项排版规整规则（标题 / 正文 / 表格 / 图片 / 页眉页码 / 刷新目录）",
      "warning"
    );
    return false;
  }
  if (body.enabled) {
    const ind = checkLiveInputs
      ? parseFloat(document.getElementById("wfmt-body-indent")?.value || "")
      : Number(body.first_line_chars);
    if (!Number.isFinite(ind) || ind < 0 || ind > 10) {
      showToast(
        fromPipeline
          ? "「Word 排版规整」正文首行缩进字符数必须在 0 ~ 10 之间"
          : "正文首行缩进字符数必须在 0 ~ 10 之间",
        "warning"
      );
      return false;
    }
  }
  if (images.enabled) {
    const pct = checkLiveInputs
      ? parseFloat(document.getElementById("wfmt-img-pct")?.value || "")
      : Number(images.max_width_pct);
    if (!Number.isFinite(pct) || pct < 20 || pct > 100) {
      showToast("插图最大宽占版心比例必须在 20 ~ 100 之间", "warning");
      return false;
    }
  }
  if (
    hf.enabled &&
    !String(hf.header_text || "").trim() &&
    hf.page_number_format === "none"
  ) {
    showToast(
      fromPipeline
        ? "「Word 排版规整」开启了页眉/页码统一，请填写页眉文字或选择至少一种页码样式"
        : "已开启页眉/页码统一，请填写页眉文字或选择至少一种页码样式",
      "warning"
    );
    return false;
  }
  return true;
}

function validateWordFormatCustomConfig(fromPipeline = false) {
  return validateWordFormatConfigObject(collectWordFormatConfig(), fromPipeline, true);
}

// ---------- 标书防废标体检报告展示 ----------
function closeTenderReport() {
  tenderLastIssues = [];
  tenderActiveFilter = "all";
  const box = document.getElementById("tender-report-box");
  if (box) box.classList.remove("visible");
}

function renderTenderReportList() {
  const listEl = document.getElementById("tender-report-list");
  if (!listEl) return;
  listEl.textContent = "";
  const filtered = tenderActiveFilter === "all"
    ? tenderLastIssues
    : tenderLastIssues.filter((it) => it.severity === tenderActiveFilter);

  if (filtered.length === 0) {
    const empty = document.createElement("div");
    empty.className = "tender-issue-row";
    empty.textContent = tenderLastIssues.length === 0
      ? "✅ 全部检查项均未发现废标风险，可直接进入归档交付。"
      : "当前筛选级别下无风险明细。";
    listEl.appendChild(empty);
    return;
  }

  filtered.forEach((it) => {
    const row = document.createElement("div");
    row.className = "tender-issue-row";

    const top = document.createElement("div");
    top.className = "tender-issue-top";

    const badge = document.createElement("span");
    const sevCls = it.severity === "高危" ? "tender-pill-high" : (it.severity === "预警" ? "tender-pill-med" : "tender-pill-low");
    badge.className = `tender-pill ${sevCls}`;
    badge.style.cursor = "default";
    badge.textContent = it.severity;

    const cat = document.createElement("strong");
    cat.style.color = "var(--text-strong)";
    cat.textContent = `[${it.category}]`;

    const loc = document.createElement("span");
    loc.style.color = "var(--muted)";
    loc.textContent = `${it.file} · ${it.location}`;

    top.appendChild(badge);
    top.appendChild(cat);
    top.appendChild(loc);

    const detail = document.createElement("div");
    detail.className = "tender-issue-detail";
    detail.textContent = String(it.detail || "");

    const sugg = document.createElement("div");
    sugg.className = "tender-issue-sugg";
    sugg.textContent = `建议：${it.suggestion || ""}`;

    row.appendChild(top);
    row.appendChild(detail);
    row.appendChild(sugg);
    listEl.appendChild(row);
  });
}

function filterTenderReport(level, btnEl) {
  tenderActiveFilter = level;
  document.querySelectorAll("#tender-stat-pills .tender-pill").forEach((el) => {
    el.classList.toggle("active", el === btnEl);
  });
  renderTenderReportList();
}

function renderTenderReport(data) {
  const box = document.getElementById("tender-report-box");
  const pillsEl = document.getElementById("tender-stat-pills");
  if (!box || !pillsEl || !data) return;

  tenderLastIssues = Array.isArray(data.issues) ? data.issues : [];
  tenderActiveFilter = "all";
  pillsEl.textContent = "";

  const defs = [
    { key: "all", label: `全部 (${data.total_issues || 0})`, cls: data.total_issues ? "" : "tender-pill-ok" },
    { key: "高危", label: `高危 ${data.high_count || 0}`, cls: "tender-pill-high" },
    { key: "预警", label: `预警 ${data.medium_count || 0}`, cls: "tender-pill-med" },
    { key: "提示", label: `提示 ${data.low_count || 0}`, cls: "tender-pill-low" },
  ];
  defs.forEach((d, idx) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = `tender-pill ${d.cls}${idx === 0 ? " active" : ""}`;
    btn.textContent = d.label;
    btn.onclick = () => filterTenderReport(d.key, btn);
    pillsEl.appendChild(btn);
  });

  if (data.truncated) {
    const note = document.createElement("span");
    note.style.fontSize = "0.73rem";
    note.style.color = "var(--muted)";
    note.textContent = "（仅展示前 200 条，完整清单请查看已导出的 Excel 体检报告）";
    pillsEl.appendChild(note);
  }

  renderTenderReportList();
  box.classList.add("visible");
}

async function previewWordFormat(btnElement) {
  const pathVal = document.getElementById("wfmt-path")?.value?.trim() || "";
  if (!pathVal) {
    showToast("请先选择要预览的 Word 文档或文件夹", "warning");
    return;
  }
  const detectFake = Boolean(document.getElementById("wfmt-detect-fake")?.checked);
  const box = document.getElementById("wfmt-preview-box");
  const summaryEl = document.getElementById("wfmt-preview-summary");
  const listEl = document.getElementById("wfmt-preview-list");
  if (!box || !summaryEl || !listEl) return;

  const token = ++wfmtPreviewToken;
  const origText = btnElement ? btnElement.textContent : "";
  if (btnElement) {
    btnElement.disabled = true;
    btnElement.textContent = "扫描中...";
  }
  try {
    const res = await invoke("preview_word_format", pathVal, detectFake);
    if (token !== wfmtPreviewToken) return;
    if (!res || res.status !== "success" || !res.data) {
      showToast(res?.msg || "标题扫描失败", "warning");
      return;
    }
    const d = res.data;
    box.classList.add("visible");
    listEl.textContent = "";
    if (d.legacy_doc) {
      summaryEl.textContent = res.msg || "旧版 .doc 暂不支持免 COM 预览";
      return;
    }
    const counts = d.counts || {};
    const statParts = [];
    for (let i = 1; i <= 6; i += 1) {
      const c = Number(counts[String(i)] || 0);
      if (c > 0) statParts.push(`H${i}: ${c}`);
    }
    const prefix = d.doc_count > 1 ? `首份样例 ${d.file_name}（共 ${d.doc_count} 份）` : d.file_name;
    summaryEl.textContent = `${prefix} · 标题 ${d.total_headings || 0} 处${statParts.length ? "（" + statParts.join(" / ") + "）" : ""} · 正文 ${d.body_paras || 0} 段 · 表格 ${d.table_count || 0} 个`;

    const samples = Array.isArray(d.samples) ? d.samples : [];
    if (samples.length === 0) {
      const empty = document.createElement("div");
      empty.className = "wfmt-preview-item";
      empty.textContent = detectFake
        ? "未识别到多级标题（可勾选「同时规整正文样式」直接统一正文）"
        : "未检测到正式 Word 大纲标题（若为手打编号标题，请勾选下方「识别手打编号假标题并补大纲」后重新扫描）";
      listEl.appendChild(empty);
    } else {
      samples.forEach((s) => {
        const row = document.createElement("div");
        row.className = "wfmt-preview-item";
        const badge = document.createElement("span");
        badge.className = "wfmt-lvl-badge";
        badge.textContent = `H${s.level}`;
        row.appendChild(badge);
        if (s.is_fake) {
          const fb = document.createElement("span");
          fb.className = "wfmt-fake-badge";
          fb.textContent = "假标题";
          row.appendChild(fb);
        }
        const txt = document.createElement("span");
        txt.textContent = String(s.text || "");
        row.appendChild(txt);
        listEl.appendChild(row);
      });
    }
  } catch (err) {
    if (token !== wfmtPreviewToken) return;
    console.error(err);
    showToast("扫描 Word 标题结构失败", "error");
  } finally {
    if (btnElement) {
      btnElement.disabled = false;
      btnElement.textContent = origText;
    }
  }
}

function applyPipelinePreset(presetId) {
  const steps = PIPELINE_PRESETS[presetId];
  if (!steps) return;
  pipelineActiveSteps = new Set(steps);
  document.querySelectorAll(".pipeline-preset-card[data-preset]").forEach((card) => {
    card.classList.toggle("active", card.getAttribute("data-preset") === presetId);
  });
  syncPipelineUI();
  savePipelineStepsState();
}

function togglePipelineStep(stepId) {
  if (pipelineActiveSteps.has(stepId)) pipelineActiveSteps.delete(stepId);
  else pipelineActiveSteps.add(stepId);
  document.querySelectorAll(".pipeline-preset-card[data-preset]").forEach((card) => {
    card.classList.remove("active");
  });
  syncPipelineUI();
  savePipelineStepsState();
}

// ---------- 首页智能拖放推荐横幅 ----------
function showSmartDropRecommendations(paths, info) {
  const banner = document.getElementById("smart-drop-banner");
  const titleEl = document.getElementById("smart-drop-title");
  const descEl = document.getElementById("smart-drop-desc");
  const actionsEl = document.getElementById("smart-drop-actions");
  if (!banner || !titleEl || !descEl || !actionsEl) return;

  const first = paths[0];
  const baseFirst = getPathBasename(first);
  const lower = first.toLowerCase();
  const imgExtRe = /\.(jpg|jpeg|png|bmp|webp|tif|tiff)$/i;
  const officeExtRe = /\.(docx|doc|xlsx|xls)$/i;
  const pdfCount = paths.filter((p) => p.toLowerCase().endsWith(".pdf")).length;
  const officeCount = paths.filter((p) => officeExtRe.test(p)).length;
  const imgCount = paths.filter((p) => imgExtRe.test(p)).length;

  let recommendations = [];
  if (paths.length === 1 && info && info.kind === "dir") {
    titleEl.textContent = `已识别文件夹：${info.name || baseFirst}（${info.summary || ""}）`;
    if (info.image_count > 0 && info.pdf_count === 0 && info.word_count === 0) {
      descEl.textContent = "目录内主要为图片文件，推荐自然排序合并为 PDF 或批量提取文字";
      recommendations = [
        { label: "图像转 PDF", view: "i2p", single: true },
        { label: "通用 OCR 文字提取", view: "ocrextract", single: true },
        { label: "发票自动提取", view: "inv", single: true },
      ];
    } else if (info.word_count > 0 && info.pdf_count === 0) {
      descEl.textContent = "目录内主要为 Word 文档，推荐批量排版规整、合并、导出 PDF 或走归档流水线";
      recommendations = [
        { label: "Word 排版规整", view: "wfmt", single: true },
        { label: "Office 转 PDF", view: "w2p", single: true },
        { label: "Word 批量合并", view: "wmerge", single: true },
        { label: "标书装订流水线", view: "pipeline", queue: true, isFolder: true, preset: "tender_delivery" },
      ];
    } else if (info.pdf_count > 0) {
      descEl.textContent = "目录内包含 PDF 文档，推荐批量瘦身、合并整理、AI OCR 或自动化流水线";
      recommendations = [
        { label: "PDF 合并与整理", view: "pdfmerge", queue: true, isFolder: true },
        { label: "文档极限瘦身", view: "comp", single: true },
        { label: "PDF OCR 增强", view: "ocr", single: true },
        { label: "自动化流水线", view: "pipeline", queue: true, isFolder: true },
      ];
    } else {
      descEl.textContent = "请选择要对此目录执行的批处理引擎";
      recommendations = [
        { label: "自动化流水线", view: "pipeline", queue: true, isFolder: true },
        { label: "Office 转 PDF", view: "w2p", single: true },
        { label: "发票自动提取", view: "inv", single: true },
      ];
    }
  } else if (paths.length >= 2 && pdfCount === paths.length) {
    titleEl.textContent = `已识别 ${paths.length} 份 PDF 文档`;
    descEl.textContent = "可直接进入 PDF 合并整理，或一键启动自动化多步骤流水线";
    recommendations = [
      { label: "合并这几份 PDF", view: "pdfmerge", queue: true },
      { label: "送入自动化流水线", view: "pipeline", queue: true },
    ];
  } else if (paths.length >= 2 && (pdfCount + officeCount === paths.length)) {
    titleEl.textContent = `已识别 ${paths.length} 份文档（含 Office / PDF）`;
    descEl.textContent = "推荐使用自动化流水线批量转换、合订或装订";
    recommendations = [
      { label: "标书装订流水线", view: "pipeline", queue: true, preset: "tender_delivery" },
      { label: "自定义自动化流水线", view: "pipeline", queue: true },
    ];
  } else if (paths.length >= 2 && imgCount === paths.length) {
    titleEl.textContent = `已拖入 ${paths.length} 张图片`;
    descEl.textContent = "可直接送入自动化流水线（图片合 PDF + OCR + 瘦身），或提取首张图片文字";
    recommendations = [
      { label: "自动化流水线（合 PDF + OCR）", view: "pipeline", queue: true, customSteps: ["img2pdf", "ocr", "compress"] },
      { label: "通用 OCR 提取（首张）", view: "ocrextract", single: true },
      { label: "图像转 PDF（选目录）", view: "i2p", single: false },
    ];
  } else if (paths.length >= 2) {
    titleEl.textContent = `已拖入 ${paths.length} 项文件`;
    descEl.textContent = "多文件推荐送入自动化流水线或对应批处理工具";
    recommendations = [
      { label: "自动化流水线", view: "pipeline", queue: true },
      { label: "PDF 合并与整理", view: "pdfmerge", queue: true },
    ];
  } else if ((info && info.kind === "file" && info.ext === ".pdf") || lower.endsWith(".pdf")) {
    titleEl.textContent = info
      ? `已识别 PDF：${info.name}（${info.summary || ""}）`
      : `已识别 PDF：${baseFirst}`;
    if (info && (info.needs_pass || info.encrypted)) {
      descEl.textContent = "检测到权限限制或密码保护，推荐先执行解除限制";
      recommendations = [
        { label: "PDF 权限解密", view: "unlock", single: true },
        { label: "解密 + OCR 流水线", view: "pipeline", queue: true, preset: "unlock_ocr" },
      ];
    } else if (info && info.is_scanned_pdf) {
      descEl.textContent = "检测到该文档为扫描版 PDF，推荐 AI OCR 增强或扫描件去黑边";
      recommendations = [
        { label: "PDF OCR 增强 (PP-OCRv5/v6)", view: "ocr", single: true },
        { label: "通用 OCR 提取文字", view: "ocrextract", single: true },
        { label: "扫描件归档流水线", view: "pipeline", queue: true, preset: "scan_archive" },
        { label: "扫描件去黑边", view: "pdfclean", single: true },
      ];
    } else {
      descEl.textContent = info && info.size_bytes > 15 * 1024 * 1024
        ? "文档体积较大，推荐极限瘦身或按 MB 分卷拆分，也可做交标前防废标体检"
        : "选择要对此 PDF 执行的处理引擎";
      recommendations = [
        { label: "标书防废标体检", view: "tender", single: true },
        { label: "文档极限瘦身", view: "comp", single: true },
        { label: "水印与页码装订", view: "pdfwm", single: true },
        { label: "PDF 精准拆分", view: "split", single: true },
      ];
    }
  } else if (/\.(docx|doc)$/i.test(lower)) {
    titleEl.textContent = `已识别 Word 文档：${baseFirst}`;
    descEl.textContent = "可先做标书防废标体检脱敏或 Word 排版规整，也可直接走固化归档流水线";
    recommendations = [
      { label: "标书防废标体检", view: "tender", single: true },
      { label: "Word 排版规整", view: "wfmt", single: true },
      { label: "Word 固化归档流 (转图+OCR+瘦身)", view: "pipeline", queue: true, preset: "word_raster_ocr" },
      { label: "Office 转 PDF", view: "w2p", single: true },
    ];
  } else if (/\.(xlsx|xls)$/i.test(lower)) {
    titleEl.textContent = `已识别 Excel 文档：${baseFirst}`;
    descEl.textContent = "可直接导出为 PDF、进入差异比对或送入自动化流水线";
    recommendations = [
      { label: "Office 转 PDF", view: "w2p", single: true },
      { label: "文档差异比对", view: "diff", single: true },
      { label: "自动化流水线", view: "pipeline", queue: true },
    ];
  } else if (imgExtRe.test(lower)) {
    titleEl.textContent = `已识别图片：${baseFirst}`;
    descEl.textContent = "可提取图片文字或作为替换页送入 PDF 精准换页";
    recommendations = [
      { label: "通用 OCR 文字提取", view: "ocrextract", single: true },
      { label: "PDF 精准换页（填作替换来源）", view: "pdfreplace", inputId: "pdfreplace-source" },
    ];
  } else {
    titleEl.textContent = `已拖入：${baseFirst}`;
    descEl.textContent = "请选择要执行处理的本地工具";
    recommendations = [
      { label: "自动化流水线", view: "pipeline", queue: true },
      { label: "文档极限瘦身", view: "comp", single: true },
      { label: "PDF OCR 增强", view: "ocr", single: true },
    ];
  }

  actionsEl.textContent = "";
  recommendations.forEach((rec, i) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = i === 0 ? "btn-primary" : "btn-secondary";
    btn.style.minHeight = "32px";
    btn.style.fontSize = "0.78rem";
    btn.textContent = rec.label;
    btn.onclick = () => {
      banner.classList.remove("visible");
      openDashboardTool(rec.view);
      if (rec.preset) {
        applyPipelinePreset(rec.preset);
      } else if (Array.isArray(rec.customSteps)) {
        pipelineActiveSteps = new Set(rec.customSteps);
        document.querySelectorAll(".pipeline-preset-card[data-preset]").forEach((card) => card.classList.remove("active"));
        syncPipelineUI();
      }
      if (rec.queue) {
        appendPathsToQueue(rec.view, paths, { isFolder: Boolean(rec.isFolder) });
      } else if (rec.single !== false) {
        const inpId = rec.inputId || PRIMARY_INPUT_BY_VIEW[rec.view];
        const inp = inpId && document.getElementById(inpId);
        if (inp) {
          inp.value = first;
          onPathInputChanged(inpId);
          inspectPathForInput(inpId, first);
          if (rec.view === "wsplit") analyzeWordOutlinePath(first);
        }
      }
    };
    actionsEl.appendChild(btn);
  });

  const dismissBtn = document.createElement("button");
  dismissBtn.type = "button";
  dismissBtn.className = "queue-mini-btn";
  dismissBtn.textContent = "关闭";
  dismissBtn.onclick = () => banner.classList.remove("visible");
  actionsEl.appendChild(dismissBtn);

  banner.classList.add("visible");
}

// ==================== 拖放文件接收 ====================
function hide_drop_overlay() {
  dragDepth = 0;
  const overlay = document.getElementById("drop-overlay");
  if (overlay) overlay.classList.remove("visible");
}

window.hide_drop_overlay = hide_drop_overlay;

function handle_drop_empty() {
  hide_drop_overlay();
  showToast("未能读取拖入项的本地磁盘路径（请直接从资源管理器拖入，或点击「添加文件 / 添加文件夹」）", "warning");
}

window.handle_drop_empty = handle_drop_empty;

async function handle_dropped_paths(paths) {
  hide_drop_overlay();
  if (!Array.isArray(paths) || paths.length === 0) return;
  const cleaned = paths.map((p) => String(p || "").trim()).filter(Boolean);
  if (cleaned.length === 0) return;
  const first = cleaned[0];
  const imgExtRe = /\.(jpg|jpeg|png|bmp|webp|tif|tiff)$/i;

  // 若当前在概览页，智能预检并展示推荐横幅而非盲目跳转
  if (currentViewId === "dashboard") {
    let info = null;
    if (cleaned.length === 1 && window.pywebview && window.pywebview.api) {
      try {
        const r = await invoke("inspect_path", first);
        info = r && r.data ? r.data : null;
      } catch (_) {}
    }
    showSmartDropRecommendations(cleaned, info);
    showToast(`已智能识别 ${cleaned.length} 项文件，请点击上方推荐操作`, "info");
    return;
  }

  // 队列型视图（PDF 合并 / 自动化流水线）直接追加全部拖入文件
  if (currentViewId === "pdfmerge" || currentViewId === "pipeline") {
    const stats = { skipped: 0 };
    const added = appendPathsToQueue(currentViewId, cleaned, { silentSkipToast: true, stats });
    if (added > 0) {
      showToast(
        stats.skipped > 0 ? `已加入队列 ${added} 项，忽略 ${stats.skipped} 项不支持的格式` : `已加入队列 ${added} 项文件`,
        "info"
      );
    } else if (stats.skipped > 0) {
      showToast(
        currentViewId === "pdfmerge" ? "已忽略非 PDF 文件（仅支持 PDF 或文件夹）" : "已忽略不支持的文件格式（仅支持 PDF / Office / 图片）",
        "warning"
      );
    } else {
      showToast("拖入的文件已在队列中", "warning");
    }
    return;
  }

  const targetView = currentViewId;

  // 支持同时拖入两个文件到 diff 或 pdfreplace
  if (cleaned.length >= 2 && (targetView === "diff" || targetView === "pdfreplace")) {
    const id1 = targetView === "diff" ? "diff-f1" : "pdfreplace-target";
    const id2 = targetView === "diff" ? "diff-f2" : "pdfreplace-source";
    const el1 = document.getElementById(id1);
    const el2 = document.getElementById(id2);
    if (el1) {
      el1.value = cleaned[0];
      onPathInputChanged(id1);
      inspectPathForInput(id1, cleaned[0]);
    }
    if (el2) {
      el2.value = cleaned[1];
      onPathInputChanged(id2);
      inspectPathForInput(id2, cleaned[1]);
    }
    showToast(`已拖入 2 项文件`, "info");
    return;
  }

  const inputId = PRIMARY_INPUT_BY_VIEW[targetView];
  if (!inputId) return;

  // 双路径工具智能填槽：diff 自动填修改后文件；pdfreplace 已有目标或拖入图片时自动填替换来源
  let resolvedId = inputId;
  if (targetView === "diff" && document.getElementById("diff-f1")?.value.trim() && !document.getElementById("diff-f2")?.value.trim()) {
    resolvedId = "diff-f2";
  } else if (targetView === "pdfreplace") {
    const hasTarget = Boolean(document.getElementById("pdfreplace-target")?.value.trim());
    const hasSource = Boolean(document.getElementById("pdfreplace-source")?.value.trim());
    if ((hasTarget && !hasSource) || imgExtRe.test(first)) {
      resolvedId = "pdfreplace-source";
    }
  }

  const el = document.getElementById(resolvedId);
  if (el) {
    el.value = first;
    onPathInputChanged(resolvedId);
    inspectPathForInput(resolvedId, first);
    showToast(`已拖入: ${getPathBasename(first)}`, "info");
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
      if (el.type === "checkbox") {
        el.checked = Boolean(data[id]);
      } else if (data[id] !== undefined && data[id] !== null) {
        const strVal = String(data[id]);
        if (el.tagName === "SELECT") {
          if (el.classList.contains("wfmt-font-select")) {
            if (isValidFontName(strVal)) {
              const kind = el.getAttribute("data-font-kind") || "cn";
              populateFontSelect(el, kind, strVal);
            }
          } else {
            const allowed = Array.from(el.options).some((opt) => opt.value === strVal);
            if (allowed) el.value = strVal;
          }
        } else if (id === "ocr-engine") {
          el.value = VALID_OCR_ENGINES.has(strVal.toLowerCase()) ? strVal.toLowerCase() : "rapidocr";
        } else if (id === "ocr-enhance") {
          el.value = VALID_OCR_ENHANCE.has(strVal.toLowerCase()) ? strVal.toLowerCase() : "auto";
        } else if (id === "ocr-dpi") {
          el.value = VALID_OCR_DPIS.has(strVal) ? strVal : "220";
        } else if (el.type === "color") {
          if (/^#[0-9a-fA-F]{6}$/.test(strVal)) el.value = strVal;
        } else if (el.type === "number") {
          const num = Number(strVal);
          const effMin =
            id === "split-val" && document.getElementById("split-mode")?.value === "split_size"
              ? 0.2
              : (el.min === "" ? -Infinity : Number(el.min));
          const effMax = el.max === "" ? Infinity : Number(el.max);
          if (strVal.trim() !== "" && Number.isFinite(num) && num >= effMin && num <= effMax) {
            el.value = strVal;
          }
        } else {
          el.value = strVal;
        }
      }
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
      onPathInputChanged(id);
      showToast(`已选择: ${getPathBasename(p)}`, "info");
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
      onPathInputChanged(id);
      showToast(`已选择目录: ${getPathBasename(p)}`, "info");
      inspectPathForInput(id, p);
    }
  } catch (err) {
    console.error(err);
    showToast("选择文件夹失败", "error");
  }
}

// ==================== Word 拆分大纲分析 ====================
async function analyzeWordOutlinePath(p) {
  const token = ++outlineRequestToken;
  try {
    let linkage = await invoke("handle_file_selection", p);
    if (token !== outlineRequestToken) return;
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
    if (token !== outlineRequestToken) return;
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
  if ((type === "pdfmerge" || type === "pipeline") && fileQueues[type] && fileQueues[type].length > 0) {
    return fileQueues[type][0];
  }
  const fallbackField = (REQUIRED_PATH_FIELDS[type] || [])[0];
  if (fallbackField) {
    const val = document.getElementById(fallbackField)?.value?.trim();
    if (val) return val;
  }
  return "";
}

// ==================== 核心任务分发器 ====================
function parseStrictInt(raw) {
  const s = String(raw ?? "").trim();
  if (!s) return NaN;
  const n = Number(s);
  return Number.isInteger(n) ? n : NaN;
}

function validatePdfWatermarkConfig(fromPipeline = false, skipInputId = "pdfwm-skip-pages") {
  const prefix = fromPipeline ? "「PDF 水印 / 页码」面板：" : "";
  const skipP = parseStrictInt(document.getElementById(skipInputId)?.value ?? "0");
  if (!Number.isFinite(skipP) || skipP < 0 || skipP > 500) {
    showToast(
      fromPipeline ? "流水线水印跳过前 N 页必须为 0 ~ 500 的整数" : "跳过前 N 页必须为 0 ~ 500 的整数",
      "warning"
    );
    return false;
  }
  if (fromPipeline && !document.getElementById("pipe-wm-sync-panel")?.checked) {
    return true;
  }
  const mode = document.getElementById("pdfwm-mode")?.value || "text";
  const addPn = Boolean(document.getElementById("pdfwm-add-pagenum")?.checked);
  if (mode === "image" && !document.getElementById("pdfwm-image")?.value.trim()) {
    showToast(`${prefix}请选择作为水印的图片或透明 PNG 印章`, "warning");
    return false;
  }
  if (mode === "text" && !addPn && !document.getElementById("pdfwm-text")?.value.trim()) {
    showToast(`${prefix}请输入水印文字内容`, "warning");
    return false;
  }
  if (mode !== "pagenum") {
    const op = Number(document.getElementById("pdfwm-opacity")?.value ?? "");
    const ang = Number(document.getElementById("pdfwm-angle")?.value ?? "");
    const fs = parseStrictInt(document.getElementById("pdfwm-fontsize")?.value ?? "");
    if (!Number.isFinite(op) || op < 0.03 || op > 1) {
      showToast(`${prefix}透明度必须在 0.03 ~ 1.0 之间`, "warning");
      return false;
    }
    if (!Number.isFinite(ang) || ang < -180 || ang > 180) {
      showToast(`${prefix}旋转角度必须在 -180 ~ 180 之间`, "warning");
      return false;
    }
    if (mode === "text" && (!Number.isFinite(fs) || fs < 8 || fs > 140)) {
      showToast(`${prefix}水印字号必须在 8 ~ 140 之间的整数`, "warning");
      return false;
    }
  }
  if (mode === "pagenum" || addPn) {
    const sn = parseStrictInt(document.getElementById("pdfwm-pn-start")?.value ?? "");
    const pns = Number(document.getElementById("pdfwm-pn-size")?.value ?? "10.5");
    if (!Number.isFinite(sn) || sn < 1) {
      showToast(`${prefix}起始页码必须为大于等于 1 的整数`, "warning");
      return false;
    }
    if (!Number.isFinite(pns) || pns < 6 || pns > 36) {
      showToast(`${prefix}页码字号必须在 6 ~ 36 磅之间`, "warning");
      return false;
    }
  }
  return true;
}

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
  if (type === "pdfmerge" && fileQueues.pdfmerge.length === 0) {
    showToast("请先向合并队列添加至少 2 个 PDF（或包含多个 PDF 的文件夹）", "warning");
    return;
  }
  if (type === "split") {
    const mode = document.getElementById("split-mode")?.value;
    if (mode === "extract") {
      const s = parseStrictInt(document.getElementById("split-start")?.value);
      const e = parseStrictInt(document.getElementById("split-end")?.value);
      if (!Number.isFinite(s) || !Number.isFinite(e) || s < 1 || e < s) {
        showToast("请输入有效的整数起止页码（起始页 >= 1 且结束页 >= 起始页）", "warning");
        return;
      }
    } else if (mode === "split_size") {
      const mb = Number(document.getElementById("split-val")?.value ?? "");
      if (!Number.isFinite(mb) || mb < 0.2 || mb > 2048) {
        showToast("每卷体积上限必须在 0.2 ~ 2048 MB 之间", "warning");
        return;
      }
    } else {
      const v = parseStrictInt(document.getElementById("split-val")?.value);
      if (!Number.isFinite(v) || v < 1) {
        showToast("请输入大于等于 1 的整数拆分数值", "warning");
        return;
      }
    }
  }
  if (type === "tender") {
    const hasBlacklist = Boolean((document.getElementById("tender-blacklist")?.value || "").trim());
    const hasRequired = Boolean((document.getElementById("tender-required")?.value || "").trim());
    const anyCheck = [
      "tender-chk-ph",
      "tender-chk-markup",
      "tender-chk-meta",
      "tender-chk-img",
      "tender-chk-blank",
    ].some((id) => Boolean(document.getElementById(id)?.checked));
    if (!anyCheck && !hasBlacklist && !hasRequired) {
      showToast("请至少启用 1 项体检检查项，或填写敏感词/必查关键词", "warning");
      return;
    }
    const dpiVal = parseStrictInt(document.getElementById("tender-min-dpi")?.value ?? "100");
    if (!Number.isFinite(dpiVal) || dpiVal < 36 || dpiVal > 600) {
      showToast("低清图片 DPI 阈值必须在 36 ~ 600 之间的整数", "warning");
      return;
    }
  }
  if (type === "tendersan") {
    const anySan = ["tender-san-meta", "tender-san-rev", "tender-san-cm", "tender-san-pdf-annot"].some(
      (id) => Boolean(document.getElementById(id)?.checked)
    );
    if (!anySan) {
      showToast("请至少勾选 1 项脱敏清理内容", "warning");
      return;
    }
  }
  if (type === "pdfwm") {
    if (!validatePdfWatermarkConfig(false, "pdfwm-skip-pages")) return;
  }
  if (type === "p2w" && document.getElementById("p2w-mode")?.value === "image") {
    const dpi = parseStrictInt(document.getElementById("p2w-dpi")?.value);
    if (!Number.isFinite(dpi) || dpi < 36 || dpi > 600) {
      showToast("渲染 DPI 必须在 36 ~ 600 之间的整数", "warning");
      return;
    }
  }
  if (type === "comp") {
    const sz = parseFloat(document.getElementById("comp-size")?.value || "");
    if (!Number.isFinite(sz) || sz <= 0) {
      showToast("请输入大于 0 的目标压缩大小", "warning");
      return;
    }
  }
  if (type === "p2i") {
    const edge = parseStrictInt(document.getElementById("p2i-edge")?.value);
    const q = parseStrictInt(document.getElementById("p2i-q")?.value);
    if (!Number.isFinite(edge) || edge < 100 || edge > 20000) {
      showToast("长边像素必须在 100 ~ 20000 之间的整数", "warning");
      return;
    }
    if (!Number.isFinite(q) || q < 1 || q > 100) {
      showToast("JPG 质量必须在 1 ~ 100 之间的整数", "warning");
      return;
    }
  }
  if (type === "wfmt") {
    if (!validateWordFormatCustomConfig(false)) return;
  }
  if (type === "pipeline") {
    if (fileQueues.pipeline.length === 0) {
      showToast("请先向流水线队列添加待处理的文档", "warning");
      return;
    }
    if (pipelineActiveSteps.size === 0) {
      showToast("请至少启用 1 个流水线执行步骤", "warning");
      return;
    }
    if (pipelineActiveSteps.has("wordformat")) {
      const wfPreset = document.getElementById("pipe-wfmt-preset")?.value || "custom";
      if (wfPreset.startsWith("scheme:")) {
        const sid = wfPreset.slice("scheme:".length);
        const found = wfmtUserSchemes.find((s) => s.id === sid);
        if (found) {
          if (!validateWordFormatConfigObject(found.config, true, false)) return;
        } else if (!validateWordFormatCustomConfig(true)) {
          return;
        }
      } else if (!validateWordFormatCustomConfig(true)) {
        return;
      }
    }
    if (pipelineActiveSteps.has("watermark")) {
      if (!validatePdfWatermarkConfig(true, "pipe-wm-skip-pages")) return;
    }
    if (pipelineActiveSteps.has("compress")) {
      const mb = parseFloat(document.getElementById("pipe-comp-mb")?.value || "");
      if (!Number.isFinite(mb) || mb <= 0) {
        showToast("请输入大于 0 的目标瘦身大小 (MB)", "warning");
        return;
      }
    }
    if (pipelineActiveSteps.has("pdf2img")) {
      const pEdge = parseStrictInt(document.getElementById("pipe-p2i-edge")?.value);
      const pQ = parseStrictInt(document.getElementById("pipe-p2i-q")?.value);
      if (!Number.isFinite(pEdge) || pEdge < 100 || pEdge > 20000) {
        showToast("流水线转图长边像素必须在 100 ~ 20000 之间的整数", "warning");
        return;
      }
      if (!Number.isFinite(pQ) || pQ < 1 || pQ > 100) {
        showToast("流水线转图 JPG 质量必须在 1 ~ 100 之间的整数", "warning");
        return;
      }
    }
  }
  if (type === "ocrextract") {
    const extDpi = parseStrictInt(document.getElementById("ocrextract-dpi")?.value);
    if (!Number.isFinite(extDpi) || extDpi < 100 || extDpi > 400) {
      showToast("识别 DPI 必须在 100 ~ 400 之间的整数", "warning");
      return;
    }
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
      const p2wDpi = parseStrictInt(document.getElementById("p2w-dpi")?.value);
      res = await invoke(
        "run_pdf2word",
        document.getElementById("p2w-path").value,
        document.getElementById("p2w-mode").value,
        Number.isFinite(p2wDpi) ? p2wDpi : 150
      );
    } else if (type === "rmblank") {
      res = await invoke(
        "run_rm_blank",
        document.getElementById("rmblank-path").value,
        Boolean(document.getElementById("rmblank-scanned")?.checked)
      );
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
      const mode = document.getElementById("split-mode").value;
      const rawVal = document.getElementById("split-val").value;
      const intVal = parseStrictInt(rawVal);
      const startPage = parseStrictInt(document.getElementById("split-start")?.value);
      const endPage = parseStrictInt(document.getElementById("split-end")?.value);
      res = await invoke(
        "run_split",
        document.getElementById("split-path").value,
        mode,
        Number.isFinite(intVal) ? intVal : 10,
        Number.isFinite(intVal) ? intVal : 10,
        Number.isFinite(startPage) ? startPage : 1,
        Number.isFinite(endPage) ? endPage : 1,
        mode === "split_size" ? Number(rawVal) : null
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
        document.getElementById("wmerge-name").value,
        Boolean(document.getElementById("wmerge-insert-heading")?.checked ?? true),
        document.getElementById("wmerge-break-type")?.value || "page",
        Boolean(document.getElementById("wmerge-update-fields")?.checked)
      );
    } else if (type === "unlock") {
      const unlockMode = parseInt(document.getElementById("unlock-mode").value, 10);
      res = await invoke(
        "run_unlock",
        document.getElementById("unlock-path").value,
        document.getElementById("unlock-pwd").value,
        document.getElementById("unlock-empty").checked,
        document.getElementById("unlock-suffix").checked,
        Number.isFinite(unlockMode) ? unlockMode : 0,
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
      const ocrDpi = parseInt(document.getElementById("ocr-dpi")?.value || "220", 10);
      res = await invoke(
        "run_ocr",
        document.getElementById("ocr-path").value,
        document.getElementById("ocr-engine")?.value || "rapidocr",
        document.getElementById("ocr-enhance")?.value || "auto",
        Number.isFinite(ocrDpi) ? ocrDpi : 220,
        Boolean(document.getElementById("ocr-skip-text")?.checked),
        Boolean(document.getElementById("ocr-deskew")?.checked),
        Boolean(document.getElementById("ocr-invert")?.checked),
        Boolean(document.getElementById("ocr-parallel")?.checked ?? true)
      );
    } else if (type === "pdfmerge") {
      res = await invoke(
        "run_pdf_merge",
        fileQueues.pdfmerge,
        document.getElementById("pdfmerge-name")?.value || "合并文档.pdf",
        Boolean(document.getElementById("pdfmerge-bookmarks")?.checked ?? true),
        parseInt(document.getElementById("pdfmerge-rot")?.value || "0", 10),
        Boolean(document.getElementById("pdfmerge-pad-even")?.checked)
      );
    } else if (type === "pdfwm") {
      const skipP = parseInt(document.getElementById("pdfwm-skip-pages")?.value || "0", 10);
      res = await invoke(
        "run_pdf_watermark",
        document.getElementById("pdfwm-path").value,
        document.getElementById("pdfwm-mode")?.value || "text",
        document.getElementById("pdfwm-text")?.value || "",
        document.getElementById("pdfwm-image")?.value || "",
        parseFloat(document.getElementById("pdfwm-opacity")?.value || "0.18"),
        parseInt(document.getElementById("pdfwm-fontsize")?.value || "30", 10),
        parseFloat(document.getElementById("pdfwm-angle")?.value || "35"),
        document.getElementById("pdfwm-color")?.value || "#64748b",
        Boolean(document.getElementById("pdfwm-tiled")?.checked ?? true),
        Boolean(document.getElementById("pdfwm-add-pagenum")?.checked),
        document.getElementById("pdfwm-pn-pos")?.value || "bottom_center",
        document.getElementById("pdfwm-pn-fmt")?.value || "第 {n} 页 / 共 {total} 页",
        parseInt(document.getElementById("pdfwm-pn-start")?.value || "1", 10),
        false,
        Number.isFinite(skipP) ? skipP : 0,
        Boolean(document.getElementById("pdfwm-skip-wm")?.checked),
        document.getElementById("pdfwm-stamp-pos")?.value || "center",
        parseFloat(document.getElementById("pdfwm-pn-size")?.value || "10.5"),
        Boolean(document.getElementById("pdfwm-underlay")?.checked)
      );
    } else if (type === "ocrextract") {
      const extDpi = parseInt(document.getElementById("ocrextract-dpi")?.value || "220", 10);
      res = await invoke(
        "run_ocr_extract",
        document.getElementById("ocrextract-path").value,
        document.getElementById("ocrextract-format")?.value || "txt",
        document.getElementById("ocrextract-enhance")?.value || "auto",
        Number.isFinite(extDpi) ? extDpi : 220,
        Boolean(document.getElementById("ocrextract-deskew")?.checked),
        Boolean(document.getElementById("ocrextract-invert")?.checked)
      );
      if (res && res.data && typeof res.data.preview_text === "string") {
        const box = document.getElementById("ocrextract-preview-box");
        const ta = document.getElementById("ocrextract-preview-text");
        if (ta) ta.value = res.data.preview_text;
        if (box) box.classList.add("visible");
      }
    } else if (type === "wfmt") {
      res = await invoke(
        "run_word_format",
        document.getElementById("wfmt-path").value,
        collectWordFormatConfig()
      );
    } else if (type === "tender") {
      res = await invoke("run_tender_check", document.getElementById("tender-path").value, {
        blacklist_terms: document.getElementById("tender-blacklist")?.value || "",
        required_terms: document.getElementById("tender-required")?.value || "",
        check_placeholders: Boolean(document.getElementById("tender-chk-ph")?.checked ?? true),
        check_markup: Boolean(document.getElementById("tender-chk-markup")?.checked ?? true),
        check_metadata: Boolean(document.getElementById("tender-chk-meta")?.checked ?? true),
        check_low_res_images: Boolean(document.getElementById("tender-chk-img")?.checked ?? true),
        min_dpi: parseInt(document.getElementById("tender-min-dpi")?.value || "100", 10),
        check_blank_pages: Boolean(document.getElementById("tender-chk-blank")?.checked ?? true),
        export_report: Boolean(document.getElementById("tender-export-xlsx")?.checked ?? true),
      });
      if (res && (res.status === "success" || res.status === "partial") && res.data) {
        renderTenderReport(res.data);
      }
    } else if (type === "tendersan") {
      res = await invoke("run_tender_sanitize", document.getElementById("tender-path").value, {
        clear_metadata: Boolean(document.getElementById("tender-san-meta")?.checked ?? true),
        accept_revisions: Boolean(document.getElementById("tender-san-rev")?.checked ?? true),
        remove_comments: Boolean(document.getElementById("tender-san-cm")?.checked ?? true),
        remove_pdf_annotations: Boolean(document.getElementById("tender-san-pdf-annot")?.checked ?? true),
      });
    } else if (type === "pipeline") {
      const orderedSteps = PIPELINE_STEP_ORDER.filter((s) => pipelineActiveSteps.has(s));
      const compMb = parseFloat(document.getElementById("pipe-comp-mb")?.value || "20");
      const p2iEdge = parseInt(document.getElementById("pipe-p2i-edge")?.value || "2048", 10);
      const p2iQ = parseInt(document.getElementById("pipe-p2i-q")?.value || "90", 10);
      const pipeWmSkip = parseInt(document.getElementById("pipe-wm-skip-pages")?.value || "1", 10);
      const pipeWmSync = Boolean(document.getElementById("pipe-wm-sync-panel")?.checked);
      const pipeOpts = {
        comp_size: Number.isFinite(compMb) && compMb > 0 ? compMb : 20,
        comp_unit: "MB",
        comp_smart: true,
        p2i_edge: Number.isFinite(p2iEdge) ? p2iEdge : 2048,
        p2i_quality: Number.isFinite(p2iQ) ? p2iQ : 90,
        ocr_enhance: document.getElementById("pipe-ocr-enh")?.value || "auto",
        merge_name: document.getElementById("pipe-merge-name")?.value || "流水线合并.pdf",
        wm_mode: pipeWmSync ? (document.getElementById("pdfwm-mode")?.value || "text") : "pagenum",
        wm_add_page_num: pipeWmSync ? Boolean(document.getElementById("pdfwm-add-pagenum")?.checked) : true,
        wm_skip_pages: Number.isFinite(pipeWmSkip) && pipeWmSkip >= 0 ? pipeWmSkip : 0,
      };
      if (pipeWmSync) {
        pipeOpts.wm_text = document.getElementById("pdfwm-text")?.value || "";
        pipeOpts.wm_image_path = document.getElementById("pdfwm-image")?.value || "";
        pipeOpts.wm_opacity = parseFloat(document.getElementById("pdfwm-opacity")?.value || "0.18");
        pipeOpts.wm_font_size = parseInt(document.getElementById("pdfwm-fontsize")?.value || "30", 10);
        pipeOpts.wm_angle = parseFloat(document.getElementById("pdfwm-angle")?.value || "35");
        pipeOpts.wm_color = document.getElementById("pdfwm-color")?.value || "#64748b";
        pipeOpts.wm_tiled = Boolean(document.getElementById("pdfwm-tiled")?.checked ?? true);
        pipeOpts.wm_stamp_pos = document.getElementById("pdfwm-stamp-pos")?.value || "center";
        pipeOpts.wm_underlay = Boolean(document.getElementById("pdfwm-underlay")?.checked);
        pipeOpts.wm_skip_wm_on_skipped = Boolean(document.getElementById("pdfwm-skip-wm")?.checked);
        pipeOpts.wm_page_num_pos = document.getElementById("pdfwm-pn-pos")?.value || "bottom_center";
        pipeOpts.wm_page_num_fmt = document.getElementById("pdfwm-pn-fmt")?.value || "第 {n} 页 / 共 {total} 页";
        pipeOpts.wm_start_num = parseInt(document.getElementById("pdfwm-pn-start")?.value || "1", 10);
        pipeOpts.wm_pn_font_size = parseFloat(document.getElementById("pdfwm-pn-size")?.value || "10.5");
      }
      if (pipelineActiveSteps.has("wordformat")) {
        const wfPreset = document.getElementById("pipe-wfmt-preset")?.value || "custom";
        if (wfPreset.startsWith("scheme:")) {
          const sid = wfPreset.slice("scheme:".length);
          const found = wfmtUserSchemes.find((s) => s.id === sid);
          pipeOpts.word_format_config = found ? found.config : collectWordFormatConfig();
        } else {
          pipeOpts.word_format_config = collectWordFormatConfig();
        }
      }
      res = await invoke("run_pipeline", fileQueues.pipeline, orderedSteps, pipeOpts);
    } else if (type === "i2p") {
      res = await invoke("run_img2pdf", document.getElementById("i2p-path").value, true, true);
    } else if (type === "w2p") {
      res = await invoke(
        "run_word2pdf",
        document.getElementById("w2p-path").value,
        Boolean(document.getElementById("w2p-rec")?.checked ?? true),
        document.getElementById("w2p-doc").checked,
        document.getElementById("w2p-xls").checked,
        document.getElementById("w2p-bookmark")?.value || "标题",
        document.getElementById("w2p-pdfa").checked,
        Boolean(document.getElementById("w2p-markup")?.checked),
        Boolean(document.getElementById("w2p-xls-fit")?.checked ?? true)
      );
    } else if (type === "p2i") {
      res = await invoke(
        "run_pdf2img",
        document.getElementById("p2i-path").value,
        parseStrictInt(document.getElementById("p2i-edge").value),
        parseStrictInt(document.getElementById("p2i-q").value)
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
    const relayPath = type === "tender" ? "" : resolveExplicitOutputPath(res);

    if (type === "rmblank" && res && res.status !== "error") {
      resetThumbState("rmblank");
      const rmPath = document.getElementById("rmblank-path")?.value?.trim() || "";
      if (rmPath) {
        queueMetaCache.delete(normalizeQueuePathKey(rmPath));
        inspectPathForInput("rmblank-path", rmPath);
      }
    }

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
    resetTaskProgressAndStopBtn();
    updateGlobalRunningState();

    if (btnElement) {
      btnElement.disabled = false;
      btnElement.textContent = originalText;
      btnElement.style.cursor = "pointer";
    }
    if (type === "ocr") {
      syncOcrUI();
    }
  }
}

// ==================== 初始化 ====================
document.addEventListener("DOMContentLoaded", () => {
  try {
    const savedTheme = localStorage.getItem("qq_toolbox_theme");
    if (savedTheme === "light") applyTheme("light");
    if (localStorage.getItem("qq_toolbox_sidebar_collapsed") === "1") {
      applySidebarCollapsed(true);
    }
  } catch (_) {}

  loadNavHistoryAndFavorites();
  loadWfmtCustomFonts();
  loadWfmtUserSchemes();
  loadWfmtHeadingsState();
  renderWfmtSchemeSelects();
  refreshAllWfmtFontSelects();
  loadPreferences();
  PERSISTED_FIELD_IDS.forEach((id) => {
    const el = document.getElementById(id);
    if (el) {
      if (el.classList.contains("wfmt-font-select")) {
        const kind = el.getAttribute("data-font-kind") || "cn";
        el.addEventListener("change", () => {
          handleFontSelectChange(el, kind, () => {
            savePreferences();
          });
        });
      } else {
        el.addEventListener("change", savePreferences);
      }
    }
  });

  const defaultNav = document.querySelector(".nav-item.active");
  if (defaultNav) {
    switchView("dashboard", defaultNav);
  }
  toggleSplitInputs();
  syncP2WModeUI();
  syncPdfReplaceUI();
  syncOcrUI();
  syncWatermarkUI();
  renderWordFormatHeadingRows();
  syncWordFormatUI();
  loadPipelineStepsState();
  syncPipelineUI();
  renderFileQueue("pdfmerge");
  renderFileQueue("pipeline");

  const modalInput = document.getElementById("wfmt-modal-input");
  if (modalInput) {
    modalInput.addEventListener("keydown", (e) => {
      if (e.isComposing || e.keyCode === 229) return;
      if (e.key === "Enter") {
        e.preventDefault();
        confirmWfmtInputModal();
      } else if (e.key === "Escape") {
        e.preventDefault();
        closeWfmtInputModal();
      }
    });
  }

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
  document.addEventListener("drop", async (e) => {
    hide_drop_overlay();
    if (!isFileDrag(e)) return;
    e.preventDefault();

    // 仅当 Python 端已成功挂载 WebView2 原生 QuanMoDrop 钩子时拦截走直连通道，
    // 否则放行事件交由非 WebView2/旧版回退通道（_bind_drag_and_drop）处理
    if (window.__quanmoDirectDrop !== true) {
      return;
    }

    const wv = window.chrome && window.chrome.webview;
    if (!wv || typeof wv.postMessageWithAdditionalObjects !== "function") {
      handle_drop_empty();
      return;
    }

    const dt = e.dataTransfer;
    const rawFiles = dt && dt.files ? Array.from(dt.files) : [];
    const rawItems = dt && dt.items ? Array.from(dt.items) : [];
    const rawFileItems = rawItems.filter((item) => item && item.kind === "file");
    if (rawFiles.length === 0 && rawFileItems.length === 0) {
      return;
    }

    e.stopPropagation();

    // 必须在 drop 同步阶段读取 items / getAsFile() / getAsFileSystemHandle()，否则浏览器会清空 DataTransfer
    const captured = [];
    let needsAsyncHandle = false;
    for (const item of rawFileItems) {
      let isDir = false;
      try {
        if (typeof item.webkitGetAsEntry === "function") {
          const entry = item.webkitGetAsEntry();
          if (entry && entry.isDirectory) isDir = true;
        }
      } catch (_) {}
      let fileObj = null;
      try {
        if (!isDir && typeof item.getAsFile === "function") {
          fileObj = item.getAsFile();
        }
      } catch (_) {}
      let handlePromise = null;
      if (isDir || !fileObj) {
        try {
          if (typeof item.getAsFileSystemHandle === "function") {
            handlePromise = Promise.resolve(item.getAsFileSystemHandle()).catch(() => null);
            needsAsyncHandle = true;
          }
        } catch (_) {}
      }
      captured.push({ isDir, fileObj, handlePromise });
    }

    const payload = [];
    const regularFiles = [];
    let hasDir = false;

    if (captured.length > 0) {
      if (!needsAsyncHandle) {
        // 纯文件快速路径：完全同步在 drop 事件内投递，无异步微任务延迟
        for (const c of captured) {
          if (c.fileObj) {
            payload.push(c.fileObj);
            regularFiles.push(c.fileObj);
          }
        }
      } else {
        for (const c of captured) {
          const handle = c.handlePromise ? await c.handlePromise : null;
          if (c.isDir || (handle && handle.kind === "directory")) {
            hasDir = true;
            if (handle) payload.push(handle);
          } else if (c.fileObj) {
            payload.push(c.fileObj);
            regularFiles.push(c.fileObj);
          } else if (handle) {
            payload.push(handle);
          }
        }
      }
    } else {
      rawFiles.forEach((f) => {
        payload.push(f);
        regularFiles.push(f);
      });
    }

    if (payload.length === 0) {
      handle_drop_empty();
      return;
    }

    try {
      wv.postMessageWithAdditionalObjects("QuanMoDrop", payload);
      return;
    } catch (err) {
      console.warn("QuanMoDrop primary post failed:", err);
      // 若旧版 WebView2 不支持 FileSystemDirectoryHandle，自动回退仅投递普通文件对象
      if (hasDir && regularFiles.length > 0) {
        try {
          wv.postMessageWithAdditionalObjects("QuanMoDrop", regularFiles);
          showToast("当前系统 WebView2 版本不支持直接拖入文件夹，已导入文件（文件夹请点「添加文件夹」）", "warning");
          return;
        } catch (err2) {
          console.warn("QuanMoDrop fallback post failed:", err2);
        }
      }
      handle_drop_empty();
    }
  }, true);
  document.addEventListener("dragend", hide_drop_overlay, true);
  document.addEventListener("mousemove", () => {
    if (dropOverlay && dropOverlay.classList.contains("visible")) {
      hide_drop_overlay();
    }
  }, { passive: true });
  window.addEventListener("blur", hide_drop_overlay);
  document.addEventListener("keydown", (e) => {
    if (e.isComposing || e.keyCode === 229) return;
    if (e.key === "Escape") {
      hide_drop_overlay();
      closeCommandPalette();
      closeWfmtInputModal();
      const si = document.getElementById("tool-search");
      if (si && si.value) {
        si.value = "";
        filterSidebarTools("");
      }
    }
  });

  const cmdInput = document.getElementById("cmd-palette-input");
  if (cmdInput) {
    cmdInput.addEventListener("input", (e) => {
      cmdPaletteActiveIdx = 0;
      renderCommandPalette(e.target.value);
    });
    cmdInput.addEventListener("keydown", (e) => {
      if (e.isComposing || e.keyCode === 229) return;
      if (e.key === "ArrowDown") {
        e.preventDefault();
        if (cmdPaletteItems.length > 0) {
          cmdPaletteActiveIdx = (cmdPaletteActiveIdx + 1) % cmdPaletteItems.length;
          updateCmdPaletteActiveVisual();
        }
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        if (cmdPaletteItems.length > 0) {
          cmdPaletteActiveIdx = (cmdPaletteActiveIdx - 1 + cmdPaletteItems.length) % cmdPaletteItems.length;
          updateCmdPaletteActiveVisual();
        }
      } else if (e.key === "Enter") {
        e.preventDefault();
        const chosen = cmdPaletteItems[cmdPaletteActiveIdx];
        if (chosen) {
          closeCommandPalette();
          openDashboardTool(chosen.view);
        }
      } else if (e.key === "Escape") {
        e.preventDefault();
        closeCommandPalette();
      }
    });
  }

  const searchInput = document.getElementById("tool-search");
  if (searchInput) {
    searchInput.addEventListener("input", (e) => filterSidebarTools(e.target.value));
    searchInput.addEventListener("keydown", (e) => {
      if (e.isComposing || e.keyCode === 229) return;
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
      const backdrop = document.getElementById("cmd-palette-backdrop");
      if (backdrop && backdrop.classList.contains("visible")) {
        closeCommandPalette();
      } else {
        openCommandPalette();
      }
    }
  });

  if (window.pywebview && window.pywebview.api) {
    refreshSystemStatus();
    loadSystemFonts();
  }
});
