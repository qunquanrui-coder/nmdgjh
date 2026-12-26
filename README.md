<div align="center">
  <img src="docs/assets/logo.png" alt="泉墨工坊 QuanMoDoc Logo" width="112" height="112" />

  <h1>泉墨工坊 · QuanMoDoc</h1>
  <p><strong>面向 Windows 办公场景的本地桌面文档处理工坊</strong>（原名「泉泉的百宝箱」）</p>

  <p>
    <img src="https://img.shields.io/badge/Version-v2.5.0-0ea5e9?style=flat-square" alt="Version v2.5.0" />
    <img src="https://img.shields.io/badge/Platform-Windows%2010%2F11%20x64-14b8a6?style=flat-square" alt="Windows 10/11 x64" />
    <img src="https://img.shields.io/badge/Python-3.10%2B-3b82f6?style=flat-square" alt="Python 3.10+" />
    <img src="https://img.shields.io/badge/OCR-PP--OCRv5%2Fv6%20多进程%20%2B%20Tesseract-10b981?style=flat-square" alt="PP-OCRv5/v6 Multiprocess + Tesseract" />
    <img src="https://img.shields.io/badge/Tests-118%20Passed-22c55e?style=flat-square" alt="118 Tests Passed" />
    <img src="https://img.shields.io/badge/Privacy-100%25%20本地离线-6366f1?style=flat-square" alt="100% Offline" />
  </p>

  <p>
    集成 <strong>PDF、Word、Excel、多进程 AI OCR、图像处理、水印装订与自动化流水线</strong> 共 <strong>19 项工具 + 1 套自动化流水线</strong>。<br />
    全流程本地离线运行，零云端上传，内置跨机器免解锁启动防护、可视化缩略图选页与防覆盖安全输出，专为政企、财务、法务及内网办公环境打造。
  </p>
</div>

---

## 界面预览

采用全新 **Obsidian Aurora Glass**（深色）与 **Porcelain Aurora**（浅色）双色桌面设计，搭配 Bento 运行概览、矢量线性图标、虚线拖放路径区与底部实时引擎终端：

<table>
  <tr>
    <td width="50%">
      <img src="docs/assets/preview_dashboard.jpg" alt="运行概览工作台" />
      <p align="center"><sub>运行概览工作台：环境自检、高频快捷入口与实时日志</sub></p>
    </td>
    <td width="50%">
      <img src="docs/assets/preview_ocr.jpg" alt="PDF OCR 增强双引擎面板" />
      <p align="center"><sub>PDF OCR 增强：RapidOCR AI 双引擎切换与模糊扫描件增强</sub></p>
    </td>
  </tr>
</table>

---

## 核心亮点

- **新一代多进程离线 AI OCR（PP-OCRv5/v6 + 自动纠偏 + 模糊增强）**
  - 默认内置 **RapidOCR v3（PP-OCRv6 随包全离线 / 支持 PP-OCRv5 与外置高精度模型 `runtime/rapidocr_models/`）**，异常自动回退 PP-OCRv4 与 **Tesseract (OCRmyPDF)**。
  - **多进程页级并发加速**：多页 PDF 自动按 CPU 核心数并发渲染与推理，彻底突破单线程瓶颈；内置 **OpenCV 模糊增强管线**（超分 + 保边去噪 + CLAHE + 非锐化掩模）与 **0.5°~12° 倾斜自动纠偏**，并通过 **PyMuPDF `render_mode=3` 无损透明文本层** 保留原版面清晰度。
- **Word 批量排版规整与多级标题规范化**
  - 内置「招投标书规范」「国标公文（GB/T 9704）」「现代技术报告」三大预设，支持 **1~6 级标题独立配置中/西文字体、中文字号/磅值、加粗、斜体、颜色、对齐、段间距与行距**，并提供标题扫描预览、可选「伪标题智能提升为正规大纲标题」与正文/表格统一规整，可独立使用也可前置接入自动化流水线。
- **PDF 可视化缩略图选页与自动化流水线**
  - `PDF 精准拆分`、`PDF 精准换页` 与 `空白页智能清理` 均支持 **分页按需加载 PDF 缩略图**，可视化点选页码范围或勾选确认要删除的空白页，告别盲猜页码。
  - 内置 **自动化一键流水线**（提供「Word 固化归档流」「扫描件归档流」「标书装订交付流」「受限扫描件解密识别流」四大预设及自由组合，原生串联 `Word 排版规整 → Office 转 PDF → PDF 转图片 → 图片合成 PDF → AI OCR → 瘦身`，跨转图/合图自动无损保留原 PDF 目录书签与页内跳转链接），所有中间步骤在隔离临时区流转，绝不污染原目录。
- **按图片清晰度智能分级压缩**
  - 自动分析 PDF / Word 内每张图片的视觉锐度（Laplacian + Tenengrad）、有效 DPI 与字节密度，自动区分「高清冗余」「普通」「低清保护」三级：高清大图重点瘦身，模糊/低清扫描图重点保护，并具备防膨胀机制。
- **跨机器开箱即用与原文件绝对安全防护**
  - 内置 Windows Mark-of-the-Web（`:Zone.Identifier`）自动解锁与 `QuanMoDoc.exe.config`（`loadFromRemoteSources`），彻底杜绝解压后 `.NET` 拦截 `Python.Runtime.dll` 报错；只读安装目录自动将日志与配置回退至 `%LOCALAPPDATA%\QuanMoDoc\logs`。
  - 全部导出均经由 [`safe_output.py`](safe_output.py) 原子发布，绝不覆盖用户同名原文件；空白页清理修改前自动创建独立 `.blankbak` 备份。
- **现代化工作台交互体验**
  - 支持深色/浅色双主题记忆、**侧边栏折叠为窄图标栏**、**弹窗式 `Ctrl + K` 命令面板**（支持收藏置顶与最近使用）、**首页智能拖放识别推荐横幅**、多文件自由排序队列、实时进度条与一键安全中止、结果一键打开及接力流转。

---

## 19 项办公工具 + 自动化流水线全览

### 自动化编排（1 项）

| 工具 | 支持格式 | 核心能力 |
| :--- | :--- | :--- |
| **自动化流水线** | `.pdf` / `.doc` / `.docx` / `.xls` / `.xlsx` / 图片（多文件队列 / 文件夹） | 一键串联 Word 排版规整、解密、Office 转 PDF、清空白、PDF 转图片、图片合成 PDF（自动保留原书签与页内跳转链接）、去黑边、合并、页码/水印、AI OCR、瘦身；隔离临时区运行、原文件零污染 |

### 文档处理（12 项）

| 工具 | 支持格式 | 核心能力 |
| :--- | :--- | :--- |
| **Word 排版规整** | `.docx` / `.doc`（单文件 / 文件夹） | 批量规范 H1–H6 多级标题（中/西文字体、字号、加粗、斜体、颜色、对齐、段间距、行距）及可选正文与表格样式；内置标书/国标公文/技术报告 3 套预设，支持标题扫描预览与伪标题智能提升 |
| **PDF 合并与整理** | `.pdf`（多文件队列 / 跨目录 / 文件夹） | 自由拖拽与上下调整顺序合并，自动按文件名生成并安全保留目录书签层级，支持统一 0°/90°/180°/270° 旋转 |
| **PDF 水印与页码** | `.pdf`（单文件 / 文件夹） | 中文抗锯齿斜角文字水印（居中/平铺）、PNG 透明印章水印与自动页码装订，精准适配旋转页与偏移裁剪框 |
| **PDF 提取 Word** | `.pdf`（单文件 / 文件夹） | 支持「可编辑排版还原」与「纯图防串行高保真」双模式，自由设定 DPI |
| **空白页智能清理** | `.doc` / `.docx` / `.pdf`（支持递归） | 支持 **PDF 缩略图预览勾选精准删除**，保守保护分节符/奇偶页/含对象页面，修改前自动创建 `.blankbak` 独立备份 |
| **扫描件去黑边** | `.pdf`（单文件 / 文件夹） | OpenCV 灰度轮廓分析精准去黑边，完整兼容旋转页面，边界不确定时自动保留原页 |
| **PDF 精准换页** | `.pdf` + 图片（含 WebP）/ PDF | 支持 **缩略图点选目标页**、页码范围、文件名自动映射与多版本批量生成；自动保留书签与跨页链接 |
| **PDF 精准拆分** | `.pdf`（单文件 / 文件夹） | 支持 **缩略图点选起止范围**、定长拆分与平均拆分，五级容错打开，独立目录输出 |
| **Word 目录拆解** | `.doc` / `.docx` | 极速扫描大纲标题层级（支持自定义继承样式）并推荐最佳级别，无损保留字体表格样式 |
| **Word 批量合并** | `.doc` / `.docx` 文件夹 | 自然数字排序合并，原生无剪贴板 `InsertFile` 写入，自动插入一级标题与分页符，禁用宏 |
| **PDF 权限解密** | `.pdf`（单文件 / 文件夹） | 独立子进程隔离执行，解除打印/复制/编辑限制，支持安全/快速双模式及打开/权限密码 |
| **文档极限瘦身** | `.pdf` / `.doc` / `.docx`（支持批量） | 手动设定目标大小（MB / KB），智能清晰度分级压缩 + Ghostscript 兜底，自动防膨胀 |

### 转换与识别（7 项）

| 工具 | 支持格式 | 核心能力 |
| :--- | :--- | :--- |
| **PDF OCR 增强** | `.pdf`（单文件 / 文件夹） | **RapidOCR (PP-OCRv5/v6)** 多进程并发 + **OpenCV 模糊/纠偏增强** + **Tesseract** 双引擎，无损生成双层可搜索 PDF |
| **通用 OCR 提取** | JPG / PNG / BMP / WebP / 多页 TIFF / 扫描 PDF | 批量识别图片与扫描件文字，按阅读顺序导出 `.txt` / `.md` / `.docx`，前端即时预览并一键复制 |
| **图像转 PDF** | JPG / PNG / BMP / WebP / 多页 TIFF | 自然排序无损合并，自动校正 EXIF 方向，RGBA/LA/PA/调色板透明图自动补白底 |
| **Office 转 PDF** | `.doc` / `.docx` / `.xls` / `.xlsx` | 调用本地 Office 原生引擎批量导出，自动更新目录并保留标题书签，支持 PDF/A 归档与 COM 异常自恢复 |
| **PDF 转图片** | `.pdf`（单文件 / 文件夹） | 遵循 CropBox 裁剪框与旋转角度精准渲染高清 JPG，写入真实 DPI 元数据 |
| **发票自动提取** | 电子发票 PDF / 扫描件 / 图片 | 自动解析电子票并回退 RapidOCR 识别（支持 EXIF 与 180° 倒置智能重试），支持红字负发票与去重汇总 Excel |
| **文档差异比对** | `.docx` / `.xlsx` | Word 段落与合并表格去重比对、Excel 数值（区分布尔/整数）与公式文本比对，自动清洗非法控制字符并生成高亮报告 |

---

## 快速开始

### 方式一：下载开箱即用版（推荐）

普通用户可直接前往 [Releases](https://github.com/qunquanrui-coder/nmdgjh/releases) 下载最新 Windows x64 压缩包，解压后双击运行 **`QuanMoDoc.exe`** 即可使用，无需配置 Python 环境。

### 方式二：源码运行

**运行环境要求**：
- Windows 10 / 11 x64
- Python 3.10 或 3.11
- Microsoft Office（仅 Word / Excel 原生 COM 相关功能需要）
- 仓库已内置 `Ghostscript/`、`poppler_bin/`、`runtime/Tesseract/` 运行时资源

```bash
# 1. 克隆仓库
git clone https://github.com/qunquanrui-coder/nmdgjh.git
cd nmdgjh

# 2. 安装 Python 依赖
pip install -r requirements.txt

# 3. 启动桌面程序
python main.py
```

运行日志自动写入 `logs/app.log`（5MB 自动轮转），未捕获崩溃信息追加记录至 `crash_log.txt`。

---

## 测试与打包

### 运行自动化回归测试

项目内置 **118 项自动化单元测试**（位于 `tests/` 目录），全面覆盖跨机器 MOTW 解锁与打包配置、WebView2 拖拽直连与文件过滤器、Word 多级标题 OOXML 排版规整与流水线串联、PP-OCRv5/v6 多进程并发/纠偏识别、PDF 合并/水印旋转页覆盖/通用文字提取、自动化流水线跨转图无损保留书签与页内链接、缩略图预览与空白页可视删除、输入路径安全、输出防覆盖保护及前后端契约校验：

```bash
python -m unittest discover -s tests -p "test_*.py" -v
```

### 打包 Windows 独立发布包

```bash
python build_modern.py
```

打包脚本将通过 PyInstaller 构建独立目录，同步前端资源与全部本地运行时（`Ghostscript/`、`runtime/`、`poppler_bin/`、`pythonnet` / `clr_loader` 及 `rapidocr` 离线 ONNX 模型），自动生成 `QuanMoDoc.exe.config` 并校验关键产物完整性后发布至 `dist/QuanMoDoc/`（若存在旧版构建将自动备份为 `QuanMoDoc_previous`）：

```text
dist/
└─ QuanMoDoc/
   ├─ QuanMoDoc.exe
   ├─ QuanMoDoc.exe.config
   ├─ web/
   ├─ Ghostscript/
   ├─ runtime/
   └─ poppler_bin/
```

---

## 项目架构

```text
nmdgjh/
├─ .github/workflows/      # GitHub Actions 自动测试、打包与 Release 流程
├─ docs/assets/            # 品牌图标与界面预览图
├─ Ghostscript/            # 内置 Ghostscript 运行时
├─ poppler_bin/            # 内置 Poppler 运行时
├─ runtime/                # 内置 Tesseract 及中英文语言包（支持 rapidocr_models/ 外置模型）
├─ tests/                  # 118 项自动化回归测试套件
├─ web/                    # 本地桌面前端（Obsidian Aurora Glass 界面与交互）
├─ main.py                 # pywebview 桌面入口、freeze_support、MOTW 解锁与拖拽绑定
├─ app_api.py              # API 路由、模块按需懒加载、全局/COM 锁、缩略图与环境自检
├─ bridge.py               # 前后端双向桥接、取消信号与子进程托管
├─ safe_output.py          # 非覆盖式原子输出与独立目录辅助层
├─ build_modern.py         # PyInstaller Windows 一键打包脚本（含 .NET 配置与产物校验）
├─ core_*.py               # 20 个独立业务与自动化流水线核心模块
├─ quanmodoc_icon.ico      # 泉墨工坊多分辨率高清应用图标
├─ requirements.txt        # Python 依赖清单
├─ CHANGELOG.md            # 版本更新日志
├─ LICENSE.MD              # 源码授权说明
├─ README_LICENSE.md       # 授权摘要
└─ EULA.md                 # 官方发布版最终用户许可协议
```

### 技术栈

- **桌面与前端**：`pywebview`、HTML5 / CSS3（Obsidian Aurora Glass）、原生 ES6 JavaScript
- **PDF 引擎**：`PyMuPDF (fitz)`、`pypdf`、`pikepdf`、`pdfplumber`、`pdf2docx`、`img2pdf`
- **Office 自动化**：`pywin32`、`comtypes`、`python-docx`、`openpyxl`、`pandas`
- **AI OCR 与图像处理**：`RapidOCR v3 (ONNX Runtime / PP-OCRv5/v6)`、`OCRmyPDF`、`Tesseract`、`OpenCV`、`Pillow`、`NumPy`
- **工程化与打包**：`PyInstaller`、`unittest`、`GitHub Actions`

---

## 授权说明

> 公开仓库 **不等于** 开源授权，请在使用前仔细阅读相关条款。

- 本仓库源代码未采用开源许可证授权，详见 [`LICENSE.MD`](LICENSE.MD) 与 [`README_LICENSE.md`](README_LICENSE.md)。
- 作者官方发布的打包程序（`QuanMoDoc.exe` 等）可按 [`EULA.md`](EULA.md) 免费下载安装并用于个人及组织内部合法办公使用。
- 如需源码授权、商业使用、二次分发、白标 / OEM 或定制开发合作，请先联系作者获取书面许可。
- 本项目包含或调用的第三方组件（如 RapidOCR、Tesseract、PyMuPDF、Ghostscript 等）仍分别适用其各自开源许可证与使用条款。
