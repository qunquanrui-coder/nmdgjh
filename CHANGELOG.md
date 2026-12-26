# 更新日志

## v2.6.1

- **「Word 排版规整」彻底取消写死固定模板，升级为本机系统字体真下拉选择 + 个人自定义方案**：
  - [app_api.py](app_api.py)：新增原生 Windows GDI 字体枚举接口 `get_system_fonts()`（基于 `EnumFontFamiliesExW`，线程安全缓存并自动过滤 `@` 竖排字体），自动读取当前电脑已安装的全部中文字体与西文/数字字体，并合并常用公文/办公字体兜底。
  - [web/index.html](web/index.html)、[web/style.css](web/style.css)、[web/script.js](web/script.js)：
    - 移除原顶部 3 张写死固定模板卡片（招投标书/国标公文/现代技术报告）与无下拉箭头的 `<datalist>` 文本框。
    - 标题 1~6、正文、表格及顶部批量字体栏全部升级为带分组的真 `<select>` 下拉框（「本机已安装中文字体」「常用办公/公文字体」「本机已安装其他字体」「我添加的字体」「＋ 手动输入其他字体...」），并补全初号（42pt）至七号（5.5pt）完整中式字号体系及自定义磅值支持。
    - 新增 **一键批量设字体栏**（下拉选定中/西文字体后一键「应用到全部标题」或「同步到全文（含正文/表格）」）与 **我的排版方案管理**（内置双主题输入弹窗保存任意多个个人常用方案、下拉一键切换/删除，并同步支持在「自动化流水线」中直接选用个人保存方案）。
- **测试与验证（128 项全量回归 + WebView2 实机校验）**：
  - [build_modern.py](build_modern.py) 与 [app_api.py](app_api.py) 版本号同步升级至 `2.6.1`；[tests/test_v260_features.py](tests/test_v260_features.py) 新增系统字体枚举与前端真下拉/方案契约测试，全套 **128 项单元测试 + WebView2 实机冒烟校验全部通过**。

## v2.6.0

- **新增独立工具「标书防废标体检与脱敏」并接入自动化流水线**：
  - [core_tender_check.py](core_tender_check.py)：面向招投标与政企交付场景，纯本地离线扫描单个或文件夹内 `.docx` / `.pdf` 文档的 **7 大废标高危项**：敏感词/旧项目串标残留（黑名单关键词，全覆盖正文、表格、页眉页脚、文本框与批注）、必查要素缺失（仅校验正文/表格/页眉页脚等正式可见内容，不被批注误导）、未填占位符（`XXX`、`待补充`、`____`、`202X年` 等，精准排除尺寸/型号误报且单页多类占位符全量检出）、未接受修订/批注/隐藏文字（含脚注/尾注修订与 `w:trPr/w:del` 删行）、作者/公司/修改人/模板/`custom.xml`/`people.xml`/XMP 元数据残留、低清图片 DPI 预警及 PDF 空白页检查；前端内置按风险级别（高危/预警/提示）一键筛选报告面板，并可导出自动换行着色 Excel 体检清单。
  - **一键防串标纯净脱敏（`run_tender_sanitize` + 流水线 `sanitize` 步骤）**：纯本地 OOXML / PDF 清洗并安全另存为 `*_已脱敏`（原文件零改动）——清空作者/公司/模板/自定义属性/`people.xml`/PDF 元数据与 XMP、接收并移除正文/页眉页脚/脚注/尾注内全部修订（含删除行/删除格/段落尾标记并关闭 `trackRevisions`）、清理全部批注锚点与批注部件、移除 PDF 审阅批注的同时 **严格保留电子公章（`Stamp`）与手写签批（`Ink`）** 以及目录书签与页内链接。
- **「Word 排版规整」交付级全面升级**：
  - [core_word_format.py](core_word_format.py)：新增 **标书级表格版式规整**（跨页自动重复表头 `w:tblHeader`、禁止行跨页断行 `w:cantSplit` 并正确清除 `w:val="0"`、严格遵循 `w:tblPrEx` 顺序、按版心/嵌套单元格宽度等比缩放 `tblGrid`/`tcW` 含合并列 `gridSpan` 与清零正缩进）、**插图等比缩放与居中**（严格限定行内图片 `<wp:inline>`，绝不破坏封面悬浮 `<wp:anchor>`、组合图形 `<wpg:wgp>` 与图表/SmartArt）、**动态页眉与 `PAGE`/`NUMPAGES` 域页码统一**（自动清除旧页眉表格/控件、支持跳过首页封面与奇偶页页眉页脚、注入 `w:dirty="true"` 与 `w:updateFields`），以及可选 **本地 Word/WPS COM 原子刷新目录与全部域**（临时副本校验后替换）。
- **全系 10 项核心工具与自动化流水线深度优化**：
  - **Microsoft Office → WPS Office 自动回退**（[com_office.py](com_office.py)）：统一封装 COM 调度，未安装 MS Office 时自动无缝回退至 WPS 文字/表格（`KWPS`/`KET`），同时兼容不同 WPS 版本的 `Documents.Open` 参数。
  - **PDF 精准拆分**（[core_split.py](core_split.py)）：新增 **按每卷体积上限（MB）自动分卷**（适配招投标平台 50MB/100MB/200MB 限额，带二分估算与结果缓存）并全程无损保留切片范围内的目录书签（含祖先层级栈防阶梯塌陷）。
  - **Office 转 PDF**（[core_word2pdf.py](core_word2pdf.py)）：导出前自动检测并预警文档未接受修订与批注，新增「内审模式保留修订标记（`Item=7`）」「Excel 宽表自动缩放至 1 页宽」开关，更新图表目录（`TablesOfFigures`），前端完整开放递归与书签模式配置并按文件类型延迟初始化 COM。
  - **PDF 水印与页码**（[core_pdf_watermark.py](core_pdf_watermark.py)）：升级为 **跳过前 N 页（封面/目录）** 与可选跳过页免水印、标书快捷预设、四角印章定位、可选 **底层水印**（扫描件大图遮挡自动提示）、精准 `fitz.get_text_length` 居中/右对齐页码及全页跳过保护。
  - **Word 批量合并**（[core_word_merge.py](core_word_merge.py)）：新增可选「插入文件名作为一级标题」、分页符/下一页分节符（自动断开新节 `LinkToPrevious` 保护各章横向页面与独立页眉）/无缝拼接三选一，以及合并后可选全故事域与目录刷新。
  - **文档差异比对**（[core_diff.py](core_diff.py)）：新增 **PDF 文档差异比对**（适合招标初版 vs 补遗澄清对照，剥离页码前缀防止插页引发全文错位）、补齐 Word 有效页眉/页脚比对（严格遵循首页不同与奇偶页开关），并升级 Excel 差异报告着色与自动换行。
  - **空白页智能清理**（[core_blank_page.py](core_blank_page.py)）：Word 端新增热点路径短路预判提速 10×~20×，PDF 端新增可选 **扫描件空白背面检测**（支持边缘裁边去装订黑边与安全删页上限保护）。
  - **文档极限瘦身**（[core_compress.py](core_compress.py)）：加密 PDF 提前友好报错、Ghostscript 纯 ASCII 相对工作目录暂存彻底规避中文路径问题、通过 `fitz.Pixmap` 解码安全识别纯不透明 SMask 并严格保护 1-bit/反相遮罩与 `/Mask`、Word 智能压缩引入内存级体积估算与全新 `ZipInfo` 强制 `ZIP_DEFLATED` 重压。
  - **PDF 合并与整理**（[core_pdf_merge.py](core_pdf_merge.py) & [web/script.js](web/script.js)）：队列支持 **HTML5 真拖拽排序 + 一键自然排序 + 异步总页数/体积预估**，新增 **双面装订偶数页自动补白**（确保每章从正面奇数页起印且不给末尾空文档误补页），并加固跳级书签层级映射。
  - **自动化流水线**（[core_pipeline.py](core_pipeline.py)）：批量 `Office 转 PDF` 复用单一 Word/Excel COM 实例大幅提速；集成 `sanitize` 步骤（`word2pdf → sanitize` 自动先本地预清 `.docx` 修订与批注再转 PDF 脱敏），支持流水线跳过前 N 页与水印面板联动，补齐前置全参数校验与步骤持久化。
- **3-Agent 独立交叉验证审计 + 全量回归与 WebView2 实机校验（127 项全部通过）**：
  - [build_modern.py](build_modern.py) 升级版本号至 `2.6.0` 并补齐 `com_office` 与 `core_tender_check` 打包清单；[tests/test_v260_features.py](tests/test_v260_features.py) 覆盖全部新增能力与 3-Agent 审计回归点，全套 **127 项单元测试全部通过**。

## v2.5.0

- **新增独立工具「Word 排版规整」（多级标题、正文与表格批量样式规范化）**：
  - [core_word_format.py](core_word_format.py)：基于 OOXML 底层精准改写单个或文件夹内 `.docx` / `.doc` 文档样式（旧版 `.doc` 经本地 Word COM 安全升级转换，内置防口令弹窗/防编码阻塞与取消检查），严格遵循 ECMA-376 元素顺序并保留原文档图片、公式、页眉页脚、书签、超链接与目录域。
  - **多级标题 1~6 全维度精细化配置**：支持按级别分别指定中文字体（`w:eastAsia`）、西文字体（`w:ascii`/`w:hAnsi`/`w:cs`）、中文字号/磅值（如小二、三号、小四等）、加粗、斜体、颜色、对齐方式、段前/段后间距及行距；自动清除主题字体/主题色及 `w14:textFill` 特效防止 Word 覆盖，显式写入关闭加粗/斜体标签防止样式继承回弹；深度遍历 `<w:hyperlink>` / `<w:ins>` / `<w:sdt>` 等内联容器，保护 7~9 级大纲标题不受误改，并仅对标题专属的多级编号同步字体字号（自动跳过与正文或表格共享的编号）。
  - **三大内置预设 + 标题扫描预览 + 伪标题智能识别**：内置「招投标书规范」「国标公文（GB/T 9704）」「现代技术报告」三大规范预设；支持执行前扫描预览文档各级标题分布；提供可选「智能识别伪标题并提升为正规大纲标题」（支持中文章节与多级数字编号，精准排除小数、日期、IP 与版本号）以及可选「正文（首行缩进 2 字符，自动保护项目符号列表悬挂缩进与行内图最小行距）」与「表格文字（合并单元格去重）」统一规整。
- **接入「自动化流水线」与工作台全链路适配**：
  - [core_pipeline.py](core_pipeline.py)、[app_api.py](app_api.py)、[web/index.html](web/index.html)、[web/style.css](web/style.css)、[web/script.js](web/script.js)：在自动化流水线中前置新增 `wordformat`（Word 排版规整）步骤（排在「Office 转 PDF」之前），支持「跟随独立工具面板自定义规则」与三大快捷预设一键切换；增加步骤顺序约束、入参前置校验、目录重跑自动跳过 `*_已排版.docx`、加密 `.docx` 友好报错，并完整接入深/浅主题样式、结果接力、`Ctrl+K` 命令面板与首页智能拖放（精准区分 Word 与 Excel 推荐）。
- **PyInstaller 打包加固与多 Agent 交叉验证（118 项全量回归）**：
  - [build_modern.py](build_modern.py)：补齐 `core_word_format`、`lxml` / `lxml.etree` / `lxml._elementpath` 隐藏导入与 `docx` 模板数据收集（`--collect-data=docx`），并在构建产物校验中强检 `docx/templates/default.docx` 与 `lxml.etree` 二进制扩展完整性。
  - [tests/test_word_format.py](tests/test_word_format.py)：经 3-Agent 独立交叉验证审计并逐项修复 OOXML 编号同步、样式继承引用、复域状态机目录识别、合并单元格代理复用、COM 防弹窗、流水线顺序及矩阵控件双主题样式等全部隐患，自动化回归测试扩充至 **118 项全部通过**。

## v2.4.2

- **自动化流水线跨「PDF 转图片 → 图片合成 PDF」无损保留原 PDF 书签与页内跳转链接**：
  - [core_pipeline.py](core_pipeline.py)：新增 `_extract_pdf_structure` 与 `_restore_pdf_structure`——在进入 `PDF 转图片`（且后续包含 `图片合成 PDF`）前自动暂存原 PDF 的完整目录书签树（含多级层级、中文标题、精准 Y 坐标、缩放、加粗/斜体/颜色、折叠状态、`LINK_NONE` 分组容器与安全外链）及正文页内跳转链接（完整支持 Word / WPS / Acrobat 导出的 `LINK_NAMED` 命名目标 `/Names/Dests`、`/FitH`、`/Fit`、`/XYZ null Y null` 及常规 `LINK_GOTO` / `LINK_URI`），并在 `图片合成 PDF` 重建后按页面尺寸比例无损回写；严格过滤非法控制字符与不安全协议，并对 `page.insert_link` 的 PDF 字符串元字符及 `/Link` 子串进行转义防注入、防丢链，同时修正 `doc.set_toc` 的 `collapse` 父子传播语义与 `/Outlines` 根 `/Count` 校验。
  - [web/script.js](web/script.js) & [web/index.html](web/index.html)：将「空白页智能清理」调整至「PDF 转图片」之前执行（兼顾所有既有预设，在转图前直接清除矢量空白页并自动前移书签页码，避免转图后白页变图片被跳过）；优化纯图片勾选空白页清理与步骤顺序冲突提示。
- **跨步骤全链路书签、链接与可搜索中文 OCR 文本层保真加固**：
  - [core_compress.py](core_compress.py)：新增未内嵌 CJK CID 字体（`china-ss` / `Song`）检测与 PyMuPDF 原位深度保真压缩兜底，彻底解决 RapidOCR 双层 PDF 在高压力压缩触发 Ghostscript 兜底时中文可搜索文本层被改写为乱码的问题，同时完整保留目录书签与页内链接。
  - [core_pdf_merge.py](core_pdf_merge.py)：升级为 `get_toc(simple=False)` 合并书签，完整保留 `LINK_NONE` 分组容器、`LINK_URI` 书签、精准跳转坐标及折叠/样式属性，修复跳过空容器书签导致子书签错挂至上一章节的问题。
  - [core_ocr.py](core_ocr.py)：Tesseract（`ocrmypdf`）`force_ocr=True` 路径增加页内跳转链接暂存与自动补回，防止强制重绘剥离 `/Annots` 目录页链接。
- **多 Agent 交叉验证与 113 项全量回归**：
  - 经 3-Agent 独立交叉验证并实机修复 PyMuPDF 空大纲 `m_internal` 判空保护与上述 5 项高危/严重隐患；自动化回归测试扩充至 **113 项全部通过**。

## v2.4.1

- **修复文件选择按钮无反应缺陷（全工具文件对话框过滤器合规化与兜底重试）**：
  - [app_api.py](app_api.py)：修复 `_FILE_FILTERS` 中 `pipeline` / `word_pdf` / `diff` 过滤器名称包含 `/` 字符触发 `pywebview.util.parse_file_type` 抛出 `ValueError` 导致「添加文件」「选文件」无响应的问题；`pipeline` 过滤器同步补齐常见图片格式支持；为 `ask_file` / `ask_files` 增加捕获 `ValueError` 自动无过滤器重试兜底，并加锁保护 `_get_writable_log_dir` 首次探测竞态。
- **修复窗口拖入文件/文件夹无反应缺陷（WebView2 原生直连拖拽通道 `QuanMoDrop`）**：
  - [main.py](main.py) & [web/script.js](web/script.js)：在 `window.events.initialized` 确定渲染后端为 `edgechromium` 时挂载 WebView2 原生 `WebMessageReceived` 钩子（`QuanMoDrop`），同步采集 `File` 与 `FileSystemHandle` 并同时提取 `CoreWebView2File.Path` 与 `CoreWebView2FileSystemHandle.Path`，彻底解决拖入文件夹报错及文件名含 `%` 被 `unquote` 破坏导致无反应的问题；路径记忆与前端回调全部下沉至后台守护线程避免阻塞 UI 线程；非 WebView2 渲染器自动回退至 `_bind_drag_and_drop`，纯文本拖入输入框不再误拦或误报提示，并增加 `dragend` / `mousemove` 遮罩防卡死恢复。
- **自动化流水线新增「PDF 转图片」与「图片合成 PDF」并上线「Word 固化归档流」**：
  - [core_pipeline.py](core_pipeline.py)、[web/index.html](web/index.html)、[web/script.js](web/script.js)：流水线新增 `pdf2img`（PDF 转图片，支持长边像素与 JPG 质量配置）与 `img2pdf`（图片合成 PDF）两大步骤，新增默认预设 **「Word 固化归档流」**（`Office 转 PDF → PDF 转图片 → 图片合成 PDF → RapidOCR AI 增强 → 文档极限瘦身`），支持直接导入图片文件及纯转图目录发布。
  - [bridge.py](bridge.py) & [core_pipeline.py](core_pipeline.py)：新增线程局部 `progress_scope` 实现流水线多步骤/多文件进度单调平滑推进（不再 0%↔100% 反复跳变）；保持松散图片队列顺序与单图原名命名；使用短中性工作文件名规避 Windows 260 字符 `MAX_PATH` 路径溢出；前置校验 `pdf2img` 后漏选 `img2pdf` 的断链组合、拒绝零生效空跑复制，扫描目录自动跳过 `.blankbak` 备份且不被尾部空目录篡改输出路径；修复 `pdfmerge → pdf2img` 产出目录尾带 `.pdf` 后缀问题。
- **UI 细节打磨、参数校验与 CI 同步**：
  - [web/style.css](web/style.css) & [web/index.html](web/index.html)：修复水印页「全页平铺矩阵」复选框在 `.input-group` 内受限宽折行/溢出问题；动态联动「同时添加页码」与「首页（封面）不加页码」显示状态；流水线 4 预设卡片采用 2×2 平衡网格布局。
  - [core_pdf2img.py](core_pdf2img.py)、[core_compress.py](core_compress.py)、[core_pdf_merge.py](core_pdf_merge.py)、[core_unlock.py](core_unlock.py)：补齐 `bool` / `Inf` / 非整数浮点 / 非法压缩单位参数严格校验及解密取消竞态修复；[.github/workflows/build.yml](.github/workflows/build.yml) 非标签构建自动同步 `build_modern.APP_VERSION` 基准版本号。
  - 经 3-Agent 独立交叉验证审计 + WebView2 实机冒烟校验，自动化回归测试扩充至 **110 项全部通过**。

## v2.4.0

- **跨机器开箱即用启动修复（三层防护彻底解决 `Python.Runtime.Loader.Initialize` 报错）**：
  - [main.py](main.py)：调整启动时序，将 `multiprocessing.freeze_support()` 置于最顶层且在任何初始化/导入之前执行（彻底避免冻结 EXE 派生多进程子工作进程时重复扫描或争抢日志文件句柄）；主进程启动时自动清除程序目录及 `_MEIPASS` 下 `.dll/.pyd/.exe` 的 Windows 网络下载锁定标记（NTFS `:Zone.Identifier` ADS）；若安装目录只读（如 `Program Files`），日志与配置自动安全回退至 `%LOCALAPPDATA%\QuanMoDoc\logs`。
  - [build_modern.py](build_modern.py) & [.github/workflows/build.yml](.github/workflows/build.yml)：自动生成配套 `.NET` 运行配置 `QuanMoDoc.exe.config`（开启 `<loadFromRemoteSources enabled="true" />`），显式收集 `pythonnet` / `clr_loader` / `rapidocr` 离线文件与模型，并在 CI 构建后强校验关键 DLL、`.exe.config` 与离线 ONNX 模型完整性。
- **PDF OCR 引擎全面升级（PP-OCRv5/v6 + 多进程页级并发 + 倾斜纠偏）**：
  - [core_ocr.py](core_ocr.py)：升级支持 `rapidocr` v3（内置离线 **PP-OCRv6** / 本地缓存 **PP-OCRv5** / 外置高精度模型目录 `runtime/rapidocr_models/`），初始化阶段即显式绑定本地模型路径并预加载校验，彻底杜绝离线环境隐式联网，异常时平滑回退 `rapidocr_onnxruntime`（PP-OCRv4）。
  - 新增 **多进程页级并发加速**（多页 PDF 自动按 CPU 核心数开启多进程并发渲染与推理，支持随时点击「停止任务」立即终止并回收子进程池，进程池异常时自动回退单进程续跑）、**OpenCV 自动倾斜纠偏（0.5°~12° 双向校正 + 透明文本层坐标逆映射）** 与可选 **180° 倒置检测开关**（默认关闭提速约 20%）。
  - 放开 `Global.max_side_len=4200` 与 `Global.text_score=0.35`，修复 300/400 DPI 渲染与模糊超分被隐式缩图的问题；改进倾斜文本行字号与基线计算；[core_invoice.py](core_invoice.py) 同步接入共享引擎、EXIF 方向校正与 180° 倒置发票智能重试择优。
- **新增 3 项高频办公工具 + 自动化多步骤流水线（全系扩充至 18 项工具 + 流水线）**：
  - **PDF 合并与页面整理**（[core_pdf_merge.py](core_pdf_merge.py)）：跨目录多选/拖入 PDF 自由排序合并，自动按原文件名生成一级书签并安全保留子书签层级（防跨级 `set_toc` 异常丢书签），支持统一 0°/90°/180°/270° 旋转与重跑自排除保护。
  - **PDF 水印与页码装订**（[core_pdf_watermark.py](core_pdf_watermark.py)）：支持中文抗锯齿斜角文字水印（居中/平铺）、PNG 透明印章水印以及自动页码装订（支持起始页码、跳过封面首页与五方位定位），通过 `pdf_cb * page.transformation_matrix` 精准适配 0°/90°/180°/270° 旋转页及非零 CropBox/MediaBox，统一缩放防宽高比变形。
  - **通用 OCR 文字提取**（[core_ocr_extract.py](core_ocr_extract.py)）：批量识别图片（含多页 TIFF 与 EXIF 旋转校正）或扫描版 PDF，按阅读顺序分行导出为 `.txt` / `.md` / `.docx`（自动清洗 XML 非法控制字符），前端支持实时文本预览与一键复制。
  - **自动化一键流水线**（[core_pipeline.py](core_pipeline.py)）：内置「扫描件归档流」「标书装订交付流」「受限扫描件解密识别流」三大预设及自定义步骤链路，全部中间产物在隔离临时区流转，绝不污染原文件，支持混合格式安全直通与重跑防自吞。
- **PDF 可视化缩略图选页与桌面交互体验全面升级**：
  - [app_api.py](app_api.py) & [core_blank_page.py](core_blank_page.py)：新增分页按需渲染 PDF 缩略图接口 `render_pdf_thumbnails`、扫描版 PDF 自动探测及空白页缩略图勾选确认删除（`preview_pdf_blank_pages` / `run_rm_blank_selected_pages`）；补齐后端全局任务互斥锁与取消状态自动清零保护。
  - [web/index.html](web/index.html) / [web/style.css](web/style.css) / [web/script.js](web/script.js)：新增 **侧边栏窄图标折叠模式**、**弹窗式 `Ctrl+K` 命令面板**（支持收藏置顶与最近使用记忆、键盘上下滚动直达）、**首页智能拖放识别推荐横幅**，以及 `PDF 精准拆分` / `PDF 精准换页` / `空白页智能清理` 内的可视化缩略图选页抽屉。
- **多轮 3-Agent 交叉验证审计与 103 项全量回归**：
  - 连续执行 2 轮独立 3-Agent 交叉验证（覆盖前端/API、后端引擎、CI/打包与 Python 3.10 兼容性），一次性修复包含冻结多进程初始化顺序、旋转+非零 CropBox 水印 32% 偏移缺口、PDF 合并跨级书签丢失、离线 RapidOCR 延迟初始化、倒置发票重试阈值、空白页抽屉状态同步、DOM 注入防护与 CI 依赖校验脚本等 30+ 项缺陷；自动化回归测试扩充至 **103 项全部通过**。

## v2.3.1

- **全新品牌与桌面图标升级**：
  - 软件正式更名为 **泉墨工坊（QuanMoDoc）**，Windows 打包产物统一为 `QuanMoDoc.exe`（兼容原「泉泉的百宝箱」全部功能与配置）。
  - 定制「Obsidian Aurora Glass」风格多分辨率透明矢量质感桌面图标（[quanmodoc_icon.ico](quanmodoc_icon.ico)，内置 16×16 至 256×256 全套 7 档高清图层），同步应用于桌面窗口、任务栏、侧边栏品牌徽标与 GitHub 项目展示。
- **GitHub 自述文件全面焕新**：
  - 重写 [README.md](README.md)，新增品牌头图、界面视觉预览、15 项工具能力矩阵、双引擎 AI OCR 与智能清晰度压缩特性说明及开发测试指南。

## v2.3.0

- **全新「Obsidian Aurora Glass」界面视觉重构**：
  - 全量重设计深色（Obsidian Aurora Glass）与浅色（Porcelain Aurora）双色主题，升级通透玻璃质感卡片、微光顶边与对比度层级；同步补齐 `color-scheme`、结果接力下拉菜单与浅色模式加载动画/悬停对比度修复。
  - 侧边栏与首页快捷入口全面替换为统一线性矢量 SVG 图标，新增 `PDF OCR 增强`「AI 升级」徽标；重构运行概览 Bento 仪表盘、三色顶条 KPI 统计卡片与环境自检条。
  - 全部 15 个工具页面统一升级为虚线拖拽路径选择区（Dropzone Path Picker）；优化侧边栏 `Ctrl+K` 搜索（支持自动隐藏空分组、修复中文输入法回车误触跳转、支持全局 `Esc` 清空）。
- **PDF OCR 增强引擎重大升级（免费离线高精度 AI OCR）**：
  - 默认引擎升级为 **RapidOCR 高精度 AI 引擎（PP-OCRv4 ONNX，Apache 2.0 免费开源、纯本地离线）**，并内置 **OpenCV 模糊扫描件图像增强管线**（可选双三次超分 + 保边双边去噪 + CLAHE 自适应局部对比度拉伸 + 非锐化掩模锐化），大幅提升模糊、发灰、低对比度中文扫描件的识别准确率。
  - 采用 **PyMuPDF 原版面无损透明文本层（`render_mode=3`）** 写入，完整保留原 PDF 清晰度与矢量内容，精准适配 0°/90°/180°/270° 旋转页面与竖排文字坐标定位。
  - 前端新增 **双引擎可视化切换卡片**（RapidOCR AI 引擎 / Tesseract 传统引擎）、**图像增强模式分段控制**（智能自适应 / 深度模糊修复 / 极速原图）、**识别清晰度切换**（150 / 220 / 300 DPI）及「跳过已有可搜索文本页面」开关；RapidOCR 不可用时自动安全回退 Tesseract。
- **全项目 3-Agent 交叉验证深度排错与修复**：
  - **`core_pdf_cleaner.py`（严重修复）**：修复 90°/180°/270° 旋转 PDF 扫描件在未旋转坐标系绘制白边遮罩导致误遮正文内容的严重缺陷，引入 `page.wrap_contents()` 与 `page.derotation_matrix` 精确坐标逆变换。
  - **`core_blank_page.py`（严重修复）**：修复 Word 中分节符（`^b`）因文本同为 `\x0c` 被误判为手动分页符并误删破坏版式的问题；修复 Windows 下 Word 独占文件锁导致先打开再备份失败的问题（改为打开前预备份，无改动自动清理未用备份）；补齐加密 PDF 预检与不可删末尾空白页复核。
  - **`core_ocr.py`**：修复旋转页与竖排文本层坐标偏移、空白页误触发二次增强、`hidden_subprocess_windows` 全局 `Popen` 补丁误拦截资源管理器及线程安全/取消竞态、`_ensure_tessdata_ready` 锁保护、`*_可搜索__tmp__*` 过滤与批处理进度条跳变。
  - **`core_invoice.py`**：修复 `get_standard_rate` 中 `endswith("13")` 被 `val % 10 == 3` 遮蔽成死代码导致 `113%` 等粘连税率误判为 `3%` 的 Bug，并补充 `9%` 尾数兜底。
  - **`core_pdf_replace.py`**：通过 Pillow + `ImageOps.exif_transpose` 统一处理图片替换，修复 `.webp` 报 `FzErrorFormat` 崩溃与手机拍照 EXIF 旋转横置问题；修复异常时 `target_doc` 句柄泄漏、补齐加密/空页校验并统一输出路径契约。
  - **`core_img2pdf.py`**：为 `img2pdf.convert` 增加 `rotation=img2pdf.Rotation.ifvalid` 修复 EXIF 方向为 0/非法时崩溃问题；支持多页 TIFF 全页转换、`PA` 透明模式补白、单图级取消检查与目录级容错。
  - **`core_unlock.py` & `core_compress.py`**：补齐解密结果及 Word 无图无损压缩分支的 `output_path` 返回契约（恢复「打开输出位置」与「一键接力」功能）；修复权限加密 PDF 忽略用户提供口令的问题；隔离解密临时目录防止中止残留；修复压缩中止返回 `error` 而非 `cancelled` 及 `.docx` 相对媒体路径归一化问题。
  - **`core_diff.py`**：自动清洗 Word/Excel 文本中的 XML 非法控制字符（如 `\x0b` 软回车）防止导出报告报 `IllegalCharacterError`；安全跳过 Excel 图表工作表（`Chartsheet`）；修复 `True == 1` 布尔与数值变更漏报、`DataTableFormula` 误报及 Word 插入/删除倒置区间显示。
  - **`core_word_split.py` / `core_word2pdf.py` / `core_word_merge.py` / `core_split.py` / `core_pdf2img.py` / `core_pdf2word.py`**：补齐 Word 拆分打开空密码参数防 COM 弹窗死锁、继承样式 `w:outlineLvl` 解析与 Word 全局选项还原；修复单文件 `.doc` 转 PDF 被文件夹复选框拦截、相对路径导出偏差与 COM 崩溃自恢复；补齐多模块批量容错、加密/空页校验与进度条防踩踏。
  - **`bridge.py` / `app_api.py` / `main.py` / 前端状态与打包**：修复 `register_process` 取消竞态与窗口关闭未清空句柄、修复含逗号路径 `explorer /select` 失效与解锁锁内 UI 回调；加固 `localStorage` 偏好校验、清空/异步防串台、多文件拖放填槽；补齐 `build_modern.py` 的 `rapidocr_onnxruntime` / `onnxruntime` / `pikepdf` / `shapely` / `pyclipper` 打包收集并校准 `requirements.txt` 依赖版本区间。

## v2.2.1

- **独立深度审计与安全加固修复**：
  - **修复单文件接力误伤风险**：`Office 转 PDF`、`PDF 精准换页`、`空白页清理` 处理单文件时精确返回产物文件路径（不再返回父目录），前端解耦「打开目录」与「接力流转」路径，避免一键接力误触整个目录批量处理。
  - **修复拖放遮罩卡死风险**：调整 `pywebview` DOM 拖拽事件传播配置，仅对文件拖放显示遮罩，并增加空拖放回调、`Esc` 与失焦多重兜底释放。
  - **加固并发任务与取消/进度机制**：`app_api.py` 增加长任务引用计数保护、前端防止跨工具重叠启动踩坏全局进度与取消状态；`core_ocr` 将 `SilentPopen` 子进程接入活跃进程表与页级进度；`core_compress`、`core_pdf_cleaner`、`core_blank_page`、`core_pdf2word`、`core_pdf_replace`、`core_diff` 全部补齐页级/阶段进度推送与即时中止检查。
  - **补齐全部 15 个工具的文件元信息秒览**：修复 9 个工具缺失 `meta-*` 预览条的问题，同时修复压缩预设未保存偏好、PDF 拆分切换更小文档时结束页未回钳及接力至 Word 目录拆解自动触发大纲扫描。

## v2.2.0

- **全新现代化桌面 UI 与生产力交互升级**：
  - 全面美化界面视觉体系，新增 **深色 / 浅色双主题切换**（自动记忆偏好），重构仪表盘、侧边栏分组与表单卡片布局。
  - 新增侧边栏 **实时工具搜索（`Ctrl + K` 快捷键）**，支持中英文关键词快速直达 15 项工具。
  - 仪表盘新增 **真实本地运行环境自检**（动态探测 Office COM、Ghostscript、PyMuPDF/Poppler、Tesseract/RapidOCR 实时状态）及本次会话完成统计。
  - 新增 **可视化实时进度条与「停止任务」中途取消按钮**（支持优雅中止长任务并终止活跃子进程，关闭窗口自动回收子进程）。
  - 新增 **文件/文件夹原生拖放导入**、**文件元数据秒览**（选定 PDF 自动显示页数、大小、加密状态，文件夹显示分类文件数）及 **常用参数与上次打开目录自动记忆**。
  - 新增 **任务结果横幅一键「打开输出位置」与「继续送到下一个工具」接力流转**，无需反复切菜单找文件；日志终端支持按级别着色、复制、清空与展开/收起切换。
  - 补齐 `文档极限瘦身`、`PDF 精准拆分`、`PDF 转图片` 的 **文件夹批量处理模式**，实现全系工具批量能力统一。
  - 文件选择对话框优先调用原生窗口并按工具类型自动过滤文件格式；修复批量任务刷屏弹出重复 Toast 通知的问题。
- **核心引擎 Bug 修复与性能优化**：
  - **启动速度大幅提速**：[main.py](main.py) 与 [app_api.py](app_api.py) 实现 15 个核心模块按需懒加载，并延迟初始化 RapidOCR 与 Tesseract 语言包同步，大幅缩短软件冷启动时间。
  - **`core_word_merge.py`**：升级为 Word COM 原生 **无剪贴板 `InsertFile` 合并**（彻底消除后台合并时与用户 `Ctrl+C` 抢剪贴板串内容风险）；修复首个文档错误插入页首分页符导致合并文档第 1 页空白的 Bug；严格限定仅合并 `.doc/.docx`；采用跨语言标题样式 ID（`-2`）兼容中英文 Office。
  - **`core_word_split.py`**：修复拆分后无条件删除第 1 段落可能误删标题的 Bug（仅在首段严格为空且不含表格/图片时清理）；修复未识别大纲时返回状态缺失导致前端显示绿色的 Bug；过滤 Windows 保留设备名与尾随点号。
  - **`core_pdf_cleaner.py`**：改为直接以灰度无透明通道渲染，修复 RGBA/CMYK/Gray+Alpha 页面触发 OpenCV 通道断言崩溃的问题并降低 3 倍内存占用；修复非零偏移 MediaBox 裁边坐标偏移；批量模式支持单文件容错与部分完成回报。
  - **`core_blank_page.py`**：使用 NumPy 向量化加速 PDF 视觉判空；优化 Word 清理循环仅在发生删除/修复后重新分页，大幅提升大文档速度；修复全部/部分失败仍返回 `success` 的问题。
  - **`core_diff.py`**：修复 Word 合并单元格重复输出多条差异的 Bug；Excel 比对改为稀疏有效单元格坐标遍历，彻底避免百万空格式行卡死；兼容 `ArrayFormula` 并真正生效 `strict` 开关。
  - **`core_invoice.py` & `core_ocr.py`**：实现 RapidOCR 与 Tesseract 中文路径语言包同步的按需懒加载，显著加快软件启动速度；发票税率补充 `5%` 征收率并增加偏差阈值防止误套税率；OCR 批量文件夹自动跳过已生成的 `*_可搜索.pdf` 并支持单文件失败容错。
  - **`core_img2pdf.py` / `core_pdf2img.py` / `core_pdf2word.py` / `core_split.py` / `core_word2pdf.py` / `core_pdf_replace.py` / `core_unlock.py`**：补齐参数边界校验、透明调色板 PNG 补白与 EXIF 方向校正、加密 PDF 友好提示、子进程与文件句柄清理、日志按 5MB 轮转保护。

## v2.1.7

- **文档瘦身升级为“按清晰度智能分级压缩”**：
  - 保留用户手动设定目标大小（MB / KB），新增“智能清晰度分级压缩”开关（默认开启），同时兼容原有传统压缩模式。
  - **单图清晰度预检**：基于 OpenCV / NumPy 综合评估每张图片的视觉锐度（Laplacian 方差 + Sobel Tenengrad 梯度能量）、有效分辨率（PDF/Word 实际显示 DPI 与像素尺寸）及字节密度（BPP），自动将图片划分为「高清冗余」「普通」「低清保护」三级。
  - **差异化压缩策略**：高清图优先以更大压缩比降采样与降质，原本模糊、低分辨率或已高度压缩的图片尽量跳过或仅轻度压缩以保护清晰度，并加入防膨胀保护（压缩后变大则保留原图）。
  - **PDF 逐图智能压缩 + Ghostscript 兜底**：优先通过 PyMuPDF 按唯一图像对象逐图替换压缩，保留矢量文字清晰无损；若仍高于目标大小则自动衔接 Ghostscript 深度兜底。
  - **修复 Ghostscript 回提 DPI 缺陷**：每轮 Ghostscript 均基于无损优化后的原输入重采样，避免回提 DPI 时在已降采样文件上二次劣化。

## v2.1.6

- **日志体系补齐**：新增 `logs/app.log` 结构化运行日志记录，`bridge.update_terminal` 与 `app_api` 任务执行全链路自动落盘；`crash_log.txt` 改为带时间戳追加模式，避免覆盖历史崩溃现场。
- **前端与后端能力对齐**：
  - `PDF 精准拆分` 页面补齐“范围提取（起始页 / 结束页）”模式入口。
  - `PDF 提取 Word` 与 `PDF 权限解密` 页面补齐“选文件夹”批量处理按钮。
  - 前端终端日志面板增加最大行数（1000 条）滚动裁剪保护，防止超大批量任务导致 DOM 卡顿。
- **文件与资源安全加固**：
  - `core_split.py`：修复 `mmap` 句柄与打开文件未关闭导致的 Windows 文件锁泄漏，将弃用的 `tempfile.mktemp` 替换为安全的 `tempfile.mkstemp`。
  - `core_pdf2word.py` / `core_pdf_replace.py` / `core_word_split.py`：统一接入 `safe_output`（`publish_output` / `new_output_directory`），避免中途异常留下残缺文件或同名覆盖已有结果。
  - `core_diff.py` / `core_invoice.py`：显式关闭 `openpyxl` 工作簿句柄；对旧版 `.xls` 差异比对给出明确转换提示，并统一中文化心跳日志。
  - `core_compress.py`：增加空路径、非文件及非正数目标大小参数校验。
  - `build_modern.py`：显式加入 `--hidden-import=safe_output` 打包声明。

## v2.1.5

- 拒绝空文件或文件夹路径，防止误处理程序目录中的文件。
- PDF 拆分和 PDF 转图片每次导出到独立目录，Word 合并遇到同名结果时自动另存。
- 修复 PDF 转图片在旋转或裁剪页面上截断内容的问题。
- PDF 解密报告成功和失败数量，并保护已有解密结果。

## v2.1.4

- 修复 PDF 去边可能遮盖页面内容的问题，并在无法确定内容边界时保留原页面。
- 修复 PDF 换页后部分内部链接丢失的问题，保留已有目录和书签。
- 修复空白页清理的跨盘处理和备份保护问题。
- 修复发票负数金额识别及未知税率被默认为 1% 的问题。
- 修复 Word 表格内容和 Excel 公式更改在差异报告中漏报的问题。
- 保护已有转换、压缩和汇总结果，避免同名文件被覆盖；禁用 Office 自动化打开文档时的宏。
- 打包时保留已有构建产物，统一 Windows 文件版本信息。

## v2.1.3

- 修复 OCR 功能中 `threads` 参数名错误导致的处理异常（修正为 `jobs`）。

## v2.1.2

- （版本内容合并至 v2.1.3）

## v2.1.1

- PDF 换页支持单个原始 PDF 搭配替换来源文件夹内多个 PDF，按替换文件名分别生成多个结果文件。
- PDF 换页来源文件夹增加明确模式选择，图片文件夹可作为一组替换页，图片按文件名数字大小升序处理。

## v2.1.0

- 新增 PDF 换页工具，支持单个 PDF、文件夹批量处理、文件名识别页码，以及图片 / 图片文件夹 / PDF 页面作为替换来源。

## v1.5

- 将 Windows 打包产物从 `main.exe` 更名为 `QuanQuanTreasureBox.exe`。
- 补齐 Windows 文件版本信息，产品名统一为“泉泉的百宝箱”。
- 迁移到 pywebview 桌面壳，使用本地 Web 前端作为主界面。
- 引入 bridge / app_api 前后端桥接层，统一前端调用入口。
- 完善 Word / Excel COM 类任务的串行执行与资源释放。
- 增强长任务心跳日志，改善 OCR、压缩、转换等耗时任务的反馈。
- 优化 PDF / Word 压缩结果选择策略，优先接近目标大小而不是盲目压缩。
- 修复打包后前端资源和运行时目录定位问题。

## v1.1

- 发布首个稳定版本。
- 集成 PDF、Word、Excel、OCR、发票提取、文档压缩与差异比对等核心办公工具。
- 增加 PyInstaller 打包脚本和 GitHub Actions Windows 构建流程。
