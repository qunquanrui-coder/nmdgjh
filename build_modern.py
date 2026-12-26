# -*- coding: utf-8 -*-
"""
build_modern.py
pywebview 版稳定打包脚本（Windows / Python 3.10）

目标：
1. 固定输出 dist/QuanMoDoc/QuanMoDoc.exe
2. 物理复制 web 前端资源到 dist/QuanMoDoc/web
3. 自动补充 pywin32 DLL
4. 打包后物理复制 Ghostscript / runtime / poppler_bin
5. 尽量避免把 Qt / GTK / CEF 等不需要的 pywebview 后端打进来
6. 修复 GitHub Actions / Windows 控制台中文日志编码报错
7. 写入 Windows 文件版本信息，便于发布、快捷方式和企业分发识别
"""

from __future__ import annotations

import os
import re
import shutil
import site
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Optional


def setup_console_encoding() -> None:
    """
    修复 GitHub Actions / Windows 控制台下中文日志输出导致的 charmap 编码报错。
    """
    os.environ["PYTHONIOENCODING"] = "utf-8"
    os.environ["PYTHONUTF8"] = "1"

    try:
        if hasattr(sys.stdout, "reconfigure"):
            sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        if hasattr(sys.stderr, "reconfigure"):
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass


if sys.platform == "win32":
    setup_console_encoding()


ROOT = Path(__file__).resolve().parent
ENTRY = ROOT / "main.py"
APP_NAME = "QuanMoDoc"
APP_DISPLAY_NAME = "泉墨工坊"
APP_DESCRIPTION = "泉墨工坊 - 本地桌面文档工具箱"
APP_COMPANY = "qunquanrui-coder"
APP_COPYRIGHT = "Copyright (c) 2026 qunquanrui-coder. All rights reserved."
APP_VERSION = os.environ.get("APP_VERSION", "2.6.1")

DIST_DIR = ROOT / "dist"
BUILD_DIR = ROOT / "build"
SPEC_DIR = ROOT / "build_spec"
VERSION_FILE = SPEC_DIR / "version_info.txt"

WEB_DIR = ROOT / "web"
ICON_FILE = ROOT / "quanmodoc_icon.ico"

RUNTIME_DIRS = [
    ROOT / "Ghostscript",
    ROOT / "runtime",
    ROOT / "poppler_bin",
]


def log(msg: str) -> None:
    try:
        print(msg, flush=True)
    except UnicodeEncodeError:
        safe_msg = msg.encode("utf-8", errors="replace").decode("utf-8", errors="replace")
        print(safe_msg, flush=True)


def remove_dir(path: Path) -> None:
    if path.exists():
        shutil.rmtree(path, ignore_errors=True)
        log(f"[CLEAN] Removed: {path}")


def ensure_exists(path: Path, desc: str) -> None:
    if not path.exists():
        raise FileNotFoundError(f"{desc} 不存在: {path}")


def normalize_version(version: str) -> tuple[int, int, int, int]:
    cleaned = version.strip().lstrip("vV")
    parts: list[int] = []
    for part in cleaned.split("."):
        m = re.match(r"^\d+", part.strip())
        if m:
            parts.append(int(m.group(0)))

    while len(parts) < 4:
        parts.append(0)

    return tuple(parts[:4])


def format_version_tuple(version_tuple: tuple[int, int, int, int]) -> str:
    major, minor, patch, build = version_tuple
    if build:
        return f"{major}.{minor}.{patch}.{build}"
    return f"{major}.{minor}.{patch}"


def create_version_file() -> Path:
    version_tuple = normalize_version(APP_VERSION)
    version_text = format_version_tuple(version_tuple)

    SPEC_DIR.mkdir(parents=True, exist_ok=True)
    VERSION_FILE.write_text(
        f"""# UTF-8
VSVersionInfo(
  ffi=FixedFileInfo(
    filevers={version_tuple},
    prodvers={version_tuple},
    mask=0x3f,
    flags=0x0,
    OS=0x40004,
    fileType=0x1,
    subtype=0x0,
    date=(0, 0)
  ),
  kids=[
    StringFileInfo([
      StringTable(
        '080404B0',
        [
          StringStruct('CompanyName', '{APP_COMPANY}'),
          StringStruct('FileDescription', '{APP_DESCRIPTION}'),
          StringStruct('FileVersion', '{version_text}'),
          StringStruct('InternalName', '{APP_NAME}'),
          StringStruct('LegalCopyright', '{APP_COPYRIGHT}'),
          StringStruct('OriginalFilename', '{APP_NAME}.exe'),
          StringStruct('ProductName', '{APP_DISPLAY_NAME}'),
          StringStruct('ProductVersion', '{version_text}')
        ]
      )
    ]),
    VarFileInfo([VarStruct('Translation', [2052, 1200])])
  ]
)
""",
        encoding="utf-8",
    )
    log(f"[OK] Windows version info: {VERSION_FILE} ({version_text})")
    return VERSION_FILE


def find_pywin32_system32() -> Optional[Path]:
    try:
        import pywin32_system32  # type: ignore

        file_attr = getattr(pywin32_system32, "__file__", None)
        if file_attr:
            candidate = Path(file_attr).resolve().parent
            if candidate.exists():
                return candidate
    except Exception:
        pass

    candidates: list[Path] = []

    try:
        for p in site.getsitepackages():
            candidates.append(Path(p))
    except Exception:
        pass

    try:
        user_site = site.getusersitepackages()
        if user_site:
            candidates.append(Path(user_site))
    except Exception:
        pass

    for base in candidates:
        candidate = base / "pywin32_system32"
        if candidate.exists():
            return candidate

    return None


def build_pyinstaller_command(dist_dir: Optional[Path] = None) -> list[str]:
    cmd: list[str] = [
        sys.executable,
        "-m",
        "PyInstaller",
        "--noconfirm",
        "--clean",
        "--onedir",
        "--windowed",
        "--name",
        APP_NAME,
        "--distpath",
        str(dist_dir or DIST_DIR),
        "--workpath",
        str(BUILD_DIR),
        "--specpath",
        str(SPEC_DIR),

        # pywebview & pythonnet (.NET Framework / WebView2)
        "--hidden-import=webview",
        "--hidden-import=webview.platforms.winforms",
        "--hidden-import=webview.platforms.edgechromium",
        "--hidden-import=webview.platforms.mshtml",
        "--hidden-import=clr",
        "--hidden-import=pythonnet",
        "--hidden-import=clr_loader",
        "--collect-submodules=webview",
        "--collect-data=webview",
        "--collect-all=pythonnet",
        "--collect-all=clr_loader",

        # 精简 pywebview 不需要的平台后端
        "--exclude-module=PyQt5",
        "--exclude-module=PyQt6",
        "--exclude-module=PySide2",
        "--exclude-module=PySide6",
        "--exclude-module=qtpy",
        "--exclude-module=gi",
        "--exclude-module=cefpython3",
        "--exclude-module=webview.platforms.qt",
        "--exclude-module=webview.platforms.gtk",
        "--exclude-module=webview.platforms.cef",
        "--exclude-module=webview.platforms.cocoa",

        # 旧浏览器壳 websocket 依赖已不再需要
        "--exclude-module=bottle_websocket",
        "--exclude-module=websocket",

        # Windows / COM
        "--hidden-import=pythoncom",
        "--hidden-import=pywintypes",
        "--hidden-import=win32timezone",
        "--hidden-import=win32api",
        "--hidden-import=win32con",
        "--hidden-import=win32gui",
        "--hidden-import=win32com.client",
        "--hidden-import=comtypes",

        # 文档 / 图像 / OCR
        "--hidden-import=fitz",
        "--hidden-import=pandas",
        "--hidden-import=openpyxl",
        "--hidden-import=pdfplumber",
        "--hidden-import=docx",
        "--hidden-import=lxml",
        "--hidden-import=lxml.etree",
        "--hidden-import=lxml._elementpath",
        "--collect-data=docx",
        "--hidden-import=PIL",
        "--hidden-import=pdf2docx",
        "--hidden-import=img2pdf",
        "--hidden-import=pypdf",
        "--hidden-import=rapidocr",
        "--hidden-import=rapidocr_onnxruntime",
        "--hidden-import=onnxruntime",
        "--hidden-import=yaml",
        "--hidden-import=omegaconf",
        "--hidden-import=cv2",
        "--hidden-import=numpy",
        "--hidden-import=ocrmypdf",
        "--hidden-import=pikepdf",
        "--hidden-import=pdfminer",
        "--hidden-import=pluggy",

        "--collect-submodules=pdf2docx",
        "--collect-submodules=pdfminer",
        "--collect-all=rapidocr",
        "--collect-all=rapidocr_onnxruntime",
        "--collect-all=onnxruntime",
        "--collect-all=shapely",
        "--collect-all=pyclipper",
        "--collect-all=pikepdf",
        "--collect-all=ocrmypdf",
        "--copy-metadata=ocrmypdf",
        "--copy-metadata=pikepdf",

        # 核心模块
        "--hidden-import=bridge",
        "--hidden-import=app_api",
        "--hidden-import=safe_output",
        "--hidden-import=com_office",
        "--hidden-import=core_blank_page",
        "--hidden-import=core_compress",
        "--hidden-import=core_diff",
        "--hidden-import=core_img2pdf",
        "--hidden-import=core_invoice",
        "--hidden-import=core_ocr",
        "--hidden-import=core_ocr_extract",
        "--hidden-import=core_pdf2img",
        "--hidden-import=core_pdf2word",
        "--hidden-import=core_pdf_cleaner",
        "--hidden-import=core_pdf_merge",
        "--hidden-import=core_pdf_replace",
        "--hidden-import=core_pdf_watermark",
        "--hidden-import=core_pipeline",
        "--hidden-import=core_split",
        "--hidden-import=core_tender_check",
        "--hidden-import=core_unlock",
        "--hidden-import=core_word2pdf",
        "--hidden-import=core_word_format",
        "--hidden-import=core_word_merge",
        "--hidden-import=core_word_split",
    ]

    pywin32_dll_dir = find_pywin32_system32()
    if pywin32_dll_dir:
        cmd.extend(["--add-binary", f"{pywin32_dll_dir};."])
        log(f"[OK] Added pywin32 DLLs: {pywin32_dll_dir}")
    else:
        log("[WARN] 未找到 pywin32_system32，若运行正常可忽略；否则请检查 pywin32 安装")

    if ICON_FILE.exists():
        cmd.extend(["--icon", str(ICON_FILE)])
        log(f"[OK] Added icon: {ICON_FILE}")

    if VERSION_FILE.exists():
        cmd.extend(["--version-file", str(VERSION_FILE)])
        log(f"[OK] Added Windows version info: {VERSION_FILE}")

    cmd.append(str(ENTRY))
    return cmd


def copy_dir(src: Path, dst: Path, label: str) -> None:
    ensure_exists(src, f"{label} 源目录")

    if dst.exists():
        shutil.rmtree(dst, ignore_errors=True)

    shutil.copytree(src, dst)
    log(f"[COPY] {label} -> {dst}")


def copy_runtime_dirs(app_dir: Path) -> None:
    for src in RUNTIME_DIRS:
        copy_dir(src, app_dir / src.name, src.name)


def copy_web_dir(app_dir: Path) -> None:
    copy_dir(WEB_DIR, app_dir / "web", "web")


def write_dotnet_runtime_config(app_dir: Path) -> Path:
    """
    写入 .NET Framework 运行配置文件，开启 loadFromRemoteSources，
    避免用户解压网络下载的 zip 后被 Windows Mark-of-the-Web 拦截 Python.Runtime.dll。
    """
    cfg_path = app_dir / f"{APP_NAME}.exe.config"
    cfg_path.write_text(
        '<?xml version="1.0" encoding="utf-8"?>\n'
        '<configuration>\n'
        '  <runtime>\n'
        '    <loadFromRemoteSources enabled="true" />\n'
        '  </runtime>\n'
        '</configuration>\n',
        encoding="utf-8",
    )
    log(f"[OK] Wrote .NET runtime config: {cfg_path}")
    return cfg_path


def verify_output(app_dir: Path) -> None:
    import xml.etree.ElementTree as ET

    exe_path = app_dir / f"{APP_NAME}.exe"
    ensure_exists(exe_path, "打包输出 EXE")
    cfg_path = app_dir / f"{APP_NAME}.exe.config"
    ensure_exists(cfg_path, ".NET 运行配置文件")
    ET.fromstring(cfg_path.read_text(encoding="utf-8"))

    for src in RUNTIME_DIRS:
        ensure_exists(app_dir / src.name, f"已复制运行时目录 {src.name}")

    ensure_exists(app_dir / "web", "web 前端资源")
    ensure_exists(app_dir / "web" / "index.html", "web/index.html")
    ensure_exists(app_dir / "Ghostscript" / "bin" / "gswin64c.exe", "Ghostscript 主程序")

    internal_dir = app_dir / "_internal"
    if internal_dir.is_dir():
        for label, pattern in (
            ("Python.Runtime.dll (pythonnet)", "Python.Runtime.dll"),
            ("ClrLoader.dll (clr_loader)", "ClrLoader.dll"),
            ("WebView2Loader.dll (pywebview)", "WebView2Loader.dll"),
            ("RapidOCR 配置文件 (config.yaml)", "rapidocr/config.yaml"),
            ("RapidOCR 模型清单 (default_models.yaml)", "rapidocr/default_models.yaml"),
            ("python-docx 模板 (default.docx)", "docx/templates/default.docx"),
            ("lxml 原生扩展 (etree)", "etree*.pyd"),
        ):
            found = list(internal_dir.rglob(pattern)) if "/" not in pattern else [internal_dir / pattern]
            if not any(p.is_file() for p in found):
                raise FileNotFoundError(f"打包产物缺少关键运行文件 {label}")
        rapid_onnx = list((internal_dir / "rapidocr" / "models").glob("*.onnx"))
        if len(rapid_onnx) < 2:
            raise FileNotFoundError(
                f"打包产物缺少 RapidOCR 离线 ONNX 模型（期望至少 det+rec 2 个，实际 {len(rapid_onnx)} 个）"
            )

    log(f"[VERIFY] EXE exists: {exe_path}")
    log("[VERIFY] .NET config, pythonnet/clr_loader/WebView2 & RapidOCR offline ONNX models verified")
    log("[VERIFY] Runtime folders verified")
    log("[VERIFY] Web assets verified")
    log(f"[SUCCESS] 打包完成，可测试 dist/{APP_NAME}/{APP_NAME}.exe")


def install_build(app_dir: Path) -> None:
    """Install a verified build while retaining any previous build."""
    destination = DIST_DIR / APP_NAME
    previous = None
    if destination.exists():
        previous = DIST_DIR / f"{APP_NAME}_previous"
        index = 2
        while previous.exists():
            previous = DIST_DIR / f"{APP_NAME}_previous_{index}"
            index += 1
        destination.rename(previous)
    try:
        app_dir.rename(destination)
    except Exception:
        if previous is not None:
            previous.rename(destination)
        raise
    if previous is not None:
        log(f"[PRESERVED] Previous build: {previous}")


def build() -> None:
    ensure_exists(ENTRY, "入口文件 main.py")
    ensure_exists(WEB_DIR, "web 目录")

    remove_dir(BUILD_DIR / APP_NAME)

    create_version_file()
    DIST_DIR.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".package-", dir=DIST_DIR, ignore_cleanup_errors=True) as staging:
        cmd = build_pyinstaller_command(Path(staging))

        log("\n[START] Running PyInstaller...\n")
        try:
            subprocess.run(cmd, cwd=ROOT, check=True)
        except subprocess.CalledProcessError as e:
            raise RuntimeError(f"PyInstaller 执行失败，退出码: {e.returncode}") from e

        app_dir = Path(staging) / APP_NAME
        ensure_exists(app_dir, "dist 输出目录")

        log("\n[SYNC] Copy runtime folders...\n")
        copy_runtime_dirs(app_dir)

        log("\n[SYNC] Copy web assets...\n")
        copy_web_dir(app_dir)

        log("\n[CONFIG] Write .NET runtime config...\n")
        write_dotnet_runtime_config(app_dir)

        log("\n[CHECK] Verify package...\n")
        verify_output(app_dir)
        install_build(app_dir)


if __name__ == "__main__":
    try:
        build()
    except Exception as e:
        log(f"\n[ERROR] {e}")
        sys.exit(1)
