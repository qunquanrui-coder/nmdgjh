# -*- coding: utf-8 -*-

import re
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Sequence, Tuple, Union

import cv2
import fitz
import numpy as np
from docx import Document
from PIL import Image, ImageOps, ImageSequence

import bridge
import core_ocr
from safe_output import publish_output

_SUPPORTED_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}
_SUPPORTED_ALL_EXTS = _SUPPORTED_IMAGE_EXTS | {".pdf"}
_XML_ILLEGAL_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")


def _sanitize_xml_text(text: str) -> str:
    return _XML_ILLEGAL_RE.sub("", str(text or ""))


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _sort_ocr_lines_reading_order(items: List[Any]) -> List[str]:
    """按自然阅读顺序（同行合并、自上而下、自左向右）整理 RapidOCR 输出文本。"""
    entries: List[Tuple[float, float, float, str]] = []
    for item in items:
        if not item or len(item) < 3:
            continue
        box, raw_txt, conf = item[0], item[1], item[2]
        txt = str(raw_txt or "").strip()
        try:
            score = float(conf)
        except Exception:
            score = 0.0
        if not txt or not (score >= 0.35) or not box or len(box) < 4:
            continue
        xs = [float(pt[0]) for pt in box]
        ys = [float(pt[1]) for pt in box]
        y_center = (min(ys) + max(ys)) / 2.0
        h = max(8.0, max(ys) - min(ys))
        entries.append((y_center, min(xs), h, txt))

    if not entries:
        return []

    entries.sort(key=lambda e: (e[0], e[1]))
    grouped: List[List[Tuple[float, float, float, str]]] = []
    for entry in entries:
        if not grouped:
            grouped.append([entry])
            continue
        last_line = grouped[-1]
        # 锚定首元素与当前行中位 y，避免漂移连锁合并错位双栏
        anchor_y = last_line[0][0]
        ref_h = sum(x[2] for x in last_line) / len(last_line)
        if abs(entry[0] - anchor_y) <= max(4.0, ref_h * 0.50):
            last_line.append(entry)
        else:
            grouped.append([entry])

    lines: List[str] = []
    for row in grouped:
        row.sort(key=lambda x: x[1])
        lines.append("  ".join(x[3] for x in row))
    return lines


def _pil_frame_to_bgr(im: Image.Image):
    """EXIF 方向校正 + 透明补白 + 超大长边限幅防 OOM，输出 BGR 数组。"""
    im = ImageOps.exif_transpose(im)
    max_edge = getattr(core_ocr, "_RAPIDOCR_MAX_LONG_EDGE", 4200)
    if max(im.size) > max_edge:
        scale = float(max_edge) / float(max(im.size))
        im = im.resize(
            (max(1, int(round(im.width * scale))), max(1, int(round(im.height * scale)))),
            Image.Resampling.LANCZOS,
        )
    if im.mode in ("RGBA", "LA", "PA") or (im.mode == "P" and "transparency" in im.info):
        rgba = im.convert("RGBA")
        bg = Image.new("RGB", rgba.size, (255, 255, 255))
        bg.paste(rgba, mask=rgba.split()[-1])
        rgb = bg
    else:
        rgb = im.convert("RGB")
    arr = np.array(rgb)
    return cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)


def _load_image_frames_bgr(img_path: Path) -> List[Any]:
    """兼容中文路径、EXIF 方向与多页 TIFF 的图像帧读取。"""
    frames: List[Any] = []
    with Image.open(img_path) as im:
        n_frames = getattr(im, "n_frames", 1)
        if n_frames > 1 and img_path.suffix.lower() in (".tif", ".tiff"):
            for frame in ImageSequence.Iterator(im):
                frames.append(_pil_frame_to_bgr(frame.copy()))
        else:
            frames.append(_pil_frame_to_bgr(im))
    return frames


def _load_image_bgr(img_path: Path):
    """兼容单图调用方，返回首帧 BGR 数组。"""
    frames = _load_image_frames_bgr(img_path)
    return frames[0]


def _collect_extract_targets(target_paths: Union[str, Sequence[str]]) -> Tuple[List[Path], Path]:
    raw_list: List[str] = []
    if isinstance(target_paths, str):
        for line in target_paths.replace("\r\n", "\n").split("\n"):
            if line.strip():
                raw_list.append(line.strip())
    elif isinstance(target_paths, (list, tuple)):
        for item in target_paths:
            if str(item or "").strip():
                raw_list.append(str(item).strip())

    files: List[Path] = []
    seen = set()
    base_dir = Path.cwd()
    for raw in raw_list:
        p = Path(raw).resolve()
        if not p.exists():
            continue
        if p.is_file() and p.suffix.lower() in _SUPPORTED_ALL_EXTS:
            key = str(p).lower()
            if key not in seen:
                seen.add(key)
                files.append(p)
                if len(files) == 1:
                    base_dir = p.parent
        elif p.is_dir():
            base_dir = p
            for f in sorted(p.iterdir(), key=lambda x: _natural_key(x.name)):
                if f.is_file() and f.suffix.lower() in _SUPPORTED_ALL_EXTS and not f.name.startswith("~$"):
                    key = str(f.resolve()).lower()
                    if key not in seen:
                        seen.add(key)
                        files.append(f.resolve())
    return files, base_dir


@bridge.expose
def run_ocr_extract(
    target_paths: Union[str, Sequence[str]],
    output_format: str = "txt",
    enhance_mode: str = "auto",
    dpi: Any = 220,
    auto_deskew: bool = False,
    detect_inverted: bool = False,
) -> Dict[str, Any]:
    """批量识别图片或扫描版 PDF 中的文字，导出为 TXT / Markdown / Word，并返回预览文本。"""
    try:
        fmt = str(output_format or "txt").strip().lower()
        if fmt not in ("txt", "md", "docx"):
            return {"status": "error", "msg": f"不支持的导出格式: {output_format}"}

        enh = str(enhance_mode or "auto").strip().lower()
        if enh not in ("auto", "blur", "fast"):
            return {"status": "error", "msg": f"不支持的图像增强模式: {enhance_mode}"}

        try:
            resolved_dpi = core_ocr._parse_dpi(dpi)
        except ValueError as ve:
            return {"status": "error", "msg": str(ve)}

        files, base_dir = _collect_extract_targets(target_paths)
        if not files:
            return {"status": "error", "msg": "未找到可识别的图片或 PDF 文件"}

        engine = core_ocr.get_shared_rapidocr_engine(use_cls=bool(detect_inverted))
        if engine is None:
            return {"status": "error", "msg": "RapidOCR AI 引擎不可用，请检查依赖安装"}

        backend_name = getattr(engine, "backend_label", "RapidOCR AI")
        bridge.update_terminal(f"▶ 启动 {backend_name} 文字提取，共 {len(files)} 个文件...")

        sections: List[Tuple[str, List[str]]] = []
        failed: List[str] = []

        for idx, file_path in enumerate(files, 1):
            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": f"提取任务已中止（已处理 {idx - 1}/{len(files)} 个）"}
            bridge.update_progress(idx - 1, len(files), f"文字提取 ({idx}/{len(files)}): {file_path.name}")
            bridge.update_terminal(f"[*] 正在识别 ({idx}/{len(files)}): {file_path.name}")

            try:
                if file_path.suffix.lower() == ".pdf":
                    with fitz.open(str(file_path)) as doc:
                        if getattr(doc, "needs_pass", False):
                            raise ValueError("PDF 受打开密码保护，请先解密")
                        for p_i in range(len(doc)):
                            if bridge.is_cancelled():
                                return {"status": "cancelled", "msg": "提取任务已由用户中止"}
                            if len(files) == 1:
                                bridge.update_progress(p_i, max(1, len(doc)), f"识别 {file_path.name}: 第 {p_i + 1}/{len(doc)} 页")
                            else:
                                bridge.update_progress(
                                    idx - 1 + (p_i / max(1, len(doc))),
                                    len(files),
                                    f"文字提取 ({idx}/{len(files)}) {file_path.name} 第 {p_i + 1}/{len(doc)} 页",
                                )
                            bgr = core_ocr._render_pdf_page_bgr(doc[p_i], resolved_dpi)
                            items, _, used_enh = core_ocr._recognize_page_with_enhancement(
                                engine, bgr, enhance_mode=enh, auto_deskew=bool(auto_deskew)
                            )
                            lines = _sort_ocr_lines_reading_order(items)
                            sections.append((f"{file_path.name} · 第 {p_i + 1} 页", lines))
                            enh_tag = " [模糊增强]" if used_enh else ""
                            bridge.update_terminal(f"  ├─ 第 {p_i + 1}/{len(doc)} 页提取 {len(lines)} 行{enh_tag}")
                else:
                    frames = _load_image_frames_bgr(file_path)
                    for f_i, bgr in enumerate(frames):
                        if bridge.is_cancelled():
                            return {"status": "cancelled", "msg": "提取任务已由用户中止"}
                        items, _, used_enh = core_ocr._recognize_page_with_enhancement(
                            engine, bgr, enhance_mode=enh, auto_deskew=bool(auto_deskew)
                        )
                        lines = _sort_ocr_lines_reading_order(items)
                        sec_title = f"{file_path.name} · 第 {f_i + 1} 页" if len(frames) > 1 else file_path.name
                        sections.append((sec_title, lines))
                        enh_tag = " [模糊增强]" if used_enh else ""
                        bridge.update_terminal(f"  └─ {sec_title} 提取 {len(lines)} 行{enh_tag}")
            except Exception as file_err:
                failed.append(f"{file_path.name}: {file_err}")
                bridge.update_terminal(f"  └─ [x] 失败: {file_path.name} - {file_err}")
                if len(files) == 1:
                    return {"status": "error", "msg": str(file_err)}

            bridge.update_progress(idx, len(files), f"已识别 {idx}/{len(files)}")

        if not sections:
            return {"status": "error", "msg": failed[0] if failed else "未能提取任何文本"}

        folder_label = base_dir.name or "批量文档"
        stem = files[0].stem if len(files) == 1 else f"{folder_label}_批量"
        ext_map = {"txt": ".txt", "md": ".md", "docx": ".docx"}
        desired_out = base_dir / f"{stem}_OCR提取{ext_map[fmt]}"

        plain_blocks: List[str] = []
        md_blocks: List[str] = []
        for title, lines in sections:
            body = "\n".join(lines) if lines else "（未检测到文字）"
            plain_blocks.append(f"=== {title} ===\n{body}")
            md_blocks.append(f"## {title}\n\n{body}")

        plain_text = "\n\n".join(plain_blocks)
        md_text = "\n\n".join(md_blocks)

        with tempfile.TemporaryDirectory(prefix=".ocrextract_", dir=str(base_dir), ignore_cleanup_errors=True) as tmp_dir:
            tmp_out = Path(tmp_dir) / desired_out.name
            if fmt == "txt":
                tmp_out.write_text(plain_text, encoding="utf-8")
            elif fmt == "md":
                tmp_out.write_text(md_text, encoding="utf-8")
            else:
                doc = Document()
                for title, lines in sections:
                    doc.add_heading(_sanitize_xml_text(title), level=2)
                    if lines:
                        for ln in lines:
                            doc.add_paragraph(_sanitize_xml_text(ln))
                    else:
                        doc.add_paragraph("（未检测到文字）")
                doc.save(str(tmp_out))
            final_out = publish_output(tmp_out, desired_out)

        total_lines = sum(len(lines) for _, lines in sections)
        preview = (md_text if fmt == "md" else plain_text)[:15000]
        status = "partial" if failed else "success"
        msg = f"提取完成（{backend_name}）：共 {total_lines} 行，已保存至 {final_out.name}"
        if failed:
            msg += f"（另有 {len(failed)} 个文件失败）"

        bridge.update_terminal(f"[√] {msg}")
        return {
            "status": status,
            "msg": msg,
            "data": {
                "output_path": str(final_out),
                "preview_text": preview,
                "total_lines": total_lines,
            },
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
