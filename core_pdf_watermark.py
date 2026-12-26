# -*- coding: utf-8 -*-

import io
import math
import os
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

import fitz
from PIL import Image, ImageDraw, ImageFont, ImageOps

import bridge
from safe_output import publish_output

_WIN_FONTS_DIR = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
_FONT_CANDIDATES = (
    _WIN_FONTS_DIR / "msyh.ttc",
    _WIN_FONTS_DIR / "msyhbd.ttc",
    _WIN_FONTS_DIR / "simhei.ttf",
    _WIN_FONTS_DIR / "simsun.ttc",
    _WIN_FONTS_DIR / "arial.ttf",
)


def _load_cjk_font(px_size: int) -> ImageFont.FreeTypeFont:
    for path in _FONT_CANDIDATES:
        if path.is_file():
            try:
                return ImageFont.truetype(str(path), max(12, px_size))
            except Exception:
                continue
    return ImageFont.load_default()


def _compute_uniform_canvas(page_w: float, page_h: float) -> Tuple[int, int, float]:
    """按统一缩放比计算水印画布尺寸，避免大图或窄长页面发生宽高比拉伸变形。"""
    pw = max(1.0, float(page_w))
    ph = max(1.0, float(page_h))
    long_side = max(pw, ph)
    scale = min(2.0, 2400.0 / long_side)
    if long_side * scale < 200.0:
        scale = 200.0 / long_side
    canvas_w = max(16, int(round(pw * scale)))
    canvas_h = max(16, int(round(ph * scale)))
    return canvas_w, canvas_h, scale


def _parse_hex_color(color_str: str) -> Tuple[int, int, int]:
    raw = str(color_str or "#64748b").strip().lstrip("#")
    if len(raw) == 6:
        try:
            return int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16)
        except ValueError:
            pass
    return (100, 116, 139)


_VALID_STAMP_POSITIONS = {"center", "top_right", "bottom_right", "top_left", "bottom_left"}


def _compute_single_stamp_dest(canvas_w: int, canvas_h: int, rw: int, rh: int, position: str) -> Tuple[int, int]:
    pad_x = max(24, int(canvas_w * 0.045))
    pad_y = max(24, int(canvas_h * 0.045))
    if position == "top_right":
        return max(0, canvas_w - rw - pad_x), pad_y
    if position == "bottom_right":
        return max(0, canvas_w - rw - pad_x), max(0, canvas_h - rh - pad_y)
    if position == "top_left":
        return pad_x, pad_y
    if position == "bottom_left":
        return pad_x, max(0, canvas_h - rh - pad_y)
    return (canvas_w - rw) // 2, (canvas_h - rh) // 2


def _build_text_watermark_png(
    text: str,
    font_size: int,
    opacity: float,
    angle: float,
    color_hex: str,
    page_w: float,
    page_h: float,
    tiled: bool,
    stamp_position: str = "center",
) -> bytes:
    """
    通过 Pillow 渲染抗锯齿半透明文字水印 PNG（支持任意角度与中英文），
    兼容所有 PDF 阅读器且不会受 insert_text 仅支持 90° 整数倍限制。
    """
    canvas_w, canvas_h, eff_scale = _compute_uniform_canvas(page_w, page_h)

    font = _load_cjk_font(int(round(font_size * eff_scale)))
    r, g, b = _parse_hex_color(color_hex)
    alpha_val = max(8, min(255, int(round(opacity * 255))))

    # 先测量单条水印文字尺寸
    dummy = Image.new("RGBA", (10, 10), (0, 0, 0, 0))
    draw_d = ImageDraw.Draw(dummy)
    bbox = draw_d.textbbox((0, 0), text, font=font)
    tw = max(16, bbox[2] - bbox[0] + 16)
    th = max(16, bbox[3] - bbox[1] + 16)

    stamp = Image.new("RGBA", (tw, th), (0, 0, 0, 0))
    draw_s = ImageDraw.Draw(stamp)
    draw_s.text((8 - bbox[0], 8 - bbox[1]), text, font=font, fill=(r, g, b, alpha_val))

    rotated = stamp.rotate(angle, expand=True, resample=Image.Resampling.BICUBIC)
    rw, rh = rotated.size

    layer = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
    if tiled:
        step_x = max(rw + int(60 * eff_scale), int(canvas_w / 3))
        step_y = max(rh + int(60 * eff_scale), int(canvas_h / 4))
        row_idx = 0
        for y in range(-rh // 2, canvas_h + rh, step_y):
            x_offset = (step_x // 2) if (row_idx % 2 == 1) else 0
            for x in range(-rw // 2 + x_offset, canvas_w + rw, step_x):
                layer.alpha_composite(rotated, dest=(x, y))
            row_idx += 1
    else:
        cx, cy = _compute_single_stamp_dest(canvas_w, canvas_h, rw, rh, stamp_position)
        layer.alpha_composite(rotated, dest=(cx, cy))

    buf = io.BytesIO()
    layer.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _build_image_watermark_png(
    image_path: Path,
    opacity: float,
    angle: float,
    page_w: float,
    page_h: float,
    tiled: bool,
    stamp_position: str = "center",
) -> bytes:
    """将 PNG/JPG/WebP 印章/Logo 水印按指定透明度与角度铺设为透明叠加层。"""
    canvas_w, canvas_h, _ = _compute_uniform_canvas(page_w, page_h)

    with Image.open(image_path) as im:
        im = ImageOps.exif_transpose(im).convert("RGBA")
        target_max = int(min(canvas_w, canvas_h) * (0.28 if tiled else 0.45))
        if max(im.size) > 0:
            ratio = min(1.0, target_max / float(max(im.size)))
            if ratio < 1.0:
                im = im.resize(
                    (max(1, int(im.width * ratio)), max(1, int(im.height * ratio))),
                    Image.Resampling.LANCZOS,
                )
        # 调整透明度
        r_ch, g_ch, b_ch, a_ch = im.split()
        a_ch = a_ch.point(lambda v: int(round(v * opacity)))
        stamp = Image.merge("RGBA", (r_ch, g_ch, b_ch, a_ch))

    rotated = stamp.rotate(angle, expand=True, resample=Image.Resampling.BICUBIC)
    rw, rh = rotated.size

    layer = Image.new("RGBA", (canvas_w, canvas_h), (0, 0, 0, 0))
    if tiled:
        step_x = max(rw + 80, canvas_w // 3)
        step_y = max(rh + 80, canvas_h // 4)
        for r_idx, y in enumerate(range(-rh // 3, canvas_h + rh, step_y)):
            x_off = (step_x // 2) if (r_idx % 2 == 1) else 0
            for x in range(-rw // 3 + x_off, canvas_w + rw, step_x):
                layer.alpha_composite(rotated, dest=(x, y))
    else:
        cx, cy = _compute_single_stamp_dest(canvas_w, canvas_h, rw, rh, stamp_position)
        layer.alpha_composite(rotated, dest=(cx, cy))

    buf = io.BytesIO()
    layer.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _draw_page_number(
    page,
    page_num: int,
    total_display: int,
    fmt: str,
    position: str,
    font_size: float = 10.5,
) -> None:
    """在页面指定位置写入清晰矢量页码（兼容旋转页与偏移 CropBox）。"""
    rect = page.rect
    derot = page.derotation_matrix
    page_rot = int(getattr(page, "rotation", 0) or 0) % 360

    label = (fmt or "第 {n} 页 / 共 {total} 页").replace("{n}", str(page_num)).replace("{total}", str(total_display))
    try:
        est_w = float(fitz.get_text_length(label, fontname="china-ss", fontsize=font_size))
        if not math.isfinite(est_w) or est_w <= 0:
            raise ValueError("invalid length")
    except Exception:
        est_units = sum(0.55 if ord(ch) < 128 else 1.0 for ch in label)
        est_w = est_units * font_size

    margin_x = 34.0
    margin_y = 24.0
    if position == "bottom_left":
        vx, vy = rect.x0 + margin_x, rect.y1 - margin_y
    elif position == "bottom_right":
        vx, vy = max(rect.x0 + margin_x, rect.x1 - margin_x - est_w), rect.y1 - margin_y
    elif position == "top_center":
        vx, vy = rect.x0 + max(margin_x, (rect.width - est_w) / 2.0), rect.y0 + margin_y + font_size
    elif position == "top_right":
        vx, vy = max(rect.x0 + margin_x, rect.x1 - margin_x - est_w), rect.y0 + margin_y + font_size
    else:  # bottom_center
        vx, vy = rect.x0 + max(margin_x, (rect.width - est_w) / 2.0), rect.y1 - margin_y

    pt = fitz.Point(vx, vy) * derot
    page.insert_text(
        pt,
        label,
        fontname="china-ss",
        fontsize=font_size,
        color=(0.28, 0.33, 0.41),
        rotate=page_rot,
        overlay=True,
    )


def _collect_target_pdfs(target_path: Union[str, Sequence[str]]) -> Tuple[List[Path], bool, Path]:
    if isinstance(target_path, (list, tuple)):
        pdfs = [Path(str(p).strip()).resolve() for p in target_path if str(p or "").strip()]
        pdfs = [p for p in pdfs if p.is_file() and p.suffix.lower() == ".pdf"]
        if not pdfs:
            return [], False, Path.cwd()
        is_single = len(pdfs) == 1
        return pdfs, is_single, (pdfs[0].parent if is_single else pdfs[0].parent / "已加印")

    raw = str(target_path or "").strip()
    if not raw:
        return [], False, Path.cwd()
    p = Path(raw).resolve()
    if p.is_file():
        return ([p] if p.suffix.lower() == ".pdf" else []), True, p.parent
    if p.is_dir():
        pdfs = sorted(
            [
                f for f in p.iterdir()
                if f.is_file()
                and f.suffix.lower() == ".pdf"
                and not f.name.startswith("~$")
                and not f.stem.endswith("_已加印")
            ],
            key=lambda x: x.name.lower(),
        )
        return pdfs, False, p / "已加印"
    return [], False, Path.cwd()


@bridge.expose
def run_pdf_watermark(
    target_path: Union[str, Sequence[str]],
    mode: str = "text",
    text: str = "内部资料 严禁外传",
    image_path: str = "",
    opacity: Any = 0.18,
    font_size: Any = 30,
    angle: Any = 35,
    color_hex: str = "#64748b",
    tiled: bool = True,
    add_page_num: bool = False,
    page_num_pos: str = "bottom_center",
    page_num_fmt: str = "第 {n} 页 / 共 {total} 页",
    start_num: Any = 1,
    skip_first: bool = False,
    skip_pages: Any = 0,
    skip_watermark_on_skipped: bool = False,
    stamp_position: str = "center",
    page_num_font_size: Any = 10.5,
    underlay: bool = False,
) -> Dict[str, Any]:
    """为 PDF 添加文字/图片水印及自动页码装订，支持跳过前 N 页（封面/目录）、角标印章定位与底层水印。"""
    try:
        chosen_mode = str(mode or "text").strip().lower()
        if chosen_mode not in ("text", "image", "pagenum"):
            return {"status": "error", "msg": f"不支持的水印模式: {mode}"}

        chosen_stamp_pos = str(stamp_position or "center").strip().lower()
        if chosen_stamp_pos not in _VALID_STAMP_POSITIONS:
            chosen_stamp_pos = "center"

        do_page_num = bool(add_page_num) or chosen_mode == "pagenum"

        try:
            if isinstance(skip_pages, bool):
                raise ValueError("布尔值不可作为跳过页数")
            sp_f = 0.0 if (skip_pages is None or (isinstance(skip_pages, str) and not skip_pages.strip())) else float(skip_pages)
            if not math.isfinite(sp_f) or not sp_f.is_integer():
                raise ValueError("跳过页数非整数")
            skip_n = int(sp_f)
        except (TypeError, ValueError, OverflowError):
            return {"status": "error", "msg": "跳过前 N 页必须为有效非负整数"}
        if not (0 <= skip_n <= 500):
            return {"status": "error", "msg": "跳过前 N 页必须在 0 ~ 500 之间"}
        effective_skip = max(skip_n, 1 if skip_first else 0)

        op, fs, ang, s_num, pn_fs = 0.18, 30, 35.0, 1, 10.5
        if chosen_mode != "pagenum":
            try:
                if isinstance(opacity, bool) or isinstance(angle, bool) or (chosen_mode == "text" and isinstance(font_size, bool)):
                    raise ValueError("布尔值不可作为数值参数")
                op = float(opacity)
                ang = float(angle)
                if chosen_mode == "text":
                    fs_f = float(font_size)
                    if not math.isfinite(fs_f):
                        raise ValueError("字号非有限数")
                    fs = int(fs_f)
            except (TypeError, ValueError, OverflowError):
                return {"status": "error", "msg": "透明度、字号或旋转角度格式无效"}
            if not (math.isfinite(op) and 0.03 <= op <= 1.0):
                return {"status": "error", "msg": "透明度必须在 0.03 ~ 1.0 之间"}
            if chosen_mode == "text" and not (8 <= fs <= 140):
                return {"status": "error", "msg": "水印字号必须在 8 ~ 140 之间"}
            if not (math.isfinite(ang) and -180.0 <= ang <= 180.0):
                return {"status": "error", "msg": "旋转角度必须在 -180 ~ 180 度之间"}

        if do_page_num:
            try:
                if isinstance(start_num, bool) or isinstance(page_num_font_size, bool):
                    raise ValueError("布尔值不可作为页码参数")
                s_num_f = float(start_num)
                if not math.isfinite(s_num_f) or not s_num_f.is_integer():
                    raise ValueError("起始页码非整数")
                s_num = int(s_num_f)
                pn_fs = float(page_num_font_size if page_num_font_size not in (None, "") else 10.5)
                if not math.isfinite(pn_fs):
                    raise ValueError("页码字号非有限数")
            except (TypeError, ValueError, OverflowError):
                return {"status": "error", "msg": "起始页码或页码字号格式无效"}
            if s_num < 1:
                return {"status": "error", "msg": "起始页码必须大于等于 1"}
            if not (6.0 <= pn_fs <= 36.0):
                return {"status": "error", "msg": "页码字号必须在 6 ~ 36 磅之间"}

        wm_text = str(text or "").strip()
        wm_img: Optional[Path] = None
        if chosen_mode == "text" and not wm_text and not add_page_num:
            return {"status": "error", "msg": "请输入水印文字内容"}
        if chosen_mode == "image":
            raw_img = str(image_path or "").strip()
            if not raw_img:
                return {"status": "error", "msg": "请选择作为水印的图片文件"}
            wm_img = Path(raw_img).resolve()
            if not wm_img.is_file():
                return {"status": "error", "msg": "水印图片文件不存在"}

        pdfs, is_single, output_dir = _collect_target_pdfs(target_path)
        if not pdfs:
            return {"status": "error", "msg": "未找到可处理的 PDF 文件"}

        if not is_single:
            output_dir.mkdir(parents=True, exist_ok=True)

        bridge.update_terminal(f"[*] 启动 PDF 水印/页码引擎，共 {len(pdfs)} 个文件...")
        succeeded = 0
        failed: List[str] = []
        last_output: Optional[Path] = None

        for idx, pdf_path in enumerate(pdfs, 1):
            if bridge.is_cancelled():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已完成 {succeeded}/{len(pdfs)} 个）",
                    "data": {"output_path": str(output_dir)},
                }

            bridge.update_progress(idx - 1, len(pdfs), f"处理水印/页码 ({idx}/{len(pdfs)}): {pdf_path.name}")
            bridge.update_terminal(f"[*] 正在处理 ({idx}/{len(pdfs)}): {pdf_path.name}")

            desired_out = (
                pdf_path.with_name(f"{pdf_path.stem}_已加印.pdf")
                if is_single
                else (output_dir / pdf_path.name)
            )
            try:
                with fitz.open(str(pdf_path)) as doc:
                    if getattr(doc, "needs_pass", False):
                        raise ValueError("PDF 受打开密码保护，请先解密")
                    total_pages = len(doc)
                    if total_pages == 0:
                        raise ValueError("PDF 不包含任何页面")

                    # 按页面尺寸缓存水印 PNG，同一文档常见 A4 页面只生成一次
                    wm_cache: Dict[Tuple[int, int], bytes] = {}
                    actual_skip = min(effective_skip, total_pages)
                    if effective_skip >= total_pages:
                        bridge.update_terminal(
                            f"  ├─ ⚠️ 跳过前 {effective_skip} 页已覆盖全部 {total_pages} 页"
                        )
                    numbered_total = max(1, total_pages - actual_skip)
                    wm_overlay = not bool(underlay)
                    watermarked_pages = 0
                    numbered_pages = 0
                    underlay_scan_warned = False

                    for p_idx in range(total_pages):
                        if bridge.is_cancelled():
                            return {
                                "status": "cancelled",
                                "msg": f"任务已中止（已完成 {succeeded}/{len(pdfs)} 个）",
                                "data": {"output_path": str(output_dir)},
                            }
                        page = doc[p_idx]
                        is_skipped_page = p_idx < actual_skip
                        if is_skipped_page and skip_watermark_on_skipped:
                            continue

                        try:
                            page.wrap_contents()
                        except Exception:
                            pass
                        rect = page.rect
                        page_rot = int(getattr(page, "rotation", 0) or 0) % 360
                        # 通过 PDF 空间 CropBox 经 transformation_matrix 映射，精准适配旋转页 + 非零 CropBox/MediaBox
                        cb, mb = page.cropbox, page.mediabox
                        pdf_cb = fitz.Rect(cb.x0, mb.y1 - cb.y1, cb.x1, mb.y1 - cb.y0)
                        draw_rect = (pdf_cb * page.transformation_matrix).normalize()
                        size_key = (int(round(rect.width)), int(round(rect.height)))

                        if not (is_skipped_page and skip_watermark_on_skipped):
                            applied_wm = False
                            if chosen_mode == "text" and wm_text:
                                png_bytes = wm_cache.get(size_key)
                                if png_bytes is None:
                                    if chosen_stamp_pos == "center":
                                        png_bytes = _build_text_watermark_png(
                                            wm_text, fs, op, ang, color_hex, rect.width, rect.height, bool(tiled)
                                        )
                                    else:
                                        png_bytes = _build_text_watermark_png(
                                            wm_text, fs, op, ang, color_hex, rect.width, rect.height, bool(tiled), stamp_position=chosen_stamp_pos
                                        )
                                    wm_cache[size_key] = png_bytes
                                page.insert_image(
                                    draw_rect, stream=png_bytes, overlay=wm_overlay, keep_proportion=False, rotate=page_rot
                                )
                                applied_wm = True
                            elif chosen_mode == "image" and wm_img is not None:
                                png_bytes = wm_cache.get(size_key)
                                if png_bytes is None:
                                    if chosen_stamp_pos == "center":
                                        png_bytes = _build_image_watermark_png(
                                            wm_img, op, ang, rect.width, rect.height, bool(tiled)
                                        )
                                    else:
                                        png_bytes = _build_image_watermark_png(
                                            wm_img, op, ang, rect.width, rect.height, bool(tiled), stamp_position=chosen_stamp_pos
                                        )
                                    wm_cache[size_key] = png_bytes
                                page.insert_image(
                                    draw_rect, stream=png_bytes, overlay=wm_overlay, keep_proportion=False, rotate=page_rot
                                )
                                applied_wm = True

                            if applied_wm:
                                watermarked_pages += 1
                                if underlay and not underlay_scan_warned:
                                    try:
                                        page_area = max(float(rect.width) * float(rect.height), 1.0)
                                        for img_info in page.get_images(full=True):
                                            img_rects = page.get_image_rects(img_info[0])
                                            if any((abs(r.width * r.height) / page_area) >= 0.85 for r in img_rects):
                                                underlay_scan_warned = True
                                                bridge.update_terminal(
                                                    "  ├─ ⚠️ 检测到扫描件/全页大图：已开启「置于内容底层」，底层水印可能被页面不透明图像遮挡，建议取消底层模式"
                                                )
                                                break
                                    except Exception:
                                        pass

                        if do_page_num:
                            if is_skipped_page:
                                continue
                            logical_idx = p_idx - actual_skip
                            display_no = s_num + logical_idx
                            display_total = s_num + numbered_total - 1
                            _draw_page_number(page, display_no, display_total, page_num_fmt, page_num_pos, font_size=pn_fs)
                            numbered_pages += 1

                    if watermarked_pages == 0 and numbered_pages == 0:
                        raise ValueError(
                            f"跳过前 {effective_skip} 页已覆盖全部 {total_pages} 页，未产生任何水印或页码变更"
                        )

                    with tempfile.TemporaryDirectory(prefix=".pdfwm_", dir=str(desired_out.parent), ignore_cleanup_errors=True) as tmp_dir:
                        tmp_out = Path(tmp_dir) / desired_out.name
                        try:
                            doc.save(str(tmp_out), garbage=3, deflate=True)
                        except Exception:
                            doc.save(str(tmp_out))
                        final_out = publish_output(tmp_out, desired_out)

                succeeded += 1
                last_output = final_out
                bridge.update_terminal(f"  └─ ✅ 已保存: {final_out.name}")
            except Exception as file_err:
                failed.append(f"{pdf_path.name}: {file_err}")
                bridge.update_terminal(f"  └─ [x] 失败: {pdf_path.name} - {file_err}")
                if is_single:
                    return {"status": "error", "msg": str(file_err)}
            bridge.update_progress(idx, len(pdfs), f"已完成 {idx}/{len(pdfs)}")

        if succeeded == 0:
            return {"status": "error", "msg": failed[0] if failed else "处理失败"}

        output_ref = str(last_output if (is_single and last_output) else output_dir)
        if failed:
            return {
                "status": "partial",
                "msg": f"部分完成：成功 {succeeded}/{len(pdfs)} 个，失败 {len(failed)} 个",
                "data": {"output_path": output_ref},
            }
        return {
            "status": "success",
            "msg": f"共处理 {succeeded} 个 PDF 文件",
            "data": {"output_path": output_ref},
        }
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
