# -*- coding: utf-8 -*-

import re
import shutil
import tempfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple, Union

import bridge
from safe_output import new_output_directory, publish_output

SUPPORTED_PIPELINE_STEPS = {
    "unlock": "PDF 权限解密",
    "word2pdf": "Office 转 PDF",
    "pdf2img": "PDF 转图片",
    "img2pdf": "图片合成 PDF",
    "pdfclean": "扫描件去黑边",
    "rmblank": "空白页智能清理",
    "pdfmerge": "PDF 合并整理",
    "watermark": "PDF 水印 / 页码",
    "ocr": "PDF OCR 增强",
    "compress": "文档极限瘦身",
}

_IMAGE_EXTS = {".jpg", ".jpeg", ".png", ".bmp", ".webp", ".tif", ".tiff"}

_STEP_SUPPORTED_EXTS = {
    "unlock": {".pdf"},
    "word2pdf": {".doc", ".docx", ".xls", ".xlsx"},
    "pdf2img": {".pdf"},
    "img2pdf": _IMAGE_EXTS,
    "pdfclean": {".pdf"},
    "rmblank": {".pdf", ".doc", ".docx"},
    "pdfmerge": {".pdf"},
    "watermark": {".pdf"},
    "ocr": {".pdf"},
    "compress": {".pdf", ".docx", ".doc"},
}


def _natural_key(name: str):
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", name)]


def _collect_pipeline_inputs(
    target_paths: Union[str, Sequence[str]],
    exclude_merge_stem: str = "",
) -> Tuple[List[Path], Path]:
    raw_items: List[str] = []
    if isinstance(target_paths, str):
        for ln in target_paths.replace("\r\n", "\n").split("\n"):
            if ln.strip():
                raw_items.append(ln.strip())
    elif isinstance(target_paths, (list, tuple)):
        for it in target_paths:
            if str(it or "").strip():
                raw_items.append(str(it).strip())

    merge_excl_pat = (
        re.compile(rf"^{re.escape(exclude_merge_stem)}(?: \(\d+\))?\.pdf$", re.IGNORECASE)
        if exclude_merge_stem
        else None
    )

    files: List[Path] = []
    seen = set()
    out_parent: Optional[Path] = None
    fallback_dir: Optional[Path] = None
    allowed = {".pdf", ".doc", ".docx", ".xls", ".xlsx"} | _IMAGE_EXTS
    blankbak_pat = re.compile(r"\.blankbak(?:_\d+)?(?: \(\d+\))?$", re.IGNORECASE)

    for raw in raw_items:
        p = Path(raw).resolve()
        if not p.exists():
            continue
        if p.is_file() and p.suffix.lower() in allowed:
            key = str(p).lower()
            if key not in seen:
                seen.add(key)
                files.append(p)
                if out_parent is None:
                    out_parent = p.parent
        elif p.is_dir():
            if fallback_dir is None:
                fallback_dir = p
            added_from_dir = False
            for f in sorted(p.iterdir(), key=lambda x: _natural_key(x.name)):
                if (
                    f.is_file()
                    and f.suffix.lower() in allowed
                    and not f.name.startswith("~$")
                    and "_流水线产出" not in f.stem
                    and not blankbak_pat.search(f.stem)
                    and not (merge_excl_pat and merge_excl_pat.fullmatch(f.name))
                ):
                    key = str(f.resolve()).lower()
                    if key not in seen:
                        seen.add(key)
                        files.append(f.resolve())
                        added_from_dir = True
            if added_from_dir and out_parent is None:
                out_parent = p
    return files, (out_parent or fallback_dir or Path.cwd())


def _extract_output_path(res: Dict[str, Any]) -> str:
    data = res.get("data")
    if isinstance(data, str):
        return data.strip()
    if isinstance(data, dict):
        return str(data.get("output_path") or data.get("output_dir") or "").strip()
    return ""


def _opt_or_default(opts: Dict[str, Any], key: str, default: Any) -> Any:
    val = opts.get(key)
    if val is None or (isinstance(val, str) and not val.strip()):
        return default
    return val


def _opt_bool(opts: Dict[str, Any], key: str, default: bool) -> bool:
    if key not in opts:
        return default
    val = opts.get(key)
    if val is None:
        return default
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    s = str(val).strip().lower()
    if not s:
        return default
    if s in ("0", "false", "no", "off", "n"):
        return False
    if s in ("1", "true", "yes", "on", "y"):
        return True
    return default


def _validate_step_sequence(step_list: Sequence[str], inputs: Sequence[Path]) -> str:
    """在执行重型步骤前预检明显断链的步骤组合（如 pdf2img 后直接接 PDF 步骤却漏选 img2pdf）。"""
    pdf_downstream = {"unlock", "pdfclean", "rmblank", "pdfmerge", "watermark", "ocr", "compress"}
    has_pdf_input = any(p.suffix.lower() == ".pdf" for p in inputs)
    has_office_input = any(p.suffix.lower() in {".doc", ".docx", ".xls", ".xlsx"} for p in inputs)

    has_pdf_in_flow = has_pdf_input
    has_img_dir_in_flow = False
    for step_id in step_list:
        if step_id == "word2pdf":
            if has_office_input:
                has_pdf_in_flow = True
        elif step_id == "pdf2img":
            if has_pdf_in_flow:
                has_img_dir_in_flow = True
                has_pdf_in_flow = False
        elif step_id == "img2pdf":
            has_img_dir_in_flow = False
            has_pdf_in_flow = True
        elif step_id in pdf_downstream and has_img_dir_in_flow:
            step_label = SUPPORTED_PIPELINE_STEPS.get(step_id, step_id)
            return (
                f"步骤组合冲突：在「PDF 转图片」之后启用了「{step_label}」，"
                f"但未勾选「图片合成 PDF」将图片重新合回 PDF"
            )
    return ""


def _run_step_on_file(step_id: str, file_path: Path, opts: Dict[str, Any]) -> Tuple[Path, bool]:
    """在隔离工作目录内对单个文件执行指定步骤，返回 (新文件/目录路径, 是否实际执行)。"""
    if file_path.is_dir():
        bridge.update_terminal(
            f"  ├─ 跳过不适用「{SUPPORTED_PIPELINE_STEPS.get(step_id, step_id)}」的目录项: {file_path.name}"
        )
        return file_path, False

    ext = file_path.suffix.lower()
    allowed_exts = _STEP_SUPPORTED_EXTS.get(step_id, set())
    if allowed_exts and ext not in allowed_exts:
        bridge.update_terminal(
            f"  ├─ 跳过不适用「{SUPPORTED_PIPELINE_STEPS.get(step_id, step_id)}」的文件: {file_path.name}"
        )
        return file_path, False

    if step_id == "unlock":
        import core_unlock
        res = core_unlock.run_unlock(
            str(file_path),
            str(opts.get("unlock_pwd") or ""),
            True,
            True,
            0,
            True,
        )
    elif step_id == "word2pdf":
        import core_word2pdf
        res = core_word2pdf.run_word2pdf(str(file_path), False, True, True, "标题", False)
    elif step_id == "pdf2img":
        import core_pdf2img
        res = core_pdf2img.run_pdf2img(
            str(file_path),
            _opt_or_default(opts, "p2i_edge", 2048),
            _opt_or_default(opts, "p2i_quality", 90),
        )
    elif step_id == "pdfclean":
        import core_pdf_cleaner
        res = core_pdf_cleaner.run_pdf_cleaner(str(file_path))
    elif step_id == "rmblank":
        import core_blank_page
        res = core_blank_page.run_rm_blank(str(file_path))
    elif step_id == "watermark":
        import core_pdf_watermark
        res = core_pdf_watermark.run_pdf_watermark(
            str(file_path),
            mode=str(_opt_or_default(opts, "wm_mode", "pagenum")),
            text=str(_opt_or_default(opts, "wm_text", "内部资料")),
            image_path=str(opts.get("wm_image_path") or ""),
            opacity=_opt_or_default(opts, "wm_opacity", 0.16),
            font_size=_opt_or_default(opts, "wm_font_size", 30),
            angle=_opt_or_default(opts, "wm_angle", 35),
            color_hex=str(_opt_or_default(opts, "wm_color", "#64748b")),
            tiled=_opt_bool(opts, "wm_tiled", True),
            add_page_num=_opt_bool(opts, "wm_add_page_num", True),
            page_num_pos=str(_opt_or_default(opts, "wm_page_num_pos", "bottom_center")),
            page_num_fmt=str(_opt_or_default(opts, "wm_page_num_fmt", "第 {n} 页 / 共 {total} 页")),
            start_num=_opt_or_default(opts, "wm_start_num", 1),
            skip_first=_opt_bool(opts, "wm_skip_first", False),
        )
    elif step_id == "ocr":
        import core_ocr
        res = core_ocr.run_ocr(
            str(file_path),
            engine=str(_opt_or_default(opts, "ocr_engine", "rapidocr")),
            enhance_mode=str(_opt_or_default(opts, "ocr_enhance", "auto")),
            dpi=_opt_or_default(opts, "ocr_dpi", 220),
            skip_existing_text=_opt_bool(opts, "ocr_skip_text", False),
            auto_deskew=_opt_bool(opts, "ocr_deskew", False),
            detect_inverted=_opt_bool(opts, "ocr_invert", False),
            parallel=_opt_bool(opts, "ocr_parallel", True),
        )
    elif step_id == "compress":
        import core_compress
        res = core_compress.run_compress(
            str(file_path),
            _opt_or_default(opts, "comp_size", 20),
            str(_opt_or_default(opts, "comp_unit", "MB")),
            _opt_bool(opts, "comp_smart", True),
        )
    else:
        raise ValueError(f"不支持的流水线步骤: {step_id}")

    status = res.get("status")
    if status == "cancelled":
        raise InterruptedError(res.get("msg") or "任务已由用户中止")
    if status not in ("success", "partial"):
        raise RuntimeError(res.get("msg") or f"步骤 {step_id} 执行失败")

    out_str = _extract_output_path(res)
    if out_str:
        out_p = Path(out_str)
        if out_p.is_file() or (step_id == "pdf2img" and out_p.is_dir()):
            return out_p, True
    # 某些工具如“原文件已不大于目标大小，无需压缩”或“空白页无需清理”直接沿用当前工作副本
    return file_path, True


def _publish_pipeline_item(
    final_wk: Path,
    target_parent: Path,
    orig_ref: Path,
    exact_name: bool,
    single_mode: bool,
) -> Path:
    if final_wk.is_dir():
        dir_name = f"{orig_ref.stem}_流水线图片" if single_mode else f"{orig_ref.stem}_images"
        dest_dir = new_output_directory(target_parent / dir_name)
        for child in sorted(final_wk.iterdir(), key=lambda x: _natural_key(x.name)):
            if child.is_file():
                shutil.copy2(child, dest_dir / child.name)
        return dest_dir

    if exact_name:
        desired = target_parent / orig_ref.name
    elif single_mode:
        desired = target_parent / f"{orig_ref.stem}_流水线产出{final_wk.suffix}"
    else:
        desired = target_parent / f"{orig_ref.stem}{final_wk.suffix}"
    return publish_output(final_wk, desired)


@bridge.expose
def run_pipeline(
    target_paths: Union[str, Sequence[str]],
    steps: Sequence[str],
    options: Dict[str, Any] = None,
) -> Dict[str, Any]:
    """
    自动化多步骤文档处理流水线：
    所有中间步骤均在临时隔离目录中执行，绝不修改用户原文件，完成后仅发布最终结果。
    """
    try:
        opts = options if isinstance(options, dict) else {}
        step_list = [str(s).strip().lower() for s in (steps or []) if str(s or "").strip()]
        if not step_list:
            return {"status": "error", "msg": "请至少选择 1 个流水线执行步骤"}
        invalid_steps = [s for s in step_list if s not in SUPPORTED_PIPELINE_STEPS]
        if invalid_steps:
            return {"status": "error", "msg": f"包含不支持的步骤: {', '.join(invalid_steps)}"}

        exclude_merge_stem = ""
        if "pdfmerge" in step_list:
            import core_pdf_merge
            safe_merge = core_pdf_merge._validate_output_name(str(opts.get("merge_name") or "流水线合并.pdf"))
            exclude_merge_stem = Path(safe_merge).stem

        inputs, out_parent = _collect_pipeline_inputs(target_paths, exclude_merge_stem=exclude_merge_stem)
        if not inputs:
            return {"status": "error", "msg": "未找到可处理的 PDF / Office / 图片文件"}

        seq_err = _validate_step_sequence(step_list, inputs)
        if seq_err:
            return {"status": "error", "msg": seq_err}

        flow_desc = " → ".join(SUPPORTED_PIPELINE_STEPS[s] for s in step_list)
        bridge.update_terminal(f"▶ 启动自动化流水线 ({len(inputs)} 个文件): {flow_desc}")

        with tempfile.TemporaryDirectory(prefix=".pipeline_", dir=str(out_parent), ignore_cleanup_errors=True) as stage_root:
            stage_dir = Path(stage_root)
            current_files: List[Tuple[Path, Path, bool]] = []  # (orig_path, working_copy, exact_name)
            for idx, orig in enumerate(inputs):
                sub = stage_dir / f"in_{idx:03d}"
                sub.mkdir(parents=True, exist_ok=True)
                # 使用短中性工作文件名，彻底规避 Windows 260 字符 MAX_PATH 路径溢出
                copy_path = sub / f"d{orig.suffix.lower()}"
                shutil.copy2(orig, copy_path)
                current_files.append((orig, copy_path, False))

            total_steps = len(step_list)
            total_executed_steps = 0
            with bridge.progress_scope(0.0, 1.0):
                for step_idx, step_id in enumerate(step_list, 1):
                    if bridge.is_cancelled():
                        return {"status": "cancelled", "msg": f"流水线已中止（已执行 {step_idx - 1}/{total_steps} 步）"}

                    step_label = SUPPORTED_PIPELINE_STEPS[step_id]
                    step_prefix = f"步骤 {step_idx}/{total_steps}: {step_label}"
                    bridge.update_terminal(f"[*] 流水线步骤 ({step_idx}/{total_steps}): {step_label}")

                    with bridge.progress_scope((step_idx - 1) / total_steps, step_idx / total_steps, step_prefix):
                        bridge.update_progress(0, 1, step_prefix)

                        if step_id == "img2pdf":
                            import core_img2pdf

                            # 按队列原始顺序合并「同目录且连续出现」的零散图片，既保持多图合订又不打乱混排顺序
                            slots: List[Tuple[str, Any]] = []
                            for orig, wk, ex in current_files:
                                if wk.is_dir():
                                    slots.append(("dir", (orig, wk, ex)))
                                elif wk.is_file() and wk.suffix.lower() in _IMAGE_EXTS:
                                    pkey = str(orig.parent).lower()
                                    if slots and slots[-1][0] == "loose" and slots[-1][1][0] == pkey:
                                        slots[-1][1][1].append((orig, wk))
                                    else:
                                        slots.append(("loose", (pkey, [(orig, wk)])))
                                else:
                                    slots.append(("pass", (orig, wk, ex)))

                            work_units = sum(1 for kind, _ in slots if kind in ("dir", "loose"))
                            if work_units == 0:
                                raise RuntimeError(
                                    "步骤「图片合成 PDF」未收到图片目录或图片文件（请先勾选「PDF 转图片」或直接导入图片）"
                                )

                            next_files: List[Tuple[Path, Path, bool]] = []
                            unit_done = 0
                            loose_batch_idx = 0
                            for kind, payload in slots:
                                if bridge.is_cancelled():
                                    return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                if kind == "pass":
                                    next_files.append(payload)
                                    continue

                                u_start = unit_done / work_units
                                u_end = (unit_done + 1) / work_units
                                with bridge.progress_scope(u_start, u_end):
                                    if kind == "dir":
                                        orig, wk, ex = payload
                                        res = core_img2pdf.run_img2pdf(str(wk), False, True)
                                        if res.get("status") == "cancelled":
                                            return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                        if res.get("status") not in ("success", "partial"):
                                            raise RuntimeError(res.get("msg") or "图片合成 PDF 步骤失败")
                                        out_pdf = Path(_extract_output_path(res))
                                        if not out_pdf.is_file():
                                            raise RuntimeError("图片合成 PDF 未能生成有效输出文件")
                                        next_files.append((orig, out_pdf, ex))
                                    else:
                                        _pkey, group = payload
                                        parent_dir = group[0][0].parent
                                        batch_name = group[0][0].stem if len(group) == 1 else (parent_dir.name or "图片合订")
                                        img_stage = stage_dir / f"s{step_idx}_i2p_{loose_batch_idx:03d}" / "b"
                                        loose_batch_idx += 1
                                        img_stage.mkdir(parents=True, exist_ok=True)
                                        for img_i, (orig_img, wk_img) in enumerate(group, 1):
                                            shutil.copy2(wk_img, img_stage / f"{img_i:05d}{orig_img.suffix.lower()}")
                                        res = core_img2pdf.run_img2pdf(str(img_stage), False, True)
                                        if res.get("status") == "cancelled":
                                            return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                        if res.get("status") not in ("success", "partial"):
                                            raise RuntimeError(res.get("msg") or "图片合成 PDF 步骤失败")
                                        out_pdf = Path(_extract_output_path(res))
                                        if not out_pdf.is_file():
                                            raise RuntimeError("图片合成 PDF 未能生成有效输出文件")
                                        next_files.append((parent_dir / f"{batch_name}.pdf", out_pdf, False))
                                unit_done += 1

                            total_executed_steps += 1
                            current_files = next_files
                        elif step_id == "pdfmerge":
                            import core_pdf_merge
                            pdf_items = [(orig, wk, ex) for orig, wk, ex in current_files if wk.is_file() and wk.suffix.lower() == ".pdf"]
                            non_pdf_items = [(orig, wk, ex) for orig, wk, ex in current_files if not (wk.is_file() and wk.suffix.lower() == ".pdf")]
                            if len(pdf_items) == 0:
                                has_imgs = any(
                                    wk.is_dir() or (wk.is_file() and wk.suffix.lower() in _IMAGE_EXTS)
                                    for _, wk, _ in current_files
                                )
                                hint = (
                                    "（如输入为图片或已执行「PDF 转图片」，请先添加「图片合成 PDF」；如为 Word/Excel 请添加「Office 转 PDF」）"
                                    if has_imgs
                                    else "（如输入为 Word/Excel 请先添加「Office 转 PDF」）"
                                )
                                raise RuntimeError(f"合并步骤未收到任何 PDF 文件{hint}")
                            if len(pdf_items) == 1:
                                bridge.update_terminal("  └─ 仅 1 份 PDF，自动直通进入下一步")
                                bridge.update_progress(1, 1, f"已完成{step_prefix}")
                                continue
                            merge_dir = stage_dir / f"s{step_idx}_m"
                            merge_dir.mkdir(parents=True, exist_ok=True)
                            staged_pdfs = []
                            for m_i, (orig, p, _ex) in enumerate(pdf_items):
                                item_dir = merge_dir / f"{m_i:03d}"
                                item_dir.mkdir(parents=True, exist_ok=True)
                                # 使用原始文件名作为书签基准，避免前序步骤的 _去边/_可搜索 后缀污染书签
                                clean_pdf_name = f"{orig.stem}.pdf"
                                dst = item_dir / clean_pdf_name
                                shutil.copy2(p, dst)
                                staged_pdfs.append(str(dst))
                            safe_merge_name = core_pdf_merge._validate_output_name(str(opts.get("merge_name") or "流水线合并.pdf"))
                            res = core_pdf_merge.run_pdf_merge(staged_pdfs, safe_merge_name, True, 0)
                            if res.get("status") == "cancelled":
                                return {"status": "cancelled", "msg": "流水线已由用户中止"}
                            if res.get("status") != "success":
                                raise RuntimeError(res.get("msg") or "PDF 合并步骤失败")
                            merged_file = Path(_extract_output_path(res))
                            if non_pdf_items:
                                bridge.update_terminal(
                                    f"  └─ ⚠️ 有 {len(non_pdf_items)} 个非 PDF 文件未参与合并，将原样随同保留输出"
                                )
                            current_files = [(out_parent / safe_merge_name, merged_file, True)] + non_pdf_items
                            total_executed_steps += 1
                        else:
                            next_files = []
                            ran_any = False
                            n_items = max(1, len(current_files))
                            for item_idx, (orig, wk, ex) in enumerate(current_files):
                                if bridge.is_cancelled():
                                    return {"status": "cancelled", "msg": "流水线已由用户中止"}
                                with bridge.progress_scope(item_idx / n_items, (item_idx + 1) / n_items):
                                    new_wk, did_run = _run_step_on_file(step_id, wk, opts)
                                if did_run:
                                    ran_any = True
                                next_files.append((orig, new_wk, ex))
                            if not ran_any and step_id != "word2pdf":
                                hint = (
                                    "（若前序执行了「PDF 转图片」，请勾选「图片合成 PDF」将其合回 PDF）"
                                    if any(wk.is_dir() for _, wk, _ in current_files)
                                    else "（请检查输入类型或在前序添加「Office 转 PDF」/「图片合成 PDF」）"
                                )
                                raise RuntimeError(f"步骤「{step_label}」未匹配到任何适用格式的文件{hint}")
                            if ran_any:
                                total_executed_steps += 1
                            current_files = next_files

                        bridge.update_progress(1, 1, f"已完成{step_prefix}")

            if bridge.is_cancelled():
                return {"status": "cancelled", "msg": "流水线已由用户中止"}

            if total_executed_steps == 0:
                return {
                    "status": "error",
                    "msg": "流水线中没有任何步骤对当前输入生效（请检查输入文件格式，或勾选与文件格式匹配的处理步骤）",
                }

            # 发布最终产物（单产物直接保存至同目录，多产物建独立「流水线产出」目录）
            if len(current_files) == 1:
                orig_ref, final_wk, exact_name = current_files[0]
                published = _publish_pipeline_item(final_wk, out_parent, orig_ref, exact_name, single_mode=True)
                bridge.update_terminal(f"[√] 流水线全部完成 -> {published.name}")
                return {
                    "status": "success",
                    "msg": f"流水线完成（{flow_desc}）-> {published.name}",
                    "data": {"output_path": str(published)},
                }

            out_dir = new_output_directory(out_parent / "流水线产出")
            for orig_ref, final_wk, exact_name in current_files:
                _publish_pipeline_item(final_wk, out_dir, orig_ref, exact_name, single_mode=False)
            bridge.update_terminal(f"[√] 流水线全部完成，共输出 {len(current_files)} 项产物 -> {out_dir.name}")
            return {
                "status": "success",
                "msg": f"流水线完成（{len(current_files)} 项产物）-> {out_dir.name}",
                "data": {"output_path": str(out_dir)},
            }
    except InterruptedError as ie:
        return {"status": "cancelled", "msg": str(ie)}
    except Exception as exc:
        return {"status": "error", "msg": str(exc)}
