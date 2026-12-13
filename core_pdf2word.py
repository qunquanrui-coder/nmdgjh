# -*- coding: utf-8 -*-
import bridge, tempfile, fitz, os, threading, time
from pathlib import Path
from docx import Document
from docx.shared import Mm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from safe_output import publish_output

def _convert_image_mode(pdf_path, docx_path, dpi, progress_callback, report_page_progress: bool = True):
    """纯图模式固化逻辑"""
    doc = fitz.open(pdf_path)
    word_doc = Document()
    try:
        if getattr(doc, "needs_pass", False):
            raise ValueError("PDF 已加密，请先解密后再转换")
        total = len(doc)
        if total == 0:
            raise ValueError("PDF 不包含任何页面")
        with tempfile.TemporaryDirectory() as tmp_dir:
            section = word_doc.sections[0]
            section.left_margin = section.right_margin = section.top_margin = section.bottom_margin = Mm(12.7)
            aw, ah = (section.page_width - Mm(25.4)) * 0.985, (section.page_height - Mm(25.4)) * 0.985
            
            # 删除自带的空段落
            if word_doc.paragraphs: 
                p0 = word_doc.paragraphs[0]
                p0._element.getparent().remove(p0._element)
            
            for i in range(total):
                if bridge.is_cancelled():
                    raise InterruptedError("任务已由用户中止")
                # 每渲染 2 页发一次心跳进度到前端
                if i % 2 == 0 or i == total - 1:
                    progress_callback(f"  └─ 正在固化图片页 {i+1}/{total}...")
                    if report_page_progress:
                        bridge.update_progress(i + 1, total, f"固化图片页 {i + 1}/{total}")
                    
                pix = doc[i].get_pixmap(matrix=fitz.Matrix(int(dpi)/72, int(dpi)/72), alpha=False)
                img_p = Path(tmp_dir) / f"{i}.png"
                pix.save(str(img_p))
                
                para = word_doc.add_paragraph()
                para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                if i > 0: para.paragraph_format.page_break_before = True 
                
                asp = pix.width / max(1, pix.height)
                fw, fh = aw, aw / asp
                if fh > ah: fh, fw = ah, ah * asp
                para.add_run().add_picture(str(img_p), width=fw, height=fh)
                
            word_doc.save(str(docx_path))
    finally: 
        doc.close()

def _run_editable_mode(f, out, res_container):
    """在独立子线程中运行耗时极高的解析引擎，防止堵塞 Web 界面"""
    cv = None
    try:
        with fitz.open(str(f)) as check_doc:
            if getattr(check_doc, "needs_pass", False):
                raise ValueError("PDF 已加密，请先解密后再转换")
            if len(check_doc) == 0:
                raise ValueError("PDF 不包含任何页面")
        if bridge.is_cancelled():
            res_container['status'] = 'cancelled'
            return
        from pdf2docx import Converter
        cv = Converter(str(f))
        cv.convert(str(out))
        res_container['status'] = 'cancelled' if bridge.is_cancelled() else 'ok'
    except ImportError:
        res_container['status'] = 'error'
        res_container['error'] = "缺少 pdf2docx 库，如果已打包请检查 build_modern.py 是否漏了 --hidden-import=pdf2docx"
    except Exception as e:
        res_container['status'] = 'error'
        res_container['error'] = str(e)
    finally:
        if cv is not None:
            try:
                cv.close()
            except Exception:
                pass

def _run_image_mode(f, out, dpi, res_container, report_page_progress: bool = True):
    try:
        _convert_image_mode(f, out, dpi, lambda msg: res_container.update({'msg': msg}), report_page_progress=report_page_progress)
        res_container['status'] = 'ok'
    except InterruptedError:
        res_container['status'] = 'cancelled'
    except Exception as e:
        res_container['status'] = 'error'
        res_container['error'] = str(e)

@bridge.expose
def run_pdf2word(path_str, mode, dpi):
    try:
        if not (path_str or "").strip():
            return {"status": "error", "msg": "请选择要转换的 PDF 文件或文件夹"}

        dpi_str = "" if dpi is None else str(dpi).strip()
        try:
            dpi_val = int(dpi_str) if dpi_str != "" else 150
        except (TypeError, ValueError):
            return {"status": "error", "msg": "DPI 必须是有效整数（建议 72 ~ 300）"}
        if mode != "editable" and not (36 <= dpi_val <= 600):
            return {"status": "error", "msg": "纯图模式 DPI 应在 36 ~ 600 之间"}

        p = Path(path_str.strip()).resolve()
        files = []

        # 1. 完美支持传入文件夹进行递归扫描
        if p.is_file():
            files = [p]
        elif p.is_dir():
            bridge.update_terminal(f"[*] 检测到文件夹，正在扫描 PDF 文档: {p.name}")
            files = sorted(p.rglob("*.pdf"), key=lambda x: str(x).lower())
        else:
            return {"status": "error", "msg": "选中的路径不存在或无效。"}

        valid_files = [f for f in files if f.suffix.lower() == ".pdf" and not f.name.startswith("~$")]

        if not valid_files:
            return {"status": "error", "msg": "该路径下未找到任何有效的 PDF 文件。"}

        # 2. 开始逐个转换
        success_count = 0
        failed_files = []
        last_out = None
        for idx, f in enumerate(valid_files, 1):
            if bridge.is_cancelled():
                return {
                    "status": "cancelled",
                    "msg": f"任务已中止（已完成 {success_count}/{len(valid_files)} 个）",
                    "data": {"output_path": str(p if p.is_dir() else p.parent)},
                }
            desired_out = f.with_suffix(".docx")

            bridge.update_progress(idx - 1, len(valid_files), f"转换 {f.name} ({idx}/{len(valid_files)})")
            bridge.update_terminal(f"[*] 正在转换 ({idx}/{len(valid_files)}): {f.name}")
            time.sleep(0.05)

            try:
                with tempfile.TemporaryDirectory(prefix=".pdf2word_", dir=str(f.parent)) as tmp_dir:
                    tmp_out = Path(tmp_dir) / desired_out.name
                    res_container = {'status': 'pending', 'msg': ''}

                    # 3. 将高负载任务挂入独立线程
                    if mode == "editable":
                        bridge.update_terminal("  └─ 正在深度分析排版 (若文件超大可能需要几分钟，请耐心等待)...")
                        t = threading.Thread(target=_run_editable_mode, args=(f, tmp_out, res_container), daemon=True)
                    else:
                        t = threading.Thread(target=_run_image_mode, args=(f, tmp_out, dpi_val, res_container, len(valid_files) == 1), daemon=True)

                    t.start()

                    # 4. 看门狗心跳循环：实时打印日志
                    started_at = time.time()
                    last_heartbeat = 0.0
                    last_msg = ""
                    while t.is_alive():
                        t.join(timeout=0.5)
                        if bridge.is_cancelled() and mode == "editable":
                            return {
                                "status": "cancelled",
                                "msg": f"任务已中止（已完成 {success_count}/{len(valid_files)} 个）",
                                "data": {"output_path": str(last_out if (p.is_file() and last_out) else (p if p.is_dir() else p.parent))},
                            }
                        curr_msg = res_container.get('msg', '')
                        if curr_msg and curr_msg != last_msg:
                            bridge.update_terminal(curr_msg)
                            last_msg = curr_msg

                        now = time.time()
                        if now - last_heartbeat >= 5:
                            elapsed = int(now - started_at)
                            if mode == "editable":
                                stage = "可编辑转换排版分析"
                            else:
                                stage = curr_msg or "纯图模式转换"
                            bridge.update_terminal(f"⏳ [{f.name}] {stage} 进行中，已耗时 {elapsed}s")
                            last_heartbeat = now

                    t.join(timeout=1.0)

                    if res_container.get('status') == 'cancelled':
                        return {
                            "status": "cancelled",
                            "msg": f"任务已中止（已完成 {success_count}/{len(valid_files)} 个）",
                            "data": {"output_path": str(last_out if (p.is_file() and last_out) else (p if p.is_dir() else p.parent))},
                        }
                    if res_container.get('status') == 'error':
                        raise RuntimeError(res_container.get('error'))
                    if not tmp_out.exists():
                        raise RuntimeError(f"{f.name} 转换未生成有效输出文件")

                    out = publish_output(tmp_out, desired_out)
                success_count += 1
                last_out = out
                bridge.update_terminal(f"  └─ ✅ 成功保存至同目录: {out.name}")
            except Exception as file_err:
                failed_files.append(f"{f.name}: {file_err}")
                bridge.update_terminal(f"  └─ [x] 转换失败: {f.name} - {file_err}")
                if p.is_file():
                    return {"status": "error", "msg": str(file_err)}

        if success_count == 0:
            return {"status": "error", "msg": f"全部文件转换失败：{failed_files[0] if failed_files else '未知错误'}"}

        output_ref = str(last_out if p.is_file() else p)
        if failed_files:
            return {
                "status": "partial",
                "msg": f"部分完成：成功 {success_count}/{len(valid_files)} 个，失败 {len(failed_files)} 个",
                "data": {"output_path": output_ref},
            }

        return {
            "status": "success",
            "msg": f"共计 {success_count} 个文件转换完毕！",
            "data": {"output_path": output_ref},
        }
    except Exception as e: 
        import traceback
        traceback.print_exc()
        return {"status": "error", "msg": str(e)}
