# -*- coding: utf-8 -*-
"""
Engine chuyển đổi định dạng tệp native cho ThủyLợi Desk.
Ưu tiên dùng các engine chuyên nghiệp:
  - Microsoft Word COM (DOC/DOCX <-> PDF) chuẩn 100% bố cục
  - Microsoft Excel COM (XLS/XLSX -> PDF) chuẩn khung in
  - ArtifexSoftware/pdf2docx (PDF -> DOCX) giữ nguyên bảng, ảnh, bố cục
  - PyMuPDF / fitz (PDF -> PNG/JPG/TXT) siêu nét
  - img2pdf + Pillow (Ảnh -> PDF, đổi & nén ảnh)
  - pypdf (Ghép / Tách PDF)
  - pandas + openpyxl (XLSX/XLS <-> CSV UTF-8-SIG <-> JSON)
"""

import json
import os
import shutil
import sys
import tempfile
import traceback
from pathlib import Path

# Đảm bảo stdout/stderr luôn hỗ trợ UTF-8 kể cả khi chạy trong PyInstaller --noconsole trên Windows
try:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    if hasattr(sys.stderr, "reconfigure"):
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
except Exception:
    pass


def emit_json(payload: dict):
    # ensure_ascii=True đảm bảo không bao giờ crash charmap (cp1252) với đường dẫn tiếng Việt
    sys.stdout.write(json.dumps(payload, ensure_ascii=True) + "\n")
    sys.stdout.flush()


def ok(output_path: str, engine: str, extra: dict | None = None):
    payload = {
        "ok": True,
        "output": str(output_path),
        "engine": engine,
    }
    if extra:
        payload.update(extra)
    emit_json(payload)


def fail(message: str, detail: str = ""):
    emit_json({"ok": False, "error": message, "detail": detail})
    sys.exit(1)


def ensure_out_dir(out_dir: str | None, fallback_file: str) -> Path:
    if out_dir and os.path.isdir(out_dir):
        return Path(out_dir)
    return Path(fallback_file).resolve().parent


def unique_path(folder: Path, stem: str, ext: str) -> Path:
    ext = ext if ext.startswith(".") else f".{ext}"
    candidate = folder / f"{stem}{ext}"
    idx = 1
    while candidate.exists():
        candidate = folder / f"{stem} ({idx}){ext}"
        idx += 1
    return candidate


def find_libreoffice() -> str | None:
    cmd = shutil.which("soffice")
    if cmd:
        return cmd
    for p in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if os.path.exists(p):
            return p
    return None


def parse_page_ranges(spec: str, total: int) -> list[int]:
    """Trả về danh sách chỉ số trang 0-based."""
    pages = set()
    for part in spec.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            s_str, e_str = part.split("-", 1)
            s = max(1, int(s_str.strip() or 1))
            e = min(total, int(e_str.strip() or total))
            for p in range(s, e + 1):
                pages.add(p - 1)
        else:
            p = int(part)
            if 1 <= p <= total:
                pages.add(p - 1)
    return sorted(pages)


def word_to_pdf_com(src: Path, dst: Path) -> bool:
    import win32com.client  # type: ignore
    import pythoncom  # type: ignore

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(src.resolve()), ReadOnly=True)
        # 17 = wdFormatPDF
        doc.SaveAs(str(dst.resolve()), FileFormat=17)
        return True
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def excel_to_pdf_com(src: Path, dst: Path) -> bool:
    import win32com.client  # type: ignore
    import pythoncom  # type: ignore

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        wb = excel.Workbooks.Open(str(src.resolve()), ReadOnly=True)
        # 0 = xlTypePDF
        wb.ExportAsFixedFormat(0, str(dst.resolve()))
        return True
    finally:
        if wb is not None:
            try:
                wb.Close(False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def doc_to_docx_com(src: Path, dst: Path) -> bool:
    import win32com.client  # type: ignore
    import pythoncom  # type: ignore

    pythoncom.CoInitialize()
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(src.resolve()), ReadOnly=True)
        # 16 = wdFormatDocumentDefault (.docx)
        doc.SaveAs2(str(dst.resolve()), FileFormat=16)
        return True
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def pdf_to_docx_native(src: Path, dst: Path) -> str:
    """Ưu tiên ArtifexSoftware/pdf2docx để giữ nguyên bảng biểu, ảnh, bố cục."""
    try:
        from pdf2docx import Converter  # type: ignore

        cv = Converter(str(src.resolve()))
        try:
            cv.convert(str(dst.resolve()), start=0, end=None)
        finally:
            cv.close()
        return "pdf2docx (GitHub: ArtifexSoftware/pdf2docx)"
    except Exception as pdf2docx_err:
        # Dự phòng bằng Microsoft Word mở PDF rồi lưu DOCX
        try:
            import win32com.client  # type: ignore
            import pythoncom  # type: ignore

            pythoncom.CoInitialize()
            word = None
            doc = None
            try:
                word = win32com.client.DispatchEx("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0
                doc = word.Documents.Open(str(src.resolve()), ConfirmConversions=False, ReadOnly=True)
                doc.SaveAs2(str(dst.resolve()), FileFormat=16)
                return "Microsoft Word Native PDF Import"
            finally:
                if doc is not None:
                    doc.Close(False)
                if word is not None:
                    word.Quit()
                pythoncom.CoUninitialize()
        except Exception as word_err:
            raise RuntimeError(f"pdf2docx lỗi: {pdf2docx_err} | Word fallback lỗi: {word_err}")


def handle_convert(req: dict):
    action = req.get("action", "")

    # Kiểm tra các engine đang sẵn sàng (không cần file đầu vào)
    if action == "probe":
        info = {
            "python": sys.version.split()[0],
            "engines": {},
        }
        for mod in ("fitz", "pdf2docx", "docx", "PIL", "img2pdf", "pypdf", "openpyxl", "pandas", "win32com", "ezdxf"):
            try:
                __import__(mod)
                info["engines"][mod] = True
            except Exception:
                info["engines"][mod] = False
        info["libreoffice"] = bool(find_libreoffice())
        emit_json({"ok": True, **info})
        return

    files = [Path(p) for p in req.get("files", []) if p]
    options = req.get("options") or {}
    out_dir = req.get("outDir")

    if not files:
        fail("Chưa có tệp nào được chọn.")
    for f in files:
        if not f.exists():
            fail(f"Không tìm thấy tệp: {f.name}")

    target_dir = ensure_out_dir(out_dir, str(files[0]))
    stem = files[0].stem

    # 1. PDF -> Word (.docx)
    if action == "pdf_to_docx":
        dst = unique_path(target_dir, stem, ".docx")
        engine = pdf_to_docx_native(files[0], dst)
        ok(str(dst), engine)
        return

    # 2. Word (.doc/.docx/.rtf/.txt) -> PDF
    if action == "word_to_pdf":
        dst = unique_path(target_dir, stem, ".pdf")
        try:
            word_to_pdf_com(files[0], dst)
            ok(str(dst), "Microsoft Word Native COM")
            return
        except Exception as word_err:
            lo = find_libreoffice()
            if lo:
                import subprocess
                subprocess.run([lo, "--headless", "--convert-to", "pdf", "--outdir", str(target_dir), str(files[0])], check=True)
                ok(str(target_dir / f"{stem}.pdf"), "LibreOffice Headless")
                return
            fail("Cần Microsoft Word hoặc LibreOffice để chuyển Word → PDF chuẩn bố cục.", str(word_err))

    # 3. Word (.doc) -> (.docx)
    if action == "doc_to_docx":
        dst = unique_path(target_dir, stem, ".docx")
        doc_to_docx_com(files[0], dst)
        ok(str(dst), "Microsoft Word Native COM")
        return

    # 4. Word (.docx/.txt) -> TXT
    if action == "word_to_txt":
        dst = unique_path(target_dir, stem, ".txt")
        if files[0].suffix.lower() == ".docx":
            from docx import Document  # type: ignore
            d = Document(str(files[0]))
            text = "\n".join(p.text for p in d.paragraphs)
        else:
            text = files[0].read_text(encoding="utf-8", errors="replace")
        dst.write_text(text, encoding="utf-8")
        ok(str(dst), "python-docx")
        return

    # 5. Excel (.xls/.xlsx/.csv) -> PDF
    if action == "excel_to_pdf":
        dst = unique_path(target_dir, stem, ".pdf")
        excel_to_pdf_com(files[0], dst)
        ok(str(dst), "Microsoft Excel Native COM")
        return

    # 6. Excel <-> CSV / XLSX / JSON
    if action in ("excel_to_csv", "excel_to_xlsx", "excel_to_json"):
        import pandas as pd  # type: ignore
        src = files[0]
        if src.suffix.lower() == ".csv":
            df = pd.read_csv(src)
        else:
            df = pd.read_excel(src)
        if action == "excel_to_csv":
            dst = unique_path(target_dir, stem, ".csv")
            df.to_csv(dst, index=False, encoding="utf-8-sig")
        elif action == "excel_to_xlsx":
            dst = unique_path(target_dir, f"{stem}-chuan", ".xlsx")
            df.to_excel(dst, index=False, engine="openpyxl")
        else:
            dst = unique_path(target_dir, stem, ".json")
            df.to_json(dst, orient="records", force_ascii=False, indent=2)
        ok(str(dst), "pandas + openpyxl")
        return

    # 7. Ảnh -> PDF (giữ nguyên độ nét, hỗ trợ A4 dọc / ngang / vừa ảnh)
    if action == "img_to_pdf":
        import img2pdf  # type: ignore
        from PIL import Image  # type: ignore

        page_mode = options.get("pageSize", "a4_p")
        temp_files: list[str] = []
        rgb_paths: list[str] = []
        try:
            for f in files:
                img = Image.open(f)
                if img.mode in ("RGBA", "LA", "P"):
                    bg = Image.new("RGB", img.size, (255, 255, 255))
                    rgba = img.convert("RGBA")
                    bg.paste(rgba, mask=rgba.split()[3])
                    img = bg
                elif img.mode != "RGB":
                    img = img.convert("RGB")
                tf = tempfile.NamedTemporaryFile(delete=False, suffix=".jpg")
                tf.close()
                img.save(tf.name, format="JPEG", quality=95)
                temp_files.append(tf.name)
                rgb_paths.append(tf.name)

            dst = unique_path(target_dir, stem if len(files) == 1 else f"{stem}-gop-{len(files)}-anh", ".pdf")
            if page_mode == "a4_p":
                layout = img2pdf.get_layout_fun((img2pdf.mm_to_pt(210), img2pdf.mm_to_pt(297)))
                pdf_bytes = img2pdf.convert(rgb_paths, layout_fun=layout)
            elif page_mode == "a4_l":
                layout = img2pdf.get_layout_fun((img2pdf.mm_to_pt(297), img2pdf.mm_to_pt(210)))
                pdf_bytes = img2pdf.convert(rgb_paths, layout_fun=layout)
            else:
                pdf_bytes = img2pdf.convert(rgb_paths)
            dst.write_bytes(pdf_bytes)
            ok(str(dst), "img2pdf + Pillow")
            return
        finally:
            for tp in temp_files:
                try:
                    os.unlink(tp)
                except Exception:
                    pass

    # 8. Đổi & nén ảnh (JPG / PNG / WEBP / BMP)
    if action in ("img_to_jpg", "img_to_png", "img_to_webp"):
        from PIL import Image  # type: ignore

        fmt_map = {
            "img_to_jpg": ("JPEG", ".jpg"),
            "img_to_png": ("PNG", ".png"),
            "img_to_webp": ("WEBP", ".webp"),
        }
        pil_fmt, ext = fmt_map[action]
        quality = int(options.get("quality", 90))
        max_w = int(options.get("maxWidth", 0))
        outputs = []
        for f in files:
            img = Image.open(f)
            if max_w > 0 and img.width > max_w:
                new_h = int(img.height * max_w / img.width)
                img = img.resize((max_w, new_h), Image.Resampling.LANCZOS)
            if pil_fmt == "JPEG" and img.mode in ("RGBA", "LA", "P"):
                bg = Image.new("RGB", img.size, (255, 255, 255))
                rgba = img.convert("RGBA")
                bg.paste(rgba, mask=rgba.split()[3])
                img = bg
            elif pil_fmt == "JPEG" and img.mode != "RGB":
                img = img.convert("RGB")
            dst = unique_path(target_dir, f.stem, ext)
            if pil_fmt == "PNG":
                img.save(dst, format=pil_fmt, optimize=True)
            else:
                img.save(dst, format=pil_fmt, quality=quality, optimize=True)
            outputs.append(str(dst))
        ok(outputs[0], "Pillow (PIL)", {"outputs": outputs, "count": len(outputs)})
        return

    # 9. PDF -> Ảnh (PNG/JPG) bằng PyMuPDF siêu nét 200 DPI
    if action in ("pdf_to_png", "pdf_to_jpg"):
        import fitz  # type: ignore

        ext = ".png" if action == "pdf_to_png" else ".jpg"
        dpi = int(options.get("dpi", 200))
        out_folder = target_dir / f"{stem}_anh"
        out_folder.mkdir(parents=True, exist_ok=True)
        doc = fitz.open(str(files[0]))
        outputs = []
        for i, page in enumerate(doc):
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            p_path = out_folder / f"{stem}_trang_{i + 1:03d}{ext}"
            pix.save(str(p_path))
            outputs.append(str(p_path))
        doc.close()
        ok(str(out_folder), f"PyMuPDF (fitz) @ {dpi} DPI", {"outputs": outputs, "count": len(outputs)})
        return

    # 10. PDF -> TXT bằng PyMuPDF
    if action == "pdf_to_txt":
        import fitz  # type: ignore

        doc = fitz.open(str(files[0]))
        chunks = [f"--- Trang {i + 1} ---\n{page.get_text('text').strip()}" for i, page in enumerate(doc)]
        doc.close()
        dst = unique_path(target_dir, stem, ".txt")
        dst.write_text("\n\n".join(chunks), encoding="utf-8")
        ok(str(dst), "PyMuPDF (fitz)")
        return

    # 11. Ghép PDF bằng pypdf
    if action == "pdf_merge":
        from pypdf import PdfWriter  # type: ignore

        writer = PdfWriter()
        for f in files:
            writer.append(str(f))
        dst = unique_path(target_dir, f"{stem}-da-ghep", ".pdf")
        with open(dst, "wb") as fp:
            writer.write(fp)
        writer.close()
        ok(str(dst), "pypdf (GitHub: py-pdf/pypdf)")
        return

    # 12. Tách trang PDF bằng pypdf
    if action == "pdf_split":
        from pypdf import PdfReader, PdfWriter  # type: ignore

        reader = PdfReader(str(files[0]))
        total = len(reader.pages)
        range_spec = str(options.get("pageRange", "1"))
        idxs = parse_page_ranges(range_spec, total)
        if not idxs:
            fail(f"Khoảng trang '{range_spec}' không hợp lệ (file có {total} trang).")
        writer = PdfWriter()
        for i in idxs:
            writer.add_page(reader.pages[i])
        safe_spec = range_spec.replace(" ", "").replace(",", "_")
        dst = unique_path(target_dir, f"{stem}-trang-{safe_spec}", ".pdf")
        with open(dst, "wb") as fp:
            writer.write(fp)
        ok(str(dst), "pypdf (GitHub: py-pdf/pypdf)", {"pages": len(idxs)})
        return

    # 13. Nén nhẹ PDF (giảm dung lượng gửi Zalo / nộp cổng dịch vụ công)
    if action == "pdf_compress":
        import fitz  # type: ignore
        from PIL import Image  # type: ignore
        import io

        level = str(options.get("compressLevel", "medium"))
        img_quality = 75 if level == "low" else 55 if level == "medium" else 35
        max_dim = 1800 if level == "low" else 1400 if level == "medium" else 1000

        src = files[0]
        before_bytes = src.stat().st_size
        doc = fitz.open(str(src))
        seen_xrefs = set()
        for page in doc:
            for img_info in page.get_images(full=True):
                xref = img_info[0]
                if xref in seen_xrefs:
                    continue
                seen_xrefs.add(xref)
                try:
                    base = doc.extract_image(xref)
                    if not base or not base.get("image"):
                        continue
                    pil_img = Image.open(io.BytesIO(base["image"])).convert("RGB")
                    if max(pil_img.size) > max_dim:
                        pil_img.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
                    buf = io.BytesIO()
                    pil_img.save(buf, format="JPEG", quality=img_quality, optimize=True)
                    if len(buf.getvalue()) < len(base["image"]):
                        page.replace_image(xref, stream=buf.getvalue())
                except Exception:
                    continue

        dst = unique_path(target_dir, f"{stem}-da-nen", ".pdf")
        doc.save(str(dst), garbage=4, deflate=True, clean=True)
        doc.close()
        after_bytes = dst.stat().st_size
        saved_pct = round((1 - after_bytes / max(before_bytes, 1)) * 100, 1)
        ok(
            str(dst),
            f"PyMuPDF Compress (giảm {saved_pct}%)",
            {"beforeBytes": before_bytes, "afterBytes": after_bytes, "savedPct": saved_pct},
        )
        return

    # 14. Xoay trang PDF (toàn bộ hoặc theo khoảng trang)
    if action == "pdf_rotate":
        from pypdf import PdfReader, PdfWriter  # type: ignore

        angle = int(options.get("angle", 90))
        range_spec = str(options.get("pageRange", "")).strip()
        reader = PdfReader(str(files[0]))
        total = len(reader.pages)
        target_idxs = set(parse_page_ranges(range_spec, total)) if range_spec else set(range(total))
        writer = PdfWriter()
        for i, page in enumerate(reader.pages):
            if i in target_idxs:
                page.rotate(angle)
            writer.add_page(page)
        dst = unique_path(target_dir, f"{stem}-da-xoay", ".pdf")
        with open(dst, "wb") as fp:
            writer.write(fp)
        ok(str(dst), f"pypdf Rotate ({angle}°)", {"pages": len(target_idxs)})
        return

    # 15. Đặt mật khẩu bảo vệ PDF (AES-256)
    if action == "pdf_encrypt":
        import fitz  # type: ignore

        password = str(options.get("password", "")).strip()
        if not password:
            fail("Vui lòng nhập mật khẩu muốn đặt cho file PDF.")
        doc = fitz.open(str(files[0]))
        dst = unique_path(target_dir, f"{stem}-khoa-mat-khau", ".pdf")
        doc.save(
            str(dst),
            encryption=fitz.PDF_ENCRYPT_AES_256,
            owner_pw=password,
            user_pw=password,
            garbage=3,
            deflate=True,
        )
        doc.close()
        ok(str(dst), "PyMuPDF AES-256 Encryption")
        return

    # 16. Gỡ mật khẩu PDF (khi biết mật khẩu)
    if action == "pdf_unlock":
        import fitz  # type: ignore

        password = str(options.get("password", ""))
        doc = fitz.open(str(files[0]))
        if doc.needs_pass:
            if not doc.authenticate(password):
                doc.close()
                fail("Mật khẩu không đúng, không thể mở khóa file PDF này.")
        dst = unique_path(target_dir, f"{stem}-da-mo-khoa", ".pdf")
        doc.save(str(dst), encryption=fitz.PDF_ENCRYPT_NONE)
        doc.close()
        ok(str(dst), "PyMuPDF Decrypt")
        return

    # 17. Đóng dấu chữ mờ (Watermark) lên mọi trang PDF
    if action == "pdf_watermark":
        import fitz  # type: ignore

        wm_text = str(options.get("watermarkText", "BẢN NHÁP")).strip() or "BẢN NHÁP"
        opacity = float(options.get("opacity", 0.2))
        doc = fitz.open(str(files[0]))
        for page in doc:
            rect = page.rect
            cx, cy = rect.width / 2, rect.height / 2
            fontsize = max(28, min(64, int(rect.width / max(len(wm_text) * 0.75, 5))))
            page.insert_text(
                fitz.Point(cx - fontsize * len(wm_text) * 0.24, cy + fontsize * 0.2),
                wm_text,
                fontsize=fontsize,
                color=(0.55, 0.15, 0.12),
                fill_opacity=opacity,
                morph=(fitz.Point(cx, cy), fitz.Matrix(35)),
                overlay=True,
            )
        dst = unique_path(target_dir, f"{stem}-watermark", ".pdf")
        doc.save(str(dst), garbage=3, deflate=True)
        doc.close()
        ok(str(dst), "PyMuPDF Watermark")
        return

    # 18. Đánh số trang PDF (Trang 1 / N)
    if action == "pdf_pagenumber":
        import fitz  # type: ignore

        doc = fitz.open(str(files[0]))
        total = len(doc)
        for i, page in enumerate(doc):
            rect = page.rect
            label = f"Trang {i + 1} / {total}"
            page.insert_text(
                fitz.Point(rect.width / 2 - 34, rect.height - 20),
                label,
                fontsize=10,
                color=(0.25, 0.25, 0.25),
                overlay=True,
            )
        dst = unique_path(target_dir, f"{stem}-danh-so-trang", ".pdf")
        doc.save(str(dst), garbage=3, deflate=True)
        doc.close()
        ok(str(dst), "PyMuPDF Page Numbering", {"pages": total})
        return

    # 19. Quét & làm phẳng giấy tờ kiểu CamScanner (OpenCV — đã có sẵn 0 MB!)
    if action in ("img_scan_pdf", "img_scan_jpg"):
        import cv2  # type: ignore
        import numpy as np  # type: ignore
        import img2pdf  # type: ignore
        from PIL import Image  # type: ignore

        enhance_mode = str(options.get("scanMode", "color"))  # "color" | "gray" | "bw"
        auto_crop = bool(options.get("autoCrop", True))

        def order_points(pts):
            rect = np.zeros((4, 2), dtype="float32")
            s = pts.sum(axis=1)
            rect[0] = pts[np.argmin(s)]
            rect[2] = pts[np.argmax(s)]
            diff = np.diff(pts, axis=1)
            rect[1] = pts[np.argmin(diff)]
            rect[3] = pts[np.argmax(diff)]
            return rect

        def four_point_transform(image, pts):
            rect = order_points(pts)
            (tl, tr, br, bl) = rect
            width_a = np.linalg.norm(br - bl)
            width_b = np.linalg.norm(tr - tl)
            max_w = max(int(max(width_a, width_b)), 100)
            height_a = np.linalg.norm(tr - br)
            height_b = np.linalg.norm(tl - bl)
            max_h = max(int(max(height_a, height_b)), 100)
            dst_pts = np.array(
                [[0, 0], [max_w - 1, 0], [max_w - 1, max_h - 1], [0, max_h - 1]],
                dtype="float32",
            )
            m = cv2.getPerspectiveTransform(rect, dst_pts)
            return cv2.warpPerspective(image, m, (max_w, max_h))

        def detect_document_quad(bgr):
            h, w = bgr.shape[:2]
            scale = 800.0 / max(h, w) if max(h, w) > 800 else 1.0
            small = cv2.resize(bgr, (int(w * scale), int(h * scale)))
            gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
            gray = cv2.GaussianBlur(gray, (5, 5), 0)
            edged = cv2.Canny(gray, 50, 160)
            kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (5, 5))
            edged = cv2.dilate(edged, kernel, iterations=1)
            contours, _ = cv2.findContours(edged, cv2.RETR_LIST, cv2.CHAIN_APPROX_SIMPLE)
            contours = sorted(contours, key=cv2.contourArea, reverse=True)[:8]
            min_area = (small.shape[0] * small.shape[1]) * 0.18
            for c in contours:
                area = cv2.contourArea(c)
                if area < min_area:
                    continue
                peri = cv2.arcLength(c, True)
                approx = cv2.approxPolyDP(c, 0.025 * peri, True)
                if len(approx) == 4:
                    return approx.reshape(4, 2).astype("float32") / scale
            return None

        def enhance_scan(bgr):
            # Khử bóng đèn / làm trắng nền giấy bằng phép chia background illumination
            if enhance_mode == "bw":
                gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
                bg = cv2.GaussianBlur(gray, (0, 0), sigmaX=25, sigmaY=25)
                norm = cv2.divide(gray, np.maximum(bg, 1), scale=255)
                bw = cv2.adaptiveThreshold(
                    norm, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 21, 11
                )
                return cv2.cvtColor(bw, cv2.COLOR_GRAY2BGR)
            if enhance_mode == "gray":
                gray = cv2.cvtColor(bgr, cv2.COLOR_BGR2GRAY)
                bg = cv2.GaussianBlur(gray, (0, 0), sigmaX=31, sigmaY=31)
                norm = cv2.divide(gray, np.maximum(bg, 1), scale=255)
                # Tăng tương phản nhẹ để chữ rõ đậm
                norm = cv2.convertScaleAbs(norm, alpha=1.18, beta=-12)
                return cv2.cvtColor(norm, cv2.COLOR_GRAY2BGR)
            # Chế độ màu giữ chữ ký/con dấu đỏ nhưng làm trắng nền giấy
            lab = cv2.cvtColor(bgr, cv2.COLOR_BGR2LAB)
            l, a, b = cv2.split(lab)
            bg = cv2.GaussianBlur(l, (0, 0), sigmaX=35, sigmaY=35)
            l_norm = cv2.divide(l, np.maximum(bg, 1), scale=250)
            l_norm = np.clip(l_norm.astype(np.float32) * 1.06 - 4, 0, 255).astype(np.uint8)
            merged = cv2.merge((l_norm, a, b))
            out = cv2.cvtColor(merged, cv2.COLOR_LAB2BGR)
            # Làm nét nhẹ (unsharp mask)
            blur = cv2.GaussianBlur(out, (0, 0), 1.2)
            return cv2.addWeighted(out, 1.35, blur, -0.35, 0)

        temp_files: list[str] = []
        outputs: list[str] = []
        cropped_count = 0
        try:
            for f in files:
                # Đọc ảnh an toàn với đường dẫn tiếng Việt
                raw_bytes = np.fromfile(str(f), dtype=np.uint8)
                bgr = cv2.imdecode(raw_bytes, cv2.IMREAD_COLOR)
                if bgr is None:
                    fail(f"Không đọc được ảnh: {f.name}")
                if auto_crop:
                    quad = detect_document_quad(bgr)
                    if quad is not None:
                        bgr = four_point_transform(bgr, quad)
                        cropped_count += 1
                scanned = enhance_scan(bgr)
                if action == "img_scan_jpg":
                    dst = unique_path(target_dir, f"{f.stem}-scan", ".jpg")
                    ok_enc, enc_buf = cv2.imencode(".jpg", scanned, [int(cv2.IMWRITE_JPEG_QUALITY), 92])
                    if not ok_enc:
                        fail(f"Không xuất được ảnh scan: {f.name}")
                    enc_buf.tofile(str(dst))
                    outputs.append(str(dst))
                else:
                    tf = tempfile.NamedTemporaryFile(delete=False, suffix=".jpg")
                    tf.close()
                    cv2.imencode(".jpg", scanned, [int(cv2.IMWRITE_JPEG_QUALITY), 92])[1].tofile(tf.name)
                    temp_files.append(tf.name)

            if action == "img_scan_jpg":
                ok(
                    outputs[0],
                    f"OpenCV DocScanner (tự cắt phẳng {cropped_count}/{len(files)} ảnh)",
                    {"outputs": outputs, "count": len(outputs)},
                )
                return

            dst = unique_path(
                target_dir,
                f"{stem}-scan" if len(files) == 1 else f"{stem}-scan-{len(files)}-trang",
                ".pdf",
            )
            layout = img2pdf.get_layout_fun((img2pdf.mm_to_pt(210), img2pdf.mm_to_pt(297)))
            pdf_bytes = img2pdf.convert(temp_files, layout_fun=layout)
            dst.write_bytes(pdf_bytes)
            ok(
                str(dst),
                f"OpenCV DocScanner + img2pdf (tự cắt phẳng {cropped_count}/{len(files)} ảnh)",
                {"count": len(files)},
            )
            return
        finally:
            for tp in temp_files:
                try:
                    os.unlink(tp)
                except Exception:
                    pass

    # 20. So sánh 2 file Word (.docx) / PDF / TXT tìm điểm khác nhau
    if action == "doc_compare":
        import difflib
        import html as html_lib

        if len(files) < 2:
            fail("Cần chọn đủ 2 tệp (Bản cũ và Bản mới) để so sánh.")

        def extract_docx_lines(p: Path) -> list[str]:
            from docx import Document  # type: ignore
            from docx.oxml.ns import qn  # type: ignore

            d = Document(str(p))
            lines_out: list[str] = []
            seen_txbx_p = set()

            def clean_txt(t: str) -> str:
                return " ".join((t or "").split())

            def para_text_with_txbx(p_el) -> list[str]:
                res: list[str] = []
                # Lấy text trực tiếp của paragraph (không tính phần nằm trong w:txbxContent con)
                direct_parts = []
                for node in p_el.iter():
                    if node.tag == qn("w:t"):
                        # Kiểm tra xem node có nằm trong textbox lồng bên trong paragraph này không
                        in_txbx = False
                        cur = node.getparent()
                        while cur is not None and cur is not p_el:
                            if cur.tag == qn("w:txbxContent"):
                                in_txbx = True
                                break
                            cur = cur.getparent()
                        if not in_txbx and node.text:
                            direct_parts.append(node.text)
                main_t = clean_txt("".join(direct_parts))
                if main_t:
                    res.append(main_t)
                # Lấy thêm text từ mọi Textbox / Shape (w:txbxContent) gắn trong paragraph
                for txbx_p in p_el.findall(f".//{qn('w:txbxContent')}//{qn('w:p')}"):
                    eid = id(txbx_p)
                    if eid in seen_txbx_p:
                        continue
                    seen_txbx_p.add(eid)
                    t = clean_txt("".join(n.text for n in txbx_p.iter(qn("w:t")) if n.text))
                    if t:
                        res.append(t)
                return res

            def extract_tbl_el(tbl_el, prefix: str = "") -> None:
                for tr in tbl_el.findall(qn("w:tr")):
                    row_cells: list[str] = []
                    prev_tc = None
                    for tc in tr.findall(qn("w:tc")):
                        if tc is prev_tc:
                            continue
                        prev_tc = tc
                        cell_parts: list[str] = []
                        for child in tc:
                            if child.tag == qn("w:p"):
                                cell_parts.extend(para_text_with_txbx(child))
                            elif child.tag == qn("w:tbl"):
                                extract_tbl_el(child, prefix=prefix)
                        joined_cell = clean_txt(" ".join(cell_parts))
                        if joined_cell:
                            row_cells.append(joined_cell)
                    if row_cells:
                        line_str = " | ".join(row_cells)
                        lines_out.append(f"{prefix}{line_str}" if prefix else line_str)

            def extract_container(container_el, prefix: str = "") -> None:
                if container_el is None:
                    return
                for child in container_el:
                    if child.tag == qn("w:p"):
                        for t in para_text_with_txbx(child):
                            lines_out.append(f"{prefix}{t}" if prefix else t)
                    elif child.tag == qn("w:tbl"):
                        extract_tbl_el(child, prefix=prefix)
                    elif child.tag == qn("w:sdt"):
                        sdt_content = child.find(qn("w:sdtContent"))
                        if sdt_content is not None:
                            extract_container(sdt_content, prefix=prefix)

            # 1. Header của các section
            seen_hf = set()
            for sec in d.sections:
                for hf in (sec.header, sec.first_page_header, sec.even_page_header):
                    if hf is not None and id(hf._element) not in seen_hf:
                        seen_hf.add(id(hf._element))
                        extract_container(hf._element, prefix="[Đầu trang] ")

            # 2. Toàn bộ nội dung chính theo đúng thứ tự đoạn văn & bảng biểu
            extract_container(d.element.body)

            # 3. Footer của các section
            for sec in d.sections:
                for hf in (sec.footer, sec.first_page_footer, sec.even_page_footer):
                    if hf is not None and id(hf._element) not in seen_hf:
                        seen_hf.add(id(hf._element))
                        extract_container(hf._element, prefix="[Chân trang] ")

            return lines_out

        def extract_lines(p: Path) -> list[str]:
            ext = p.suffix.lower()
            if ext == ".pdf":
                import fitz  # type: ignore

                d = fitz.open(str(p))
                lines_out: list[str] = []
                for page in d:
                    txt = page.get_text("text") or ""
                    for ln in txt.splitlines():
                        s = " ".join(ln.split())
                        if s:
                            lines_out.append(s)
                d.close()
                return lines_out
            if ext == ".docx":
                return extract_docx_lines(p)
            raw = p.read_text(encoding="utf-8", errors="replace")
            return [" ".join(ln.split()) for ln in raw.splitlines() if ln.strip()]

        def highlight_word_pair(old_s: str, new_s: str) -> tuple[str, str]:
            import re
            o_toks = re.findall(r"\S+|\s+", old_s)
            n_toks = re.findall(r"\S+|\s+", new_s)
            wsm = difflib.SequenceMatcher(None, o_toks, n_toks, autojunk=False)
            o_html: list[str] = []
            n_html: list[str] = []
            for tag, a1, a2, b1, b2 in wsm.get_opcodes():
                o_chunk = html_lib.escape("".join(o_toks[a1:a2]))
                n_chunk = html_lib.escape("".join(n_toks[b1:b2]))
                if tag == "equal":
                    o_html.append(o_chunk)
                    n_html.append(n_chunk)
                elif tag == "delete":
                    o_html.append(f'<mark class="del">{o_chunk}</mark>')
                elif tag == "insert":
                    n_html.append(f'<mark class="ins">{n_chunk}</mark>')
                elif tag == "replace":
                    o_html.append(f'<mark class="del">{o_chunk}</mark>')
                    n_html.append(f'<mark class="ins">{n_chunk}</mark>')
            return "".join(o_html), "".join(n_html)

        def build_pretty_diff_html(
            rows_all: list[dict],
            old_name: str,
            new_name: str,
            sim_pct: float,
            added_c: int,
            removed_c: int,
            changed_c: int,
            same_c: int,
        ) -> str:
            from datetime import datetime
            tr_parts: list[str] = []
            for idx, r in enumerate(rows_all, 1):
                rtype = r["type"]
                o_val = r["old"]
                n_val = r["new"]
                if rtype == "equal":
                    badge = '<span class="badge eq">Giống</span>'
                    o_cell = html_lib.escape(o_val)
                    n_cell = html_lib.escape(n_val)
                elif rtype == "insert":
                    badge = '<span class="badge ins">+ Thêm</span>'
                    o_cell = '<span class="empty">—</span>'
                    n_cell = f'<mark class="ins">{html_lib.escape(n_val)}</mark>'
                elif rtype == "delete":
                    badge = '<span class="badge del">− Xóa</span>'
                    o_cell = f'<mark class="del">{html_lib.escape(o_val)}</mark>'
                    n_cell = '<span class="empty">—</span>'
                else:
                    badge = '<span class="badge chg">~ Sửa</span>'
                    o_cell, n_cell = highlight_word_pair(o_val, n_val)
                tr_parts.append(
                    f'<tr class="row-{rtype}" data-diff="{"1" if rtype != "equal" else "0"}">'
                    f'<td class="col-no">{idx}</td>'
                    f'<td class="col-type">{badge}</td>'
                    f'<td class="col-txt">{o_cell}</td>'
                    f'<td class="col-txt">{n_cell}</td>'
                    f"</tr>"
                )
            now_str = datetime.now().strftime("%d/%m/%Y %H:%M")
            o_esc = html_lib.escape(old_name)
            n_esc = html_lib.escape(new_name)
            return f"""<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>Báo cáo đối chiếu: {o_esc} vs {n_esc}</title>
<style>
  :root {{
    --paper: #f6f2e9; --card: #ffffff; --ink: #1e293b; --muted: #64748b;
    --line: #e2dacb; --hydro: #0f5f72; --moss: #15803d; --moss-bg: #dcfce7;
    --brick: #b91c1c; --brick-bg: #fee2e2; --amber: #b45309; --amber-bg: #fef3c7;
  }}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0; padding: 24px; background: var(--paper); color: var(--ink);
    font-family: "Be Vietnam Pro", "Segoe UI", Arial, sans-serif; font-size: 14px; line-height: 1.55;
  }}
  .wrap {{ max-width: 1240px; margin: 0 auto; }}
  .header {{
    background: var(--card); border: 1px solid var(--line); border-radius: 18px;
    padding: 22px 26px; box-shadow: 0 4px 16px rgba(30,41,59,0.05); margin-bottom: 16px;
  }}
  .brand {{ font-size: 11px; font-weight: 800; letter-spacing: 0.08em; text-transform: uppercase; color: var(--hydro); }}
  h1 {{ margin: 6px 0 12px; font-size: 20px; font-weight: 800; }}
  .files {{ display: grid; grid-template-columns: 1fr 1fr; gap: 12px; margin-bottom: 16px; }}
  .file-box {{ border-radius: 12px; padding: 12px 14px; border: 1px solid var(--line); background: #faf8f3; }}
  .file-box.old {{ border-left: 4px solid var(--brick); }}
  .file-box.new {{ border-left: 4px solid var(--moss); }}
  .file-box small {{ display: block; font-size: 11px; font-weight: 800; text-transform: uppercase; color: var(--muted); }}
  .file-box strong {{ font-size: 13.5px; word-break: break-word; }}
  .toolbar {{ display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; }}
  .stats {{ display: flex; flex-wrap: wrap; gap: 8px; }}
  .pill {{ border-radius: 999px; padding: 5px 12px; font-size: 12px; font-weight: 700; }}
  .pill.sim {{ background: #e0f2fe; color: var(--hydro); }}
  .pill.ins {{ background: var(--moss-bg); color: var(--moss); }}
  .pill.del {{ background: var(--brick-bg); color: var(--brick); }}
  .pill.chg {{ background: var(--amber-bg); color: var(--amber); }}
  .pill.eq {{ background: #f1f5f9; color: var(--muted); }}
  .actions {{ display: flex; align-items: center; gap: 10px; }}
  .btn {{
    border: 1px solid var(--line); background: #fff; color: var(--ink);
    border-radius: 10px; padding: 7px 14px; font-size: 12.5px; font-weight: 700; cursor: pointer;
  }}
  .btn.primary {{ background: var(--hydro); color: #fff; border-color: var(--hydro); }}
  .toggle {{ display: inline-flex; align-items: center; gap: 6px; font-size: 12.5px; font-weight: 700; cursor: pointer; }}
  .table-card {{
    background: var(--card); border: 1px solid var(--line); border-radius: 18px;
    overflow: hidden; box-shadow: 0 4px 16px rgba(30,41,59,0.05);
  }}
  table {{ width: 100%; border-collapse: collapse; table-layout: fixed; }}
  thead th {{
    background: var(--hydro); color: #fff; text-align: left; font-size: 12.5px;
    padding: 12px 14px; font-weight: 700; position: sticky; top: 0; z-index: 2;
  }}
  th.col-no, td.col-no {{ width: 52px; text-align: center; color: var(--muted); font-size: 12px; }}
  th.col-type, td.col-type {{ width: 98px; text-align: center; }}
  td {{ padding: 10px 14px; border-top: 1px solid #efe9dc; vertical-align: top; word-break: break-word; }}
  tr.row-delete {{ background: #fff5f5; }}
  tr.row-insert {{ background: #f3fdf6; }}
  tr.row-replace {{ background: #fffbeb; }}
  tr.row-equal.hidden-eq {{ display: none; }}
  .badge {{ display: inline-block; border-radius: 999px; padding: 2px 9px; font-size: 11px; font-weight: 800; }}
  .badge.eq {{ background: #f1f5f9; color: var(--muted); }}
  .badge.ins {{ background: var(--moss-bg); color: var(--moss); }}
  .badge.del {{ background: var(--brick-bg); color: var(--brick); }}
  .badge.chg {{ background: var(--amber-bg); color: var(--amber); }}
  mark.del {{ background: var(--brick-bg); color: var(--brick); text-decoration: line-through; padding: 1px 4px; border-radius: 4px; font-weight: 700; }}
  mark.ins {{ background: var(--moss-bg); color: var(--moss); padding: 1px 4px; border-radius: 4px; font-weight: 700; }}
  .empty {{ color: #cbd5e1; }}
  .footer {{ text-align: center; font-size: 11.5px; color: var(--muted); margin-top: 14px; }}
  @media print {{
    body {{ background: #fff; padding: 0; }}
    .actions {{ display: none; }}
    .header, .table-card {{ box-shadow: none; border-radius: 8px; }}
  }}
</style>
</head>
<body>
<div class="wrap">
  <div class="header">
    <div class="brand">ThủyLợi Desk · Báo cáo đối chiếu văn bản · {now_str}</div>
    <h1>So sánh chi tiết 2 tài liệu</h1>
    <div class="files">
      <div class="file-box old"><small>Bản cũ (Gốc)</small><strong>{o_esc}</strong></div>
      <div class="file-box new"><small>Bản mới (Đối chiếu)</small><strong>{n_esc}</strong></div>
    </div>
    <div class="toolbar">
      <div class="stats">
        <span class="pill sim">Giống nhau: {sim_pct}%</span>
        <span class="pill ins">+ Thêm mới: {added_c}</span>
        <span class="pill del">− Đã xóa: {removed_c}</span>
        <span class="pill chg">~ Bị sửa: {changed_c}</span>
        <span class="pill eq">= Giống: {same_c}</span>
      </div>
      <div class="actions">
        <label class="toggle"><input type="checkbox" id="onlyDiff" checked onchange="toggleDiff(this.checked)" /> Chỉ hiện dòng khác nhau</label>
        <button class="btn primary" onclick="window.print()">In / Lưu PDF</button>
      </div>
    </div>
  </div>
  <div class="table-card">
    <table>
      <thead>
        <tr>
          <th class="col-no">#</th>
          <th class="col-type">Loại</th>
          <th>Bản cũ: {o_esc}</th>
          <th>Bản mới: {n_esc}</th>
        </tr>
      </thead>
      <tbody>
        {''.join(tr_parts)}
      </tbody>
    </table>
  </div>
  <div class="footer">Xuất tự động từ ThủyLợi Desk (TBOYYSTUDIO - Nguyễn Đức Thuận)</div>
</div>
<script>
function toggleDiff(only) {{
  document.querySelectorAll('tr.row-equal').forEach(function(tr) {{
    tr.classList.toggle('hidden-eq', only);
  }});
}}
toggleDiff(true);
</script>
</body>
</html>"""

        old_path, new_path = files[0], files[1]
        old_lines = extract_lines(old_path)
        new_lines = extract_lines(new_path)

        # autojunk=False để không bỏ sót các dòng ngắn/lặp trong bảng biểu hoặc chữ ký
        sm = difflib.SequenceMatcher(None, old_lines, new_lines, autojunk=False)
        diff_rows = []
        added_count = 0
        removed_count = 0
        changed_count = 0
        same_count = 0

        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == "equal":
                for k in range(i2 - i1):
                    same_count += 1
                    diff_rows.append({"type": "equal", "old": old_lines[i1 + k], "new": new_lines[j1 + k]})
            elif tag == "delete":
                for k in range(i2 - i1):
                    removed_count += 1
                    diff_rows.append({"type": "delete", "old": old_lines[i1 + k], "new": ""})
            elif tag == "insert":
                for k in range(j2 - j1):
                    added_count += 1
                    diff_rows.append({"type": "insert", "old": "", "new": new_lines[j1 + k]})
            elif tag == "replace":
                pair_max = max(i2 - i1, j2 - j1)
                for k in range(pair_max):
                    o_txt = old_lines[i1 + k] if i1 + k < i2 else ""
                    n_txt = new_lines[j1 + k] if j1 + k < j2 else ""
                    if o_txt and n_txt:
                        changed_count += 1
                        diff_rows.append({"type": "replace", "old": o_txt, "new": n_txt})
                    elif o_txt:
                        removed_count += 1
                        diff_rows.append({"type": "delete", "old": o_txt, "new": ""})
                    else:
                        added_count += 1
                        diff_rows.append({"type": "insert", "old": "", "new": n_txt})

        # Luôn giữ TOÀN BỘ dòng khác nhau để không bao giờ bị cắt mất điểm khác biệt ở cuối file!
        diff_only_rows = [r for r in diff_rows if r["type"] != "equal"]
        ui_rows = diff_rows if len(diff_rows) <= 1200 else diff_only_rows

        save_html = bool(options.get("saveHtml", False))
        report_path = ""
        similarity_pct = round(sm.ratio() * 100, 1)
        if save_html:
            dst = unique_path(target_dir, f"SoSanh-{old_path.stem}-vs-{new_path.stem}", ".html")
            html_content = build_pretty_diff_html(
                diff_rows,
                old_path.name,
                new_path.name,
                similarity_pct,
                added_count,
                removed_count,
                changed_count,
                same_count,
            )
            dst.write_text(html_content, encoding="utf-8")
            report_path = str(dst)

        ok(
            report_path,
            "python-docx (full XML + header/footer/textbox) + PyMuPDF + difflib",
            {
                "diffRows": ui_rows,
                "totalRows": len(diff_rows),
                "addedCount": added_count,
                "removedCount": removed_count,
                "changedCount": changed_count,
                "sameCount": same_count,
                "similarityPct": similarity_pct,
                "oldName": html_lib.unescape(old_path.name),
                "newName": html_lib.unescape(new_path.name),
            },
        )
        return

    # 14. Xem nhanh & chuyển đổi bản vẽ CAD (DXF / DWG -> PDF / PNG / SVG)
    if action == "cad_convert":
        import base64
        import subprocess
        import ezdxf  # type: ignore
        import matplotlib  # type: ignore
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt  # type: ignore
        from ezdxf.addons.drawing import RenderContext, Frontend  # type: ignore
        from ezdxf.addons.drawing.matplotlib import MatplotlibBackend  # type: ignore

        src = files[0]
        ext = src.suffix.lower()
        out_fmt = str(options.get("format", "pdf")).lower()
        dark_bg = bool(options.get("darkBg", False))
        dpi = int(options.get("dpi", 200))

        work_dxf = src
        tmp_dir_obj = None
        if ext == ".dwg":
            # Ưu tiên LibreDWG (dwg2dxf.exe) đóng gói sẵn trong app — không cần cài AutoCAD hay ODA!
            dwg2dxf = shutil.which("dwg2dxf")
            exe_dir = Path(sys.executable).resolve().parent
            script_dir = Path(__file__).resolve().parent
            for cand_path in (
                exe_dir.parent / "libredwg" / "dwg2dxf.exe",
                exe_dir / "libredwg" / "dwg2dxf.exe",
                script_dir.parent / "build" / "libredwg" / "dwg2dxf.exe",
            ):
                if cand_path.exists():
                    dwg2dxf = str(cand_path)
                    break

            if dwg2dxf:
                tmp_dir_obj = tempfile.TemporaryDirectory()
                cand_dxf = Path(tmp_dir_obj.name) / f"{src.stem}.dxf"
                env_copy = os.environ.copy()
                env_copy["PATH"] = str(Path(dwg2dxf).parent) + os.pathsep + env_copy.get("PATH", "")
                proc = subprocess.run(
                    [dwg2dxf, "-y", "-o", str(cand_dxf), str(src)],
                    capture_output=True,
                    text=True,
                    env=env_copy,
                )
                if cand_dxf.exists() and cand_dxf.stat().st_size > 0:
                    work_dxf = cand_dxf
                else:
                    fail(
                        "LibreDWG không chuyển được file .DWG này (có thể phiên bản AutoCAD quá mới hoặc file lỗi).",
                        (proc.stderr or proc.stdout or "")[:500],
                    )
            else:
                oda = None
                for cand in (
                    shutil.which("ODAFileConverter"),
                    r"C:\Program Files\ODA\ODAFileConverter\ODAFileConverter.exe",
                ):
                    if cand and os.path.exists(cand):
                        oda = cand
                        break
                if not oda:
                    fail(
                        "Không tìm thấy LibreDWG (dwg2dxf.exe) hoặc ODA File Converter để đổi .DWG sang .DXF."
                    )
                tmp_dir_obj = tempfile.TemporaryDirectory()
                subprocess.run(
                    [oda, str(src.parent), tmp_dir_obj.name, "ACAD2018", "DXF", "0", "1", src.name],
                    check=True,
                )
                cand_dxf = Path(tmp_dir_obj.name) / f"{src.stem}.dxf"
                if not cand_dxf.exists():
                    fail("Không chuyển được DWG sang DXF bằng ODA File Converter.")
                work_dxf = cand_dxf

        try:
            doc = ezdxf.readfile(str(work_dxf))
            msp = doc.modelspace()
            layers = [layer.dxf.name for layer in doc.layers]
            entity_count = len(msp)

            # Đọc cấu hình nâng cao: lọc Layer + tự zoom sát cụm chính + cắt vùng thủ công
            hidden_layers = set(options.get("hiddenLayers") or [])
            smart_zoom = bool(options.get("smartZoom", True))
            crop_box = options.get("cropBox")  # [x0, y0, x1, y1] theo tỉ lệ 0..1 (gốc trên-trái)

            # Ẩn/hiện layer theo người dùng chọn
            for layer in doc.layers:
                if layer.dxf.name in hidden_layers:
                    layer.off()
                else:
                    layer.on()

            fig = plt.figure(figsize=(11.69, 8.27), dpi=dpi)
            ax = fig.add_axes([0, 0, 1, 1])
            bg_color = "#111820" if dark_bg else "#FFFFFF"
            fig.patch.set_facecolor(bg_color)
            ax.set_facecolor(bg_color)

            ctx = RenderContext(doc)
            backend = MatplotlibBackend(ax)
            Frontend(ctx, backend).draw_layout(msp, finalize=True)

            # Lưu lại giới hạn hiện tại sau khi vẽ xong
            cur_xlim = ax.get_xlim()
            cur_ylim = ax.get_ylim()

            # Smart Auto-Zoom: loại bỏ các đối tượng rác nằm xa bản vẽ chính bằng IQR / Percentile
            if smart_zoom:
                try:
                    import numpy as np  # type: ignore
                    from ezdxf import bbox as ez_bbox  # type: ignore

                    xs, ys = [], []
                    for e in msp:
                        try:
                            if e.dxf.hasattr("layer") and e.dxf.layer in hidden_layers:
                                continue
                            b = ez_bbox.extents([e], fast=True)
                            if b.has_data:
                                cx = (b.extmin.x + b.extmax.x) / 2.0
                                cy = (b.extmin.y + b.extmax.y) / 2.0
                                xs.append(cx)
                                ys.append(cy)
                        except Exception:
                            continue
                    if len(xs) >= 8:
                        x_arr = np.array(xs, dtype=float)
                        y_arr = np.array(ys, dtype=float)
                        q1x, q3x = np.percentile(x_arr, [15, 85])
                        q1y, q3y = np.percentile(y_arr, [15, 85])
                        iqrx = max(q3x - q1x, 1e-6)
                        iqry = max(q3y - q1y, 1e-6)
                        # Giữ lại cụm đối tượng chính, loại bỏ điểm rác ở xa
                        mask = (
                            (x_arr >= q1x - 2.5 * iqrx)
                            & (x_arr <= q3x + 2.5 * iqrx)
                            & (y_arr >= q1y - 2.5 * iqry)
                            & (y_arr <= q3y + 2.5 * iqry)
                        )
                        if mask.sum() >= 3:
                            x_lo, x_hi = float(x_arr[mask].min()), float(x_arr[mask].max())
                            y_lo, y_hi = float(y_arr[mask].min()), float(y_arr[mask].max())
                            if x_hi > x_lo and y_hi > y_lo:
                                pad_x = (x_hi - x_lo) * 0.06
                                pad_y = (y_hi - y_lo) * 0.06
                                cur_xlim = (x_lo - pad_x, x_hi + pad_x)
                                cur_ylim = (y_lo - pad_y, y_hi + pad_y)
                                ax.set_xlim(*cur_xlim)
                                ax.set_ylim(*cur_ylim)
                                ax.set_aspect("equal", adjustable="box")
                except Exception:
                    pass

            # Nếu người dùng kéo khung cắt thủ công (cropBox = [left, top, right, bottom] tỉ lệ 0..1)
            if isinstance(crop_box, list) and len(crop_box) == 4:
                try:
                    c_left, c_top, c_right, c_bottom = [float(v) for v in crop_box]
                    x0, x1 = cur_xlim
                    y0, y1 = cur_ylim
                    nx0 = x0 + (x1 - x0) * c_left
                    nx1 = x0 + (x1 - x0) * c_right
                    # Trên ảnh Y chạy từ trên xuống dưới, trong matplotlib Y chạy từ dưới lên trên
                    ny1 = y1 - (y1 - y0) * c_top
                    ny0 = y1 - (y1 - y0) * c_bottom
                    if nx1 > nx0 and ny1 > ny0:
                        ax.set_xlim(nx0, nx1)
                        ax.set_ylim(ny0, ny1)
                        ax.set_aspect("equal", adjustable="box")
                except Exception:
                    pass

            # Xuất SVG Vector cho xem trước để phóng to 1200% vẫn sắc nét từng nét mảnh (không vỡ hạt!)
            if out_fmt == "preview":
                svg_path = Path(tempfile.gettempdir()) / f"tl_cad_prev_{os.getpid()}.svg"
                fig.savefig(str(svg_path), format="svg", facecolor=bg_color, bbox_inches="tight", pad_inches=0.04)
                b64 = base64.b64encode(svg_path.read_bytes()).decode("ascii")
                try:
                    svg_path.unlink()
                except Exception:
                    pass
                plt.close(fig)
                ok(
                    "",
                    "ezdxf SVG Vector (GitHub: mozman/ezdxf)",
                    {
                        "preview": f"data:image/svg+xml;base64,{b64}",
                        "layers": layers[:40],
                        "entityCount": entity_count,
                    },
                )
                return

            ext_out = f".{out_fmt}" if out_fmt in ("pdf", "png", "svg") else ".pdf"
            dst = unique_path(target_dir, f"{stem}_CAD", ext_out)
            fig.savefig(str(dst), dpi=dpi, facecolor=bg_color, bbox_inches="tight", pad_inches=0.08)

            # Kèm preview SVG Vector nét tuyệt đối
            svg_path = Path(tempfile.gettempdir()) / f"tl_cad_prev_{os.getpid()}.svg"
            fig.savefig(str(svg_path), format="svg", facecolor=bg_color, bbox_inches="tight", pad_inches=0.04)
            b64 = base64.b64encode(svg_path.read_bytes()).decode("ascii")
            try:
                svg_path.unlink()
            except Exception:
                pass
            plt.close(fig)

            ok(
                str(dst),
                "ezdxf (GitHub: mozman/ezdxf)",
                {
                    "preview": f"data:image/svg+xml;base64,{b64}",
                    "layers": layers[:40],
                    "entityCount": entity_count,
                },
            )
            return
        finally:
            if tmp_dir_obj is not None:
                tmp_dir_obj.cleanup()

    fail(f"Chưa hỗ trợ tác vụ: {action}")


def main():
    if len(sys.argv) < 2:
        fail("Thiếu đường dẫn file cấu hình JSON.")
    req_path = sys.argv[1]
    try:
        req = json.loads(Path(req_path).read_text(encoding="utf-8-sig"))
        handle_convert(req)
    except Exception as exc:
        fail(str(exc), traceback.format_exc())


if __name__ == "__main__":
    main()
