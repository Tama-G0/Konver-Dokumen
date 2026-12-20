"""Fungsi-fungsi konversi dan kompresi dokumen."""
import io
import os
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

import pymupdf
from PIL import Image

# Tingkat kompresi: (dpi target gambar, kualitas JPEG)
COMPRESS_LEVELS = {
    "rendah": (200, 85),   # ukuran turun sedikit, kualitas hampir sama
    "sedang": (150, 70),   # seimbang (direkomendasikan)
    "tinggi": (96, 50),    # ukuran paling kecil, kualitas gambar turun
}

OFFICE_EXT = {".doc", ".docx", ".odt", ".rtf", ".xls", ".xlsx", ".ods",
              ".ppt", ".pptx", ".odp"}
IMAGE_EXT = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tif", ".tiff", ".webp"}


class ConversionError(Exception):
    pass


# ---------------------------------------------------------------- PDF -> Word
def pdf_to_word(src: Path, out_dir: Path) -> Path:
    from pdf2docx import Converter
    dst = out_dir / (src.stem + ".docx")
    cv = Converter(str(src))
    try:
        cv.convert(str(dst))
    finally:
        cv.close()
    return dst


# ------------------------------------------------------- Office (Word dll) -> PDF
def _find_soffice():
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/Applications/LibreOffice.app/Contents/MacOS/soffice"):
        if os.path.exists(p):
            return p
    return None


def _office_com_to_pdf(src: Path, dst: Path) -> bool:
    """Pakai Microsoft Office (Windows) lewat COM. Return True jika berhasil."""
    if sys.platform != "win32":
        return False
    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return False
    ext = src.suffix.lower()
    pythoncom.CoInitialize()
    try:
        if ext in {".doc", ".docx", ".odt", ".rtf"}:
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False
            app.DisplayAlerts = 0
            try:
                doc = app.Documents.Open(str(src), ReadOnly=True)
                doc.SaveAs(str(dst), FileFormat=17)  # wdFormatPDF
                doc.Close(False)
            finally:
                app.Quit()
        elif ext in {".xls", ".xlsx", ".ods"}:
            app = win32com.client.DispatchEx("Excel.Application")
            app.Visible = False
            app.DisplayAlerts = False
            try:
                wb = app.Workbooks.Open(str(src), ReadOnly=True)
                wb.ExportAsFixedFormat(0, str(dst))  # xlTypePDF
                wb.Close(False)
            finally:
                app.Quit()
        elif ext in {".ppt", ".pptx", ".odp"}:
            app = win32com.client.DispatchEx("PowerPoint.Application")
            try:
                pres = app.Presentations.Open(str(src), ReadOnly=True, WithWindow=False)
                pres.SaveAs(str(dst), 32)  # ppSaveAsPDF
                pres.Close()
            finally:
                app.Quit()
        else:
            return False
        return dst.exists()
    except Exception:
        return False
    finally:
        pythoncom.CoUninitialize()


def office_to_pdf(src: Path, out_dir: Path) -> Path:
    dst = out_dir / (src.stem + ".pdf")
    if _office_com_to_pdf(src.resolve(), dst.resolve()):
        return dst
    soffice = _find_soffice()
    if not soffice:
        raise ConversionError(
            "Untuk mengubah Word/Excel/PowerPoint ke PDF dibutuhkan Microsoft Office "
            "atau LibreOffice (gratis: https://www.libreoffice.org/download/).")
    with tempfile.TemporaryDirectory() as profile:
        cmd = [soffice, f"-env:UserInstallation=file:///{Path(profile).as_posix().lstrip('/')}",
               "--headless", "--convert-to", "pdf", "--outdir", str(out_dir), str(src)]
        subprocess.run(cmd, capture_output=True, timeout=300)
    if not dst.exists():
        raise ConversionError("LibreOffice gagal mengonversi file ini.")
    return dst


# ---------------------------------------------------------- PDF <-> gambar
def pdf_to_images(src: Path, out_dir: Path, fmt="png", dpi=150) -> Path:
    doc = pymupdf.open(src)
    dst = out_dir / (src.stem + "_gambar.zip")
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zf:
        for i, page in enumerate(doc, 1):
            pix = page.get_pixmap(dpi=dpi)
            if fmt == "jpg":
                img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                buf = io.BytesIO()
                img.save(buf, "JPEG", quality=90)
                data = buf.getvalue()
            else:
                data = pix.tobytes("png")
            zf.writestr(f"{src.stem}_hal{i:03d}.{fmt}", data)
    doc.close()
    return dst


def images_to_pdf(srcs: list[Path], out_dir: Path, name="gabungan_gambar") -> Path:
    out = pymupdf.open()
    for s in srcs:
        img = Image.open(s)
        img = img.convert("RGB")
        buf = io.BytesIO()
        img.save(buf, "JPEG", quality=92)
        w, h = img.size
        page = out.new_page(width=w * 72 / 96, height=h * 72 / 96)
        page.insert_image(page.rect, stream=buf.getvalue())
    dst = out_dir / f"{name}.pdf"
    out.save(dst, garbage=3, deflate=True)
    out.close()
    return dst


# ---------------------------------------------------------- Gabung / pisah PDF
def merge_pdfs(srcs: list[Path], out_dir: Path) -> Path:
    out = pymupdf.open()
    for s in srcs:
        if s.suffix.lower() in IMAGE_EXT:
            img_doc = pymupdf.open(s)
            out.insert_pdf(pymupdf.open("pdf", img_doc.convert_to_pdf()))
        else:
            with pymupdf.open(s) as d:
                out.insert_pdf(d)
    dst = out_dir / "gabungan.pdf"
    out.save(dst, garbage=3, deflate=True)
    out.close()
    return dst


def split_pdf(src: Path, out_dir: Path) -> Path:
    doc = pymupdf.open(src)
    dst = out_dir / (src.stem + "_per_halaman.zip")
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zf:
        for i in range(doc.page_count):
            one = pymupdf.open()
            one.insert_pdf(doc, from_page=i, to_page=i)
            zf.writestr(f"{src.stem}_hal{i + 1:03d}.pdf", one.tobytes(garbage=3, deflate=True))
            one.close()
    doc.close()
    return dst


# -------------------------------------------------------------- PDF -> teks
def pdf_to_text(src: Path, out_dir: Path) -> Path:
    doc = pymupdf.open(src)
    text = "\n\n".join(p.get_text() for p in doc)
    doc.close()
    dst = out_dir / (src.stem + ".txt")
    dst.write_text(text, encoding="utf-8")
    return dst


# ---------------------------------------------------------------- Kompresi
def compress_pdf(src: Path, out_dir: Path, level="sedang") -> Path:
    dpi, quality = COMPRESS_LEVELS[level]
    doc = pymupdf.open(src)
    try:
        doc.rewrite_images(dpi_threshold=dpi + 10, dpi_target=dpi, quality=quality,
                           lossy=True, lossless=True, bitonal=True, color=True, gray=True)
    except Exception:
        pass  # PDF tanpa gambar / gambar tak didukung: tetap lanjut bersihkan struktur
    try:
        doc.subset_fonts()
    except Exception:
        pass
    dst = out_dir / (src.stem + "_kompres.pdf")
    doc.ez_save(dst, garbage=4, clean=True, deflate=True, use_objstms=1)
    doc.close()
    return _keep_smaller(src, dst)


def _compress_image_bytes(data: bytes, ext: str, level: str, max_side=None):
    _, quality = COMPRESS_LEVELS[level]
    max_side = max_side or {"rendah": 2560, "sedang": 1920, "tinggi": 1280}[level]
    img = Image.open(io.BytesIO(data))
    img.load()
    if max(img.size) > max_side:
        img.thumbnail((max_side, max_side), Image.LANCZOS)
    buf = io.BytesIO()
    ext = ext.lower()
    if ext in (".jpg", ".jpeg"):
        img.convert("RGB").save(buf, "JPEG", quality=quality, optimize=True, progressive=True)
    elif ext == ".png":
        if level == "tinggi" and img.mode in ("RGB", "RGBA", "P"):
            img = img.convert("RGBA").quantize(colors=256, method=Image.FASTOCTREE)
        img.save(buf, "PNG", optimize=True)
    elif ext == ".webp":
        img.save(buf, "WEBP", quality=quality)
    else:
        return data
    out = buf.getvalue()
    return out if len(out) < len(data) else data


def compress_image(src: Path, out_dir: Path, level="sedang") -> Path:
    ext = src.suffix.lower()
    data = src.read_bytes()
    if ext not in (".jpg", ".jpeg", ".png", ".webp"):
        # format lain (bmp/tiff/gif) -> simpan sebagai JPEG
        img = Image.open(src).convert("RGB")
        buf = io.BytesIO()
        img.save(buf, "JPEG")
        data, ext = buf.getvalue(), ".jpg"
    new = _compress_image_bytes(data, ext, level)
    dst = out_dir / f"{src.stem}_kompres{ext}"
    dst.write_bytes(new)
    return dst


def compress_office(src: Path, out_dir: Path, level="sedang") -> Path:
    """Kompres docx/xlsx/pptx: perkecil gambar di dalamnya & kompres ulang zip."""
    if src.suffix.lower() not in {".docx", ".xlsx", ".pptx"}:
        raise ConversionError("Kompresi Office hanya untuk .docx, .xlsx, .pptx. "
                              "Simpan dulu file lama (.doc/.xls/.ppt) ke format baru.")
    dst = out_dir / f"{src.stem}_kompres{src.suffix}"
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED,
                                                      compresslevel=9) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            ext = Path(item.filename).suffix.lower()
            if "/media/" in item.filename and ext in (".jpg", ".jpeg", ".png"):
                try:
                    data = _compress_image_bytes(data, ext, level)
                except Exception:
                    pass
            zout.writestr(item, data, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)
    return _keep_smaller(src, dst)


def _keep_smaller(src: Path, dst: Path) -> Path:
    if dst.stat().st_size >= src.stat().st_size:
        shutil.copyfile(src, dst)  # sudah optimal, kembalikan apa adanya
    return dst


# ======================================================================
#                      FITUR KANTOR & ADMIN
# ======================================================================
def parse_pages(spec: str, total: int) -> list[int]:
    """'1-3, 5, 8-' -> indeks 0-based. Kosong / 'semua' = semua halaman."""
    spec = (spec or "").strip().lower()
    if spec in ("", "semua", "all"):
        return list(range(total))
    out = []
    for part in spec.replace(" ", "").split(","):
        if not part:
            continue
        try:
            if "-" in part:
                a, b = part.split("-", 1)
                a = int(a) if a else 1
                b = int(b) if b else total
                out.extend(range(a, b + 1))
            else:
                out.append(int(part))
        except ValueError:
            raise ConversionError(f"Format halaman '{part}' tidak dikenali. Contoh: 1-3, 5, 8")
    bad = [n for n in out if n < 1 or n > total]
    if bad:
        raise ConversionError(f"Halaman {bad[0]} tidak ada. PDF ini hanya {total} halaman.")
    seen, res = set(), []
    for n in out:
        if n not in seen:
            seen.add(n); res.append(n - 1)
    return res


def _open_pdf(src: Path):
    doc = pymupdf.open(src)
    if doc.needs_pass:
        raise ConversionError("PDF ini terkunci password. Buka dulu dengan alat 'Buka Kunci PDF'.")
    return doc


def _hex_rgb(h: str, default=(0, 0, 0)):
    h = (h or "").lstrip("#")
    try:
        return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))
    except Exception:
        return default


def watermark_pdf(src: Path, out_dir: Path, text="RAHASIA", opacity="0.15", color="#c0392b") -> Path:
    text = (text or "RAHASIA").strip()
    op = max(0.05, min(1.0, float(opacity or 0.15)))
    rgb = tuple(c / 255 for c in _hex_rgb(color, (192, 57, 43)))
    doc = _open_pdf(src)
    font = pymupdf.Font("helv")
    for page in doc:
        r = page.rect
        diag = (r.width ** 2 + r.height ** 2) ** 0.5
        size = min(120, diag * 0.75 / max(1, font.text_length(text, 1)))
        tw = font.text_length(text, size)
        center = pymupdf.Point(r.width / 2, r.height / 2)
        import math
        ang = math.degrees(math.atan2(r.height, r.width))
        start = pymupdf.Point(center.x - tw / 2, center.y + size * 0.35)
        page.insert_text(start, text, fontsize=size, fontname="helv", color=rgb,
                         fill_opacity=op, stroke_opacity=op,
                         morph=(center, pymupdf.Matrix(ang)), overlay=True)
    dst = out_dir / f"{src.stem}_watermark.pdf"
    doc.save(dst, garbage=3, deflate=True)
    return dst


def page_numbers_pdf(src: Path, out_dir: Path, posisi="bawah-tengah", gaya="angka", mulai="1") -> Path:
    doc = _open_pdf(src)
    total = doc.page_count
    start = int(mulai or 1)
    for i, page in enumerate(doc):
        n = i + start
        label = {"angka": f"{n}", "halaman": f"Halaman {n}",
                 "dari": f"Halaman {n} dari {total + start - 1}"}.get(gaya, f"{n}")
        r = page.rect
        size = 10
        w = pymupdf.get_text_length(label, "helv", size)
        y = r.height - 24 if posisi.startswith("bawah") else 30
        if posisi.endswith("kanan"):
            x = r.width - 36 - w
        elif posisi.endswith("kiri"):
            x = 36
        else:
            x = (r.width - w) / 2
        page.insert_text((x, y), label, fontsize=size, fontname="helv", color=(0.2, 0.2, 0.2))
    dst = out_dir / f"{src.stem}_bernomor.pdf"
    doc.save(dst, garbage=3, deflate=True)
    return dst


def rotate_pdf(src: Path, out_dir: Path, sudut="90", halaman="") -> Path:
    doc = _open_pdf(src)
    for i in parse_pages(halaman, doc.page_count):
        p = doc[i]
        p.set_rotation((p.rotation + int(sudut)) % 360)
    dst = out_dir / f"{src.stem}_diputar.pdf"
    doc.save(dst, garbage=3, deflate=True)
    return dst


def select_pages_pdf(src: Path, out_dir: Path, mode="ambil", halaman="") -> Path:
    doc = _open_pdf(src)
    if not (halaman or "").strip():
        raise ConversionError("Isi nomor halaman terlebih dahulu, misalnya 1-3, 5")
    pages = parse_pages(halaman, doc.page_count)
    if mode == "hapus":
        keep = [i for i in range(doc.page_count) if i not in set(pages)]
        if not keep:
            raise ConversionError("Tidak bisa menghapus semua halaman.")
    else:
        keep = pages
    doc.select(keep)
    dst = out_dir / f"{src.stem}_{'dipilih' if mode != 'hapus' else 'dikurangi'}.pdf"
    doc.save(dst, garbage=4, deflate=True)
    return dst


def protect_pdf(src: Path, out_dir: Path, password="") -> Path:
    if not password:
        raise ConversionError("Isi password terlebih dahulu.")
    doc = _open_pdf(src)
    dst = out_dir / f"{src.stem}_terkunci.pdf"
    perm = pymupdf.PDF_PERM_PRINT | pymupdf.PDF_PERM_COPY | pymupdf.PDF_PERM_ACCESSIBILITY
    doc.save(dst, encryption=pymupdf.PDF_ENCRYPT_AES_256, user_pw=password,
             owner_pw=password, permissions=perm, garbage=3, deflate=True)
    return dst


def unlock_pdf(src: Path, out_dir: Path, password="") -> Path:
    doc = pymupdf.open(src)
    if doc.needs_pass and not doc.authenticate(password or ""):
        raise ConversionError("Password salah.")
    dst = out_dir / f"{src.stem}_terbuka.pdf"
    doc.save(dst, encryption=pymupdf.PDF_ENCRYPT_NONE, garbage=3, deflate=True)
    return dst


def pdf_to_excel(src: Path, out_dir: Path) -> Path:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    doc = _open_pdf(src)
    wb = Workbook()
    wb.remove(wb.active)
    count = 0
    for pno, page in enumerate(doc, 1):
        try:
            tabs = page.find_tables()
        except Exception:
            continue
        for t_i, tab in enumerate(tabs.tables, 1):
            rows = tab.extract()
            if not rows:
                continue
            count += 1
            ws = wb.create_sheet(f"Hal{pno}_Tabel{t_i}"[:31])
            for r_i, row in enumerate(rows, 1):
                for c_i, val in enumerate(row, 1):
                    val = (val or "").replace("\n", " ").strip()
                    num = val.replace(".", "").replace(",", ".") if val.count(",") == 1 else val.replace(",", "")
                    try:
                        cellval = float(num) if num and any(ch.isdigit() for ch in num) and not val.startswith("0") else val
                    except ValueError:
                        cellval = val
                    cell = ws.cell(r_i, c_i, cellval)
                    if r_i == 1:
                        cell.font = Font(bold=True)
            for col in ws.columns:
                width = max(len(str(c.value or "")) for c in col)
                ws.column_dimensions[col[0].column_letter].width = min(60, max(8, width + 2))
    if not count:
        raise ConversionError("Tidak ditemukan tabel di PDF ini. Fitur ini butuh PDF yang tabelnya "
                              "punya garis/kolom jelas (bukan hasil scan).")
    dst = out_dir / f"{src.stem}.xlsx"
    wb.save(dst)
    return dst


# ---------------------------------------------------------------- Gambar
def resize_image(src: Path, out_dir: Path, mode="persen", nilai="50") -> Path:
    img = Image.open(src)
    w, h = img.size
    try:
        v = float(nilai)
    except ValueError:
        raise ConversionError("Isi angka ukuran yang benar.")
    if v <= 0:
        raise ConversionError("Ukuran harus lebih dari 0.")
    if mode == "lebar":
        nw, nh = int(v), int(h * v / w)
    else:
        nw, nh = int(w * v / 100), int(h * v / 100)
    img = img.resize((max(1, nw), max(1, nh)), Image.LANCZOS)
    ext = src.suffix.lower()
    if ext in (".jpg", ".jpeg"):
        img = img.convert("RGB")
    dst = out_dir / f"{src.stem}_{nw}x{nh}{ext}"
    img.save(dst, quality=92) if ext in (".jpg", ".jpeg", ".webp") else img.save(dst)
    return dst


def convert_image(src: Path, out_dir: Path, format="jpg") -> Path:
    img = Image.open(src)
    fmt = {"jpg": "JPEG", "png": "PNG", "webp": "WEBP"}.get(format, "JPEG")
    if fmt == "JPEG" and img.mode in ("RGBA", "LA", "P"):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, "white")
        bg.paste(img, mask=img.split()[-1])
        img = bg
    dst = out_dir / f"{src.stem}.{format}"
    img.save(dst, fmt, quality=92) if fmt != "PNG" else img.save(dst, fmt, optimize=True)
    return dst


# --------------------------------------------------- Hapus / ganti background
BG_COLORS = {"merah": (219, 21, 20), "biru": (16, 82, 166), "putih": (255, 255, 255),
             "abu": (200, 200, 200)}
PAS_FOTO = {"2x3": (2, 3), "3x4": (3, 4), "4x6": (4, 6)}  # cm
_BG_SESSION = None
BG_MODEL = "isnet-general-use.onnx"
BG_MODEL_URL = "https://github.com/danielgatis/rembg/releases/download/v0.0.0/isnet-general-use.onnx"


def _bg_model_path() -> Path:
    candidates = [Path(os.environ.get("DOKU_MODELS", "")) / BG_MODEL,
                  Path(__file__).resolve().parent / "models" / BG_MODEL,
                  Path.home() / ".u2net" / BG_MODEL]
    for c in candidates:
        if c.is_file() and c.stat().st_size > 1_000_000:
            return c
    # tidak ada model lokal -> unduh sekali (hanya versi non-offline)
    dst = Path.home() / ".u2net" / BG_MODEL
    dst.parent.mkdir(parents=True, exist_ok=True)
    import urllib.request
    try:
        tmp = dst.with_suffix(".part")
        urllib.request.urlretrieve(BG_MODEL_URL, tmp)
        tmp.replace(dst)
    except Exception as e:
        raise ConversionError(f"Model AI untuk hapus background tidak ditemukan dan gagal diunduh: {e}")
    return dst


def _bg_session():
    global _BG_SESSION
    if _BG_SESSION is None:
        import onnxruntime as ort
        _BG_SESSION = ort.InferenceSession(str(_bg_model_path()), providers=["CPUExecutionProvider"])
    return _BG_SESSION


def _remove_bg(img: Image.Image) -> Image.Image:
    """Hapus background dengan model IS-Net (DIS). Return RGBA."""
    import numpy as np
    sess = _bg_session()
    im = img.convert("RGB").resize((1024, 1024), Image.LANCZOS)
    a = np.array(im).astype(np.float32)
    a = a / max(a.max(), 1e-6) - 0.5
    inp = a.transpose(2, 0, 1)[None].astype(np.float32)
    pred = sess.run(None, {sess.get_inputs()[0].name: inp})[0][:, 0, :, :]
    mi, ma = pred.min(), pred.max()
    pred = (pred - mi) / max(ma - mi, 1e-6)
    mask = Image.fromarray((pred.squeeze() * 255).astype("uint8"), "L").resize(img.size, Image.LANCZOS)
    # haluskan tepi & buang noise kecil
    import cv2
    m = np.array(mask)
    m = cv2.morphologyEx(m, cv2.MORPH_OPEN, cv2.getStructuringElement(cv2.MORPH_ELLIPSE, (3, 3)))
    m = cv2.GaussianBlur(m, (3, 3), 0)
    out = img.convert("RGBA")
    out.putalpha(Image.fromarray(m, "L"))
    return out


def _crop_pas_foto(img: Image.Image, size_key: str) -> Image.Image:
    wcm, hcm = PAS_FOTO[size_key]
    target_w, target_h = round(wcm / 2.54 * 300), round(hcm / 2.54 * 300)
    bbox = img.getchannel("A").point(lambda a: 255 if a > 40 else 0).getbbox() or (0, 0, *img.size)
    x0, y0, x1, y1 = bbox
    subj_w = x1 - x0
    ratio = wcm / hcm
    # lebar crop ~1.15x lebar subjek (kepala+bahu), ruang ~8% di atas kepala
    crop_w = min(img.width, max(subj_w * 1.15, 50))
    crop_h = crop_w / ratio
    top = y0 - crop_h * 0.08
    if top + crop_h > img.height:  # jangan sampai bagian bawah kosong
        crop_h = img.height - top
        crop_w = crop_h * ratio
    cx = (x0 + x1) / 2
    left = cx - crop_w / 2
    box = (int(left), int(top), int(left + crop_w), int(top + crop_h))
    canvas = Image.new("RGBA", (box[2] - box[0], box[3] - box[1]), (0, 0, 0, 0))
    canvas.paste(img, (-box[0], -box[1]))
    return canvas.resize((target_w, target_h), Image.LANCZOS)


def remove_background(src: Path, out_dir: Path, latar="transparan", warna="#ffffff",
                      ukuran="asli") -> Path:
    img = Image.open(src)
    from PIL import ImageOps
    img = ImageOps.exif_transpose(img).convert("RGB")
    cut = _remove_bg(img)
    if ukuran in PAS_FOTO:
        cut = _crop_pas_foto(cut, ukuran)
    if latar == "transparan":
        dst = out_dir / f"{src.stem}_tanpa_bg.png"
        cut.save(dst, optimize=True)
        return dst
    rgb = BG_COLORS.get(latar) or _hex_rgb(warna, (255, 255, 255))
    bg = Image.new("RGB", cut.size, rgb)
    bg.paste(cut, mask=cut.getchannel("A"))
    suffix = f"_{ukuran}" if ukuran in PAS_FOTO else ""
    dst = out_dir / f"{src.stem}_bg_{latar}{suffix}.jpg"
    bg.save(dst, "JPEG", quality=95, dpi=(300, 300))
    return dst


def batch(fn, srcs: list[Path], out_dir: Path, zip_name: str, **kw) -> Path:
    """Jalankan fn untuk banyak file; 1 file -> file langsung, >1 -> ZIP."""
    results = [fn(s, out_dir, **kw) for s in srcs]
    if len(results) == 1:
        return results[0]
    dst = out_dir / f"{zip_name}.zip"
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zf:
        for r in results:
            zf.write(r, r.name)
    return dst


# ======================================================================
#                 FITUR LANJUTAN: OCR, TTD, SCAN, SURAT MASSAL, PPT, QR
# ======================================================================
_OCR = None


def _ocr_engine():
    global _OCR
    if _OCR is None:
        import logging
        from rapidocr import RapidOCR
        logging.getLogger("RapidOCR").setLevel(logging.WARNING)
        _OCR = RapidOCR()
    return _OCR


def _ocr_image(img_bgr):
    """Return list of (box[4 pts], text, score), urut atas-ke-bawah."""
    res = _ocr_engine()(img_bgr)
    if res is None or res.txts is None:
        return []
    out = [(b.tolist() if hasattr(b, "tolist") else b, t, float(s))
           for b, t, s in zip(res.boxes, res.txts, res.scores) if t and t.strip()]
    return out


def _lines_to_paragraphs(items, page_h):
    """Kelompokkan baris OCR menjadi paragraf berdasarkan jarak vertikal."""
    rows = []
    for box, text, _ in items:
        ys = [p[1] for p in box]; xs = [p[0] for p in box]
        rows.append((min(ys), max(ys), min(xs), text))
    rows.sort(key=lambda r: (round(r[0] / 12), r[2]))
    # gabungkan potongan pada baris yang sama
    lines = []
    for r in rows:
        if lines and abs(r[0] - lines[-1][0]) < (r[1] - r[0]) * 0.5:
            lines[-1][3] += "  " + r[3]
        else:
            lines.append(list(r))
    paras, cur, last = [], [], None
    for y0, y1, x0, text in lines:
        h = y1 - y0
        if last is not None and (y0 - last) > h * 0.9:
            paras.append(" ".join(cur)); cur = []
        cur.append(text); last = y1
    if cur:
        paras.append(" ".join(cur))
    return paras


def _pages_as_images(src: Path, dpi=200):
    """Hasilkan (gambar BGR numpy, ukuran halaman pt atau None) dari PDF/gambar."""
    import numpy as np
    if src.suffix.lower() == ".pdf":
        doc = _open_pdf(src)
        for page in doc:
            pix = page.get_pixmap(dpi=dpi)
            arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
            arr = arr[:, :, :3][:, :, ::-1].copy()
            yield arr, page.rect, dpi
    else:
        from PIL import ImageOps
        img = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
        arr = np.array(img)[:, :, ::-1].copy()
        yield arr, None, 150


def ocr(src: Path, out_dir: Path, hasil="word") -> Path:
    pages = []
    for arr, rect, dpi in _pages_as_images(src):
        pages.append((arr, rect, dpi, _ocr_image(arr)))
    if not any(p[3] for p in pages):
        raise ConversionError("Tidak ada teks yang terbaca. Pastikan foto/scan cukup jelas dan tidak buram.")
    if hasil == "pdf":
        out = pymupdf.open()
        for arr, rect, dpi, items in pages:
            h, w = arr.shape[:2]
            scale = 72 / dpi
            page = out.new_page(width=w * scale, height=h * scale)
            import cv2
            ok, buf = cv2.imencode(".jpg", arr, [cv2.IMWRITE_JPEG_QUALITY, 80])
            page.insert_image(page.rect, stream=buf.tobytes())
            for box, text, _ in items:
                xs = [p[0] * scale for p in box]; ys = [p[1] * scale for p in box]
                r = pymupdf.Rect(min(xs), min(ys), max(xs), max(ys))
                fs = max(4, r.height * 0.8)
                tl = pymupdf.get_text_length(text, "helv", fs)
                if tl > 0:
                    fs = fs * min(1.0, r.width / tl) if tl > r.width else fs
                page.insert_text((r.x0, r.y1 - r.height * 0.2), text, fontsize=fs, fontname="helv",
                                 render_mode=3)  # teks tak terlihat, tapi bisa dicari & disalin
        dst = out_dir / f"{src.stem}_ocr.pdf"
        out.save(dst, garbage=3, deflate=True)
        return dst
    all_paras = [_lines_to_paragraphs(items, arr.shape[0]) for arr, _, _, items in pages]
    if hasil == "teks":
        dst = out_dir / f"{src.stem}_ocr.txt"
        dst.write_text("\n\n\f".join("\n\n".join(p) for p in all_paras), encoding="utf-8")
        return dst
    from docx import Document
    from docx.enum.text import WD_BREAK
    doc = Document()
    for i, paras in enumerate(all_paras):
        if i:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        for p in paras:
            doc.add_paragraph(p)
    dst = out_dir / f"{src.stem}_ocr.docx"
    doc.save(dst)
    return dst


# ------------------------------------------------------ tanda tangan & stempel
def pdf_preview(src: Path, page_no: int = 1, width: int = 700) -> tuple[bytes, int, float]:
    doc = _open_pdf(src)
    n = doc.page_count
    page = doc[max(0, min(n - 1, page_no - 1))]
    zoom = width / page.rect.width
    pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
    return pix.tobytes("png"), n, page.rect.height / page.rect.width


def _signature_png(img_path: Path, remove_white=True) -> bytes:
    img = Image.open(img_path)
    from PIL import ImageOps
    img = ImageOps.exif_transpose(img).convert("RGBA")
    if remove_white:
        import numpy as np
        a = np.array(img).astype(np.int16)
        lum = a[:, :, :3].mean(axis=2)
        # piksel terang -> transparan, gradasi halus di tepi
        alpha = np.clip((235 - lum) * 255 / 60, 0, 255)
        a[:, :, 3] = np.minimum(a[:, :, 3], alpha)
        img = Image.fromarray(a.astype("uint8"), "RGBA")
    bbox = img.getchannel("A").getbbox()
    if bbox:
        img = img.crop(bbox)
    buf = io.BytesIO()
    img.save(buf, "PNG")
    return buf.getvalue()


def sign_pdf(src: Path, out_dir: Path, ttd: Path = None, x="0.65", y="0.8", w="0.25",
             halaman="terakhir", hapus_putih="ya") -> Path:
    if not ttd:
        raise ConversionError("Pilih gambar tanda tangan / stempel terlebih dahulu.")
    doc = _open_pdf(src)
    png = _signature_png(ttd, hapus_putih == "ya")
    sig = Image.open(io.BytesIO(png))
    ratio = sig.height / sig.width
    fx, fy, fw = float(x), float(y), float(w)
    n = doc.page_count
    if halaman == "terakhir":
        targets = [n - 1]
    elif halaman == "pertama":
        targets = [0]
    elif halaman == "semua":
        targets = list(range(n))
    else:
        targets = parse_pages(halaman, n)
    for i in targets:
        page = doc[i]
        r = page.rect
        W = r.width * fw
        rect = pymupdf.Rect(r.width * fx, r.height * fy, r.width * fx + W, r.height * fy + W * ratio)
        # koordinat preview adalah tampilan (sudah dirotasi) -> ubah ke koordinat asli halaman
        rect = rect * page.derotation_matrix
        page.insert_image(rect, stream=png, overlay=True, keep_proportion=True)
    dst = out_dir / f"{src.stem}_ttd.pdf"
    doc.save(dst, garbage=3, deflate=True)
    return dst


# ------------------------------------------------------ foto dokumen -> scan
def _order_pts(pts):
    import numpy as np
    pts = pts.reshape(4, 2).astype("float32")
    s = pts.sum(1); d = np.diff(pts, axis=1).ravel()
    return np.array([pts[s.argmin()], pts[d.argmin()], pts[s.argmax()], pts[d.argmax()]], dtype="float32")


def _find_document(img):
    import cv2
    import numpy as np
    h, w = img.shape[:2]
    scale = 800 / max(h, w)
    small = cv2.resize(img, (int(w * scale), int(h * scale)))
    gray = cv2.cvtColor(small, cv2.COLOR_BGR2GRAY)
    gray = cv2.GaussianBlur(gray, (5, 5), 0)
    best = None
    for edges in (cv2.Canny(gray, 50, 150),
                  cv2.threshold(gray, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)[1]):
        edges = cv2.dilate(edges, np.ones((3, 3), np.uint8), iterations=2)
        cnts, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
        for c in sorted(cnts, key=cv2.contourArea, reverse=True)[:5]:
            if cv2.contourArea(c) < small.shape[0] * small.shape[1] * 0.2:
                break
            approx = cv2.approxPolyDP(c, 0.02 * cv2.arcLength(c, True), True)
            if len(approx) == 4:
                best = approx / scale
                break
        if best is not None:
            break
    return best


def scan_photo(src: Path, out_dir: Path, mode="hitam-putih", potong="ya") -> Path:
    import cv2
    import numpy as np
    from PIL import ImageOps
    img = ImageOps.exif_transpose(Image.open(src)).convert("RGB")
    arr = np.array(img)[:, :, ::-1].copy()
    if potong == "ya":
        quad = _find_document(arr)
        if quad is not None:
            rect = _order_pts(quad)
            (tl, tr, br, bl) = rect
            W = int(max(np.linalg.norm(br - bl), np.linalg.norm(tr - tl)))
            H = int(max(np.linalg.norm(tr - br), np.linalg.norm(tl - bl)))
            M = cv2.getPerspectiveTransform(rect, np.array([[0, 0], [W - 1, 0], [W - 1, H - 1], [0, H - 1]], dtype="float32"))
            arr = cv2.warpPerspective(arr, M, (W, H))
    if mode == "hitam-putih":
        gray = cv2.cvtColor(arr, cv2.COLOR_BGR2GRAY)
        bg = cv2.medianBlur(cv2.dilate(gray, np.ones((7, 7), np.uint8)), 21)
        norm = 255 - cv2.absdiff(gray, bg)
        norm = cv2.normalize(norm, None, 0, 255, cv2.NORM_MINMAX)
        out = cv2.adaptiveThreshold(norm, 255, cv2.ADAPTIVE_THRESH_GAUSSIAN_C, cv2.THRESH_BINARY, 31, 15)
    elif mode == "abu":
        gray = cv2.cvtColor(arr, cv2.COLOR_BGR2GRAY)
        bg = cv2.medianBlur(cv2.dilate(gray, np.ones((7, 7), np.uint8)), 21)
        out = cv2.divide(gray, bg, scale=255)
        out = cv2.normalize(out, None, 0, 255, cv2.NORM_MINMAX)
    else:  # warna dipercerah
        planes = []
        for ch in cv2.split(arr):
            bg = cv2.medianBlur(cv2.dilate(ch, np.ones((7, 7), np.uint8)), 21)
            planes.append(cv2.divide(ch, bg, scale=255))
        out = cv2.merge(planes)
    dst = out_dir / f"{src.stem}_scan.jpg"
    cv2.imwrite(str(dst), out, [cv2.IMWRITE_JPEG_QUALITY, 90])
    return dst


def scan_photos(srcs: list[Path], out_dir: Path, mode="hitam-putih", potong="ya", hasil="pdf") -> Path:
    imgs = [scan_photo(s, out_dir, mode, potong) for s in srcs]
    if hasil == "pdf":
        out = pymupdf.open()
        for p in imgs:
            im = Image.open(p)
            # anggap lebar = A4 (21 cm)
            w_pt = 595
            h_pt = w_pt * im.height / im.width
            page = out.new_page(width=w_pt, height=h_pt)
            page.insert_image(page.rect, filename=str(p))
        dst = out_dir / ("hasil_scan.pdf" if len(srcs) > 1 else f"{srcs[0].stem}_scan.pdf")
        out.save(dst, garbage=3, deflate=True)
        return dst
    if len(imgs) == 1:
        return imgs[0]
    dst = out_dir / "hasil_scan.zip"
    with zipfile.ZipFile(dst, "w") as zf:
        for p in imgs:
            zf.write(p, p.name)
    return dst


# ------------------------------------------------------ surat massal
def _replace_in_paragraph(par, data: dict):
    full = "".join(r.text for r in par.runs)
    if "{{" not in full:
        return
    import re
    new = re.sub(r"\{\{\s*([^}]+?)\s*\}\}",
                 lambda m: str(data.get(m.group(1).strip().lower(), m.group(0))), full)
    if new == full:
        return
    # pertahankan format run pertama yang memuat placeholder
    runs = par.runs
    first = next((i for i, r in enumerate(runs) if "{" in r.text), 0)
    prefix = "".join(r.text for r in runs[:first])
    runs[first].text = new[len(prefix):] if new.startswith(prefix) else new
    if not new.startswith(prefix):
        for r in runs[:first]:
            r.text = ""
    for r in runs[first + 1:]:
        r.text = ""


def _iter_paragraphs(doc):
    def walk(container):
        for p in container.paragraphs:
            yield p
        for t in getattr(container, "tables", []):
            for row in t.rows:
                for cell in row.cells:
                    yield from walk(cell)
    yield from walk(doc)
    for s in doc.sections:
        for part in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            yield from walk(part)


def _read_rows(xlsx: Path):
    ext = xlsx.suffix.lower()
    if ext == ".csv":
        import csv
        with open(xlsx, newline="", encoding="utf-8-sig") as f:
            rows = list(csv.reader(f))
    else:
        from openpyxl import load_workbook
        ws = load_workbook(xlsx, data_only=True).active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    rows = [r for r in rows if any(c not in (None, "") for c in r)]
    if len(rows) < 2:
        raise ConversionError("Excel harus punya baris judul kolom dan minimal 1 baris data.")
    head = [str(h or "").strip().lower() for h in rows[0]]

    def fmtv(v):
        if v is None:
            return ""
        import datetime
        if isinstance(v, (datetime.date, datetime.datetime)):
            bulan = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus",
                     "September", "Oktober", "November", "Desember"]
            return f"{v.day} {bulan[v.month - 1]} {v.year}"
        if isinstance(v, float) and v.is_integer():
            v = int(v)
        if isinstance(v, int) and abs(v) >= 1000:
            return f"{v:,}".replace(",", ".")
        return str(v)
    return head, [{h: fmtv(c) for h, c in zip(head, r) if h} for r in rows[1:]]


def mail_merge(src: Path, out_dir: Path, data: Path = None, hasil="pdf-gabung") -> Path:
    if not data:
        raise ConversionError("Pilih file Excel berisi data terlebih dahulu.")
    from docx import Document
    head, rows = _read_rows(data)
    tpl_text = " ".join(p.text for p in _iter_paragraphs(Document(src)))
    import re
    used = {m.strip().lower() for m in re.findall(r"\{\{\s*([^}]+?)\s*\}\}", tpl_text)}
    if not used:
        raise ConversionError("Template belum berisi penanda seperti {{nama}}. Tulis nama kolom Excel di "
                              "antara kurung kurawal ganda, misalnya {{nama}}, {{alamat}}.")
    missing = used - set(head)
    if missing:
        raise ConversionError("Kolom berikut ada di template tapi tidak ada di Excel: "
                              + ", ".join(sorted(missing)) + ". Kolom di Excel: " + ", ".join(h for h in head if h))
    word_dir = out_dir / "word"; word_dir.mkdir()
    files = []
    key = head[0]
    for i, row in enumerate(rows, 1):
        doc = Document(src)
        for p in _iter_paragraphs(doc):
            _replace_in_paragraph(p, row)
        safe = "".join(c for c in str(row.get(key, "")) if c.isalnum() or c in " -_").strip()[:60] or f"data{i}"
        f = word_dir / f"{i:03d}_{safe}.docx"
        doc.save(f)
        files.append(f)
    if hasil == "word":
        dst = out_dir / f"{src.stem}_massal_word.zip"
        with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zf:
            for f in files:
                zf.write(f, f.name)
        return dst
    pdf_dir = out_dir / "pdf"; pdf_dir.mkdir()
    pdfs = _docs_to_pdfs(files, pdf_dir)
    if hasil == "pdf-gabung":
        out = pymupdf.open()
        for p in pdfs:
            with pymupdf.open(p) as d:
                out.insert_pdf(d)
        dst = out_dir / f"{src.stem}_massal.pdf"
        out.save(dst, garbage=3, deflate=True)
        return dst
    dst = out_dir / f"{src.stem}_massal_pdf.zip"
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zf:
        for p in pdfs:
            zf.write(p, p.name)
    return dst


def _docs_to_pdfs(files: list[Path], out_dir: Path) -> list[Path]:
    """Konversi banyak docx sekaligus (sekali buka Word / LibreOffice)."""
    if sys.platform == "win32":
        try:
            import pythoncom
            import win32com.client
            pythoncom.CoInitialize()
            app = win32com.client.DispatchEx("Word.Application")
            app.Visible = False; app.DisplayAlerts = 0
            out = []
            try:
                for f in files:
                    d = app.Documents.Open(str(f.resolve()), ReadOnly=True)
                    p = (out_dir / (f.stem + ".pdf")).resolve()
                    d.SaveAs(str(p), FileFormat=17); d.Close(False)
                    out.append(p)
            finally:
                app.Quit(); pythoncom.CoUninitialize()
            return out
        except Exception:
            pass
    soffice = _find_soffice()
    if not soffice:
        raise ConversionError("Untuk hasil PDF dibutuhkan Microsoft Word atau LibreOffice. "
                              "Pilih hasil 'Word (ZIP)' jika keduanya tidak ada.")
    with tempfile.TemporaryDirectory() as profile:
        cmd = [soffice, f"-env:UserInstallation=file:///{Path(profile).as_posix().lstrip('/')}",
               "--headless", "--convert-to", "pdf", "--outdir", str(out_dir)] + [str(f) for f in files]
        subprocess.run(cmd, capture_output=True, timeout=1800)
    out = [out_dir / (f.stem + ".pdf") for f in files]
    if not all(p.exists() for p in out):
        raise ConversionError("Sebagian surat gagal diubah ke PDF.")
    return out


def merge_template(out_dir: Path) -> Path:
    """Contoh template + Excel untuk surat massal."""
    from docx import Document
    from docx.shared import Pt
    from openpyxl import Workbook
    import datetime
    d = Document()
    d.add_paragraph("Nomor   : {{nomor}}\nPerihal : Undangan Rapat")
    d.add_paragraph("Kepada Yth.\n{{nama}}\n{{jabatan}}\ndi Tempat")
    d.add_paragraph("Dengan hormat,")
    d.add_paragraph("Bersama surat ini kami mengundang Bapak/Ibu {{nama}} untuk hadir dalam rapat "
                    "koordinasi yang akan dilaksanakan pada tanggal {{tanggal}}.")
    d.add_paragraph("Atas perhatian dan kehadirannya kami ucapkan terima kasih.")
    d.add_paragraph("\nHormat kami,\n\n\n\nPimpinan")
    for p in d.paragraphs:
        for r in p.runs:
            r.font.size = Pt(12)
    wb = Workbook(); ws = wb.active; ws.title = "Data"
    ws.append(["nama", "jabatan", "nomor", "tanggal"])
    ws.append(["Budi Santoso", "Kepala Bagian Keuangan", "001/UND/XII/2026", datetime.date(2027, 1, 8)])
    ws.append(["Siti Aminah", "Staf Administrasi", "002/UND/XII/2026", datetime.date(2027, 1, 8)])
    ws.append(["Andi Wijaya", "Kepala Bagian Umum", "003/UND/XII/2026", datetime.date(2027, 1, 8)])
    for col, wdt in zip("ABCD", (22, 26, 22, 14)):
        ws.column_dimensions[col].width = wdt
    dst = out_dir / "contoh_surat_massal.zip"
    tdoc = out_dir / "contoh_template_surat.docx"; d.save(tdoc)
    txl = out_dir / "contoh_data.xlsx"; wb.save(txl)
    with zipfile.ZipFile(dst, "w") as zf:
        zf.write(tdoc, tdoc.name); zf.write(txl, txl.name)
    return dst


# ------------------------------------------------------ PDF -> PowerPoint
def pdf_to_ppt(src: Path, out_dir: Path) -> Path:
    from pptx import Presentation
    from pptx.util import Emu
    doc = _open_pdf(src)
    prs = Presentation()
    first = doc[0].rect
    prs.slide_width = Emu(int(first.width * 12700))
    prs.slide_height = Emu(int(first.height * 12700))
    blank = prs.slide_layouts[6]
    for page in doc:
        pix = page.get_pixmap(dpi=200)
        s = prs.slides.add_slide(blank)
        s.shapes.add_picture(io.BytesIO(pix.tobytes("png")), 0, 0, prs.slide_width, prs.slide_height)
        txt = page.get_text().strip()
        if txt:
            s.notes_slide.notes_text_frame.text = txt[:5000]
    dst = out_dir / f"{src.stem}.pptx"
    prs.save(dst)
    return dst


# ------------------------------------------------------ QR code
def make_qr(out_dir: Path, jenis="teks", isi="", ssid="", sandi="", warna="#000000",
            logo: Path = None, ukuran="1000") -> Path:
    import qrcode
    from qrcode.constants import ERROR_CORRECT_H, ERROR_CORRECT_M
    if jenis == "wifi":
        if not ssid:
            raise ConversionError("Isi nama WiFi (SSID).")
        esc = lambda s: "".join("\\" + c if c in '\\;,:"' else c for c in s)
        data = f"WIFI:T:{'WPA' if sandi else 'nopass'};S:{esc(ssid)};P:{esc(sandi)};;"
    elif jenis == "wa":
        num = "".join(c for c in isi if c.isdigit())
        if num.startswith("0"):
            num = "62" + num[1:]
        if not num:
            raise ConversionError("Isi nomor WhatsApp.")
        data = f"https://wa.me/{num}"
    else:
        data = (isi or "").strip()
        if not data:
            raise ConversionError("Isi teks atau link untuk QR code.")
    qr = qrcode.QRCode(error_correction=ERROR_CORRECT_H if logo else ERROR_CORRECT_M, box_size=20, border=2)
    qr.add_data(data); qr.make(fit=True)
    img = qr.make_image(fill_color=_hex_rgb(warna), back_color="white").convert("RGB")
    size = max(200, min(4000, int(ukuran or 1000)))
    img = img.resize((size, size), Image.NEAREST)
    if logo:
        lg = Image.open(logo).convert("RGBA")
        lw = size // 4
        lg.thumbnail((lw, lw), Image.LANCZOS)
        pad = Image.new("RGBA", (lg.width + 24, lg.height + 24), (255, 255, 255, 255))
        pad.paste(lg, (12, 12), lg)
        img.paste(pad, ((size - pad.width) // 2, (size - pad.height) // 2), pad)
    dst = out_dir / "qrcode.png"
    img.save(dst)
    return dst
