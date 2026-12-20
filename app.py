"""DokuKonverter - aplikasi konversi & kompres dokumen (berjalan lokal di komputer Anda)."""
import shutil
import tempfile
import threading
import traceback
import webbrowser
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file, after_this_request
from werkzeug.utils import secure_filename

import converters as C

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 500 * 1024 * 1024  # 500 MB

# nama alat -> (ekstensi yang diterima, banyak file?, fungsi)
TOOLS = {
    "pdf-word":      ({".pdf"}, False, lambda f, o, opt: C.pdf_to_word(f[0], o)),
    "office-pdf":    (C.OFFICE_EXT, False, lambda f, o, opt: C.office_to_pdf(f[0], o)),
    "pdf-gambar":    ({".pdf"}, False, lambda f, o, opt: C.pdf_to_images(f[0], o, opt.get("format", "png"))),
    "gambar-pdf":    (C.IMAGE_EXT, True, lambda f, o, opt: C.images_to_pdf(f, o)),
    "gabung-pdf":    ({".pdf"} | C.IMAGE_EXT, True, lambda f, o, opt: C.merge_pdfs(f, o)),
    "pisah-pdf":     ({".pdf"}, False, lambda f, o, opt: C.split_pdf(f[0], o)),
    "pdf-teks":      ({".pdf"}, False, lambda f, o, opt: C.pdf_to_text(f[0], o)),
    "kompres-pdf":   ({".pdf"}, False, lambda f, o, opt: C.compress_pdf(f[0], o, opt.get("level", "sedang"))),
    "kompres-gambar": (C.IMAGE_EXT, False, lambda f, o, opt: C.compress_image(f[0], o, opt.get("level", "sedang"))),
    "kompres-office": ({".docx", ".xlsx", ".pptx"}, False, lambda f, o, opt: C.compress_office(f[0], o, opt.get("level", "sedang"))),
    # --- kantor & admin
    "pdf-excel":     ({".pdf"}, False, lambda f, o, opt: C.pdf_to_excel(f[0], o)),
    "watermark":     ({".pdf"}, False, lambda f, o, opt: C.watermark_pdf(f[0], o, opt.get("text"), opt.get("opacity"), opt.get("color"))),
    "nomor-halaman": ({".pdf"}, False, lambda f, o, opt: C.page_numbers_pdf(f[0], o, opt.get("posisi", "bawah-tengah"), opt.get("gaya", "angka"), opt.get("mulai", "1"))),
    "putar-pdf":     ({".pdf"}, False, lambda f, o, opt: C.rotate_pdf(f[0], o, opt.get("sudut", "90"), opt.get("halaman", ""))),
    "pilih-halaman": ({".pdf"}, False, lambda f, o, opt: C.select_pages_pdf(f[0], o, opt.get("mode", "ambil"), opt.get("halaman", ""))),
    "kunci-pdf":     ({".pdf"}, False, lambda f, o, opt: C.protect_pdf(f[0], o, opt.get("password", ""))),
    "buka-pdf":      ({".pdf"}, False, lambda f, o, opt: C.unlock_pdf(f[0], o, opt.get("password", ""))),
    # --- foto & gambar
    "hapus-bg":      (C.IMAGE_EXT, True, lambda f, o, opt: C.batch(C.remove_background, f, o, "foto_tanpa_bg",
                         latar=opt.get("latar", "transparan"), warna=opt.get("warna", "#ffffff"), ukuran=opt.get("ukuran", "asli"))),
    "ubah-ukuran":   (C.IMAGE_EXT, True, lambda f, o, opt: C.batch(C.resize_image, f, o, "gambar_diubah_ukuran",
                         mode=opt.get("mode", "persen"), nilai=opt.get("nilai", "50"))),
    "ubah-format":   (C.IMAGE_EXT, True, lambda f, o, opt: C.batch(C.convert_image, f, o, "gambar_format_baru",
                         format=opt.get("format", "jpg"))),
    # --- fitur lanjutan
    "ocr":           ({".pdf"} | C.IMAGE_EXT, False, lambda f, o, opt: C.ocr(f[0], o, opt.get("hasil", "word"))),
    "tanda-tangan":  ({".pdf"}, False, lambda f, o, opt: C.sign_pdf(f[0], o, opt.get("ttd"), opt.get("x", "0.65"), opt.get("y", "0.8"),
                         opt.get("w", "0.25"), opt.get("halaman_ttd", "terakhir") if opt.get("halaman_ttd") != "pilih" else opt.get("halaman", ""),
                         opt.get("hapus_putih", "ya"))),
    "scan-dokumen":  (C.IMAGE_EXT, True, lambda f, o, opt: C.scan_photos(f, o, opt.get("mode", "hitam-putih"), opt.get("potong", "ya"), opt.get("hasil", "pdf"))),
    "surat-massal":  ({".docx"}, False, lambda f, o, opt: C.mail_merge(f[0], o, opt.get("data"), opt.get("hasil", "pdf-gabung"))),
    "pdf-ppt":       ({".pdf"}, False, lambda f, o, opt: C.pdf_to_ppt(f[0], o)),
    "qr-code":       (set(), False, lambda f, o, opt: C.make_qr(o, opt.get("jenis", "teks"), opt.get("isi", ""), opt.get("ssid", ""),
                         opt.get("sandi", ""), opt.get("warna", "#000000"), opt.get("logo"), opt.get("ukuran", "1000"))),
}
NO_FILE_TOOLS = {"qr-code"}
# file tambahan (nama field -> ekstensi yang diterima)
EXTRA_FILES = {"ttd": C.IMAGE_EXT, "data": {".xlsx", ".csv"}, "logo": C.IMAGE_EXT}


@app.post("/api/preview")
def preview():
    up = request.files.get("file")
    if not up:
        return jsonify(error="Tidak ada file."), 400
    with tempfile.TemporaryDirectory() as d:
        p = Path(d) / "x.pdf"
        up.save(p)
        try:
            png, n, ratio = C.pdf_preview(p, int(request.form.get("page", 1)))
        except C.ConversionError as e:
            return jsonify(error=str(e)), 400
        except Exception as e:
            return jsonify(error=f"Tidak bisa membuka PDF: {e}"), 400
    resp = app.response_class(png, mimetype="image/png")
    resp.headers["X-Pages"] = str(n)
    return resp


@app.get("/api/contoh-surat-massal")
def contoh_surat():
    work = Path(tempfile.mkdtemp(prefix="doku_"))
    dst = C.merge_template(work)

    @after_this_request
    def cleanup(resp):
        resp.call_on_close(lambda: shutil.rmtree(work, ignore_errors=True))
        return resp
    return send_file(dst, as_attachment=True, download_name=dst.name)


@app.get("/")
def index():
    # dikirim apa adanya (bukan template Jinja) agar teks {{nama}} di halaman tidak hilang
    resp = send_file(Path(__file__).parent / "templates" / "index.html", mimetype="text/html")
    resp.headers["Cache-Control"] = "no-store"
    return resp


@app.post("/api/<tool>")
def process(tool):
    if tool not in TOOLS:
        return jsonify(error="Alat tidak dikenal."), 404
    allowed, multi, fn = TOOLS[tool]
    uploads = [u for u in request.files.getlist("files") if u.filename]
    if not uploads and tool not in NO_FILE_TOOLS:
        return jsonify(error="Pilih file terlebih dahulu."), 400
    if not multi:
        uploads = uploads[:1]

    work = Path(tempfile.mkdtemp(prefix="doku_"))
    in_dir, out_dir = work / "in", work / "out"
    in_dir.mkdir(); out_dir.mkdir()
    try:
        paths, total_in = [], 0
        for i, up in enumerate(uploads):
            ext = Path(up.filename).suffix.lower()
            if ext not in allowed:
                return jsonify(error=f"Format {ext or '(tanpa ekstensi)'} tidak didukung untuk alat ini."), 400
            stem = secure_filename(Path(up.filename).stem) or f"file{i + 1}"
            sub = in_dir / f"{i:03d}"; sub.mkdir()
            p = sub / f"{stem}{ext}"
            up.save(p)
            total_in += p.stat().st_size
            paths.append(p)
        opt = request.form.to_dict()
        for key, exts in EXTRA_FILES.items():
            up = request.files.get(key)
            if up and up.filename:
                ext = Path(up.filename).suffix.lower()
                if ext not in exts:
                    return jsonify(error=f"Format {ext} tidak didukung untuk file tambahan ini."), 400
                ep = work / f"extra_{key}{ext}"
                up.save(ep)
                opt[key] = ep
        result = fn(paths, out_dir, opt)
    except C.ConversionError as e:
        shutil.rmtree(work, ignore_errors=True)
        return jsonify(error=str(e)), 400
    except Exception as e:
        traceback.print_exc()
        shutil.rmtree(work, ignore_errors=True)
        return jsonify(error=f"Gagal memproses file: {e}"), 500

    @after_this_request
    def cleanup(resp):
        resp.call_on_close(lambda: shutil.rmtree(work, ignore_errors=True))
        return resp

    resp = send_file(result, as_attachment=True, download_name=result.name)
    resp.headers["X-Size-In"] = str(total_in)
    resp.headers["X-Size-Out"] = str(result.stat().st_size)
    resp.headers["Access-Control-Expose-Headers"] = "X-Size-In, X-Size-Out, Content-Disposition"
    return resp


@app.errorhandler(413)
def too_large(_):
    return jsonify(error="File terlalu besar (maksimal 500 MB)."), 413


# ------------------------------------------------------------------ mode desktop
_last_ping = [0.0]


@app.get("/api/ping")
def ping():
    import time
    _last_ping[0] = time.time()
    return jsonify(ok=True, app="DokuKonverter")


def _data_dir() -> Path:
    import os
    base = Path(os.environ.get("LOCALAPPDATA") or Path.home() / ".local" / "share")
    d = base / "DokuKonverter"
    d.mkdir(parents=True, exist_ok=True)
    return d


def _find_app_browser():
    """Cari Edge/Chrome untuk membuka aplikasi di jendela sendiri (mode --app)."""
    import os
    cands = []
    for env in ("PROGRAMFILES(X86)", "PROGRAMFILES", "LOCALAPPDATA"):
        root = os.environ.get(env)
        if root:
            cands += [Path(root) / "Microsoft/Edge/Application/msedge.exe",
                      Path(root) / "Google/Chrome/Application/chrome.exe"]
    for c in cands:
        if c.is_file():
            return str(c)
    for name in ("msedge", "google-chrome", "chromium", "chrome"):
        p = shutil.which(name)
        if p:
            return p
    return None


def _port_in_use(port):
    import socket
    with socket.socket() as s:
        s.settimeout(0.5)
        return s.connect_ex(("127.0.0.1", port)) == 0


def run_desktop(port=5050):
    import os
    import subprocess
    import sys
    import time
    import urllib.request
    url = f"http://127.0.0.1:{port}"
    if sys.stdout is None or getattr(sys, "frozen", False) or "--desktop" in sys.argv:
        log = open(_data_dir() / "log.txt", "w", encoding="utf-8", buffering=1)
        sys.stdout = sys.stderr = log

    already = False
    if _port_in_use(port):
        try:
            already = b"DokuKonverter" in urllib.request.urlopen(url + "/api/ping", timeout=2).read()
        except Exception:
            already = False
        if not already:
            port = 5051 + (os.getpid() % 900)  # port lain jika 5050 dipakai program lain
            url = f"http://127.0.0.1:{port}"

    if not already:
        from waitress import serve
        threading.Thread(target=lambda: serve(app, host="127.0.0.1", port=port, threads=6),
                         daemon=True).start()
        for _ in range(100):
            if _port_in_use(port):
                break
            time.sleep(0.1)

    browser = _find_app_browser()
    proc = None
    if browser:
        profile = _data_dir() / "jendela"
        args = [browser, f"--app={url}", f"--user-data-dir={profile}", "--no-first-run",
                "--no-default-browser-check", "--window-size=1280,860", "--disable-features=Translate"]
        flags = 0x08000000 if os.name == "nt" else 0  # CREATE_NO_WINDOW
        try:
            proc = subprocess.Popen(args, creationflags=flags)
        except Exception:
            proc = None
    if proc is None:
        webbrowser.open(url)

    if already:
        return
    if proc is not None:
        proc.wait()  # jendela ditutup -> aplikasi berhenti
        # Edge kadang menyerahkan ke proses lain; tunggu selama halaman masih aktif
        while time.time() - _last_ping[0] < 20:
            time.sleep(5)
    else:
        # mode browser biasa: berhenti jika halaman tidak aktif > 3 menit
        while True:
            time.sleep(10)
            if _last_ping[0] and time.time() - _last_ping[0] > 180:
                break
    os._exit(0)


if __name__ == "__main__":
    import sys
    if "--desktop" in sys.argv:
        run_desktop()
        raise SystemExit
    port = 5050
    url = f"http://127.0.0.1:{port}"
    print(f"\n  DokuKonverter berjalan di {url}\n  Tutup jendela ini untuk menghentikan aplikasi.\n")
    threading.Timer(1.2, lambda: webbrowser.open(url)).start()
    from waitress import serve
    serve(app, host="127.0.0.1", port=port, threads=4)
