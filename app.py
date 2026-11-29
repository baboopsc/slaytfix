import io
import os
import shutil
import subprocess
import tempfile
import threading
import uuid
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file

from splitter import split_animations

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 100 * 1024 * 1024  # 100 MB

ALLOWED = {".pptx", ".ppt", ".ppsx", ".pps", ".odp"}
SOFFICE = (
    shutil.which("soffice")
    or next((p for p in [r"C:\Program Files\LibreOffice\program\soffice.exe",
                         "/Applications/LibreOffice.app/Contents/MacOS/soffice"]
             if os.path.exists(p)), "soffice")
)
TIMEOUT = 240  # saniye

# LibreOffice cok RAM yiyor; ayni anda tek donusum yapalim
convert_lock = threading.Lock()


def run_soffice(src: Path, fmt: str, outdir: Path) -> Path:
    profile = Path(tempfile.gettempdir()) / f"lo_profile_{uuid.uuid4().hex}"
    try:
        subprocess.run(
            [
                SOFFICE,
                "-env:UserInstallation=" + profile.as_uri(),
                "--headless", "--norestore", "--nologo",
                "--convert-to", fmt,
                "--outdir", str(outdir),
                str(src),
            ],
            check=True, timeout=TIMEOUT,
            stdout=subprocess.DEVNULL, stderr=subprocess.PIPE,
        )
    finally:
        shutil.rmtree(profile, ignore_errors=True)

    out = outdir / (src.stem + "." + fmt.split(":")[0])
    if not out.exists():
        raise RuntimeError("Donusturme cikti uretmedi.")
    return out


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/health")
def health():
    return {"ok": True}


@app.post("/convert")
def convert():
    up = request.files.get("file")
    if not up or not up.filename:
        return jsonify(error="Dosya seçilmedi."), 400

    ext = Path(up.filename).suffix.lower()
    if ext not in ALLOWED:
        return jsonify(error="Sadece PowerPoint dosyaları (.pptx, .ppt) yüklenebilir."), 400

    split = request.form.get("split", "1") == "1"
    pdf_name = Path(up.filename).stem + ".pdf"

    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        src = tmp / f"sunum{ext}"   # kullanicinin dosya adini diskte kullanmiyoruz
        up.save(src)

        try:
            with convert_lock:
                # Eski formatlari once pptx'e cevir
                if ext != ".pptx" and split:
                    conv_dir = tmp / "pptx"
                    conv_dir.mkdir()
                    src = run_soffice(src, "pptx", conv_dir)

                if split:
                    new_bytes, added = split_animations(src.read_bytes())
                    src = tmp / "bolunmus.pptx"
                    src.write_bytes(new_bytes)
                else:
                    added = 0

                out_dir = tmp / "out"
                out_dir.mkdir()
                pdf = run_soffice(src, "pdf:impress_pdf_Export", out_dir)
        except subprocess.TimeoutExpired:
            return jsonify(error="Dosya çok büyük, dönüştürme zaman aşımına uğradı."), 504
        except Exception as e:  # noqa: BLE001
            app.logger.exception("Donusturme hatasi: %s", e)
            return jsonify(error="Dosya dönüştürülemedi. Bozuk ya da şifreli olabilir."), 500

        data = pdf.read_bytes()

    resp = send_file(
        io.BytesIO(data),
        mimetype="application/pdf",
        as_attachment=True,
        download_name=pdf_name,
    )
    resp.headers["X-Added-Pages"] = str(added)
    return resp


@app.errorhandler(413)
def too_large(_):
    return jsonify(error="Dosya 100 MB'tan büyük olamaz."), 413


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)
