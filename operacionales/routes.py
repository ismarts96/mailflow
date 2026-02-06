from flask import Blueprint, request, jsonify, abort, send_file
from pathlib import Path
import tempfile, zipfile, uuid, time

from .cleaner import limpiar_operacionales

operacional_bp = Blueprint("operacional", __name__, url_prefix="/operacional")

TOKENS = {}

def prune(max_age=3600):
    now = time.time()
    for k in list(TOKENS.keys()):
        if now - TOKENS[k]["created"] > max_age:
            TOKENS.pop(k, None)

@operacional_bp.post("/upload")
def upload():
    f = request.files.get("file")
    if not f:
        return jsonify(error="No se recibió archivo"), 400

    suffix = Path(f.filename).suffix.lower()
    if suffix not in [".html", ".htm", ".zip"]:
        return jsonify(error="Archivo inválido"), 400

    token = uuid.uuid4().hex
    tmpdir = Path(tempfile.mkdtemp())
    path = tmpdir / f"input{suffix}"
    f.save(path)

    TOKENS[token] = {
        "path": path,
        "created": time.time()
    }

    return jsonify(token=token, filename=f.filename)

@operacional_bp.get("/preview")
def preview():
    token = request.args.get("token")
    prune()
    if token not in TOKENS:
        abort(400)

    path = TOKENS[token]["path"]

    if path.suffix == ".zip":
        with zipfile.ZipFile(path) as z:
            name = next(n for n in z.namelist() if n.lower().endswith(".html"))
            raw = z.read(name).decode("utf-8", errors="replace")
    else:
        raw = path.read_text(encoding="utf-8", errors="replace")

    cleaned, _ = limpiar_operacionales(raw)
    return cleaned, 200, {"Content-Type": "text/html; charset=utf-8"}

@operacional_bp.get("/download")
def download():
    token = request.args.get("token")
    prune()
    if token not in TOKENS:
        abort(400)

    path = TOKENS[token]["path"]
    tmpdir = Path(tempfile.mkdtemp())

    if path.suffix == ".zip":
        out = tmpdir / "operacionales_limpios.zip"
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out, "w") as zout:
            for n in zin.namelist():
                if n.lower().endswith(".html"):
                    raw = zin.read(n).decode("utf-8", errors="replace")
                    cleaned, _ = limpiar_operacionales(raw)
                    zout.writestr(n, cleaned)
                else:
                    zout.writestr(n, zin.read(n))
        return send_file(out, as_attachment=True)

    else:
        raw = path.read_text(encoding="utf-8", errors="replace")
        cleaned, _ = limpiar_operacionales(raw)
        out = tmpdir / "operacional_limpio.html"
        out.write_text(cleaned, encoding="utf-8")
        return send_file(out, as_attachment=True)
