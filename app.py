#!/usr/bin/env python3
"""Vista web para convertir un estado de cuenta BDV (PDF) a Excel."""

from __future__ import annotations

import tempfile
from datetime import datetime
from pathlib import Path

from flask import Flask, jsonify, render_template, request, send_file
from werkzeug.utils import secure_filename

from convertir import convert_pdf, pdf_scan_quality

BASE_DIR = Path(__file__).resolve().parent
CONVERTIDOS_DIR = BASE_DIR / "convertidos"

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 40 * 1024 * 1024


def asegurar_convertidos() -> Path:
    CONVERTIDOS_DIR.mkdir(parents=True, exist_ok=True)
    return CONVERTIDOS_DIR


def nombre_unico(base: str) -> str:
    """Evita sobrescribir: Enero.xlsx → Enero_20261121_200345.xlsx si ya existe."""
    carpeta = asegurar_convertidos()
    candidato = carpeta / base
    if not candidato.exists():
        return base
    stem = Path(base).stem
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"{stem}_{stamp}.xlsx"


def listar_convertidos() -> list[dict]:
    carpeta = asegurar_convertidos()
    items = []
    for path in sorted(carpeta.glob("*.xlsx"), key=lambda p: p.stat().st_mtime, reverse=True):
        if path.name.startswith("~$"):
            continue
        st = path.stat()
        items.append(
            {
                "nombre": path.name,
                "bytes": st.st_size,
                "fecha": datetime.fromtimestamp(st.st_mtime).strftime("%d/%m/%Y %H:%M"),
            }
        )
    return items


def ruta_segura(nombre: str) -> Path | None:
    limpio = secure_filename(nombre or "")
    if not limpio or not limpio.lower().endswith(".xlsx"):
        return None
    if limpio.startswith("~$"):
        return None
    path = (asegurar_convertidos() / limpio).resolve()
    if path.parent != CONVERTIDOS_DIR.resolve():
        return None
    if not path.is_file():
        return None
    return path


@app.get("/")
def index():
    return render_template("index.html")


@app.get("/api/convertidos")
def api_convertidos():
    return jsonify(archivos=listar_convertidos())


@app.get("/descargar/<path:nombre>")
def descargar(nombre: str):
    path = ruta_segura(nombre)
    if path is None:
        return jsonify(error="Archivo no encontrado."), 404
    return send_file(
        path,
        as_attachment=True,
        download_name=path.name,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.post("/convertir")
def convertir():
    archivo = request.files.get("pdf")
    if archivo is None or not archivo.filename:
        return jsonify(error="Selecciona el PDF del estado de cuenta BDV."), 400

    nombre = secure_filename(archivo.filename) or "estado.pdf"
    if not nombre.lower().endswith(".pdf"):
        return jsonify(error="El archivo debe ser un PDF (.pdf)."), 400

    excel_nombre = nombre_unico(Path(nombre).with_suffix(".xlsx").name)
    destino = asegurar_convertidos() / excel_nombre

    with tempfile.TemporaryDirectory(prefix="bdv-") as tmp:
        pdf_path = Path(tmp) / nombre
        tmp_out = Path(tmp) / excel_nombre
        archivo.save(pdf_path)
        aviso = ""
        try:
            calidad = pdf_scan_quality(pdf_path)
            if calidad["low_quality"]:
                aviso = " " + calidad["message"]
            convert_pdf(pdf_path, tmp_out)
        except Exception as exc:
            print(f"[convertidor] ERROR: {exc}", flush=True)
            texto = str(exc).lower()
            if "as type pdf" in texto or "not a pdf" in texto:
                return jsonify(error="El archivo no es un PDF válido."), 400
            return jsonify(
                error="No se pudo convertir el PDF. Revisa que sea un estado de cuenta legible."
            ), 500
        destino.write_bytes(tmp_out.read_bytes())

    return jsonify(
        ok=True,
        nombre=excel_nombre,
        url=f"/descargar/{excel_nombre}",
        mensaje=f"Listo. Guardado en convertidos/{excel_nombre}.{aviso}",
    )


if __name__ == "__main__":
    asegurar_convertidos()
    app.run(host="127.0.0.1", port=5001, debug=False)
