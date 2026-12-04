#!/usr/bin/env python3
"""
Convertidor PDF → Excel (movimientos bancarios BDV y similares).

Uso:
  python3 convertir.py /ruta/al/estado.pdf
  python3 convertir.py /ruta/al/estado.pdf -o /ruta/salida.xlsx
"""

from __future__ import annotations

import argparse
import difflib
import itertools
import re
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

import numpy as np
import pymupdf as fitz
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


@dataclass
class Detection:
    y: float
    x1: float
    x2: float
    text: str
    conf: float

    @property
    def xc(self) -> float:
        return (self.x1 + self.x2) / 2.0


@dataclass
class ColLayout:
    dia_max: float = 140.0
    serial_max: float = 280.0
    ref_max: float = 800.0
    monto_max: float = 1000.0


@dataclass
class Movement:
    dia: str = ""
    serial: str = ""
    referencia: str = ""
    monto: float | None = None
    tipo: str = ""  # CREDITO / DEBITO
    saldo: float | None = None
    pagina: int = 0


@dataclass
class StatementMeta:
    titular: str = ""
    cuenta: str = ""
    periodo: str = ""
    anio: str = ""
    producto: str = ""
    saldo_inicio: str = ""
    saldo_final: str = ""
    total_creditos: str = ""
    total_debitos: str = ""


OCR_FIX = {
    "OIROS": "OTROS",
    "OIRAS": "OTRAS",
    "OIR": "OTR",
    "CIAS": "CTAS",
    "HOVIL": "MOVIL",
    "PAGOHOVILBDV": "PAGOMOVILBDV",
    "PAGOHOVIL": "PAGOMOVIL",
    "PAGOOVILBDV": "PAGOMOVILBDV",
    "IRASPASO": "TRASPASO",
    "MICUENIA": "MICUENTA",
    "TOIAL": "TOTAL",
    "DIGIIEL": "DIGITEL",
    "KANTENIMIENTO": "MANTENIMIENTO",
    "MANIENIMIENIO": "MANTENIMIENTO",
    "COHISION": "COMISION",
    "COX": "COM",
}

# Referencias exactas tal cual aparecen impresas en los estados de cuenta BDV.
# Se usan únicamente para reparar espacios rotos y errores OCR de la fuente monoespaciada
# sin cambiar el texto real del documento.
_BDV_CANONICAL_REFS: tuple[str, ...] = (
    "TRASPASO OTRAS CTAS BDV EN LINEA",
    "OPERACION PAGOMOVILBDV OTROS BANCO",
    "OP PAGOMOVILBDV OTROS BANCO",
    "OPERACION PAGOMOVIL BDV",
    "COMISION PAGOMOVILBDV",
    "COBRO COMISION PAG MOVIL BDV A BDV",
    "COBRO COMISION PAG MOVIL BDV",
    "ABONO RECIBIDO OTR BCOS",
    "ABONO INTERESES LIQUIDACION CUENTA",
    "PAGO RECARGA DIGITEL BDVAPP",
    "PAGO RECARGA DIGITEL WEB",
    "TRANSF LINEA BDVAPP NAT NAT",
    "COM TRANS LINEA BDVAPP NAT NAT",
    "COM ERROR TRANSF OT BCO PER NAT",
    "COM POR USO CANAL SMS",
    "COMISION FALLIDA P2P S7B",
    "COMISION T FALLIDA P2P S7B",
    "COMISION T FALLIDA P2P BDV",
    "ANULACION DE CARGOS",
    "MOVISTAR PREPAGO",
    "COM BANCA MOVIL BDV",
    "COM MANTENIMIENTO DE CUENTA",
    "OPERACIONES BIOPAGO",
)


def _compact_ref_key(s: str) -> str:
    """Clave compacta para comparar referencias ignorando espacios y confusiones OCR."""
    s = (s or "").upper()
    s = s.replace("$", "S").replace("#", "M").replace("|", "I")
    s = s.replace("0", "O").replace("5", "S")
    return re.sub(r"[^A-Z0-9]", "", s)


_BDV_CANONICAL_KEYS: list[tuple[str, str]] = [
    (_compact_ref_key(ref), ref) for ref in _BDV_CANONICAL_REFS
]


def _clean_text(s: str) -> str:
    s = (s or "").replace("\n", " ").strip()
    s = re.sub(r"\s+", " ", s)
    return s


def _fix_ocr_words(s: str) -> str:
    def repl(m):
        w = m.group(0)
        return OCR_FIX.get(w.upper(), w)

    return re.sub(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]+", repl, s)


def normalize_referencia(raw: str) -> str:
    """
    Limpia errores OCR y espacios partidos de la fuente monoespaciada BDV
    para que la referencia salga tal cual el documento.
    """
    s = _clean_text(raw)
    if not s:
        return ""

    # Quitar signos y prefijos basura del margen OCR (p. ej. "g TRAS...", "J 2 TRAS...", "4 COM...")
    s = re.sub(r"^[\];,.\-]+\s*", "", s)
    s = re.sub(r"\s*[\];,]+$", "", s)
    s = re.sub(r"^[gJ]\s+(?:\d\s+)?(?=[A-Za-zÁÉÍÓÚÑ0])", "", s)
    s = re.sub(r"^\d\s+(?=[A-Za-zÁÉÍÓÚÑ0])", "", s)

    # Normalizar mayúsculas y confusiones símbolo/dígito dentro de texto alfabético
    up = s.upper()
    up = up.replace("$", "S").replace("#", "M").replace("|", "I")
    # 0 → O cuando va junto a letras o aislado antes de TRAS/TROS/TR/IRAS/IROS
    up = re.sub(r"(?<=[A-ZÁÉÍÓÚÑ])0|0(?=[A-ZÁÉÍÓÚÑ])", "O", up)
    up = re.sub(r"\b0(?=\s+(?:[TI]RAS|[TI]ROS|[TI]R\b|PERAC))", "O", up)
    # 5 → S cuando va junto a letras (evitar tocar códigos como P2P S7B)
    up = re.sub(r"(?<=[A-ZÁÉÍÓÚÑ])5|5(?=[A-ZÁÉÍÓÚÑ])", "S", up)
    up = re.sub(r"(?<=[A-ZÁÉÍÓÚÑ])\s+5\b", " S", up)

    # Recuperar 'O' inicial perdida por OCR en OPERACION / OPERACIONES / OP
    up = re.sub(r"^P\s*ERAC\s*ION\s*E\s*S\b", "OPERACIONES", up)
    up = re.sub(r"^P\s*ERAC\s*ION\b", "OPERACION", up)
    up = re.sub(r"^P\s+PAG[O0][HM]?[O0]V", "OP PAGOMOV", up)

    # Intentar coincidencia de alta precisión contra las referencias exactas BDV
    key = _compact_ref_key(up)
    # También probar variante corrigiendo confusiones frecuentes de Courier (I→T en inicio, H→M)
    key_alt = key
    if key_alt.startswith("IRASPASO"):
        key_alt = "TRASPASO" + key_alt[8:]
    key_alt = (
        key_alt.replace("OIRAS", "OTRAS")
        .replace("OIROS", "OTROS")
        .replace("OIRBCOS", "OTRBCOS")
        .replace("CIAS", "CTAS")
        .replace("PAGOHOVIL", "PAGOMOVIL")
        .replace("PAGHOVIL", "PAGMOVIL")
        .replace("PAGOOVIL", "PAGOMOVIL")
        .replace("COHISION", "COMISION")
        .replace("KANTENIMIENTO", "MANTENIMIENTO")
        .replace("MANIENIMIENIO", "MANTENIMIENTO")
    )

    # Coincidencia exacta primero (evita cualquier confusión entre frases parecidas)
    for ckey, cref in _BDV_CANONICAL_KEYS:
        if key == ckey or key_alt == ckey:
            return cref

    # Coincidencia difusa estricta solo para reparar letras/espacios sueltos del OCR
    best_ratio = 0.0
    best_ref = ""
    for ckey, cref in _BDV_CANONICAL_KEYS:
        # Evitar confundir frases de longitud muy distinta (p. ej. OP vs OPERACION)
        if abs(len(key_alt) - len(ckey)) > max(3, int(len(ckey) * 0.15)):
            continue
        r1 = difflib.SequenceMatcher(None, key, ckey).ratio()
        r2 = difflib.SequenceMatcher(None, key_alt, ckey).ratio()
        ratio = max(r1, r2)
        if ratio > best_ratio:
            best_ratio = ratio
            best_ref = cref

    if best_ratio >= 0.87:
        return best_ref

    # Fallback genérico para referencias nuevas no vistas: reparar palabras y fragmentos comunes
    repaired = _fix_ocr_words(up)
    repaired = re.sub(r"\bE\s+N\b", "EN", repaired)
    repaired = re.sub(r"\bD\s+E\b", "DE", repaired)
    repaired = re.sub(r"\bBD\s+V\b", "BDV", repaired)
    repaired = re.sub(r"\bCTA\s+S\b", "CTAS", repaired)
    repaired = re.sub(r"\bBCO\s+S\b", "BCOS", repaired)
    repaired = re.sub(r"\bMOV\s+IL\b", "MOVIL", repaired)
    repaired = re.sub(r"\bCO\s+M\b", "COM", repaired)
    repaired = re.sub(r"\bCU\s*EN\s*TA\b", "CUENTA", repaired)
    repaired = re.sub(r"\bPA\s+GO\b", "PAGO", repaired)
    repaired = re.sub(r"\bW\s+EB\b", "WEB", repaired)
    repaired = re.sub(r"\bSM\s+S\b", "SMS", repaired)
    repaired = re.sub(r"\bRET\s+IRO\b", "RETIRO", repaired)
    repaired = re.sub(r"\bD\s*I\s*[G6]\s*I\s*TEL\b", "DIGITEL", repaired)
    repaired = re.sub(r"\bV\s*IG\s*IA\b", "VIGIA", repaired)
    repaired = re.sub(r"\bBO\s*L\s*IVAR\b", "BOLIVAR", repaired)
    return _clean_text(repaired)


def _parse_day(raw: str, *, strict: bool = False) -> str:
    """
    Normaliza el día BDV (01..31) tolerando OCR: O1→01, 0l→01, '1'→01.
    strict=True exige 2 dígitos (para tokens fuera de la columna Día).
    No convierte palabras (ANULACION, MOVIL, etc.) en días vía O/I.
    """
    if not raw:
        return ""
    s = _clean_text(raw)
    # Solo tokens numéricos / confusiones de dígito; rechazar texto con letras reales
    if re.search(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]", s):
        if re.search(r"[^0-9OIl|o.\s\-]", s):
            return ""
    s = (
        s.replace("O", "0")
        .replace("o", "0")
        .replace("I", "1")
        .replace("l", "1")
        .replace("|", "1")
    )
    s = re.sub(r"[^\d]", "", s)
    if not s:
        return ""
    if strict and len(s) != 2:
        return ""
    if len(s) > 2:
        return ""
    try:
        n = int(s)
    except ValueError:
        return ""
    if 1 <= n <= 31:
        return f"{n:02d}"
    return ""


def _pick_day(dia_toks: list[Detection]) -> str:
    """Elige el día real: prioriza 2 dígitos y descarta ruido de margen (4, 5, 8)."""
    if not dia_toks:
        return ""
    scored: list[tuple[float, str]] = []
    for d in dia_toks:
        strict = _parse_day(d.text, strict=True)
        loose = _parse_day(d.text, strict=False)
        if not loose:
            continue
        if strict:
            scored.append((2.0 + float(d.conf), strict))
            continue
        # Dígito suelto del margen: casi siempre basura OCR
        if d.x1 < 110 or d.conf < 0.75:
            continue
        scored.append((float(d.conf) - 1.0, loose))
    if not scored:
        return ""
    scored.sort(key=lambda x: -x[0])
    return scored[0][1]


def normalize_movement_days(movements: list[Movement]) -> list[Movement]:
    """
    Completa días vacíos y corrige outliers OCR (p. ej. 21→02→21).
    En el extracto mensual los días no retroceden; un salto atrás suele ser ruido.
    """
    if not movements:
        return movements

    last = ""
    for mv in movements:
        if mv.dia:
            parsed = _parse_day(mv.dia) or mv.dia
            mv.dia = parsed
            last = parsed
        elif last:
            mv.dia = last

    # Días vacíos al inicio: usar el primer día conocido del extracto
    first = next((m.dia for m in movements if m.dia), "")
    if first:
        for mv in movements:
            if mv.dia:
                break
            mv.dia = first

    last_n: int | None = None
    for i, mv in enumerate(movements):
        if not mv.dia:
            continue
        try:
            d = int(mv.dia)
        except ValueError:
            continue
        if last_n is None:
            last_n = d
            continue
        if d >= last_n:
            last_n = d
            continue

        # Salto atrás: si en las siguientes filas vuelve el día alto, es ruido OCR.
        adelante = movements[i + 1 : i + 10]
        recupera = False
        for nxt in adelante:
            if not nxt.dia:
                continue
            try:
                nd = int(nxt.dia)
            except ValueError:
                continue
            if nd >= last_n:
                recupera = True
                break

        if recupera:
            mv.dia = f"{last_n:02d}"
        else:
            last_n = d

    return movements


def parse_amount(raw: str) -> tuple[float | None, str]:
    """
    Parsea montos VE partidos por OCR: '12.100' '00-' → 12100.00 DEBITO.
    '12' '39265' (saldo partido) → 12392.65
    """
    if not raw:
        return None, ""
    s = _clean_text(raw)
    tipo = ""
    if re.search(r"[-–—=]\s*$", s) or re.search(r"\d\s*[-–—=]", s):
        tipo = "DEBITO"
    s = s.replace("O", "0").replace("o", "0")
    parts = re.findall(r"\d+", s)
    if not parts:
        return None, tipo

    if len(parts) >= 2 and len(parts[-1]) <= 2:
        cents = parts[-1].zfill(2)
        integer = "".join(parts[:-1]) or "0"
        val = float(f"{integer}.{cents}")
    elif len(parts) >= 2 and len(parts[-1]) == 3:
        # Formato miles sin céntimos visibles: 12.100
        val = float("".join(parts))
    elif len(parts) >= 2:
        # Saldo/monto partido raro: 12 + 39265 → 12392.65
        digs = "".join(parts)
        val = float(f"{digs[:-2]}.{digs[-2:]}") if len(digs) > 2 else float(digs)
    else:
        digs = parts[0]
        # Un solo bloque: si trae exactamente 2 decimales pegados y es largo, no forzar
        val = float(digs)
    return val, tipo


def detect_layout(dets: list[Detection]) -> ColLayout:
    """Ubica columnas según encabezados Día / Serial / Referencia / Monto / Saldo."""
    layout = ColLayout()
    headers = {}
    for d in dets:
        key = re.sub(r"[^a-z]", "", d.text.lower())
        if key in {"dia", "serial", "referencia", "monto", "saldo"}:
            headers[key] = d.xc
    if "dia" in headers and "serial" in headers:
        layout.dia_max = (headers["dia"] + headers["serial"]) / 2
    elif "dia" in headers:
        # Sin encabezado Serial: dejar margen para el "01"/"31" a la derecha del título
        layout.dia_max = headers["dia"] + 60
    if "serial" in headers and "referencia" in headers:
        layout.serial_max = (headers["serial"] + headers["referencia"]) / 2
    if "referencia" in headers and "monto" in headers:
        layout.ref_max = (headers["referencia"] + headers["monto"]) / 2
    if "monto" in headers and "saldo" in headers:
        layout.monto_max = (headers["monto"] + headers["saldo"]) / 2
    elif "monto" in headers:
        layout.monto_max = headers["monto"] + 120
    return layout


def _cluster_rows(dets: list[Detection], y_tol: float = 11.0) -> list[list[Detection]]:
    if not dets:
        return []
    ordered = sorted(dets, key=lambda d: (d.y, d.x1))
    rows: list[list[Detection]] = []
    cur: list[Detection] = [ordered[0]]
    cur_y = ordered[0].y
    for d in ordered[1:]:
        if abs(d.y - cur_y) <= y_tol:
            cur.append(d)
            cur_y = (cur_y * (len(cur) - 1) + d.y) / len(cur)
        else:
            rows.append(sorted(cur, key=lambda x: x.x1))
            cur = [d]
            cur_y = d.y
    rows.append(sorted(cur, key=lambda x: x.x1))
    return rows


def _join(dets: Iterable[Detection]) -> str:
    return _clean_text(" ".join(d.text for d in dets))


def _page_image(page, scale: float = 2.5, target_width: int = 2400):
    """
    Prepara imagen para OCR. Si el PDF es un escaneo chico (JPEG embebido),
    extrae la imagen y la agranda con LANCZOS; si no, renderiza la página.
    """
    import numpy as np
    from PIL import Image, ImageEnhance, ImageFilter, ImageOps

    doc = page.parent
    images = page.get_images(full=True)
    pil: Image.Image | None = None
    is_lossless_digital = False

    # Escaneo típico BDV: una sola imagen a página completa
    if len(images) == 1:
        xref = images[0][0]
        img_filter = str(images[0][8] or "")
        is_lossless_digital = img_filter == "FlateDecode"
        try:
            pix = fitz.Pixmap(doc, xref)
            if pix.n >= 4:
                pix = fitz.Pixmap(fitz.csRGB, pix)
            pil = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        except Exception:
            pil = None
            is_lossless_digital = False

    if pil is None:
        mat = fitz.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        mode = "RGB" if pix.n < 4 else "RGBA"
        pil = Image.frombytes(mode, (pix.width, pix.height), pix.samples)
        if mode == "RGBA":
            pil = pil.convert("RGB")

    # Upscale si viene muy chico (Abril ~616px; Octubre ~1754px; Enero ~2466px)
    if pil.width < target_width:
        ratio = target_width / float(pil.width)
        pil = pil.resize(
            (target_width, max(1, int(round(pil.height * ratio)))),
            Image.Resampling.LANCZOS,
        )

    gray = ImageOps.grayscale(pil)
    if not is_lossless_digital:
        # Solo aplicar filtros de limpieza a escaneos JPEG con ruido;
        # en imágenes digitales nítidas (FlateDecode), MedianFilter borra trazos finos.
        gray = ImageOps.autocontrast(gray, cutoff=1)
        gray = ImageEnhance.Sharpness(gray).enhance(1.6)
        gray = ImageEnhance.Contrast(gray).enhance(1.25)
        gray = gray.filter(ImageFilter.MedianFilter(size=3))
    rgb = Image.merge("RGB", (gray, gray, gray))
    return np.asarray(rgb)


def ocr_page(reader, page, scale: float = 2.5) -> list[Detection]:
    import numpy as np

    img = _page_image(page, scale=scale)
    result = reader.readtext(img, detail=1, paragraph=False)
    out: list[Detection] = []
    for bbox, text, conf in result:
        text = _clean_text(str(text))
        if not text:
            continue
        xs = [p[0] for p in bbox]
        ys = [p[1] for p in bbox]
        out.append(
            Detection(
                y=float(min(ys)),
                x1=float(min(xs)),
                x2=float(max(xs)),
                text=text,
                conf=float(conf),
            )
        )
    return out


class LowQualityScanError(ValueError):
    """PDF escaneado con resolución insuficiente para OCR (legacy)."""


def pdf_scan_quality(pdf_path: Path) -> dict:
    """Estima resolución del escaneo embebido."""
    doc = fitz.open(pdf_path)
    widths: list[int] = []
    for i in range(min(3, doc.page_count)):
        imgs = doc[i].get_images(full=True)
        if len(imgs) == 1:
            widths.append(int(imgs[0][2] or 0))
        else:
            pix = doc[i].get_pixmap(matrix=fitz.Matrix(1, 1), alpha=False)
            widths.append(pix.width)
    pages = doc.page_count
    doc.close()
    avg = sum(widths) / len(widths) if widths else 0
    too_low = avg > 0 and avg < 900
    return {
        "pages": pages,
        "avg_width": avg,
        "low_quality": too_low,
        "message": (
            f"Escaneo borroso (~{avg:.0f}px). Se usará modo de baja calidad "
            "(columnas numéricas + tipo por serial)."
            if too_low
            else ""
        ),
    }


# Prefijos de serial BDV → referencia (útil en escaneos de baja resolución)
_SERIAL_REF_RULES: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"^059"), "TRASPASO OTRAS CTAS BDV EN LINEA"),
    (re.compile(r"^0050"), "OPERACION PAGOMOVILBDV OTROS BANCO"),
    (re.compile(r"^0027"), "COMISION PAGOMOVILBDV"),
    (re.compile(r"^0296"), "COMISION FALLIDA P2P S7B"),
    (re.compile(r"^0429"), "ABONO RECIBIDO OTR BCOS"),
    (re.compile(r"^0677"), "OPERACION PAGOMOVIL BDV"),
    (re.compile(r"^0210"), "COBRO COMISION PAG MOVIL BDV"),
    (re.compile(r"^[89]5531$"), "COM BANCA MOVIL BDV"),
    (re.compile(r"^\d{5}$"), "COM BANCA MOVIL BDV"),
    # Reglas tolerantes a 1 dígito confundido por OCR en baja resolución (616px)
    (re.compile(r"^0[35689][89]\d{8,10}$"), "TRASPASO OTRAS CTAS BDV EN LINEA"),
    (re.compile(r"^05[03689]\d{8,10}$"), "TRASPASO OTRAS CTAS BDV EN LINEA"),
    (re.compile(r"^00[35689]0\d{8,10}$"), "OPERACION PAGOMOVILBDV OTROS BANCO"),
    (re.compile(r"^002[17]\d{8,10}$"), "COMISION PAGOMOVILBDV"),
    (re.compile(r"^0[49]2[89]\d{7,10}$"), "ABONO RECIBIDO OTR BCOS"),
    (re.compile(r"^0[68]77\d{8,10}$"), "OPERACION PAGOMOVIL BDV"),
    (re.compile(r"^021[089]\d{8,10}$"), "COBRO COMISION PAG MOVIL BDV"),
]


def _is_traspaso_serial(serial: str) -> bool:
    s = re.sub(r"\D", "", serial or "")
    return bool(
        s.startswith("059")
        or re.fullmatch(r"0[35689][89]\d{8,10}", s)
        or re.fullmatch(r"05[03689]\d{8,10}", s)
    )


def referencia_desde_serial(serial: str, monto: float | None = None) -> str:
    s = re.sub(r"\D", "", serial or "")
    if not s:
        if monto is not None and abs(float(monto) - 0.10) <= 0.001:
            return "COM MANTENIMIENTO DE CUENTA"
        return ""
    for rx, nombre in _SERIAL_REF_RULES:
        if rx.search(s):
            return nombre
    return "MOVIMIENTO BDV"


def _ocr_crop_digits(
    reader, img, x0: int, x1: int, y0: int, allow: str, y1: int | None = None
) -> list[Detection]:
    crop = img[y0:y1, x0:x1, :] if y1 is not None else img[y0:, x0:x1, :]
    if crop.size == 0:
        return []
    result = reader.readtext(
        crop,
        detail=1,
        paragraph=False,
        allowlist=allow,
        decoder="greedy",
    )
    out: list[Detection] = []
    for bbox, text, conf in result:
        text = _clean_text(str(text))
        if not text:
            continue
        xs = [p[0] + x0 for p in bbox]
        ys = [p[1] + y0 for p in bbox]
        out.append(
            Detection(
                y=float(min(ys)),
                x1=float(min(xs)),
                x2=float(max(xs)),
                text=text,
                conf=float(conf),
            )
        )
    return out


def _pick_amount_from_tokens(toks: list[Detection]) -> tuple[float | None, str]:
    """Elige el monto VE más plausible de una fila (preserva todos los dígitos del monto)."""
    if not toks:
        return None, ""
    ordered = sorted(toks, key=lambda d: d.x1)
    texts = [d.text for d in ordered]
    best_val: float | None = None
    best_tipo = ""
    best_score = -1.0
    for start in range(len(texts)):
        chunk = " ".join(texts[start:])
        val, tipo = parse_amount(chunk)
        if val is None:
            continue
        # Usar el promedio de confianza y priorizar conservar los tokens iniciales
        # (evita recortar '1' de '1 903 511 00' o '64' de '64 751 62-').
        avg_conf = sum(float(d.conf) for d in ordered[start:]) / len(ordered[start:])
        score = avg_conf + (len(texts) - start) * 0.6
        if start == 0:
            score += 0.5
        if re.search(r"[-–—=]\s*$", chunk) or "-" in chunk:
            tipo = tipo or "DEBITO"
            score += 1.2
        if re.search(r"\d+[.,]\d{2}", chunk) or re.search(r"\d+\s+\d{2}\b", chunk):
            score += 2
        if 0.01 <= val <= 50_000_000:
            score += 1
        elif val > 50_000_000:
            score -= 5
        if score > best_score:
            best_score = score
            best_val = val
            best_tipo = tipo
    return best_val, best_tipo


def _serial_ok(serial: str) -> bool:
    s = re.sub(r"\D", "", serial or "")
    if len(s) >= 10:
        return True
    if len(s) == 5 and s.startswith(("9", "8", "7")):
        return True
    return False


def parse_movements_lowres(reader, page, page_num: int) -> list[Movement]:
    """
    Modo escaneo borroso (p. ej. 616px): OCR limpio (sin desenfoque agresivo)
    de Día/Serial/Monto/Saldo con recorte exacto de tabla (evitando cabecera y pie)
    y referencia inferida por prefijo de serial tolerante a OCR.
    """
    import numpy as np
    from PIL import Image, ImageEnhance, ImageOps

    doc = page.parent
    images = page.get_images(full=True)
    pil: Image.Image | None = None
    if len(images) == 1:
        try:
            pix = fitz.Pixmap(doc, images[0][0])
            if pix.n >= 4:
                pix = fitz.Pixmap(fitz.csRGB, pix)
            pil = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        except Exception:
            pil = None
    if pil is None:
        pix = page.get_pixmap(matrix=fitz.Matrix(4.0, 4.0), alpha=False)
        pil = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)

    target_width = max(2464, pil.width * 4) if pil.width < 900 else max(2400, pil.width)
    if pil.width < target_width:
        ratio = target_width / float(pil.width)
        pil = pil.resize(
            (target_width, max(1, int(round(pil.height * ratio)))),
            Image.Resampling.LANCZOS,
        )

    gray = ImageOps.grayscale(pil)
    gray = ImageOps.autocontrast(gray, cutoff=1)
    gray = ImageEnhance.Contrast(gray).enhance(1.35)
    img = np.asarray(Image.merge("RGB", (gray, gray, gray)))
    h, w = img.shape[:2]

    # Tabla BDV: en pág. 1 empieza debajo del resumen (~45.5%), en págs. 2+ debajo del encabezado (~9.5%).
    # Terminar en 90% para no leer el pie de página ("Av. Universidad...") como movimiento falso.
    y0 = int(h * (0.455 if page_num == 1 else 0.095))
    y1 = int(h * 0.90)
    # Empezar en x=0.075 para saltar el texto vertical del margen izquierdo ("Banco De Venezuela...").
    left = _ocr_crop_digits(reader, img, int(w * 0.075), int(w * 0.26), y0, "0123456789", y1=y1)
    right = _ocr_crop_digits(
        reader, img, int(w * 0.60), int(w * 0.99), y0, "0123456789.,-", y1=y1
    )
    rows = _cluster_rows(left + right, y_tol=18.0)

    movements: list[Movement] = []
    last_dia = ""
    for row in rows:
        dia = ""
        serial = ""
        monto_toks: list[Detection] = []
        saldo_toks: list[Detection] = []
        for d in sorted(row, key=lambda z: z.x1):
            frac = d.xc / w
            digs = re.sub(r"\D", "", d.text)
            if frac < 0.125:
                if re.fullmatch(r"0[1-9]|[12]\d|3[01]", digs) and d.conf >= 0.45:
                    dia = digs
            elif frac < 0.30:
                if len(digs) >= 5 and len(digs) >= len(serial):
                    serial = digs
            elif frac < 0.80:
                # Corregir signo '-' superíndice leído como '7' al final (p. ej. '64,742,137' → '64,742,13-')
                fixed_text = re.sub(r"(,\d{2})7$", r"\1-", d.text)
                if fixed_text != d.text:
                    d = Detection(d.y, d.x1, d.x2, fixed_text, d.conf)
                monto_toks.append(d)
            else:
                saldo_toks.append(d)

        monto, tipo = _pick_amount_from_tokens(monto_toks)
        saldo, _ = _pick_amount_from_tokens(saldo_toks)

        if not _serial_ok(serial):
            if monto is not None and (
                abs(float(monto) - 0.10) <= 0.051
                or (float(monto) == 10.0 and saldo is not None and dia)
            ):
                serial = ""
                monto = 0.10
                tipo = "DEBITO"
            elif monto is not None and abs(float(monto) - 8.0) <= 0.05:
                # COM BANCA a veces con serial mal leído corto
                tipo = tipo or "DEBITO"
            else:
                continue

        if dia:
            last_dia = dia
        elif last_dia:
            dia = last_dia

        movements.append(
            Movement(
                dia=dia,
                serial=serial,
                referencia=referencia_desde_serial(serial, monto),
                monto=monto,
                tipo=tipo,
                saldo=saldo,
                pagina=page_num,
            )
        )
    return movements


def meta_desde_nombre(pdf_path: Path) -> StatementMeta:
    meta = StatementMeta()
    nombre = pdf_path.stem.upper()
    m = re.search(r"(20\d{2})", nombre)
    if m:
        meta.anio = m.group(1)
    for mes in (
        "ENERO",
        "FEBRERO",
        "MARZO",
        "ABRIL",
        "MAYO",
        "JUNIO",
        "JULIO",
        "AGOSTO",
        "SEPTIEMBRE",
        "OCTUBRE",
        "NOVIEMBRE",
        "DICIEMBRE",
    ):
        if mes in nombre:
            meta.periodo = mes
            break
    return meta


def _saldo_candidates(ocr: float) -> list[float]:
    vals = [ocr]
    for add in (1_000_000, 2_000_000, 10_000_000, 100_000_000):
        vals.append(ocr + add)
    s = re.sub(r"\D", "", f"{ocr:.2f}")
    if len(s) >= 4:
        for d in range(1, 10):
            try:
                vals.append(float(f"{d}{s[:-2]}.{s[-2:]}"))
            except ValueError:
                pass
    return vals


def reconcile_balances(movements: list[Movement]) -> list[Movement]:
    """Encadena saldos a partir del monto OCR (corrige dígitos perdidos del saldo)."""
    if not movements:
        return movements

    prev: float | None = None
    for mv in movements:
        if not mv.referencia:
            mv.referencia = referencia_desde_serial(mv.serial, mv.monto)

        if mv.monto is None:
            if prev is not None and mv.saldo is not None:
                best = None
                for cand in _saldo_candidates(float(mv.saldo)):
                    delta = round(cand - prev, 2)
                    if abs(delta) < 0.01:
                        continue
                    score = abs(delta)
                    if best is None or score < best[0]:
                        best = (score, delta, cand)
                if best:
                    delta, cand = best[1], best[2]
                    mv.saldo = round(cand, 2)
                    mv.monto = abs(delta)
                    mv.tipo = "CREDITO" if delta > 0 else "DEBITO"
                    prev = float(mv.saldo)
            continue

        monto = float(mv.monto)
        if prev is None:
            if mv.saldo is not None:
                prev = float(mv.saldo)
            continue

        def expected(tipo: str) -> float:
            sign = 1.0 if tipo == "CREDITO" else -1.0
            return round(prev + sign * monto, 2)

        def fit(tipo: str) -> float:
            exp = expected(tipo)
            if mv.saldo is None:
                return 50.0
            ocr = float(mv.saldo)
            best = abs(exp - ocr)
            od = re.sub(r"\D", "", f"{ocr:.2f}")
            ed = re.sub(r"\D", "", f"{exp:.2f}")
            if ed.endswith(od) or od.endswith(ed[-min(len(od), len(ed)) :]):
                best = min(best, 0.5)
            for cand in _saldo_candidates(ocr):
                best = min(best, abs(exp - cand))
            return best

        serial = re.sub(r"\D", "", mv.serial or "")
        is_traspaso = _is_traspaso_serial(serial)
        # Por defecto según operación BDV (el saldo OCR en baja calidad miente mucho)
        if serial.startswith("0429"):
            hint = "CREDITO"
        elif is_traspaso and monto >= 1_000_000:
            hint = "CREDITO"  # abono/traspaso grande entrante
        elif is_traspaso or serial.startswith(("0050", "0027", "0296", "0677", "0210")):
            hint = "DEBITO"
        elif monto <= 20:
            hint = "DEBITO"
        else:
            hint = "DEBITO"

        tipo = mv.tipo if mv.tipo in ("CREDITO", "DEBITO") else hint
        # Traspasos medianos casi siempre son débitos; no voltear por saldo OCR ruidoso
        allow_flip = not (is_traspaso and monto < 1_000_000 and tipo == "DEBITO")
        if allow_flip:
            alt = "CREDITO" if tipo == "DEBITO" else "DEBITO"
            if fit(alt) + 5.0 < fit(tipo):
                tipo = alt

        mv.tipo = tipo
        mv.monto = monto
        mv.saldo = expected(tipo)
        prev = float(mv.saldo)

    return movements



def extract_meta(all_dets: list[Detection]) -> StatementMeta:
    meta = StatementMeta()
    texts = [(d.y, d.x1, d.text) for d in all_dets]
    flat = " ".join(t for _, _, t in texts)

    m = re.search(r"0102[-\s]*\d{4}", flat)
    if m:
        # Cuenta ofuscada típica 0102-0304-****8434
        tail = re.search(r"\*+\s*(\d{4})", flat)
        digits_head = re.sub(r"\D", "", m.group(0))
        if tail:
            meta.cuenta = f"{digits_head[:4]}-{digits_head[4:8]}-****{tail.group(1)}"
        else:
            meta.cuenta = m.group(0)

    m = re.search(r"PERIODO\s+([A-ZÁÉÍÓÚÑ]+)", flat, re.I)
    if m:
        meta.periodo = m.group(1).upper()
    m = re.search(r"\b(20\d{2})\b", flat)
    if m:
        meta.anio = m.group(1)

    name_bits = []
    for y, x, t in sorted(texts, key=lambda z: (z[0], z[1])):
        if y > 220:
            break
        if re.search(
            r"BDV|Banco|Venezuela|PAGIN|SECTOR|CALLE|CASA|MCPIO|ZP:|RC:|DE$",
            t,
            re.I,
        ):
            continue
        if re.fullmatch(r"[\d\W]+", t):
            continue
        if len(t) >= 3 and t.isupper() and not re.search(r"\d", t):
            name_bits.append(t)
    if name_bits:
        meta.titular = " ".join(name_bits[:4])
    return meta


def parse_movements(dets: list[Detection], page_num: int) -> list[Movement]:
    layout = detect_layout(dets)

    header_y = None
    for d in dets:
        low = d.text.lower().strip()
        if low in {"día", "dia"} and d.x1 < 250:
            header_y = d.y
            break
        if "detalle de movimientos" in low:
            header_y = d.y + 35

    useful = [d for d in dets if header_y is None or d.y > (header_y + 6)]
    useful = [
        d
        for d in useful
        if not re.search(r"universidad|bancodevenezuela|caracas|\bwww\b", d.text, re.I)
        # No tirar la columna Día: a veces el OCR la deja casi al margen (x1 <= 60)
        and (d.x1 > 40 or _parse_day(d.text) or re.fullmatch(r"\d{5,}", re.sub(r"\D", "", d.text) or ""))
    ]

    rows = _cluster_rows(useful, y_tol=10.0)
    movements: list[Movement] = []
    pending: Movement | None = None
    last_dia = ""

    serial_re = re.compile(r"^\d{5,}$")

    def split_row(row: list[Detection]):
        dia_toks, serial_toks, ref_toks, monto_toks, saldo_toks = [], [], [], [], []
        for d in row:
            digits = re.sub(r"\D", "", d.text)
            in_dia = d.xc < layout.dia_max
            day_strict = _parse_day(d.text, strict=True)
            day_ok = bool(day_strict) or (
                in_dia
                and d.x1 >= 110
                and d.conf >= 0.75
                and bool(_parse_day(d.text, strict=False))
            )
            if in_dia and day_ok:
                dia_toks.append(d)
            elif d.xc < layout.serial_max and serial_re.match(digits or ""):
                serial_toks.append(d)
            elif d.xc < layout.ref_max:
                # Solo día de 2 dígitos si está desplazado; nunca palabras→día
                if day_strict and d.xc < layout.serial_max:
                    dia_toks.append(d)
                elif serial_re.match(digits or ""):
                    serial_toks.append(d)
                else:
                    ref_toks.append(d)
            elif d.xc < layout.monto_max:
                monto_toks.append(d)
            else:
                saldo_toks.append(d)

        # Si la columna falló, el primer token de 2 dígitos a la izquierda suele ser el día
        if not dia_toks and row:
            for leftmost in sorted(row, key=lambda x: x.x1):
                if leftmost.xc < layout.serial_max and _parse_day(leftmost.text, strict=True):
                    # No usar el prefijo de un serial largo (02… de 02961…)
                    digs = re.sub(r"\D", "", leftmost.text)
                    if len(digs) >= 5:
                        continue
                    dia_toks.append(leftmost)
                    ref_toks = [t for t in ref_toks if t is not leftmost]
                    serial_toks = [t for t in serial_toks if t is not leftmost]
                    break
        return dia_toks, serial_toks, ref_toks, monto_toks, saldo_toks

    for row in rows:
        dia_toks, serial_toks, ref_toks, monto_toks, saldo_toks = split_row(row)

        dia = _pick_day(dia_toks)
        serial = re.sub(r"\D", "", _join(serial_toks)) if serial_toks else ""
        referencia = _fix_ocr_words(_join(ref_toks))
        # Si el día quedó pegado al inicio de la referencia: "01 COM BANCA..."
        if not dia and referencia:
            m = re.match(r"^(0[1-9]|[12]\d|3[01])(?=\s+[A-Za-zÁÉÍÓÚÑ])", referencia)
            if m:
                dia = _parse_day(m.group(1), strict=True)
                if dia:
                    referencia = _clean_text(referencia[m.end() :])
        monto_raw = _join(monto_toks)
        saldo_raw = _join(saldo_toks)
        monto, tipo = parse_amount(monto_raw)
        saldo, _ = parse_amount(saldo_raw)

        # Fila solo con día (OCR lo separó del movimiento): guarda el día y sigue
        if dia and not serial and not referencia and monto is None and saldo is None:
            last_dia = dia
            continue

        is_new = bool(dia or serial)
        if is_new:
            if pending and (pending.referencia or pending.serial or pending.monto is not None):
                movements.append(pending)
            if dia:
                last_dia = dia
            pending = Movement(
                dia=dia or last_dia,
                serial=serial,
                referencia=referencia,
                monto=monto,
                tipo=tipo,
                saldo=saldo,
                pagina=page_num,
            )
            continue

        if pending is None:
            continue
        # Continuación: más texto de referencia o fragmentos de monto/saldo
        if referencia and not re.fullmatch(r"[\d\s.,\-–—=]+", referencia):
            pending.referencia = _clean_text(f"{pending.referencia} {referencia}")
        if monto_raw:
            if pending.monto is None:
                pending.monto, t2 = parse_amount(monto_raw)
                if t2:
                    pending.tipo = t2
            else:
                # fragmento de céntimos / signo
                joined, t2 = parse_amount(f"{pending.monto:.0f} {monto_raw}" if pending.monto == int(pending.monto) else monto_raw)
                cents = re.findall(r"\d+", monto_raw)
                if cents and len(cents[-1]) <= 2 and len("".join(cents)) <= 4:
                    only = parse_amount(monto_raw)
                    if only[0] is not None and only[0] < 1 and pending.monto == int(pending.monto):
                        pending.monto = pending.monto + only[0]
                    elif t2:
                        pending.tipo = t2
                if t2:
                    pending.tipo = t2
        if saldo is not None:
            pending.saldo = saldo
        elif saldo_raw:
            s2, _ = parse_amount(saldo_raw)
            if s2 is not None:
                pending.saldo = s2

    if pending and (pending.referencia or pending.serial or pending.monto is not None):
        movements.append(pending)

    cleaned: list[Movement] = []
    for mv in movements:
        if not mv.tipo and mv.monto is not None:
            mv.tipo = "CREDITO"
        if mv.referencia:
            mv.referencia = normalize_referencia(mv.referencia)
        if mv.dia:
            mv.dia = _parse_day(mv.dia) or mv.dia
        elif mv.referencia:
            # Recuperar día pegado a la referencia si aún no se asignó
            m = re.match(r"^(0[1-9]|[12]\d|3[01])(?=\s+[A-Za-zÁÉÍÓÚÑ])", mv.referencia)
            if m:
                mv.dia = _parse_day(m.group(1), strict=True)
                if mv.dia:
                    mv.referencia = _clean_text(mv.referencia[m.end() :])
        # Descartar filas basura (solo signos / sin datos útiles)
        ref_ok = bool(mv.referencia) and not re.fullmatch(r"[\W\d_]+", mv.referencia or "")
        if not mv.serial and not ref_ok and mv.monto is None:
            continue
        if not mv.serial and not ref_ok:
            continue
        cleaned.append(mv)
    return cleaned


def write_excel(
    movements: list[Movement],
    meta: StatementMeta,
    out_path: Path,
) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "Movimientos"

    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Border(
        left=Side(style="thin", color="D0D7DE"),
        right=Side(style="thin", color="D0D7DE"),
        top=Side(style="thin", color="D0D7DE"),
        bottom=Side(style="thin", color="D0D7DE"),
    )
    money_format = '#,##0.00'

    # Meta arriba
    ws["A1"] = "Estado de cuenta → Excel"
    ws["A1"].font = Font(bold=True, size=14, color="1F4E79")
    ws.merge_cells("A1:H1")

    meta_rows = [
        ("Titular", meta.titular),
        ("Cuenta", meta.cuenta),
        ("Periodo", f"{meta.periodo} {meta.anio}".strip()),
        ("Producto", meta.producto),
    ]
    r = 3
    for label, val in meta_rows:
        ws.cell(r, 1, label).font = Font(bold=True)
        ws.cell(r, 2, val)
        r += 1

    start = r + 1
    headers = [
        "Fecha (día)",
        "Serial",
        "Referencia",
        "Monto",
        "Tipo",
        "Débito",
        "Crédito",
        "Saldo",
        "Página PDF",
    ]
    for c, h in enumerate(headers, 1):
        cell = ws.cell(start, c, h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
        cell.border = thin

    for i, mv in enumerate(movements, 1):
        row = start + i
        debito = mv.monto if mv.tipo == "DEBITO" else None
        credito = mv.monto if mv.tipo == "CREDITO" else None
        values = [
            mv.dia,
            mv.serial,
            mv.referencia,
            mv.monto,
            mv.tipo,
            debito,
            credito,
            mv.saldo,
            mv.pagina,
        ]
        for c, v in enumerate(values, 1):
            cell = ws.cell(row, c, v)
            cell.border = thin
            if c in (4, 6, 7, 8) and isinstance(v, (int, float)):
                cell.number_format = money_format
                cell.alignment = Alignment(horizontal="right")
        if mv.tipo == "DEBITO":
            ws.cell(row, 5).font = Font(color="C00000")
        elif mv.tipo == "CREDITO":
            ws.cell(row, 5).font = Font(color="006100")

    widths = [12, 16, 48, 14, 10, 14, 14, 14, 12]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.auto_filter.ref = f"A{start}:{get_column_letter(len(headers))}{start + len(movements)}"
    ws.freeze_panes = f"A{start + 1}"

    out_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out_path)
    return out_path


_READER = None


def get_reader():
    """Carga EasyOCR una sola vez por proceso (la primera llamada tarda)."""
    global _READER
    if _READER is None:
        print("[convertidor] Cargando EasyOCR (primera vez puede tardar)...")
        import easyocr

        _READER = easyocr.Reader(["es", "en"], gpu=False, verbose=False)
    return _READER


def _make_courier_glyphs(
    chars: str, *, fontname: str = "cobo", fontsize: int = 24, tw: int = 8, th: int = 12
) -> dict[str, "np.ndarray"]:
    """Renderiza glifos Courier Bold con PyMuPDF al tamaño exacto de celda del grid BDV."""
    import numpy as np
    from PIL import Image

    out: dict[str, np.ndarray] = {}
    for ch in chars:
        doc = fitz.open()
        page = doc.new_page(width=40, height=40)
        page.insert_text((8, 28), ch, fontname=fontname, fontsize=fontsize, color=(0, 0, 0))
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2), colorspace=fitz.csGRAY)
        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)
        ys, xs = np.where(arr < 240)
        if len(ys):
            crop = arr[ys.min() : ys.max() + 1, xs.min() : xs.max() + 1]
            pil = Image.fromarray(crop).resize((tw, th), Image.Resampling.LANCZOS)
            out[ch] = np.asarray(pil, dtype=np.float32)
        doc.close()
    return out


def _normalize_templates(raw_glyphs: dict[str, "np.ndarray"]) -> tuple[list[str], "np.ndarray"]:
    import numpy as np

    chars = list(raw_glyphs.keys())
    vecs = []
    for c in chars:
        a = raw_glyphs[c].ravel().astype(np.float32)
        a = a - a.mean()
        vecs.append(a / (np.linalg.norm(a) + 1e-6))
    return chars, np.stack(vecs, axis=0)


def _load_grid_page_2x(doc, pno: int) -> "np.ndarray":
    import numpy as np
    from PIL import Image

    page = doc[pno]
    imgs = page.get_images(full=True)
    pil: Image.Image | None = None
    if len(imgs) == 1:
        try:
            pix = fitz.Pixmap(doc, imgs[0][0])
            if pix.n >= 4:
                pix = fitz.Pixmap(fitz.csRGB, pix)
            pil = Image.frombytes("RGB", (pix.width, pix.height), pix.samples).convert("L")
        except Exception:
            pil = None
    if pil is None:
        pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0), alpha=False)
        pil = Image.frombytes("RGB", (pix.width, pix.height), pix.samples).convert("L")

    tw = 1232
    th = int(round(pil.height * (tw / float(pil.width))))
    pil = pil.resize((tw, th), Image.Resampling.LANCZOS)
    return np.asarray(pil, dtype=np.float32)


def _find_grid_rows(arr: "np.ndarray", is_p1: bool) -> list[tuple[int, int]]:
    h, w = arr.shape
    y0 = int(h * (0.472 if is_p1 else 0.098))
    y1 = int(h * 0.895)
    sub = arr[y0:y1, int(w * 0.12) : int(w * 0.50)]
    dark = (sub < 210).sum(axis=1) > 10
    rows: list[tuple[int, int]] = []
    s = None
    for i, v in enumerate(dark):
        if v and s is None:
            s = i
        elif not v and s is not None:
            if i - s >= 7:
                rows.append((y0 + s, y0 + i))
            s = None
    if s is not None and len(dark) - s >= 7:
        rows.append((y0 + s, y0 + len(dark)))
    return rows


def _match_grid_cell(
    arr: "np.ndarray",
    yc: float,
    xc: float,
    chars: list[str],
    mat: "np.ndarray",
    *,
    tw: int = 8,
    th: int = 12,
    max_shift: int = 2,
):
    import numpy as np

    y0 = int(round(yc - th / 2))
    x0 = int(round(xc - tw / 2))
    base = arr[y0 : y0 + th, x0 : x0 + tw]
    if base.shape != (th, tw) or (base < 200).sum() < 6:
        return None, None, None
    best_scores = np.full(len(chars), -2.0, dtype=np.float32)
    best_patch = None
    best_overall = -2.0
    for dy in range(-max_shift, max_shift + 1):
        for dx in range(-max_shift, max_shift + 1):
            p = arr[y0 + dy : y0 + dy + th, x0 + dx : x0 + dx + tw]
            if p.shape != (th, tw):
                continue
            flat = p.ravel()
            pm = flat - flat.mean()
            pn = np.linalg.norm(pm)
            if pn < 1e-5:
                continue
            scores = mat @ (pm / pn)
            mx = float(scores.max())
            if mx > best_overall:
                best_overall = mx
                best_patch = p
            np.maximum(best_scores, scores, out=best_scores)
    top_idx = np.argsort(best_scores)[::-1][:3]
    ranked = [(chars[i], float(best_scores[i])) for i in top_idx]
    return ranked[0][0], ranked, best_patch


def _solve_balance_pair(prev_cents: int | None, m_digs: list, tipo: str, s_digs: list):
    """
    Resuelve dígitos ambiguos en Monto/Saldo verificando la ecuación exacta:
    Saldo[i] == Saldo[i-1] ± Monto[i] al céntimo.
    """
    sign = 1 if tipo == "CREDITO" else -1
    m0 = int("".join(d[0] for d in m_digs)) if m_digs else None
    s0 = int("".join(d[0] for d in s_digs)) if s_digs else None
    if prev_cents is None or m0 is None or s0 is None:
        return m0, s0, False
    if prev_cents + sign * m0 == s0:
        return m0, s0, True

    def gen_cands(digs: list, max_flips: int = 3) -> dict[int, float]:
        base = [d[0] for d in digs]
        alts = []
        for idx, (ch, ranked, _) in enumerate(digs):
            if len(ranked) >= 2 and (ranked[0][1] - ranked[1][1]) < 0.30:
                alts.append((idx, ranked[0][1] - ranked[1][1], ranked[1][0]))
            if len(ranked) >= 3 and (ranked[0][1] - ranked[2][1]) < 0.22:
                alts.append((idx, ranked[0][1] - ranked[2][1], ranked[2][0]))
        alts.sort(key=lambda z: z[1])
        pos_opts: dict[int, list[tuple[float, str]]] = {}
        for idx, cost, alt_ch in alts[:8]:
            pos_opts.setdefault(idx, [(0.0, base[idx])]).append((cost, alt_ch))
        positions = list(pos_opts.keys())
        out: dict[int, float] = {}
        for combo in itertools.product(*(pos_opts[p] for p in positions)):
            flips = sum(1 for c, _ in combo if c > 0)
            if flips > max_flips:
                continue
            cost = sum(c for c, _ in combo)
            arr_ch = list(base)
            for p, (_, ch_val) in zip(positions, combo):
                arr_ch[p] = ch_val
            val = int("".join(arr_ch))
            if val not in out or cost < out[val]:
                out[val] = cost
        return out

    mc = gen_cands(m_digs)
    sc = gen_cands(s_digs)
    best = None
    for mv, mcost in mc.items():
        target = prev_cents + sign * mv
        if target in sc:
            tot = mcost + sc[target]
            if best is None or tot < best[0]:
                best = (tot, mv, target)
    if best is not None:
        return best[1], best[2], True
    return m0, s0, False


def _parse_lowres_bdv_grid(doc) -> list[Movement] | None:
    """
    Decodificador de alta precisión para estados de cuenta BDV de baja resolución (p. ej. 616px).
    Usa cuadrícula monoespaciada fija, autocalibración de dígitos 0–9 desde el propio PDF,
    lectura visual de la columna Referencia y verificación exacta de saldos al céntimo.
    Devuelve None si el PDF no coincide con el formato de cuadrícula BDV (para usar fallback EasyOCR).
    """
    import numpy as np

    _DIA_XS = [117.5, 127.5]
    _SER_XS = [157.5 + k * 10.0 for k in range(13)]
    _MONTO_XS = [806.5, 816.5, 826.5, 846.5, 856.5, 866.5, 886.5, 896.5, 906.5, 926.5, 936.5]
    _SALDO_XS = [1046.5, 1056.5, 1066.5, 1086.5, 1096.5, 1106.5, 1126.5, 1136.5, 1146.5, 1166.5, 1176.5]

    raw_digits = _make_courier_glyphs("0123456789", tw=8, th=12)
    d_chars, d_mat = _normalize_templates(raw_digits)

    # Pasada 1: autocalibrar plantillas nativas 0-9 con filas verificadas matemáticamente (primeras páginas)
    acc: dict[str, list[np.ndarray]] = {str(d): [] for d in range(10)}
    cal_pages = min(5, doc.page_count)
    cal_rows_total = 0
    prev_c: int | None = None

    for pno in range(cal_pages):
        arr = _load_grid_page_2x(doc, pno)
        rows = _find_grid_rows(arr, pno == 0)
        cal_rows_total += len(rows)
        for r_i, (ya, yb) in enumerate(rows):
            yc = (ya + yb) / 2.0
            m_digs = [
                r for xc in _MONTO_XS
                if (r := _match_grid_cell(arr, yc, xc, d_chars, d_mat))[0] is not None
            ]
            s_digs = [
                r for xc in _SALDO_XS
                if (r := _match_grid_cell(arr, yc, xc, d_chars, d_mat))[0] is not None
            ]
            if not m_digs or not s_digs:
                continue
            y0m = int(round(yc - 7))
            tipo = "DEBITO" if (arr[y0m : y0m + 8, 943:952] < 200).sum() >= 4 else "CREDITO"
            if prev_c is None:
                prev_c = int("".join(d[0] for d in s_digs))
                continue
            mv, sv, ok = _solve_balance_pair(prev_c, m_digs, tipo, s_digs)
            if ok and mv is not None and sv is not None:
                for ch, (_, _, patch) in zip(f"{mv:0{len(m_digs)}d}", m_digs):
                    if patch is not None:
                        acc[ch].append(patch)
                for ch, (_, _, patch) in zip(f"{sv:0{len(s_digs)}d}", s_digs):
                    if patch is not None:
                        acc[ch].append(patch)
                prev_c = sv
            elif sv is not None:
                prev_c = sv

    calibrated_digits = sum(1 for v in acc.values() if len(v) >= 5)
    if cal_rows_total < 5 or calibrated_digits < 7:
        return None

    native_raw: dict[str, np.ndarray] = {}
    for ch in "0123456789":
        if len(acc[ch]) >= 5:
            native_raw[ch] = np.mean(acc[ch], axis=0).astype(np.float32)
        else:
            native_raw[ch] = raw_digits[ch]
    n_chars, n_mat = _normalize_templates(native_raw)

    # Plantillas visuales de Referencia (frase completa + glifos A-Z0-9 para fallback)
    raw_alnum = _make_courier_glyphs("ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789", tw=8, th=12)
    a_chars, a_mat = _normalize_templates(raw_alnum)
    ref_list = list(_BDV_CANONICAL_REFS)
    ref_vecs = []
    for ref_txt in ref_list:
        canvas = np.full((12, 360), 255.0, dtype=np.float32)
        for k, ch in enumerate(ref_txt[:36]):
            if ch != " " and ch in raw_alnum:
                x0 = k * 10 + 1
                canvas[:, x0 : x0 + 8] = raw_alnum[ch]
        flat = canvas.ravel()
        flat = flat - flat.mean()
        ref_vecs.append(flat / (np.linalg.norm(flat) + 1e-6))
    ref_mat = np.stack(ref_vecs, axis=0)

    def decode_ref_strip(arr: np.ndarray, yc: float, serial: str, monto: float | None) -> str:
        best_sc = -2.0
        best_r = ""
        for dy in (-1, 0, 1):
            for dx in (-2, -1, 0, 1, 2):
                ry0 = int(round(yc - 6)) + dy
                rx0 = 303 + dx
                strip = arr[ry0 : ry0 + 12, rx0 : rx0 + 360]
                if strip.shape != (12, 360):
                    continue
                flat = strip.ravel()
                fm = flat - flat.mean()
                fn = np.linalg.norm(fm)
                if fn < 1e-5:
                    continue
                scores = ref_mat @ (fm / fn)
                idx = int(np.argmax(scores))
                if float(scores[idx]) > best_sc:
                    best_sc = float(scores[idx])
                    best_r = ref_list[idx]
        if best_sc >= 0.45:
            return best_r
        # Fallback: leer celda por celda del documento y normalizar
        chars_out = []
        for k in range(36):
            ch, _, _ = _match_grid_cell(arr, yc, 307.5 + k * 10.0, a_chars, a_mat, max_shift=1)
            chars_out.append(ch if ch is not None else " ")
        raw_txt = normalize_referencia("".join(chars_out))
        return raw_txt or referencia_desde_serial(serial, monto)

    # Pasada 2: decodificar todas las páginas con plantillas calibradas + verificación de saldo
    movements: list[Movement] = []
    prev_c = None
    exact_ok = 0

    for pno in range(doc.page_count):
        arr = _load_grid_page_2x(doc, pno)
        rows = _find_grid_rows(arr, pno == 0)
        page_count = 0
        for ya, yb in rows:
            yc = (ya + yb) / 2.0
            m_digs = [
                r for xc in _MONTO_XS
                if (r := _match_grid_cell(arr, yc, xc, n_chars, n_mat))[0] is not None
            ]
            s_digs = [
                r for xc in _SALDO_XS
                if (r := _match_grid_cell(arr, yc, xc, n_chars, n_mat))[0] is not None
            ]
            if not m_digs and not s_digs:
                continue

            y0m = int(round(yc - 7))
            tipo = "DEBITO" if (arr[y0m : y0m + 8, 943:952] < 200).sum() >= 4 else "CREDITO"

            if prev_c is None:
                mv_c = int("".join(d[0] for d in m_digs)) if m_digs else None
                sv_c = int("".join(d[0] for d in s_digs)) if s_digs else None
                ok = True
            else:
                mv_c, sv_c, ok = _solve_balance_pair(prev_c, m_digs, tipo, s_digs)

            if ok:
                exact_ok += 1
            if sv_c is not None:
                prev_c = sv_c

            dia = "".join(
                _match_grid_cell(arr, yc, xc, n_chars, n_mat)[0] or "" for xc in _DIA_XS
            )
            serial = "".join(
                _match_grid_cell(arr, yc, xc, n_chars, n_mat)[0] or "" for xc in _SER_XS
            )
            monto = round(mv_c / 100.0, 2) if mv_c is not None else None
            saldo = round(sv_c / 100.0, 2) if sv_c is not None else None
            referencia = decode_ref_strip(arr, yc, serial, monto)

            movements.append(
                Movement(
                    dia=dia,
                    serial=serial,
                    referencia=referencia,
                    monto=monto,
                    tipo=tipo,
                    saldo=saldo,
                    pagina=pno + 1,
                )
            )
            page_count += 1
        print(f"[convertidor] Cuadrícula pág. {pno + 1}/{doc.page_count} → {page_count} movimientos", flush=True)

    if not movements or (exact_ok / len(movements)) < 0.80:
        return None
    print(
        f"[convertidor] Verificación matemática de saldos: {exact_ok}/{len(movements)} "
        f"({100.0 * exact_ok / len(movements):.2f}% exactos al céntimo)",
        flush=True,
    )
    return movements


def convert_pdf(pdf_path: Path, out_path: Path | None = None, scale: float = 2.5) -> Path:
    pdf_path = pdf_path.expanduser().resolve()
    if not pdf_path.exists():
        raise FileNotFoundError(f"No existe el PDF: {pdf_path}")
    if out_path is None:
        out_path = pdf_path.with_suffix(".xlsx")
    else:
        out_path = out_path.expanduser().resolve()

    print(f"[convertidor] PDF: {pdf_path}")
    quality = pdf_scan_quality(pdf_path)
    lowres = bool(quality["low_quality"])
    print(
        f"[convertidor] Calidad de escaneo: ~{quality['avg_width']:.0f}px, "
        f"{quality['pages']} páginas"
        + (" → modo baja calidad" if lowres else "")
    )

    doc = fitz.open(pdf_path)

    all_dets: list[Detection] = []
    movements: list[Movement] = []
    used_grid = False

    if lowres:
        print("[convertidor] Intentando decodificación por cuadrícula fija BDV...", flush=True)
        grid_movs = _parse_lowres_bdv_grid(doc)
        if grid_movs is not None:
            movements = grid_movs
            used_grid = True

    if not used_grid:
        reader = get_reader()
        for i, page in enumerate(doc, 1):
            print(f"[convertidor] OCR página {i}/{doc.page_count}...", flush=True)
            if lowres:
                page_movs = parse_movements_lowres(reader, page, page_num=i)
            else:
                dets = ocr_page(reader, page, scale=scale)
                all_dets.extend(dets)
                page_movs = parse_movements(dets, page_num=i)
            print(f"[convertidor]   → {len(page_movs)} movimientos", flush=True)
            movements.extend(page_movs)

    if lowres:
        meta = meta_desde_nombre(pdf_path)
        if used_grid:
            # Extraer Titular/Cuenta/Periodo del encabezado de la pág. 1 si es posible
            try:
                reader = get_reader()
                p1_img = _page_image(doc[0], target_width=2400)
                top_img = p1_img[: int(p1_img.shape[0] * 0.44), :, :]
                top_res = reader.readtext(top_img, detail=1, paragraph=False)
                top_dets = [
                    Detection(
                        y=float(min(p[1] for p in b)),
                        x1=float(min(p[0] for p in b)),
                        x2=float(max(p[0] for p in b)),
                        text=_clean_text(str(t)),
                        conf=float(c),
                    )
                    for b, t, c in top_res
                    if _clean_text(str(t))
                ]
                ocr_meta = extract_meta(top_dets)
                meta.titular = ocr_meta.titular or meta.titular
                meta.cuenta = ocr_meta.cuenta or meta.cuenta
                meta.periodo = ocr_meta.periodo or meta.periodo
                meta.anio = ocr_meta.anio or meta.anio
                meta.producto = ocr_meta.producto or meta.producto
            except Exception:
                pass
            movements = normalize_movement_days(movements)
        else:
            if not meta.periodo:
                meta.periodo = "ESCANEO BAJA CALIDAD"
            movements = normalize_movement_days(movements)
            movements = reconcile_balances(movements)
    else:
        meta = extract_meta(all_dets)
        movements = normalize_movement_days(movements)

    # Corregir CREDITO/DEBITO según cambio de saldo (más fiable que el '-' del OCR)
    for i in range(1, len(movements)):
        prev, cur = movements[i - 1], movements[i]
        if prev.saldo is None or cur.saldo is None or cur.monto is None:
            continue
        delta = round(float(cur.saldo) - float(prev.saldo), 2)
        if abs(abs(delta) - float(cur.monto)) <= 0.05 and abs(delta) > 0:
            cur.tipo = "CREDITO" if delta > 0 else "DEBITO"

    print(f"[convertidor] Total movimientos: {len(movements)}")
    write_excel(movements, meta, out_path)
    print(f"[convertidor] Excel guardado: {out_path}")
    return out_path


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convierte un estado de cuenta PDF (BDV escaneado) a Excel en una sola hoja."
    )
    parser.add_argument("pdf", help="Ruta al PDF")
    parser.add_argument("-o", "--output", help="Ruta del Excel de salida (.xlsx)")
    parser.add_argument(
        "--scale",
        type=float,
        default=2.5,
        help="Escala de render del PDF para OCR (default 2.5)",
    )
    args = parser.parse_args(argv)

    try:
        convert_pdf(Path(args.pdf), Path(args.output) if args.output else None, scale=args.scale)
    except Exception as exc:
        print(f"[convertidor] ERROR: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
