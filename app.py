import re
from flask import Flask, render_template, render_template_string, request, send_file, jsonify, redirect, url_for, Response
from jinja2 import ChoiceLoader, FileSystemLoader, DictLoader
from markupsafe import escape
from pathlib import Path
from datetime import datetime, timedelta
from PIL import Image, ImageOps, ImageEnhance
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import mm
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from collections import Counter
from http.server import ThreadingHTTPServer
from urllib.parse import quote, urlsplit
import subprocess, tempfile, csv, io, json, re, uuid, statistics, shutil, os, traceback, unicodedata, threading, http.client, time, hmac, hashlib

import orders_app
from scanner_templates import SCANNER_TEMPLATES, SCANNER_CSS

ROOT = Path(__file__).resolve().parent
TEMPLATES_DIR = ROOT / "templates"
STATIC_DIR = ROOT / "static"
app = Flask(__name__, template_folder=str(TEMPLATES_DIR), static_folder=str(STATIC_DIR))
# Respaldo embebido: si Render no encuentra/copió templates/, Jinja usa estas plantillas incluidas en Python.
app.jinja_loader = ChoiceLoader([
    FileSystemLoader(str(TEMPLATES_DIR)),
    DictLoader(SCANNER_TEMPLATES),
])
app.secret_key = os.environ.get("SECRET_KEY", "cuponera-v19-dual")


def talma_display_area(area):
    value = str(area or "").strip().upper()
    compact = re.sub(r"[^A-Z0-9]", "", value)
    if compact in {"PAX", "PAXHANDLING", "PAXHANDLINGAREA", "FAX"}:
        return "PAX"
    if compact in {"RAMPA", "RANPA", "RAMFA", "RAMP"}:
        return "RAMPA"
    if compact in {"CARGA", "CARCA", "CARG"}:
        return "CARGA"
    if compact == "OMA":
        return "OMA"
    return value


def talma_area_sql_filter(area):
    """Devuelve una condición SQL robusta para el filtro de áreas TALMA.

    Los registros históricos pueden contener pequeñas variaciones de formato
    (espacios, puntos, guiones, etc.) o nombres equivalentes como
    PAXHANDLING/FAX. Se normalizan igual que talma_display_area().
    """
    canonical = talma_display_area(area)
    if not canonical:
        return "", []

    # SQLite no dispone de REGEXP por defecto. Encadenamos REPLACE para
    # quitar los separadores más habituales y comparar la versión compacta.
    compact_sql = (
        "REPLACE(REPLACE(REPLACE(REPLACE(REPLACE("
        "UPPER(TRIM(o.area)),' ',''),'.',''),'-',''),'/',''),'_','')"
    )
    aliases = {
        "PAX": ("PAX", "PAXHANDLING", "PAXHANDLINGAREA", "FAX"),
        "RAMPA": ("RAMPA", "RANPA", "RAMFA", "RAMP"),
        "CARGA": ("CARGA", "CARCA", "CARG"),
        "OMA": ("OMA",),
    }
    values = aliases.get(canonical)
    if values:
        placeholders = ",".join("?" for _ in values)
        return f"{compact_sql} IN ({placeholders})", list(values)

    return "UPPER(TRIM(o.area))=?", [canonical]



# Configuración compartida del portal TALMA.
CONFIG = {"secret_key": app.secret_key}

def esc(value):
    """Escapa valores antes de insertarlos en HTML generado por el portal TALMA."""
    return str(escape("" if value is None else value))

def page(title: str, body: str, *, show_topbar: bool = True) -> str:
    """Página HTML base usada por el portal privado TALMA."""
    return f"""<!doctype html>
<html lang=\"es\">
<head>
<meta charset=\"utf-8\">
<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">
<meta name=\"robots\" content=\"noindex,nofollow\">
<title>{esc(title)} — Urpicha Restaurante</title>
<style>{SCANNER_CSS}
:root{{--brand:#1d637a;--brand-dark:#174e60;--ink:#182b39;--muted:#607181;--line:#dfe6eb;--canvas:#f3f5f8;--surface:#edf3f6;--gold:#bd8b3d}}
body{{position:relative;font-family:"Segoe UI Variable","Segoe UI",system-ui,-apple-system,sans-serif;background:var(--canvas);color:var(--ink);line-height:1.5}}
.brand-watermark{{position:absolute;z-index:1;pointer-events:none;right:2vw;bottom:190px;width:min(28vw,340px);height:min(24vh,210px);background:url('/static/urpicha-system-logo.png') center/contain no-repeat;opacity:.075;mix-blend-mode:multiply}}
body>*:not(.brand-watermark){{position:relative;z-index:2}}
.wrap{{max-width:1280px;margin:30px auto;padding:20px}}
.narrow{{max-width:560px}}
.card{{background:#fff;padding:26px;border:1px solid var(--line);border-radius:18px;box-shadow:0 8px 24px rgba(20,47,62,.05);margin-bottom:20px}}
h1,h2,h3{{line-height:1.2;letter-spacing:-.025em;color:#203849}}
h1{{font-size:30px}}
input,select,textarea{{border-color:#d1dce3;border-radius:11px;padding:12px 13px;font:inherit;color:var(--ink);transition:border-color .16s,box-shadow .16s}}
input:focus,select:focus,textarea:focus{{outline:0;border-color:#2b7183;box-shadow:0 0 0 3px rgba(43,113,131,.15)}}
button,.button,.btn{{border-radius:11px;background:var(--brand);padding:11px 16px;font-weight:750;transition:background .16s,transform .16s,box-shadow .16s}}
button:hover,.button:hover,.btn:hover{{background:var(--brand-dark);box-shadow:0 5px 14px rgba(20,72,91,.17);transform:translateY(-1px)}}
.button.secondary,.btn.secondary,.secondary{{background:#e7eff3;color:#294b5d}}
.button.secondary:hover,.btn.secondary:hover,.secondary:hover{{background:#d8e6ec}}
.topbar{{background:linear-gradient(110deg,#142f3e,#1d5264);padding:14px clamp(16px,3vw,32px);box-shadow:0 4px 18px rgba(20,47,62,.16)}}
.topbar strong{{font-size:18px;letter-spacing:.01em}}
.wrap.narrow{{max-width:520px;margin:clamp(30px,7vh,76px) auto}}
.wrap.narrow .card{{padding:clamp(22px,5vw,34px)}}
.wrap.narrow input[type=password]{{width:100%;box-sizing:border-box}}
.wrap.narrow button{{width:100%;margin-top:10px;min-height:46px}}
.actions{{display:flex;gap:10px;align-items:center;flex-wrap:wrap}}
.btn{{display:inline-flex;align-items:center;justify-content:center;border:0;border-radius:11px;padding:11px 15px;background:var(--brand);color:#fff;text-decoration:none;font-weight:750}}
.btn.secondary{{background:#e9f0eb;color:#294b3f}}
.muted{{color:#5f6b76}}
.notice{{padding:12px 14px;border-radius:8px;background:#e9f6ef;margin:12px 0}}
.notice.error{{background:#fdecea;color:#8a1c13;border-left:5px solid #b42318}}
.grid{{display:grid;gap:16px}}
.grid3{{grid-template-columns:repeat(3,minmax(0,1fr))}}
.stat{{background:#fff;border:1px solid #d8dfe6;border-radius:14px;padding:18px;font-weight:700}}
.stat b{{display:block;font-size:28px;margin-top:6px}}
.table-wrap{{overflow:auto}}
@media(max-width:800px){{.grid3{{grid-template-columns:1fr}}}}
.topbar{{color:#fff;display:flex;align-items:center;gap:12px}}
.topbar-brand{{display:flex;align-items:center;gap:12px;min-width:0}}
.brand-mark{{display:grid;place-items:center;width:38px;height:38px;flex:0 0 38px;border-radius:11px;background:#1d637a;color:#fff;font-size:19px;font-weight:900}}

.topbar strong{{font-size:18px;line-height:1.2}}

.site-footer{{color:var(--muted);border-color:var(--line);background:rgba(255,255,255,.55)}}
.admin-nav{{background:linear-gradient(110deg,#142f3e,#1d5264);border-color:#284b5c}}
.admin-nav a.active{{background:#2b5267;color:#fff}}
.system-card{{border-color:var(--line);border-radius:20px;box-shadow:0 8px 24px rgba(20,47,62,.05)}}
.system-card.policia{{border-color:#bfd0d7}}
.badge.talma{{background:#e5eff3;color:#1d637a}}
.badge.policia{{background:#e8eef2;color:#35566a}}

@media(max-width:800px){{.topbar{{padding:12px 16px}}.wrap{{padding:16px;margin:18px auto}}.card{{padding:20px}}h1{{font-size:26px}}}}
@media print{{.brand-watermark{{display:none!important}}}}
</style>
</head>
<body><div class="brand-watermark" aria-hidden="true"></div>{'<div class="topbar"><div class="topbar-brand"><span class="brand-mark" aria-hidden="true">U</span><strong>URPICHA</strong></div></div>' if show_topbar else ''}
{body}
<footer class="site-footer">
<img class="footer-logo" src="/static/urpicha-system-logo.png" alt="Urpicha System">
<strong>Soporte del sistema</strong><br>
Cualquier duda o sugerencia respecto al sistema, comunicarse por:<br>
931099267 &nbsp;|&nbsp; 921682225 &nbsp;|&nbsp; sebasoa0711@gmail.com
<br><span>Todos los derechos reservados · Urpicha Restaurante</span>
</footer>
<style>.site-footer{{text-align:center;color:#667085;padding:28px 16px;font-size:13px;line-height:1.6;border-top:1px solid #d8dfe6;margin-top:28px;background:#fff}}.footer-logo{{display:block;width:148px;height:112px;object-fit:contain;border:0;outline:0;box-shadow:none;margin:0 auto 8px;border-radius:0;background:transparent}}</style>
</body>
</html>"""
DATA_ROOT = Path(os.environ.get("DATA_DIR", str(ROOT / "datos"))).expanduser().resolve()
SCANNER_ROOT = DATA_ROOT / "scanners"
UPLOADS = SCANNER_ROOT / "uploads"
OUTPUTS = SCANNER_ROOT / "outputs"

UPLOADS.mkdir(parents=True, exist_ok=True)
OUTPUTS.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Configuración por sistema
# ---------------------------------------------------------------------------
SISTEMAS = {
    "talma": {
        "titulo": "TALMA",
        "subtitulo": "Carga la captura del Excel de pedidos TALMA. Antes de leerla podrás ajustar las columnas.",
        "ayuda": "Sistema TALMA: código, nombre, área (RAMPA, PAX, CARGA, OMA), entrada, segundo y observación.",
        "data_file": SCANNER_ROOT / "datos_talma.json",
        "cols": ["registro", "fecha", "sede", "codigo", "nombre", "area", "entrada", "segundo", "observacion"],
        "areas": ["RAMPA", "PAX", "CARGA", "OMA"],
        "label_entrada": "ENTRADA",
        "label_segundo": "SEGUNDO",
        "label_observacion": "OBSERVACIÓN",
        "default_entry": 0.455,
        "default_second": 0.545,
        "default_observation": 0.685,
        "excel_headers": ["Registro", "Fecha", "Sede", "Código", "Nombre", "N° Almuerzo", "Área", "Entrada", "Segundo", "Observación"],
        "excel_widths": [24, 15, 12, 14, 30, 14, 12, 28, 34, 50],
        "pdf_prefix": "talma",
        "header_label": None,  # usa área
    },
    "policia": {
        "titulo": "POLICÍA",
        "subtitulo": "Carga la captura de la planilla PNP. Ajusta las barras de Entrada, Plato de fondo y Sugerencias.",
        "ayuda": "Sistema POLICÍA: N°, nombre y apellido, entrada, plato de fondo y sugerencias. Sin columna de área.",
        "data_file": SCANNER_ROOT / "datos_policia.json",
        "cols": ["numero", "nombre", "entrada", "segundo", "observacion"],
        "areas": [],
        "label_entrada": "ENTRADA",
        "label_segundo": "PLATO DE FONDO",
        "label_observacion": "SUGERENCIAS",
        # Formato PNP de la captura de Excel: C empieza ~33%, D ~56.6%, E ~79.8%.
        "default_entry": 0.330,
        "default_second": 0.566,
        "default_observation": 0.798,
        "excel_headers": ["N°", "Nombre y apellido", "N° Almuerzo", "Entrada", "Plato de fondo", "Sugerencias"],
        "excel_widths": [8, 42, 14, 28, 34, 28],
        "pdf_prefix": "policia",
        "header_label": "POLICÍA",
    },
}

# Compatibilidad: migrar datos antiguos si existen
_legacy = SCANNER_ROOT / "datos_actuales.json"
_talma_data = SISTEMAS["talma"]["data_file"]
if _legacy.exists() and not _talma_data.exists():
    try:
        shutil.copy(_legacy, _talma_data)
    except OSError:
        pass


def cfg(sistema: str) -> dict:
    key = (sistema or "").strip().lower()
    if key not in SISTEMAS:
        raise RuntimeError(f"Sistema desconocido: {sistema}")
    return SISTEMAS[key]


def repair_mojibake(value: str) -> str:
    """Repara texto UTF-8 interpretado por error como Windows-1252/Latin-1."""
    value = value or ""
    markers = ("Ã", "Â", "â€", "â€™", "â€œ", "â€\u009d", "ðŸ", "�")
    for _ in range(3):
        if not any(marker in value for marker in markers):
            break
        repaired = None
        for encoding in ("cp1252", "latin-1"):
            try:
                candidate = value.encode(encoding).decode("utf-8")
            except (UnicodeEncodeError, UnicodeDecodeError):
                continue
            if candidate != value:
                repaired = candidate
                break
        if repaired is None:
            break
        value = repaired
    return value


def remove_vowel_accents(value: str) -> str:
    """Quita tildes y diéresis, pero conserva correctamente la letra ñ."""
    protected = value.replace("ñ", "__ENYE_LOWER__").replace("Ñ", "__ENYE_UPPER__")
    decomposed = unicodedata.normalize("NFD", protected)
    without_marks = "".join(char for char in decomposed if unicodedata.category(char) != "Mn")
    return without_marks.replace("__ENYE_LOWER__", "ñ").replace("__ENYE_UPPER__", "Ñ")


def clean_text(text: str, preserve_accents: bool = False) -> str:
    """Limpia OCR/codificación. Por compatibilidad TALMA quita tildes salvo que se pidan."""
    value = str(text or "")
    for stray in ("™", "®", "©", "�"):
        value = value.replace(stray, "")
    value = repair_mojibake(value)
    value = unicodedata.normalize("NFC", value)

    replacements = {
        "\u00a0": " ",
        "\u200b": "",
        "\ufeff": "",
        "|": " ",
        "™": "",
        "®": "",
        "©": "",
        "�": "",
        "â€”": "-",
        "â€“": "-",
        "â€™": "'",
        "â€œ": '"',
        "â€\u009d": '"',
        "Ã": "",
        "Â": "",
        "â": "",
    }
    for bad, good in replacements.items():
        value = value.replace(bad, good)

    allowed_punctuation = set(" .,:;!?¿¡'\"()/-+&°#%")
    chars = []
    for char in value:
        category = unicodedata.category(char)
        if char.isspace() or char in allowed_punctuation or category[0] in ("L", "N"):
            chars.append(char)
    value = "".join(chars)
    value = re.sub(r"\s+", " ", value).strip()
    if not preserve_accents:
        value = remove_vowel_accents(value)
    return value


def clean_text_unicode(text: str) -> str:
    """Limpia el texto conservando tildes, diéresis, ñ y signos españoles válidos."""
    return clean_text(text, preserve_accents=True)


def pdf_text(text: str, preserve_accents: bool = False) -> str:
    """Texto seguro para las fuentes PDF incorporadas, conservando acentos cuando corresponde."""
    value = clean_text(text, preserve_accents=preserve_accents)
    return value.encode("cp1252", "ignore").decode("cp1252")


def find_tesseract():
    candidates = [
        shutil.which("tesseract"),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
    ]
    for candidate in candidates:
        if candidate and Path(candidate).exists():
            return str(candidate)
    return None


def available_languages(exe):
    try:
        result = subprocess.run(
            [exe, "--list-langs"],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=15,
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0,
        )
        return [line.strip() for line in result.stdout.splitlines()[1:] if line.strip()]
    except Exception:
        return []


def run_tesseract_tsv(image):
    exe = find_tesseract()
    if not exe:
        raise RuntimeError("Tesseract OCR no está instalado. Ejecuta instalar_ocr.bat.")

    languages = available_languages(exe)
    language = "spa" if "spa" in languages else ("eng" if "eng" in languages else None)

    image = ImageOps.grayscale(image)
    if image.width < 1800:
        ratio = 1800 / image.width
        image = image.resize((1800, int(image.height * ratio)))
    image = ImageEnhance.Contrast(image).enhance(1.55)

    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as temp:
        image.save(temp.name)
        temp_path = temp.name

    try:
        cmd = [exe, temp_path, "stdout"]
        if language:
            cmd.extend(["-l", language])
        cmd.extend(["--oem", "3", "--psm", "6", "--dpi", "300", "-c", "preserve_interword_spaces=1", "tsv"])

        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0,
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip() or "Tesseract no pudo leer la imagen.")
        return result.stdout, image.size
    finally:
        try:
            os.unlink(temp_path)
        except OSError:
            pass


def run_tesseract_tsv_policia(image):
    """OCR especial para la planilla PNP.

    El formato de POLICÍA viene como captura de Excel con líneas de cuadrícula.
    En este tipo de imagen, el preprocesado fuerte + PSM 6 mezcla las celdas;
    PSM 3 sobre la captura casi original conserva mucho mejor cada fila.
    """
    exe = find_tesseract()
    if not exe:
        raise RuntimeError("Tesseract OCR no está instalado. Ejecuta instalar_ocr.bat.")

    languages = available_languages(exe)
    language = "spa" if "spa" in languages else ("eng" if "eng" in languages else None)

    # Mantener la cuadrícula y el texto tal como aparecen en Excel. Solo se amplían
    # capturas realmente pequeñas para que Tesseract no pierda caracteres.
    working = image.convert("RGB")
    if working.width < 900:
        ratio = 900 / working.width
        working = working.resize(
            (900, int(working.height * ratio)),
            Image.Resampling.LANCZOS,
        )

    with tempfile.NamedTemporaryFile(suffix=".png", delete=False) as temp:
        working.save(temp.name)
        temp_path = temp.name

    try:
        cmd = [exe, temp_path, "stdout"]
        if language:
            cmd.extend(["-l", language])
        cmd.extend([
            "--oem", "3",
            "--psm", "3",
            "--dpi", "300",
            "-c", "preserve_interword_spaces=1",
            "tsv",
        ])
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=90,
            creationflags=subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0,
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr.strip() or "Tesseract no pudo leer la imagen de POLICÍA.")
        return result.stdout, working.size
    finally:
        try:
            os.unlink(temp_path)
        except OSError:
            pass


def parse_words(tsv, preserve_accents=False):
    words = []
    reader = csv.DictReader(io.StringIO(tsv), delimiter="\t")
    for row in reader:
        text = clean_text(row.get("text"), preserve_accents=preserve_accents)
        try:
            confidence = float(row.get("conf", "-1"))
            x = int(row.get("left", "0"))
            y = int(row.get("top", "0"))
            w = int(row.get("width", "0"))
            h = int(row.get("height", "0"))
        except (ValueError, TypeError):
            continue
        if not text or confidence < 0:
            continue
        words.append({
            "text": text,
            "x": x,
            "right": x + w,
            "cx": x + w / 2,
            "cy": y + h / 2,
            "conf": confidence,
        })
    return words


def cluster_rows(words, image_height):
    tolerance = max(11, image_height * 0.012)
    rows = []
    for word in sorted(words, key=lambda item: (item["cy"], item["x"])):
        best = None
        best_distance = None
        for row in rows[-4:]:
            distance = abs(word["cy"] - row["center"])
            if distance <= tolerance and (best_distance is None or distance < best_distance):
                best = row
                best_distance = distance
        if best is None:
            rows.append({"center": word["cy"], "words": [word]})
        else:
            best["words"].append(word)
            best["center"] = statistics.mean(item["cy"] for item in best["words"])
    return sorted(rows, key=lambda row: row["center"])


def area_value(text):
    compact = re.sub(r"[^A-Z]", "", clean_text(text).upper())
    aliases = {
        "RAMPA": "RAMPA", "RANPA": "RAMPA", "RAMFA": "RAMPA", "RAMP": "RAMPA",
        "PAX": "PAX", "FAX": "PAX",
        "CARGA": "CARGA", "CARCA": "CARGA", "CARG": "CARGA",
        "OMA": "OMA",
    }
    return aliases.get(compact, "")


def identify_area_word(words, code_index):
    for index in range(code_index + 1, len(words)):
        value = area_value(words[index]["text"])
        if value:
            return index, value
    return None, ""


def extract_rows_talma(image_path, entry_start, second_start, observation_start):
    image = Image.open(image_path).convert("RGB")
    tsv, processed_size = run_tesseract_tsv(image)
    processed_width, processed_height = processed_size
    words = parse_words(tsv)
    grouped = cluster_rows(words, processed_height)

    if not (0.0 < entry_start < second_start < observation_start < 1.0):
        raise RuntimeError("Las líneas de columnas no están ordenadas correctamente.")

    output = []
    for group in grouped:
        row_words = sorted(group["words"], key=lambda item: item["x"])

        code_index = None
        code = ""
        for index, word in enumerate(row_words):
            digits = re.sub(r"\D", "", word["text"])
            if 7 <= len(digits) <= 9:
                position = word["cx"] / processed_width
                if 0.17 <= position <= 0.38:
                    code_index = index
                    code = digits
                    break
        if code_index is None:
            continue

        area_index, area = identify_area_word(row_words, code_index)
        if area_index is None:
            area_index = len(row_words)

        def joined(items):
            return clean_text(" ".join(item["text"] for item in items))

        code_x = row_words[code_index]["cx"] / processed_width
        before_code = row_words[:code_index]
        dates = [w for w in before_code if re.search(r"\d{1,2}/\d{1,2}/\d{4}", w["text"])]
        registro_words = []
        fecha_words = []
        sede_words = []
        if dates:
            first_date_index = before_code.index(dates[0])
            registro_words = before_code[:first_date_index + 1]
            remaining = before_code[first_date_index + 1:]
            if remaining and re.search(r"\d{1,2}/\d{1,2}/\d{4}", remaining[0]["text"]):
                fecha_words = [remaining[0]]
                sede_words = remaining[1:]
            else:
                fecha_words = dates[1:2]
                if len(dates) > 1:
                    second_idx = before_code.index(dates[1])
                    sede_words = before_code[second_idx + 1:]
                else:
                    sede_words = remaining
        else:
            sede_words = before_code

        name_words = row_words[code_index + 1:area_index]
        after_area = row_words[area_index + 1:] if area_index < len(row_words) else []

        entry_words = [
            w for w in after_area
            if entry_start <= w["cx"] / processed_width < second_start
        ]
        second_words = [
            w for w in after_area
            if second_start <= w["cx"] / processed_width < observation_start
        ]
        observation_words = [
            w for w in after_area
            if w["cx"] / processed_width >= observation_start
        ]

        row = {
            "registro": joined(registro_words),
            "fecha": joined(fecha_words),
            "sede": joined(sede_words),
            "codigo": code,
            "nombre": joined(name_words),
            "area": area,
            "entrada": joined(entry_words),
            "segundo": joined(second_words),
            "observacion": joined(observation_words),
        }

        warnings = []
        if not row["nombre"]:
            warnings.append("Nombre vacío")
        if not row["area"]:
            warnings.append("Área no reconocida")
        if not row["entrada"]:
            warnings.append("Entrada vacía: revisa la línea roja Entrada/Segundo")
        if not row["segundo"]:
            warnings.append("Segundo vacío: revisa la línea roja Segundo/Observación")
        if area_value(row["entrada"]):
            warnings.append("Entrada contiene un área")
        if area_value(row["segundo"]):
            warnings.append("Segundo contiene un área")
        row["_warnings"] = warnings
        output.append(row)

    if not output:
        raise RuntimeError("No se detectaron filas. Verifica que la captura incluya la columna Código y que el texto sea legible.")
    return output


HEADER_HINTS = re.compile(
    r"NOMBRE|APELLIDO|ENTRADA|PLATO|FONDO|SUGEREN|OBSERV|SEGUNDO|CODIGO|ÁREA|AREA|SEDE|REGISTRO|FECHA|^N[°ºoO]?$",
    re.IGNORECASE,
)


def normalize_policia_name(value):
    """Corrige errores OCR muy comunes en los grados PNP sin tocar apellidos/nombres."""
    text = clean_text_unicode(value)
    text = re.sub(r"(?i)^TNTE\s*[.\-]?\s*PNP\b", "TNTE PNP", text)
    text = re.sub(r"(?i)^ST1\s*[.\-]?\s*PNP\b", "ST1 PNP", text)
    text = re.sub(r"(?i)^ST3\s*[.\-]?\s*PNP\b", "ST3 PNP", text)
    # En esta planilla S2 suele ser leído como 2, 52, $2, s2 o S2.PNP.
    text = re.sub(r"(?i)^(?:S2|52|2)\s*[.\-]?\s*PNP\b", "S2 PNP", text)
    text = re.sub(r"(?i)\bPNP\b", "PNP", text)
    return clean_text_unicode(text)


def _match_case(original, replacement):
    if original.isupper():
        return replacement.upper()
    if original[:1].isupper():
        return replacement[:1].upper() + replacement[1:]
    return replacement


def normalize_policia_menu_text(value):
    """Conserva/restaura tildes frecuentes que OCR inglés suele perder o leer como 'e'."""
    text = clean_text_unicode(value)
    # Con Tesseract sin el paquete SPA, una ó pequeña suele reconocerse como 'e'.
    # Las sustituciones se limitan a vocabulario de comida para no alterar nombres.
    accent_fixes = {
        "limon": "limón", "limen": "limón",
        "lechon": "lechón", "lechen": "lechón",
        "salpicon": "salpicón", "salpicen": "salpicón",
        "pure": "puré",
        "atun": "atún", "jamon": "jamón", "camaron": "camarón",
        "chicharron": "chicharrón", "tallarin": "tallarín",
        "brocoli": "brócoli", "platano": "plátano", "maiz": "maíz",
        "aji": "ají", "higado": "hígado", "oregano": "orégano",
        "albondiga": "albóndiga", "albondigas": "albóndigas",
        "menesron": "menesrón", "menestron": "menestrón",
        "menu": "menú", "porcion": "porción", "guarnicion": "guarnición",
    }
    for wrong, right in accent_fixes.items():
        pattern = re.compile(rf"(?i)(?<![A-Za-zÁÉÍÓÚÜÑáéíóúüñ]){re.escape(wrong)}(?![A-Za-zÁÉÍÓÚÜÑáéíóúüñ])")
        text = pattern.sub(lambda m: _match_case(m.group(0), right), text)
    return clean_text_unicode(text)


def extract_rows_policia(image_path, entry_start, second_start, observation_start):
    """Extrae la planilla PNP: N° | Nombre | Entrada | Plato de fondo | Sugerencias.

    A diferencia de TALMA, la captura PNP incluye los números de fila de Excel a la
    izquierda. Se usa un OCR específico y se toma como N° el número dentro de la
    primera columna de la tabla, ignorando el número de fila de Excel.
    """
    image = Image.open(image_path).convert("RGB")
    tsv, processed_size = run_tesseract_tsv_policia(image)
    processed_width, processed_height = processed_size
    words = parse_words(tsv, preserve_accents=True)
    grouped = cluster_rows(words, processed_height)

    if not (0.0 < entry_start < second_start < observation_start < 1.0):
        raise RuntimeError("Las líneas de columnas no están ordenadas correctamente.")

    output = []
    for group in grouped:
        row_words = sorted(group["words"], key=lambda item: item["x"])
        if not row_words:
            continue

        def joined(items):
            return clean_text_unicode(" ".join(item["text"] for item in items))

        # Todo lo anterior a ENTRADA contiene: [número de fila Excel] [N°] [nombre].
        left_words = [w for w in row_words if w["cx"] / processed_width < entry_start]

        # El N° real está dentro de la tabla. El número de fila de Excel queda mucho
        # más pegado al borde izquierdo y se excluye con este margen. Elegimos el
        # primer número corto de la zona N°; así tampoco confundimos "S2" con N°.
        number_candidates = []
        number_min_x = max(0.03, entry_start * 0.09)
        number_max_x = min(entry_start * 0.30, entry_start - 0.02)
        for index, word in enumerate(left_words):
            digits = re.sub(r"\D", "", word["text"])
            position = word["cx"] / processed_width
            if digits and len(digits) <= 3 and number_min_x <= position <= number_max_x:
                number_candidates.append((index, word, digits))

        if not number_candidates:
            continue

        number_index, _, numero = number_candidates[0]
        name_items = left_words[number_index + 1:]
        nombre = normalize_policia_name(joined(name_items))

        # Una fila PNP válida siempre debe tener un nombre razonable. Esto descarta
        # encabezados, fecha, letras de columnas de Excel y filas vacías.
        if not nombre or len(re.sub(r"[^A-Za-zÁÉÍÓÚÜÑáéíóúüñ]", "", nombre)) < 4:
            continue

        entry_words = [
            w for w in row_words
            if entry_start <= w["cx"] / processed_width < second_start
        ]
        second_words = [
            w for w in row_words
            if second_start <= w["cx"] / processed_width < observation_start
        ]
        observation_words = [
            w for w in row_words
            if w["cx"] / processed_width >= observation_start
        ]

        row = {
            "numero": numero,
            "nombre": nombre,
            "entrada": normalize_policia_menu_text(joined(entry_words)),
            "segundo": normalize_policia_menu_text(joined(second_words)),
            "observacion": normalize_policia_menu_text(joined(observation_words)),
        }

        warnings = []
        if not row["entrada"]:
            warnings.append("Entrada vacía: revisa la línea de Entrada")
        if not row["segundo"]:
            warnings.append("Plato de fondo vacío: revisa la línea de Plato de fondo")
        row["_warnings"] = warnings
        output.append(row)

    if not output:
        raise RuntimeError(
            "No se detectaron filas de POLICÍA. Verifica que la captura tenga el formato "
            "N°, Nombre y apellido, Entrada, Plato de fondo y Sugerencias, y ajusta las barras."
        )
    return output


def extract_rows(sistema, image_path, entry_start, second_start, observation_start):
    if sistema == "policia":
        return extract_rows_policia(image_path, entry_start, second_start, observation_start)
    return extract_rows_talma(image_path, entry_start, second_start, observation_start)


def save_rows(sistema, rows):
    path = cfg(sistema)["data_file"]
    path.write_text(json.dumps(rows, ensure_ascii=False, indent=2), encoding="utf-8")


def load_rows(sistema):
    path = cfg(sistema)["data_file"]
    if not path.exists():
        return []
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        return []


@app.errorhandler(Exception)
def error_handler(error):
    detail = traceback.format_exc()
    try:
        return render_template("error.html", message=str(error), detail=detail), 500
    except Exception:
        # Último recurso para que un fallo de plantilla nunca termine como 502 opaco.
        return Response(
            "<!doctype html><html lang='es'><meta charset='utf-8'><title>Error</title>"
            "<body style='font-family:Segoe UI,system-ui,sans-serif;padding:24px'><h1>Error del panel</h1><p>"
            + str(escape(str(error)))
            + "</p><pre style='white-space:pre-wrap'>"
            + str(escape(detail))
            + "</pre><p><a href='/admin/dashboard'>Volver al panel</a></p></body></html>",
            status=500,
            mimetype="text/html",
        )


@app.get("/admin/scanner-style.css")
def scanner_style():
    return Response(SCANNER_CSS, mimetype="text/css")



@app.get("/admin/talma/usuarios")
def talma_users_legacy():
    # Ruta antigua: el apartado actual de personas TALMA está en /talma/usuarios.
    return redirect("/talma/usuarios")


@app.post("/admin/talma/usuarios")
def talma_users_create_legacy():
    return redirect("/talma/usuarios")


@app.post("/admin/talma/usuarios/editar")
def talma_users_edit_legacy():
    return redirect("/talma/usuarios")


@app.get("/admin/talma/usuarios/eliminar")
def talma_users_delete_legacy():
    return redirect("/talma/usuarios")


@app.get("/admin/scanners")
def index():
    rendered = render_template("index.html")
    rendered = re.sub(r'<section class="system-card policia">[\s\S]*?</section>', "", rendered, count=1)
    rendered = rendered.replace("Scanners de cuponeras", "Scanner de cuponeras")
    rendered = rendered.replace("Selecciona TALMA o POLICÍA.", "Gestiona la captura de cuponeras TALMA.")
    return rendered


@app.get("/admin/<any(talma,policia):sistema>/")
def system_home(sistema):
    c = cfg(sistema)
    rendered = render_template(
        "subir.html",
        sistema=sistema,
        titulo=c["titulo"],
        subtitulo=c["subtitulo"],
        ayuda=c["ayuda"],
        usuarios_url=url_for("talma_admin_users") if sistema == "talma" else "",
    )
    if sistema == "policia":
        rendered = rendered.replace(
            '<div class="panel-links">',
            '<div class="panel-links"><a class="button" href="/admin/policia/usuarios">Base de datos de personas</a>',
            1,
        )
    return rendered


@app.post("/admin/<any(talma,policia):sistema>/subir")
def upload_image(sistema):
    cfg(sistema)  # valida
    uploaded = request.files.get("imagen")
    if not uploaded or not uploaded.filename:
        raise RuntimeError("Selecciona una imagen.")
    suffix = Path(uploaded.filename).suffix.lower()
    if suffix not in (".png", ".jpg", ".jpeg", ".webp"):
        raise RuntimeError("La imagen debe ser PNG, JPG, JPEG o WEBP.")
    filename = f"{uuid.uuid4().hex}{suffix}"
    image_path = UPLOADS / filename
    uploaded.save(image_path)
    return redirect(url_for("calibrate", sistema=sistema, filename=filename))


@app.get("/admin/<any(talma,policia):sistema>/calibrar/<filename>")
def calibrate(sistema, filename):
    c = cfg(sistema)
    image_path = UPLOADS / Path(filename).name
    if not image_path.exists():
        raise RuntimeError("La imagen ya no existe. Vuelve a cargarla.")
    return render_template(
        "calibrar.html",
        sistema=sistema,
        titulo=c["titulo"],
        filename=image_path.name,
        entry_start=c["default_entry"],
        second_start=c["default_second"],
        observation_start=c["default_observation"],
        label_entrada=c["label_entrada"],
        label_segundo=c["label_segundo"],
        label_observacion=c["label_observacion"],
    )


@app.get("/admin/scanner-imagen/<filename>")
def uploaded_image(filename):
    image_path = UPLOADS / Path(filename).name
    if not image_path.exists():
        raise RuntimeError("Imagen no encontrada.")
    return send_file(image_path)


@app.post("/admin/<any(talma,policia):sistema>/procesar")
def process_image(sistema):
    c = cfg(sistema)
    filename = Path(request.form.get("filename", "")).name
    image_path = UPLOADS / filename
    if not filename or not image_path.exists():
        raise RuntimeError("La imagen no existe. Vuelve a cargarla.")
    try:
        entry_start = float(request.form.get("entry_start", c["default_entry"]))
        second_start = float(request.form.get("second_start", c["default_second"]))
        observation_start = float(request.form.get("observation_start", c["default_observation"]))
    except ValueError:
        raise RuntimeError("Los límites de columnas no son válidos.")

    rows = extract_rows(sistema, image_path, entry_start, second_start, observation_start)
    save_rows(sistema, rows)

    if sistema == "policia":
        return render_template("revisar_policia.html", rows=rows, filename=filename)
    return render_template(
        "revisar_talma.html",
        rows=rows,
        areas=c["areas"],
        filename=filename,
    )


@app.post("/admin/<any(talma,policia):sistema>/guardar")
def save_changes(sistema):
    c = cfg(sistema)
    received = json.loads(request.form.get("rows_json", "[]"))
    cleaned = []
    for row in received:
        cleaner = clean_text_unicode if sistema == "policia" else clean_text
        item = {column: cleaner(row.get(column, "")) for column in c["cols"]}
        if sistema == "talma":
            item["codigo"] = re.sub(r"\D", "", item.get("codigo", ""))
            item["area"] = area_value(item.get("area", ""))
        if sistema == "policia":
            item["numero"] = re.sub(r"\D", "", item.get("numero", ""))
            for field in ("entrada", "segundo", "observacion"):
                item[field] = normalize_policia_menu_text(item.get(field, ""))
        item["_warnings"] = []
        cleaned.append(item)
    save_rows(sistema, cleaned)
    return jsonify({"ok": True, "count": len(cleaned)})


def draw_centered_fit(pdf, text, center_x, y, max_width, font="Helvetica-Bold", max_size=16, min_size=9, preserve_accents=False):
    safe_text = pdf_text(text, preserve_accents=preserve_accents)
    size = max_size
    while size > min_size and pdf.stringWidth(safe_text, font, size) > max_width:
        size -= 1
    if pdf.stringWidth(safe_text, font, size) > max_width:
        original = safe_text
        while len(safe_text) > 4 and pdf.stringWidth(safe_text + "...", font, size) > max_width:
            safe_text = safe_text[:-1].rstrip()
        if safe_text != original:
            safe_text += "..."
    pdf.setFont(font, size)
    pdf.drawCentredString(center_x, y, safe_text)


def _wrap_lines_for_size(pdf, text, max_width, font, size, preserve_accents=False):
    words = pdf_text(text, preserve_accents=preserve_accents).split()
    if not words:
        return []
    lines = []
    current = ""
    for word in words:
        proposed = f"{current} {word}".strip()
        if pdf.stringWidth(proposed, font, size) <= max_width:
            current = proposed
            continue
        if current:
            lines.append(current)
            current = ""
        piece = ""
        for char in word:
            candidate = piece + char
            if piece and pdf.stringWidth(candidate, font, size) > max_width:
                lines.append(piece)
                piece = char
            else:
                piece = candidate
        current = piece
    if current:
        lines.append(current)
    return lines


def draw_text_in_box(
    pdf,
    text,
    x,
    top_y,
    max_width,
    max_height,
    font="Helvetica-Bold",
    max_size=18,
    min_size=10,
    max_lines=3,
    preserve_accents=False,
):
    safe_text = pdf_text(text, preserve_accents=preserve_accents)
    if not safe_text:
        return
    chosen_size = min_size
    chosen_lines = [safe_text]
    chosen_leading = min_size * 1.08
    for size in range(max_size, min_size - 1, -1):
        lines = _wrap_lines_for_size(pdf, safe_text, max_width, font, size, preserve_accents=preserve_accents)
        leading = size * 1.08
        required_height = size + max(0, len(lines) - 1) * leading
        if len(lines) <= max_lines and required_height <= max_height:
            chosen_size = size
            chosen_lines = lines
            chosen_leading = leading
            break
    if len(chosen_lines) > max_lines:
        chosen_lines = chosen_lines[:max_lines]
        last = chosen_lines[-1]
        suffix = "..."
        while last and pdf.stringWidth(last + suffix, font, chosen_size) > max_width:
            last = last[:-1].rstrip()
        chosen_lines[-1] = (last + suffix) if last else suffix
    pdf.setFont(font, chosen_size)
    baseline = top_y - chosen_size
    for line in chosen_lines:
        pdf.drawString(x, baseline, line)
        baseline -= chosen_leading


def count_order_values(rows, field, preserve_accents=False):
    counts = Counter()
    labels = {}
    for row in rows:
        value = clean_text(row.get(field, ""), preserve_accents=preserve_accents)
        if not value:
            continue
        key = value.casefold()
        counts[key] += 1
        labels.setdefault(key, value)
    return sorted(
        ((labels[key], amount) for key, amount in counts.items()),
        key=lambda item: (-item[1], item[0].casefold()),
    )


def fit_single_line(pdf, text, max_width, font="Helvetica", size=10, preserve_accents=False):
    value = pdf_text(text, preserve_accents=preserve_accents)
    if pdf.stringWidth(value, font, size) <= max_width:
        return value
    suffix = "..."
    while value and pdf.stringWidth(value + suffix, font, size) > max_width:
        value = value[:-1].rstrip()
    return value + suffix if value else suffix


def draw_pdf_summary_talma(pdf, rows, page_width, page_height, areas):
    left = 16 * mm
    right = page_width - 16 * mm
    top = page_height - 16 * mm
    generated_at = datetime.now()

    area_counts = Counter()
    for row in rows:
        area = clean_text(row.get("area", "")).upper() or "SIN ÁREA"
        area_counts[area] += 1

    ordered_areas = []
    for area in areas:
        if area_counts.get(area):
            ordered_areas.append((area, area_counts.pop(area)))
    ordered_areas.extend(sorted(area_counts.items(), key=lambda item: (-item[1], item[0])))

    pdf.showPage()
    pdf.setFont("Helvetica-Bold", 18)
    pdf.drawString(left, top, "RESUMEN DE PEDIDOS — TALMA")
    pdf.setFont("Helvetica", 8)
    pdf.drawRightString(right, top + 1, generated_at.strftime("%d/%m/%Y %H:%M"))
    pdf.setLineWidth(0.8)
    pdf.line(left, top - 4 * mm, right, top - 4 * mm)

    y = top - 14 * mm
    pdf.setFont("Helvetica-Bold", 16)
    pdf.drawString(left, y, f"TOTAL DE PEDIDOS: {len(rows)}")
    y -= 13 * mm

    pdf.setFont("Helvetica-Bold", 13)
    pdf.drawString(left, y, "PEDIDOS POR ÁREA / CATEGORÍA")
    pdf.setLineWidth(0.4)
    pdf.line(left, y - 2 * mm, right, y - 2 * mm)
    y -= 9 * mm

    pdf.setFont("Helvetica-Bold", 10)
    pdf.drawString(left + 2 * mm, y, "ÁREA / CATEGORÍA")
    pdf.drawRightString(right - 2 * mm, y, "CANTIDAD")
    y -= 7 * mm

    if not ordered_areas:
        pdf.setFont("Helvetica-Oblique", 10)
        pdf.drawString(left + 2 * mm, y, "SIN DATOS")
        return

    for area, amount in ordered_areas:
        pdf.setFont("Helvetica-Bold", 12)
        pdf.drawString(left + 2 * mm, y, pdf_text(area))
        pdf.drawRightString(right - 2 * mm, y, str(amount))
        pdf.setLineWidth(0.25)
        pdf.line(left + 2 * mm, y - 2 * mm, right - 2 * mm, y - 2 * mm)
        y -= 8 * mm


def draw_pdf_summary_policia(pdf, rows, page_width, page_height):
    left = 16 * mm
    right = page_width - 16 * mm
    top = page_height - 16 * mm
    generated_at = datetime.now()

    pdf.showPage()
    pdf.setFont("Helvetica-Bold", 18)
    pdf.drawString(left, top, "RESUMEN DE PEDIDOS — POLICÍA")
    pdf.setFont("Helvetica", 8)
    pdf.drawRightString(right, top + 1, generated_at.strftime("%d/%m/%Y %H:%M"))
    pdf.setLineWidth(0.8)
    pdf.line(left, top - 4 * mm, right, top - 4 * mm)

    y = top - 14 * mm
    pdf.setFont("Helvetica-Bold", 16)
    pdf.drawString(left, y, f"TOTAL DE PEDIDOS: {len(rows)}")
    y -= 14 * mm

    for field, title in (
        ("entrada", "ENTRADAS MÁS PEDIDAS"),
        ("segundo", "PLATOS DE FONDO MÁS PEDIDOS"),
        ("observacion", "SUGERENCIAS"),
    ):
        values = count_order_values(rows, field, preserve_accents=True)
        pdf.setFont("Helvetica-Bold", 13)
        pdf.drawString(left, y, title)
        pdf.setLineWidth(0.4)
        pdf.line(left, y - 2 * mm, right, y - 2 * mm)
        y -= 8 * mm
        if not values:
            pdf.setFont("Helvetica-Oblique", 10)
            pdf.drawString(left + 2 * mm, y, "SIN DATOS")
            y -= 10 * mm
            continue
        for label, amount in values[:12]:
            if y < 25 * mm:
                pdf.showPage()
                y = top
            pdf.setFont("Helvetica", 11)
            pdf.drawString(left + 2 * mm, y, fit_single_line(pdf, label, right - left - 30 * mm, size=11, preserve_accents=True))
            pdf.drawRightString(right - 2 * mm, y, str(amount))
            y -= 6.5 * mm
        y -= 6 * mm


@app.get("/admin/<any(talma,policia):sistema>/pdf")
def create_pdf(sistema):
    rows = load_rows(sistema)
    if not rows:
        raise RuntimeError("No hay pedidos guardados para generar el PDF.")
    return create_pdf_from_rows(sistema, rows)


def create_pdf_from_rows(sistema, rows, suffix=""):
    c = cfg(sistema)
    if not rows:
        raise RuntimeError("No hay pedidos guardados para generar el PDF.")
    OUTPUTS.mkdir(parents=True, exist_ok=True)
    output = OUTPUTS / f"cuponera_{c['pdf_prefix']}{suffix}_{datetime.now():%Y%m%d_%H%M%S}.pdf"

    pdf = canvas.Canvas(str(output), pagesize=A4)
    page_width, page_height = A4
    preserve_accents = sistema == "policia"
    margin = 8 * mm
    coupon_width = (page_width - 2 * margin) / 2
    coupon_height = (page_height - 2 * margin) / 4

    for index, row in enumerate(rows):
        position = index % 8
        if index and position == 0:
            pdf.showPage()
        column = position % 2
        line = position // 2
        x = margin + column * coupon_width
        top = page_height - margin - line * coupon_height
        pad = 5 * mm

        pdf.rect(x, top - coupon_height, coupon_width, coupon_height)
        text_x = x + pad
        text_y = top - 7 * mm

        pdf.setFont("Helvetica-Bold", 8)
        pdf.drawString(text_x, text_y, f"TICKET {index + 1:03d}")

        if sistema == "talma":
            header = pdf_text(row.get("area", "") or "SIN ÁREA").upper()
            fecha = pdf_text(row.get("fecha", ""))
            header_size = 12
            name_max_size = 12
            name_min_size = 8
            content_top = top - 19 * mm
            first_box_height = 16 * mm
            second_box_top = content_top - 19 * mm
            second_box_height = 16 * mm
            menu_max_size = 35
            menu_min_size = 17
            observation_label_y = content_top - 39 * mm
        else:
            header = "POLICÍA"
            fecha = ""
            header_size = 12
            name_max_size = 13
            name_min_size = 8
            # POLICÍA: empresa en esquina; nombre/área más discretos y platos mucho más grandes.
            content_top = top - 19 * mm
            first_box_height = 17 * mm
            second_box_top = content_top - 20 * mm
            second_box_height = 17 * mm
            menu_max_size = 39
            menu_min_size = 18
            observation_label_y = content_top - 42 * mm
            num = clean_text(row.get("numero", ""))
            if num:
                pdf.setFont("Helvetica", 8)
                pdf.drawString(text_x + 22 * mm, text_y, f"N° {num}")

        # Identificador de empresa: pequeño, visible y siempre en la esquina superior derecha.
        company_label = "TALMA" if sistema == "talma" else "POLICÍA"
        label_w = 16 * mm
        label_h = 4.5 * mm
        label_x = x + coupon_width - pad - label_w
        label_y = top - label_h - 2.5 * mm
        pdf.setLineWidth(0.5)
        pdf.rect(label_x, label_y, label_w, label_h)
        pdf.setFont("Helvetica-Bold", 7)
        pdf.drawCentredString(label_x + label_w / 2, label_y + 1.35 * mm, company_label)

        pdf.setFont("Helvetica-Bold", header_size)
        pdf.drawCentredString(x + coupon_width / 2, text_y, header)
        if fecha:
            pdf.setFont("Helvetica", 7)
            pdf.drawRightString(x + coupon_width - pad, text_y, fecha)
        text_y -= 7 * mm

        name = pdf_text(row.get("nombre", ""), preserve_accents=preserve_accents).upper()
        draw_centered_fit(
            pdf,
            name,
            x + coupon_width / 2,
            text_y,
            coupon_width - 2 * pad,
            font="Helvetica-Bold",
            max_size=name_max_size,
            min_size=name_min_size,
            preserve_accents=preserve_accents,
        )

        ticket_bottom = top - coupon_height + 4 * mm
        inner_width = coupon_width - 2 * pad

        draw_text_in_box(
            pdf,
            row.get("entrada", ""),
            text_x,
            content_top,
            inner_width,
            first_box_height,
            font="Helvetica-Bold",
            max_size=menu_max_size,
            min_size=menu_min_size,
            max_lines=2,
            preserve_accents=preserve_accents,
        )

        draw_text_in_box(
            pdf,
            row.get("segundo", ""),
            text_x,
            second_box_top,
            inner_width,
            second_box_height,
            font="Helvetica-Bold",
            max_size=menu_max_size,
            min_size=menu_min_size,
            max_lines=2,
            preserve_accents=preserve_accents,
        )

        obs_label = "OBSERVACIÓN" if sistema == "talma" else "SUGERENCIAS"
        if clean_text(row.get("observacion", "")):
            pdf.setFont("Helvetica-Bold", 8)
            pdf.drawString(text_x, observation_label_y, obs_label)
            observation_top = observation_label_y - 2 * mm
            observation_height = max(7 * mm, observation_top - ticket_bottom)
            draw_text_in_box(
                pdf,
                row.get("observacion", ""),
                text_x,
                observation_top,
                inner_width,
                observation_height,
                font="Helvetica-Bold",
                max_size=10,
                min_size=7,
                max_lines=3,
                preserve_accents=preserve_accents,
            )

    if sistema == "talma":
        draw_pdf_summary_talma(pdf, rows, page_width, page_height, c["areas"])
    else:
        draw_pdf_summary_policia(pdf, rows, page_width, page_height)

    pdf.save()
    return send_file(output, as_attachment=True)


# ---- Excel helpers (compartidos, parametrizados por sistema) ----

def normalized_excel_header(values):
    return [clean_text(str(v or "")).casefold() for v in values]


def is_orders_sheet(sheet, headers):
    expected = [clean_text(str(h or "")).casefold() for h in headers]
    first = normalized_excel_header([cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))])
    return first[: len(expected)] == expected


def parse_order_date(value):
    text = clean_text(str(value or ""))
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def order_date_label(rows, date_field="fecha"):
    dates = []
    for row in rows:
        parsed = parse_order_date(row.get(date_field, ""))
        if parsed:
            dates.append(parsed)
    if not dates:
        return datetime.now().strftime("%d/%m/%Y")
    lo, hi = min(dates), max(dates)
    if lo.date() == hi.date():
        return lo.strftime("%d/%m/%Y")
    return f"{lo.strftime('%d/%m/%Y')} - {hi.strftime('%d/%m/%Y')}"


def sheet_date_range(sheet, date_col_index=2):
    dates = []
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not row or date_col_index >= len(row):
            continue
        parsed = parse_order_date(row[date_col_index])
        if parsed:
            dates.append(parsed)
    if not dates:
        return ""
    lo, hi = min(dates), max(dates)
    if lo.date() == hi.date():
        return lo.strftime("%d/%m/%Y")
    return f"{lo.strftime('%d/%m/%Y')} - {hi.strftime('%d/%m/%Y')}"


def style_orders_sheet(sheet, widths, header_row=1, data_start_row=None):
    header_fill = PatternFill("solid", fgColor="176B43")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Border(
        left=Side(style="thin", color="B0B0B0"),
        right=Side(style="thin", color="B0B0B0"),
        top=Side(style="thin", color="B0B0B0"),
        bottom=Side(style="thin", color="B0B0B0"),
    )
    if data_start_row is None:
        data_start_row = header_row + 1
    for col_idx, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(col_idx)].width = width
    for cell in sheet[header_row]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = thin
    for row in sheet.iter_rows(min_row=data_start_row, max_row=sheet.max_row, max_col=len(widths)):
        for cell in row:
            cell.border = thin
            cell.alignment = Alignment(vertical="center", wrap_text=True)


def remove_previous_summary(sheet):
    # Elimina resúmenes anteriores para que la actualización mensual no duplique totales.
    start = None
    for idx, row in enumerate(sheet.iter_rows(min_row=1, values_only=True), start=1):
        text = " ".join(clean_text(str(v or "")) for v in row).upper()
        if "RESUMEN DE ALMUERZOS POR PERSONA" in text:
            start = idx
            break
    if start is not None:
        sheet.delete_rows(start, sheet.max_row - start + 1)

    rows_to_delete = []
    for idx, row in enumerate(sheet.iter_rows(min_row=1, values_only=True), start=1):
        text = " ".join(clean_text(str(v or "")) for v in row).upper()
        if "TOTAL DE PEDIDOS" in text or "PERIODO" in text or "PERÍODO" in text:
            rows_to_delete.append(idx)
    for idx in reversed(rows_to_delete):
        sheet.delete_rows(idx, 1)


def append_summary(sheet, added_count, accumulated_total, cols_count, period_label=""):
    sheet.append([])
    sheet.append(["PERIODO", period_label or datetime.now().strftime("%d/%m/%Y")])
    sheet.append(["PEDIDOS AGREGADOS", added_count])
    sheet.append(["TOTAL DE PEDIDOS ACUMULADO", accumulated_total])
    for row_idx in range(sheet.max_row - 2, sheet.max_row + 1):
        for col in range(1, min(3, cols_count + 1)):
            cell = sheet.cell(row=row_idx, column=col)
            cell.font = Font(bold=True)


def person_key(value):
    return clean_text(str(value or ""), preserve_accents=True).casefold()


def append_orders(sheet, rows, cols, preserve_accents=False):
    """Agrega pedidos y deja un número de almuerzo acumulativo por persona."""
    # Buscar el nombre dentro de las columnas del sistema.
    name_index = cols.index("nombre") if "nombre" in cols else None
    existing_counts = Counter()
    if name_index is not None:
        for values in sheet.iter_rows(min_row=2, values_only=True):
            if not values or name_index >= len(values):
                continue
            key = person_key(values[name_index])
            if key:
                existing_counts[key] += 1

    for row in rows:
        values = [clean_text(row.get(column, ""), preserve_accents=preserve_accents) for column in cols]
        if name_index is not None:
            key = person_key(row.get("nombre", ""))
            existing_counts[key] += 1
            values.insert(name_index + 1, existing_counts[key])
        sheet.append(values)


def recompute_lunch_numbers(sheet, headers):
    """Recalcula N° de almuerzo por persona en el orden en que aparecen los pedidos."""
    if "N° Almuerzo" not in headers:
        return
    name_col = headers.index("Nombre") + 1 if "Nombre" in headers else (
        headers.index("Nombre y apellido") + 1 if "Nombre y apellido" in headers else None
    )
    num_col = headers.index("N° Almuerzo") + 1
    if not name_col:
        return
    counts = Counter()
    for row_idx in range(2, sheet.max_row + 1):
        name = sheet.cell(row=row_idx, column=name_col).value
        key = person_key(name)
        if not key:
            continue
        counts[key] += 1
        sheet.cell(row=row_idx, column=num_col).value = counts[key]


def append_person_summary(sheet, headers, data_start_row=2):
    """Añade al final de la hoja el total acumulado de almuerzos por persona."""
    name_col = headers.index("Nombre") + 1 if "Nombre" in headers else (
        headers.index("Nombre y apellido") + 1 if "Nombre y apellido" in headers else None
    )
    if not name_col:
        return
    counts = Counter()
    labels = {}
    for row_idx in range(data_start_row, sheet.max_row + 1):
        value = clean_text_unicode(str(sheet.cell(row=row_idx, column=name_col).value or "")).strip()
        if not value:
            continue
        key = value.casefold()
        counts[key] += 1
        labels.setdefault(key, value)

    sheet.append([])
    sheet.append(["RESUMEN DE ALMUERZOS POR PERSONA"])
    sheet.append(["PERSONA", "TOTAL ALMUERZOS"])
    for key, total in sorted(counts.items(), key=lambda item: (-item[1], labels[item[0]].casefold())):
        sheet.append([labels[key], total])

    title_row = sheet.max_row - len(counts) - 1
    for cell in sheet[title_row]:
        cell.font = Font(bold=True, size=12)
    for cell in sheet[title_row + 1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="176B43")
        cell.alignment = Alignment(horizontal="center")


def count_order_rows(sheet, headers):
    count = 0
    expected_len = len(headers)
    for row in sheet.iter_rows(min_row=2, values_only=True):
        if not row:
            continue
        values = [clean_text(str(v or "")) for v in row[:expected_len]]
        text = " ".join(values).upper()
        if "TOTAL DE PEDIDOS" in text or "PERIODO" in text or "PERÍODO" in text:
            continue
        if any(values):
            count += 1
    return count


def prepare_orders_sheet(workbook, headers, preserve_accents=False):
    # Preferir hoja llamada Pedidos; consolidar si hay varias.
    candidates = [s for s in workbook.worksheets if s.title.lower().startswith("pedido")]
    if not candidates:
        sheet = workbook.worksheets[0] if workbook.worksheets else workbook.create_sheet("Pedidos")
        sheet.title = "Pedidos"
        if sheet.max_row < 1 or not is_orders_sheet(sheet, headers):
            for _ in range(sheet.max_row):
                sheet.delete_rows(1)
            sheet.append(headers)
        return sheet

    main = candidates[0]
    main.title = "Pedidos"
    current = normalized_excel_header([cell.value for cell in next(main.iter_rows(min_row=1, max_row=1))]) if main.max_row else []
    expected = normalized_excel_header(headers)

    if current != expected:
        # Migración compatible de Excel mensual anterior: conserva pedidos y agrega N° Almuerzo.
        legacy = headers.copy()
        if "N° Almuerzo" in legacy:
            legacy.remove("N° Almuerzo")
        legacy_expected = normalized_excel_header(legacy)
        if current[:len(legacy_expected)] == legacy_expected:
            insert_at = legacy.index("Nombre") + 2 if "Nombre" in legacy else legacy.index("Nombre y apellido") + 2
            main.insert_cols(insert_at)
            main.cell(row=1, column=insert_at).value = "N° Almuerzo"
        else:
            for _ in range(main.max_row):
                main.delete_rows(1)
            main.append(headers)

    for extra in candidates[1:]:
        for row in extra.iter_rows(min_row=2, values_only=True):
            if not row:
                continue
            values = [clean_text(str(v or ""), preserve_accents=preserve_accents) for v in row[: len(headers)]]
            text = " ".join(values).upper()
            if "TOTAL DE PEDIDOS" in text or "PERIODO" in text or "RESUMEN DE ALMUERZOS" in text:
                continue
            if any(values):
                main.append(values)
        del workbook[extra.title]
    return main


@app.get("/admin/<any(talma,policia):sistema>/excel")
def create_excel(sistema):
    c = cfg(sistema)

    # Para TALMA, este es el Excel detallado/"anterior". Debe respetar
    # exactamente el período y los filtros que el usuario tenga en /talma.
    fecha_desde = request.args.get("desde", "").strip()
    fecha_hasta = request.args.get("hasta", "").strip()
    dni_filter = request.args.get("dni", "").strip()[:20]
    # Un DNI identifica a una persona; cuando existe, el filtro por área queda desactivado
    # para evitar combinaciones ambiguas.
    area_filter = (talma_display_area(request.args.get("area", ""))[:40] if sistema == "talma" and not dni_filter else "")

    def _valid_iso(value):
        try:
            datetime.strptime(value, "%Y-%m-%d")
            return True
        except ValueError:
            return False

    if fecha_desde and not _valid_iso(fecha_desde):
        fecha_desde = ""
    if fecha_hasta and not _valid_iso(fecha_hasta):
        fecha_hasta = ""
    if fecha_desde and not fecha_hasta:
        fecha_hasta = fecha_desde
    if fecha_hasta and not fecha_desde:
        fecha_desde = fecha_hasta
    if fecha_desde and fecha_hasta and fecha_desde > fecha_hasta:
        fecha_desde, fecha_hasta = fecha_hasta, fecha_desde

    if sistema == "talma":
        orders_app.init_db()
        with orders_app.db() as conn:
            sql = """SELECT o.id, o.order_date, o.employee_name, o.dni, o.area,
                           o.entry_item, o.main_item, o.notes, o.delivery_type,
                           o.created_at
                    FROM orders o
                    JOIN companies c ON c.id=o.company_id
                    WHERE c.slug='talma'"""
            args = []
            if fecha_desde:
                sql += " AND o.order_date>=?"
                args.append(fecha_desde)
            if fecha_hasta:
                sql += " AND o.order_date<=?"
                args.append(fecha_hasta)
            if dni_filter:
                sql += " AND o.dni=?"
                args.append(dni_filter)
            if area_filter:
                area_sql, area_args = talma_area_sql_filter(area_filter)
                if area_sql:
                    sql += " AND " + area_sql
                    args.extend(area_args)
            sql += " ORDER BY o.order_date ASC, o.employee_name COLLATE NOCASE ASC, o.id ASC"
            db_rows = conn.execute(sql, args).fetchall()

        if not db_rows:
            raise RuntimeError("No hay pedidos TALMA que coincidan con los filtros seleccionados.")

        # Mantener el formato detallado histórico: Registro, Fecha, Sede, Código,
        # Nombre, N° Almuerzo, Área, Entrada, Segundo y Observación.
        rows = []
        lunch_numbers = Counter()
        for r in db_rows:
            name = clean_text(str(r["employee_name"] or ""), preserve_accents=True)
            key = person_key(name)
            lunch_numbers[key] += 1
            rows.append({
                "dni": str(r["dni"] or ""),
                "registro": clean_text(str(r["created_at"] or ""), preserve_accents=True),
                "fecha": str(r["order_date"] or ""),
                "sede": "TALMA",
                "codigo": "",
                "nombre": name,
                "N° Almuerzo": lunch_numbers[key],
                "area": talma_display_area(r["area"]),
                "entrada": clean_text(str(r["entry_item"] or ""), preserve_accents=True),
                "segundo": clean_text(str(r["main_item"] or ""), preserve_accents=True),
                "observacion": clean_text(str(r["notes"] or ""), preserve_accents=True),
            })
    else:
        rows = load_rows(sistema)
        if not rows:
            raise RuntimeError("No hay pedidos guardados para exportar.")

    OUTPUTS.mkdir(parents=True, exist_ok=True)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Pedidos"

    if sistema == "talma":
        detailed_headers = ["DNI", "Registro", "Fecha", "Sede", "Código", "Nombre", "N° Almuerzo", "Área", "Entrada", "Segundo", "Observación"]

        unique_names = []
        for row in rows:
            name = clean_text(str(row["nombre"] or ""), preserve_accents=True).strip()
            if name and name not in unique_names:
                unique_names.append(name)

        def _excel_period_label():
            if fecha_desde and fecha_hasta:
                d1 = datetime.strptime(fecha_desde, "%Y-%m-%d")
                d2 = datetime.strptime(fecha_hasta, "%Y-%m-%d")
                if d1.year == d2.year:
                    if d1.date() == d2.date():
                        return d1.strftime("%d-%m-%Y")
                    return f"{d1:%d-%m} al {d2:%d-%m %Y}"
                return f"{d1:%d-%m-%Y} al {d2:%d-%m-%Y}"
            return "Todo el historial"

        period_excel = _excel_period_label()
        if dni_filter and unique_names:
            report_title = f"PEDIDOS {unique_names[0]} — {period_excel}"
            if area_filter:
                report_title = f"PEDIDOS {unique_names[0]} — {area_filter} — {period_excel}"
            file_identity = person_key(unique_names[0]).replace(" ", "_")[:50]
        elif area_filter:
            report_title = f"PEDIDOS TALMA {area_filter} — {period_excel}"
            file_identity = talma_display_area(area_filter).replace(" ", "_")
        else:
            report_title = f"PEDIDOS TALMA — {period_excel}"
            file_identity = "historial"

        # La identidad del reporte se usa también en el nombre del archivo para
        # que ambos Excel sean fáciles de distinguir al descargarlos.

        sheet.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(detailed_headers))
        title_cell = sheet.cell(row=1, column=1, value=report_title)
        title_cell.font = Font(bold=True, size=18, color="FFFFFF")
        title_cell.fill = PatternFill("solid", fgColor="176B43")
        title_cell.alignment = Alignment(horizontal="center", vertical="center")
        sheet.row_dimensions[1].height = 30

        sheet.append(detailed_headers)
        for row in rows:
            sheet.append([
                row["dni"], row["registro"], row["fecha"], row["sede"], row["codigo"],
                row["nombre"], row["N° Almuerzo"], row["area"], row["entrada"],
                row["segundo"], row["observacion"]
            ])
        total = len(rows)
        period = (
            orders_app.fecha_con_dia(fecha_desde)
            if fecha_desde and fecha_hasta and fecha_desde == fecha_hasta
            else (f"del {orders_app.fecha_con_dia(fecha_desde)} al {orders_app.fecha_con_dia(fecha_hasta)}" if fecha_desde and fecha_hasta else "Todo el historial")
        )
    else:
        sheet.append(c["excel_headers"])
        append_orders(sheet, rows, c["cols"], preserve_accents=False)
        recompute_lunch_numbers(sheet, c["excel_headers"])
        total = count_order_rows(sheet, c["excel_headers"])
        period = order_date_label(rows, "fecha")

    append_summary(
        sheet,
        added_count=total,
        accumulated_total=total,
        cols_count=(len(detailed_headers) if sistema == "talma" else len(c["excel_headers"])),
        period_label=period,
    )

    if sistema == "talma":
        talma_widths = [14, 24, 14, 12, 14, 32, 14, 14, 28, 34, 50]
        style_orders_sheet(sheet, talma_widths, header_row=2, data_start_row=3)
        sheet.freeze_panes = "A3"
        if total:
            sheet.auto_filter.ref = f"A2:{get_column_letter(len(detailed_headers))}{2 + total}"
        append_person_summary(sheet, detailed_headers, data_start_row=3)
    else:
        append_person_summary(sheet, c["excel_headers"])
        style_orders_sheet(sheet, c["excel_widths"])

    output = OUTPUTS / f"pedidos_{c['pdf_prefix']}_{datetime.now():%Y_%m}_detallado.xlsx"
    workbook.save(output)

    if sistema == "talma":
        suffix = (f"_{fecha_desde}_a_{fecha_hasta}" if fecha_desde and fecha_hasta else "_historial_completo")
        return send_file(
            output, as_attachment=True,
            download_name=f"pedidos_talma_{file_identity}{suffix}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    return send_file(output, as_attachment=True, download_name=output.name)


@app.post("/admin/<any(talma,policia):sistema>/actualizar-excel")
def update_excel(sistema):
    c = cfg(sistema)
    rows = load_rows(sistema)
    if not rows:
        raise RuntimeError("No hay pedidos guardados para agregar al Excel.")

    uploaded = request.files.get("excel_anterior")
    if not uploaded or not uploaded.filename:
        raise RuntimeError("Selecciona el archivo Excel mensual que deseas actualizar.")
    suffix = Path(uploaded.filename).suffix.lower()
    if suffix != ".xlsx":
        raise RuntimeError("El archivo anterior debe estar en formato .xlsx.")

    OUTPUTS.mkdir(parents=True, exist_ok=True)
    temp_input = UPLOADS / f"{uuid.uuid4().hex}.xlsx"
    uploaded.save(temp_input)
    try:
        workbook = load_workbook(temp_input)
        sheet = prepare_orders_sheet(workbook, c["excel_headers"], preserve_accents=(sistema == "policia"))
        remove_previous_summary(sheet)
        append_orders(sheet, rows, c["cols"], preserve_accents=(sistema == "policia"))
        recompute_lunch_numbers(sheet, c["excel_headers"])
        accumulated_total = count_order_rows(sheet, c["excel_headers"])
        period = order_date_label(rows, "fecha") if sistema == "talma" else datetime.now().strftime("%d/%m/%Y")
        append_summary(
            sheet,
            added_count=len(rows),
            accumulated_total=accumulated_total,
            cols_count=len(c["excel_headers"]),
            period_label=period,
        )
        append_person_summary(sheet, c["excel_headers"])
        style_orders_sheet(sheet, c["excel_widths"])

        original_name = clean_text(Path(uploaded.filename).stem) or f"pedidos_{c['pdf_prefix']}"
        output = OUTPUTS / f"{original_name}_actualizado.xlsx"
        workbook.save(output)
    finally:
        try:
            temp_input.unlink()
        except OSError:
            pass

    return send_file(output, as_attachment=True, download_name=output.name)


@app.get("/admin/scanner-diagnostico")
def diagnostic():
    exe = find_tesseract()
    return jsonify({
        "version": "20.3-talma-dni",
        "sistemas": list(SISTEMAS.keys()),
        "tesseract_encontrado": bool(exe),
        "ruta": exe,
        "idiomas": available_languages(exe) if exe else [],
        "python": os.sys.version,
        "uploads": str(UPLOADS),
        "outputs": str(OUTPUTS),
        "templates_dir": str(TEMPLATES_DIR),
        "templates_dir_existe": TEMPLATES_DIR.exists(),
        "templates_en_disco": sorted(p.name for p in TEMPLATES_DIR.glob("*.html")) if TEMPLATES_DIR.exists() else [],
        "templates_embebidas": sorted(SCANNER_TEMPLATES.keys()),
    })



# ---------------------------------------------------------------------------
# Portal privado TALMA
# ---------------------------------------------------------------------------
def _police_session_value(person_id: int) -> str:
    expires = str(int(time.time()) + 12 * 3600)
    payload = f"policia:{person_id}:{expires}"
    signature = hmac.new(orders_app.CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
    return f"{person_id}:{expires}:{signature}"


def _police_page(title: str, body: str) -> str:
    user_is_admin = orders_app.valid_session(request.cookies.get("admin_session"))
    employee_cookie = request.cookies.get("restaurant_session")
    police_person = None
    police_cookie = request.cookies.get("police_session")
    if orders_app.valid_police_session(police_cookie):
        police_id = police_cookie.split(":", 1)[0]
        with orders_app.db() as conn:
            police_person = conn.execute(
                "SELECT given_names, surnames FROM police_people WHERE id=? AND active=1", (police_id,)
            ).fetchone()
    nav_items = [
        ("dashboard", "/admin/dashboard", "Dashboard"),
        ("personas", "/admin/personas", "Personas y consumo"),
        ("resumen_visual", "/admin/resumen", "Resumen visual"),
        ("talma", "/admin/talma/", "TALMA"),
        ("policia", "/admin/policia/", "POLICÍA"),
        ("staff", "/admin/personal", "Personal"),
        ("mesero", "/restaurante/mesa", "Mesa"),
        ("caja", "/restaurante/caja", "Caja"),
        ("cocina", "/restaurante/cocina", "Cocina"),
        ("resumen", "/restaurante/resumen", "Resumen restaurante"),
    ]
    if user_is_admin:
        visible_items, logout_url, caption = nav_items, "/admin/logout", "ADMINISTRACIÓN"
    elif employee_cookie and orders_app.valid_employee_session(employee_cookie):
        visible_items = [item for item in nav_items if orders_app.employee_has_permission(employee_cookie, item[0])]
        logout_url, caption = "/admin/logout", "ADMINISTRACIÓN"
    else:
        visible_items, logout_url, caption = [item for item in nav_items if item[0] == "policia"], "/admin/policia/logout", "POLICÍA"
    nav = "".join(
        f'<a class="{"active" if key == "policia" else ""}" href="{href}">{label}</a>'
        for key, href, label in visible_items
    )
    account = (f'<div class="police-account"><span class="police-account-icon" aria-hidden="true">✓</span>'
               f'<span><small>SESIÓN INICIADA</small><b>{esc(police_person["given_names"])} {esc(police_person["surnames"])}</b></span></div>') if police_person else ""
    return page(title, f'''<div class="police-layout"><aside class="police-sidebar">
<a class="police-brand" href="/admin/dashboard"><span class="police-mark">U</span><span>URPICHA<small>{caption}</small></span></a>
<nav aria-label="Navegación de administración">{nav}</nav>
<a class="police-logout" href="{logout_url}">Cerrar sesión</a></aside><main class="police-main"><div class="police-content"><header><div><div class="police-kicker">PANEL POLICÍA</div><h1>{esc(title)}</h1></div>{account}</header>{body}</div></main></div>
<style>
.topbar{{display:none}}.police-layout{{min-height:100vh;display:grid;grid-template-columns:256px minmax(0,1fr)}}.police-sidebar{{position:sticky;top:0;box-sizing:border-box;height:100vh;overflow-y:auto;display:flex;flex-direction:column;gap:22px;padding:24px 16px 18px;background:#142f3e;color:#f5f9fc;box-shadow:8px 0 24px rgba(15,39,52,.08)}}.police-brand{{display:flex;align-items:center;gap:11px;min-height:54px;padding:0 8px 16px;border-bottom:1px solid rgba(229,240,248,.16);color:#fff;text-decoration:none;font-size:16px;font-weight:850;letter-spacing:.055em}}.police-brand small{{display:block;margin-top:3px;color:#a9c0ca;font-size:9px;letter-spacing:.14em}}.police-mark{{display:grid;place-items:center;width:36px;height:36px;flex:0 0 36px;border-radius:11px;background:#1d637a;font-weight:900}}.police-sidebar nav{{display:grid;gap:5px}}.police-sidebar nav a,.police-logout{{display:flex;align-items:center;min-height:42px;padding:10px 12px;border-radius:9px;color:#e5eef4;text-decoration:none;font-size:14px;font-weight:650}}.police-sidebar nav a.active,.police-sidebar nav a:hover,.police-logout:hover{{background:#2b5267;color:#fff}}.police-sidebar nav a.active{{box-shadow:inset 3px 0 #66c1cc}}.police-logout{{margin-top:auto;border-top:1px solid rgba(229,240,248,.16);border-radius:0;padding-top:14px}}.police-main{{min-width:0}}.police-content{{max-width:1420px;margin:0 auto;padding:30px clamp(18px,3vw,42px) 48px}}.police-content header{{display:flex;justify-content:space-between;align-items:center;gap:18px;margin-bottom:20px}}.police-kicker{{font-size:10px;font-weight:850;letter-spacing:.16em;color:#557282}}.police-content h1{{margin:2px 0 0;font-size:clamp(25px,2.2vw,32px)}}.police-account{{display:flex;align-items:center;gap:10px;padding:9px 13px;border:1px solid #dfe6eb;border-radius:12px;background:#fff;box-shadow:0 3px 12px rgba(24,44,58,.035)}}.police-account-icon{{display:grid;place-items:center;width:30px;height:30px;border-radius:50%;background:#e5f3ee;color:#22735f;font-weight:900}}.police-account small,.police-account b{{display:block}}.police-account small{{color:#607181;font-size:9px;font-weight:800;letter-spacing:.12em}}.police-account b{{color:#203849;font-size:13px}}.police-card{{padding:22px 24px;margin-bottom:16px;background:#fff;border:1px solid #dfe6eb;border-radius:16px;box-shadow:0 5px 18px rgba(20,47,62,.05)}}.police-card h2{{margin-top:0;color:#203849}}.police-form{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}}.police-form label{{display:block;font-weight:700;margin-bottom:6px}}.police-form input{{box-sizing:border-box;width:100%}}.police-actions{{display:flex;align-items:center;gap:10px;flex-wrap:wrap;grid-column:1/-1}}.police-table-wrap{{overflow:auto;border:1px solid #dfe6eb;border-radius:12px}}.police-table-wrap table{{width:100%;min-width:650px;border-collapse:collapse}}.police-table-wrap th,.police-table-wrap td{{padding:10px 12px;border-bottom:1px solid #e5eaee;text-align:left;white-space:nowrap}}.police-table-wrap th{{background:#edf3f6;color:#203849}}.police-kpis{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}}.police-kpi{{padding:20px;background:#fff;border:1px solid #dfe6eb;border-radius:16px}}.police-kpi b{{display:block;margin-top:5px;font-size:30px;color:#1d637a}}@media(max-width:760px){{.police-layout{{display:flex;flex-direction:column}}.police-sidebar{{position:static;height:auto;padding:12px 14px;gap:10px}}.police-brand{{min-height:40px;padding:0 7px 10px}}.police-sidebar nav{{grid-template-columns:repeat(2,minmax(0,1fr))}}.police-logout{{margin-top:0;padding-top:8px}}.police-content{{padding:18px 14px 30px}}.police-content header{{align-items:flex-start;flex-direction:column}}.police-card{{padding:18px 16px}}.police-form{{grid-template-columns:1fr}}}}
</style>''', show_topbar=False)


def _valid_police_login(user: str, password: str):
    return orders_app.police_person_for_credentials(user, password)


@app.get("/admin/policia/login")
def police_login_page():
    if orders_app.valid_police_session(request.cookies.get("police_session")):
        return redirect("/admin/policia/")
    notice = '<div class="notice error" role="alert">No encontramos esa cuenta o la contraseña es incorrecta.</div>' if request.args.get("error") else ""
    body = f'''<main class="police-login-wrap"><section class="police-login-card"><div class="police-login-brand"><span class="police-login-mark" aria-hidden="true">U</span><span>URPICHA<small>ACCESO EXCLUSIVO</small></span></div><div class="police-login-eyebrow">PORTAL POLICÍA</div><h1>Iniciar sesión</h1><p class="muted">Ingresa con tu nombre y apellidos o tu primer apellido, junto con tu contraseña.</p>{notice}<form method="post" action="/admin/policia/login"><label for="police-identity">Nombre y apellidos</label><input id="police-identity" name="usuario" autocomplete="username" placeholder="Nombre completo o primer apellido" required autofocus><label for="police-password">Contraseña</label><input id="police-password" type="password" name="password" autocomplete="current-password" required><button type="submit">Ingresar al portal</button></form></section></main>'''
    extra = '<style>.police-login-wrap{max-width:520px;margin:clamp(30px,8vh,84px) auto;padding:20px}.police-login-card{padding:clamp(22px,5vw,34px);border:1px solid #dfe6eb;border-radius:18px;background:#fff;box-shadow:0 12px 34px rgba(20,47,62,.08)}.police-login-brand{display:flex;align-items:center;gap:11px;margin-bottom:30px;color:#203849;font-size:15px;font-weight:850;letter-spacing:.055em}.police-login-brand small{display:block;margin-top:3px;color:#718493;font-size:9px;letter-spacing:.14em}.police-login-mark{display:grid;place-items:center;width:38px;height:38px;border-radius:11px;background:#1d637a;color:#fff;font-size:19px;font-weight:900}.police-login-eyebrow{font-size:10px;font-weight:850;letter-spacing:.16em;color:#557282}.police-login-card h1{margin:4px 0 8px;font-size:30px}.police-login-card>p{margin:0 0 20px}.police-login-card label{display:block;margin:14px 0 6px;font-size:14px;font-weight:700;color:#203849}.police-login-card input{box-sizing:border-box;width:100%;min-height:46px;margin:0}.police-login-card button{width:100%;min-height:46px;margin-top:20px}.police-login-card .notice{margin:0 0 14px}@media(max-width:600px){.police-login-wrap{margin:22px auto;padding:14px}.police-login-card h1{font-size:26px}}</style>'
    return page("Acceso Policía", body, show_topbar=False).replace("</head>", f"{extra}</head>")


@app.post("/admin/policia/login")
def police_login():
    person = _valid_police_login(request.form.get("usuario", ""), request.form.get("password", ""))
    if not person:
        return redirect("/admin/policia/login?error=1")
    token = _police_session_value(int(person["id"]))
    secure = "; Secure" if request.headers.get("X-Forwarded-Proto") == "https" else ""
    response = redirect("/admin/policia/")
    response.headers["Set-Cookie"] = f"police_session={token}; Path=/; Max-Age=43200; HttpOnly; SameSite=Lax{secure}"
    return response


@app.get("/admin/policia/logout")
def police_logout():
    response = redirect("/admin/policia/login")
    response.headers["Set-Cookie"] = "police_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax"
    return response


@app.get("/admin/policia/")
@app.get("/admin/policia/usuarios")
def police_people_page():
    with orders_app.db() as conn:
        people = conn.execute("SELECT * FROM police_people ORDER BY surnames COLLATE NOCASE, given_names COLLATE NOCASE, id").fetchall()
    rows = "".join(f'''<tr><td>{esc(p["surnames"])}</td><td>{esc(p["given_names"])}</td><td><b>{esc(p["username"])}</b></td><td>{"Activo" if p["active"] else "Inactivo"}</td><td><form method="post" action="/admin/policia/usuarios/estado"><input type="hidden" name="id" value="{p["id"]}"><button class="btn secondary">{"Desactivar" if p["active"] else "Activar"}</button></form></td></tr>''' for p in people) or '<tr><td colspan="5">No hay personas registradas.</td></tr>'
    feedback = '<p class="notice success">Persona añadida. Su contraseña inicial es 2026.</p>' if request.args.get("ok") else (f'<p class="notice error">{esc(request.args.get("error"))}</p>' if request.args.get("error") else "")
    body = f'''{feedback}<section class="police-card"><h2>Añadir persona manualmente</h2><form class="police-form" method="post" action="/admin/policia/usuarios"><div><label>Apellidos</label><input name="apellidos" required maxlength="100"></div><div><label>Nombres</label><input name="nombres" required maxlength="100"></div><div class="police-actions"><button>Añadir persona</button><span class="muted">El usuario será el primer apellido y la contraseña inicial será 2026.</span></div></form></section><section class="police-card"><h2>Base de datos de personas ({len(people)})</h2><div class="police-table-wrap"><table><thead><tr><th>Apellidos</th><th>Nombres</th><th>Usuario</th><th>Estado</th><th>Acción</th></tr></thead><tbody>{rows}</tbody></table></div></section>'''
    return _police_page("Panel de Policía", body)


@app.post("/admin/policia/usuarios")
def police_people_create():
    surnames = " ".join(request.form.get("apellidos", "").split())
    given_names = " ".join(request.form.get("nombres", "").split())
    if len(surnames) < 2 or len(given_names) < 2:
        return redirect("/admin/policia/usuarios?error=Completa+apellidos+y+nombres")
    full_name = f"{surnames} {given_names}"
    salt = os.urandom(16)
    digest = hashlib.pbkdf2_hmac("sha256", b"2026", salt, 180_000)
    with orders_app.db() as conn:
        conn.execute("INSERT INTO police_people(full_name,surnames,given_names,username,password_hash,password_salt,active,created_at) VALUES(?,?,?,?,?,?,1,?)",
                     (full_name, surnames, given_names, orders_app.police_username(surnames), digest.hex(), salt.hex(), orders_app.now_iso()))
    return redirect("/admin/policia/usuarios?ok=1")


@app.post("/admin/policia/usuarios/estado")
def police_people_toggle():
    person_id = request.form.get("id", "")
    if not str(person_id).isdigit():
        return redirect("/admin/policia/usuarios?error=Persona+no+válida")
    with orders_app.db() as conn:
        conn.execute("UPDATE police_people SET active=CASE active WHEN 1 THEN 0 ELSE 1 END WHERE id=?", (int(person_id),))
    return redirect("/admin/policia/usuarios")


def _talma_password() -> str:
    return os.environ.get("TALMA_PASSWORD", "Talma2026")


def _talma_session_value() -> str:
    expires = str(int(time.time()) + 12 * 3600)
    payload = f"talma:{expires}"
    sig = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
    return f"{payload}:{sig}"


def _valid_talma_session(value: str | None) -> bool:
    if not value:
        return False
    try:
        user, expires, sig = value.split(":", 2)
        if user != "talma" or int(expires) < time.time():
            return False
        payload = f"{user}:{expires}"
        expected = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
        return hmac.compare_digest(sig, expected)
    except (ValueError, TypeError):
        return False


def _talma_page(title: str, body: str, extra: str = "") -> str:
    active = (
        "people" if title == "Personas TALMA"
        else "consult" if title == "Report P/U"
        else "consult" if request.path == "/talma/consultar-pedidos"
        else "dashboard"
    )
    return page(title, f"""
<div class="talma-layout">
<aside class="talma-sidebar no-print">
  <a class="talma-brand" href="/talma/" aria-label="Urpicha TALMA, ir al dashboard"><span class="talma-brand-mark">U</span><span>URPICHA<span class="talma-brand-caption">PORTAL TALMA</span></span></a>
  <div class="talma-nav-label">MENÚ PRINCIPAL</div>
  <nav class="talma-navigation" aria-label="Navegación de TALMA">
    <a class="{'active' if active == 'dashboard' else ''}" href="/talma/" {'aria-current="page"' if active == 'dashboard' else ''}><span class="talma-nav-icon">⌂</span><span>Dashboard</span></a>
    <a class="{'active' if active == 'consult' else ''}" href="/talma/consultar-pedidos" {'aria-current="page"' if active == 'consult' else ''}><span class="talma-nav-icon">⌕</span><span>Consultar pedidos</span></a>
    <a class="{'active' if active == 'people' else ''}" href="/talma/usuarios" {'aria-current="page"' if active == 'people' else ''}><span class="talma-nav-icon">♙</span><span>Personas TALMA</span></a>
  </nav>
  <a class="talma-mobile-logout" href="/talma/logout"><span class="talma-nav-icon">↪</span><span>Cerrar sesión</span></a>
  <div class="talma-sidebar-footer"><a href="/talma/logout"><span class="talma-nav-icon">↪</span><span>Cerrar sesión</span></a></div>
</aside>
<main class="talma-main">
<div class="talma-content talma-page"><header class="talma-page-heading"><div><div class="talma-eyebrow">PORTAL TALMA</div><h1>{esc(title if title != 'TALMA' else 'Dashboard')}</h1></div></header>
{body}
</div>
</main>
</div>
<style>
.talma-filters{{padding:20px 22px}}
.talma-filters .filter-title{{font-size:20px;font-weight:800;margin-bottom:14px;color:#203849}}
.talma-filters label{{font-size:14px}}
.talma-filters input{{margin-top:5px}}
.talma-filters .filter-actions{{margin-top:16px}}
.talma-filters .filter-actions .btn,.talma-filters .filter-actions button{{white-space:nowrap}}
.talma-layout{{--talma-ink:#172f3d;--talma-teal:#1d637a;--talma-teal-light:#2b7183;min-height:100vh;display:grid;grid-template-columns:252px minmax(0,1fr);background:transparent}}
.talma-sidebar{{position:sticky;top:0;height:100vh;box-sizing:border-box;background:linear-gradient(180deg,#142f3e 0%,#173b4c 100%);color:#f5f8fa;padding:25px 17px 18px;display:flex;flex-direction:column;box-shadow:8px 0 24px rgba(15,39,52,.08);z-index:2}}
.talma-brand{{display:flex;align-items:center;gap:11px;color:#fff;text-decoration:none;font-weight:850;letter-spacing:.055em;font-size:16px;padding:2px 8px 24px;border-bottom:1px solid rgba(255,255,255,.16)}}
.talma-brand-mark{{width:36px;height:36px;border-radius:11px;background:#1d637a;color:#fff;display:grid;place-items:center;font-weight:900;font-size:18px;box-shadow:inset 0 0 0 1px rgba(255,255,255,.14)}}
.talma-brand-caption{{display:block;font-size:10px;letter-spacing:.14em;color:#a9c0ca;font-weight:700;margin-top:3px}}
.talma-nav-label{{font-size:10px;letter-spacing:.15em;color:#9cb3bd;font-weight:800;padding:25px 10px 9px}}
.talma-navigation{{display:grid;gap:5px}}
.talma-navigation a,.talma-sidebar-footer a{{min-height:43px;box-sizing:border-box;display:flex;align-items:center;gap:11px;padding:10px 11px;border-radius:10px;color:#d8e5ea;text-decoration:none;font-size:14px;font-weight:650;transition:background .16s,color .16s}}
.talma-navigation a:hover,.talma-sidebar-footer a:hover{{background:rgba(255,255,255,.09);color:#fff}}
.talma-navigation a.active{{background:#2b5267;color:#fff;box-shadow:inset 3px 0 #66c1cc}}
.talma-nav-icon{{width:20px;text-align:center;font-size:17px;line-height:1;color:#b6d1da}}
.talma-sidebar-footer{{margin-top:auto;border-top:1px solid rgba(255,255,255,.15);padding-top:13px}}
.talma-mobile-logout{{display:none}}
.talma-main{{min-width:0}}
.talma-content{{max-width:1420px;margin:0 auto;padding:27px clamp(20px,3vw,44px) 48px}}
.talma-page-heading{{display:flex;align-items:center;justify-content:space-between;margin:0 0 20px}}
.talma-page-heading h1{{font-size:clamp(25px,2.2vw,32px);color:#203849;margin:2px 0 0}}
.talma-eyebrow{{font-size:10px;font-weight:850;letter-spacing:.16em;color:#557282}}
.talma-page .hero-total{{margin-top:0}}
.talma-page .hero-total{{background:linear-gradient(120deg,#142f3e,#1d637a)!important;border-radius:22px!important;padding:clamp(22px,4vw,34px)!important;box-shadow:0 14px 32px rgba(20,47,62,.18)!important}}
.talma-page .hero-number{{font-size:clamp(48px,7vw,68px)!important}}
.talma-page .stat{{border-radius:16px;background:linear-gradient(145deg,#fff,#f6f9fb)}}
.talma-page .highlight-stat b{{color:#1d637a}}
.talma-page .talma-filters{{padding:24px 26px;border-color:#d4e0e7}}
.talma-page .talma-filters .filter-title{{color:#203849;font-size:21px}}
.talma-page .talma-filters input,.talma-page .talma-filters select{{width:100%;box-sizing:border-box}}
.talma-page .filter-actions{{gap:9px}}
.talma-page .filter-actions .btn,.talma-page .filter-actions button{{min-height:44px}}
.talma-page .talma-summary-card,.talma-page>section.card{{padding:22px 24px}}
.talma-page .talma-summary-wrap,.talma-page .table-wrap{{border:1px solid #dfe6eb;border-radius:12px}}
@media(max-width:900px){{.talma-layout{{grid-template-columns:210px minmax(0,1fr)}}.talma-sidebar{{padding-inline:13px}}.talma-content{{padding-inline:20px}}}}
@media(max-width:700px){{
 .talma-layout{{display:flex;flex-direction:column}}
 .talma-sidebar{{position:relative;top:auto;height:auto;padding:10px 12px 9px;box-shadow:0 5px 18px rgba(15,39,52,.14)}}
 .talma-brand,.talma-nav-label,.talma-sidebar-footer{{display:none}}
 .talma-mobile-logout{{display:flex;align-items:center;gap:8px;align-self:flex-end;margin-top:4px;padding:7px 10px;border-radius:8px;color:#d8e5ea;text-decoration:none;font-size:12px;font-weight:700}}
 .talma-navigation{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:5px;overflow:visible;padding-bottom:1px}}
 .talma-navigation a{{min-width:0;min-height:39px;padding:8px 10px;font-size:12px;white-space:normal}}
 .talma-navigation a.active{{box-shadow:inset 0 -2px #66c1cc}}
 .talma-navigation .talma-nav-icon{{font-size:15px}}
 .talma-content{{padding:17px 13px 32px}}
 .talma-page-heading{{margin-bottom:14px}}
 .talma-page .talma-filters{{padding:19px 18px}}
 .talma-page .talma-summary-card,.talma-page>section.card{{padding:18px}}
 .talma-page .filter-actions{{display:grid;grid-template-columns:repeat(2,minmax(0,1fr))}}
 .talma-page .filter-actions>*{{width:100%;text-align:center;white-space:normal!important}}
 .talma-page .filter-actions>button{{grid-column:1/-1}}
 .talma-report-grid{{grid-template-columns:1fr}}
 .talma-dashboard-heading,.talma-report-heading,.talma-orders-heading{{align-items:flex-start;flex-direction:column}}
 .talma-order-count{{align-self:flex-start}}
}}
</style>
{extra}
""", show_topbar=False)


def _talma_login(error: bool = False):
    notice = '<div class="notice error">Contraseña incorrecta.</div>' if error else ""
    body = f"""
<main class="wrap narrow">
<div class="card">
<h1>Acceso TALMA</h1>
<p class="muted">Este apartado es exclusivo para TALMA.</p>
{notice}
<form method="post" action="/talma/login">
<label>Contraseña TALMA</label>
<input type="password" name="password" required autofocus autocomplete="current-password">
<button type="submit">Ingresar</button>
</form>
</div>
</main>"""
    return page("Acceso TALMA", body)


@app.get("/talma")
@app.get("/talma/")
@app.get("/talma/consultar-pedidos")
def talma_portal():
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    orders_app.init_db()
    dni_filter = request.args.get("dni", "").strip()[:20]
    # Si se consulta por DNI, el área no se puede combinar con ese filtro.
    area_filter = talma_display_area(request.args.get("area", ""))[:40] if not dni_filter else ""
    fecha_desde = request.args.get("desde", "").strip()
    fecha_hasta = request.args.get("hasta", "").strip()

    # Si solo se indica una fecha, se usa como fecha única.
    if fecha_desde and not fecha_hasta:
        fecha_hasta = fecha_desde
    if fecha_hasta and not fecha_desde:
        fecha_desde = fecha_hasta

    def valid_iso(value):
        try:
            datetime.strptime(value, "%Y-%m-%d")
            return True
        except ValueError:
            return False

    if fecha_desde and not valid_iso(fecha_desde):
        fecha_desde = ""
    if fecha_hasta and not valid_iso(fecha_hasta):
        fecha_hasta = ""
    if fecha_desde and fecha_hasta and fecha_desde > fecha_hasta:
        fecha_desde, fecha_hasta = fecha_hasta, fecha_desde

    with orders_app.db() as conn:
        sql = """SELECT o.id, o.order_date, o.employee_name,
                        o.dni AS dni,
                        o.area, o.entry_item, o.main_item, o.notes, o.created_at
                 FROM orders o JOIN companies c ON c.id=o.company_id
                 WHERE c.slug='talma'"""
        args = []
        if dni_filter:
            sql += " AND o.dni=?"
            args.append(dni_filter)
        if area_filter:
            area_sql, area_args = talma_area_sql_filter(area_filter)
            if area_sql:
                sql += " AND " + area_sql
                args.extend(area_args)
        if fecha_desde:
            sql += " AND o.order_date>=?"
            args.append(fecha_desde)
        if fecha_hasta:
            sql += " AND o.order_date<=?"
            args.append(fecha_hasta)
        sql += """ ORDER BY o.order_date DESC,
                   CASE WHEN o.dni='' THEN 1 ELSE 0 END,
                   o.dni, o.employee_name COLLATE NOCASE, o.id"""
        rows = conn.execute(sql, args).fetchall()

    counts = {}
    for r in rows:
        key = r["dni"] or f"legacy:{orders_app.normalize_key(r['employee_name'])}"
        counts[key] = counts.get(key, 0) + 1

    today = orders_app.local_now().date()
    month_names = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")
    month_name = month_names[today.month - 1]
    month_start = today.replace(day=1).isoformat()
    today_iso = today.isoformat()
    with orders_app.db() as conn:
        monthly_total = conn.execute(
            """SELECT COUNT(*) FROM orders o JOIN companies c ON c.id=o.company_id
               WHERE c.slug='talma' AND o.order_date>=? AND o.order_date<=?""",
            (month_start, today_iso),
        ).fetchone()[0]
        daily_total = conn.execute(
            """SELECT COUNT(*) FROM orders o JOIN companies c ON c.id=o.company_id
               WHERE c.slug='talma' AND o.order_date=?""",
            (today_iso,),
        ).fetchone()[0]
        area_count_sql = (
            """SELECT o.area, COUNT(*) AS total
               FROM orders o JOIN companies c ON c.id=o.company_id
               WHERE c.slug='talma' AND o.order_date>=? AND o.order_date<=?"""
        )
        area_count_args = [fecha_desde or "0001-01-01", fecha_hasta or "9999-12-31"]
        if area_filter:
            area_sql, area_args = talma_area_sql_filter(area_filter)
            if area_sql:
                area_count_sql += " AND " + area_sql
                area_count_args.extend(area_args)
        area_count_sql += " GROUP BY o.area"
        area_count_rows = conn.execute(area_count_sql, area_count_args).fetchall()

    running = {}
    table_rows = []
    for r in rows:
        key = r["dni"] or f"legacy:{orders_app.normalize_key(r['employee_name'])}"
        running[key] = running.get(key, 0) + 1
        table_rows.append(
            f"<tr><td>{esc(r['order_date'])}</td><td><b>{esc(r['dni'] or '—')}</b></td><td>{esc(r['employee_name'])}</td>"
            f"<td>{esc(talma_display_area(r['area']))}</td><td>{esc(r['entry_item'])}</td><td>{esc(r['main_item'])}</td>"
            f"<td>{running[key]}</td><td>{esc((r['created_at'] or '')[11:16])}</td></tr>"
        )

    summary_groups = {}
    for r in rows:
        area = talma_display_area(r["area"]) or "SIN ÁREA"
        person = str(r["employee_name"] or "").strip() or "SIN NOMBRE"
        dni = str(r["dni"] or "").strip() or "—"
        key = (area, person, dni)
        summary_groups[key] = summary_groups.get(key, 0) + 1

    summary = []
    for (area, person, dni), total in sorted(summary_groups.items(), key=lambda item: (item[0][0], item[0][1].upper(), item[0][2])):
        summary.append(
            f"<tr><td>{esc(area)}</td><td>{esc(person)}</td><td><b>{esc(dni)}</b></td><td><b>{total}</b></td></tr>"
        )

    area_counts = {}
    for r in area_count_rows:
        raw_area = str(r["area"] or "").strip()
        if not raw_area:
            continue
        canonical = talma_display_area(raw_area)
        area_counts[canonical] = area_counts.get(canonical, 0) + int(r["total"])
    area_counts = dict(sorted(area_counts.items(), key=lambda item: (-item[1], item[0])))
    area_cards = "".join(
        f'<div class="area-stat"><span>{esc(area)}</span><strong>{total}</strong><small>pedidos</small></div>'
        for area, total in area_counts.items()
    ) or '<div class="muted">No hay pedidos por área en el período seleccionado.</div>'

    if fecha_desde and fecha_hasta:
        periodo_label = (
            f"{esc(orders_app.fecha_con_dia(fecha_desde))}"
            if fecha_desde == fecha_hasta
            else f"del <b>{esc(orders_app.fecha_con_dia(fecha_desde))}</b> "
                 f"al <b>{esc(orders_app.fecha_con_dia(fecha_hasta))}</b>"
        )
    else:
        periodo_label = "Todo el historial"

    is_consult_view = request.path == "/talma/consultar-pedidos"
    filters_panel = f"""
<section class="card no-print talma-filters">
  <div class="filter-title">Filtros de consulta</div>
  <form method="get" action="/talma/consultar-pedidos">
    <div class="grid grid3 talma-filter-grid">
      <div><label>Desde</label><input type="date" name="desde" value="{esc(fecha_desde)}"></div>
      <div><label>Hasta</label><input type="date" name="hasta" value="{esc(fecha_hasta)}"></div>
      <div><label>DNI del trabajador <span class="muted">(opcional)</span></label><input name="dni" value="{esc(dni_filter)}" maxlength="40" placeholder="Ej. 71206879"></div>
      <div><label>Área <span class="muted">(se bloquea al ingresar DNI)</span></label>
        <select id="talma-area-filter" name="area" {"disabled" if dni_filter else ""}>
          <option value="">Todas las áreas</option>
          {''.join(f'<option value="{esc(a)}" {"selected" if area_filter == a else ""}>{esc(a)}</option>' for a in SISTEMAS["talma"]["areas"])}
        </select>
      </div>
    </div>
    <div class="actions filter-actions">
      <button type="submit">Ver resultados</button>
      <a class="btn secondary" href="/talma/consultar-pedidos">Limpiar filtros</a>
    </div>
  </form>
</section>
<section class="card no-print talma-report-panel">
  <div class="talma-report-heading"><div><h2>Reportes y descargas</h2><p class="muted">Las opciones usan los filtros aplicados arriba.</p></div></div>
  <div class="talma-report-grid">
    <a class="talma-report-link talma-summary-report" href="/talma/excel?desde={esc(fecha_desde)}&hasta={esc(fecha_hasta)}&dni={esc(dni_filter)}&area={esc(area_filter)}"><span class="talma-report-icon">▤</span><span><b>Reporte resumido</b><small>Totales por persona y período</small></span><span class="talma-report-arrow">↓</span></a>
    <a class="talma-report-link talma-calendar-report" href="/talma/excel-calendario?desde={esc(fecha_desde)}&hasta={esc(fecha_hasta)}&dni={esc(dni_filter)}&area={esc(area_filter)}"><span class="talma-report-icon">▦</span><span><b>Excel calendario</b><small>Pedidos distribuidos por día</small></span><span class="talma-report-arrow">↓</span></a>
    <a class="talma-report-link talma-pu-report" href="/talma/report-pu?desde={esc(fecha_desde)}&hasta={esc(fecha_hasta)}"><span class="talma-report-icon">P/U</span><span><b>Reporte P/U</b><small>Aporte personal y de empresa</small></span><span class="talma-report-arrow">›</span></a>
    <a class="talma-report-link talma-detail-report" href="/admin/talma/excel?desde={esc(fecha_desde)}&hasta={esc(fecha_hasta)}&dni={esc(dni_filter)}&area={esc(area_filter)}"><span class="talma-report-icon">▧</span><span><b>Reporte detallado</b><small>Excel completo de pedidos</small></span><span class="talma-report-arrow">↓</span></a>
    <a class="talma-report-link talma-coupons-report" href="/talma/cupones?desde={esc(fecha_desde)}&hasta={esc(fecha_hasta)}&dni={esc(dni_filter)}&area={esc(area_filter)}"><span class="talma-report-icon">▣</span><span><b>Cuponera</b><small>PDF listo para imprimir</small></span><span class="talma-report-arrow">↓</span></a>
  </div>
</section>
<script>
(function(){{
  const dni = document.querySelector('input[name="dni"]');
  const area = document.getElementById('talma-area-filter');
  if (!dni || !area) return;
  function syncArea(){{
    const hasDni = dni.value.trim().length > 0;
    area.disabled = hasDni;
    if (hasDni) area.value = '';
    area.title = hasDni ? 'El área se desactiva cuando se consulta por DNI.' : '';
  }}
  dni.addEventListener('input', syncArea);
  syncArea();
}})();
</script>
<section class="card talma-summary-card">
  <h2>Pedidos por área — {periodo_label}</h2>
  <div class="area-stats">{area_cards}</div>
  <p class="muted" style="margin:10px 0 0">El conteo usa el rango seleccionado. La tabla de pedidos queda limitada por fecha, DNI y área.</p>
</section>
<section class="card talma-summary-card">
  <h2>Resumen por área y persona — {periodo_label}</h2>
  <div class="table-wrap talma-summary-wrap"><table class="talma-summary-table"><thead><tr><th>Área</th><th>Persona</th><th>DNI</th><th>Total pedidos</th></tr></thead><tbody>{''.join(summary) or '<tr><td colspan="4">No hay pedidos en este período.</td></tr>'}</tbody></table></div>
</section>
<section class="card talma-orders-card">
  <div class="talma-orders-heading"><div><h2>Pedidos TALMA</h2><p class="muted">{periodo_label}</p></div><span class="talma-order-count">{len(rows)} resultados</span></div>
  <div class="table-wrap"><table><thead><tr><th>Fecha</th><th>DNI</th><th>Persona</th><th>Área</th><th>Entrada</th><th>Plato de fondo</th><th>N° Almuerzo</th><th>Hora</th></tr></thead><tbody>{''.join(table_rows) or '<tr><td colspan="8">No hay pedidos en este período.</td></tr>'}</tbody></table></div>
</section>
"""
    dashboard_body = f"""
<div class="hero-total">
  <div class="hero-kicker">PEDIDOS TALMA — MES ACTUAL</div>
  <div class="hero-number">{monthly_total}</div>
  <div class="hero-date">menús pedidos en {month_name} de {today.year}</div>
</div>
<div class="grid grid3">
  <div class="stat highlight-stat">Pedidos del mes<b>{monthly_total}</b></div>
  <div class="stat highlight-stat">Pedidos de hoy<b>{daily_total}</b></div>
  <div class="stat period-stat">Período consultado<b style="font-size:18px;line-height:1.3">{periodo_label}</b></div>
</div>
"""
    if is_consult_view:
        body = dashboard_body + filters_panel
    else:
        body = dashboard_body + f"""<section class="card talma-dashboard-summary"><div class="talma-dashboard-heading"><div><div class="talma-eyebrow">VISTA RÁPIDA</div><h2>Resumen visual</h2></div><a class="btn talma-dashboard-cta" href="/talma/consultar-pedidos">Consultar pedidos <span aria-hidden="true">→</span></a></div><div class="area-stats">{area_cards}</div></section>"""
    extra = """<style>
.hero-total{background:linear-gradient(135deg,#142f3e,#1d637a);color:white;border-radius:24px;padding:24px;text-align:center;margin-bottom:20px;box-shadow:0 14px 40px rgba(20,47,62,.20)}
.hero-kicker{font-weight:800;letter-spacing:3px;font-size:14px}.hero-number{font-size:64px;font-weight:900;line-height:1;margin:7px 0}.hero-date{font-size:17px;font-weight:700}
.highlight-stat b{font-size:34px}.period-stat b{font-size:20px;line-height:1.25;font-weight:750}.period-stat{min-height:0}
.talma-summary-card{padding:14px 18px;margin-bottom:16px}
.talma-summary-card h2{font-size:20px;line-height:1.25;margin:0 0 10px}
.talma-summary-wrap{overflow-x:auto}
.talma-summary-table{display:inline-table;width:max-content;min-width:0;table-layout:auto;font-size:14px}
.talma-summary-table th,.talma-summary-table td{padding:4px 7px;line-height:1.2;white-space:nowrap}
.talma-summary-table td:nth-child(3),.talma-summary-table th:nth-child(3),.talma-summary-table td:last-child,.talma-summary-table th:last-child{text-align:center}
.talma-dashboard-summary{margin-top:20px}
.talma-dashboard-heading,.talma-report-heading,.talma-orders-heading{display:flex;align-items:center;justify-content:space-between;gap:16px;margin-bottom:15px}
.talma-dashboard-heading h2,.talma-report-heading h2,.talma-orders-heading h2{margin:2px 0 0;color:#203849}
.talma-report-heading p,.talma-orders-heading p{margin:4px 0 0}
.talma-dashboard-cta{display:inline-flex;align-items:center;gap:9px;background:#1d637a!important;color:#fff!important}
.talma-dashboard-cta:hover{background:#174e60!important}
.talma-report-panel{margin-top:16px}
.talma-report-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:11px}
.talma-report-link{display:grid;grid-template-columns:40px minmax(0,1fr) 24px;align-items:center;gap:12px;min-height:68px;padding:12px 14px;border:1px solid #dce5ea;border-radius:13px;background:#f8fafb;color:#203849;text-decoration:none;transition:transform .15s,box-shadow .15s,border-color .15s}
.talma-report-link:hover{transform:translateY(-1px);box-shadow:0 7px 17px rgba(20,47,62,.09);border-color:#9db9c5}
.talma-report-icon{display:grid;place-items:center;width:38px;height:38px;border-radius:11px;background:#e2edf1;color:#1d637a;font-size:18px;font-weight:850}
.talma-report-link b,.talma-report-link small{display:block}
.talma-report-link b{font-size:14px}
.talma-report-link small{margin-top:2px;color:#607181;font-size:12px;line-height:1.35}
.talma-report-arrow{justify-self:end;color:#1d637a;font-size:20px;font-weight:800}
.talma-report-link.talma-calendar-report .talma-report-icon{background:#deedf0;color:#2b7183}
.talma-report-link.talma-pu-report .talma-report-icon{background:#e1e9ed;color:#35566a;font-size:12px}
.talma-report-link.talma-detail-report .talma-report-icon{background:#e7eff3}
.talma-report-link.talma-coupons-report .talma-report-icon{background:#e8efe9;color:#355d4b}
.talma-order-count{flex:0 0 auto;padding:6px 10px;border-radius:999px;background:#e7eff3;color:#315568;font-size:12px;font-weight:800}
.area-stats{display:grid;grid-template-columns:repeat(auto-fit,minmax(130px,1fr));gap:10px}.area-stat{border:1px solid #dfe6eb;border-radius:14px;padding:12px;text-align:center;background:#f3f7f9}.area-stat span{display:block;font-weight:900;font-size:14px}.area-stat strong{display:block;font-size:34px;line-height:1.05;margin:5px 0;color:#1d637a}.area-stat small{color:#667085}
@media(max-width:700px){.talma-report-grid{grid-template-columns:1fr}.talma-dashboard-heading,.talma-report-heading,.talma-orders-heading{align-items:flex-start;flex-direction:column}.talma-order-count{align-self:flex-start}}
</style>"""
    return _talma_page("Consultar pedidos" if is_consult_view else "TALMA", body, extra)


@app.post("/talma/login")
def talma_login():
    password = request.form.get("password", "")
    if not hmac.compare_digest(password, _talma_password()):
        return _talma_login(True)
    value = _talma_session_value()
    secure = "; Secure" if request.headers.get("X-Forwarded-Proto") == "https" else ""
    response = redirect("/talma/")
    response.headers["Set-Cookie"] = f"talma_session={value}; Path=/; Max-Age=43200; HttpOnly; SameSite=Lax{secure}"
    return response


@app.get("/talma/logout")
def talma_logout():
    response = redirect("/talma")
    response.headers["Set-Cookie"] = "talma_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax"
    return response


@app.get("/talma/usuarios")
def talma_admin_users():
    """Gestión de personas TALMA: Excel oficial + personas añadidas manualmente."""
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    orders_app.init_db()
    edit_id = request.args.get("editar", "").strip()

    with orders_app.db() as conn:
        manual_rows = conn.execute(
            "SELECT id,email,dni,employee_name,area,active,created_at "
            "FROM talma_manual_users ORDER BY employee_name COLLATE NOCASE"
        ).fetchall()
        settings_rows = conn.execute("SELECT * FROM talma_person_settings").fetchall()

    manual_by_key = {(str(r["email"]).lower(), str(r["dni"])): r for r in manual_rows}
    settings_by_dni = {str(r["dni"]): r for r in settings_rows}
    people = []
    seen = set()

    for key, record in sorted(
        orders_app.TALMA_ROSTER.items(),
        key=lambda x: x[1]["nombre"].lower()
    ):
        email, dni = key.split("|", 1)
        manual = manual_by_key.get((email, dni))
        settings = settings_by_dni.get(dni)
        people.append({
            "source": "manual" if manual else "excel",
            "id": manual["id"] if manual else "",
            "email": manual["email"] if manual else ((settings["email"] or email) if settings else email),
            "dni": dni,
            "name": manual["employee_name"] if manual else ((settings["employee_name"] or record["nombre"]) if settings else record["nombre"]),
            "area": manual["area"] if manual else ((settings["area"] or record["area"]) if settings else record["area"]),
            "pu": settings["pu"] if settings else 1.54,
            "active": bool(manual["active"]) if manual else (bool(settings["active"]) if settings else True),
            "created": manual["created_at"] if manual else "Excel",
        })
        seen.add((email, dni))

    for r in manual_rows:
        key = (str(r["email"]).lower(), str(r["dni"]))
        if key not in seen:
            settings = settings_by_dni.get(str(r["dni"]))
            people.append({
                "source": "manual",
                "id": r["id"],
                "email": r["email"],
                "dni": r["dni"],
                "name": r["employee_name"],
                "area": r["area"],
                "pu": settings["pu"] if settings else 1.54,
                "active": bool(r["active"]) and (bool(settings["active"]) if settings else True),
                "created": r["created_at"],
            })

    people.sort(key=lambda r: r["name"].lower())
    edit_data = next(
        (r for r in people if str(r["dni"]) == request.args.get("editar_dni", "")
         or (r["source"] == "manual" and str(r["id"]) == edit_id)),
        None
    )

    feedback = ""
    if request.args.get("ok") == "1":
        feedback = '<div class="notice success">Persona guardada correctamente.</div>'
    elif request.args.get("ok") == "activated":
        feedback = '<div class="notice success">Persona activada correctamente.</div>'
    elif request.args.get("ok") == "deactivated":
        feedback = '<div class="notice success">Persona desactivada correctamente.</div>'
    elif request.args.get("ok") == "deleted":
        feedback = '<div class="notice success">Persona manual desactivada correctamente.</div>'
    elif request.args.get("error"):
        feedback = f'<div class="notice error">{orders_app.esc(request.args.get("error"))}</div>'

    if edit_data:
        form_title = "Editar persona"
        form_action = "/talma/usuarios/editar"
        submit = "Guardar cambios"
        hidden = (f'<input type="hidden" name="id" value="{orders_app.esc(str(edit_data["id"]))}">'
                  f'<input type="hidden" name="source" value="{edit_data["source"]}">'
                  f'<input type="hidden" name="original_dni" value="{orders_app.esc(edit_data["dni"])}">')
        cancel = '<a class="secondary" href="/talma/usuarios">Cancelar</a>'
    else:
        form_title = "Añadir persona manualmente"
        form_action = "/talma/usuarios"
        submit = "Añadir persona"
        hidden = ""
        cancel = ""

    form_email = orders_app.esc(edit_data["email"] if edit_data else "")
    form_dni = orders_app.esc(edit_data["dni"] if edit_data else "")
    form_name = orders_app.esc(edit_data["name"] if edit_data else "")
    form_area = orders_app.esc(edit_data["area"] if edit_data else "")
    form_pu = str(edit_data["pu"] if edit_data else "1.54").replace(".", ",")

    rows = []
    for r in people:
        source = "Excel" if r["source"] == "excel" else "Manual"
        status = "Activo" if r["active"] else "Inactivo"
        edit_href = (f'/talma/usuarios?editar={quote(str(r["id"]))}' if r["source"] == "manual"
                     else f'/talma/usuarios?editar_dni={quote(str(r["dni"]))}')
        next_active = 0 if r["active"] else 1
        toggle_label = "Desactivar" if r["active"] else "Activar"
        toggle_class = "deactivate-action" if r["active"] else "activate-action"
        actions = (f'<div class="person-actions"><a class="small-action" href="{edit_href}">Editar</a> '
                   f'<form method="post" action="/talma/usuarios/estado" class="toggle-person-form" '
                   f'onSubmit="return confirm(\'¿{toggle_label} esta persona?\');">'
                   f'<input type="hidden" name="dni" value="{orders_app.esc(r["dni"])}">'
                   f'<input type="hidden" name="active" value="{next_active}">'
                   f'<button type="submit" class="small-action {toggle_class}">{toggle_label}</button></form></div>')

        rows.append(
            f'<tr><td>{orders_app.esc(r["name"])}</td>'
            f'<td>{orders_app.esc(r["email"])}</td>'
            f'<td><b>{orders_app.esc(r["dni"])}</b></td>'
            f'<td>{orders_app.esc(r["area"])}</td><td>{str(r["pu"]).replace(".", ",")}</td>'
            f'<td>{source}</td><td>{status}</td><td>{actions}</td></tr>'
        )

    rows_html = "".join(rows) or '<tr><td colspan="8">No hay personas registradas.</td></tr>'

    body = f"""
<div class="admin-page">
{feedback}
<div class="admin-head">
  <div><div class="kicker">TALMA</div><h1>Personas y accesos</h1>
  <p>La base oficial proviene del Excel. También puedes añadir personas manualmente.</p></div>
  <a class="secondary" href="/talma">Volver al panel administrativo TALMA</a>
</div>

<section class="card">
  <h2>{form_title}</h2>
  <form method="post" action="{form_action}" class="user-form">
    {hidden}
    <label>Correo electrónico</label>
    <input type="email" name="email" maxlength="180" required value="{form_email}" placeholder="correo@empresa.com">

    <label>DNI</label>
    <input name="dni" inputmode="numeric" maxlength="8" minlength="8" required value="{form_dni}" placeholder="71206879" {"readonly" if edit_data else ""}>

    <label>Nombre y apellidos</label>
    <input name="nombre" maxlength="120" required value="{form_name}" placeholder="Nombre completo">

    <label>Área</label>
    <input name="area" maxlength="80" required value="{form_area}" placeholder="Área">

    <label>P/U — aporte del trabajador (S/)</label>
    <input name="pu" inputmode="decimal" required value="{form_pu}" placeholder="1,54">

    <div class="actions">
      <button type="submit">{submit}</button>
      {cancel}
    </div>
  </form>
  <p class="help">El aporte P/U se aplica a los reportes. El valor inicial es S/ 1,54.</p>
</section>

<section class="card">
  <div class="section-head">
    <div><h2>Personas registradas ({len(people)})</h2><p class="help">Excel oficial + personas manuales.</p></div>
    <a class="secondary" href="/talma/usuarios/excel">Descargar Excel de personas</a>
  </div>
  <div class="table-wrap">
    <table><thead><tr><th>Nombre</th><th>Correo</th><th>DNI</th><th>Área</th><th>P/U (S/)</th><th>Origen</th><th>Estado</th><th>Acciones</th></tr></thead>
    <tbody>{rows_html}</tbody></table>
  </div>
</section>
</div>"""
    extra = """<style>
.admin-page{max-width:1240px;margin:30px auto;padding:0 18px}
.admin-head,.section-head{display:flex;justify-content:space-between;gap:20px;align-items:flex-start;margin-bottom:18px}
.admin-head h1,.section-head h2{margin:4px 0 6px}
.kicker{font-size:12px;font-weight:800;letter-spacing:2px;color:#1d637a}
.card{background:#fff;border:1px solid #d8dfe6;border-radius:15px;padding:22px;margin-bottom:18px;box-shadow:0 5px 18px rgba(16,24,40,.05)}
.user-form{max-width:720px}.user-form label{display:block;font-weight:700;margin:12px 0 6px}
.user-form input{width:100%;box-sizing:border-box;padding:11px 12px;border:1px solid #cfd8dc;border-radius:9px;font:inherit}
.user-form button{margin-top:16px;border:0;border-radius:9px;padding:11px 15px;background:#1d637a;color:#fff;font-weight:700;cursor:pointer}
.actions{display:flex;gap:10px;flex-wrap:wrap;align-items:center}
.secondary{display:inline-block;padding:10px 14px;border-radius:9px;background:#e7eff3;color:#294b5d;text-decoration:none;font-weight:700}
.help,.muted{font-size:12px;color:#667085;line-height:1.5}
.notice{padding:12px 14px;border-radius:10px;margin-bottom:16px}
.notice.success{background:#ecfdf3;color:#067647;border:1px solid #abefc6}
.notice.error{background:#fef3f2;color:#b42318;border:1px solid #fecdca}
.table-wrap{overflow:auto}table{width:100%;border-collapse:collapse}
th,td{padding:10px;border-bottom:1px solid #e4e7ec;text-align:left;vertical-align:top;white-space:nowrap}
.small-action{color:#1d637a;font-weight:700;text-decoration:none}.danger-text{color:#b42318}
.person-actions{display:flex;align-items:center;gap:12px}.toggle-person-form{margin:0}
.toggle-person-form button{border:0;padding:0;background:none;font:inherit;cursor:pointer}
.toggle-person-form .activate-action{color:#067647}.toggle-person-form .deactivate-action{color:#b42318}
@media(max-width:800px){.admin-head,.section-head{flex-direction:column}}
</style>"""
    return _talma_page("Personas TALMA", body, extra)


@app.post("/talma/usuarios")
def talma_admin_users_create():
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    orders_app.init_db()
    email = request.form.get("email", "").strip().lower()
    dni = request.form.get("dni", "").strip()
    name = request.form.get("nombre", "").strip()
    area = request.form.get("area", "").strip()
    pu_text = request.form.get("pu", "1,54").strip().replace(",", ".")
    try:
        pu = round(float(pu_text), 2)
        valid_pu = 0 <= pu <= 11
    except ValueError:
        pu, valid_pu = 1.54, False

    if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email) or not re.fullmatch(r"\d{8}", dni) or len(name) < 3 or not area or not valid_pu:
        return redirect("/talma/usuarios?error=Datos+incompletos")

    with orders_app.db() as conn:
        collision = conn.execute(
            "SELECT id FROM talma_manual_users WHERE dni=? OR lower(email)=?",
            (dni, email)
        ).fetchone()
        excel_dni = any(str(r["dni"]) == dni for r in orders_app.TALMA_ROSTER.values())
        excel_email = any(str(r["email"]).lower() == email for r in orders_app.TALMA_ROSTER.values())
        if collision or excel_dni or excel_email:
            return redirect("/talma/usuarios?error=Ese+DNI+o+correo+ya+existe+en+TALMA")

        conn.execute(
            "INSERT INTO talma_manual_users(email,dni,employee_name,area,active,created_at) VALUES(?,?,?,?,1,?)",
            (email, dni, name, area, orders_app.now_iso())
        )
        conn.execute("""INSERT INTO talma_person_settings(dni,email,employee_name,area,pu,active,updated_at)
                        VALUES(?,?,?,?,?,1,?) ON CONFLICT(dni) DO UPDATE SET
                        email=excluded.email,employee_name=excluded.employee_name,area=excluded.area,
                        pu=excluded.pu,active=1,updated_at=excluded.updated_at""",
                     (dni, email, name, area, pu, orders_app.now_iso()))

    return redirect("/talma/usuarios?ok=1")


@app.post("/talma/usuarios/editar")
def talma_admin_users_edit():
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    orders_app.init_db()
    user_id = request.form.get("id", "").strip()
    source = request.form.get("source", "manual").strip()
    original_dni = request.form.get("original_dni", "").strip()
    email = request.form.get("email", "").strip().lower()
    dni = request.form.get("dni", "").strip()
    name = request.form.get("nombre", "").strip()
    area = request.form.get("area", "").strip()
    pu_text = request.form.get("pu", "1,54").strip().replace(",", ".")
    try:
        pu = round(float(pu_text), 2)
        valid_pu = 0 <= pu <= 11
    except ValueError:
        pu, valid_pu = 1.54, False

    if (not original_dni or not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", email)
            or not re.fullmatch(r"\d{8}", dni) or len(name) < 3 or not area or not valid_pu):
        return redirect("/talma/usuarios?error=Datos+incompletos")

    with orders_app.db() as conn:
        if source == "manual":
            current = conn.execute("SELECT id FROM talma_manual_users WHERE id=? AND dni=?", (user_id, original_dni)).fetchone()
            if not current:
                return redirect("/talma/usuarios?error=Persona+no+encontrada")
            conn.execute("UPDATE talma_manual_users SET email=?,employee_name=?,area=?,active=1 WHERE id=?",
                         (email, name, area, user_id))
        else:
            is_roster = any(str(r.get("dni", "")) == original_dni for r in orders_app.TALMA_ROSTER.values())
            if not is_roster:
                return redirect("/talma/usuarios?error=Persona+no+encontrada")
        conn.execute("""INSERT INTO talma_person_settings(dni,email,employee_name,area,pu,active,updated_at)
                        VALUES(?,?,?,?,?,1,?) ON CONFLICT(dni) DO UPDATE SET
                        email=excluded.email,employee_name=excluded.employee_name,area=excluded.area,
                        pu=excluded.pu,active=1,updated_at=excluded.updated_at""",
                     (original_dni, email, name, area, pu, orders_app.now_iso()))

    return redirect("/talma/usuarios?ok=1")


@app.post("/talma/usuarios/estado")
def talma_admin_users_toggle_status():
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    dni = request.form.get("dni", "").strip()
    active_text = request.form.get("active", "").strip()
    if not re.fullmatch(r"\d{8}", dni) or active_text not in {"0", "1"}:
        return redirect("/talma/usuarios?error=Datos+inv%C3%A1lidos")

    is_roster_person = any(str(person.get("dni", "")).strip() == dni for person in orders_app.TALMA_ROSTER.values())
    with orders_app.db() as conn:
        manual = conn.execute("SELECT dni FROM talma_manual_users WHERE dni=?", (dni,)).fetchone()
        if not manual and not is_roster_person:
            return redirect("/talma/usuarios?error=Persona+no+encontrada")

        active = int(active_text)
        now = orders_app.now_iso()
        if manual:
            conn.execute("UPDATE talma_manual_users SET active=? WHERE dni=?", (active, dni))
        conn.execute(
            """INSERT INTO talma_person_settings(dni,active,updated_at) VALUES(?,?,?)
               ON CONFLICT(dni) DO UPDATE SET active=excluded.active,updated_at=excluded.updated_at""",
            (dni, active, now),
        )

    return redirect(f"/talma/usuarios?ok={'activated' if active else 'deactivated'}")


@app.get("/talma/usuarios/eliminar")
def talma_admin_users_delete():
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    orders_app.init_db()
    user_id = request.args.get("id", "").strip()
    dni = request.args.get("dni", "").strip()
    if user_id:
        with orders_app.db() as conn:
            row = conn.execute("SELECT dni FROM talma_manual_users WHERE id=?", (user_id,)).fetchone()
            conn.execute("UPDATE talma_manual_users SET active=0 WHERE id=?", (user_id,))
            if row:
                conn.execute("UPDATE talma_person_settings SET active=0,updated_at=? WHERE dni=?",
                             (orders_app.now_iso(), row["dni"]))
    elif dni:
        with orders_app.db() as conn:
            conn.execute("""INSERT INTO talma_person_settings(dni,active,updated_at) VALUES(?,0,?)
                            ON CONFLICT(dni) DO UPDATE SET active=0,updated_at=excluded.updated_at""",
                         (dni, orders_app.now_iso()))
    return redirect("/talma/usuarios?ok=deleted")




@app.get("/talma/usuarios/excel")
def talma_admin_users_excel():
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    orders_app.init_db()

    people = []
    seen = set()

    with orders_app.db() as conn:
        manual_rows = conn.execute(
            "SELECT email,dni,employee_name,area,active "
            "FROM talma_manual_users WHERE active=1 ORDER BY employee_name COLLATE NOCASE"
        ).fetchall()
        settings_rows = conn.execute("SELECT * FROM talma_person_settings").fetchall()

    manual_by_key = {(str(r["email"]).lower(), str(r["dni"])): r for r in manual_rows}
    settings_by_dni = {str(r["dni"]): r for r in settings_rows}

    for key, record in sorted(
        orders_app.TALMA_ROSTER.items(),
        key=lambda x: x[1]["nombre"].lower()
    ):
        email, dni = key.split("|", 1)
        manual = manual_by_key.get((email, dni))
        settings = settings_by_dni.get(dni)
        if settings and not bool(settings["active"]):
            continue
        people.append([
            manual["employee_name"] if manual else ((settings["employee_name"] or record["nombre"]) if settings else record["nombre"]),
            manual["email"] if manual else ((settings["email"] or email) if settings else email),
            manual["dni"] if manual else dni,
            manual["area"] if manual else ((settings["area"] or record["area"]) if settings else record["area"]),
            settings["pu"] if settings else 1.54,
            "Manual" if manual else "Excel",
        ])
        seen.add((email, dni))

    for r in manual_rows:
        key = (str(r["email"]).lower(), str(r["dni"]))
        if key not in seen:
            settings = settings_by_dni.get(str(r["dni"]))
            if settings and not bool(settings["active"]):
                continue
            people.append([
                r["employee_name"], r["email"], r["dni"], r["area"],
                settings["pu"] if settings else 1.54, "Manual"
            ])

    wb = Workbook()
    ws = wb.active
    ws.title = "Personas TALMA"
    ws.append(["Nombre y apellidos", "Correo", "DNI", "Área", "P/U (S/)", "Origen"])
    for row in sorted(people, key=lambda x: x[0].lower()):
        ws.append(row)

    for i, width in enumerate([36, 40, 18, 24, 14, 14], 1):
        ws.column_dimensions[get_column_letter(i)].width = width

    fill = PatternFill("solid", fgColor="176B43")
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)

    return send_file(
        output,
        as_attachment=True,
        download_name=f"personas_talma_{datetime.now():%Y%m%d_%H%M%S}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


@app.get("/talma/excel")
def talma_excel():
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()
    orders_app.init_db()
    fecha_desde = request.args.get("desde", "").strip()
    fecha_hasta = request.args.get("hasta", "").strip()
    dni_filter = request.args.get("dni", "").strip()[:20]
    # Si se consulta por DNI, el área no se puede combinar con ese filtro.
    area_filter = talma_display_area(request.args.get("area", ""))[:40] if not dni_filter else ""

    def _valid_iso(value):
        try:
            datetime.strptime(value, "%Y-%m-%d")
            return True
        except ValueError:
            return False

    if fecha_desde and not _valid_iso(fecha_desde): fecha_desde = ""
    if fecha_hasta and not _valid_iso(fecha_hasta): fecha_hasta = ""
    if fecha_desde and not fecha_hasta: fecha_hasta = fecha_desde
    if fecha_hasta and not fecha_desde: fecha_desde = fecha_hasta
    if fecha_desde and fecha_hasta and fecha_desde > fecha_hasta:
        fecha_desde, fecha_hasta = fecha_hasta, fecha_desde

    with orders_app.db() as conn:
        sql = """SELECT o.order_date, o.employee_name,
                      o.dni AS dni,
                      o.area, o.entry_item, o.main_item, o.notes, o.created_at
               FROM orders o JOIN companies c ON c.id=o.company_id
               WHERE c.slug='talma'"""
        args = []
        if dni_filter:
            sql += " AND o.dni=?"; args.append(dni_filter)
        if area_filter:
            area_sql, area_args = talma_area_sql_filter(area_filter)
            if area_sql:
                sql += " AND " + area_sql
                args.extend(area_args)
        if fecha_desde:
            sql += " AND o.order_date>=?"; args.append(fecha_desde)
        if fecha_hasta:
            sql += " AND o.order_date<=?"; args.append(fecha_hasta)
        sql += " ORDER BY o.order_date, CASE WHEN o.dni='' THEN 1 ELSE 0 END, o.dni, o.employee_name COLLATE NOCASE, o.id"
        rows = conn.execute(sql, args).fetchall()
    wb = Workbook()
    ws = wb.active
    ws.title = "Resumen TALMA"

    # El reporte Excel refleja exactamente el resumen visible del panel:
    # una fila por combinación DNI + Área + Persona y el total de pedidos.
    grouped = {}
    for r in rows:
        dni = str(r["dni"] or "").strip() or "—"
        area = talma_display_area(r["area"]) or "SIN ÁREA"
        person = str(r["employee_name"] or "").strip() or "SIN NOMBRE"
        key = (dni, area, person)
        grouped[key] = grouped.get(key, 0) + 1

    # Encabezado visual amplio para que el archivo sea legible de inmediato
    # y muestre el período usado para generar el reporte.
    if fecha_desde and fecha_hasta:
        if fecha_desde == fecha_hasta:
            period_label = orders_app.fecha_con_dia(fecha_desde)
        else:
            period_label = f"del {orders_app.fecha_con_dia(fecha_desde)} al {orders_app.fecha_con_dia(fecha_hasta)}"
    else:
        period_label = "Todo el historial"

    ws.merge_cells("A1:D1")
    ws["A1"] = "REPORTE TALMA — RESUMEN DE PEDIDOS"
    ws["A1"].font = Font(bold=True, size=18, color="FFFFFF")
    ws["A1"].fill = PatternFill("solid", fgColor="176B43")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:D2")
    ws["A2"] = f"Período consultado: {period_label}"
    ws["A2"].font = Font(bold=True, size=12, color="17324D")
    ws["A2"].fill = PatternFill("solid", fgColor="EAF4EF")
    ws["A2"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[2].height = 22

    ws.append([])  # fila 3: separación visual
    ws.append(["DNI", "Área", "Persona", "Total pedidos"])

    header_fill = PatternFill("solid", fgColor="176B43")
    header_font = Font(bold=True, color="FFFFFF", size=11)
    thin = Side(style="thin", color="D6DEE5")
    for cell in ws[4]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws.row_dimensions[4].height = 24

    for (dni, area, person), total in sorted(
        grouped.items(),
        key=lambda item: (item[0][1].upper(), item[0][2].upper(), item[0][0])
    ):
        ws.append([dni, area, person, total])

    for row in ws.iter_rows(min_row=5, max_row=ws.max_row):
        for cell in row:
            cell.alignment = Alignment(vertical="center")
            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)
        row[3].alignment = Alignment(horizontal="center", vertical="center")

    # Anchos equilibrados: el reporte ocupa una zona cómoda de una pantalla
    # de laptop sin generar columnas gigantes. La Persona recibe más espacio.
    ws.column_dimensions["A"].width = 14
    ws.column_dimensions["B"].width = 24
    ws.column_dimensions["C"].width = 42
    ws.column_dimensions["D"].width = 16
    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:D{ws.max_row}"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100

    # El nombre/encabezado identifica automáticamente persona o área, igual
    # que el Excel detallado, para que ambos reportes sean consistentes.
    unique_names = []
    for r in rows:
        name = str(r["employee_name"] or "").strip()
        if name and name not in unique_names:
            unique_names.append(name)

    def _summary_period_label():
        if fecha_desde and fecha_hasta:
            d1 = datetime.strptime(fecha_desde, "%Y-%m-%d")
            d2 = datetime.strptime(fecha_hasta, "%Y-%m-%d")
            if d1.date() == d2.date():
                return d1.strftime("%d-%m-%Y")
            if d1.year == d2.year:
                return f"{d1:%d-%m} al {d2:%d-%m %Y}"
            return f"{d1:%d-%m-%Y} al {d2:%d-%m-%Y}"
        return "Todo el historial"

    period_for_name = _summary_period_label()
    if dni_filter and unique_names:
        summary_identity = person_key(unique_names[0]).replace(" ", "_")[:50]
        summary_title = f"PEDIDOS {unique_names[0]} — {period_for_name}"
        if rows:
            detected_area = talma_display_area(rows[0]["area"] or "").strip()
            if detected_area:
                summary_title = f"PEDIDOS {unique_names[0]} — {detected_area} — {period_for_name}"
                summary_identity = f"{summary_identity}_{detected_area.replace(' ', '_')}"[:65]
    elif area_filter:
        summary_identity = talma_display_area(area_filter).replace(" ", "_")
        summary_title = f"PEDIDOS TALMA {area_filter} — {period_for_name}"
    else:
        summary_identity = "historial"
        summary_title = f"PEDIDOS TALMA — {period_for_name}"

    # Amplía el título del resumen para que tenga el mismo identificador visual
    # que el reporte detallado.
    ws["A1"] = summary_title

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    suffix = f"_{summary_identity}_{fecha_desde}_a_{fecha_hasta}" if fecha_desde and fecha_hasta else f"_{summary_identity}_historial_completo"
    return send_file(output, as_attachment=True, download_name=f"pedidos_talma{suffix}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/talma/report-pu")
def talma_report_pu():
    """Vista y Excel de aportes P/U de trabajadores para un rango de fechas."""
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()
    orders_app.init_db()
    fecha_desde = request.args.get("desde", "").strip()
    fecha_hasta = request.args.get("hasta", "").strip()

    def parse_day(value):
        try:
            return datetime.strptime(value, "%Y-%m-%d").date() if value else None
        except ValueError:
            return None

    desde, hasta = parse_day(fecha_desde), parse_day(fecha_hasta)
    if desde and not hasta:
        hasta = desde
    if hasta and not desde:
        desde = hasta
    if desde and hasta and desde > hasta:
        desde, hasta = hasta, desde
    fecha_desde = desde.isoformat() if desde else ""
    fecha_hasta = hasta.isoformat() if hasta else ""

    with orders_app.db() as conn:
        sql = """SELECT o.order_date,o.employee_name,o.dni,o.area
                 FROM orders o JOIN companies c ON c.id=o.company_id
                 WHERE c.slug='talma'"""
        args = []
        if fecha_desde:
            sql += " AND o.order_date>=?"; args.append(fecha_desde)
        if fecha_hasta:
            sql += " AND o.order_date<=?"; args.append(fecha_hasta)
        sql += " ORDER BY o.employee_name COLLATE NOCASE,o.dni,o.order_date,o.id"
        orders = conn.execute(sql, args).fetchall()
        settings = {str(row["dni"]): row for row in conn.execute("SELECT dni,pu,employee_name,area FROM talma_person_settings")}

    order_dates = sorted({str(row["order_date"] or "")[:10] for row in orders if row["order_date"]})
    if not desde and order_dates:
        desde = datetime.strptime(order_dates[0], "%Y-%m-%d").date()
    if not hasta and order_dates:
        hasta = datetime.strptime(order_dates[-1], "%Y-%m-%d").date()
    calendar = []
    if desde and hasta:
        day = desde
        while day <= hasta:
            calendar.append(day.isoformat())
            day += timedelta(days=1)
    spanish_days = ["lun", "mar", "mié", "jue", "vie", "sáb", "dom"]
    day_headers = {value: f"{spanish_days[datetime.strptime(value, '%Y-%m-%d').weekday()]} {datetime.strptime(value, '%Y-%m-%d').day}" for value in calendar}
    people = {}
    daily_counts = Counter()
    for order in orders:
        dni = str(order["dni"] or "").strip()
        key = dni or person_key(order["employee_name"])
        current_person = settings.get(dni)
        person = people.setdefault(key, {
            "name": str((current_person["employee_name"] if current_person else "") or order["employee_name"] or "SIN NOMBRE").strip(),
            "area": talma_display_area((current_person["area"] if current_person else "") or order["area"]),
            "dni": dni, "dates": Counter(),
            "pu": float(current_person["pu"] if current_person else 1.54),
        })
        date_key = str(order["order_date"] or "")[:10]
        person["dates"][date_key] += 1
        daily_counts[date_key] += 1
    for person in people.values():
        person["count"] = sum(person["dates"].values())
        person["employee_total"] = round(person["count"] * person["pu"], 2)
        person["company_total"] = round(person["count"] * (11 - person["pu"]), 2)
    people_list = sorted(people.values(), key=lambda row: row["name"].casefold())
    order_count = sum(daily_counts.values())
    employee_total = round(sum(person["employee_total"] for person in people_list), 2)
    company_total = round(sum(person["company_total"] for person in people_list), 2)
    invoice_total = round(order_count * 11, 2)

    if request.args.get("formato") == "excel":
        wb = Workbook()
        ws = wb.active
        ws.title = "Reporte P-U"
        headers = ["PERSONA", "ÁREA", "DNI"] + [day_headers[d] for d in calendar] + ["TOTAL P/U", "PAGA EMPRESA", "TOTAL MENÚS"]
        ws.append(["REPORTE P/U — TALMA"])
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        ws["A1"].font = Font(bold=True, size=16, color="FFFFFF")
        ws["A1"].fill = PatternFill("solid", fgColor="176B43")
        ws["A1"].alignment = Alignment(horizontal="center")
        ws.append(headers)
        header_fill = PatternFill("solid", fgColor="176B43")
        light_fill = PatternFill("solid", fgColor="E7EDF1")
        thin = Side(style="thin", color="808080")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)
        for col_idx, cell in enumerate(ws[2], 1):
            cell.font = Font(bold=True, color="FFFFFF" if col_idx in (1, len(headers)) or col_idx == len(headers)-1 else "17212B")
            cell.fill = header_fill if col_idx in (1, len(headers), len(headers)-1) else light_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        for person in people_list:
            row = [person["name"], person["area"], person["dni"]]
            row.extend(person["pu"] if person["dates"].get(date_value) else None for date_value in calendar)
            ws.append(row)
            row_number = ws.max_row
            first_day_col = 4
            last_day_col = 3 + len(calendar)
            menus_col = len(headers)
            ws.cell(row_number, menus_col, person["count"])
            if calendar:
                day_range = f"{get_column_letter(first_day_col)}{row_number}:{get_column_letter(last_day_col)}{row_number}"
                ws.cell(row_number, len(headers)-2, f"=SUM({day_range})")
                ws.cell(row_number, len(headers)-1, f"=COUNT({day_range})*11-SUM({day_range})")
            else:
                ws.cell(row_number, len(headers)-2, 0)
                ws.cell(row_number, len(headers)-1, 0)
        total_row = ws.max_row + 1
        ws.cell(total_row, 1, "PEDIDOS DEL DÍA")
        for idx, date_value in enumerate(calendar, 4):
            col = get_column_letter(idx)
            ws.cell(total_row, idx, f'=COUNT({col}3:{col}{total_row-1})' if people_list else 0)
        ws.cell(total_row, len(headers), f"=SUM({get_column_letter(len(headers))}3:{get_column_letter(len(headers))}{total_row-1})" if people_list else 0)
        summary_row = total_row + 1
        ws.cell(summary_row, 1, "TOTAL APORTA EL PERSONAL")
        ws.cell(summary_row, len(headers)-2, f"=SUM({get_column_letter(len(headers)-2)}3:{get_column_letter(len(headers)-2)}{total_row-1})" if people_list else 0)
        ws.cell(summary_row + 1, 1, "TOTAL EMPRESA")
        ws.cell(summary_row + 1, len(headers)-1, f"=SUM({get_column_letter(len(headers)-1)}3:{get_column_letter(len(headers)-1)}{total_row-1})" if people_list else 0)
        ws.cell(summary_row + 2, 1, "TOTAL A FACTURAR (S/ 11,00 × pedidos)")
        ws.cell(summary_row + 2, len(headers)-1, f"=SUM({get_column_letter(len(headers)-2)}{summary_row},{get_column_letter(len(headers)-1)}{summary_row+1})")
        for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(headers)):
            for cell in row:
                cell.border = border
                cell.alignment = Alignment(horizontal="left" if cell.column == 1 else "center", vertical="center")
                if cell.column >= 4 and cell.row not in (total_row,) and cell.column < len(headers):
                    cell.number_format = '"S/ "#,##0.00;[Red]-"S/ "#,##0.00;–'
        for cell in ws[total_row]:
            cell.font = Font(bold=True)
            cell.fill = PatternFill("solid", fgColor="FFF2CC")
            if 4 <= cell.column < len(headers):
                cell.number_format = "0"
        for row_idx in range(summary_row, summary_row + 3):
            for cell in ws[row_idx]:
                cell.font = Font(bold=True)
                cell.fill = PatternFill("solid", fgColor="EAF4EF")
        ws.column_dimensions["A"].width = 38
        ws.column_dimensions["B"].width = 24
        ws.column_dimensions["C"].width = 16
        for idx in range(4, len(headers)+1):
            ws.column_dimensions[get_column_letter(idx)].width = 15
        ws.freeze_panes = "B3"
        ws.auto_filter.ref = f"A2:{get_column_letter(len(headers))}{total_row-1}" if people_list else f"A2:{get_column_letter(len(headers))}2"
        ws.sheet_view.showGridLines = False
        output = io.BytesIO(); wb.save(output); output.seek(0)
        suffix = f"_{fecha_desde}_a_{fecha_hasta}" if fecha_desde and fecha_hasta else "_historial"
        return send_file(output, as_attachment=True, download_name=f"reporte_pu_talma{suffix}.xlsx",
                         mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    rows = []
    def pu_text(value):
        return f"{value:,.2f}".replace(",", "~").replace(".", ",").replace("~", ".")

    for person in people_list:
        cells = "".join(f'<td>{pu_text(person["pu"])}</td>' if person["dates"].get(day) else "<td></td>" for day in calendar)
        rows.append(f'<tr><td>{esc(person["name"])}</td>{cells}<td><b>S/ {pu_text(person["employee_total"])}</b></td><td>S/ {pu_text(person["company_total"])}</td></tr>')
    count_cells = "".join(f"<td><b>{daily_counts.get(day, 0)}</b></td>" for day in calendar)
    col_count = len(calendar) + 3
    body = f'''<div class="admin-page"><section class="card"><div class="section-head"><div><h1>Reporte P/U TALMA</h1><p class="help">Solo aparecen trabajadores con al menos un pedido en el rango. Cada pedido asigna el P/U configurado a la persona; la empresa paga S/ 11,00 menos ese aporte.</p></div><a class="secondary" href="/talma/report-pu?desde={esc(fecha_desde)}&hasta={esc(fecha_hasta)}&formato=excel">Descargar Excel</a></div>
<form method="get" action="/talma/report-pu" class="report-range"><label>Desde <input type="date" name="desde" value="{esc(fecha_desde)}"></label><label>Hasta <input type="date" name="hasta" value="{esc(fecha_hasta)}"></label><button type="submit">Ver reporte</button></form>
<div class="table-wrap"><table class="pu-table"><thead><tr><th>Persona</th>{''.join(f'<th>{day_headers[day]}</th>' for day in calendar)}<th>Total P/U</th><th>Paga empresa</th></tr></thead><tbody>{''.join(rows) or f'<tr><td colspan="{col_count}">No hay pedidos en este período.</td></tr>'}<tr class="sum-row"><th>Pedidos del día</th>{count_cells}<th>{order_count}</th><th></th></tr><tr class="sum-row"><th colspan="{len(calendar)+1}">Total aporta el personal</th><th>S/ {pu_text(employee_total)}</th><th></th></tr><tr class="sum-row"><th colspan="{len(calendar)+2}">Total empresa</th><th>S/ {pu_text(company_total)}</th></tr><tr class="sum-row invoice"><th colspan="{len(calendar)+2}">Total a facturar (S/ 11,00 × pedidos)</th><th>S/ {pu_text(invoice_total)}</th></tr></tbody></table></div></section></div>'''
    extra = """<style>.admin-page{max-width:1500px;margin:28px auto;padding:0 18px}.card{background:#fff;border:1px solid #d8dfe6;border-radius:15px;padding:22px;margin-bottom:18px}.section-head{display:flex;justify-content:space-between;gap:16px;align-items:flex-start}.section-head h1{margin:0 0 8px}.help{color:#667085;font-size:13px;line-height:1.5}.secondary{display:inline-block;padding:10px 14px;border-radius:9px;background:#e7eff3;color:#294b5d;text-decoration:none;font-weight:700}.report-range{display:flex;gap:14px;align-items:end;margin:18px 0;flex-wrap:wrap}.report-range label{display:grid;gap:6px;font-weight:700}.report-range input{padding:9px;border:1px solid #cfd8dc;border-radius:7px}.report-range button{border:0;border-radius:8px;padding:10px 14px;background:#1d637a;color:#fff;font-weight:700}.table-wrap{overflow:auto}.pu-table{border-collapse:collapse;white-space:nowrap;min-width:100%}.pu-table th,.pu-table td{border:1px solid #cbd5dc;padding:7px 10px;text-align:center}.pu-table thead th{background:#142f3e;color:#fff}.pu-table th:first-child,.pu-table td:first-child{text-align:left}.pu-table .sum-row{background:#fff2cc}.pu-table .invoice{background:#eaf4ef}.pu-table tbody tr:nth-child(even):not(.sum-row){background:#f7faf8}</style>"""
    return _talma_page("Report P/U", body, extra)


@app.get("/talma/excel-calendario")
def talma_excel_calendario():
    """Genera una matriz calendario: personas por fila, fechas por columna y X por pedido."""
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    orders_app.init_db()
    fecha_desde = request.args.get("desde", "").strip()
    fecha_hasta = request.args.get("hasta", "").strip()
    dni_filter = request.args.get("dni", "").strip()[:20]
    area_filter = talma_display_area(request.args.get("area", ""))[:40] if not dni_filter else ""

    def _valid_iso(value):
        try:
            return datetime.strptime(value, "%Y-%m-%d")
        except ValueError:
            return None

    desde_dt = _valid_iso(fecha_desde) if fecha_desde else None
    hasta_dt = _valid_iso(fecha_hasta) if fecha_hasta else None
    if not desde_dt:
        fecha_desde = ""
    if not hasta_dt:
        fecha_hasta = ""
    if fecha_desde and not fecha_hasta:
        fecha_hasta, hasta_dt = fecha_desde, desde_dt
    if fecha_hasta and not fecha_desde:
        fecha_desde, desde_dt = fecha_hasta, hasta_dt
    if desde_dt and hasta_dt and desde_dt > hasta_dt:
        fecha_desde, fecha_hasta = fecha_hasta, fecha_desde
        desde_dt, hasta_dt = hasta_dt, desde_dt

    with orders_app.db() as conn:
        sql = """SELECT o.order_date, o.employee_name, o.dni, o.area
                 FROM orders o JOIN companies c ON c.id=o.company_id
                 WHERE c.slug='talma'"""
        args = []
        if dni_filter:
            sql += " AND o.dni=?"; args.append(dni_filter)
        if area_filter:
            area_sql, area_args = talma_area_sql_filter(area_filter)
            if area_sql:
                sql += " AND " + area_sql
                args.extend(area_args)
        if fecha_desde:
            sql += " AND o.order_date>=?"; args.append(fecha_desde)
        if fecha_hasta:
            sql += " AND o.order_date<=?"; args.append(fecha_hasta)
        sql += " ORDER BY o.employee_name COLLATE NOCASE, o.dni, o.order_date, o.id"
        rows = conn.execute(sql, args).fetchall()

    # Una columna por día. Con rango explícito se conservan también los días sin pedidos.
    order_dates = sorted({str(row["order_date"] or "")[:10] for row in rows if row["order_date"]})
    if not fecha_desde and order_dates:
        desde_dt = datetime.strptime(order_dates[0], "%Y-%m-%d")
    if not fecha_hasta and order_dates:
        hasta_dt = datetime.strptime(order_dates[-1], "%Y-%m-%d")
    calendar_dates = []
    if desde_dt and hasta_dt:
        current = desde_dt
        while current <= hasta_dt:
            calendar_dates.append(current.date())
            current += timedelta(days=1)

    people = {}
    for row in rows:
        name = str(row["employee_name"] or "").strip() or "SIN NOMBRE"
        dni = str(row["dni"] or "").strip()
        key = (dni, person_key(name))
        item = people.setdefault(key, {"name": name, "dates": Counter(), "total": 0})
        item["dates"][str(row["order_date"] or "")[:10]] += 1
        item["total"] += 1

    wb = Workbook()
    ws = wb.active
    ws.title = "Calendario TALMA"
    headers = ["PERSONA"] + [date_value for date_value in calendar_dates] + ["TOTAL ALMUERZOS"]
    last_col = len(headers)
    last_letter = get_column_letter(last_col)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=last_col)
    ws.cell(1, 1).value = "CALENDARIO DE ALMUERZOS — TALMA"
    ws.cell(1, 1).font = Font(bold=True, size=16, color="FFFFFF")
    ws.cell(1, 1).fill = PatternFill("solid", fgColor="176B43")
    ws.cell(1, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    ws.append(headers)
    header_fill = PatternFill("solid", fgColor="176B43")
    date_fill = PatternFill("solid", fgColor="E7EDF1")
    total_fill = PatternFill("solid", fgColor="176B43")
    thin = Side(style="thin", color="808080")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for col_idx, cell in enumerate(ws[2], start=1):
        cell.font = Font(bold=True, color="FFFFFF" if col_idx in (1, last_col) else "17212B")
        cell.fill = header_fill if col_idx in (1, last_col) else date_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = border
        if 1 < col_idx < last_col:
            cell.number_format = "dd/mm/yyyy"
    ws.row_dimensions[2].height = 24

    for item in sorted(people.values(), key=lambda value: value["name"].casefold()):
        values = [item["name"]]
        values.extend("X" if item["dates"].get(date_value.isoformat(), 0) else "" for date_value in calendar_dates)
        values.append(item["total"])
        ws.append(values)

    for row in ws.iter_rows(min_row=3, max_row=ws.max_row, max_col=last_col):
        for col_idx, cell in enumerate(row, start=1):
            cell.border = border
            cell.alignment = Alignment(horizontal="center" if col_idx != 1 else "left", vertical="center")
            if col_idx == last_col:
                cell.font = Font(bold=True)
                cell.fill = PatternFill("solid", fgColor="EAF4EF")
    ws.column_dimensions["A"].width = 42
    for col_idx in range(2, last_col):
        ws.column_dimensions[get_column_letter(col_idx)].width = 13
    ws.column_dimensions[last_letter].width = 18
    ws.freeze_panes = "B3"
    ws.auto_filter.ref = f"A2:{last_letter}{ws.max_row}"
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 90

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    suffix = f"_{fecha_desde}_a_{fecha_hasta}" if fecha_desde and fecha_hasta else "_historial_completo"
    return send_file(output, as_attachment=True, download_name=f"excel_calendario_talma{suffix}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/talma/cupones")
def talma_cupones():
    """Genera la cuponera TALMA desde los pedidos persistidos del portal."""
    if not _valid_talma_session(request.cookies.get("talma_session")):
        return _talma_login()

    orders_app.init_db()
    fecha_desde = request.args.get("desde", "").strip()
    fecha_hasta = request.args.get("hasta", "").strip()
    dni_filter = request.args.get("dni", "").strip()[:20]
    # Si se consulta por DNI, el área no se puede combinar con ese filtro.
    area_filter = talma_display_area(request.args.get("area", ""))[:40] if not dni_filter else ""
    def _valid_iso(value):
        try:
            datetime.strptime(value, "%Y-%m-%d")
            return True
        except ValueError:
            return False

    if fecha_desde and not _valid_iso(fecha_desde):
        fecha_desde = ""
    if fecha_hasta and not _valid_iso(fecha_hasta):
        fecha_hasta = ""
    if fecha_desde and not fecha_hasta:
        fecha_hasta = fecha_desde
    if fecha_hasta and not fecha_desde:
        fecha_desde = fecha_hasta
    if fecha_desde and fecha_hasta and fecha_desde > fecha_hasta:
        fecha_desde, fecha_hasta = fecha_hasta, fecha_desde

    with orders_app.db() as conn:
        sql = """SELECT o.order_date, o.employee_name, o.dni, o.area,
                        o.entry_item, o.main_item, o.notes, o.created_at
                 FROM orders o
                 JOIN companies c ON c.id=o.company_id
                 WHERE c.slug='talma'"""
        args = []
        if dni_filter:
            sql += " AND o.dni=?"
            args.append(dni_filter)
        if area_filter:
            area_sql, area_args = talma_area_sql_filter(area_filter)
            if area_sql:
                sql += " AND " + area_sql
                args.extend(area_args)
        if fecha_desde:
            sql += " AND o.order_date>=?"
            args.append(fecha_desde)
        if fecha_hasta:
            sql += " AND o.order_date<=?"
            args.append(fecha_hasta)
        sql += """ ORDER BY o.order_date,
                   CASE WHEN o.dni='' THEN 1 ELSE 0 END,
                   o.dni, o.employee_name COLLATE NOCASE, o.id"""
        db_rows = conn.execute(sql, args).fetchall()

    rows = [
        {
            "fecha": r["order_date"],
            "nombre": r["employee_name"],
            "area": r["area"],
            "entrada": r["entry_item"],
            "segundo": r["main_item"],
            "observacion": r["notes"],
        }
        for r in db_rows
    ]
    if not rows:
        raise RuntimeError("No hay pedidos TALMA en el período seleccionado para generar los cupones.")

    suffix = ""
    if fecha_desde and fecha_hasta:
        suffix = f"_{fecha_desde}_a_{fecha_hasta}"
    elif dni_filter:
        suffix = f"_dni_{dni_filter}"

    return create_pdf_from_rows("talma", rows, suffix=suffix)



# ---------------------------------------------------------------------------
# Integración con el sistema principal de pedidos
# ---------------------------------------------------------------------------
_INTERNAL_ORDERS_PORT = int(os.environ.get("INTERNAL_ORDERS_PORT", "18081"))
_orders_server = None
_orders_thread = None
_orders_lock = threading.Lock()


def _ensure_orders_server():
    """Inicia el servidor original de pedidos en localhost una sola vez."""
    global _orders_server, _orders_thread
    with _orders_lock:
        if _orders_thread and _orders_thread.is_alive():
            return
        orders_app.init_db()
        _orders_server = ThreadingHTTPServer(("127.0.0.1", _INTERNAL_ORDERS_PORT), orders_app.AppHandler)
        _orders_thread = threading.Thread(target=_orders_server.serve_forever, name="pedidos-interno", daemon=True)
        _orders_thread.start()


@app.before_request
def _protect_scanner_admin():
    path = request.path
    if path.startswith("/admin/policia"):
        if path in ("/admin/policia/login", "/admin/policia/logout"):
            return None
        if (orders_app.valid_session(request.cookies.get("admin_session"))
                or orders_app.valid_police_session(request.cookies.get("police_session"))
                or orders_app.employee_has_permission(request.cookies.get("restaurant_session"), "policia")):
            if path in ("/admin/policia/", "/admin/policia/usuarios", "/admin/policia/usuarios/estado"):
                return None
            return redirect("/admin/policia/")
        return redirect("/admin/policia/login")
    if path.startswith("/admin/talma"):
        if (orders_app.valid_session(request.cookies.get("admin_session"))
                or orders_app.employee_has_permission(request.cookies.get("restaurant_session"), "talma")):
            return None
        return redirect("/admin")
    if path.startswith(("/admin/scanners", "/admin/scanner-imagen", "/admin/scanner-diagnostico")):
        if path.startswith("/admin/scanners"):
            if (orders_app.valid_session(request.cookies.get("admin_session"))
                    or orders_app.employee_has_permission(request.cookies.get("restaurant_session"), "talma")):
                return None
            return redirect("/admin")
        if (orders_app.valid_session(request.cookies.get("admin_session"))
                or orders_app.employee_has_permission(request.cookies.get("restaurant_session"), "talma")
                or orders_app.valid_police_session(request.cookies.get("police_session"))
                or orders_app.employee_has_permission(request.cookies.get("restaurant_session"), "policia")):
            return None
        return redirect("/admin")


def _proxy_to_orders(path=""):
    """Reenvía al sistema de pedidos original cualquier ruta que no sea del scanner."""
    _ensure_orders_server()
    target = "/" + path if path else "/"
    if request.query_string:
        target += "?" + request.query_string.decode("latin-1")

    body = request.get_data(cache=False)
    headers = {}
    skipped = {"connection", "content-length", "transfer-encoding"}
    for key, value in request.headers.items():
        if key.lower() not in skipped:
            headers[key] = value
    # Mantener el host público para que los enlaces privados se generen con el dominio real.
    headers["Host"] = request.host
    headers["X-Forwarded-Proto"] = request.headers.get("X-Forwarded-Proto", request.scheme)

    connection = http.client.HTTPConnection("127.0.0.1", _INTERNAL_ORDERS_PORT, timeout=180)
    try:
        connection.request(request.method, target, body=body if body else None, headers=headers)
        upstream = connection.getresponse()
        data = upstream.read()
        response_headers = []
        for key, value in upstream.getheaders():
            if key.lower() not in {"connection", "transfer-encoding", "content-length", "server", "date"}:
                response_headers.append((key, value))
        return Response(data, status=upstream.status, headers=response_headers)
    finally:
        connection.close()


@app.route("/", defaults={"path": ""}, methods=["GET", "POST", "HEAD"])
@app.route("/<path:path>", methods=["GET", "POST", "HEAD"])
def orders_proxy(path):
    return _proxy_to_orders(path)


# Se inicia también al importar la aplicación (por ejemplo, con Gunicorn).
_ensure_orders_server()


if __name__ == "__main__":
    public_port = int(os.environ.get("PORT", "8080"))
    app.run(host="0.0.0.0", port=public_port, debug=False, threaded=True)
