"""
Revisión FOAC 83 vs Trazabilidad de personal
============================================
Versión reducida de la app de revisión de informes SST: solo compara el reporte
de novedades (FOAC 83) contra la tabla de Trazabilidad de personal del informe.
Usa las mismas reglas de comparación que app.py (se generó a partir de ese archivo).

Ejecutar con:
    streamlit run app_trazabilidad.py
"""

import html
from difflib import SequenceMatcher
import io
import re
import unicodedata
from dataclasses import dataclass, field

import pandas as pd
import pdfplumber
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import streamlit as st

st.set_page_config(page_title="FOAC 83 vs Trazabilidad de personal", page_icon="📋", layout="wide")

# ----------------------------------------------------------------------
# Normalización (regla crítica del proyecto)
# ----------------------------------------------------------------------

def normalize_cedula(value) -> str:
    """Deja la cédula como texto puramente numérico (sin puntos, comas, guiones ni espacios)."""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = re.sub(r"^(\d+)\.0$", r"\1", str(value or "").strip())
    return re.sub(r"[^0-9]", "", s)


def normalize_text(value) -> str:
    """Sin tildes, mayúsculas, espacios dobles colapsados, para comparar."""
    s = str(value or "")
    s = unicodedata.normalize("NFD", s)
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    s = re.sub(r"\s+", " ", s).strip().upper()
    return s


def display_text(value) -> str:
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = unicodedata.normalize("NFC", str(value or ""))  # une tildes sueltas (O + ´ -> Ó)
    return re.sub(r"\s+", " ", s).strip()


@dataclass
class Record:
    cedula: str
    nombre: str
    cargo: str
    tipo: str
    fuente: str = ""  # nombre de archivo de origen, útil para varios PDFs
    empresa: str = ""  # empresa contratista/subcontratista (Excel) o empresa certificante (PDF)
    novedad: str = ""  # NUEVO / ANTIGUO según la sección del FO-AC-83 donde aparece
    cargos: list = field(default_factory=list)  # cargos de la celda, si trae varios en líneas distintas


def normalize_company(value) -> str:
    """Nombre de empresa sin tildes, mayúsculas, y sin sufijos legales típicos
    (SAS, S.A.S, LTDA, EU, etc.) para poder comparar 'FERRERIA' con
    'FERRERIA S.A.S' o 'DEMOLICIONES ATILA' con 'DEMOLICIONES ATILA IMPLOSION SAS'."""
    s = normalize_text(value)
    s = re.sub(r"[.,]", " ", s)
    s = re.sub(
        r"\b(S\s*A\s*S|S\s*A|LTDA|E\s*U|SOCIEDAD\s+ANONIMA|Y\s+CIA|CIA)\b",
        " ",
        s,
    )
    s = re.sub(r"\s+", " ", s).strip()
    return s


def empresas_coinciden(excel_empresa: str, pdf_empresa: str) -> bool:
    """Compara empresas de forma tolerante: si el Excel trae el nombre
    abreviado (p. ej. 'FERRERIA') y el PDF trae la razón social completa
    (p. ej. 'FERRERIA S.A.S'), deben considerarse la misma empresa. Se
    acepta si una está contenida en la otra (tras normalizar), en cualquier
    sentido, siempre que el fragmento no sea trivialmente corto. También se
    prueba uniendo las palabras sin espacios ('FERRE EQUIPOS' vs
    'FERREEQUIPOS JULIO TELLEZ'), porque el Excel a veces separa con espacio
    lo que en el PDF es una sola palabra. No se usan comparaciones más
    laxas (por palabras sueltas compartidas) a propósito: en un cotejo de
    cumplimiento es preferible dejar un caso dudoso marcado para revisión
    manual que dar por buena una empresa distinta."""
    a = normalize_company(excel_empresa)
    b = normalize_company(pdf_empresa)
    if not a or not b:
        return not a and not b
    if len(a) < 3 or len(b) < 3:
        return a == b
    if a in b or b in a:
        return True
    a_glued = a.replace(" ", "")
    b_glued = b.replace(" ", "")
    if a_glued in b_glued or b_glued in a_glued:
        return True
    # Nombre abreviado de una persona natural o empresa: todas las palabras del nombre corto están, completas,
    # en el largo ('CRISTIAN PINILLA' vs 'CRISTIAN MAURICIO PINILLA MARTINEZ'). Se piden al menos dos palabras
    # de 3 letras o más, para no aceptar coincidencias de una sola palabra suelta.
    pa, pb = a.split(), b.split()
    corto, largo = (pa, pb) if len(pa) <= len(pb) else (pb, pa)
    if len(corto) >= 2 and all(len(w) >= 3 for w in corto) and all(w in largo for w in corto):
        return True
    # Tolerancia a un error de digitación (p. ej. Excel 'INGENIERA' vs PDF
    # 'INGENIERIA'): similitud muy alta Y mismos números en ambos nombres
    # (para no confundir 'CONSORCIO VIAS 2025' con 'CONSORCIO VIAS 2026').
    if len(a_glued) >= 10 and len(b_glued) >= 10:
        mismos_numeros = re.findall(r"\d+", a) == re.findall(r"\d+", b)
        if mismos_numeros and SequenceMatcher(None, a_glued, b_glued).ratio() >= 0.94:
            return True
    return False


# ----------------------------------------------------------------------
# Extracción — Excel (FO-AC-83)
# ----------------------------------------------------------------------

REQUIRED_HEADERS = {
    "cedula": ["cedula", "cédula"],
    "nombre": ["nombre del trabajador", "nombre"],
    "cargo": ["cargo"],
    "tipo": ["tipo de contrato", "tipo de vinculacion", "tipo de vinculación"],
    "empresa": ["empresa"],
}


def _find_header_row(ws):
    """Busca la fila que contiene los encabezados CEDULA / NOMBRE / CARGO / TIPO DE CONTRATO
    y devuelve (fila, {campo: columna})."""
    max_row = min(ws.max_row, 300)
    max_col = min(ws.max_column, 60)
    for r in range(1, max_row + 1):
        found = {}
        for c in range(1, max_col + 1):
            val = ws.cell(row=r, column=c).value
            if not val or not isinstance(val, str):
                continue
            norm = normalize_text(val).lower()
            for field_name, keywords in REQUIRED_HEADERS.items():
                if field_name in found:
                    continue
                if any(kw in norm for kw in keywords):
                    found[field_name] = c
        if {"cedula", "nombre", "cargo"}.issubset(found.keys()):
            return r, found
    return None, None


def _find_nearby_header(ws, header_row: int, field_name: str, keywords: list[str]):
    """Busca un encabezado opcional (p. ej. 'EMPRESA') que puede estar en una
    fila fusionada por encima de la fila principal de encabezados (CEDULA/
    NOMBRE/CARGO), como pasa en el formato FO-AC-83 donde 'EMPRESA
    (CONTRATISTA/SUBCONTRATISTA)' ocupa dos filas fusionadas justo arriba."""
    max_col = min(ws.max_column, 60)
    for r in range(max(1, header_row - 3), header_row + 1):
        for c in range(1, max_col + 1):
            val = ws.cell(row=r, column=c).value
            if not val or not isinstance(val, str):
                continue
            norm = normalize_text(val).lower()
            if any(kw in norm for kw in keywords):
                return c
    return None


def extract_excel_records(file_bytes: bytes, combinadas: bool = True) -> list[Record]:
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    for ws in wb.worksheets:
        header_row, cols = _find_header_row(ws)
        if header_row:
            break
    if not header_row:
        raise ValueError(
            "No encontré los encabezados CEDULA / NOMBRE / CARGO en ninguna hoja del Excel."
        )

    if not cols.get("empresa"):
        empresa_col = _find_nearby_header(ws, header_row, "empresa", REQUIRED_HEADERS["empresa"])
        if empresa_col:
            cols["empresa"] = empresa_col

    # Celdas combinadas hacia abajo: una persona con dos cargos / vinculaciones (p. ej. LABORAL y OPS)
    # ocupa dos filas, con el nombre, la cédula y la empresa en una sola celda combinada. Esas filas
    # de abajo heredan el valor de la celda combinada, para que cada cargo quede como un registro.
    heredado: dict[tuple[int, int], object] = {}
    for rango in ws.merged_cells.ranges:
        if combinadas and rango.max_row > rango.min_row and rango.min_row > header_row:
            v0 = ws.cell(row=rango.min_row, column=rango.min_col).value
            for rr in range(rango.min_row + 1, rango.max_row + 1):
                for cc in range(rango.min_col, rango.max_col + 1):
                    heredado[(rr, cc)] = v0

    def celda(r, campo):
        c = cols.get(campo)
        if not c:
            return "", False
        if (r, c) in heredado:
            return heredado[(r, c)], True
        return ws.cell(row=r, column=c).value, False

    records: list[Record] = []
    seccion = ""  # NUEVO / ANTIGUO: el FO-AC-83 separa el personal con filas de sección
    for r in range(header_row + 1, ws.max_row + 1):
        nombre, h_nombre = celda(r, "nombre")
        cedula, h_cedula = celda(r, "cedula")
        cargo, h_cargo = celda(r, "cargo")
        tipo, h_tipo = celda(r, "tipo")
        empresa, _ = celda(r, "empresa")
        if (h_nombre or h_cedula) and (h_cargo or not display_text(cargo)) and (h_tipo or not display_text(tipo)):
            continue  # fila de abajo de una combinación sin cargo ni vinculación propios: no es otro registro

        cargos = [display_text(x) for x in str(cargo or "").splitlines() if display_text(x)]
        nombre = display_text(nombre)
        cedula = display_text(cedula)
        cargo = display_text(cargo)
        tipo = display_text(tipo)
        empresa = display_text(empresa)

        # Filas de sección ("NUEVO" / "ANTIGUO") u otras sin datos de trabajador: se omiten.
        if not nombre and not cedula:
            s = _detectar_seccion(ws, r)
            if s:
                seccion = s
            continue
        records.append(Record(cedula=cedula, nombre=nombre, cargo=cargo, tipo=tipo, empresa=empresa,
                              novedad=seccion, cargos=cargos or ([cargo] if cargo else [])))
    return records


def _detectar_seccion(ws, r: int) -> str:
    """Si la fila es un rótulo de sección del FO-AC-83 devuelve 'NUEVO',
    'ANTIGUO', 'RETIRO' o 'INGRESO-RETIRO'; si no, cadena vacía."""
    for c in range(1, min(ws.max_column, 60) + 1):
        v = normalize_text(ws.cell(row=r, column=c).value)
        if not v or len(v) > 40:
            continue
        if re.fullmatch(r"(?:PERSONAL\s+)?INACTIVOS?", v):
            return "INACTIVO"   # sección INACTIVOS: estas personas no presentan FO-AC-102
        m = re.fullmatch(r"(?:PERSONAL\s+)?(NUEVOS?|ANTIGUOS?)(?:\s+PERSONAL)?", v)
        if m:
            return "NUEVO" if m.group(1).startswith("NUEVO") else "ANTIGUO"
        if re.search(r"\bRETIROS?\b", v):
            return "INGRESO-RETIRO" if "INGRESO" in v else "RETIRO"
    return ""


# ----------------------------------------------------------------------
# Extracción — PDF (FO-AC-102), soporta varios archivos
# ----------------------------------------------------------------------

def _looks_scanned(page) -> bool:
    """True si la página no tiene texto real y está cubierta por una imagen
    (o casi), típico de un PDF escaneado."""
    if (page.extract_text() or "").strip():
        return False
    if not page.chars and (len(page.curves) > 200 or page.images):
        return True  # texto "aplanado" a curvas/imagen: no hay capa de texto
    if not page.images:
        return False
    area_page = page.width * page.height
    area_img = sum((im["x1"] - im["x0"]) * (im["bottom"] - im["top"]) for im in page.images)
    return area_img >= 0.6 * area_page


def _cluster_idx(idx, gap=3):
    out, cur = [], []
    for i in idx:
        if cur and i - cur[-1] > gap:
            out.append(sum(cur) / len(cur)); cur = []
        cur.append(int(i))
    if cur:
        out.append(sum(cur) / len(cur))
    return out


def _ocr_grid_records(im, words, source_name):
    """Reconstruye la tabla CARGO/NOMBRE/CEDULA/TIPO de una página escaneada
    usando las líneas dibujadas de la tabla (no el orden de las líneas de
    texto, que se rompe con celdas de varias líneas). Cada cédula ancla una
    fila; cargo/nombre/tipo salen de las celdas vecinas."""
    import numpy as np
    dark = np.array(im.convert("L")) < 150
    H, W = dark.shape
    hlines = _cluster_idx(np.where(dark.sum(axis=1) >= 0.45 * W)[0])
    ced_re = re.compile(r"\d{1,3}(?:[.,]\d{3}){1,4}|\d{5,12}")
    records = []
    for w in words:
        if not ced_re.fullmatch(w["text"]):
            continue
        cx, cy = w["left"] + w["width"] / 2, w["top"] + w["height"] / 2
        above = [h for h in hlines if h < cy - w["height"] / 2]
        below = [h for h in hlines if h > cy + w["height"] / 2]
        if not above or not below:
            continue
        a, b = max(above), min(below)
        if b - a > 0.5 * H or b - a < 20:
            continue
        band = dark[int(a) + 4:int(b) - 3, :]
        if band.shape[0] < 5:
            continue
        vl = _cluster_idx(np.where(band.mean(axis=0) >= 0.9)[0])
        if len(vl) < 4:
            continue
        k = next((i for i in range(len(vl) - 1) if vl[i] < cx < vl[i + 1]), None)
        if k is None or k < 1:
            continue

        def cell(j):
            if j < 0 or j > len(vl) - 2:
                return ""
            ws = [x for x in words
                  if vl[j] < x["left"] + x["width"] / 2 < vl[j + 1] and a < x["top"] + x["height"] / 2 < b]
            ws.sort(key=lambda x: x["top"])
            lines, cur, cur_top = [], [], None
            for x in ws:
                if cur_top is not None and x["top"] - cur_top > 0.6 * x["height"]:
                    lines.append(cur); cur = []
                if not cur:
                    cur_top = x["top"]
                cur.append(x)
            if cur:
                lines.append(cur)
            return display_text(" ".join(t["text"] for ln in lines for t in sorted(ln, key=lambda y: y["left"])))

        nombre = cell(k - 1)
        cargo, tipo = _asignar_cargo_tipo(cell(k - 2), cell(k + 1))
        if not nombre or PLACEHOLDER_RE.search(nombre):
            continue
        records.append(Record(cedula=w["text"], nombre=nombre, cargo=cargo, tipo=tipo,
                              fuente=f"{source_name} (OCR, revisar)"))
    return records


def _ocr_page_to_records(page, source_name: str) -> tuple[list[Record], str]:
    """Respaldo para páginas sin texto (escaneadas o con el texto convertido
    a curvas): OCR con coordenadas. Primero intenta reconstruir la tabla por
    celdas; si no hay tabla con bordes, cae al método por líneas. Devuelve
    también el texto reconocido para buscar la empresa certificante."""
    try:
        import pytesseract
    except ImportError:
        return [], ""
    try:
        im = page.to_image(resolution=300).original
        try:
            data = pytesseract.image_to_data(im, lang="spa", output_type=pytesseract.Output.DICT)
        except Exception:
            # Sin el paquete de idioma español se usa inglés como respaldo.
            data = pytesseract.image_to_data(im, lang="eng", output_type=pytesseract.Output.DICT)
    except Exception:
        return [], ""

    words, by_line = [], {}
    for i, t in enumerate(data["text"]):
        t = (t or "").strip()
        if not t:
            continue
        w = {"text": t, "left": data["left"][i], "top": data["top"][i],
             "width": data["width"][i], "height": data["height"][i]}
        words.append(w)
        by_line.setdefault((data["block_num"][i], data["par_num"][i], data["line_num"][i]), []).append(w)
    text = "\n".join(" ".join(x["text"] for x in sorted(ws, key=lambda y: y["left"]))
                     for _, ws in sorted(by_line.items()))

    try:
        grid = _ocr_grid_records(im, words, source_name)
    except Exception:
        grid = []
    if grid:
        return grid, text

    records = []
    for line in text.splitlines():
        line = line.strip()
        if not line or REP_LEGAL_NOISE_RE.search(line):
            continue
        m = CEDULA_CELL_RE_LOOSE.search(line)
        if not m:
            continue
        before, tipo = line[:m.start()].strip(), line[m.end():].strip()
        if len(before.split()) < 2 or len(re.sub(r"[^A-Za-z]", "", before)) < 6:
            continue  # p. ej. "C. E. 453027" de la firma
        before, tipo = _asignar_cargo_tipo(before, tipo)
        records.append(Record(cedula=m.group(0), nombre="", cargo=before, tipo=tipo,
                              fuente=f"{source_name} (OCR, revisar)"))
    return records, text


REP_LEGAL_NOISE_RE = re.compile(
    r"identificad|representante legal|revisor fiscal|c\.?\s*c\.?\s*no|"
    r"\bnit\b|\bfirma\s*:|contrato idu|objeto es|obligaciones|articulo|"
    r"certific|constancia",
    re.IGNORECASE,
)
CEDULA_CELL_RE_LOOSE = re.compile(r"\d{1,3}(?:[.,]\d{3}){1,4}|\d{5,12}")
# Algunas certificaciones escriben la cédula seguida de la ciudad de expedición
# (p. ej. "79687907 de Bogotá"), así que se acepta ese sufijo opcional.
CEDULA_SUFFIX = r"(?:\s+de\s+[A-Za-zÁÉÍÓÚÑáéíóúñ.\s]+)?"
# Se tolera un signo de puntuación final pegado a la cédula (p. ej. "1.102.380.729."):
# es un error de digitación común en los certificados y no debe dejar la fila fuera.
# Además, los puntos/comas pueden estar en cualquier lugar (p. ej. "10123852.70",
# "1.0123.85270"): lo que importa es que la celda tenga entre 5 y 12 dígitos y
# nada más que separadores. Se excluyen fechas tipo 2026.08.31 / 31.08.2026.
CEDULA_CELL_RE = re.compile(
    # Fecha real (año de 4 dígitos, mes 1-12, día 1-31): "2026.08.31" o "31.08.2026". Una cédula con los
    # puntos mal puestos como "71.72.545" no es fecha y sí se lee.
    r"^(?!(?:\d{4}[.,](?:0?[1-9]|1[0-2])[.,](?:0?[1-9]|[12]\d|3[01])"
    r"|(?:0?[1-9]|[12]\d|3[01])[.,](?:0?[1-9]|1[0-2])[.,]\d{4})$)"
    r"(?=(?:[.,]{0,2}\d){5,12}[.,;:]?(?:\s+de\s|$))"
    rf"\d(?:[.,]{{0,2}}\d)*[.,;:]?{CEDULA_SUFFIX}$"
)
PLACEHOLDER_RE = re.compile(r"escriba|registre|incluya", re.IGNORECASE)
# Extrae la razón social de la empresa que certifica, de la frase de
# introducción de cada certificado ("...en calidad de Representante Legal
# [y/o Revisor Fiscal] [de] <EMPRESA>, identificado..."). Cubre las
# variantes vistas en los certificados reales: con/sin "de", con/sin
# "y/o Revisor Fiscal".
EMPRESA_CERTIFICANTE_RE = re.compile(
    # "Legal" es opcional: algunos certificados escriben "Representante y/o
    # Revisor Fiscal de EMPRESA..." sin la palabra "Legal" en medio (caso real
    # detectado en el certificado de CONSTRUCTORA GOMEZ Y CIA SAS). Si "Legal"
    # fuera obligatorio, esas páginas no actualizan current_empresa y el
    # certificado hereda por error la empresa del certificado anterior.
    # "i" de "identificada" opcional: hay certificados con el typo "...SAS;dentificada".
    # También certifica a veces solo el Revisor Fiscal ("en calidad de Revisor Fiscal de DOBLE A
    # INGENIERIA SAS, identificada..."): sin esto, la página heredaba la empresa del certificado anterior.
    r"(?:Representante(?:\s+Legal)?(?:\s+y/?o\s+Revisor\s+Fiscal)?|Revisor\s+Fiscal)\s+(?:de\s+)?(.+?)\s*,?\s*i?dentificad",
    re.IGNORECASE,
)


# Los certificados FO-AC-102 no siempre traen las columnas en el mismo orden:
#   formato anterior:  CARGO | NOMBRE | CÉDULA | TIPO DE CONTRATO
#   formato nuevo:     N. | TIPO DE CONTRATO | NOMBRE | CÉDULA | CARGO
# Si se asume siempre el primer orden, en el segundo CARGO y TIPO quedan
# intercambiados. Por eso se decide por el CONTENIDO de las celdas vecinas a la
# cédula: la que parece un tipo de vinculación (Laboral, OPS, ...) es el tipo.
TIPO_VALOR_RE = re.compile(
    r"^(?:laboral|ops|contratista|contrato(?:\s+(?:laboral|ops|de\s+prestacion(?:\s+de\s+servicios)?))?|"
    r"prestacion(?:\s+de\s+servicios)?|prestacion\s+de\s+servicios\s+profesionales|"
    r"termino\s+(?:fijo|indefinido)|indefinido|fijo|obra(?:\s+o)?\s+labor|"
    r"aprendiz(?:aje)?|planta|temporal|independiente)\.?$"
)


def _parece_tipo(valor: str) -> bool:
    return bool(TIPO_VALOR_RE.match(normalize_text(valor).lower()))


def _asignar_cargo_tipo(antes: str, despues: str) -> tuple[str, str]:
    """Recibe la celda que está 2 posiciones antes de la cédula y la que está
    1 después, y devuelve (cargo, tipo) según su contenido. Si no se puede
    decidir, conserva el orden histórico (antes=cargo, después=tipo)."""
    if _parece_tipo(antes) and not _parece_tipo(despues):
        return despues, antes
    return antes, despues



def _fila_es_ruido(nombre: str, cargo: str) -> bool:
    """True si la fila parece texto suelto del certificado y no un trabajador.
    El nombre nunca debe contener frases del párrafo. El cargo sí puede decir
    'REPRESENTANTE LEGAL' o 'REVISOR FISCAL' (hay empresas que se listan a sí
    mismas), así que ahí solo se descarta si es largo (frase, no un cargo)."""
    if REP_LEGAL_NOISE_RE.search(nombre):
        return True
    if REP_LEGAL_NOISE_RE.search(cargo) and len(cargo.split()) > 6:
        return True
    return False


def _extraer_empresa_certificante(text: str) -> str:
    """Devuelve la razón social encontrada en el texto de una página, o ''
    si esta página no trae la frase de introducción (p. ej. es una página
    de continuación de la tabla o solo de firma). El texto de páginas OCR
    trae a veces basura suelta justo antes de "identificada" (comas mal
    leídas, guiones bajos, etc.), así que se recorta cualquier resto de
    puntuación al final del nombre capturado."""
    flat = re.sub(r"\s+", " ", text or "")
    m = EMPRESA_CERTIFICANTE_RE.search(flat)
    if not m:
        return ""
    return re.sub(r"^\(S\)\s*", "", display_text(m.group(1))).rstrip(" ,_.:;-")
# Un nombre real de trabajador siempre trae nombre(s) + apellido(s); un
# fragmento roto de la frase de introducción del certificado (p. ej. "No."
# o "C." de "...con la C. C. No. 79.880.729...") es corto y no tiene esa
# forma. Esto filtra esos falsos positivos que solo aparecen con la
# reconstrucción libre (páginas sin tabla con bordes).
NOMBRE_VALIDO_RE = re.compile(r"^[A-ZÁÉÍÓÚÑÜ]+(\s+[A-ZÁÉÍÓÚÑÜ]+){1,}$")


def _extract_row_cells_robust(page, cell_bboxes, gap_threshold: float = 2.0) -> list[str]:
    """Reconstruye el texto de cada celda de una fila directamente desde los
    caracteres del PDF, en vez de confiar en el texto que arma pdfplumber.
    Esto corrige un caso real: cuando una celda de CARGO es muy larga y su
    texto no se ajustó al exportar el PDF, puede quedar dibujado con una
    línea base a solo ~1-2pt de la fila de NOMBRE; pdfplumber fusiona ambas
    líneas y entrelaza las letras de las dos celdas ("ESPACIO PUBLICO" +
    "RICARDO ROMERO NOVOA" salía como "ESPARCICIOA RPUDBOL RICOOMERO NOVOA").
    Aquí se agrupan los caracteres por su 'top' real (así esas dos líneas
    casi-superpuestas quedan separadas) y luego, dentro de cada línea, se
    separan en trozos por espacios anormalmente grandes (salto de columna,
    no un espacio normal de palabra) para asignar cada trozo a la columna
    cuyo rango en X lo contiene."""
    valid = [b for b in cell_bboxes if b]
    if not valid:
        return ["" for _ in cell_bboxes]
    row_x0 = min(b[0] for b in valid) - 1
    row_x1 = max(b[2] for b in valid) + 1
    row_top = min(b[1] for b in valid) - 0.5
    row_bottom = max(b[3] for b in valid) + 0.5
    chars = [c for c in page.chars
             if row_top <= c['top'] <= row_bottom and row_x0 <= c['x0'] <= row_x1]
    if not chars:
        return ["" for _ in cell_bboxes]

    topgroups: dict[float, list] = {}
    for c in chars:
        key = round(c['top'] * 2) / 2  # agrupa líneas base a menos de ~0.5pt
        topgroups.setdefault(key, []).append(c)

    def col_of(x0):
        # Sin margen: un margen amplio puede colar el inicio de una celda
        # dentro del rango de la celda vecina cuando el texto empieza muy
        # cerca del borde (p. ej. un CARGO que arranca a 0.7pt del borde de
        # la columna "No" quedaba mal asignado a "No", dejando el cargo
        # vacío). Solo si no cae estrictamente en ninguna celda (raro,
        # redondeo de por medio) se usa un margen pequeño de respaldo.
        for i, b in enumerate(cell_bboxes):
            if b and b[0] <= x0 < b[2]:
                return i
        for i, b in enumerate(cell_bboxes):
            if b and abs(x0 - b[0]) < 1.5:
                return i
        return None

    per_col: dict[int, list] = {}
    for top, cs in topgroups.items():
        cs_sorted = sorted(cs, key=lambda c: c['x0'])
        clusters = [[cs_sorted[0]]]
        for prev, c in zip(cs_sorted, cs_sorted[1:]):
            gap = c['x0'] - prev['x1']
            if gap > gap_threshold:
                clusters.append([c])
            else:
                clusters[-1].append(c)
        for cluster in clusters:
            text = "".join(c['text'] for c in cluster).strip()
            if not text:
                continue
            x0 = cluster[0]['x0']
            ci = col_of(x0)
            if ci is None:
                continue
            per_col.setdefault(ci, []).append((top, x0, text))

    results = ["" for _ in cell_bboxes]
    for ci, items in per_col.items():
        # Celda solo con números (la cédula) cuyos trozos están casi a la misma altura: se lee de izquierda
        # a derecha. Caso real: un dígito dibujado ~1pt más abajo que los demás quedaba al final
        # ("1090384115" se leía "1090384151").
        if (len(items) > 1 and all(re.fullmatch(r"[\d.,]+", t[2]) for t in items)
                and max(t[0] for t in items) - min(t[0] for t in items) <= 2.5):
            items.sort(key=lambda t: t[1])
            results[ci] = "".join(t[2] for t in items)
            continue
        items.sort(key=lambda t: (t[0], t[1]))
        results[ci] = " ".join(t[2] for t in items)
    return results


def _compactar_cedula(cell: str) -> str:
    """Si la celda es solo dígitos/puntuación pero con espacios internos
    (p. ej. '1 .102.380.729' o '1 049650068'), devuelve la cédula sin
    espacios. Caso real: en algunos PDF el primer dígito '1' se dibuja con
    un hueco mayor al de un espacio normal y una línea base ~1pt distinta,
    así que el extractor lo separa del resto del número y la celda ya no
    'parece' cédula; la fila pierde su ancla y cargo/nombre/tipo se corren.
    Las celdas con texto (p. ej. '79687907 de Bogotá') no se tocan."""
    if re.fullmatch(r"[\d\s.,;:]+", cell or "") and re.search(r"\s", cell):
        compact = re.sub(r"\s+", "", cell)
        if CEDULA_CELL_RE.match(compact):
            return compact
    return cell


def _extract_rows_freeform(page, gap_threshold: float = 2.0, row_tolerance: float = 4.0) -> list[list[str]]:
    """Respaldo para páginas sin líneas de borde detectables (algunas
    certificaciones traen una tabla de continuación —"página 2 de 2"— sin
    grilla visible). Sin bordes, find_tables() no la detecta y esa página
    se perdía por completo. Aquí se reconstruyen las filas directamente
    desde la posición de cada caracter: se agrupan por línea (altura 'top',
    con una tolerancia para no partir una fila por el redondeo) y, dentro
    de cada línea, se separan las columnas por espacios notablemente más
    anchos que un espacio normal de palabra.
    IMPORTANTE: no se filtra por el atributo 'upright' de pdfplumber — en
    este tipo de PDF algunos caracteres traen una escala casi-1 (p. ej.
    0.997 en vez de 1.0) que pdfplumber marca como 'no vertical' aunque el
    texto se ve perfectamente normal; filtrar por eso descartaba páginas
    enteras de datos."""
    chars = list(page.chars)
    if not chars:
        return []
    chars_sorted = sorted(chars, key=lambda c: c['top'])
    row_groups = []
    cur = [chars_sorted[0]]
    cur_top = chars_sorted[0]['top']
    for c in chars_sorted[1:]:
        if c['top'] - cur_top <= row_tolerance:
            cur.append(c)
        else:
            row_groups.append(cur)
            cur = [c]
        cur_top = c['top']
    row_groups.append(cur)

    out = []
    for cs in row_groups:
        cs2 = sorted(cs, key=lambda c: c['x0'])
        clusters = [[cs2[0]]]
        for prev, c in zip(cs2, cs2[1:]):
            gap = c['x0'] - prev['x1']
            if gap > gap_threshold:
                clusters.append([c])
            else:
                clusters[-1].append(c)
        texts = ["".join(ch['text'] for ch in cl).strip() for cl in clusters]
        texts = [t for t in texts if t]
        if texts:
            out.append(texts)
    return out


def _rej(rejects, source, page_num, cells, reason, only_if_digits=False):
    if rejects is None:
        return
    if only_if_digits and not any(len(re.sub(r"\D", "", c)) >= 5 for c in cells):
        return
    rejects.append({"Archivo": source, "Página": page_num, "Motivo": reason, "Celdas": " | ".join(cells)})


def extract_pdf_records(file_bytes: bytes, source_name: str = "", rejects=None, raw_pages=None) -> tuple[list[Record], list[str]]:
    """Recorre TODAS las tablas del PDF (sin importar si la página repite el
    encabezado CARGO/NOMBRE/CEDULA o no) y usa la cédula como ancla: en cada
    fila busca la celda que tiene forma de cédula y, a partir de su posición,
    toma cargo/nombre/tipo por posición relativa. Esto ignora automáticamente
    encabezados, membretes y tablas ajenas (no tienen ninguna celda con forma
    de cédula), y no se pierde con filas de continuación sin encabezado.
    Devuelve (registros, avisos) — avisos incluye páginas escaneadas."""
    records: list[Record] = []
    warnings: list[str] = []
    # Empresa certificante "vigente": cada certificado repite su frase de
    # introducción (con la razón social) en la primera página, pero las
    # páginas de continuación (solo tabla) o de firma no la repiten. Se
    # mantiene la última empresa detectada y se aplica a esas páginas
    # también, hasta que aparezca una nueva frase de introducción.
    current_empresa = ""
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for page_num, page in enumerate(pdf.pages, start=1):
            if _looks_scanned(page):
                ocr_records, ocr_raw_text = _ocr_page_to_records(page, source_name)
                empresa_pagina = _extraer_empresa_certificante(ocr_raw_text)
                if empresa_pagina:
                    current_empresa = empresa_pagina
                if ocr_records:
                    for r in ocr_records:
                        r.empresa = current_empresa
                    records.extend(ocr_records)
                    warnings.append(
                        f"{source_name} — página {page_num} es una imagen escaneada. "
                        f"Se leyó con OCR (menos confiable): revisa esas filas con cuidado, "
                        f"incluida la empresa certificante."
                    )
                elif not ocr_raw_text.strip():
                    warnings.append(
                        f"{source_name} — página {page_num} es una imagen escaneada y no se pudo leer "
                        f"(instala el soporte OCR opcional, ver README, o transcribe esa página a mano)."
                    )
                continue

            page_text = page.extract_text() or ""
            if raw_pages is not None:
                raw_pages.append((source_name, page_num, page_text))
            empresa_pagina = _extraer_empresa_certificante(page_text)
            if empresa_pagina:
                current_empresa = empresa_pagina

            found_cedulas_this_page = set()
            # Filas leídas por la tabla con bordes pero SIN cargo o SIN tipo (pasa
            # cuando la tabla solo tiene líneas en algunas columnas: pdfplumber
            # detecta NOMBRE/CÉDULA y deja CARGO/TIPO como celdas inexistentes).
            # cédula normalizada -> índice en `records`; el respaldo sin bordes
            # las completa más abajo en vez de saltarlas por "ya encontradas".
            incompletos: dict[str, int] = {}
            for table in page.find_tables():
                for row in table.rows:
                    if not row.cells:
                        continue
                    cells_raw = _extract_row_cells_robust(page, row.cells)
                    cells = [_compactar_cedula(display_text(c).replace("\n", " ")) for c in cells_raw]
                    # Se ignoran las celdas vacías (bordes/separadores que pdfplumber
                    # cuenta como columnas propias) antes de ubicar cargo/nombre/tipo
                    # por posición relativa a la cédula: así el desplazamiento -2/-1
                    # sigue siendo válido aunque la tabla tenga columnas angostas
                    # extra entre CARGO/NOMBRE/CEDULA/TIPO (caso real detectado en
                    # certificados con líneas de borde propias por columna).
                    non_empty = [c for c in cells if c]
                    ced_pos = None
                    for pos, cell in enumerate(non_empty):
                        if CEDULA_CELL_RE.match(cell):
                            ced_pos = pos
                            break
                    if ced_pos is None:
                        _rej(rejects, source_name, page_num, non_empty, "ninguna celda parece cédula", True)
                        continue
                    antes = non_empty[ced_pos - 2] if ced_pos - 2 >= 0 else ""
                    nombre = non_empty[ced_pos - 1] if ced_pos - 1 >= 0 else ""
                    despues = non_empty[ced_pos + 1] if ced_pos + 1 < len(non_empty) else ""
                    cargo, tipo = _asignar_cargo_tipo(antes, despues)
                    # Se guarda solo el número; el sufijo "de <ciudad>" (si lo hay)
                    # no aporta nada al cruce y ensucia la columna de cédula.
                    cedula = re.sub(r"\s+de\s+.+$", "", non_empty[ced_pos], flags=re.IGNORECASE).strip().rstrip(".,;:")
                    if not nombre or PLACEHOLDER_RE.search(nombre) or PLACEHOLDER_RE.search(cargo):
                        _rej(rejects, source_name, page_num, non_empty, "nombre vacío o texto de plantilla")
                        continue
                    if _fila_es_ruido(nombre, cargo):
                        _rej(rejects, source_name, page_num, non_empty, "filtro de ruido (parece texto del párrafo)")
                        continue
                    records.append(Record(cedula=cedula, nombre=nombre, cargo=cargo, tipo=tipo, fuente=source_name, empresa=current_empresa))
                    found_cedulas_this_page.add(normalize_cedula(cedula))
                    if not cargo or not tipo:
                        incompletos[normalize_cedula(cedula)] = len(records) - 1

            # Respaldo: tablas de esta página sin líneas de borde, que
            # find_tables() no detectó y por lo tanto no aportaron nada
            # arriba. Solo agrega cédulas que aún no se hayan encontrado en
            # esta página, para no duplicar filas ya leídas correctamente.
            for cells in _extract_rows_freeform(page):
                non_empty = [_compactar_cedula(c) for c in cells if c]
                ced_pos = None
                for pos, cell in enumerate(non_empty):
                    if CEDULA_CELL_RE.match(cell):
                        ced_pos = pos
                        break
                if ced_pos is None:
                    _rej(rejects, source_name, page_num, non_empty, "(sin bordes) ninguna celda parece cédula", True)
                    continue
                antes = non_empty[ced_pos - 2] if ced_pos - 2 >= 0 else ""
                nombre = non_empty[ced_pos - 1] if ced_pos - 1 >= 0 else ""
                despues = non_empty[ced_pos + 1] if ced_pos + 1 < len(non_empty) else ""
                cargo, tipo = _asignar_cargo_tipo(antes, despues)
                cedula = re.sub(r"\s+de\s+.+$", "", non_empty[ced_pos], flags=re.IGNORECASE).strip().rstrip(".,;:")
                if not nombre or PLACEHOLDER_RE.search(nombre) or PLACEHOLDER_RE.search(cargo):
                    _rej(rejects, source_name, page_num, non_empty, "(sin bordes) nombre vacío o plantilla")
                    continue
                if _fila_es_ruido(nombre, cargo):
                    _rej(rejects, source_name, page_num, non_empty, "(sin bordes) filtro de ruido")
                    continue
                if not NOMBRE_VALIDO_RE.match(normalize_text(nombre)):
                    _rej(rejects, source_name, page_num, non_empty, "(sin bordes) el nombre no tiene forma de nombre")
                    continue
                ced_norm = normalize_cedula(cedula)
                if ced_norm in incompletos:
                    # La tabla con bordes dejó esta fila sin cargo/tipo: se completa
                    # con lo que leyó el respaldo (solo si trae ambos datos).
                    if cargo and tipo:
                        rec = records[incompletos.pop(ced_norm)]
                        rec.cargo, rec.tipo = cargo, tipo
                    continue
                if ced_norm in found_cedulas_this_page:
                    continue
                records.append(Record(cedula=cedula, nombre=nombre, cargo=cargo, tipo=tipo, fuente=source_name, empresa=current_empresa))
                found_cedulas_this_page.add(normalize_cedula(cedula))
    return records, warnings


# ----------------------------------------------------------------------
# Motor de cruce (outer join por cédula normalizada)
# ----------------------------------------------------------------------

# Alertas visuales para los tres campos críticos que pidió el usuario:
# cédula, tipo de vinculación y empleador. Cada uno tiene su propio color
# (emoji) para que cualquiera, sin leer el detalle técnico, distinga de un
# vistazo qué tipo de discrepancia es.
ALERT_STYLES = {
    "cedula": ("🔴", "CÉDULA NO COINCIDE"),
    "tipo": ("🟠", "TIPO DE VINCULACIÓN NO COINCIDE"),
    "empresa": ("🟣", "EMPLEADOR NO COINCIDE"),
    "nombre": ("🔵", "NOMBRE NO COINCIDE"),
    "cargo": ("🟡", "CARGO NO COINCIDE"),
    "inactivo": ("🟤", "INACTIVO EN FOAC 83 PERO CERTIFICADO EN EL PDF"),
}
ALERT_FALTA = ("⚫", "REGISTRO FALTANTE")
ALERT_OK = "✅ SIN OBSERVACIONES"


def format_alerta(estado: str, campos: list[str]) -> str:
    if estado == "OK":
        return ALERT_OK
    if estado in ("Falta en PDF", "Falta en Excel"):
        emoji, label = ALERT_FALTA
        return f"{emoji} {label} ({estado.upper()})"
    badges = [f"{ALERT_STYLES[c][0]} {ALERT_STYLES[c][1]}" for c in ("inactivo", "cedula", "nombre", "cargo", "tipo", "empresa") if c in campos]
    return "\n".join(badges) if badges else "🔵 OTRA DIFERENCIA (ver detalle)"


def _texto_igual(a: str, b: str, ocr: bool = False) -> bool:
    na, nb = normalize_text(a), normalize_text(b)
    if na == nb:
        return True
    if not ocr:
        return False
    # Texto leído por OCR: puede venir cortado o con letras mal leídas
    # ("MOLANO" -> "NO"). Se acepta si ~60% de las palabras del Excel aparecen
    # (igual o casi igual) en lo leído; la fila queda marcada "OCR, revisar".
    ta, tb = na.split(), nb.split()
    if not ta or not tb:
        return False
    hits = sum(1 for x in ta if any(x == y or SequenceMatcher(None, x, y).ratio() >= 0.8 or (len(y) >= 2 and y in x) for y in tb))
    return hits / len(ta) >= 0.6


def _name_key(s: str) -> str:
    return " ".join(sorted(normalize_text(s).split()))


# ----------------------------------------------------------------------
# Cruce aproximado (cédula con dígitos mal escritos + nombre con typos)
# ----------------------------------------------------------------------

_NAME_STOP = {"DE", "DEL", "LA", "LAS", "LOS", "Y", "E"}


def _fold_token(t: str) -> str:
    """Clave fonética simple para nombres colombianos: Y/J/I, B/V, S/Z,
    K/C, H muda y letras dobles se consideran iguales (YENNY = JENNY)."""
    t = re.sub(r"[^A-Z]", "", normalize_text(t))
    t = t.replace("H", "").replace("V", "B").replace("Z", "S").replace("K", "C")
    t = t.replace("J", "I").replace("Y", "I")
    return re.sub(r"(.)\1+", r"\1", t)


def _name_hits(a: str, b: str) -> int:
    """Cuántas palabras (nombres/apellidos) del Excel aparecen, iguales o casi
    iguales, en el nombre del PDF."""
    ta = [_fold_token(t) for t in normalize_text(a).split() if len(t) >= 3 and t not in _NAME_STOP]
    tb = [_fold_token(t) for t in normalize_text(b).split() if len(t) >= 3 and t not in _NAME_STOP]
    hits = 0
    for x in ta:
        if not x:
            continue
        if any(x == y or (len(x) >= 4 and len(y) >= 4 and SequenceMatcher(None, x, y).ratio() >= 0.85) for y in tb):
            hits += 1
    return hits


def _cedula_digit_score(a: str, b: str) -> int:
    """Número de dígitos que coinciden entre dos cédulas ya normalizadas,
    tolerando un dígito cambiado (misma posición), uno de más/de menos en
    cualquier lugar (prefijo + sufijo común) o corrimiento por el final."""
    if len(a) < 5 or len(b) < 5 or abs(len(a) - len(b)) > 2:
        return 0
    left = sum(x == y for x, y in zip(a, b))
    right = sum(x == y for x, y in zip(reversed(a), reversed(b)))
    pre = 0
    while pre < min(len(a), len(b)) and a[pre] == b[pre]:
        pre += 1
    ra, rb = a[pre:], b[pre:]
    suf = 0
    while suf < min(len(ra), len(rb)) and ra[-1 - suf] == rb[-1 - suf]:
        suf += 1
    return max(left, right, pre + suf)


MIN_DIGITOS_APROX = 5  # dígitos de la cédula que deben coincidir en un cruce aproximado


def descartar_duplicados_pdf(excel_records: list[Record], pdf_records: list[Record]) -> tuple[list[Record], list[str]]:
    """Quita del PDF las filas IDÉNTICAS repetidas (misma cédula, nombre, cargo,
    tipo, empresa y archivo) que sobran respecto al Excel.
    Caso real: un certificado trae las últimas filas de la tabla duplicadas en
    la capa de texto (a veces tapadas por un recuadro blanco, así que a simple
    vista se ven una sola vez). El Excel tiene a la persona una vez, pero el
    PDF la entrega dos veces y la segunda salía como un falso 'Falta en Excel'.
    Solo se descarta lo que excede lo que tiene el Excel para esa cédula: si el
    Excel también repite a la persona (p. ej. dos cargos), no se toca nada.
    Devuelve (registros_depurados, avisos)."""
    excel_por_ced: dict[str, int] = {}
    for e in excel_records:
        k = normalize_cedula(e.cedula)
        excel_por_ced[k] = excel_por_ced.get(k, 0) + 1

    def firma(r: Record):
        return (normalize_cedula(r.cedula), normalize_text(r.nombre), normalize_text(r.cargo),
                normalize_text(r.tipo), normalize_text(r.empresa), r.fuente)

    por_ced: dict[str, list[Record]] = {}
    for r in pdf_records:
        por_ced.setdefault(normalize_cedula(r.cedula), []).append(r)

    descartar: set[int] = set()
    avisos: list[str] = []
    for ced, filas in por_ced.items():
        sobrantes = len(filas) - excel_por_ced.get(ced, 0)
        if sobrantes <= 0:
            continue
        vistas: dict[tuple, int] = {}
        for r in filas:
            f = firma(r)
            if f in vistas and sobrantes > 0:
                descartar.add(id(r))
                sobrantes -= 1
                vistas[f] += 1
            else:
                vistas.setdefault(f, 1)
        for f, n in vistas.items():
            if n > 1:
                ej = next(r for r in filas if firma(r) == f)
                avisos.append(
                    f"{ej.fuente or 'PDF'} — {ej.nombre} ({ej.cedula}) aparece {n} veces con datos idénticos "
                    f"en el PDF (el Excel lo tiene {excel_por_ced.get(ced, 0)} vez/veces). Se contó una sola: "
                    f"la copia suele ser una fila duplicada u oculta bajo el contenido del certificado."
                )
    return [r for r in pdf_records if id(r) not in descartar], avisos


def compare_records(excel_records: list[Record], pdf_records: list[Record]) -> pd.DataFrame:
    pdf_by_cedula: dict[str, list[int]] = {}
    for i, r in enumerate(pdf_records):
        pdf_by_cedula.setdefault(normalize_cedula(r.cedula), []).append(i)

    used_pdf = set()
    rows = []

    def build_detail(e: Record | None, p: Record | None, nota: str = "",
                     cargos_varios: bool = False) -> tuple[str, str, list[str]]:
        if e is None:
            return "Falta en Excel", f"Trabajador certificado en el PDF pero no aparece en el reporte de novedades (Excel).", []
        if p is None:
            return "Falta en PDF", "Trabajador no se encuentra en las certificaciones del PDF.", []
        diffs = []
        campos = []
        if not _texto_igual(e.nombre, p.nombre, "OCR" in p.fuente):
            diffs.append(f"El nombre no coincide (Excel: {e.nombre or '—'} | PDF: {p.nombre or '—'})")
            campos.append("nombre")
        if normalize_cedula(e.cedula) != normalize_cedula(p.cedula):
            diffs.append(f"La cédula no coincide (Excel: {e.cedula or '—'} | PDF: {p.cedula or '—'})")
            campos.append("cedula")
        if not cargos_varios and not _texto_igual(e.cargo, p.cargo, "OCR" in p.fuente):
            diffs.append(f"El cargo no coincide (Excel: {e.cargo or '—'} | PDF: {p.cargo or '—'})")
            campos.append("cargo")
        if not _texto_igual(e.tipo, p.tipo, "OCR" in p.fuente):
            diffs.append(f"El tipo de vinculación no coincide (Excel: {e.tipo or '—'} | PDF: {p.tipo or '—'})")
            campos.append("tipo")
        if e.empresa and p.empresa and not empresas_coinciden(e.empresa, p.empresa):
            diffs.append(f"Lo certifica otra empresa (Excel: {e.empresa or '—'} | PDF certificado por: {p.empresa or '—'})")
            campos.append("empresa")
        if diffs:
            if nota:
                diffs.append(nota)
            return "Datos No Coinciden", " | ".join(diffs), campos
        return "OK", "", []

    # Emparejamiento por pasadas (de lo más seguro a lo más flexible), para que
    # un cruce aproximado nunca le quite su fila de PDF a un cruce exacto.
    assign: dict[int, int] = {}
    fuzzy_info: dict[int, tuple[int, int]] = {}
    used_pdf = set()
    ecs = [normalize_cedula(e.cedula) for e in excel_records]

    def _misma_empresa(e: Record, p: Record) -> bool:
        return bool(e.empresa and p.empresa and empresas_coinciden(e.empresa, p.empresa))

    # 1a) Cédula exacta Y misma empresa: cuando la misma cédula aparece con dos
    #     empresas (p. ej. una persona que pasó de un contratista a otro), cada
    #     fila del Excel se queda con la fila del PDF de SU empresa y no con la
    #     primera que encuentre.
    for ei, ec in enumerate(ecs):
        if ec and ec in pdf_by_cedula:
            for i in pdf_by_cedula[ec]:
                if i not in used_pdf and _misma_empresa(excel_records[ei], pdf_records[i]):
                    assign[ei] = i
                    used_pdf.add(i)
                    break
    # 1b) Cédula exacta (cualquier empresa)
    for ei, ec in enumerate(ecs):
        if ei not in assign and ec and ec in pdf_by_cedula:
            for i in pdf_by_cedula[ec]:
                if i not in used_pdf:
                    assign[ei] = i
                    used_pdf.add(i)
                    break
    # 2) Nombre exacto (mismas palabras en cualquier orden); si hay varias filas
    #    del PDF con ese nombre, se prefiere la de la misma empresa.
    for ei, e in enumerate(excel_records):
        if ei in assign or not e.nombre:
            continue
        cand = [i for i, p in enumerate(pdf_records)
                if i not in used_pdf and p.nombre and _name_key(p.nombre) == _name_key(e.nombre)]
        if not cand:
            continue
        elegido = next((i for i in cand if _misma_empresa(e, pdf_records[i])), cand[0])
        assign[ei] = elegido
        used_pdf.add(elegido)
    # 3) Persona repetida en el Excel: ya cruzó con esa fila del PDF
    for ei, ec in enumerate(ecs):
        if ei not in assign and ec and ec in pdf_by_cedula:
            assign[ei] = pdf_by_cedula[ec][0]
    # 4) Aproximado: >= MIN_DIGITOS_APROX dígitos de la cédula en común
    #    Y al menos un nombre o apellido igual/parecido (YENNY = JENNY).
    candidatos = []
    for ei, e in enumerate(excel_records):
        if ei in assign or not ecs[ei]:
            continue
        for i, p in enumerate(pdf_records):
            if i in used_pdf:
                continue
            ds = _cedula_digit_score(ecs[ei], normalize_cedula(p.cedula))
            if ds < MIN_DIGITOS_APROX:
                continue
            hits = _name_hits(e.nombre, p.nombre)
            if hits >= 1:
                candidatos.append((ds, hits, ei, i))
    for ds, hits, ei, i in sorted(candidatos, key=lambda t: (-t[0], -t[1], t[2], t[3])):
        if ei in assign or i in used_pdf:
            continue
        assign[ei] = i
        used_pdf.add(i)
        fuzzy_info[ei] = (ds, hits)

    for ei, e in enumerate(excel_records):
        idx = assign.get(ei)
        p = pdf_records[idx] if idx is not None else None
        if p is None and (getattr(e, "inactivo", False) or getattr(e, "novedad", "") == "INACTIVO"):
            continue  # personal INACTIVO del FO-AC-83: no presenta FO-AC-102, no es un faltante
        nota = ""
        if ei in fuzzy_info:
            ds, hits = fuzzy_info[ei]
            nota = (f"Cruce aproximado: coinciden {ds} dígitos de la cédula y {hits} "
                    f"nombre(s)/apellido(s); verificar que sea la misma persona")
        # Persona con varios cargos en el Excel (celdas combinadas) que el PDF certifica en UNA sola fila con
        # todos los cargos juntos ("GESTOR DE AVALUOS (FAC) GESTOR TÉCNICO (FAC)"): cada cargo del Excel
        # está en la celda del PDF, así que el cargo sí coincide.
        cargos_varios = False
        if p is not None and ecs[ei]:
            hermanos = [x for x, c in zip(excel_records, ecs) if c == ecs[ei]]
            pc = normalize_text(p.cargo)
            cargos_varios = (len(hermanos) > 1 and all(normalize_text(x.cargo) and normalize_text(x.cargo) in pc
                                                       for x in hermanos))
        estado, detalle, campos = build_detail(e, p, nota, cargos_varios)
        if p is not None and (getattr(e, "inactivo", False) or getattr(e, "novedad", "") == "INACTIVO"):
            # Persona en la sección INACTIVOS del FO-AC-83 que sí aparece certificada en el FO-AC-102: alerta.
            estado = "Datos No Coinciden"
            campos = ["inactivo"] + campos
            detalle = "La persona está como INACTIVA en el FO-AC-83, pero aparece certificada en el FO-AC-102. Verificar: si trabajó en el periodo debe reportarse como activa; si no, sobra en el PDF." + (" | " + detalle if detalle else "")
        if estado == "OK":
            continue
        rows.append({
            "Cedula": normalize_cedula(e.cedula) or (normalize_cedula(p.cedula) if p else ""),
            "Nombre": e.nombre or (p.nombre if p else ""),
            "Nombre Excel": e.nombre, "Nombre PDF": p.nombre if p else "",
            "Campos": ",".join(campos),
            "Estado": estado,
            "Alerta": format_alerta(estado, campos),
            "Detalle de Diferencia": detalle,
            "Cargo Excel": e.cargo, "Cargo PDF": p.cargo if p else "",
            "Tipo Excel": e.tipo, "Tipo PDF": p.tipo if p else "",
            "Cedula Excel": e.cedula, "Cedula PDF": p.cedula if p else "",
            "Empresa Excel": e.empresa, "Empresa PDF": p.empresa if p else "",
            "Fuente PDF": p.fuente if p else "",
        })

    excel_por_cedula: dict[str, list[Record]] = {}
    for e, ec in zip(excel_records, ecs):
        if ec:
            excel_por_cedula.setdefault(ec, []).append(e)
    for i, p in enumerate(pdf_records):
        if i in used_pdf:
            continue
        estado, detalle, campos = build_detail(None, p)
        mismas = excel_por_cedula.get(normalize_cedula(p.cedula), [])
        if mismas:
            # La persona sí está en el Excel, pero el PDF la certifica además con otro cargo / vinculación.
            reportado = "; ".join(f"{e.cargo or '—'} ({e.tipo or '—'})" for e in mismas)
            detalle = (f"La persona SÍ está en el reporte de novedades (Excel) como {reportado}, pero el PDF la "
                       f"certifica además como {p.cargo or '—'} ({p.tipo or '—'}), y ese cargo no está en el Excel. "
                       "Si también trabajó en ese cargo, falta reportarlo en el FO-AC-83; si no, sobra en el PDF.")
        rows.append({
            "Cedula": normalize_cedula(p.cedula),
            "Nombre": p.nombre,
            "Nombre Excel": "", "Nombre PDF": p.nombre,
            "Campos": "",
            "Estado": estado,
            "Alerta": format_alerta(estado, campos),
            "Detalle de Diferencia": detalle,
            "Cargo Excel": "", "Cargo PDF": p.cargo,
            "Tipo Excel": "", "Tipo PDF": p.tipo,
            "Cedula Excel": "", "Cedula PDF": p.cedula,
            "Empresa Excel": "", "Empresa PDF": p.empresa,
            "Fuente PDF": p.fuente,
        })

    df = pd.DataFrame(rows, columns=[
        "Cedula", "Nombre", "Estado", "Alerta", "Detalle de Diferencia",
        "Cargo Excel", "Cargo PDF", "Tipo Excel", "Tipo PDF",
        "Cedula Excel", "Cedula PDF", "Empresa Excel", "Empresa PDF", "Fuente PDF",
        "Nombre Excel", "Nombre PDF", "Campos",
    ])
    return df


# ----------------------------------------------------------------------
# Trazabilidad de personal (aplicativo de informes) vs. FO-AC-83
# ----------------------------------------------------------------------
# La pestaña "Trazabilidad de personal" de los informes NO trae cédula: el
# campo "Colaborador" mezcla el nombre con el número de contrato
# ("RAUL ALBERTO MOLINA JIMENEZ IDU-1595-2025"). Por eso este cruce es por
# NOMBRE, de lo más seguro (mismas palabras) a lo más flexible (nombre
# incompleto o con errores de digitación), y cada cruce flexible queda
# marcado para que se revise.

@dataclass
class TrazRecord:
    nombre: str              # nombre ya sin el sufijo del contrato
    colaborador: str = ""    # texto original de la columna Colaborador
    cargo: str = ""
    novedad: str = ""        # columna Estado: NUEVO / ANTIGUO
    dias: str = ""
    dedicacion_aiu: str = ""
    dedicacion_cumplida: str = ""
    observaciones: str = ""
    contrato: str = ""
    informe: str = ""
    fila: int = 0            # fila en la tabla pegada/subida (para ubicarla)


# El orden importa: cada encabezado se asigna al primer campo que lo reconozca.
TRAZ_HEADERS = [
    ("colaborador", ["colaborador"]),
    ("cumplida", ["cumplida"]),
    ("aiu", ["aiu", "oferta"]),
    ("dias", ["dias trabajados", "dias"]),
    ("cargo", ["cargo"]),
    ("novedad", ["estado"]),
    ("observaciones", ["observacion"]),
    ("contrato", ["contrato"]),
    ("informe", ["informe"]),
]

_RE_SUFIJO_CONTRATO = re.compile(
    r"\s*[-–—]?\s*\b(?:IDU|CTO|CONTRATO|CONT)\b\.?\s*(?:N[O°º]\.?\s*)?[-–—]?\s*\d+\s*(?:[-–—/]\s*\d{2,4})?\s*$",
    re.IGNORECASE,
)


def limpiar_colaborador(valor) -> str:
    """'RAUL ALBERTO MOLINA JIMENEZ IDU-1595-2025' -> 'RAUL ALBERTO MOLINA JIMENEZ'."""
    s = display_text(valor)
    s = _RE_SUFIJO_CONTRATO.sub("", s)
    return s.strip(" -–—")


_RE_TUPLA_ZIPA = re.compile(r"^\(\s*(.*?)\s*,?\s*\)$", re.DOTALL)
_RE_ITEM_TUPLA = re.compile(r"""[uUbBrR]?(['"])(.*?)\1""", re.DOTALL)


def desenvolver_tupla(valor) -> str:
    """El ZIPA a veces exporta una celda como tupla de Python:
    "(u'ANTIGUO',)" -> "ANTIGUO", "('NUEVO',)" -> "NUEVO",
    "(u'A', u'B')" -> "A / B". Cualquier otro texto se deja igual."""
    s = display_text(valor)
    m = _RE_TUPLA_ZIPA.match(s)
    if not m:
        return s
    items = [x[1].strip() for x in _RE_ITEM_TUPLA.findall(m.group(1))]
    items = [x for x in items if x]
    return " / ".join(items) if items else s


def _filas_desde_texto(texto: str) -> list[list[str]]:
    """Tabla pegada desde el navegador o desde Excel: celdas separadas por
    tabulador. Se usa el módulo csv para respetar celdas entre comillas que
    traen saltos de línea (así las copia Excel)."""
    import csv
    texto = texto.replace("\r\n", "\n").replace("\r", "\n")
    if "\t" not in texto:
        # Sin tabuladores (p. ej. copiado como texto plano): se separa por 2+ espacios.
        return [re.split(r"\s{2,}", ln.strip()) for ln in texto.split("\n")]
    return [list(row) for row in csv.reader(io.StringIO(texto), delimiter="\t")]


def _filas_desde_archivo(nombre: str, data: bytes) -> list[list[str]]:
    if nombre.lower().endswith(".csv"):
        texto = None
        for enc in ("utf-8-sig", "latin-1"):
            try:
                texto = data.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        import csv
        dialect_delim = ";" if texto.count(";") > texto.count(",") else ","
        if texto.count("\t") > texto.count(dialect_delim):
            dialect_delim = "\t"
        return [list(r) for r in csv.reader(io.StringIO(texto), delimiter=dialect_delim)]
    wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
    filas: list[list[str]] = []
    for ws in wb.worksheets:
        hoja = [["" if v is None else v for v in row] for row in ws.iter_rows(values_only=True)]
        # Se usa la primera hoja que tenga el encabezado "Colaborador".
        if _ubicar_encabezado_traz(hoja)[0] is not None:
            return hoja
        filas = filas or hoja
    return filas


def _ubicar_encabezado_traz(filas: list[list]) -> tuple[int | None, dict]:
    for i, fila in enumerate(filas[:300]):
        cols: dict[str, int] = {}
        for j, celda in enumerate(fila):
            norm = normalize_text(celda).lower()
            if not norm:
                continue
            for campo, claves in TRAZ_HEADERS:
                if campo not in cols and any(k in norm for k in claves):
                    cols[campo] = j
                    break
        if "colaborador" in cols:
            return i, cols
    return None, {}


def extract_trazabilidad_records(filas: list[list]) -> tuple[list[TrazRecord], list[str]]:
    """Convierte la tabla de Trazabilidad de personal en registros.
    Devuelve (registros, avisos)."""
    hi, cols = _ubicar_encabezado_traz(filas)
    if hi is None:
        raise ValueError(
            "No encontré la columna 'Colaborador'. Copia la tabla incluyendo la fila de "
            "encabezados (Informe, Contrato, Colaborador, Cargo, Estado...)."
        )

    def celda(fila, campo):
        j = cols.get(campo)
        # desenvolver_tupla: corrige celdas que el ZIPA exporta como "(u'ANTIGUO',)".
        return desenvolver_tupla(fila[j]) if j is not None and j < len(fila) else ""

    recs: list[TrazRecord] = []
    for i, fila in enumerate(filas[hi + 1:], start=hi + 2):
        colab = celda(fila, "colaborador")
        if not colab or normalize_text(colab) == "COLABORADOR":
            continue
        nombre = limpiar_colaborador(colab)
        if not re.search(r"[A-Za-zÁÉÍÓÚÑáéíóúñ]{2,}", nombre):
            continue
        recs.append(TrazRecord(
            nombre=nombre, colaborador=colab, cargo=celda(fila, "cargo"),
            novedad=celda(fila, "novedad").upper(), dias=celda(fila, "dias"),
            dedicacion_aiu=celda(fila, "aiu"), dedicacion_cumplida=celda(fila, "cumplida"),
            observaciones=celda(fila, "observaciones"), contrato=celda(fila, "contrato"),
            informe=celda(fila, "informe"), fila=i,
        ))

    avisos: list[str] = []
    faltan = [lbl for campo, lbl in (("cargo", "Cargo"), ("novedad", "Estado (NUEVO/ANTIGUO)"))
              if campo not in cols]
    if faltan:
        avisos.append(
            "La tabla de trazabilidad no trae la(s) columna(s) " + ", ".join(faltan) +
            ": solo se revisará que las personas estén en ambos lados. Copia la tabla completa "
            "para comparar también esos datos."
        )
    # Una persona puede aparecer varias veces si ocupa varios cargos (caso real: FOAC 83 de septiembre
    # 2026, una persona con tres cargos). Solo es un posible duplicado si se repite con el MISMO cargo.
    vistos: dict[tuple[str, str], list[TrazRecord]] = {}
    for r in recs:
        cargo_key = re.sub(r"[^A-Z0-9]+", " ", normalize_text(r.cargo)).strip()
        vistos.setdefault((_name_key(r.nombre), cargo_key), []).append(r)
    for grupo in vistos.values():
        if len(grupo) > 1:
            avisos.append(
                f"{grupo[0].nombre} aparece {len(grupo)} veces en la trazabilidad con el mismo cargo "
                f"(filas {', '.join(str(g.fila) for g in grupo)}). Verifica si es un registro duplicado."
            )
    return recs, avisos


def _tokens_nombre(s: str) -> list[str]:
    return [_fold_token(t) for t in normalize_text(s).split() if t not in _NAME_STOP and _fold_token(t)]


def _nombre_contenido(a: str, b: str) -> bool:
    """True si todas las palabras del nombre más corto están en el más largo
    (p. ej. trazabilidad 'EDWIN ALEXANDER SUAREZ' vs. FO-AC-83
    'EDWIN ALEXANDER SUAREZ PEREZ'). Exige al menos 2 palabras en el corto."""
    ta, tb = _tokens_nombre(a), _tokens_nombre(b)
    corto, largo = (ta, tb) if len(ta) <= len(tb) else (tb, ta)
    if len(corto) < 2:
        return False
    restantes = list(largo)
    for t in corto:
        if t in restantes:
            restantes.remove(t)
        else:
            return False
    return True


_CARGO_STOP = {"DE", "DEL", "LA", "EL", "LOS", "LAS", "EN", "PARA", "Y", "E", "A", "AL", "CON"}
_CARGO_ABREV = {
    "AUX": "AUXILIAR", "ING": "INGENIERO", "PROF": "PROFESIONAL", "ESP": "ESPECIALISTA",
    "INSP": "INSPECTOR", "TEC": "TECNICO", "COORD": "COORDINADOR", "DIR": "DIRECTOR",
    "RES": "RESIDENTE", "ADMIN": "ADMINISTRATIVO", "ADM": "ADMINISTRATIVO", "SUP": "SUPERVISOR",
}


def _palabras_cargo(s: str) -> set[str]:
    """Palabras que definen el cargo: sin tildes, signos, conectores (de, y, para...) ni repetidas,
    y con las abreviaturas comunes completas (AUX = AUXILIAR)."""
    palabras = re.sub(r"[^A-Z0-9]+", " ", normalize_text(s)).split()
    return {_CARGO_ABREV.get(p, p) for p in palabras if p not in _CARGO_STOP}


def _palabra_cargo_igual(p: str, q: str) -> bool:
    if p == q:
        return True
    # Tolera un error de digitación o terminación distinta en palabras largas
    # (TARFICO = TRAFICO, GEOTECNICA = GEOTECNIA), pero no en palabras cortas (SIG, CAD, SST).
    return min(len(p), len(q)) >= 5 and SequenceMatcher(None, p, q).ratio() >= 0.85


def _cargo_igual(a: str, b: str) -> bool:
    """Cargo igual si tiene las mismas palabras, sin importar tildes, mayúsculas, signos, conectores,
    palabras repetidas o abreviaturas: 'CADENERO DIURNO Y NOCTURNO' = 'CADENERO DIURNO-NOCTURNO',
    'AUX TRAFICO' = 'AUXILIAR DE TRAFICO', 'SIG-CAD' = 'SIG - CAD'."""
    pa, pb = _palabras_cargo(a), _palabras_cargo(b)
    if not pa or not pb:
        return pa == pb
    return (all(any(_palabra_cargo_igual(p, q) for q in pb) for p in pa)
            and all(any(_palabra_cargo_igual(q, p) for p in pa) for q in pb))


def _cargo_parecido(a: str, b: str) -> float:
    """0..1: qué tan parecidos son dos cargos. Sirve para emparejar bien a una persona con varios cargos
    (cada fila del FOAC 83 con la fila de la trazabilidad de su mismo cargo)."""
    if _cargo_igual(a, b):
        return 1.0
    na = re.sub(r"[^A-Z0-9]+", " ", normalize_text(a)).strip()
    nb = re.sub(r"[^A-Z0-9]+", " ", normalize_text(b)).strip()
    if not na or not nb:
        return 0.0
    return SequenceMatcher(None, na, nb).ratio() * 0.99


TRAZ_ALERTS = {
    "nombre": ("🔵", "NOMBRE NO COINCIDE"),
    "cargo": ("🟡", "CARGO NO COINCIDE"),
    "novedad": ("🟤", "NUEVO/ANTIGUO NO COINCIDE"),
}
FALTA_TRAZ = "Falta en Trazabilidad"
FALTA_83 = "Falta en FOAC 83"


def compare_trazabilidad(excel_records: list[Record], traz_records: list[TrazRecord]) -> pd.DataFrame:
    """Cruza FO-AC-83 contra la trazabilidad por nombre y devuelve solo las observaciones."""
    assign: dict[int, int] = {}       # índice Excel -> índice trazabilidad
    tipo_cruce: dict[int, str] = {}   # "exacto" | "contenido" | "aproximado"
    usados: set[int] = set()

    # 1) Mismas palabras en cualquier orden. Una persona con varios cargos aparece en varias filas en los
    #    dos archivos: entre sus filas se empareja primero la de cargo más parecido.
    cand = []
    for ei, e in enumerate(excel_records):
        if not e.nombre:
            continue
        k = _name_key(e.nombre)
        for ti, t in enumerate(traz_records):
            if _name_key(t.nombre) == k:
                cand.append((_cargo_parecido(e.cargo, t.cargo), -ei, -ti, ei, ti))
    for _, _, _, ei, ti in sorted(cand, reverse=True):
        if ei in assign or ti in usados:
            continue
        assign[ei], tipo_cruce[ei] = ti, "exacto"
        usados.add(ti)

    # 2) Nombre incompleto en un lado (le falta un apellido, por ejemplo).
    #    Si hay varios candidatos, se toma el más parecido.
    cand = []
    for ei, e in enumerate(excel_records):
        if ei in assign or not e.nombre:
            continue
        for ti, t in enumerate(traz_records):
            if ti not in usados and _nombre_contenido(e.nombre, t.nombre):
                ratio = SequenceMatcher(None, _name_key(e.nombre), _name_key(t.nombre)).ratio()
                cand.append((ratio, _cargo_parecido(e.cargo, t.cargo), ei, ti))
    for ratio, _, ei, ti in sorted(cand, reverse=True):
        if ei in assign or ti in usados:
            continue
        assign[ei], tipo_cruce[ei] = ti, "contenido"
        usados.add(ti)

    # 3) Aproximado: al menos 2 nombres/apellidos iguales o casi iguales
    #    (tolera tildes, Ñ/N, Y/J, B/V, errores de una letra).
    cand = []
    for ei, e in enumerate(excel_records):
        if ei in assign or not e.nombre:
            continue
        ne = len(_tokens_nombre(e.nombre))
        for ti, t in enumerate(traz_records):
            if ti in usados:
                continue
            hits = _name_hits(e.nombre, t.nombre)
            minimo = max(2, -(-min(ne, len(_tokens_nombre(t.nombre))) * 2 // 3))  # ≥ 2/3 del más corto
            if hits >= minimo:
                ratio = SequenceMatcher(None, _name_key(e.nombre), _name_key(t.nombre)).ratio()
                cand.append((hits, ratio, _cargo_parecido(e.cargo, t.cargo), ei, ti))
    for hits, ratio, _, ei, ti in sorted(cand, reverse=True):
        if ei in assign or ti in usados:
            continue
        assign[ei], tipo_cruce[ei] = ti, "aproximado"
        usados.add(ti)

    def fila(e: Record | None, t: TrazRecord | None, estado: str, campos: list[str], detalle: str) -> dict:
        if estado == FALTA_TRAZ or estado == FALTA_83:
            alerta = f"⚫ REGISTRO FALTANTE ({estado.upper()})"
        else:
            alerta = "\n".join(f"{TRAZ_ALERTS[c][0]} {TRAZ_ALERTS[c][1]}" for c in TRAZ_ALERTS if c in campos)
        return {
            "Cedula": normalize_cedula(e.cedula) if e else "",
            "Nombre": (e.nombre if e else "") or (t.nombre if t else ""),
            "Estado": estado,
            "Alerta": alerta,
            "Detalle de Diferencia": detalle,
            "Nombre FOAC 83": e.nombre if e else "",
            "Nombre Trazabilidad": t.colaborador if t else "",
            "Cargo FOAC 83": e.cargo if e else "",
            "Cargo Trazabilidad": t.cargo if t else "",
            "Novedad FOAC 83": e.novedad if e else "",
            "Novedad Trazabilidad": t.novedad if t else "",
            "Empresa FOAC 83": e.empresa if e else "",
            "Dias trabajados": t.dias if t else "",
            "Dedicacion AIU (%)": t.dedicacion_aiu if t else "",
            "Dedicacion cumplida (%)": t.dedicacion_cumplida if t else "",
            "Observaciones Trazabilidad": t.observaciones if t else "",
            "Fila Trazabilidad": t.fila if t else "",
            "Campos": ",".join(campos),
        }

    # Persona que ya cruzó por otra de sus filas (tiene varios cargos): una fila suya que sobra en un lado
    # no es una persona faltante, es un cargo que no aparece en el otro archivo.
    def _misma_persona_excel(e: Record, o: Record) -> bool:
        ce, co = normalize_cedula(e.cedula), normalize_cedula(o.cedula)
        return (ce and ce == co) or (bool(e.nombre) and _name_key(e.nombre) == _name_key(o.nombre))

    def _pareja_de(e: Record):
        """Otra fila ya emparejada de la misma persona del FOAC 83: (fila Excel, fila trazabilidad)."""
        for oi, ti in assign.items():
            o = excel_records[oi]
            if o is not e and _misma_persona_excel(e, o):
                return o, traz_records[ti]
        return None

    rows = []
    for ei, e in enumerate(excel_records):
        ti = assign.get(ei)
        if ti is None:
            par = _pareja_de(e)
            if par is None:
                rows.append(fila(e, None, FALTA_TRAZ, [],
                                 "Está en el FOAC 83 pero no aparece en la trazabilidad de personal."))
            elif not any(_cargo_igual(e.cargo, excel_records[oi].cargo)
                         for oi in assign if _misma_persona_excel(e, excel_records[oi])):
                # (si repite un cargo ya cruzado —p. ej. el mismo cargo como LABORAL y OPS— no hay nada que avisar)
                rows.append(fila(e, None, "Datos No Coinciden", ["cargo"],
                                 f"Esta persona sí está en la trazabilidad, pero su cargo '{e.cargo}' del FOAC 83 "
                                 f"no aparece en la trazabilidad (allá figura como: {par[1].cargo or 'sin cargo'})."))
            continue
        t = traz_records[ti]
        campos, diffs = [], []
        if tipo_cruce[ei] == "aproximado":
            campos.append("nombre")
            diffs.append(f"El nombre no coincide exactamente (FOAC 83: {e.nombre} | Trazabilidad: {t.nombre}); "
                         f"se emparejaron por parecido, verificar que sea la misma persona")
        if e.cargo and t.cargo and not _cargo_igual(e.cargo, t.cargo):
            campos.append("cargo")
            diffs.append(f"El cargo no coincide (FOAC 83: {e.cargo} | Trazabilidad: {t.cargo})")
        # NUEVO/ANTIGUO solo se compara para quien está en esas secciones del
        # FO-AC-83 (el personal en RETIRO o INGRESO-RETIRO se revisa en la pestaña 4).
        if e.novedad in ("NUEVO", "ANTIGUO") and t.novedad and e.novedad != t.novedad:
            campos.append("novedad")
            diffs.append(f"NUEVO/ANTIGUO no coincide (FOAC 83: {e.novedad} | Trazabilidad: {t.novedad})")
        if diffs:
            if tipo_cruce[ei] == "contenido":
                diffs.append(f"Nombre incompleto en uno de los dos (FOAC 83: {e.nombre} | Trazabilidad: {t.nombre})")
            rows.append(fila(e, t, "Datos No Coinciden", campos, " | ".join(diffs)))

    for ti, t in enumerate(traz_records):
        if ti not in usados:
            k = _name_key(t.nombre)
            dueno = next((excel_records[ei] for ei, tj in assign.items()
                          if _name_key(traz_records[tj].nombre) == k), None)
            if dueno is None:
                rows.append(fila(None, t, FALTA_83, [],
                                 "Está en la trazabilidad de personal pero no aparece en el FOAC 83."))
            elif not any(_cargo_igual(t.cargo, traz_records[tj].cargo)
                         for tj in usados if _name_key(traz_records[tj].nombre) == k):
                rows.append(fila(dueno, t, "Datos No Coinciden", ["cargo"],
                                 f"Esta persona sí está en el FOAC 83, pero el cargo '{t.cargo}' de la trazabilidad "
                                 f"no aparece en el FOAC 83 para ella."))

    cols = ["Cedula", "Nombre", "Estado", "Alerta", "Detalle de Diferencia",
            "Nombre FOAC 83", "Nombre Trazabilidad", "Cargo FOAC 83", "Cargo Trazabilidad",
            "Novedad FOAC 83", "Novedad Trazabilidad", "Empresa FOAC 83", "Dias trabajados",
            "Dedicacion AIU (%)", "Dedicacion cumplida (%)", "Observaciones Trazabilidad",
            "Fila Trazabilidad", "Campos"]
    return pd.DataFrame(rows, columns=cols)


def _numero(valor) -> float | None:
    """'12' / '12.0' / '12,5' / 12 -> número; vacío o texto -> None."""
    if isinstance(valor, (int, float)):
        return float(valor)
    s = str(valor or "").strip().replace(" ", "")
    if not s:
        return None
    if "," in s and "." not in s:
        s = s.replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return None


def _fmt_num(n: float) -> str:
    return str(int(n)) if float(n).is_integer() else f"{n:.1f}".replace(".", ",")


DIAS_MAX_MES = 31  # más de esto en un solo registro de informe mensual es sospechoso


def resumen_dias(traz_records: list[TrazRecord]) -> dict:
    """Suma los días trabajados de la trazabilidad y prepara alertas:
    registros sin días, con días fuera de rango y personas duplicadas
    (cuyos días quedan sumados dos veces)."""
    filas, sin_dato, fuera_rango = [], [], []
    total = 0.0
    for t in traz_records:
        n = _numero(t.dias)
        filas.append({"Fila": t.fila, "Colaborador": t.nombre, "Cargo": t.cargo,
                      "Estado": t.novedad, "Dias trabajados": n})
        if n is None:
            sin_dato.append(t)
            continue
        total += n
        if n < 0 or n > DIAS_MAX_MES:
            fuera_rango.append(t)
    grupos: dict[str, list[TrazRecord]] = {}
    for t in traz_records:
        grupos.setdefault(_name_key(t.nombre), []).append(t)
    duplicados = [g for g in grupos.values() if len(g) > 1]
    dias_duplicados = sum((_numero(t.dias) or 0) for g in duplicados for t in g[1:])
    con_dato = [f["Dias trabajados"] for f in filas if f["Dias trabajados"] is not None]
    return {
        "total": total, "registros": len(traz_records), "personas": len(grupos),
        "promedio": total / len(con_dato) if con_dato else 0,
        "maximo": max(con_dato) if con_dato else 0, "minimo": min(con_dato) if con_dato else 0,
        "sin_dato": sin_dato, "fuera_rango": fuera_rango, "duplicados": duplicados,
        "total_sin_duplicados": total - dias_duplicados, "filas": filas,
    }


def agregar_hoja_dias(xlsx: bytes, res: dict) -> bytes:
    """Agrega al reporte la hoja 'Dias trabajados' con el detalle y el total."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx))
    ws = wb.create_sheet("Dias trabajados", 1)
    thin = Side(style="thin", color="C7CCC1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    ws["A1"] = "Días trabajados — Trazabilidad de personal"
    ws["A1"].font = Font(name="Arial", bold=True, size=14)
    heads = ["Fila", "Colaborador", "Cargo", "Estado", "Dias trabajados"]
    for c, h in enumerate(heads, 1):
        cell = ws.cell(row=3, column=c, value=h)
        cell.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="2F5D5A")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    for r, f in enumerate(res["filas"], start=4):
        for c, h in enumerate(heads, 1):
            cell = ws.cell(row=r, column=c, value=f[h])
            cell.font = Font(name="Arial", size=10)
            cell.border = border
    fin = 3 + len(res["filas"])
    tr = fin + 1
    ws.cell(row=tr, column=4, value="TOTAL").font = Font(name="Arial", bold=True, size=11)
    tot = ws.cell(row=tr, column=5, value=f"=SUM(E4:E{fin})")
    tot.font = Font(name="Arial", bold=True, size=11)
    for c in (4, 5):
        ws.cell(row=tr, column=c).fill = PatternFill("solid", fgColor="D8F0DC")
        ws.cell(row=tr, column=c).border = border
    for c, w in zip("ABCDE", [8, 40, 36, 12, 16]):
        ws.column_dimensions[c].width = w
    ws.freeze_panes = "A4"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ----------------------------------------------------------------------
# Plan de trabajo (aplicativo de informes) vs. FO-AC-104
# ----------------------------------------------------------------------
# El plan de trabajo trae una fila por tipo de actividad con sus
# observaciones (viñetas con fecha o con nombre + fecha). El FO-AC-104
# certifica esas mismas actividades en una tabla FECHA / TEMA. Se cruzan
# primero por TIPO de actividad y luego viñeta por viñeta.

from datetime import date as _date


@dataclass
class PlanItem:
    texto: str               # texto de la viñeta sin la fecha
    fecha: _date | None = None
    persona: bool = False    # True si la viñeta es "NOMBRE dd/mm/aaaa"
    raw: str = ""


@dataclass
class PlanBloque:
    actividad: str           # tipo de actividad (plan) o encabezado del tema (104)
    categoria: str
    observaciones: str = ""  # texto completo de observaciones (plan) o tema (104)
    items: list = field(default_factory=list)
    total: str = ""          # Total de actividades contrato (plan)
    porcentaje: str = ""     # Porcentaje de cumplimiento periodo (plan)
    fila: int = 0            # fila (plan) o número de bloque (104)
    pagina: int = 0
    fecha_col: str = ""      # texto de la columna FECHA del 104


# Catálogo de tipos de actividad del plan de trabajo SST. El orden importa:
# se revisa de lo más específico a lo más general (p. ej. el bloque del
# plan de emergencia menciona "inducción" y el de inducción menciona
# "examen de retiro").
PLAN_CATEGORIAS = [
    # Los patrones toleran plurales, palabras de más o de menos y sinónimos
    # frecuentes, porque en el FO-AC-104 escriben la actividad con otras palabras.
    ("plan_emergencia", "Socialización del plan de emergencia",
     [r"P[LI1]AN(ES)? (DE |DEL )?(EMERGENCIA|CONTINGENCIA)", r"\bPON\b", r"PLAN DE (PREVENCION|RESPUESTA)",
      r"SOCIALIZACION .{0,25}EMERGENCIAS"]),
    ("equipos_emergencia", "Suministro de equipos para emergencias",
     [r"EQUIPOS?\b.*EMERGENCIA", r"EXTINTOR", r"BOTIQUIN", r"CAMILLA", r"KIT(S)? (DE |PARA )?DERRAME"]),
    ("vestieres", "Suministro de vestieres", [r"VESTIER", r"VESTIDOR", r"CAMBIADERO", r"CASILLERO", r"LOCKER"]),
    ("hidratacion", "Suministro de puntos de hidratación", [r"HIDRATA", r"PUNTOS? DE AGUA", r"AGUA POTABLE"]),
    ("sanitarias", "Suministro de unidades sanitarias", [r"SANITARI", r"\bBANOS?\b", r"BATERIAS? SANITARIA"]),
    ("sve", "Sistema / programa de vigilancia epidemiológica",
     [r"VIGILANCIA\s+EPIDEMIOLOGICA", r"\bSVE\b", r"\bPVE\b", r"EPIDEMIOLOGIC"]),
    ("capacitaciones", "Actividades y/o capacitaciones en seguridad en el trabajo",
     [r"CAPACITACION(ES)?\s+(EN\s+)?(SEGURIDAD|SST)", r"ACTIVIDADES\s+Y\s*/?\s*O\s+CAPACITACION",
      r"SOCIALIZACION(ES)?\s+(DE\s+)?PROCEDIMIENTO", r"CHARLAS?\s+(DE\s+)?SEGURIDAD", r"CAPACITACIONES\b"]),
    ("induccion", "Inducción", [r"INDUCCION", r"INDUCION"]),
    ("recomendaciones", "Recomendaciones médicas / exámenes",
     [r"RECOMENDACION(ES)?\s+MEDICA", r"RESTRICCION(ES)?\s+MEDICA", r"EXAMEN(ES)?\b", r"SEGUIMIENTO\s+MEDICO"]),
]

# Palabras que no ayudan a distinguir una actividad de otra.
_PALABRAS_VACIAS = {
    "DE", "DEL", "LA", "LAS", "LOS", "EL", "AL", "Y", "O", "E", "EN", "A", "PARA", "POR", "CON", "SU", "SUS",
    "UN", "UNA", "QUE", "SE", "LO", "SEGUIMIENTO", "SUMINISTRO", "ACTIVIDAD", "ACTIVIDADES", "REALIZA",
    "REALIZO", "REALIZACION", "APLICABLE", "APLICABLES", "CONTRATO", "PROYECTO", "TODO", "TODOS", "PERSONAL",
    "INCLUYE", "ATENCION", "PROGRAMA", "SISTEMA",
}


def _raiz(t: str) -> str:
    """Raíz sencilla para comparar palabras: sin tildes, sin plural y con la
    clave fonética de nombres (B/V, S/Z, Y/I, H muda)."""
    t = re.sub(r"[^A-Z]", "", normalize_text(t))
    for suf in ("ACIONES", "ACION", "ALES", "ES", "S"):
        if len(t) > len(suf) + 3 and t.endswith(suf):
            t = t[: -len(suf)] + ("ACION" if suf.startswith("ACION") else "")
            break
    return _fold_token(t)


def _palabras_clave(texto: str) -> list[str]:
    toks = re.split(r"[^A-Z]+", normalize_text(texto))
    return list(dict.fromkeys(_raiz(t) for t in toks if len(t) >= 3 and t not in _PALABRAS_VACIAS and _raiz(t)))


def _cobertura(texto_informe: str, texto_104: str) -> tuple[float, int]:
    """Qué fracción de las palabras clave de la actividad del informe aparece
    en el texto del 104 (igual, con otra terminación o con un error de
    digitación). Devuelve (fracción, palabras encontradas)."""
    a, b = _palabras_clave(texto_informe), _palabras_clave(texto_104)
    if not a or not b:
        return 0.0, 0
    hits = 0
    for x in a:
        if any(x == y or (len(x) >= 5 and len(y) >= 5 and (x.startswith(y) or y.startswith(x)))
               or (len(x) >= 5 and len(y) >= 5 and SequenceMatcher(None, x, y).ratio() >= 0.85) for y in b):
            hits += 1
    return hits / len(a), hits
PLAN_CAT_NOMBRE = {k: n for k, n, _ in PLAN_CATEGORIAS}

_RE_FECHA = r"(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})"
_RE_BULLET = re.compile(r"^\s*[•●▪◦‣∙·\-\*]\s*")
_MESES = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6, "JULIO": 7,
          "AGOSTO": 8, "SEPTIEMBRE": 9, "SETIEMBRE": 9, "OCTUBRE": 10, "NOVIEMBRE": 11, "DICIEMBRE": 12}


def _fecha(d, m, y) -> _date | None:
    try:
        y = int(y)
        y = y + 2000 if y < 100 else y
        return _date(y, int(m), int(d))
    except ValueError:
        return None


def _fmt_fecha(f: _date | None) -> str:
    return f.strftime("%d/%m/%Y") if f else "—"


def clasificar_actividad(texto: str) -> str:
    t = normalize_text(texto)
    # Confusiones típicas del OCR en páginas escaneadas: "-ción" leído como
    # "-cién" o "-ci6n" ("INDUCCIEN" -> "INDUCCION").
    t = re.sub(r"CI[E6]N(ES)?\b", lambda m: "CION" + (m.group(1) or ""), t)
    for clave, _, patrones in PLAN_CATEGORIAS:
        if any(re.search(p, t) for p in patrones):
            return clave
    return ""


def _es_nombre_persona(texto: str) -> bool:
    """'RAUL ALBERTO MOLINA JIMENEZ' sí; 'Capacitación en ...' no."""
    s = display_text(texto)
    if not s or re.search(r"[a-zà-ÿ0-9]", s):
        return False
    palabras = s.split()
    return 2 <= len(palabras) <= 6 and all(re.fullmatch(r"[A-ZÁÉÍÓÚÑÜ]+\.?", p) for p in palabras)


def _item_desde_texto(raw: str) -> PlanItem:
    s = display_text(raw)
    m = re.match(r"^" + _RE_FECHA + r"\s*[-–:]?\s*(.*)$", s)
    if m:  # fecha al inicio: "20/08/2026 Capacitación en ..."
        return PlanItem(texto=m.group(4).strip(), fecha=_fecha(*m.group(1, 2, 3)), raw=s)
    m = re.match(r"^(.*?)\s*[-–:]?\s*" + _RE_FECHA + r"\s*$", s)
    if m:  # fecha al final: "RAUL ALBERTO MOLINA JIMENEZ 13/08/2026"
        texto = m.group(1).strip()
        return PlanItem(texto=texto, fecha=_fecha(*m.group(2, 3, 4)), persona=_es_nombre_persona(texto), raw=s)
    return PlanItem(texto=s, persona=_es_nombre_persona(s), raw=s)


def separar_items(texto: str) -> tuple[str, list[PlanItem]]:
    """Separa un texto de observaciones/tema en (encabezado, viñetas).
    Una viñeta empieza con un símbolo de viñeta o con una fecha; las líneas
    siguientes sin viñeta son continuación (el PDF parte las líneas largas)."""
    encabezado, crudos = [], []
    for linea in str(texto or "").replace("\r", "\n").split("\n"):
        linea = linea.strip()
        if not linea:
            continue
        es_bullet = bool(_RE_BULLET.match(linea)) and not re.match(r"^-\s*\d+\s+TRABAJADOR", normalize_text(linea))
        cuerpo = _RE_BULLET.sub("", linea).strip() if es_bullet else linea
        empieza_fecha = bool(re.match(r"^" + _RE_FECHA, cuerpo))
        persona_fecha = bool(re.match(r"^[A-ZÁÉÍÓÚÑÜ ]{6,}\s+" + _RE_FECHA + r"\s*$", cuerpo))
        if es_bullet or ((empieza_fecha or persona_fecha) and (crudos or encabezado)):
            crudos.append(cuerpo)
        elif crudos:
            crudos[-1] += " " + cuerpo
        else:
            encabezado.append(cuerpo)
    return " ".join(encabezado), [_item_desde_texto(c) for c in crudos if c]


# --- Lectura del plan de trabajo -----------------------------------------

PLAN_HEADERS = [
    ("actividad", ["tipo de actividad", "actividad"]),
    ("total", ["total de actividades", "total"]),
    ("porcentaje", ["porcentaje", "cumplimiento"]),
    ("observaciones", ["observacion"]),
]


def _ubicar_encabezado_plan(filas):
    for i, fila in enumerate(filas[:200]):
        cols = {}
        for j, celda in enumerate(fila):
            norm = normalize_text(celda).lower()
            if not norm:
                continue
            for campo, claves in PLAN_HEADERS:
                if campo not in cols and any(k in norm for k in claves):
                    cols[campo] = j
                    break
        if "actividad" in cols and "observaciones" in cols:
            return i, cols
    return None, {}


def extract_plan_trabajo(filas: list[list]) -> list[PlanBloque]:
    """Lee la tabla del plan de trabajo, pegada o subida. Si las viñetas de
    las observaciones quedaron en filas aparte (pasa al pegar desde el
    navegador), se vuelven a unir a la actividad anterior."""
    hi, cols = _ubicar_encabezado_plan(filas)
    if hi is None:
        raise ValueError("No encontré los encabezados 'Tipo de Actividad' y 'Observaciones'. "
                         "Copia la tabla del plan de trabajo incluyendo la fila de encabezados.")

    def celda(fila, campo):
        j = cols.get(campo)
        return display_text(fila[j]) if j is not None and j < len(fila) else ""

    bloques: list[PlanBloque] = []
    for i, fila in enumerate(filas[hi + 1:], start=hi + 2):
        no_vacias = [str(c).strip() for c in fila if str(c if c is not None else "").strip()]
        if not no_vacias:
            continue
        act, pct = celda(fila, "actividad"), celda(fila, "porcentaje")
        es_nueva = bool(act) and (len(no_vacias) >= 3 or _numero(pct) is not None) and not _RE_BULLET.match(act)
        if es_nueva:
            j = cols["observaciones"]
            obs = str(fila[j]).strip() if j < len(fila) and fila[j] is not None else ""
            bloques.append(PlanBloque(actividad=act, categoria=clasificar_actividad(act.split("(")[0]) or
                                      clasificar_actividad(act), observaciones=obs,
                                      total=celda(fila, "total"), porcentaje=pct, fila=i))
        elif bloques:
            bloques[-1].observaciones += "\n" + "\n".join(no_vacias)
    for b in bloques:
        _, b.items = separar_items(b.observaciones)
    return bloques


# --- Lectura del FO-AC-104 -----------------------------------------------

@dataclass
class Info104:
    periodo_ini: _date | None = None
    periodo_fin: _date | None = None
    periodo_txt: str = ""
    informe: str = ""
    contrato: str = ""
    firmantes: str = ""
    firma: _date | None = None
    firma_txt: str = ""
    paginas_ocr: list = field(default_factory=list)  # páginas leídas por OCR (escaneadas)


def _mes_ocr(palabra: str) -> str:
    """Nombre de mes tolerante a errores de lectura (OCR): 'SENTIEMBRE' -> 'SEPTIEMBRE'."""
    if palabra in _MESES:
        return palabra
    cerca = __import__("difflib").get_close_matches(palabra, list(_MESES), n=1, cutoff=0.75)
    return cerca[0] if cerca else palabra


def _parse_periodo(texto: str) -> tuple[_date | None, _date | None, str]:
    t = normalize_text(texto)
    t = re.sub(r"\b(?<=DE )([A-Z]{4,11})\b", lambda m: _mes_ocr(m.group(1)), t)
    m = re.search(r"PERIODO\s+(?:DEL?\s+)?(\d{1,2})\s+DE\s+([A-Z]+)(?:\s+DE\w?\s+(\d{4}))?\s+AL?\s+(\d{1,2})\s+DE\s+([A-Z]+)\s+DE\w?\s+(\d{4})", t)
    if not m:
        return None, None, ""
    d1, m1, y1, d2, m2, y2 = m.groups()
    y1 = y1 or (str(int(y2) - 1) if _MESES.get(m1, 0) > _MESES.get(m2, 0) else y2)
    ini = _fecha(d1, _MESES.get(m1, 0), y1) if m1 in _MESES else None
    fin = _fecha(d2, _MESES.get(m2, 0), y2) if m2 in _MESES else None
    return ini, fin, f"{_fmt_fecha(ini)} al {_fmt_fecha(fin)}"


def _ocr_img(im, psm: int = 6) -> str:
    """OCR en español (si no está instalado el idioma, en inglés)."""
    import pytesseract
    cfg = f"--psm {psm} --dpi 300"  # las imágenes se renderizan a 300 ppp
    try:
        return pytesseract.image_to_string(im, lang="spa", config=cfg)
    except Exception:  # noqa: BLE001
        return pytesseract.image_to_string(im, lang="eng", config=cfg)


def _lineas_tabla(mask, eje: int, minimo: float, grosor_max: int = 12) -> list[int]:
    """Posiciones (centro) de las líneas de una tabla en una imagen binaria:
    filas (eje=1) o columnas (eje=0) donde la proporción de píxeles oscuros
    supera 'minimo'. Agrupa píxeles contiguos en una sola línea."""
    import numpy as np
    # Una línea de tabla es un trazo CONTINUO largo; una línea de texto denso
    # (sobre todo en un escaneo borroso) puede tener muchos píxeles oscuros pero
    # siempre con espacios entre letras.
    largo = mask.shape[1] if eje == 1 else mask.shape[0]
    # Tolerancia de ±1 píxel: tras enderezar queda una inclinación mínima y la
    # línea "salta" de una fila de píxeles a la vecina.
    eje_vecino = 0 if eje == 1 else 1
    m2 = mask | np.roll(mask, 1, axis=eje_vecino) | np.roll(mask, -1, axis=eje_vecino)
    # Rellena microcortes de hasta 6 píxeles a lo largo de la línea (ruido del
    # escaneo); los espacios entre palabras son mucho mayores y no se rellenan.
    k = 7
    c = np.cumsum(np.pad(m2.astype(np.int32), [(0, 0), (k // 2 + 1, k // 2)] if eje == 1
                         else [(k // 2 + 1, k // 2), (0, 0)]), axis=1 if eje == 1 else 0)
    suma = (c[:, k:] - c[:, :-k]) if eje == 1 else (c[k:, :] - c[:-k, :])
    m3 = suma > 0
    idx = np.where(_racha_max(m3, eje) >= minimo * largo)[0]
    lineas, grupo = [], []
    for i in idx:
        if grupo and i - grupo[-1] > 2:
            if len(grupo) <= grosor_max:
                lineas.append(int(sum(grupo) / len(grupo)))
            grupo = []
        grupo.append(int(i))
    if grupo and len(grupo) <= grosor_max:
        lineas.append(int(sum(grupo) / len(grupo)))
    return lineas


def _racha_max(m, eje: int):
    """Largo de la racha más larga de píxeles oscuros CONTINUOS por fila (eje=1)
    o por columna (eje=0). Una línea de tabla es una racha larga sin cortes; el
    texto siempre tiene espacios entre letras."""
    import numpy as np
    m = m if eje == 1 else m.T
    pad = np.zeros((m.shape[0], 1), dtype=np.int8)
    d = np.diff(np.hstack([pad, m.astype(np.int8), pad]), axis=1)
    res = np.zeros(m.shape[0], dtype=int)
    for r in range(m.shape[0]):
        ini = np.where(d[r] == 1)[0]
        fin = np.where(d[r] == -1)[0]
        if len(ini):
            res[r] = int((fin - ini).max())
    return res


def _sin_lineas(im):
    """Borra (pinta de blanco) las líneas de tabla que atraviesan un recorte, para
    que no tapen letras o números pegados a un borde (p. ej. la tablita de nombres
    dentro de una celda del FO-AC-104). Solo borra rachas continuas largas: así
    nunca se come trazos de letras."""
    import numpy as np
    from PIL import Image
    a = np.array(im).copy()
    m = a < 160
    if m.size == 0:
        return im
    h, w = m.shape
    a[_racha_max(m, 1) >= max(120, int(w * 0.25)), :] = 255          # horizontales
    if h >= 120:
        a[:, _racha_max(m, 0) >= max(100, int(h * 0.6))] = 255        # verticales
    return Image.fromarray(a)


def _limpiar_ocr(texto: str) -> str:
    """El OCR suele leer la viñeta '•' como 'e', 'e¢', '¢', '«' u 'o'. Se vuelven
    viñetas para que cada actividad o persona quede como un ítem aparte."""
    return re.sub(r"(?m)^\s*(?:e¢|e«|e|¢|«|°|o|©|\*)\s+(?=[A-ZÁÉÍÓÚÑ0-9])", "• ", texto or "")


def _enderezar(im):
    """Endereza una página escaneada torcida (casi todo escaneo queda girado unas
    décimas de grado y así las líneas de la tabla no se detectan). Prueba ángulos
    entre -3° y 3° sobre una copia pequeña y se queda con el que deja las líneas
    horizontales más nítidas."""
    import numpy as np
    w, h = im.size
    peq = im.resize((max(1, w // 4), max(1, h // 4)))
    mejor, mejor_ang = -1.0, 0.0
    for k in range(-30, 31):
        ang = k / 10
        m = np.array(peq.rotate(ang, fillcolor=255)) < 160
        perfil = m.sum(axis=1).astype(float)
        score = float((perfil ** 2).sum())
        if score > mejor:
            mejor, mejor_ang = score, ang
    return im.rotate(mejor_ang, fillcolor=255) if abs(mejor_ang) >= 0.1 else im


def _f104_pagina_ocr(page, pn: int) -> tuple[list[dict], str]:
    """Página escaneada del FO-AC-104: detecta las líneas de la tabla FECHA / TEMA
    en la imagen, recorta cada fila y lee por OCR la columna TEMA (y FECHA).
    Devuelve ([{tema, fecha}], texto completo de la página por OCR)."""
    import numpy as np
    im = _enderezar(page.to_image(resolution=300).original.convert("L"))
    texto = _ocr_img(im, psm=4)
    a = np.array(im)
    mask = a < 160
    h, w = mask.shape
    filas = []
    horiz = _lineas_tabla(mask, 1, 0.55)          # líneas que cruzan casi toda la tabla
    if len(horiz) < 2:
        return filas, texto
    # Bandas entre líneas horizontales consecutivas
    bandas = [(y0, y1) for y0, y1 in zip(horiz, horiz[1:]) if y1 - y0 > 25]
    encabezado = None
    for k, (y0, y1) in enumerate(bandas):
        # Se recorta por DENTRO de las líneas de la franja (los bordes y el fondo gris
        # del encabezado confunden al OCR) y se lee en modo de texto disperso.
        franja = _sin_lineas(im.crop((0, y0 + 6, w, max(y0 + 7, y1 - 4))))
        t = normalize_text(_ocr_img(franja, psm=11))
        if ("FECHA" in t and "TEMA" in t) or (re.search(r"F\w?CHA", t) and re.search(r"T\w?MA", t)):
            encabezado = k
            break
    if encabezado is None:
        return filas, texto
    y_ini = bandas[encabezado][0]
    # Bandas de datos: las contiguas que siguen al encabezado
    datos = []
    fin_prev = bandas[encabezado][1]
    for y0, y1 in bandas[encabezado + 1:]:
        if y0 - fin_prev > 40:   # hueco: terminó la tabla
            break
        datos.append((y0, y1))
        fin_prev = y1
    if not datos:
        return filas, texto
    y_fin = datos[-1][1]
    zona = mask[y_ini:y_fin, :]
    vert = _lineas_tabla(zona, 0, 0.85)
    if len(vert) >= 3:
        x_izq, x_div, x_der = vert[0], vert[1], vert[-1]
    else:  # sin líneas verticales claras: proporción típica del formato (FECHA ≈ 25%)
        x_izq, x_der = int(w * 0.08), int(w * 0.92)
        x_div = x_izq + int((x_der - x_izq) * 0.25)
    for y0, y1 in datos:
        celda = _sin_lineas(im.crop((x_div + 6, y0 + 4, x_der - 4, y1 - 3)))
        if (np.array(celda) < 120).mean() < 0.002:
            continue  # celda en blanco (solo fondo o manchas del escaneo)
        tema = _limpiar_ocr(_ocr_img(_sin_lineas(im.crop((x_div + 6, y0 + 4, x_der - 4, y1 - 3))), psm=6)).strip()
        fecha = _ocr_img(_sin_lineas(im.crop((x_izq + 4, y0 + 4, x_div - 4, y1 - 3))), psm=6).strip()
        if tema and _texto_legible(tema):
            filas.append({"tema": tema, "fecha": display_text(fecha)})
    return filas, texto


def _texto_legible(texto: str) -> bool:
    """Descarta lo que el OCR "lee" en una celda vacía con manchas del escaneo:
    exige que al menos la mitad de las palabras sean palabras reales (letras con
    vocal) o fechas."""
    toks = re.findall(r"\S+", texto)
    if not toks:
        return False
    buenas = sum(1 for t in toks
                 if re.fullmatch(r"[•\-]?[A-Za-zÁÉÍÓÚÑÜáéíóúñü/]{3,}[.,:;)]*", t) and re.search(r"[AEIOUaeiouÁÉÍÓÚáéíóú]", t)
                 or re.search(_RE_FECHA, t))
    return buenas / len(toks) >= 0.5


def extract_f104(file_bytes: bytes) -> tuple[list[PlanBloque], Info104]:
    bloques: list[PlanBloque] = []
    textos = []
    paginas_ocr = []
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        for pn, page in enumerate(pdf.pages, start=1):
            texto_pag = page.extract_text() or ""
            # Página escaneada (sin texto real): se lee por OCR.
            if len(texto_pag.split()) < 40:
                try:
                    filas_ocr, texto_pag = _f104_pagina_ocr(page, pn)
                except ImportError:
                    raise ValueError("El FO-AC-104 está escaneado y para leerlo se necesita Tesseract "
                                     "(ver README, sección OCR).")
                except Exception as e:  # noqa: BLE001
                    if "tesseract" in str(e).lower():
                        raise ValueError("El FO-AC-104 está escaneado y para leerlo se necesita instalar Tesseract "
                                         "(en la Terminal: brew install tesseract tesseract-lang).")
                    raise ValueError(f"El FO-AC-104 está escaneado y no pude leerlo por OCR ({e}).")
                paginas_ocr.append(pn)
                textos.append(texto_pag)
                for f in filas_ocr:
                    tema = f["tema"]
                    enc, items = separar_items(tema)
                    cab_txt = enc or (items[0].texto if items else tema)
                    bloques.append(PlanBloque(actividad=display_text(cab_txt), observaciones=tema,
                                              categoria=clasificar_actividad(cab_txt) or clasificar_actividad(tema),
                                              items=items, fila=len(bloques) + 1, pagina=pn, fecha_col=f["fecha"]))
                continue
            textos.append(texto_pag)
            for t in page.find_tables():
                rows = t.extract()
                if not rows:
                    continue
                cab = [normalize_text(c) for c in rows[0]]
                if "TEMA" not in cab:
                    continue
                jt = cab.index("TEMA")
                jf = cab.index("FECHA") if "FECHA" in cab else None
                for r in rows[1:]:
                    tema = (r[jt] if jt < len(r) else "") or ""
                    if not tema.strip():
                        continue
                    enc, items = separar_items(tema)
                    cab_txt = enc or (items[0].texto if items else tema)
                    bloques.append(PlanBloque(actividad=display_text(cab_txt), observaciones=tema,
                                              categoria=clasificar_actividad(cab_txt) or clasificar_actividad(tema),
                                              items=items, fila=len(bloques) + 1, pagina=pn,
                                              fecha_col=display_text(r[jf]) if jf is not None and jf < len(r) else ""))
    texto = "\n".join(textos)
    if not bloques:
        raise ValueError("No encontré la tabla FECHA / TEMA del FO-AC-104" +
                         (" (está escaneado y el OCR no pudo reconocer la tabla)." if paginas_ocr else "."))
    info = Info104()
    info.paginas_ocr = paginas_ocr
    info.periodo_ini, info.periodo_fin, info.periodo_txt = _parse_periodo(texto)
    m = re.search(r"INFORME\s+MENSUAL\s+(?:SST\s+)?N[O°º]\.?\s*(\d+)", normalize_text(texto))
    info.informe = m.group(1) if m else ""
    m = re.search(r"CONTRATO\s+(?:IDU\s+)?N[O°º]\.?\s*([\d\s\-]+\d)", normalize_text(texto))
    info.contrato = re.sub(r"\s+", "", m.group(1)) if m else ""
    m = re.search(r"Yo\s+(.+?),\s*identificad", texto, re.S)
    info.firmantes = display_text(m.group(1)) if m else ""
    m = re.search(r"FIRMA\s+A\s+LOS\s+(\d{1,2})\s+DI\S{0,4}\s+DEL\s+MES\s+DE\s+([A-Z]+)\s+DEL?\s+(?:A\S{1,3}O\s+)?(\d{4})",
                  normalize_text(texto))
    if m:
        info.firma_txt = f"{m.group(1)} de {m.group(2).capitalize()} de {m.group(3)}"
        info.firma = _fecha(m.group(1), _MESES.get(m.group(2), 0), m.group(3)) if m.group(2) in _MESES else None
    return bloques, info


def revisar_fechas_104(f104: list[PlanBloque], info: Info104) -> pd.DataFrame:
    """Revisa las fechas escritas en el FO-AC-104 (a veces las digitan mal):
    fechas de cada viñeta fuera del periodo o inválidas (31/09), columna FECHA
    distinta del periodo del texto y fecha de firma anterior al cierre."""
    filas = []

    def add(actividad, pagina, escrita, problema):
        if pagina and pagina in (info.paginas_ocr or []):
            problema += " (página escaneada, leída por OCR: verifícalo a ojo)"
        filas.append({"Actividad": actividad, "Pagina": pagina, "Fecha escrita": escrita, "Problema": problema})

    if not info.periodo_ini or not info.periodo_fin:
        add("Encabezado", "", "—", "No se encontró el periodo del informe en el texto del 104 "
            "(\"para el periodo ... al ...\"), o está mal escrito.")
    elif info.periodo_ini > info.periodo_fin:
        add("Encabezado", "", info.periodo_txt, "El periodo termina antes de empezar.")
    for b in f104:
        nombre = PLAN_CAT_NOMBRE.get(b.categoria) or b.actividad[:60]
        # Columna FECHA de la tabla vs. periodo del texto
        if b.fecha_col and info.periodo_ini:
            fc = re.sub(r"\s[-–—:;|«»]+(?=\s)", " ", " " + b.fecha_col.replace("|", " "))
            mm = re.search(r"\d{1,2}\s+de\s", fc, re.IGNORECASE)  # el OCR puede pegar manchas al inicio
            ini, fin, _ = _parse_periodo("PERIODO " + (fc[mm.start():] if mm else fc))
            if not ini or not fin:
                add(nombre, b.pagina, b.fecha_col, "La columna FECHA no se pudo interpretar como un periodo válido.")
            elif (ini, fin) != (info.periodo_ini, info.periodo_fin):
                add(nombre, b.pagina, b.fecha_col,
                    f"La columna FECHA no coincide con el periodo del informe ({info.periodo_txt}).")
        # Fecha de cada viñeta (la del inicio o la del final; las fechas entre
        # paréntesis dentro del texto se refieren a otros periodos y no se revisan)
        _, items = separar_items(b.observaciones)
        for it in items:
            m = re.match(r"^" + _RE_FECHA, it.raw) or re.search(_RE_FECHA + r"\s*$", it.raw)
            if not m:
                continue
            escrita = m.group(0)
            f = _fecha(*m.groups()[-3:])
            if f is None:
                add(nombre, b.pagina, escrita, f"Fecha inválida en: {it.raw[:90]}")
            elif info.periodo_ini and info.periodo_fin and not (info.periodo_ini <= f <= info.periodo_fin):
                add(nombre, b.pagina, escrita, f"Fuera del periodo {info.periodo_txt}: {it.raw[:90]}")
    if info.firma and info.periodo_fin and info.firma < info.periodo_fin:
        add("Firma", "", info.firma_txt, f"El certificado se firmó antes de terminar el periodo ({_fmt_fecha(info.periodo_fin)}).")
    return pd.DataFrame(filas, columns=["Actividad", "Pagina", "Fecha escrita", "Problema"])


# --- Cruce ----------------------------------------------------------------

def _texto_parecido(a: str, b: str) -> float:
    na = re.sub(r"[^A-Z0-9 ]", " ", normalize_text(a))
    nb = re.sub(r"[^A-Z0-9 ]", " ", normalize_text(b))
    na, nb = " ".join(na.split()), " ".join(nb.split())
    if not na or not nb:
        return 0.0
    if na in nb or nb in na:
        return 1.0
    return SequenceMatcher(None, na, nb).ratio()


def _misma_persona(a: str, b: str) -> bool:
    return _name_key(a) == _name_key(b) or _nombre_contenido(a, b)


def cruzar_items(plan_items: list[PlanItem], f104_items: list[PlanItem]) -> list[dict]:
    """Empareja las viñetas con fecha o con nombre de persona. Devuelve una
    fila por viñeta con su resultado."""
    P = [it for it in plan_items if it.fecha or it.persona]
    F = [it for it in f104_items if it.fecha or it.persona]
    usados_f: set[int] = set()
    filas = []

    def buscar(it: PlanItem, exige_fecha: bool):
        mejor, mejor_s = None, 0.0
        for j, g in enumerate(F):
            if j in usados_f or it.persona != g.persona:
                continue
            if it.persona:
                s = 1.0 if _misma_persona(it.texto, g.texto) else 0.0
            else:
                s = _texto_parecido(it.texto, g.texto)
            if exige_fecha and it.fecha != g.fecha:
                continue
            umbral = 1.0 if it.persona else (0.45 if exige_fecha else 0.8)
            if s >= umbral and s > mejor_s:
                mejor, mejor_s = j, s
        return mejor

    pend = []
    for it in P:  # 1) mismo contenido y misma fecha
        j = buscar(it, exige_fecha=True)
        if j is None:
            pend.append(it)
            continue
        usados_f.add(j)
        filas.append({"plan": it, "f104": F[j], "resultado": "ok"})
    for it in pend:  # 2) mismo contenido, otra fecha
        j = buscar(it, exige_fecha=False)
        if j is None:
            filas.append({"plan": it, "f104": None, "resultado": "falta_104"})
        else:
            usados_f.add(j)
            filas.append({"plan": it, "f104": F[j], "resultado": "fecha"})
    for j, g in enumerate(F):
        if j not in usados_f:
            filas.append({"plan": None, "f104": g, "resultado": "falta_plan"})
    return filas


PLAN_ALERTS = {
    "falta_104": ("🔴", "EL 104 NO CERTIFICA ESTA ACTIVIDAD DEL INFORME"),
    "falta_plan": ("🟠", "SOBRA EN EL 104: NO ESTÁ EN EL INFORME"),
    "items": ("🔵", "VIÑETA DEL PLAN NO CERTIFICADA EN EL 104"),
    "fecha": ("🟠", "FECHA NO COINCIDE"),
    "periodo": ("🔴", "FECHA FUERA DEL PERIODO"),
    "nuevos": ("🟣", "PERSONAL NUEVO NO COINCIDE CON FOAC 83"),
    "conteo": ("🟡", "Nº DE TRABAJADORES NO CUADRA"),
    "cumplimiento": ("🟤", "CUMPLIMIENTO MENOR A 100%"),
    "sin_obs": ("🟤", "SIN OBSERVACIONES / SOPORTES"),
}

_NUM_PALABRA = {"UNO": 1, "UN": 1, "UNA": 1, "DOS": 2, "TRES": 3, "CUATRO": 4, "CINCO": 5, "SEIS": 6,
                "SIETE": 7, "OCHO": 8, "NUEVE": 9, "DIEZ": 10}


def _conteo_declarado(texto: str) -> int | None:
    """'un total de dos(02) trabajadores' / '- 2 Trabajadores' -> 2."""
    t = normalize_text(texto)
    m = re.search(r"\(?\b(\d{1,3})\)?\s*TRABAJADOR", t)
    if m:
        return int(m.group(1))
    m = re.search(r"\b(" + "|".join(_NUM_PALABRA) + r")\b\s*(?:\(\d+\))?\s*TRABAJADOR", t)
    return _NUM_PALABRA[m.group(1)] if m else None


def compare_plan_104(plan: list[PlanBloque], f104: list[PlanBloque], info: Info104,
                     excel_records: list[Record] | None = None) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Compara SOLO el tipo de actividad. El INFORME (plan de trabajo) es la
    referencia: el FO-AC-104 debe certificar todas sus actividades. Si el 104
    no certifica una actividad del informe es error; si el 104 trae una
    actividad que no está en el informe, también se marca (sobra en el 104).
    Devuelve (actividades, detalle); el detalle se deja vacío por compatibilidad."""
    usados: set[int] = set()
    grupos: dict[int, list[int]] = {}
    # 1) Mismo tipo de actividad según el catálogo (tolera sinónimos y plurales).
    for k, p in enumerate(plan):
        g = [i for i, f in enumerate(f104) if i not in usados and p.categoria and f.categoria == p.categoria]
        if g:
            grupos[k] = g
            usados.update(g)
    # 2) Actividades sin pareja: por palabras clave en común, aunque el 104 cambie
    #    palabras, le falten algunas o tenga errores de digitación. Se exige que
    #    aparezca al menos el 60% de las palabras clave de la actividad del informe.
    cand = []
    for k, p in enumerate(plan):
        if k in grupos:
            continue
        cabeza = p.actividad.split("(")[0] or p.actividad
        for i, f in enumerate(f104):
            if i in usados:
                continue
            frac, hits = _cobertura(cabeza, f.observaciones or f.actividad)
            n = len(_palabras_clave(cabeza))
            if frac >= 0.6 and hits >= (1 if n <= 2 else 2):
                cand.append((frac, hits, k, i))
    for frac, hits, k, i in sorted(cand, reverse=True):
        if k in grupos or i in usados:
            continue
        grupos[k] = [i]
        usados.add(i)
    pares: list[tuple[PlanBloque | None, list[PlanBloque]]] = [
        (p, [f104[i] for i in grupos.get(k, [])]) for k, p in enumerate(plan)]
    for i, f in enumerate(f104):
        if i not in usados:
            pares.append((None, [f]))

    act_rows = []
    for p, fs in pares:
        if p is not None:
            nombre = PLAN_CAT_NOMBRE.get(p.categoria) or p.actividad.split("(")[0].strip()
        else:
            nombre = PLAN_CAT_NOMBRE.get(fs[0].categoria) or fs[0].actividad
        if p is None:
            campos = ["falta_plan"]
            estado = "Sobra en FO-AC-104"
            detalle = ("El FO-AC-104 certifica esta actividad pero no está en el informe. "
                       "El 104 debe coincidir con las actividades del informe.")
        elif not fs:
            campos = ["falta_104"]
            estado = "No certificada en FO-AC-104"
            detalle = "Esta actividad del informe NO está certificada en el FO-AC-104."
        else:
            campos, estado, detalle = [], "OK", ""
        act_rows.append({
            "Actividad": nombre,
            "Estado": estado,
            "Alerta": "\n".join(f"{PLAN_ALERTS[c][0]} {PLAN_ALERTS[c][1]}" for c in campos) or "✅ COINCIDE",
            "Detalle de Diferencia": detalle,
            "Tipo de actividad (informe)": p.actividad if p else "",
            "Tema FO-AC-104": "\n".join(f.observaciones for f in fs),
            "Pagina 104": ", ".join(str(f.pagina) for f in fs),
            "% cumplimiento periodo": p.porcentaje if p else "",
            "Total actividades contrato": p.total if p else "",
            "Campos": ",".join(campos),
        })
    act = pd.DataFrame(act_rows, columns=["Actividad", "Estado", "Alerta", "Detalle de Diferencia",
                                          "Tipo de actividad (informe)", "Tema FO-AC-104", "Pagina 104",
                                          "% cumplimiento periodo", "Total actividades contrato", "Campos"])
    orden = {"No certificada en FO-AC-104": 0, "Sobra en FO-AC-104": 1, "OK": 2}
    act = act.sort_values("Estado", key=lambda c: c.map(orden), kind="stable").reset_index(drop=True)
    det = pd.DataFrame(columns=["Actividad", "Resultado"])
    return act, det


def build_plan_report(act: pd.DataFrame, det: pd.DataFrame, info: Info104,
                      fechas: pd.DataFrame | None = None) -> bytes:
    wb = openpyxl.Workbook()
    thin = Side(style="thin", color="C7CCC1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor="2F5D5A")

    ws = wb.active
    ws.title = "Resumen"
    ws["A1"] = "Informe (plan de trabajo) vs FO-AC-104"
    ws["A1"].font = Font(name="Arial", bold=True, size=14)
    datos = [("Periodo del informe", info.periodo_txt or "—"), ("Informe mensual SST No.", info.informe or "—"),
             ("Contrato", info.contrato or "—"), ("Actividades revisadas", len(act)),
             ("Fecha de firma", info.firma_txt or "—"),
             ("Coinciden", int((act["Estado"] == "OK").sum())),
             ("Actividades del informe NO certificadas en el 104", int((act["Estado"] == "No certificada en FO-AC-104").sum())),
             ("Actividades que sobran en el 104", int((act["Estado"] == "Sobra en FO-AC-104").sum())),
             ("Fechas mal escritas en el 104", 0 if fechas is None else len(fechas))]
    for i, (k, v) in enumerate(datos, start=3):
        ws.cell(row=i, column=1, value=k).font = Font(name="Arial", size=10, bold=True)
        ws.cell(row=i, column=2, value=v).font = Font(name="Arial", size=10)
    ws.column_dimensions["A"].width = 48
    ws.column_dimensions["B"].width = 28

    def hoja(nombre, df, widths, color_col=None):
        sh = wb.create_sheet(nombre)
        sh.append(list(df.columns))
        for c in range(1, len(df.columns) + 1):
            cell = sh.cell(row=1, column=c)
            cell.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
            cell.fill = head_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        for r, row in enumerate(df.itertuples(index=False), start=2):
            sh.append(list(row))
            for c in range(1, len(df.columns) + 1):
                cell = sh.cell(row=r, column=c)
                cell.font = Font(name="Arial", size=10)
                cell.border = border
                cell.alignment = Alignment(vertical="top", wrap_text=True)
            if color_col:
                v = str(row[df.columns.get_loc(color_col)])
                fill = None if v.startswith(("OK", "✔")) else ("F1E3C6" if v.startswith("Sobra") else "F3DFD6")
                if fill:
                    for c in range(1, len(df.columns) + 1):
                        sh.cell(row=r, column=c).fill = PatternFill("solid", fgColor=fill)
        for i, w in enumerate(widths, start=1):
            sh.column_dimensions[get_column_letter(i)].width = w
        sh.freeze_panes = "A2"

    hoja("Actividades", act.drop(columns=["Campos", "% cumplimiento periodo", "Total actividades contrato"]),
         [40, 24, 40, 60, 60, 70, 10], "Estado")
    if fechas is not None:
        hoja("Fechas FO-AC-104", fechas if len(fechas) else pd.DataFrame(
            [{"Actividad": "—", "Pagina": "", "Fecha escrita": "", "Problema": "✔ Todas las fechas están bien"}]),
             [40, 8, 22, 90], "Problema")
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ----------------------------------------------------------------------
# Exportar a Excel con formato
# ----------------------------------------------------------------------

def build_excel_report(df: pd.DataFrame, total_excel: int, total_pdf: int,
                       titulo: str = "Comparación FOAC 83 y FOAC 102", nombre_b: str = "PDF",
                       falta_a: str = "Falta en PDF", falta_b: str = "Falta en Excel",
                       widths: list[int] | None = None) -> bytes:
    """Reporte con hoja Resumen + hoja Diferencias. Sirve para los dos cotejos:
    FOAC 83 vs PDF FOAC 102 (valores por defecto) y FOAC 83 vs Trazabilidad."""
    df = df.drop(columns=["Nombre Excel", "Nombre PDF", "Campos", "Nota cargo"], errors="ignore")
    wb = openpyxl.Workbook()

    ws_r = wb.active
    ws_r.title = "Resumen"
    ws_r["A1"] = titulo
    ws_r["A1"].font = Font(name="Arial", bold=True, size=14)
    faltan_pdf = int((df["Estado"] == falta_a).sum()) if not df.empty else 0
    faltan_excel = int((df["Estado"] == falta_b).sum()) if not df.empty else 0
    distintos = int((df["Estado"] == "Datos No Coinciden").sum()) if not df.empty else 0
    coinciden = total_excel - faltan_pdf - distintos
    for i, (label, val) in enumerate([
        ("Total registros en Excel", total_excel),
        (f"Total registros en {nombre_b}", total_pdf),
        ("Registros que coinciden", coinciden),
        ("Datos no coinciden", distintos),
        (falta_a.replace("Falta", "Faltan"), faltan_pdf),
        (falta_b.replace("Falta", "Faltan"), faltan_excel),
    ], start=3):
        ws_r.cell(row=i, column=1, value=label).font = Font(name="Arial", size=10)
        ws_r.cell(row=i, column=2, value=val).font = Font(name="Arial", size=10)
    row_obs = 3 + 6
    if df.empty:
        ws_r.cell(row=row_obs, column=1, value="✅ SIN OBSERVACIONES").font = Font(
            name="Arial", bold=True, size=12, color="1E7E34"
        )
        ws_r.cell(row=row_obs, column=1).fill = PatternFill("solid", fgColor="D8F0DC")
    ws_r.column_dimensions["A"].width = 30
    ws_r.column_dimensions["B"].width = 16

    ws = wb.create_sheet("Diferencias")
    headers = list(df.columns)
    ws.append(headers)
    header_fill = PatternFill("solid", fgColor="2F5D5A")
    thin = Side(style="thin", color="C7CCC1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    for c in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 28

    status_fill = {
        falta_a: PatternFill("solid", fgColor="F1E3C6"),
        falta_b: PatternFill("solid", fgColor="F1E3C6"),
        "Datos No Coinciden": PatternFill("solid", fgColor="F3DFD6"),
    }
    # Colores propios para la columna Alerta, según el emoji con el que
    # empieza (🔴 cédula, 🟠 tipo de vinculación, 🟣 empleador, ⚫ faltante).
    alerta_fill = {
        "🔴": PatternFill("solid", fgColor="F5C6CB"),
        "🟠": PatternFill("solid", fgColor="FBE1B8"),
        "🟣": PatternFill("solid", fgColor="E3CBEF"),
        "⚫": PatternFill("solid", fgColor="D9D9D9"),
        "🔵": PatternFill("solid", fgColor="CFE2FF"),
        "🟡": PatternFill("solid", fgColor="FFF3B0"),
        "🟤": PatternFill("solid", fgColor="E8D8CC"),
    }
    alerta_col = headers.index("Alerta") + 1 if "Alerta" in headers else None
    for r_idx, row in enumerate(df.itertuples(index=False), start=2):
        ws.append(list(row))
        fill = status_fill.get(row.Estado)
        for c in range(1, len(headers) + 1):
            cell = ws.cell(row=r_idx, column=c)
            cell.font = Font(name="Arial", size=10)
            cell.border = border
            cell.alignment = Alignment(vertical="center", wrap_text=True)
            if fill:
                cell.fill = fill
        if alerta_col:
            cell = ws.cell(row=r_idx, column=alerta_col)
            cell.font = Font(name="Arial", bold=True, size=10)
            emoji = str(row.Alerta)[:1]
            if emoji in alerta_fill:
                cell.fill = alerta_fill[emoji]

    widths = widths or [14, 26, 16, 30, 55, 24, 24, 12, 12, 14, 14, 24, 24, 20]
    for i, w in enumerate(widths[:len(headers)], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ----------------------------------------------------------------------
# Reporte Excel "claro": ficha por persona, FOAC 83 vs documento, con colores
# ----------------------------------------------------------------------
# Pensado para que cualquiera lo entienda sin explicación: cada persona con
# problemas tiene su ficha con lo que dice el FOAC 83, lo que dice el otro
# documento y un ✔ SÍ (verde) / ✖ NO (rojo) / ⚠ REVISAR (amarillo) por dato.

_RC = {  # nivel: (texto, relleno, color de letra)
    "ok": ("✔ SÍ", "D8F0DC", "1E6B3A"),
    "bad": ("✖ NO", "F8D3CF", "9B2C22"),
    "warn": ("⚠ REVISAR", "FFF0C2", "8A6420"),
    "info": ("", "F4F6F9", "475569"),
}


def _rc_estilos():
    thin = Side(style="thin", color="C9D1DB")
    return (Border(left=thin, right=thin, top=thin, bottom=thin),
            lambda c: PatternFill("solid", fgColor=c),
            lambda **k: Alignment(vertical="center", wrap_text=True, **k))


def _rc_bloque_resumen(ws, r: int, sec: dict, hoja_fichas: str) -> int:
    """Escribe en la hoja Resumen el bloque de una revisión (letrero, totales y
    lista de personas con enlace a su ficha). Devuelve la siguiente fila libre."""
    borde, fill, A = _rc_estilos()
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    c = ws.cell(row=r, column=2, value=sec["titulo"])
    c.font, c.fill, c.alignment = Font(name="Arial", bold=True, size=14, color="FFFFFF"), fill("1D4E89"), A()
    ws.row_dimensions[r].height = 28
    r += 1
    fichas = sec["fichas"]
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
    c = ws.cell(row=r, column=2, value=(f"🚨 HAY {len(fichas)} OBSERVACIÓN(ES) PARA REVISAR" if fichas
                                        else "✅ TODO ESTÁ BIEN: NO HAY NADA QUE REVISAR"))
    c.font = Font(name="Arial", bold=True, size=13, color="FFFFFF")
    c.fill = fill("C0392B" if fichas else "2E8B57")
    c.alignment = A(horizontal="center")
    ws.row_dimensions[r].height = 30
    r += 1
    for etq, val, nivel in sec["resumen"]:
        _, f, fc = _RC.get(nivel, _RC["info"])
        a, b = ws.cell(row=r, column=2, value=etq), ws.cell(row=r, column=3, value=val)
        a.font, b.font = Font(name="Arial", size=11), Font(name="Arial", bold=True, size=13, color=fc)
        for x in (a, b):
            x.fill, x.border, x.alignment = fill(f), borde, A()
        b.alignment = A(horizontal="center")
        ws.row_dimensions[r].height = 22
        r += 1
    for n in sec.get("notas") or []:
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        ws.cell(row=r, column=2, value=n).font = Font(name="Arial", italic=True, size=9, color="475569")
        ws.cell(row=r, column=2).alignment = A()
        ws.row_dimensions[r].height = max(16, 13 * (1 + len(n) // 110))
        r += 1
    if sec.get("anclas"):
        r += 1
        ws.cell(row=r, column=2, value=f"Observaciones (clic en el nombre para ir a la hoja \"{hoja_fichas}\")").font = \
            Font(name="Arial", bold=True, size=11)
        r += 1
        for j, h in ((2, "Persona"), (3, "Cédula"), (4, "Qué pasa")):
            c = ws.cell(row=r, column=j, value=h)
            c.font, c.fill, c.border = Font(name="Arial", bold=True, color="1D4E89"), fill("E8F0FA"), borde
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
        r += 1
        for fi, fila in sec["anclas"]:
            _, f, fc = _RC.get(fi.get("nivel", "bad"), _RC["bad"])
            c = ws.cell(row=r, column=2, value=fi["nombre"])
            c.hyperlink = f"#'{hoja_fichas}'!A{fila}"
            c.font = Font(name="Arial", size=10, color="1D4E89", underline="single")
            ws.cell(row=r, column=3, value=fi.get("cedula", ""))
            ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=5)
            q = ws.cell(row=r, column=4, value=fi["resultado"])
            q.font, q.fill = Font(name="Arial", size=10, color=fc), fill(f)
            for j in (2, 3, 4, 5):
                ws.cell(row=r, column=j).border = borde
                ws.cell(row=r, column=j).alignment = A()
            ws.row_dimensions[r].height = max(18, 14 * (1 + len(fi["resultado"]) // 60))
            r += 1
    return r + 2


def _rc_hoja_fichas(wb, nombre_hoja: str, sec: dict):
    """Hoja con una ficha por persona: Dato | FOAC 83 | documento | ¿Es igual? | Explicación."""
    borde, fill, A = _rc_estilos()
    doc_b = sec["doc_b"]
    wf = wb.create_sheet(nombre_hoja[:31])
    wf.sheet_view.showGridLines = False
    for col, w in zip("ABCDE", [30, 40, 40, 14, 50]):
        wf.column_dimensions[col].width = w
    wf["A1"] = sec["titulo"]
    wf["A1"].font = Font(name="Arial", bold=True, size=16, color="1D4E89")
    wf["A2"] = ("Una ficha por persona. Verde ✔ = igual · Rojo ✖ = no es igual, hay que corregir · "
                "Amarillo ⚠ = revisar con cuidado")
    wf["A2"].font = Font(name="Arial", size=10, color="475569")
    fr = 4
    anclas = []
    if not sec["fichas"]:
        wf.cell(row=fr, column=1, value="✅ No hay observaciones: todo coincide.").font = \
            Font(name="Arial", bold=True, size=13, color="2E8B57")
    for fi in sec["fichas"]:
        anclas.append((fi, fr))
        wf.merge_cells(start_row=fr, start_column=1, end_row=fr, end_column=5)
        c = wf.cell(row=fr, column=1, value=f"👤 {fi['nombre']}    ·    {fi.get('sub', '')}")
        c.font, c.fill, c.alignment = Font(name="Arial", bold=True, size=13, color="FFFFFF"), fill("1D4E89"), A()
        wf.row_dimensions[fr].height = 26
        fr += 1
        _, f, fc = _RC.get(fi.get("nivel", "bad"), _RC["bad"])
        wf.merge_cells(start_row=fr, start_column=1, end_row=fr, end_column=5)
        c = wf.cell(row=fr, column=1, value=fi["resultado"])
        c.font, c.fill, c.alignment = Font(name="Arial", bold=True, size=11, color=fc), fill(f), A()
        wf.row_dimensions[fr].height = 22
        fr += 1
        if fi.get("mensaje"):
            wf.merge_cells(start_row=fr, start_column=1, end_row=fr, end_column=5)
            c = wf.cell(row=fr, column=1, value=fi["mensaje"])
            c.font, c.alignment = Font(name="Arial", size=11), A()
            wf.row_dimensions[fr].height = max(20, 15 * (1 + len(fi["mensaje"]) // 120))
            fr += 1
        if fi.get("filas"):
            for j, h in enumerate(["Dato", "📊 Lo que dice el FOAC 83", f"📄 Lo que dice {doc_b}", "¿Es igual?", "Explicación"], 1):
                c = wf.cell(row=fr, column=j, value=h)
                c.font, c.fill, c.alignment, c.border = (Font(name="Arial", bold=True, size=10, color="1D4E89"),
                                                         fill("E8F0FA"), A(horizontal="center"), borde)
            fr += 1
            for dato, va, vb, nivel, nota in fi["filas"]:
                t, f, fc = _RC.get(nivel, _RC["info"])
                vals = [dato, va if str(va or "").strip() else "—", vb if str(vb or "").strip() else "—", t, nota or ""]
                for j, v_ in enumerate(vals, 1):
                    c = wf.cell(row=fr, column=j, value=str(v_))
                    c.border, c.alignment = borde, A(horizontal="center" if j == 4 else None)
                    c.font = Font(name="Arial", size=10, bold=(j in (1, 4)),
                                  color=fc if (j == 4 or nivel == "bad") else "1F2937")
                    if nivel in ("bad", "warn") or j == 4:
                        c.fill = fill(f)
                largo = max(len(str(vals[1])) // 34, len(str(vals[2])) // 34, len(str(vals[4])) // 42)
                wf.row_dimensions[fr].height = max(18, 14 * (1 + largo))
                fr += 1
        fr += 2
    wf.freeze_panes = "A4"
    return anclas


def _rc_hoja_tabla(wb, nombre_hoja: str, df: pd.DataFrame):
    borde, fill, A = _rc_estilos()
    wt = wb.create_sheet(nombre_hoja[:31])
    wt.append(list(df.columns))
    for j in range(1, len(df.columns) + 1):
        c = wt.cell(row=1, column=j)
        c.font, c.fill, c.alignment, c.border = Font(name="Arial", bold=True, color="FFFFFF"), fill("1D4E89"), A(horizontal="center"), borde
    for row in df.itertuples(index=False):
        wt.append(["" if (isinstance(x, float) and pd.isna(x)) else x for x in row])
    for row in wt.iter_rows(min_row=2):
        txt = " ".join(str(c.value or "") for c in row)
        nivel = "bad" if re.search(r"NO COINCIDE|✖|Falta|ERROR|❌", txt) else "warn" if re.search(r"Revisar|ALERTA|⚠", txt) else None
        for c in row:
            c.font, c.border, c.alignment = Font(name="Arial", size=10), borde, A()
            if nivel:
                c.fill = fill(_RC[nivel][1])
    for j, col in enumerate(df.columns, 1):
        largo = max([len(str(col))] + [len(str(x)) for x in df.iloc[:, j - 1].head(300)])
        wt.column_dimensions[get_column_letter(j)].width = min(max(12, largo + 2), 60)
    wt.freeze_panes = "A2"
    if len(df.columns):
        wt.auto_filter.ref = wt.dimensions


def build_reporte_claro(secciones: list[dict], titulo: str = "Revisión del informe mensual SST",
                        datos_generales: list[tuple] | None = None, verif: dict | None = None) -> bytes:
    """Un solo Excel con una hoja de Resumen y, POR CADA revisión, su propia hoja de
    observaciones (fichas) y su hoja de tabla completa. Cada sección es un dict con
    titulo, hoja, doc_b, resumen [(etiqueta, valor, nivel)], fichas, tablas [(hoja, df)], notas."""
    borde, fill, A = _rc_estilos()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resumen"
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 3
    for col, w in zip("BCDE", [46, 18, 40, 30]):
        ws.column_dimensions[col].width = w
    ws["B2"] = titulo
    ws["B2"].font = Font(name="Arial", bold=True, size=18, color="1D4E89")
    ws["B3"] = "Compara lo que dice el FOAC 83 con cada documento. Cada revisión tiene su propia hoja de observaciones."
    ws["B3"].font = Font(name="Arial", size=11, color="475569")
    r = 5
    for etq, val in datos_generales or []:
        ws.cell(row=r, column=2, value=etq).font = Font(name="Arial", bold=True, size=10)
        ws.cell(row=r, column=3, value=val).font = Font(name="Arial", size=10)
        r += 1
    r += 1 if datos_generales else 0
    ws.cell(row=r, column=2, value="¿Cómo leer este reporte?").font = Font(name="Arial", bold=True, size=12)
    r += 1
    for nivel, expl in (("ok", "El dato es igual en los dos documentos. Está bien."),
                        ("bad", "El dato NO es igual. Hay que corregirlo."),
                        ("warn", "Puede estar bien, pero hay que mirarlo con cuidado.")):
        t, f, fc = _RC[nivel]
        c = ws.cell(row=r, column=2, value=t)
        c.font, c.fill, c.alignment, c.border = Font(name="Arial", bold=True, size=12, color=fc), fill(f), A(horizontal="center"), borde
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=5)
        ws.cell(row=r, column=3, value=expl).font = Font(name="Arial", size=11)
        ws.cell(row=r, column=3).alignment = A()
        r += 1
    r += 1
    # Verificación de número de informe y periodo (si se digitaron)
    if verif is not None and len(verif["df"]):
        dfv = verif["df"]
        malos = int(dfv["Resultado"].str.startswith("✖").sum())
        dudas = int(dfv["Resultado"].str.startswith("⚠").sum())
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        c = ws.cell(row=r, column=2, value="Número de informe y periodo")
        c.font, c.fill, c.alignment = Font(name="Arial", bold=True, size=14, color="FFFFFF"), fill("1D4E89"), A()
        ws.row_dimensions[r].height = 28
        r += 1
        num = re.sub(r"\D", "", str(verif.get("numero") or "")) or "0"
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        c = ws.cell(row=r, column=2, value=(f"Debe decir: Informe {int(num):02d} · periodo "
                                           f"{verif['desde'].strftime('%d/%m/%Y')} al {verif['hasta'].strftime('%d/%m/%Y')}"))
        c.font, c.alignment = Font(name="Arial", size=11, bold=True), A()
        r += 1
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=5)
        c = ws.cell(row=r, column=2, value=(f"🚨 {malos} DOCUMENTO(S) NO COINCIDEN" + (f" · {dudas} PARA REVISAR" if dudas else "")
                                            if (malos or dudas) else f"✅ TODOS COINCIDEN ({len(dfv)} documentos)")
                    + "  →  ver hoja \"Informe y periodo\"")
        c.font = Font(name="Arial", bold=True, size=12, color="FFFFFF", underline="single")
        c.fill = fill("C0392B" if (malos or dudas) else "2E8B57")
        c.alignment = A(horizontal="center")
        c.hyperlink = "#'Informe y periodo'!A1"
        ws.row_dimensions[r].height = 28
        r += 3
    # Hojas de observaciones primero (para saber en qué fila queda cada ficha)
    for sec in secciones:
        sec["anclas"] = _rc_hoja_fichas(wb, sec["hoja"], sec)
    for sec in secciones:
        r = _rc_bloque_resumen(ws, r, sec, sec["hoja"][:31])
    if verif is not None and len(verif["df"]):
        _rc_hoja_tabla(wb, "Informe y periodo", verif["df"])
        wb.move_sheet("Informe y periodo", offset=-(len(wb.sheetnames) - 2))
    for sec in secciones:
        for hoja, df in sec.get("tablas") or []:
            _rc_hoja_tabla(wb, hoja, df)
    tablas_hojas = {h[:31] for sec in secciones for h, _ in (sec.get("tablas") or [])} | {"Informe y periodo"}
    for hoja in wb.worksheets:
        hoja.page_setup.orientation = "portrait" if hoja.title == "Resumen" else "landscape"
        if hoja.title in tablas_hojas:
            continue  # las tablas completas son para filtrar en Excel, no se ajustan a una página
        hoja.sheet_properties.pageSetUpPr.fitToPage = True
        hoja.page_setup.fitToWidth = 1
        hoja.page_setup.fitToHeight = 0
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def seccion_102(df: pd.DataFrame, total_excel: int, total_pdf: int, leidos=None) -> dict:
    """Datos de la revisión FOAC 83 vs FOAC 102 para el reporte claro."""
    campos = [("cedula", "Cédula", "Cedula Excel", "Cedula PDF"), ("nombre", "Nombre", "Nombre Excel", "Nombre PDF"),
              ("cargo", "Cargo", "Cargo Excel", "Cargo PDF"), ("tipo", "Tipo de vinculación", "Tipo Excel", "Tipo PDF"),
              ("empresa", "Empresa", "Empresa Excel", "Empresa PDF")]
    fichas = []
    for _, r in df.iterrows():
        ced = r["Cedula"]
        if r["Estado"] == "Falta en PDF":
            fichas.append({
                "nombre": r["Nombre"], "cedula": ced, "sub": f"C.C. {ced}", "nivel": "bad",
                "resultado": "✖ Está en el FOAC 83, pero NO aparece en ningún FOAC 102 (no está certificado).",
                "filas": [("¿Aparece en el documento?", "✔ Sí, está reportado", "✖ No aparece en ningún FOAC 102", "bad",
                           "Falta la certificación de pago de esta persona.")] +
                         [(lbl, r[a], "", "info", "") for k, lbl, a, b in campos if k != "nombre"],
            })
        elif r["Estado"] == "Falta en Excel":
            fichas.append({
                "nombre": r["Nombre"], "cedula": ced, "sub": f"C.C. {ced} · archivo: {r['Fuente PDF']}", "nivel": "bad",
                "resultado": "✖ Está certificado en el FOAC 102, pero NO aparece en el FOAC 83.",
                "filas": [("¿Aparece en el documento?", "✖ No aparece en el FOAC 83", "✔ Sí, está certificado", "bad",
                           "El FOAC 83 debería reportar a esta persona.")] +
                         [(lbl, "", r[b], "info", "") for k, lbl, a, b in campos if k != "nombre"],
            })
        else:
            malos = [c for c in str(r["Campos"]).split(",") if c]
            nota_aprox = ("Cruce aproximado: la cédula no es idéntica; verificar que sea la misma persona."
                          if "Cruce aproximado" in str(r["Detalle de Diferencia"]) else "")
            if "inactivo" in malos:
                nota_aprox = ("La persona está como INACTIVA en el FOAC 83, pero aparece certificada en el FOAC 102: "
                              "si trabajó en el periodo debe reportarse como activa; si no, sobra en el PDF. "
                              + nota_aprox).strip()
            fichas.append({
                "nombre": r["Nombre"], "cedula": ced, "sub": f"C.C. {ced} · archivo: {r['Fuente PDF']}", "nivel": "bad",
                "resultado": ("✖ Inactivo en el FOAC 83 pero certificado en el FOAC 102. " if "inactivo" in malos else "")
                             + (f"✖ {len([m for m in malos if m != 'inactivo'])} dato(s) no son iguales: "
                                + ", ".join(lbl for k, lbl, a, b in campos if k in malos) + "."
                                if [m for m in malos if m != "inactivo"] else ""),
                "mensaje": nota_aprox,
                "filas": [(lbl, r[a], r[b], "bad" if k in malos else "ok",
                           ((r.get("Nota cargo") or "Este dato no es igual en los dos documentos.") if k == "cargo"
                            else "Este dato no es igual en los dos documentos.") if k in malos else "")
                          for k, lbl, a, b in campos],
            })
    faltan_pdf = int((df["Estado"] == "Falta en PDF").sum())
    faltan_xl = int((df["Estado"] == "Falta en Excel").sum())
    distintos = int((df["Estado"] == "Datos No Coinciden").sum())
    coinciden = max(total_excel - faltan_pdf - distintos, 0)
    resumen = [("Personas en el FOAC 83", total_excel, "info"), ("Personas en los FOAC 102", total_pdf, "info"),
               ("✔ Personas con todo igual", coinciden, "ok"),
               ("✖ Personas con datos diferentes", distintos, "bad" if distintos else "ok"),
               ("✖ Están en el FOAC 83 pero no en el 102", faltan_pdf, "bad" if faltan_pdf else "ok"),
               ("✖ Están en el 102 pero no en el FOAC 83", faltan_xl, "bad" if faltan_xl else "ok")]
    notas = []
    if leidos:
        notas.append("Archivos FOAC 102 revisados: " + "; ".join(
            f"{a} ({'no se pudo leer' if n is None else str(n) + ' personas'})" for a, n in leidos))
    tabla = df.drop(columns=["Campos", "Nombre Excel", "Nombre PDF", "Nota cargo"], errors="ignore")
    return {"titulo": "FOAC 83 vs FOAC 102 (certificaciones de pago)", "hoja": "FOAC 83 vs FOAC 102",
            "doc_b": "el FOAC 102", "resumen": resumen, "fichas": fichas,
            "tablas": [("Tabla FOAC 102", tabla)], "notas": notas}


PYS_ETIQUETAS = {  # nombres sencillos para cada dato del paz y salvo / carta
    "nombre": "Nombre", "cedula": "Cédula", "cargo": "Cargo", "inicio": "Fecha de ingreso",
    "fin": "Fecha de retiro", "empresa": "Empresa", "asunto": "Tipo de vinculación / asunto",
}
PYS_DOC = {"FO-AC-101": "Paz y salvo (FO-AC-101)", "FO-AC-103": "Carta de continuidad (FO-AC-103)"}


def seccion_paz_y_salvos(v, res: dict, fo83: dict | None) -> dict:
    """Datos de la revisión FOAC 83 vs paz y salvos (FO-AC-101) / cartas (FO-AC-103),
    con la MISMA estructura que el reporte del 102: fichas por persona y una tabla
    completa con una fila por persona y las columnas FOAC 83 / certificado lado a lado."""
    niv = {"ERROR": "bad", "ALERTA": "warn", "OK": "ok"}
    docs, faltantes = res["docs"], res["faltantes"]
    cats = list(PYS_ETIQUETAS)
    fichas, tabla = [], []
    for d in docs:
        if d.estado == v.OK:
            continue
        nombre = d.nombre_firma or d.nombre or "(sin nombre)"
        documento = PYS_DOC.get(d.formato, d.formato or "Certificado")
        comp = v.filas_comparacion(d)
        filas = [(PYS_ETIQUETAS.get(f["cat"], f["dato"]), f["excel"], f["pdf"], niv.get(f["nivel"], "info"),
                  (f["nota"] or "Este dato no es igual en los dos documentos.") if f["nivel"] == "ERROR"
                  else (f["nota"] or "Revisar con cuidado.") if f["nivel"] == "ALERTA" else "")
                 for f in comp]
        otras = v.otras_observaciones(d)
        filas += [("Otra observación", "", h[2], "bad" if h[0] == v.ERROR else "warn", "") for h in otras]
        malos = [x[0] for x in filas if x[3] == "bad"]
        revisar = [x[0] for x in filas if x[3] == "warn"]
        mensaje = ""
        if not comp:
            mensaje = "No se pudo comparar con el FOAC 83: " + " ".join(
                h[2] for h in d.hallazgos if v.categoria(h[1]) in ("falta_excel", "seccion"))
        partes = []
        if malos:
            partes.append(f"✖ {len(malos)} dato(s) no son iguales: " + ", ".join(malos))
        if revisar:
            partes.append(f"⚠ {len(revisar)} para revisar: " + ", ".join(revisar))
        resultado = (" · ".join(partes) + ".") if partes else "✖ No se pudo comparar con el FOAC 83."
        fichas.append({
            "nombre": nombre, "cedula": d.cedula_raw,
            "sub": f"C.C. {d.cedula_raw} · {documento} · archivo: {d.archivo} · pág. {d.pagina}",
            "nivel": "bad" if (malos or mensaje) else "warn",
            "resultado": resultado, "mensaje": mensaje, "filas": filas,
        })
        # Fila de la tabla completa (igual que en el 102: una fila por persona)
        porcat = {f["cat"]: f for f in comp}
        fila = {"Cedula": d.cedula, "Nombre": nombre, "Documento": documento,
                "Estado": ("No se pudo cruzar con FOAC 83" if not comp else
                           "Datos No Coinciden" if malos else "Revisar"),
                "Alerta": "\n".join([f"✖ {m.upper()} NO COINCIDE" for m in malos if m != "Otra observación"] +
                                    [f"⚠ {r.upper()} REVISAR" for r in revisar if r != "Otra observación"] +
                                    ([f"🔵 OTRAS OBSERVACIONES ({len(otras)})"] if otras else [])) or "✖ NO SE PUDO CRUZAR",
                "Detalle de Diferencia": " | ".join([x[4] and f"{x[0]}: {x[4]}" or x[0] for x in filas
                                                      if x[3] in ("bad", "warn") and x[0] != "Otra observación"] +
                                                     [h[2] for h in otras] + ([mensaje] if mensaje else []))}
        for c in cats:
            f = porcat.get(c)
            fila[f"{PYS_ETIQUETAS[c]} FOAC 83"] = f["excel"] if f else ""
            fila[f"{PYS_ETIQUETAS[c]} certificado"] = f["pdf"] if f else ""
        fila.update({"Archivo": d.archivo, "Pagina": d.pagina})
        tabla.append(fila)
    for x in faltantes:
        fichas.append({
            "nombre": x["nombre"], "cedula": x["cedula"], "sub": f"C.C. {x['cedula']}", "nivel": "bad",
            "resultado": f"✖ Está en {x['seccion']} del FOAC 83, pero NO hay paz y salvo ni carta de continuidad.",
            "mensaje": ("La persona sí entregó otro certificado, pero ninguno corresponde a este cargo o periodo."
                        if x.get("entrego_otro") else ""),
            "filas": [("¿Hay paz y salvo o carta?", "✔ Sí, está en " + x["seccion"], "✖ No se encontró en los PDF", "bad",
                       "Falta el paz y salvo o la carta de continuidad."),
                      ("Cargo", x["cargo"], "", "info", ""),
                      ("Tipo de vinculación / riesgo", f"{x['tipo']} · riesgo {x['clase']}", "", "info", ""),
                      ("Fecha de ingreso", v.fmt(x["ingreso"]), "", "info", ""),
                      ("Fecha de retiro", v.fmt(x["retiro"]), "", "info", ""),
                      ("Empresa", x["empresa"], "", "info", "")],
        })
        fila = {"Cedula": x["cedula"], "Nombre": x["nombre"], "Documento": "—",
                "Estado": "Falta paz y salvo / carta", "Alerta": "⚫ REGISTRO FALTANTE (FALTA PAZ Y SALVO O CARTA)",
                "Detalle de Diferencia": f"Está en {x['seccion']} del FOAC 83 pero no hay paz y salvo ni carta de continuidad."}
        datos83 = {"nombre": x["nombre"], "cedula": x["cedula"], "cargo": x["cargo"], "inicio": v.fmt(x["ingreso"]),
                   "fin": v.fmt(x["retiro"]), "empresa": x["empresa"], "asunto": f"{x['tipo']} · riesgo {x['clase']}"}
        for c in cats:
            fila[f"{PYS_ETIQUETAS[c]} FOAC 83"] = datos83.get(c, "")
            fila[f"{PYS_ETIQUETAS[c]} certificado"] = ""
        fila.update({"Archivo": "", "Pagina": ""})
        tabla.append(fila)

    con_problemas = [d for d in docs if d.estado != v.OK]
    n_retiros = len([x for x in fo83["filas"] if "RETIRO" in x["seccion"]]) if fo83 else 0
    resumen = [("Certificados revisados (paz y salvos y cartas)", len(docs), "info"),
               ("✔ Certificados con todo igual", len(docs) - len(con_problemas), "ok"),
               ("✖ Certificados con datos diferentes",
                sum(1 for f in fichas if f["nivel"] == "bad" and "NO hay paz" not in f["resultado"]),
                "bad" if con_problemas else "ok"),
               ("⚠ Certificados para revisar con cuidado", sum(1 for f in fichas if f["nivel"] == "warn"), "warn")]
    if fo83:
        resumen += [("Personas en RETIRO en el FOAC 83", n_retiros, "info"),
                    ("✖ Retiros sin paz y salvo ni carta", len(faltantes), "bad" if faltantes else "ok")]
    notas = [] if fo83 else ["No se cargó el FOAC 83: solo se revisó cada documento por dentro, sin comparar."]
    archivos = sorted({d.archivo for d in docs})
    if archivos:
        notas.append(f"Archivos revisados ({len(archivos)}): " + "; ".join(archivos))
    columnas = (["Cedula", "Nombre", "Documento", "Estado", "Alerta", "Detalle de Diferencia"] +
                [f"{PYS_ETIQUETAS[c]} {lado}" for c in cats for lado in ("FOAC 83", "certificado")] +
                ["Archivo", "Pagina"])
    return {"titulo": "FOAC 83 vs Paz y salvos / cartas de continuidad", "hoja": "FOAC 83 vs Paz y salvos",
            "doc_b": "el paz y salvo / carta", "resumen": resumen, "fichas": fichas,
            "tablas": [("Tabla paz y salvos", pd.DataFrame(tabla, columns=columnas))], "notas": notas}


def reporte_claro_102(df: pd.DataFrame, total_excel: int, total_pdf: int, leidos=None) -> bytes:
    return build_reporte_claro([seccion_102(df, total_excel, total_pdf, leidos)],
                               titulo="Comparación FOAC 83 y FOAC 102")


def reporte_claro_paz_y_salvos(v, res: dict, fo83: dict | None) -> bytes:
    return build_reporte_claro([seccion_paz_y_salvos(v, res, fo83)],
                               titulo="Paz y salvos y cartas de continuidad vs FOAC 83")


# ----------------------------------------------------------------------
# Verificación del número de informe y del periodo (FOAC 83, FOAC 102, FO-AC-104)
# ----------------------------------------------------------------------
# Revisión APARTE: no toca la comparación de personas del 102. Se digitan el
# número de informe y el periodo, y se verifica que cada documento diga lo mismo.

def _buscar_numero_informe(texto: str) -> str:
    t = normalize_text(texto)
    m = re.search(r"INFORME\s+(?:MENSUAL\s+)?(?:(?:DE\s+)?SST\s+)?(?:N[O°º]|NUMERO|#)\.?\s*:?\s*(\d{1,3})\b", t)
    return m.group(1) if m else ""


def _buscar_periodo(texto: str) -> tuple:
    """Periodo escrito en el texto: 'periodo del 11 de Agosto de 2026 al 10 de
    Septiembre del 2026', 'comprendido entre el ... y el ...' o con fechas
    numéricas 'del 11/08/2026 al 10/09/2026'. Devuelve (desde, hasta, texto)."""
    ini, fin, txt = _parse_periodo(texto)
    if ini and fin:
        return ini, fin, txt
    t = normalize_text(texto)
    m = re.search(r"ENTRE\s+EL\s+(\d{1,2})\s+DE\s+([A-Z]+)(?:\s+DE[L]?\s+(\d{4}))?\s+(?:Y|AL)\s+EL\s+(\d{1,2})\s+DE\s+([A-Z]+)\s+DE[L]?\s+(\d{4})", t)
    if m and m.group(2) in _MESES and m.group(5) in _MESES:
        y1 = m.group(3) or m.group(6)
        ini = _fecha(m.group(1), _MESES[m.group(2)], y1)
        fin = _fecha(m.group(4), _MESES[m.group(5)], m.group(6))
        return ini, fin, f"{_fmt_fecha(ini)} al {_fmt_fecha(fin)}"
    m = re.search(r"PERIODO\D{0,25}?" + _RE_FECHA + r"\s*(?:AL|A|HASTA|-|Y)\s*(?:EL\s+)?" + _RE_FECHA, t)
    if m:
        ini, fin = _fecha(*m.group(1, 2, 3)), _fecha(*m.group(4, 5, 6))
        return ini, fin, f"{_fmt_fecha(ini)} al {_fmt_fecha(fin)}"
    return None, None, ""


def _a_fecha(v):
    import datetime as _dt
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    m = re.search(_RE_FECHA, str(v or ""))
    return _fecha(*m.groups()) if m else None


def _periodo_foac83(file_bytes: bytes) -> tuple:
    """Lee del encabezado del FO-AC-83 'PERIODO INFORME · DESDE ... HASTA ...'
    y, si lo trae, el número de informe. Devuelve (desde, hasta, numero)."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.worksheets[0]
    desde = hasta = None
    numero = ""
    for r in range(1, min(ws.max_row, 40) + 1):
        fila = [(c, ws.cell(r, c).value) for c in range(1, min(ws.max_column, 80) + 1)
                if ws.cell(r, c).value not in (None, "")]
        for k, (c, v) in enumerate(fila):
            n = normalize_text(v)
            sig = fila[k + 1][1] if k + 1 < len(fila) else None
            if n == "DESDE" and desde is None:
                desde = _a_fecha(sig)
            elif n == "HASTA" and hasta is None:
                hasta = _a_fecha(sig)
            elif not numero and re.search(r"\bINFORME\b", n) and re.search(r"\b(N[O°º]|NUMERO)\b", n):
                numero = _buscar_numero_informe(n) or (str(sig).strip() if sig and re.fullmatch(r"\d{1,3}", str(sig).strip()) else "")
    return desde, hasta, numero


def _certificados_102(nombre: str, data: bytes) -> list[dict]:
    """Un registro por certificado dentro del PDF (un PDF unido trae varios):
    página donde empieza, empresa, número de informe y periodo que dice."""
    certs = []
    with pdfplumber.open(io.BytesIO(data)) as pdf:
        for pn, page in enumerate(pdf.pages, start=1):
            texto = page.extract_text() or ""
            t = normalize_text(texto)
            empieza = bool(re.search(r"\bYO\s+[A-Z].{3,90}?IDENTIFICAD", t)) or "CERTIFICO" in t
            tiene_frase = bool(re.search(r"INFORME\s+MENSUAL", t)) or "COMPRENDE EL PERIODO" in t
            if not (empieza or tiene_frase):
                continue
            ini, fin, txt = _buscar_periodo(texto)
            certs.append({"archivo": nombre, "pagina": pn, "empresa": _extraer_empresa_certificante(texto),
                          "numero": _buscar_numero_informe(texto), "desde": ini, "hasta": fin})
    return certs


def revisar_informe_periodo(numero: str, desde, hasta, foac83: bytes | None,
                            pdfs102: list[tuple] | None, pdf104: bytes | None) -> pd.DataFrame:
    """Compara el número de informe y el periodo digitados contra lo que dice cada documento."""
    numero = re.sub(r"\D", "", str(numero or ""))
    esperado_txt = f"{_fmt_fecha(desde)} al {_fmt_fecha(hasta)}"
    filas = []

    def fila(doc, archivo, pagina, empresa, num_doc, ini, fin, revisa_numero=True, nota=""):
        problemas, revisar = [], []
        if revisa_numero:
            if not num_doc:
                revisar.append("no encontré el número de informe")
            elif numero and int(num_doc) != int(numero):
                problemas.append(f"el número de informe dice {num_doc} y debe ser {int(numero):02d}")
        if not ini or not fin:
            revisar.append("no encontré el periodo")
        else:
            if desde and ini != desde:
                problemas.append(f"el periodo empieza el {_fmt_fecha(ini)} y debe empezar el {_fmt_fecha(desde)}")
            if hasta and fin != hasta:
                problemas.append(f"el periodo termina el {_fmt_fecha(fin)} y debe terminar el {_fmt_fecha(hasta)}")
        if nota:
            revisar.append(nota)
        if problemas:
            res = "✖ NO COINCIDE: " + "; ".join(problemas) + ("; " + "; ".join(revisar) if revisar else "")
        elif revisar:
            res = "⚠ REVISAR: " + "; ".join(revisar)
        else:
            res = "✔ Coincide"
        filas.append({"Documento": doc, "Archivo": archivo, "Página": pagina, "Empresa": empresa,
                      "Nº informe que dice": (f"{int(num_doc):02d}" if num_doc else ("no aplica" if not revisa_numero else "—")),
                      "Periodo que dice": (f"{_fmt_fecha(ini)} al {_fmt_fecha(fin)}" if ini and fin else "—"),
                      "Debe decir": (f"Informe {int(numero):02d} · " if numero else "") + esperado_txt,
                      "Resultado": res})

    if foac83:
        try:
            d, h, n = _periodo_foac83(foac83)
            fila("FOAC 83", "Excel FOAC 83", "", "", n, d, h, revisa_numero=bool(n),
                 nota="" if n else "")
            if not n:
                filas[-1]["Nº informe que dice"] = "el formato no lo trae"
        except Exception as e:  # noqa: BLE001
            filas.append({"Documento": "FOAC 83", "Archivo": "Excel FOAC 83", "Página": "", "Empresa": "",
                          "Nº informe que dice": "—", "Periodo que dice": "—", "Debe decir": esperado_txt,
                          "Resultado": f"⚠ REVISAR: no pude leer el encabezado ({e})"})
    for nombre, data in pdfs102 or []:
        try:
            certs = _certificados_102(nombre, data)
        except Exception as e:  # noqa: BLE001
            certs = []
            filas.append({"Documento": "FOAC 102", "Archivo": nombre, "Página": "", "Empresa": "",
                          "Nº informe que dice": "—", "Periodo que dice": "—", "Debe decir": esperado_txt,
                          "Resultado": f"⚠ REVISAR: no pude leer el PDF ({e})"})
            continue
        if not certs:
            filas.append({"Documento": "FOAC 102", "Archivo": nombre, "Página": "", "Empresa": "",
                          "Nº informe que dice": "—", "Periodo que dice": "—", "Debe decir": esperado_txt,
                          "Resultado": "⚠ REVISAR: no encontré la frase del informe y el periodo (¿PDF escaneado?)"})
        for c in certs:
            fila("FOAC 102", c["archivo"], c["pagina"], c["empresa"], c["numero"], c["desde"], c["hasta"])
    if pdf104:
        try:
            _, info = extract_f104(pdf104)
            fila("FO-AC-104", "PDF FO-AC-104", "", "", info.informe, info.periodo_ini, info.periodo_fin)
        except Exception as e:  # noqa: BLE001
            filas.append({"Documento": "FO-AC-104", "Archivo": "PDF FO-AC-104", "Página": "", "Empresa": "",
                          "Nº informe que dice": "—", "Periodo que dice": "—", "Debe decir": esperado_txt,
                          "Resultado": f"⚠ REVISAR: no pude leer el FO-AC-104 ({e})"})
    return pd.DataFrame(filas, columns=["Documento", "Archivo", "Página", "Empresa", "Nº informe que dice",
                                        "Periodo que dice", "Debe decir", "Resultado"])


# ----------------------------------------------------------------------
# Interfaz Streamlit
# ----------------------------------------------------------------------

st.markdown("""
<style>
header[data-testid="stHeader"]{background:transparent}
.block-container{padding-top:4.5rem;max-width:1250px}
.hero{background:linear-gradient(110deg,#E3EEFA 0%,#DFF3F1 100%);border:1px solid #D3E3F2;border-radius:18px;
      padding:26px 32px;color:#475569;margin-bottom:18px;box-shadow:0 2px 10px rgba(59,110,168,.08)}
.hero h1{margin:0;font-size:2.1rem;font-weight:800;color:#1D4E89;padding:0;line-height:1.25}
.hero p{margin:6px 0 0;font-size:1.02rem;color:#475569}
.steps{display:flex;gap:12px;margin-bottom:14px;flex-wrap:wrap}
.step{flex:1;min-width:200px;background:#fff;border:1px solid #E2E8F0;border-left:5px solid #7FA6D1;border-radius:12px;
      padding:12px 16px;color:#334155;font-size:.95rem}
.step.s2{border-left-color:#7CC4C1}
.step.s3{border-left-color:#8FCBAE}
.step b{color:#2F5F96}
.kpis{display:grid;grid-template-columns:repeat(auto-fit,minmax(150px,1fr));gap:12px;margin:12px 0}
.kpi{border-radius:14px;padding:14px 16px;background:#fff;border:1px solid #E2E8F0;color:#64748B;
     box-shadow:0 1px 4px rgba(15,23,42,.04)}
.kpi .n{font-size:2rem;font-weight:800;line-height:1.1;color:#3B6EA8}
.kpi .l{font-size:.85rem}
.kpi.ok{background:#EEF8F3;border-color:#D3EBDF;color:#2F7A57}
.kpi.ok .n{color:#4A9C76}
.kpi.bad{background:#FCF1EF;border-color:#F3D9D5;color:#9B3F36}
.kpi.bad .n{color:#C2635A}
.kpi.warn{background:#FDF7E9;border-color:#F3E6C6;color:#8A6420}
.kpi.warn .n{color:#B58A3A}
.kpi.muted{background:#F6F8FB}
.kpi.muted .n{color:#7C8CA0}
.banner{border-radius:14px;padding:18px 22px;margin:10px 0;font-size:1.15rem;font-weight:700}
.banner.ok{background:#EEF8F3;border:1px solid #D3EBDF;color:#2F7A57;text-align:center;font-size:1.5rem}
.banner.bad{background:#FCF1EF;border:1px solid #F3D9D5;border-left:4px solid #D9877F;color:#9B3F36}
.bar{height:14px;background:#E8EDF3;border-radius:10px;overflow:hidden;margin:6px 0 2px}
.bar>div{height:100%;background:linear-gradient(90deg,#7CC4C1,#8FCBAE)}
.chips{display:flex;gap:8px;flex-wrap:wrap;margin:6px 0 10px}
.chip{padding:6px 12px;border-radius:20px;font-size:.88rem;font-weight:600;color:#334155;border:1.5px solid}
.card{background:#fff;border:1px solid #E2E8F0;border-radius:14px;margin:12px 0;color:#1F2937;
      box-shadow:0 1px 5px rgba(15,23,42,.05);overflow:hidden}
.card-h{padding:12px 16px;background:#F8FAFC;border-bottom:1px solid #E2E8F0;display:flex;
        justify-content:space-between;flex-wrap:wrap;gap:8px;align-items:center}
.card-h .nm{font-weight:800;font-size:1.05rem}
.card-h .cc{color:#64748B;font-size:.9rem}
.badge{display:inline-block;padding:3px 10px;border-radius:12px;font-size:.78rem;font-weight:700;margin:2px 3px 2px 0}
.cmp{width:100%;border-collapse:collapse;font-size:.92rem}
.cmp th{background:#E8F0FA;color:#1D4E89;text-align:left;padding:8px 12px;font-weight:700;border-bottom:2px solid #C9DAEE}
.cmp td{padding:8px 12px;border-bottom:1px solid #EEF2F7;vertical-align:top}
.cmp tr.bad td{background:#FCF1EF;color:#8E3A32;font-weight:600}
.cmp tr.good td{color:#475569}
.cmp tr.warn td{background:#FDF7E9;color:#8A6420;font-weight:600}
.obs{padding:6px 16px;font-size:.88rem;color:#475569;border-top:1px solid #EEF2F7}
.msg{padding:14px 16px;font-size:.95rem}
.msg.faltapdf{background:#FDF7E9;color:#8A6420}
.msg.faltaxl{background:#F4F6F9;color:#475569}
.legend{background:#F8FAFC;border:1px dashed #B8C4D2;border-radius:12px;padding:10px 16px;color:#475569;font-size:.9rem}
button[kind="primary"],[data-testid="stBaseButton-primary"]{background:#3B6EA8!important;border:1px solid #3B6EA8!important;
      color:#fff!important;border-radius:10px;font-weight:600;box-shadow:none}
button[kind="primary"]:hover,[data-testid="stBaseButton-primary"]:hover{background:#315D8F!important;border-color:#315D8F!important}
button[kind="primary"]:disabled,[data-testid="stBaseButton-primary"]:disabled{background:#C5D3E3!important;border-color:#C5D3E3!important}
</style>
<div class="hero">
  <h1>📋 FOAC 83 vs Trazabilidad de personal</h1>
  <p>Compara el reporte de novedades (FOAC 83) con la tabla de Trazabilidad de personal del informe:
  quién falta en cada lado, si el cargo coincide y si la persona es NUEVO o ANTIGUO.</p>
</div>
""", unsafe_allow_html=True)

excel_file = st.file_uploader("📊 Excel FOAC 83 — reporte de novedades", type=["xlsx"], key="excel83")


def _esc(v) -> str:
    return html.escape(str(v)) if str(v or "").strip() else "—"


TRAZ_META = {
    "nombre": ("👤", "Nombre", "#B5524A"),
    "cargo": ("💼", "Cargo", "#B5524A"),
    "novedad": ("🔄", "Nuevo/Antiguo", "#B5524A"),
    "falta_traz": ("⚠️", "Falta en Trazabilidad", "#A87A2A"),
    "falta_83": ("➖", "Falta en FOAC 83", "#64748B"),
}


def _traz_tipos(row) -> list[str]:
    if row["Estado"] == FALTA_TRAZ:
        return ["falta_traz"]
    if row["Estado"] == FALTA_83:
        return ["falta_83"]
    return [c for c in str(row["Campos"]).split(",") if c]


def _traz_card(row) -> str:
    tipos = _traz_tipos(row)
    badges = "".join(
        f'<span class="badge" style="background:{TRAZ_META[t][2]}1F;color:{TRAZ_META[t][2]};'
        f'border:1px solid {TRAZ_META[t][2]}55">{TRAZ_META[t][0]} {TRAZ_META[t][1].upper()}'
        f'{"" if t.startswith("falta") else " NO COINCIDE"}</span>' for t in tipos)
    cc = f'C.C. {_esc(row["Cedula"])}' if row["Cedula"] else "Sin cédula (solo en trazabilidad)"
    head = (f'<div class="card-h"><div><span class="nm">👤 {_esc(row["Nombre"])}</span><br>'
            f'<span class="cc">{cc}</span></div><div>{badges}</div></div>')
    extra = (f'Días trabajados: {_esc(row["Dias trabajados"])} · Dedicación AIU: {_esc(row["Dedicacion AIU (%)"])}% · '
             f'Cumplida: {_esc(row["Dedicacion cumplida (%)"])}% · Observaciones: {_esc(row["Observaciones Trazabilidad"])}')
    if row["Estado"] == FALTA_TRAZ:
        body = (f'<div class="msg faltapdf">⚠️ <b>Está en el FOAC 83 pero NO aparece en la trazabilidad de personal.</b><br>'
                f'Cargo: {_esc(row["Cargo FOAC 83"])} · Novedad: {_esc(row["Novedad FOAC 83"])} · '
                f'Empresa: {_esc(row["Empresa FOAC 83"])}</div>')
    elif row["Estado"] == FALTA_83:
        body = (f'<div class="msg faltaxl">⚠️ <b>Está en la trazabilidad pero NO aparece en el FOAC 83.</b><br>'
                f'Colaborador: {_esc(row["Nombre Trazabilidad"])} · Cargo: {_esc(row["Cargo Trazabilidad"])} · '
                f'Estado: {_esc(row["Novedad Trazabilidad"])}<br>{extra} · Fila {_esc(row["Fila Trazabilidad"])}</div>')
    else:
        aviso = ""
        if "verificar que sea la misma persona" in str(row["Detalle de Diferencia"]):
            aviso = ('<div style="margin:6px 12px;font-size:.85rem">🔗 <b>Cruce aproximado:</b> los nombres no son '
                     'idénticos pero se parecen mucho. Verifica que sea la misma persona.</div>')
        trs = ""
        for key, label, ca, cb in (("nombre", "Nombre", "Nombre FOAC 83", "Nombre Trazabilidad"),
                                   ("cargo", "Cargo", "Cargo FOAC 83", "Cargo Trazabilidad"),
                                   ("novedad", "Nuevo / Antiguo", "Novedad FOAC 83", "Novedad Trazabilidad")):
            bad = key in tipos
            trs += (f'<tr class="{"bad" if bad else "good"}"><td>{label}</td><td>{_esc(row[ca])}</td>'
                    f'<td>{_esc(row[cb])}</td><td>{"✖ NO COINCIDE" if bad else "✔ Coincide"}</td></tr>')
        body = (aviso + f'<table class="cmp"><tr><th>Dato</th><th>📊 FOAC 83</th><th>📋 Trazabilidad</th>'
                f'<th>Resultado</th></tr>{trs}</table><div class="msg" style="font-size:.85rem;color:#64748B">{extra}</div>')
    return f'<div class="card">{head}{body}</div>'


def _panel_dias(traz_records):
    d = resumen_dias(traz_records)
    st.markdown(
        f'<div class="banner ok" style="font-size:1.25rem">📅 Total días trabajados: '
        f'<span style="font-size:2rem">{_fmt_num(d["total"])}</span></div>',
        unsafe_allow_html=True)


def _descarga_traz(df, total_excel, total_traz, traz_records):
    xlsx = build_excel_report(df.drop(columns=["Campos"]), total_excel, total_traz,
                              titulo="Comparación FOAC 83 y Trazabilidad de personal", nombre_b="Trazabilidad",
                              falta_a=FALTA_TRAZ, falta_b=FALTA_83,
                              widths=[14, 28, 18, 30, 60, 28, 34, 26, 26, 12, 12, 22, 10, 12, 12, 18, 10])
    st.download_button(
        "⬇️ Descargar reporte en Excel (.xlsx)",
        data=agregar_hoja_dias(xlsx, resumen_dias(traz_records)),
        file_name="comparacion_foac83_trazabilidad_resultado.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary", key="traz_descarga",
    )


def pantalla_trazabilidad(excel_file):
    st.markdown("""
<div class="steps">
  <div class="step s1"><b>Paso 1</b> · Sube el Excel del <b>FOAC 83</b> (arriba)</div>
  <div class="step s2"><b>Paso 2</b> · Sube el Excel con la tabla de <b>Trazabilidad de personal</b> del informe</div>
  <div class="step s3"><b>Paso 3</b> · Pulsa <b>Comparar</b> y revisa las alertas</div>
</div>""", unsafe_allow_html=True)
    traz_file = st.file_uploader("📋 Trazabilidad de personal (Excel o CSV)", type=["xlsx", "csv"], key="traz_file")
    st.caption("💡 Copia la tabla de la aplicación con sus encabezados, pégala en un Excel y súbelo aquí. Las columnas "
               "**Cargo** y **Estado** permiten comparar también el cargo y si es NUEVO/ANTIGUO; sin ellas solo se "
               "revisa quién falta en cada lado.")

    listo = bool(excel_file and traz_file)
    if not excel_file:
        st.info("⬆️ Primero sube el Excel del FOAC 83 en la parte de arriba.")
    if st.button("🚀 Comparar", type="primary", disabled=not listo, key="traz_btn"):
        with st.spinner("Leyendo y comparando..."):
            try:
                # La trazabilidad trae una fila por cada cargo de la persona, así que el FOAC 83 también se lee
                # con una fila por cargo (las celdas combinadas de nombre/cédula se repiten en cada cargo).
                excel_records = extract_excel_records(excel_file.getvalue(), combinadas=True)
            except Exception as e:
                st.error(f"No pude leer el Excel FOAC 83: {e}")
                return
            try:
                filas = _filas_desde_archivo(traz_file.name, traz_file.getvalue())
                traz_records, avisos = extract_trazabilidad_records(filas)
            except Exception as e:
                st.error(f"No pude leer la trazabilidad: {e}")
                return
            if not excel_records:
                st.warning("No encontré trabajadores en el Excel FOAC 83. Revisa el formato del archivo.")
                return
            if not traz_records:
                st.warning("No encontré colaboradores en la tabla de trazabilidad.")
                return
            st.session_state["traz"] = {
                "df": compare_trazabilidad(excel_records, traz_records),
                "total_excel": len(excel_records), "total_traz": len(traz_records),
                "avisos": avisos, "excel_records": excel_records, "traz_records": traz_records,
            }

    res = st.session_state.get("traz")
    if not res:
        return
    for w in res["avisos"]:
        st.warning(w)
    df, total_excel, total_traz = res["df"], res["total_excel"], res["total_traz"]
    falta_traz = int((df["Estado"] == FALTA_TRAZ).sum())
    falta_83 = int((df["Estado"] == FALTA_83).sum())
    distintos = int((df["Estado"] == "Datos No Coinciden").sum())
    coinciden = max(total_excel - falta_traz - distintos, 0)
    pct = round(100 * coinciden / total_excel) if total_excel else 0

    if df.empty:
        st.markdown('<div class="banner ok">✅ SIN OBSERVACIONES<br><span style="font-size:1rem;font-weight:500">'
                    'Todo el personal del FOAC 83 coincide con la trazabilidad.</span></div>', unsafe_allow_html=True)
    else:
        st.markdown(f'<div class="banner bad">🚨 Se encontraron {len(df)} observaciones que debes revisar</div>',
                    unsafe_allow_html=True)
    kpis = [("📊 Cargos FOAC 83 (una fila por persona y cargo)", total_excel, ""),
            ("📋 Cargos trazabilidad", total_traz, ""),
            ("✅ Coinciden", coinciden, "ok"), ("✖ Datos distintos", distintos, "bad"),
            ("⚠️ Faltan en trazabilidad", falta_traz, "warn"), ("➖ Faltan en FOAC 83", falta_83, "muted")]
    st.markdown('<div class="kpis">' + "".join(
        f'<div class="kpi {c}"><div class="n">{n}</div><div class="l">{l}</div></div>' for l, n, c in kpis)
        + f'</div><b>Avance de coincidencia: {pct}%</b><div class="bar"><div style="width:{pct}%"></div></div>',
        unsafe_allow_html=True)

    _panel_dias(res["traz_records"])

    if df.empty:
        _descarga_traz(df, total_excel, total_traz, res["traz_records"])
        return

    counts = {k: 0 for k in TRAZ_META}
    for _, r in df.iterrows():
        for t in _traz_tipos(r):
            counts[t] += 1
    st.markdown("#### 🎯 ¿Qué tipo de errores hay?")
    st.markdown('<div class="chips">' + "".join(
        f'<span class="chip" style="border-color:{TRAZ_META[k][2]};background:{TRAZ_META[k][2]}18">'
        f'{TRAZ_META[k][0]} {TRAZ_META[k][1]}: <b>{n}</b></span>' for k, n in counts.items() if n) + "</div>"
        '<div class="legend">💡 <b>Ojo:</b> la trazabilidad no trae cédula, así que el cruce se hace por '
        '<b>nombre</b>. Cuando los nombres no son idénticos la tarjeta lo indica para que confirmes que es la '
        'misma persona.</div>', unsafe_allow_html=True)

    st.markdown("#### 🔎 Filtrar resultados")
    f1, f2 = st.columns([2, 1])
    with f1:
        opts = [k for k, n in counts.items() if n]
        elegidos = st.multiselect("Tipo de error", opts, default=opts, key="traz_filtro",
                                  format_func=lambda k: f"{TRAZ_META[k][0]} {TRAZ_META[k][1]} ({counts[k]})")
    with f2:
        busca = st.text_input("Buscar por nombre o cédula", key="traz_busca")
    mask = df.apply(lambda r: any(t in elegidos for t in _traz_tipos(r)), axis=1)
    if busca.strip():
        q, qc = normalize_text(busca), normalize_cedula(busca)
        mask &= df.apply(lambda r: q in normalize_text(r["Nombre"]) or bool(qc and qc in str(r["Cedula"])), axis=1)
    vista = df[mask]
    st.markdown(f"**Mostrando {len(vista)} de {len(df)} observaciones**")
    for _, r in vista.head(60).iterrows():
        st.markdown(_traz_card(r), unsafe_allow_html=True)
    if len(vista) > 60:
        st.info("Se muestran las primeras 60. Usa los filtros o descarga el Excel para ver todas.")
    with st.expander("📋 Ver tabla completa"):
        st.dataframe(vista.drop(columns=["Campos"]), use_container_width=True, height=420)
    _descarga_traz(df, total_excel, total_traz, res["traz_records"])


pantalla_trazabilidad(excel_file)
