#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pedidos de Materiales · Almacén María Grande
----------------------------------------------------------------------------
Parsea PDFs (y Excel .xls/.xlsx) de materiales pendientes de proyectos y
actualiza el índice del repositorio: proyectos/indice.json.

Columnas esperadas (A..J):
  A: Numero de requerimiento   (ej. 26P03M12_1)
  B: Proyecto                  (ej. 26P03M12) — si tiene código:
                               cuenta 1555111 · CC 0642 · loc. 1551 · uso al entregar
  C: Fecha requisición         (ej. 28-oct-26)
  D: Número línea              (ej. 1)
  E: Matrícula                 (ej. 03001080024)
  F: Descripción               (ej. Poste de eucalipto CCA 8m)
  G: Cantidad Total            (ej. 2)
  H: Cantidad entregada SUM    (ej. 0)
  I: Cantidad Pendiente        (ej. 2)
  J: Referencia                (ej. VALDEZ VALERIA - USPALLATA - SANTA ELENA)

Uso:
  python3 scripts/procesar_proyectos.py archivo.pdf [--copiar] [--sobrescribir]
  python3 scripts/procesar_proyectos.py --reindexar
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import sys
import unicodedata
from datetime import datetime, timezone, timedelta
from pathlib import Path
from typing import Any

RAIZ = Path(__file__).resolve().parent.parent
DIR_PROYECTOS = RAIZ / "proyectos"
DIR_PDFS = DIR_PROYECTOS / "pdfs"
INDICE_PATH = DIR_PROYECTOS / "indice.json"

CUENTA_PROYECTO = "1555111"
CENTRO_PROYECTO = "0642"
UBICACION_PROYECTO = "1551"

ENCARGADO_LEGAJOS = {"11123"}
CARGA_SOLO_NUEVOS_LEGAJOS = {"10246"}
CARGADORES_PROYECTOS = ENCARGADO_LEGAJOS | CARGA_SOLO_NUEVOS_LEGAJOS

TZ_AR = timezone(timedelta(hours=-3))


def _norm_legajo(legajo: Any) -> str:
    return re.sub(r"[^0-9A-Za-z]", "", str(legajo or "")).upper()


def es_encargado(legajo: Any) -> bool:
    return _norm_legajo(legajo) in ENCARGADO_LEGAJOS


def es_carga_solo_nuevos(legajo: Any) -> bool:
    l = _norm_legajo(legajo)
    return l in CARGA_SOLO_NUEVOS_LEGAJOS and l not in ENCARGADO_LEGAJOS


def puede_cargar_proyectos(legajo: Any) -> bool:
    return _norm_legajo(legajo) in CARGADORES_PROYECTOS


def es_proyecto_de_encargado(p: dict[str, Any] | None) -> bool:
    if not isinstance(p, dict):
        return False
    return bool(p.get("cargado_por_encargado") or es_encargado(p.get("subido_legajo")))


def ahora_iso() -> str:
    return datetime.now(TZ_AR).strftime("%Y-%m-%d %H:%M:%S")


def normalizar_texto(t: Any) -> str:
    s = unicodedata.normalize("NFD", str(t if t is not None else ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", s).strip().lower()


def limpiar_celda(t: Any) -> str:
    if t is None:
        return ""
    return re.sub(r"\s+", " ", str(t).replace("\r", " ").replace("\n", " ")).strip()


def normalizar_linea(valor: Any) -> int | None:
    """Normaliza un número de línea a entero positivo (1, 2, 3…)."""
    if valor is None or valor == "":
        return None
    if isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        if valor < 1 or abs(valor - round(valor)) > 1e-6:
            return None
        return int(round(valor))
    s = limpiar_celda(valor)
    m = re.fullmatch(r"0*([1-9]\d*)(?:[.,]0+)?", s)
    if not m:
        return None
    return int(m.group(1))


def normalizar_matricula(m: Any) -> str:
    return re.sub(r"[^0-9A-Za-z]", "", str(m or "")).upper()


CODIGOS_PROYECTO_VACIOS = {"", "NULL", "NONE", "NA", "ND", "SIN", "SINCODIGO", "NINGUNO", "NINGUNA"}


_RE_FECHA_COMPACTA = re.compile(
    r"^\d{1,2}(?:ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|SET|OCT|NOV|DIC|JAN|APR|AUG|DEC)\d{2,4}$"
)
_RE_FECHA_SEP = re.compile(r"^\d{1,2}[-/](?:\d{1,2}|[a-zA-Z]{3})[-/]\d{2,4}$")


def es_fecha_token(c: Any) -> bool:
    raw = limpiar_celda(c)
    if not raw:
        return False
    if _RE_FECHA_SEP.fullmatch(raw):
        return True
    compact = re.sub(r"[^0-9A-Za-z]", "", raw).upper()
    return bool(_RE_FECHA_COMPACTA.fullmatch(compact))


def normalizar_codigo(c: Any) -> str:
    s = re.sub(r"[^0-9A-Za-z]", "", str(c or "")).upper()
    if s in CODIGOS_PROYECTO_VACIOS or re.fullmatch(r"0+", s) or es_fecha_token(c):
        return ""
    return s


def es_entrada_fecha_corrupta(p: dict[str, Any] | None) -> bool:
    if not isinstance(p, dict):
        return False
    cod_raw = limpiar_celda(p.get("codigo"))
    if cod_raw and es_fecha_token(cod_raw):
        return True
    id_raw = str(p.get("id") or "").strip()
    if "__" in id_raw and es_fecha_token(id_raw.split("__", 1)[0]):
        return True
    return False


def codigo_efectivo(p: dict[str, Any] | None) -> str:
    if not isinstance(p, dict):
        return ""
    cod = normalizar_codigo(p.get("codigo"))
    if cod and p.get("tiene_codigo") is not False:
        return cod
    if es_entrada_fecha_corrupta(p):
        req_raw = limpiar_celda(p.get("requerimiento")).upper()
        base = re.sub(r"(?:_[0-9]+)+$", "", req_raw).strip()
        cand = normalizar_codigo(base)
        if cand and 6 <= len(cand) <= 14 and re.search(r"[A-Z]", cand) and re.search(r"[0-9]", cand):
            return cand
    return ""


def proyecto_contiene_id(p: dict[str, Any] | None, pid: Any) -> bool:
    if not isinstance(p, dict):
        return False
    obj = str(pid or "").strip().upper()
    if not obj:
        return False
    if str(p.get("id") or "").strip().upper() == obj:
        return True
    return any(str(a or "").strip().upper() == obj for a in (p.get("ids_anteriores") or []))


def _agregar_ids_anteriores(destino: dict[str, Any], ids: list[Any]) -> None:
    actual_u = str(destino.get("id") or "").strip().upper()
    lista = list(destino.get("ids_anteriores") or [])
    vistos = {actual_u} if actual_u else set()
    for a in lista:
        au = str(a or "").strip().upper()
        if au:
            vistos.add(au)
    for raw in ids:
        s = str(raw or "").strip()
        u = s.upper()
        if s and u not in vistos:
            vistos.add(u)
            lista.append(s)
    if lista:
        destino["ids_anteriores"] = lista[-30:]
    else:
        destino.pop("ids_anteriores", None)


def _fusionar_historial_pdfs(destino: dict[str, Any], origen: dict[str, Any]) -> None:
    hist = list(destino.get("historial_pdfs") or [])
    vistos = {
        (h.get("archivo_pdf"), h.get("pdf_version"), h.get("subido_en"))
        for h in hist if isinstance(h, dict) and h.get("archivo_pdf")
    }
    def push(h: Any) -> None:
        if not isinstance(h, dict) or not h.get("archivo_pdf"):
            return
        k = (h.get("archivo_pdf"), h.get("pdf_version"), h.get("subido_en"))
        if k not in vistos:
            vistos.add(k)
            hist.append(h)
    for h in (origen.get("historial_pdfs") or []):
        push(h)
    if origen.get("archivo_pdf") and origen.get("archivo_pdf") != destino.get("archivo_pdf"):
        push({
            "archivo_pdf": origen.get("archivo_pdf"),
            "pdf_version": int(origen.get("pdf_version") or 1),
            "subido_en": origen.get("erp_actualizado_en") or origen.get("subido_en") or "",
            "subido_por": origen.get("subido_por") or "",
        })
    if hist:
        destino["historial_pdfs"] = hist[-20:]


def clave_requerimiento(p: dict[str, Any] | str | None) -> str:
    """Clave canónica de deduplicación: número de requerimiento (col. A), o id si falta."""
    if isinstance(p, dict):
        req = re.sub(r"[^0-9A-Za-z_-]+", "", limpiar_celda(p.get("requerimiento")).upper())
        if req:
            return req
        return limpiar_celda(p.get("id")).upper()
    return re.sub(r"[^0-9A-Za-z_-]+", "", limpiar_celda(p).upper())


def slug_seguro(texto: str, maximo: int = 48) -> str:
    s = normalizar_texto(texto)
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")
    return (s[:maximo] or "proyecto").upper()


def sanitizar_nombre_archivo(nombre: str) -> str:
    base = Path(nombre).name
    base = re.sub(r"[\x00-\x1f<>:\"/\\|?*]+", " ", base)
    base = re.sub(r"\s+", " ", base).strip()
    if not base:
        base = "proyecto.pdf"
    return base


def parsear_numero(valor: Any) -> float | None:
    if valor is None:
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    s = re.sub(r"\s+", "", str(valor))
    if not s:
        return None
    if "." in s and "," in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    elif re.fullmatch(r"[1-9]\d{0,2}(\.\d{3})+", s):
        s = s.replace(".", "")
    try:
        n = float(s)
        return n if n == n else None  # noqa: PLR0124
    except ValueError:
        return None


def numero_limpio(n: float) -> int | float:
    r = round(float(n), 3)
    return int(r) if r.is_integer() else r


def cargar_maestro() -> dict[str, tuple[str, str]]:
    """Devuelve {matricula: (descripcion, um)} desde el maestro del repo."""
    xlsx = RAIZ / "Maestro de matrículas 2026.xlsx"
    if not xlsx.exists():
        return {}
    try:
        from openpyxl import load_workbook
        wb = load_workbook(xlsx, read_only=True, data_only=True)
        ws = wb[wb.sheetnames[0]]
        indice: dict[str, tuple[str, str]] = {}
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0 or not row or not row[0]:
                continue
            m = normalizar_matricula(row[0])
            d = limpiar_celda(row[1] if len(row) > 1 else "")
            u = limpiar_celda(row[2] if len(row) > 2 else "") or "Pieza"
            if m and d:
                indice[m] = (d, u)
        wb.close()
        return indice
    except Exception:
        return {}


def _es_fila_encabezado(celdas: list[str]) -> bool:
    texto = " ".join(normalizar_texto(c) for c in celdas)
    pistas = ("matric", "descrip", "proyect", "requerim", "referenc", "cantidad", "pendien", "entrega", "linea")
    return sum(1 for p in pistas if p in texto) >= 3


def _mapear_columnas(cabecera: list[str]) -> dict[str, int]:
    """Detecta los índices de columna (0..9) tolerando encabezados recortados."""
    mapa: dict[str, int] = {}
    for i, raw in enumerate(cabecera):
        t = normalizar_texto(raw)
        if not t:
            continue
        if "requerim" in t or ("numero" in t and "re" in t) or t.startswith("nro req"):
            mapa.setdefault("requerimiento", i)
        elif "proyect" in t and "requerim" not in t:
            mapa.setdefault("proyecto", i)
        elif "fecha" in t:
            mapa.setdefault("fecha", i)
        elif "linea" in t or "item" == t or "renglon" in t:
            mapa.setdefault("linea", i)
        elif "matric" in t:
            mapa.setdefault("matricula", i)
        elif "descrip" in t or "material" in t:
            mapa.setdefault("descripcion", i)
        elif "pend" in t:
            mapa.setdefault("cantidad_pendiente", i)
        elif "entr" in t:
            mapa.setdefault("cantidad_entregada", i)
        elif "total" in t or "tota" in t or "solic" in t or "sum" in t or "cant" in t:
            mapa.setdefault("cantidad_total", i)
        elif "referenc" in t or "observ" in t:
            mapa.setdefault("referencia", i)
    # Respaldo posicional A..J si tiene al menos 10 columnas y el encabezado
    # vino recortado y mezclado (ej. Microsoft Print To PDF)
    if len(cabecera) >= 10:
        posiciones = {
            "requerimiento": 0, "proyecto": 1, "fecha": 2, "linea": 3,
            "matricula": 4, "descripcion": 5, "cantidad_total": 6,
            "cantidad_entregada": 7, "cantidad_pendiente": 8, "referencia": 9,
        }
        # Si ya coincidió matrícula en la 4 y descripción en la 5 (o faltan claves),
        # usar el layout oficial A..J para cualquier columna faltante o solapada.
        if mapa.get("matricula") in (None, 4) and mapa.get("descripcion") in (None, 5):
            return posiciones
        for k, v in posiciones.items():
            mapa.setdefault(k, v)
    return mapa


def _extraer_filas_pdfplumber(ruta: Path) -> list[list[str]]:
    import pdfplumber
    filas: list[list[str]] = []
    with pdfplumber.open(str(ruta)) as pdf:
        for page in pdf.pages:
            # Preferir líneas explícitas de tabla (Microsoft Print To PDF dibuja bordes)
            tables = page.extract_tables({
                "vertical_strategy": "lines",
                "horizontal_strategy": "lines",
                "snap_tolerance": 3,
                "join_tolerance": 3,
                "text_x_tolerance": 2,
            }) or []
            if not tables:
                tables = page.extract_tables({
                    "vertical_strategy": "text",
                    "horizontal_strategy": "text",
                }) or []
            for t in tables:
                for row in t:
                    if not row:
                        continue
                    limpias = [limpiar_celda(c) for c in row]
                    if any(limpias):
                        filas.append(limpias)
    return filas


def _extraer_filas_pymupdf(ruta: Path) -> list[list[str]]:
    """Extrae filas A..J usando los spans y coordenadas X de PyMuPDF.

    Soporta PDFs multipágina donde solo la primera página tiene bordes o
    encabezado (ej. exportación de Excel «Materiales pendientes PROYECTOS»).
    """
    import pymupdf
    from collections import defaultdict

    filas_raw: list[list[tuple[float, float, str]]] = []
    doc = pymupdf.open(str(ruta))
    try:
        for page in doc:
            by_y: dict[float, list[tuple[float, float, str]]] = defaultdict(list)
            for b in page.get_text("dict", flags=0).get("blocks", []):
                if b.get("type") != 0:
                    continue
                for l in b.get("lines", []):
                    y_raw = float(l["bbox"][1])
                    # Agrupar en bandas de Y (tolerancia 1.8 pt para filas compactas)
                    y_key = None
                    for ky in by_y:
                        if abs(ky - y_raw) <= 1.8:
                            y_key = ky
                            break
                    if y_key is None:
                        y_key = y_raw
                    for s in l.get("spans", []):
                        txt = limpiar_celda(s.get("text"))
                        if txt:
                            by_y[y_key].append((float(s["bbox"][0]), float(s["bbox"][2]), txt))
            for y_key in sorted(by_y):
                spans = sorted(by_y[y_key], key=lambda item: item[0])
                if spans:
                    filas_raw.append(spans)
    finally:
        doc.close()

    if not filas_raw:
        return []

    # Aprender los rangos X de las 10 columnas A..J a partir de las filas completas
    # (10 spans donde el 5° parece matrícula y el 7° parece cantidad).
    col_x0 = [float("inf")] * 10
    col_x1 = [0.0] * 10
    muestras = 0
    for spans in filas_raw:
        if len(spans) == 10:
            mat_cand = normalizar_matricula(spans[4][2])
            tot_cand = parsear_numero(spans[6][2])
            if re.search(r"\d{6,}", mat_cand) and tot_cand is not None:
                for ci, (x0, x1, _) in enumerate(spans):
                    if x0 < col_x0[ci]:
                        col_x0[ci] = x0
                    if x1 > col_x1[ci]:
                        col_x1[ci] = x1
                muestras += 1

    if muestras == 0:
        # Respaldo: find_tables() clásico si el PDF no tiene el layout de 10 spans
        filas_fb: list[list[str]] = []
        doc = pymupdf.open(str(ruta))
        try:
            for page in doc:
                tabs = page.find_tables()
                if tabs and tabs.tables:
                    for t in tabs.tables:
                        for row in t.extract():
                            limpias = [limpiar_celda(c) for c in row]
                            if any(limpias):
                                filas_fb.append(limpias)
        finally:
            doc.close()
        return filas_fb

    # Usar x0 inicial de cada columna si un texto largo desborda (Print To PDF sin recorte)
    cortes = [
        ((col_x1[i] + col_x0[i + 1]) / 2.0) if col_x1[i] < col_x0[i + 1] - 0.5 else (col_x0[i + 1] - 2.0)
        for i in range(9)
    ]

    def col_de(x0: float, x1: float) -> int:
        for i, c in enumerate(cortes):
            if x0 < c:
                return i
        return 9

    def separar_req_proy(txt: str) -> tuple[str, str]:
        s = txt.strip()
        if not s:
            return "", ""
        if not re.fullmatch(r"NULL", s, flags=re.I):
            mn = re.match(r"^(.+?)\s*NULL$", s, flags=re.I)
            if mn and mn.group(1).strip():
                return mn.group(1).strip(), "NULL"
        md = re.match(r"^([0-9A-Za-z]{6,10}[_\-][0-9A-Za-z_\-]*?)\s*([0-9A-Za-z]{6,10})$", s)
        if md and md.group(1).upper().startswith(md.group(2).upper()):
            return md.group(1).strip(), md.group(2).strip()
        mo = re.match(r"^([0-9A-Za-z_\-.\/]{3,}?)\s*(\d{2}[A-Za-z]\d{2}[A-Za-z]\d{2})$", s)
        if mo and mo.group(1).strip() and not es_fecha_token(mo.group(2)):
            return mo.group(1).strip(), mo.group(2).strip()
        partes = s.split()
        if len(partes) == 2 and not es_fecha_token(partes[1]):
            return partes[0], partes[1]
        return s, ""

    salida: list[list[str]] = []
    for spans in filas_raw:
        if _es_fila_encabezado([t for _, _, t in spans]):
            salida.append([
                "Numero de requerimiento", "Proyecto", "Fecha requisición",
                "Número línea", "Matrícula", "Descripción", "Cantidad Total",
                "Cantidad entregada SUM", "Cantidad Pendiente", "Referencia",
            ])
            continue
        if len(spans) == 10 and re.search(r"\d{4,}", normalizar_matricula(spans[4][2])) and parsear_numero(spans[6][2]) is not None:
            salida.append([t for _, _, t in spans])
            continue
        buckets = [""] * 10
        for x0, x1, txt in spans:
            ci = col_de(x0, x1)
            buckets[ci] = f"{buckets[ci]} {txt}".strip() if buckets[ci] else txt
        if buckets[0] and not buckets[1]:
            buckets[0], buckets[1] = separar_req_proy(buckets[0])
        if any(buckets):
            salida.append(buckets)
    return salida


def _extraer_filas_excel(ruta: Path) -> list[list[str]]:
    ext = ruta.suffix.lower()
    if ext == ".xlsx":
        from openpyxl import load_workbook
        wb = load_workbook(str(ruta), read_only=True, data_only=True)
        try:
            ws = wb[wb.sheetnames[0]]
            return [[limpiar_celda(c) for c in r] for r in ws.iter_rows(values_only=True)]
        finally:
            wb.close()
    import xlrd
    libro = xlrd.open_workbook(str(ruta))
    hoja = libro.sheet_by_index(0)
    return [[limpiar_celda(hoja.cell_value(r, c)) for c in range(hoja.ncols)]
            for r in range(hoja.nrows)]


def _parsear_fila_cruda(row: list[str], mapa: dict[str, int]) -> dict[str, Any] | None:
    def get(clave: str) -> str:
        idx = mapa.get(clave, -1)
        return limpiar_celda(row[idx]) if 0 <= idx < len(row) else ""

    matricula = normalizar_matricula(get("matricula"))
    # Manejar matrícula como float "3001080024.0" desde .xls si ocurriera
    raw_mat = get("matricula")
    if re.fullmatch(r"\d+\.0+", raw_mat):
        matricula = raw_mat.split(".")[0]
    if not matricula or not re.search(r"\d{4,}", matricula):
        return None

    tot = parsear_numero(get("cantidad_total"))
    ent = parsear_numero(get("cantidad_entregada"))
    pend = parsear_numero(get("cantidad_pendiente"))
    if tot is None and pend is None:
        return None
    if ent is None:
        ent = 0.0
    if tot is None:
        tot = (pend or 0.0) + ent
    if pend is None:
        pend = max(0.0, tot - ent)
    if tot < 0 or ent < 0 or pend < 0:
        return None

    linea = normalizar_linea(get("linea"))

    return {
        "requerimiento": get("requerimiento"),
        "proyecto": normalizar_codigo(get("proyecto")),
        "fecha_requisicion": get("fecha"),
        "linea": linea,
        "matricula": matricula,
        "descripcion": get("descripcion"),
        "cantidad_total": max(0.0, tot),
        "cantidad_entregada_pdf": max(0.0, ent),
        "cantidad_pendiente_pdf": max(0.0, pend),
        "referencia": "" if re.fullmatch(r"NULL", get("referencia"), flags=re.I) else get("referencia"),
    }


def agrupar_proyectos(
    filas: list[dict[str, Any]],
    archivo_pdf: str,
    maestro: dict[str, tuple[str, str]] | None = None,
    subido_por: str = "",
    subido_legajo: str = "",
    subido_en: str | None = None,
) -> list[dict[str, Any]]:
    grupos: dict[str, dict[str, Any]] = {}
    ahora = subido_en or ahora_iso()
    maestro = maestro or {}
    stem = Path(archivo_pdf).stem

    for f in filas:
        codigo = normalizar_codigo(f.get("proyecto"))
        tiene_codigo = bool(codigo)
        req = limpiar_celda(f.get("requerimiento")).upper()
        req_id = re.sub(r"[^0-9A-Za-z_-]+", "", req)
        if tiene_codigo:
            pid = f"{codigo}__{req_id}" if req_id else codigo
        elif req_id:
            pid = f"SIN-COD__{req_id}"
        else:
            suf = slug_seguro(f.get("referencia") or stem)
            h = hashlib.sha1(f"{stem}|{suf}".encode("utf-8")).hexdigest()[:6].upper()
            pid = f"SIN-COD__{suf}_{h}"

        g = grupos.get(pid)
        if g is None:
            g = {
                "id": pid,
                "codigo": codigo if tiene_codigo else "",
                "requerimiento": req,
                "fecha_requisicion": limpiar_celda(f.get("fecha_requisicion")),
                "referencia": limpiar_celda(f.get("referencia")),
                "tiene_codigo": tiene_codigo,
                "cuenta": CUENTA_PROYECTO if tiene_codigo else "",
                "centro_costo": CENTRO_PROYECTO if tiene_codigo else "",
                "ubicacion": UBICACION_PROYECTO if tiene_codigo else "",
                "uso_en_entrega": True,
                "imputacion_en_entrega": not tiene_codigo,
                "archivo_pdf": archivo_pdf,
                "pdf_version": 1,
                "corte_en": "",
                "subido_por": subido_por,
                "subido_legajo": subido_legajo,
                "subido_en": ahora,
                "cargado_por_encargado": es_encargado(subido_legajo),
                "_items": {},
                "_orden": [],
            }
            grupos[pid] = g
        else:
            if not g["fecha_requisicion"] and f.get("fecha_requisicion"):
                g["fecha_requisicion"] = limpiar_celda(f["fecha_requisicion"])
            if not g["referencia"] and f.get("referencia"):
                g["referencia"] = limpiar_celda(f["referencia"])

        mat = normalizar_matricula(f["matricula"])
        info_m = maestro.get(mat)
        # Intentar completar con cero inicial si el PDF/Excel omitió el 0 de 11 dígitos
        if info_m is None and len(mat) == 10 and ("0" + mat) in maestro:
            mat = "0" + mat
            info_m = maestro[mat]
        desc = limpiar_celda(f.get("descripcion")) or (info_m[0] if info_m else "")
        um = info_m[1] if info_m else "Pieza"
        en_maestro = info_m is not None

        prev = g["_items"].get(mat)
        ln = normalizar_linea(f.get("linea"))
        if prev is None:
            g["_items"][mat] = {
                "linea": ln,
                "_lineas": [ln] if ln is not None else [],
                "matricula": mat,
                "descripcion": desc,
                "um": um,
                "en_maestro": en_maestro,
                "cantidad_total": float(f["cantidad_total"]),
                "cantidad_entregada_pdf": float(f["cantidad_entregada_pdf"]),
                "cantidad_pendiente_pdf": float(f["cantidad_pendiente_pdf"]),
            }
            g["_orden"].append(mat)
        else:
            if ln is not None:
                if ln not in prev["_lineas"]:
                    prev["_lineas"].append(ln)
                    prev["_lineas"].sort()
                prev["linea"] = prev["_lineas"][0]
            prev["cantidad_total"] += float(f["cantidad_total"])
            prev["cantidad_entregada_pdf"] += float(f["cantidad_entregada_pdf"])
            prev["cantidad_pendiente_pdf"] += float(f["cantidad_pendiente_pdf"])

    salida: list[dict[str, Any]] = []
    for g in grupos.values():
        usadas = {g["_items"][m]["linea"] for m in g["_orden"] if g["_items"][m]["linea"] is not None}
        items = []
        for idx, mat in enumerate(g["_orden"], start=1):
            it = g["_items"][mat]
            n = it["linea"]
            if n is None:
                n = idx
                while n in usadas:
                    n += 1
                usadas.add(n)
            it["linea"] = n
            lineas_orig = it.pop("_lineas", [])
            if len(lineas_orig) > 1:
                it["lineas_origen"] = lineas_orig
            it["cantidad_total"] = numero_limpio(it["cantidad_total"])
            it["cantidad_entregada_pdf"] = numero_limpio(it["cantidad_entregada_pdf"])
            it["cantidad_pendiente_pdf"] = numero_limpio(it["cantidad_pendiente_pdf"])
            items.append(it)
        del g["_items"]
        del g["_orden"]
        g["items"] = items
        if items:
            salida.append(g)
    return salida


def parsear_archivo_proyecto(
    ruta: Path,
    archivo_pdf_rel: str | None = None,
    maestro: dict[str, tuple[str, str]] | None = None,
    subido_por: str = "",
    subido_legajo: str = "",
) -> list[dict[str, Any]]:
    ext = ruta.suffix.lower()
    if ext == ".pdf":
        filas_crudas: list[list[str]] = []
        try:
            filas_crudas = _extraer_filas_pymupdf(ruta)
        except ImportError:
            filas_crudas = []
        if not filas_crudas:
            try:
                filas_crudas = _extraer_filas_pdfplumber(ruta)
            except ImportError:
                filas_crudas = []
    elif ext in (".xlsx", ".xls"):
        filas_crudas = _extraer_filas_excel(ruta)
    else:
        raise ValueError(f"Formato no soportado: {ext}")

    mapa = {
        "requerimiento": 0, "proyecto": 1, "fecha": 2, "linea": 3,
        "matricula": 4, "descripcion": 5, "cantidad_total": 6,
        "cantidad_entregada": 7, "cantidad_pendiente": 8, "referencia": 9,
    }
    cabecera_vista = False
    registros: list[dict[str, Any]] = []
    for row in filas_crudas:
        if not any(row):
            continue
        if _es_fila_encabezado(row):
            if not cabecera_vista:
                mapa = _mapear_columnas(row)
                cabecera_vista = True
            continue
        parsed = _parsear_fila_cruda(row, mapa)
        if parsed:
            if not parsed["requerimiento"] and registros:
                prev_r = registros[-1]
                if (
                    prev_r["requerimiento"]
                    and parsed["proyecto"] == prev_r["proyecto"]
                    and (not parsed["fecha_requisicion"] or not prev_r["fecha_requisicion"]
                         or parsed["fecha_requisicion"] == prev_r["fecha_requisicion"])
                    and (parsed["linea"] is None or parsed["linea"] > 1
                         or (prev_r["linea"] is not None and parsed["linea"] > prev_r["linea"]))
                ):
                    parsed["requerimiento"] = prev_r["requerimiento"]
            registros.append(parsed)

    rel = archivo_pdf_rel or f"proyectos/pdfs/{sanitizar_nombre_archivo(ruta.name)}"
    return agrupar_proyectos(
        registros, rel,
        maestro=maestro if maestro is not None else cargar_maestro(),
        subido_por=subido_por,
        subido_legajo=subido_legajo,
    )


def leer_indice(ruta: Path = INDICE_PATH) -> dict[str, Any]:
    if not ruta.exists():
        return {"version": 1, "actualizado_en": "", "proyectos": []}
    try:
        data = json.loads(ruta.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("proyectos"), list):
            return data
    except Exception:
        pass
    return {"version": 1, "actualizado_en": "", "proyectos": []}


def guardar_indice(indice: dict[str, Any], ruta: Path = INDICE_PATH) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    indice["version"] = 1
    indice["actualizado_en"] = ahora_iso()
    indice["proyectos"].sort(key=lambda p: str(p.get("subido_en") or ""), reverse=True)
    ruta.write_text(json.dumps(indice, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def fusionar_erp_proyecto(
    prev: dict[str, Any],
    nuevo: dict[str, Any],
    ahora: str | None = None,
    sobrescribir_encargado: bool = False,
    usuario: str = "",
    legajo: str = "",
) -> tuple[bool, dict[str, Any], int, int]:
    """Sobrescribe solo lo entregado/pendiente/total del ERP en un requerimiento existente.

    Conserva metadatos, líneas y materiales que no cambiaron (respetando sus
    entregas hechas en la app aún no pasadas al ERP). En los ítems que sí
    cambiaron en el ERP, asigna ``corte_version = nueva_ver`` para reemplazar
    entregas previas sin restarlas dos veces. También agrega materiales nuevos.
    """
    import copy

    ts = ahora or ahora_iso()
    ver_prev = int(prev.get("pdf_version") or 1)
    nueva_ver = ver_prev + 1
    copia = copy.deepcopy(prev)
    items_prev = list(copia.get("items") or [])
    por_mat = {normalizar_matricula(it.get("matricula")): i for i, it in enumerate(items_prev) if it.get("matricula")}
    usadas = {int(it["linea"]) for it in items_prev if isinstance(it.get("linea"), int) and it["linea"] >= 1}

    actualizados = 0
    agregados = 0
    eliminados_items = 0
    cambio_meta = False
    toma_titularidad = sobrescribir_encargado and not es_proyecto_de_encargado(prev)
    mats_entrantes: set[str] = set()
    for nit in (nuevo.get("items") or []):
        mat = normalizar_matricula(nit.get("matricula"))
        if not mat:
            continue
        mats_entrantes.add(mat)
        tot_n = numero_limpio(float(nit.get("cantidad_total") or 0))
        ent_n = numero_limpio(float(nit.get("cantidad_entregada_pdf") or 0))
        pend_raw = nit.get("cantidad_pendiente_pdf")
        pend_n = numero_limpio(float(pend_raw if pend_raw is not None else max(0.0, float(tot_n) - float(ent_n))))
        if mat in por_mat:
            pit = items_prev[por_mat[mat]]
            tot_p = float(pit.get("cantidad_total") or 0)
            ent_p = float(pit.get("cantidad_entregada_pdf") or 0)
            pend_p = float(pit.get("cantidad_pendiente_pdf") if pit.get("cantidad_pendiente_pdf") is not None else max(0.0, tot_p - ent_p))
            cambio_ent = abs(float(ent_n) - ent_p) > 1e-6
            cambio_pend = abs(float(pend_n) - pend_p) > 1e-6
            cambio_tot = abs(float(tot_n) - tot_p) > 1e-6
            if cambio_ent or cambio_pend or cambio_tot:
                pit["cantidad_total"] = tot_n
                pit["cantidad_entregada_pdf"] = ent_n
                pit["cantidad_pendiente_pdf"] = pend_n
                if cambio_ent or (float(pend_n) <= 0 and float(ent_n) > 0 and pend_p > 0):
                    pit["corte_version"] = nueva_ver
                    pit["erp_actualizado_en"] = ts
                    cortes = list(pit.get("erp_cortes") or [])
                    delta_ent = round(float(ent_n) - ent_p, 3)
                    cortes.append({
                        "ver": nueva_ver,
                        "ent_antes": numero_limpio(ent_p),
                        "ent_despues": ent_n,
                        "delta": numero_limpio(delta_ent),
                        "en": ts,
                    })
                    pit["erp_cortes"] = cortes[-20:]
                actualizados += 1
            if sobrescribir_encargado:
                desc_n = limpiar_celda(nit.get("descripcion"))
                if desc_n and desc_n != limpiar_celda(pit.get("descripcion")):
                    pit["descripcion"] = desc_n; cambio_meta = True
                um_n = limpiar_celda(nit.get("um"))
                if um_n and um_n != limpiar_celda(pit.get("um")):
                    pit["um"] = um_n; cambio_meta = True
                if "en_maestro" in nit and bool(nit["en_maestro"]) != (pit.get("en_maestro") is not False):
                    pit["en_maestro"] = bool(nit["en_maestro"]); cambio_meta = True
                ln_n = normalizar_linea(nit.get("linea"))
                if ln_n is not None and ln_n != pit.get("linea"):
                    pit["linea"] = ln_n; cambio_meta = True
                if isinstance(nit.get("lineas_origen"), list) and len(nit["lineas_origen"]) > 1:
                    pit["lineas_origen"] = list(nit["lineas_origen"])
                else:
                    pit.pop("lineas_origen", None)
        else:
            nuevo_it = copy.deepcopy(nit)
            ln = normalizar_linea(nuevo_it.get("linea"))
            if ln is None or (not sobrescribir_encargado and ln in usadas):
                ln = max(usadas, default=0) + 1
            usadas.add(ln)
            nuevo_it["linea"] = ln
            nuevo_it["matricula"] = mat
            nuevo_it["cantidad_total"] = tot_n
            nuevo_it["cantidad_entregada_pdf"] = ent_n
            nuevo_it["cantidad_pendiente_pdf"] = pend_n
            if float(ent_n) > 0:
                nuevo_it["corte_version"] = nueva_ver
                nuevo_it["erp_actualizado_en"] = ts
            por_mat[mat] = len(items_prev)
            items_prev.append(nuevo_it)
            agregados += 1

    if sobrescribir_encargado:
        filtrados = [it for it in items_prev if normalizar_matricula(it.get("matricula")) in mats_entrantes]
        eliminados_items = len(items_prev) - len(filtrados)
        filtrados.sort(key=lambda it: int(it.get("linea") or 999999))
        items_prev = filtrados
        if es_entrada_fecha_corrupta(prev) and nuevo.get("id") and not es_entrada_fecha_corrupta(nuevo):
            id_ant = prev.get("id")
            copia["id"] = str(nuevo["id"]).strip()
            _agregar_ids_anteriores(copia, [id_ant])
            cambio_meta = True
        cod_n = normalizar_codigo(nuevo.get("codigo"))
        if cod_n and nuevo.get("tiene_codigo") is not False and (cod_n != normalizar_codigo(copia.get("codigo")) or es_entrada_fecha_corrupta(copia)):
            copia["codigo"] = cod_n
            copia["tiene_codigo"] = True
            copia["cuenta"] = CUENTA_PROYECTO
            copia["centro_costo"] = CENTRO_PROYECTO
            copia["ubicacion"] = UBICACION_PROYECTO
            copia["imputacion_en_entrega"] = False
            cambio_meta = True
        req_n = limpiar_celda(nuevo.get("requerimiento")).upper()
        if req_n and req_n != limpiar_celda(copia.get("requerimiento")).upper():
            copia["requerimiento"] = req_n; cambio_meta = True
        fec_n = limpiar_celda(nuevo.get("fecha_requisicion"))
        if fec_n and fec_n != limpiar_celda(copia.get("fecha_requisicion")):
            copia["fecha_requisicion"] = fec_n; cambio_meta = True
        ref_n = limpiar_celda(nuevo.get("referencia"))
        if ref_n and ref_n != limpiar_celda(copia.get("referencia")):
            copia["referencia"] = ref_n; cambio_meta = True

    hay_cambio_items = actualizados > 0 or agregados > 0 or eliminados_items > 0
    if not hay_cambio_items and not cambio_meta and not toma_titularidad:
        return False, prev, 0, 0

    copia["items"] = items_prev
    copia["pdf_version"] = nueva_ver if hay_cambio_items else ver_prev
    copia["erp_actualizado_en"] = ts
    if sobrescribir_encargado:
        if usuario or nuevo.get("subido_por"):
            copia["subido_por"] = usuario or nuevo.get("subido_por", "")
        if legajo or nuevo.get("subido_legajo"):
            copia["subido_legajo"] = re.sub(r"[^0-9A-Za-z]", "", str(legajo or nuevo.get("subido_legajo", ""))).upper()
        copia["cargado_por_encargado"] = True
    pdf_nuevo = nuevo.get("archivo_pdf")
    if pdf_nuevo and (pdf_nuevo != prev.get("archivo_pdf") or toma_titularidad):
        hist = list(prev.get("historial_pdfs") or [])
        if prev.get("archivo_pdf"):
            hist.append({
                "archivo_pdf": prev.get("archivo_pdf"),
                "pdf_version": ver_prev,
                "subido_en": prev.get("erp_actualizado_en") or prev.get("subido_en", ""),
                "subido_por": prev.get("subido_por", ""),
            })
        copia["historial_pdfs"] = hist[-20:]
        copia["archivo_pdf"] = pdf_nuevo
    return True, copia, actualizados, agregados


def fusionar_proyectos(
    indice: dict[str, Any],
    nuevos: list[dict[str, Any]],
    sobrescribir: bool = False,
    reiniciar_corte: bool = False,
    actualizar_erp: bool = True,
    eliminar_ausentes: bool = False,
    usuario: str = "",
    legajo: str = "",
    eliminados_out: list[str] | None = None,
    protegidos_out: list[str] | None = None,
    unificados_out: list[dict[str, str]] | None = None,
) -> tuple[list[str], list[str]]:
    import copy

    leg_norm = _norm_legajo(legajo)
    if leg_norm and not puede_cargar_proyectos(leg_norm):
        raise PermissionError(
            f"Legajo {leg_norm} no autorizado para cargar proyectos (solo 11123 Eckert y 10246 Vera)."
        )
    es_carga_encargado = es_encargado(leg_norm)
    es_solo_nuevos = es_carga_solo_nuevos(leg_norm)
    if es_solo_nuevos:
        eliminar_ausentes = False

    lista_exist = indice["proyectos"]
    por_id: dict[str, int] = {}
    por_req_lista: dict[str, list[int]] = {}
    por_codigo_lista: dict[str, list[int]] = {}
    for i, p in enumerate(lista_exist):
        pid_u = str(p.get("id") or "").strip().upper()
        if pid_u:
            por_id[pid_u] = i
        cr = clave_requerimiento(p)
        if cr:
            por_req_lista.setdefault(cr, []).append(i)
        cod = codigo_efectivo(p)
        if cod:
            por_codigo_lista.setdefault(cod, []).append(i)
    for i, p in enumerate(lista_exist):
        for alias in (p.get("ids_anteriores") or []):
            au = str(alias or "").strip().upper()
            if au and au not in por_id:
                por_id[au] = i

    # Deduplicar lote entrante
    lote_unico: list[dict[str, Any]] = []
    vistos_lote: set[str] = set()
    cant_por_codigo: dict[str, int] = {}
    for p in nuevos:
        pid_u = str(p.get("id") or "").strip().upper()
        cr = clave_requerimiento(p)
        cl = cr or pid_u
        if cl and cl in vistos_lote:
            continue
        if cl:
            vistos_lote.add(cl)
        lote_unico.append(p)
        cod_n = normalizar_codigo(p.get("codigo")) if p.get("tiene_codigo") is not False else ""
        if cod_n:
            cant_por_codigo[cod_n] = cant_por_codigo.get(cod_n, 0) + 1

    guardados: list[str] = []
    omitidos: list[str] = []
    presentes: set[str] = set()

    # Modo solo nuevos (Vera, 10246): nunca sobrescribe ni elimina; discrimina por código de obra (o req/id si es NULL)
    if es_solo_nuevos:
        for p in lote_unico:
            pid = p["id"]
            pid_u = str(pid or "").strip().upper()
            creq = clave_requerimiento(p)
            cod_v = normalizar_codigo(p.get("codigo")) if p.get("tiene_codigo") is not False else ""
            if pid_u:
                presentes.add(pid_u)
            if creq:
                presentes.add(creq)
            coinc: list[int] = []
            if cod_v and cod_v in por_codigo_lista:
                coinc.extend(por_codigo_lista[cod_v])
            if creq and creq in por_req_lista:
                coinc.extend(por_req_lista[creq])
            if pid_u and pid_u in por_id:
                coinc.append(por_id[pid_u])
            if coinc:
                etiq = creq or cod_v or pid
                omitidos.append(etiq)
                if protegidos_out is not None and any(es_proyecto_de_encargado(lista_exist[ix]) for ix in coinc):
                    protegidos_out.append(etiq)
                continue
            copia_v = copy.deepcopy(p)
            copia_v["cargado_por_encargado"] = False
            indice["proyectos"].append(copia_v)
            guardados.append(creq or pid)
        if presentes and isinstance(indice.get("eliminados"), list):
            indice["eliminados"] = [
                e for e in indice["eliminados"]
                if str(e.get("id") or "").strip().upper() not in presentes
                and clave_requerimiento(e) not in presentes
            ]
        return guardados, omitidos

    idx_usados: set[int] = set()

    def elegir_mejor(idxs: list[int] | None, np: dict[str, Any]) -> int | None:
        if not idxs:
            return None
        cr_n = clave_requerimiento(np)
        id_n = str(np.get("id") or "").strip().upper()
        mejor = None
        mejor_punt = -1
        for ix in idxs:
            if ix in idx_usados:
                continue
            ep = lista_exist[ix]
            punt = 0
            if not es_entrada_fecha_corrupta(ep):
                punt += 100
            if cr_n and clave_requerimiento(ep) == cr_n:
                punt += 40
            if id_n and str(ep.get("id") or "").strip().upper() == id_n:
                punt += 20
            elif id_n and proyecto_contiene_id(ep, id_n):
                punt += 10
            if es_proyecto_de_encargado(ep):
                punt += 5
            if punt > mejor_punt:
                mejor_punt = punt
                mejor = ix
        return mejor

    # Modo encargado (Eckert, 11123): prevalece siempre y unifica duplicados
    if es_carga_encargado:
        ts_ahora = ahora_iso()
        targets_por_codigo: dict[str, list[dict[str, Any]]] = {}
        targets_por_req: dict[str, dict[str, Any]] = {}
        actualizar_map: dict[int, dict[str, Any]] = {}
        agregados: list[dict[str, Any]] = []

        def reg_target(t: dict[str, Any], np: dict[str, Any]) -> None:
            cod_t = normalizar_codigo(np.get("codigo")) if np.get("tiene_codigo") is not False else ""
            cr_t = clave_requerimiento(np)
            if cod_t:
                targets_por_codigo.setdefault(cod_t, []).append(t)
            if cr_t and cr_t not in targets_por_req:
                targets_por_req[cr_t] = t

        for p in lote_unico:
            pid = p["id"]
            pid_u = str(pid or "").strip().upper()
            creq = clave_requerimiento(p)
            cod_c = normalizar_codigo(p.get("codigo")) if p.get("tiene_codigo") is not False else ""
            if pid_u:
                presentes.add(pid_u)
            if creq:
                presentes.add(creq)
            idx_prev = elegir_mejor(por_req_lista.get(creq), p) if creq else None
            if idx_prev is None and pid_u and pid_u in por_id and por_id[pid_u] not in idx_usados:
                idx_prev = por_id[pid_u]
            if idx_prev is None and cod_c and cant_por_codigo.get(cod_c) == 1 and cod_c in por_codigo_lista:
                pool = []
                for ix in por_codigo_lista[cod_c]:
                    if ix in idx_usados:
                        continue
                    epc = lista_exist[ix]
                    ereq = clave_requerimiento(epc)
                    es_bare = not limpiar_celda(epc.get("requerimiento")) or ereq == cod_c
                    if not es_proyecto_de_encargado(epc) or es_entrada_fecha_corrupta(epc) or es_bare or (creq and ereq == creq):
                        pool.append(ix)
                idx_prev = elegir_mejor(pool, p)
            etiq = creq or pid
            if idx_prev is not None:
                idx_usados.add(idx_prev)
                prev = lista_exist[idx_prev]
                cambio, mezclado, _, _ = fusionar_erp_proyecto(
                    prev, p, ahora=ts_ahora,
                    sobrescribir_encargado=True,
                    usuario=usuario or p.get("subido_por", ""),
                    legajo=leg_norm,
                )
                if cambio:
                    actualizar_map[idx_prev] = mezclado
                    guardados.append(etiq)
                    reg_target({"tipo": "upd", "idx": idx_prev, "ref": mezclado, "cambiado": True, "etiq": etiq}, p)
                else:
                    omitidos.append(etiq)
                    reg_target({"tipo": "upd", "idx": idx_prev, "ref": prev, "cambiado": False, "etiq": etiq}, p)
            else:
                copia_n = copy.deepcopy(p)
                copia_n["cargado_por_encargado"] = True
                agregados.append(copia_n)
                guardados.append(etiq)
                reg_target({"tipo": "add", "idx": None, "ref": copia_n, "cambiado": True, "etiq": etiq}, p)

        # Pasada 2: unificar/absorber duplicados remanentes
        absorber_idx: set[int] = set()
        for ux, epu in enumerate(lista_exist):
            if ux in idx_usados:
                continue
            u_id = str(epu.get("id") or "").strip().upper()
            u_req = clave_requerimiento(epu)
            u_cod = codigo_efectivo(epu)
            u_corrupta = es_entrada_fecha_corrupta(epu)
            u_bare = not limpiar_celda(epu.get("requerimiento")) or (bool(u_cod) and u_req == u_cod)
            target = None
            if u_cod and u_cod in targets_por_codigo:
                cands_t = targets_por_codigo[u_cod]
                debe_abs = u_corrupta or u_bare or (u_req in targets_por_req) or not es_proyecto_de_encargado(epu)
                if debe_abs and not (u_id and u_id in presentes and not u_corrupta and es_proyecto_de_encargado(epu)):
                    if u_req in targets_por_req:
                        target = targets_por_req[u_req]
                    else:
                        u_fec = limpiar_celda(epu.get("fecha_requisicion")).upper()
                        target = cands_t[0]
                        for ct in cands_t:
                            t_fec = limpiar_celda(ct["ref"].get("fecha_requisicion")).upper()
                            if u_fec and t_fec and u_fec == t_fec:
                                target = ct
                                break
            elif not u_cod and u_req and u_req != "NULL" and u_req in targets_por_req:
                target = targets_por_req[u_req]
            if target is None:
                continue
            if target["tipo"] == "upd" and not target["cambiado"]:
                target["ref"] = copy.deepcopy(lista_exist[target["idx"]])
                target["ref"]["cargado_por_encargado"] = True
                actualizar_map[target["idx"]] = target["ref"]
                target["cambiado"] = True
                if target["etiq"] in omitidos:
                    omitidos.remove(target["etiq"])
                if target["etiq"] not in guardados:
                    guardados.append(target["etiq"])
            ids_abs = [epu["id"]] if epu.get("id") else []
            ids_abs.extend(epu.get("ids_anteriores") or [])
            _agregar_ids_anteriores(target["ref"], ids_abs)
            _fusionar_historial_pdfs(target["ref"], epu)
            target["ref"]["unificado_en"] = ts_ahora
            absorber_idx.add(ux)
            if unificados_out is not None:
                unificados_out.append({
                    "id": str(epu.get("id") or ""),
                    "codigo": str(epu.get("codigo") or ""),
                    "requerimiento": str(epu.get("requerimiento") or ""),
                    "en_id": str(target["ref"].get("id") or ""),
                })

        for ix, obj in actualizar_map.items():
            lista_exist[ix] = obj

        lote_id = f"sync-{int(datetime.now(TZ_AR).timestamp())}"
        papelera = list(indice.get("eliminados") or []) if isinstance(indice.get("eliminados"), list) else []
        restantes: list[dict[str, Any]] = []
        for ix, ep in enumerate(lista_exist):
            if ix in absorber_idx:
                continue
            if eliminar_ausentes and presentes and ix not in idx_usados:
                pid_u = str(ep.get("id") or "").strip().upper()
                cr = clave_requerimiento(ep)
                aliases_u = {str(a or "").strip().upper() for a in (ep.get("ids_anteriores") or []) if a}
                if not ((pid_u and pid_u in presentes) or (cr and cr in presentes) or (aliases_u & presentes)):
                    copia_b = copy.deepcopy(ep)
                    copia_b["eliminado_en"] = ts_ahora
                    copia_b["eliminado_por"] = usuario or ""
                    copia_b["eliminado_legajo"] = leg_norm
                    copia_b["motivo_eliminacion"] = "ausente_en_pdf_erp"
                    copia_b["lote_eliminacion"] = lote_id
                    papelera.append(copia_b)
                    if eliminados_out is not None:
                        eliminados_out.append(cr or str(ep.get("id") or ""))
                    continue
            restantes.append(ep)
        restantes.extend(agregados)
        indice["proyectos"] = restantes

        activos_claves = set(presentes)
        for p in restantes:
            pu = str(p.get("id") or "").strip().upper()
            if pu:
                activos_claves.add(pu)
            cr = clave_requerimiento(p)
            if cr:
                activos_claves.add(cr)
            for a in (p.get("ids_anteriores") or []):
                au = str(a or "").strip().upper()
                if au:
                    activos_claves.add(au)
        papelera = [
            e for e in papelera
            if str(e.get("id") or "").strip().upper() not in activos_claves
            and clave_requerimiento(e) not in activos_claves
        ]
        if papelera:
            indice["eliminados"] = papelera[-40:]
        else:
            indice.pop("eliminados", None)
        return guardados, omitidos

    # Modo CLI interno sin legajo (mantenimiento / compatibilidad): fusiona ERP sin pisar obras de Eckert
    codigos_unicos = {c: idxs[0] for c, idxs in por_codigo_lista.items() if len(idxs) == 1}
    for p in lote_unico:
        pid = p["id"]
        pid_u = str(pid or "").strip().upper()
        creq = clave_requerimiento(p)
        if pid_u:
            presentes.add(pid_u)
        if creq:
            presentes.add(creq)
        idx_prev = elegir_mejor(por_req_lista.get(creq), p) if creq else None
        if idx_prev is None and pid_u in por_id and por_id[pid_u] not in idx_usados:
            idx_prev = por_id[pid_u]
        if idx_prev is None:
            cod_c = normalizar_codigo(p.get("codigo"))
            if cod_c and p.get("tiene_codigo") is not False and cod_c in codigos_unicos:
                cand_i = codigos_unicos[cod_c]
                cand_p = lista_exist[cand_i]
                if (not limpiar_celda(p.get("requerimiento")) or not limpiar_celda(cand_p.get("requerimiento"))) and cand_i not in idx_usados:
                    idx_prev = cand_i
        if idx_prev is not None:
            idx_usados.add(idx_prev)
            prev = lista_exist[idx_prev]
            if es_proyecto_de_encargado(prev):
                etiq_p = creq or pid
                omitidos.append(etiq_p)
                if protegidos_out is not None:
                    protegidos_out.append(etiq_p)
                continue
            if not sobrescribir:
                if actualizar_erp:
                    cambio, mezclado, _, _ = fusionar_erp_proyecto(
                        prev, p, sobrescribir_encargado=False,
                        usuario=usuario or p.get("subido_por", ""),
                        legajo=legajo or p.get("subido_legajo", ""),
                    )
                    if cambio:
                        lista_exist[idx_prev] = mezclado
                        guardados.append(creq or pid)
                        continue
                omitidos.append(creq or pid)
                continue
            p["pdf_version"] = int(prev.get("pdf_version") or 1) + (1 if reiniciar_corte else 0)
            p["corte_en"] = ahora_iso() if reiniciar_corte else str(prev.get("corte_en") or "")
            p["cargado_por_encargado"] = es_encargado(p.get("subido_legajo"))
            _fusionar_historial_pdfs(p, prev)
            lista_exist[idx_prev] = p
            guardados.append(creq or pid)
        else:
            lista_exist.append(p)
            guardados.append(creq or pid)

    if presentes and isinstance(indice.get("eliminados"), list):
        indice["eliminados"] = [
            e for e in indice["eliminados"]
            if str(e.get("id") or "").strip().upper() not in presentes
            and clave_requerimiento(e) not in presentes
        ]
    if eliminar_ausentes and presentes:
        ts = ahora_iso()
        lote_id = f"sync-{int(datetime.now(TZ_AR).timestamp())}"
        papelera = list(indice.get("eliminados") or []) if isinstance(indice.get("eliminados"), list) else []
        restantes = []
        for idx_p, p in enumerate(lista_exist):
            pid_u = str(p.get("id") or "").strip().upper()
            cr = clave_requerimiento(p)
            if idx_p in idx_usados or (pid_u and pid_u in presentes) or (cr and cr in presentes):
                restantes.append(p)
                continue
            if es_proyecto_de_encargado(p):
                restantes.append(p)
                if protegidos_out is not None:
                    protegidos_out.append(cr or p.get("id") or "")
                continue
            etiq = cr or p.get("id") or ""
            copia = copy.deepcopy(p)
            copia["eliminado_en"] = ts
            copia["eliminado_por"] = usuario or ""
            copia["eliminado_legajo"] = legajo or ""
            copia["motivo_eliminacion"] = "ausente_en_pdf_erp"
            copia["lote_eliminacion"] = lote_id
            papelera.append(copia)
            if eliminados_out is not None:
                eliminados_out.append(etiq)
        indice["proyectos"] = restantes
        if papelera:
            indice["eliminados"] = papelera[-40:]
    return guardados, omitidos

def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Indexa PDFs/Excel de proyectos en proyectos/indice.json")
    parser.add_argument("archivo", nargs="?", help="Ruta al PDF o Excel de proyecto")
    parser.add_argument("--copiar", action="store_true", help="Copia el archivo a proyectos/pdfs/")
    parser.add_argument("--sobrescribir", action="store_true", help="Reemplaza proyectos ya existentes")
    parser.add_argument("--reiniciar-corte", action="store_true", help="Al sobrescribir, toma el pendiente del nuevo PDF como base")
    parser.add_argument("--sincronizar", action="store_true", help="Considera el archivo como listado completo y mueve las obras ausentes a la papelera")
    parser.add_argument("--reindexar", action="store_true", help="Escanea todos los PDFs/Excel en proyectos/pdfs/")
    parser.add_argument("--usuario", default="", help="Nombre de quien carga")
    parser.add_argument("--legajo", default="", help="Legajo de quien carga")
    parser.add_argument("--solo-mostrar", action="store_true", help="Imprime el JSON parseado sin guardar")
    args = parser.parse_args(argv)

    maestro = cargar_maestro()

    if args.reindexar:
        DIR_PDFS.mkdir(parents=True, exist_ok=True)
        indice = leer_indice()
        total = 0
        for arch in sorted(DIR_PDFS.iterdir()):
            if arch.suffix.lower() not in (".pdf", ".xlsx", ".xls"):
                continue
            rel = f"proyectos/pdfs/{arch.name}"
            nuevos = parsear_archivo_proyecto(arch, rel, maestro=maestro,
                                              subido_por=args.usuario, subido_legajo=args.legajo)
            g, _ = fusionar_proyectos(indice, nuevos, sobrescribir=args.sobrescribir,
                                      reiniciar_corte=args.reiniciar_corte,
                                      usuario=args.usuario, legajo=args.legajo)
            total += len(g)
        guardar_indice(indice)
        print(f"Índice actualizado: {len(indice['proyectos'])} proyecto(s) totales ({total} agregado/s o actualizado/s).")
        return 0

    if not args.archivo:
        parser.print_help()
        return 1

    if args.legajo and not puede_cargar_proyectos(args.legajo):
        print(f"ERROR: legajo {args.legajo} no autorizado para cargar proyectos (solo 11123 Eckert y 10246 Vera).", file=sys.stderr)
        return 4

    ruta = Path(args.archivo).resolve()
    if not ruta.exists():
        print(f"ERROR: no existe {ruta}", file=sys.stderr)
        return 2

    nombre = sanitizar_nombre_archivo(ruta.name)
    rel = f"proyectos/pdfs/{nombre}"
    nuevos = parsear_archivo_proyecto(ruta, rel, maestro=maestro,
                                      subido_por=args.usuario, subido_legajo=args.legajo)
    if not nuevos:
        print("ERROR: no se detectaron filas válidas de materiales en el archivo.", file=sys.stderr)
        return 3

    if args.solo_mostrar:
        print(json.dumps(nuevos, ensure_ascii=False, indent=2))
        return 0

    if args.copiar:
        DIR_PDFS.mkdir(parents=True, exist_ok=True)
        destino = DIR_PDFS / nombre
        if destino.exists() and destino.resolve() != ruta:
            h_orig = hashlib.sha1(ruta.read_bytes()).hexdigest()
            h_dest = hashlib.sha1(destino.read_bytes()).hexdigest()
            if h_orig != h_dest:
                sello = datetime.now(TZ_AR).strftime("%Y%m%d-%H%M%S")
                destino = DIR_PDFS / f"{destino.stem}-{sello}{destino.suffix}"
                rel = f"proyectos/pdfs/{destino.name}"
                for p in nuevos:
                    p["archivo_pdf"] = rel
        if not destino.exists() or destino.resolve() != ruta:
            if not destino.exists():
                shutil.copy2(ruta, destino)

    indice = leer_indice()
    bajas: list[str] = []
    protegidos: list[str] = []
    unificados: list[dict[str, str]] = []
    guardados, omitidos = fusionar_proyectos(
        indice, nuevos,
        sobrescribir=args.sobrescribir,
        reiniciar_corte=args.reiniciar_corte,
        eliminar_ausentes=args.sincronizar,
        usuario=args.usuario,
        legajo=args.legajo,
        eliminados_out=bajas,
        protegidos_out=protegidos,
        unificados_out=unificados,
    )
    if guardados or bajas or unificados:
        guardar_indice(indice)
    msg = f"Guardados (nuevos/act.): {guardados} · Omitidos: {omitidos}"
    if unificados:
        msg += f" · Unificados: {[u['id'] + '->' + u['en_id'] for u in unificados]}"
    if protegidos:
        msg += f" · Protegidos (encargado almacén): {protegidos}"
    if args.sincronizar and not es_carga_solo_nuevos(args.legajo):
        msg += f" · Bajas (ausentes en PDF): {bajas}"
    print(msg)
    return 0


if __name__ == "__main__":
    sys.exit(main())
