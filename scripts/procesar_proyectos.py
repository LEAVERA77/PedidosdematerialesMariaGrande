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

TZ_AR = timezone(timedelta(hours=-3))


def es_encargado(legajo: Any) -> bool:
    return re.sub(r"[^0-9A-Za-z]", "", str(legajo or "")).upper() in ENCARGADO_LEGAJOS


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
        cod_n = normalizar_codigo(nuevo.get("codigo"))
        if cod_n and nuevo.get("tiene_codigo") is not False and cod_n != normalizar_codigo(copia.get("codigo")):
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
) -> tuple[list[str], list[str]]:
    es_carga_encargado = es_encargado(legajo)
    existentes_id = {p["id"]: i for i, p in enumerate(indice["proyectos"]) if p.get("id")}
    existentes_req: dict[str, int] = {}
    codigos_lista: dict[str, list[int]] = {}
    for i, p in enumerate(indice["proyectos"]):
        cr = clave_requerimiento(p)
        if cr:
            existentes_req[cr] = i
        cod = normalizar_codigo(p.get("codigo"))
        if cod and p.get("tiene_codigo") is not False:
            codigos_lista.setdefault(cod, []).append(i)
    codigos_unicos = {c: idxs[0] for c, idxs in codigos_lista.items() if len(idxs) == 1}
    guardados: list[str] = []
    omitidos: list[str] = []
    presentes: set[str] = set()
    idx_usados: set[int] = set()
    for p in nuevos:
        pid = p["id"]
        creq = clave_requerimiento(p)
        if pid:
            presentes.add(str(pid).strip().upper())
        if creq:
            presentes.add(creq)
        idx_prev = existentes_req.get(creq) if creq in existentes_req else existentes_id.get(pid)
        if idx_prev is None:
            cod_c = normalizar_codigo(p.get("codigo"))
            if cod_c and p.get("tiene_codigo") is not False and cod_c in codigos_unicos:
                cand_i = codigos_unicos[cod_c]
                cand_p = indice["proyectos"][cand_i]
                if (not limpiar_celda(p.get("requerimiento")) or not limpiar_celda(cand_p.get("requerimiento"))) and cand_i not in idx_usados:
                    idx_prev = cand_i
        if idx_prev is not None:
            idx_usados.add(idx_prev)
            prev = indice["proyectos"][idx_prev]
            if not es_carga_encargado and es_proyecto_de_encargado(prev):
                etiq_p = creq or pid
                omitidos.append(etiq_p)
                if protegidos_out is not None:
                    protegidos_out.append(etiq_p)
                continue
            if not sobrescribir or es_carga_encargado:
                if actualizar_erp or es_carga_encargado:
                    cambio, mezclado, _, _ = fusionar_erp_proyecto(
                        prev, p,
                        sobrescribir_encargado=es_carga_encargado,
                        usuario=usuario or p.get("subido_por", ""),
                        legajo=legajo or p.get("subido_legajo", ""),
                    )
                    if cambio:
                        indice["proyectos"][idx_prev] = mezclado
                        guardados.append(creq or pid)
                        continue
                omitidos.append(creq or pid)
                continue
            p["pdf_version"] = int(prev.get("pdf_version") or 1) + (1 if reiniciar_corte else 0)
            p["corte_en"] = ahora_iso() if reiniciar_corte else str(prev.get("corte_en") or "")
            p["cargado_por_encargado"] = es_carga_encargado or es_encargado(p.get("subido_legajo"))
            hist = list(prev.get("historial_pdfs") or [])
            if prev.get("archivo_pdf") and (prev.get("archivo_pdf") != p.get("archivo_pdf") or reiniciar_corte):
                hist.append({
                    "archivo_pdf": prev.get("archivo_pdf"),
                    "pdf_version": prev.get("pdf_version", 1),
                    "subido_en": prev.get("subido_en", ""),
                    "subido_por": prev.get("subido_por", ""),
                })
            if hist:
                p["historial_pdfs"] = hist[-20:]
            indice["proyectos"][idx_prev] = p
            existentes_id[pid] = idx_prev
            if creq:
                existentes_req[creq] = idx_prev
            guardados.append(creq or pid)
        else:
            if es_carga_encargado:
                p["cargado_por_encargado"] = True
            indice["proyectos"].append(p)
            pos = len(indice["proyectos"]) - 1
            existentes_id[pid] = pos
            if creq:
                existentes_req[creq] = pos
            guardados.append(creq or pid)

    # Quitar de la papelera cualquier obra que volvió a aparecer en el PDF
    if presentes and isinstance(indice.get("eliminados"), list):
        indice["eliminados"] = [
            e for e in indice["eliminados"]
            if str(e.get("id") or "").strip().upper() not in presentes
            and clave_requerimiento(e) not in presentes
        ]

    # Si es un PDF completo de obras aprobadas, mover las ausentes a eliminados (deshacer)
    if eliminar_ausentes and presentes:
        import copy
        ts = ahora_iso()
        lote_id = f"sync-{int(datetime.now(TZ_AR).timestamp())}"
        papelera = list(indice.get("eliminados") or []) if isinstance(indice.get("eliminados"), list) else []
        restantes = []
        for idx_p, p in enumerate(indice["proyectos"]):
            pid_u = str(p.get("id") or "").strip().upper()
            cr = clave_requerimiento(p)
            if idx_p in idx_usados or (pid_u and pid_u in presentes) or (cr and cr in presentes):
                restantes.append(p)
                continue
            if not es_carga_encargado and es_proyecto_de_encargado(p):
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
    guardados, omitidos = fusionar_proyectos(
        indice, nuevos,
        sobrescribir=args.sobrescribir,
        reiniciar_corte=args.reiniciar_corte,
        eliminar_ausentes=args.sincronizar,
        usuario=args.usuario,
        legajo=args.legajo,
        eliminados_out=bajas,
        protegidos_out=protegidos,
    )
    if guardados or bajas:
        guardar_indice(indice)
    msg = f"Guardados (nuevos/act. ERP): {guardados} · Omitidos (sin cambios): {omitidos}"
    if protegidos:
        msg += f" · Protegidos (encargado almacén): {protegidos}"
    if args.sincronizar:
        msg += f" · Bajas (ausentes en PDF): {bajas}"
    print(msg)
    return 0


if __name__ == "__main__":
    sys.exit(main())
