#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pedidos de Materiales · Almacén María Grande
----------------------------------------------------------------------------
Lógica de la GitHub Action. Recibe el pedido por la variable de entorno DATOS
(client_payload del repository_dispatch) y ESCRITURA SIEMPRE total o nada:

  · pedido nuevo      → hojas Pedidos + Detalle (estado PENDIENTE)
  · pedido_entregar   → Pedidos.ESTADO = ENTREGADO, Detalle.ESTADO = ENTREGADO
  · pedido_anular     → Pedidos.ESTADO = ANULADO    (el creador si está pendiente,
                                                       o un administrador)
  · pin_establecer    → hoja Empleados: SAL$HASH
  · pin_resetear      → hoja Empleados: celda PIN vacía (solo administradores)

El archivo Excel vive en el repositorio (Pedidos_Maria_Grande.xlsx) y es la
base de datos: la app lo lee para "Mis pedidos" y el panel del almacén.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import sys
import unicodedata
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

RAIZ = Path(__file__).resolve().parent.parent
REGISTRO = RAIZ / "Pedidos_Maria_Grande.xlsx"
MAESTRO = RAIZ / "Maestro de matrículas 2026.xlsx"
MAESTRO_XLS = RAIZ / "Maestro de matrículas 2026.xls"  # respaldo (formato viejo)
INDICE_PROYECTOS = RAIZ / "proyectos" / "indice.json"

COLUMNAS_PROYECTO_EXTRA = ["PROYECTO_ID", "REFERENCIA_PROYECTO", "PDF_VERSION"]
COLUMNAS_HOJA_PROYECTOS = [
    "PROYECTO_ID", "CÓDIGO", "REQUERIMIENTO", "REFERENCIA", "LÍNEA",
    "MATRÍCULA", "DESCRIPCIÓN", "UM", "TOTAL PDF", "ENTREGADO PDF",
    "PENDIENTE PDF", "SOLICITADO APP", "ENTREGADO APP", "DISPONIBLE",
    "ESTADO", "PEDIDOS", "ACTUALIZADO",
]

ADMIN_LEGAJOS = {"12684", "16088", "10246"}
# Encargado de suministro: despacha/entrega los pedidos.
ENCARGADO_LEGAJOS = {"11123"}
# Pueden despachar el encargado de suministro y los administradores.
PUEDEN_DESPACHAR = ADMIN_LEGAJOS | ENCARGADO_LEGAJOS
DESTINATARIOS_MAIL: list[str] = []  # sin uso; los mails reales viven en Apps Script Properties
# Cantidad de ítems: sin límite (el formato de mails e imputación lo hace válido)
MAX_ITEMS = 0
MAX_CANTIDAD = 999999.0

# Planes oficiales (los mismos Excel que usa la app).
PLAN_CUENTAS = RAIZ / "Plan_de_Cuentas.xlsx"
PLAN_CENTROS = RAIZ / "Plan de Centros de Costos.xlsx"
PLAN_USOS = RAIZ / "Plan_de_Usos.xls"
PLAN_USOS_XLSX = RAIZ / "Plan_de_Usos.xlsx"
PLAN_UBICACIONES = RAIZ / "Plan de Ubicaciones Geograficas.xls"
PLAN_UBICACIONES_XLSX = RAIZ / "Plan de Ubicaciones Geograficas.xlsx"

# Respaldo mínimo si los planes no están en el repositorio (no debería pasar:
# el workflow falla con "cuenta_invalida" y queda claro en el log).
CUENTAS_DEFECTO = [
    ("5120100", "Materiales"),
    ("1555111", "Materiales"),
    ("1550341", "Transform.De Distribucion"),
    ("1550312", "Transformadores En Reserva"),
    ("5120400", "Materiales de Seguridad"),
]
CENTROS_DEFECTO = [
    ("0000", "No Aplicable"),
    ("0253", "Almacenes"),
    ("0254", "Suministros"),
    ("0262", "Suministros"),
    ("0263", "Planificación y Gestión de Materiales"),
]
USOS_DEFECTO = [
    ("3401", "Redes 0,380/0,220 kV Obras y Depreciaciones"),
    ("3403", "Redes 0,380/0,220 kV Mantenimiento Preventivo"),
    ("3404", "Redes 0,380/0,220 kV Mantenimiento Correctivo"),
    ("3751", "S.E.T.D. 13,2/BT - 7,62/BT Obras y Depreciaciones"),
    ("3701", "S.E.T.D. 33/BT - 19,05/BT Obras y Depreciaciones"),
    ("3301", "Líneas 13,2/7,62 kV Obras y Depreciaciones"),
    ("3201", "Líneas 33/19,05 kV Obras y Depreciaciones"),
]

HOJAS = {
    "Empleados": ["LEGAJO", "APELLIDO Y NOMBRE", "PIN", "ACTIVO",
                  "PIN ACTUALIZADO", "NOTAS", "ALTA"],
    "Pedidos": ["N° PEDIDO", "FECHA", "LEGAJO", "EMPLEADO", "CÓDIGO DE OBRA",
                "CUENTA", "CENTRO DE COSTO", "LOCALIZACIÓN", "USO", "IMPUTACIÓN",
                "OBSERVACIONES", "ESTADO", "ÍTEMS", "CANTIDAD PEDIDA",
                "CANTIDAD ENTREGADA", "FECHA ENTREGA", "ENTREGADO POR",
                "DISPOSITIVO", "HUELLA"],
    "Detalle": ["N° PEDIDO", "FECHA", "LEGAJO", "CÓDIGO DE OBRA", "MATRÍCULA",
                "DESCRIPCIÓN", "UM", "CANTIDAD", "CANTIDAD ENTREGADA",
                "PENDIENTE", "CAUSA", "ESTADO"],
    "Bitacora": ["FECHA", "N° PEDIDO", "ACCIÓN", "LEGAJO", "EMPLEADO",
                 "DETALLE", "DISPOSITIVO"],
}

# Equivalencias de estados que pueda mandar el Apps Script
ACCION_ENTREGAR = {"pedido_entregar", "entregar", "ENTREGAR"}
ACCION_ANULAR = {"pedido_anular", "anular", "ANULAR"}


# ---------------------------------------------------------------------------
# Utilidades
# ---------------------------------------------------------------------------
def normalizar(t) -> str:
    """Sin acentos, sin mayúsculas, espacios simples (igual que la app)."""
    t = unicodedata.normalize("NFD", str(t or ""))
    t = "".join(c for c in t if unicodedata.category(c) != "Mn")
    return re.sub(r"\s+", " ", t).strip().lower()


def normalizar_matricula(m) -> str:
    return re.sub(r"[^0-9A-Za-z]", "", str(m or "")).upper()


def normalizar_legajo(l) -> str:
    return re.sub(r"[^0-9A-Za-z]", "", str(l or "")).upper()


def sha256(t: str) -> str:
    return hashlib.sha256(str(t).encode("utf-8")).hexdigest()


def estado_pin_valido(guardado, legajo, pin) -> bool:
    """Misma regla que Code.gs: 'SAL$HASH' | hash de 64 hex | texto plano."""
    guardado = str(guardado or "").strip()
    pin = str(pin or "").strip()
    if not guardado or not pin:
        return False
    if "$" in guardado:
        sal, _, esperado = guardado.partition("$")
        return sha256(sal + "|" + normalizar_legajo(legajo) + "|" + pin) == esperado.lower()
    if re.fullmatch(r"[a-f0-9]{64}", guardado, re.I):
        return sha256(pin) == guardado.lower()
    if guardado == pin:
        return True
    if guardado.isdigit() and pin.isdigit():
        return int(guardado) == int(pin)
    return False


def a_float(valor, defecto=0.0) -> float:
    if valor is None or str(valor).strip() == "":
        return defecto
    try:
        return float(str(valor).replace(",", "."))
    except ValueError:
        return defecto


def a_entero(valor, defecto=0) -> int:
    try:
        return int(float(str(valor).replace(",", ".")))
    except (TypeError, ValueError):
        return defecto


def cantidad_texto(n: float):
    return int(n) if float(n).is_integer() else round(float(n), 3)


# ---------------------------------------------------------------------------
# Libro de trabajo
# ---------------------------------------------------------------------------
FILL_CAB = PatternFill("solid", fgColor="0F172A")
FUENTE_CAB = Font(color="FFFFFF", bold=True)


def preparar_hoja(wb, nombre):
    if nombre in wb.sheetnames:
        return wb[nombre]
    ws = wb.create_sheet(nombre)
    columnas = HOJAS[nombre]
    ws.append(columnas)
    for c, _ in enumerate(columnas, start=1):
        celda = ws.cell(row=1, column=c)
        celda.fill = FILL_CAB
        celda.font = FUENTE_CAB
        celda.alignment = Alignment(horizontal="center")
    ws.freeze_panes = "A2"
    anchos = {"A": 16, "B": 98, "C": 12} if nombre == "Empleados" else None
    if anchos:
        for col, ancho in anchos.items():
            ws.column_dimensions[col].width = ancho
    return ws


def abrir_registro() -> Workbook:
    if REGISTRO.exists():
        wb = load_workbook(REGISTRO)
    else:
        wb = Workbook()
        wb.remove(wb.active)
    for nombre in ("Empleados", "Pedidos", "Detalle", "Bitacora"):
        preparar_hoja(wb, nombre)
    ajustar_anchos(wb)
    return wb


def ajustar_anchos(wb):
    """Anchos de columna legibles (solo la primera vez, si están sin configurar)."""
    ws_p = wb["Pedidos"]
    if ws_p.column_dimensions["A"].width in (None, 13) or ws_p.column_dimensions["A"].width < 18:
        anchos = {"A": 26, "B": 18, "C": 10, "D": 30, "E": 15, "F": 40,
                  "G": 12, "H": 8, "I": 12, "J": 18, "K": 22, "L": 30, "M": 16, "N": 18}
        for col, ancho in anchos.items():
            ws_p.column_dimensions[col].width = ancho
    ws_d = wb["Detalle"]
    if ws_d.column_dimensions["B"].width in (None, 13) or ws_d.column_dimensions["B"].width < 18:
        anchos = {"A": 26, "B": 18, "C": 10, "D": 15, "E": 16, "F": 60, "G": 12, "H": 12, "I": 12}
        for col, ancho in anchos.items():
            ws_d.column_dimensions[col].width = ancho
        wb["Bitacora"].column_dimensions["F"].width = 60


def filas_como_dict(ws):
    """Devuelve (encabezados, [dict por fila]) de una hoja."""
    filas = list(ws.iter_rows(values_only=True))
    if not filas:
        return [], []
    cabecera = [str(c).strip().upper() if c is not None else "" for c in filas[0]]
    registros = []
    for fila in filas[1:]:
        if fila is None or all(v in (None, "") for v in fila):
            continue
        registros.append({cabecera[i]: fila[i] if i < len(fila) else None
                          for i in range(len(cabecera))})
    return cabecera, registros


def asegurar_columnas(ws, nombres):
    """Agrega al final de la fila 1 las columnas faltantes sin mover las existentes."""
    cab = [str(ws.cell(row=1, column=c).value or "").strip().upper()
           for c in range(1, ws.max_column + 1)]
    # Quitar vacías del extremo derecho
    while cab and cab[-1] == "":
        cab.pop()
    for nombre in nombres:
        clave = str(nombre).strip().upper()
        if clave in cab:
            continue
        col_idx = len(cab) + 1
        celda = ws.cell(row=1, column=col_idx, value=clave)
        celda.fill = FILL_CAB
        celda.font = FUENTE_CAB
        celda.alignment = Alignment(horizontal="center")
        cab.append(clave)
    return cab


def ids_proyecto_set(proyecto: dict | None) -> set[str]:
    """Devuelve en mayúsculas el id canónico y los ids_anteriores absorbidos al unificar."""
    if not isinstance(proyecto, dict):
        return set()
    res: set[str] = set()
    pid = str(proyecto.get("id") or "").strip().upper()
    if pid:
        res.add(pid)
    for alias in (proyecto.get("ids_anteriores") or []):
        a = str(alias or "").strip().upper()
        if a:
            res.add(a)
    return res


def cargar_indice_proyectos() -> dict[str, dict]:
    """Lee proyectos/indice.json y devuelve {id: proyecto} (un único registro por obra)."""
    if not INDICE_PROYECTOS.exists():
        return {}
    try:
        data = json.loads(INDICE_PROYECTOS.read_text(encoding="utf-8"))
        lista = data.get("proyectos") if isinstance(data, dict) else []
        if not isinstance(lista, list):
            return {}
        return {str(p.get("id") or "").strip(): p for p in lista if isinstance(p, dict) and p.get("id")}
    except Exception:
        return {}


def buscar_proyecto_en_indice(indice: dict[str, dict], proyecto_id: str) -> dict | None:
    """Busca un proyecto por id exacto o por alias en ids_anteriores."""
    pid = str(proyecto_id or "").strip()
    if not pid or not indice:
        return None
    if pid in indice:
        return indice[pid]
    pid_u = pid.upper()
    for p in indice.values():
        if pid_u in ids_proyecto_set(p):
            return p
    return None


def armar_imputacion_pendiente(cuenta, centro_costo, ubicacion, obra, imp_completa: bool = False) -> str:
    cta = re.sub(r"[^0-9]", "", str(cuenta or ""))
    cc = re.sub(r"[^0-9A-Za-z]", "", str(centro_costo or "")).upper()
    ub = re.sub(r"[^0-9A-Za-z]", "", str(ubicacion or "")).upper()
    cod = re.sub(r"[^0-9A-Za-z]", "", str(obra or "")).upper()
    if imp_completa:
        return f"1-E-{cta or 'PENDIENTE'}-{cc or 'PENDIENTE'}-{ub or 'PENDIENTE'}-PENDIENTE-{cod or '00000000'}"
    if not (cta and cc and ub and cod):
        return ""
    return f"1-E-{cta}-{cc}-{ub}-PENDIENTE-{cod}"


def calcular_saldos_proyecto(wb, proyecto: dict) -> dict[str, dict]:
    """Misma regla de saldos que Nucleo.calcularEstadoProyecto (evita duplicados)."""
    ids_validos = ids_proyecto_set(proyecto)
    pdf_version = a_entero(proyecto.get("pdf_version"), 1) or 1
    corte_en = str(proyecto.get("corte_en") or "").strip()

    _, pedidos = filas_como_dict(wb["Pedidos"])
    _, detalles = filas_como_dict(wb["Detalle"])

    meta_pedidos = {}
    for p in pedidos:
        p_pid = str(p.get("PROYECTO_ID") or "").strip().upper()
        if not p_pid or p_pid not in ids_validos:
            continue
        est = str(p.get("ESTADO") or "PENDIENTE").strip().upper()
        if est == "ANULADO":
            continue
        nro = str(p.get("N° PEDIDO") or "").strip().upper()
        if not nro:
            continue
        p_ver = a_entero(p.get("PDF_VERSION"), 1) or 1
        meta_pedidos[nro] = {"estado": est, "pdf_version": p_ver, "fecha": str(p.get("FECHA") or "")}

    movs_por_mat: dict[str, list[dict]] = {}
    refs: dict[str, list[str]] = {}
    for d in detalles:
        nro = str(d.get("N° PEDIDO") or "").strip().upper()
        info = meta_pedidos.get(nro)
        if not info:
            continue
        mat = normalizar_matricula(d.get("MATRÍCULA"))
        if not mat:
            continue
        cant = a_float(d.get("CANTIDAD"), 0.0)
        ent = a_float(d.get("CANTIDAD ENTREGADA"), 0.0)
        pend = max(0.0, round(cant - ent, 3)) if info["estado"] in ("PENDIENTE", "PARCIAL") else 0.0
        movs_por_mat.setdefault(mat, []).append({
            "nro": nro, "fecha": info["fecha"], "ver": info["pdf_version"], "ent": ent, "pend": pend,
        })
        refs.setdefault(mat, [])
        if nro not in refs[mat]:
            refs[mat].append(nro)

    saldos: dict[str, dict] = {}
    for it in (proyecto.get("items") or []):
        mat = normalizar_matricula(it.get("matricula"))
        if not mat:
            continue
        tot_pdf = a_float(it.get("cantidad_total"), 0.0)
        ent_pdf = a_float(it.get("cantidad_entregada_pdf"), 0.0)
        pend_raw = it.get("cantidad_pendiente_pdf")
        pend_pdf = a_float(pend_raw, max(0.0, tot_pdf - ent_pdf)) if pend_raw is not None else max(0.0, tot_pdf - ent_pdf)
        corte_item = a_entero(it.get("corte_version"), 0) or 0
        version_corte = corte_item if corte_item > 1 else (pdf_version if corte_en else 0)
        movs_ord = sorted(
            [{"ver": m["ver"], "fecha": m["fecha"], "nro": m["nro"], "ent": m["ent"], "ent_rest": m["ent"], "pend_rest": m["pend"]}
             for m in movs_por_mat.get(mat, [])],
            key=lambda x: (x["ver"], x["fecha"], x["nro"]),
        )
        ea = round(sum(m["ent"] for m in movs_ord if m["ent"] > 0 and (not version_corte or m["ver"] >= version_corte)), 3)
        cortes_lista = sorted(
            [c for c in (it.get("erp_cortes") or []) if isinstance(c, dict)],
            key=lambda c: a_entero(c.get("ver"), 0) or 0,
        )
        if cortes_lista:
            for c in cortes_lista:
                c_ver = a_entero(c.get("ver"), 0) or 0
                delta = a_float(c.get("delta"), a_float(c.get("ent_despues"), 0.0) - a_float(c.get("ent_antes"), 0.0)) if c.get("delta") is not None else (a_float(c.get("ent_despues"), 0.0) - a_float(c.get("ent_antes"), 0.0))
                delta = round(delta, 3)
                if c_ver <= 0 or delta <= 0:
                    continue
                for m in movs_ord:
                    if delta <= 0:
                        break
                    if m["ver"] >= c_ver or m["ent_rest"] <= 0:
                        continue
                    usa = round(min(delta, m["ent_rest"]), 3)
                    m["ent_rest"] = round(m["ent_rest"] - usa, 3)
                    delta = round(delta - usa, 3)
                for m in movs_ord:
                    if delta <= 0:
                        break
                    if m["ver"] >= c_ver or m["pend_rest"] <= 0:
                        continue
                    usa = round(min(delta, m["pend_rest"]), 3)
                    m["pend_rest"] = round(m["pend_rest"] - usa, 3)
                    delta = round(delta - usa, 3)
        elif version_corte > 0:
            for m in movs_ord:
                if m["ver"] < version_corte:
                    m["pend_rest"] = 0.0
        if pend_pdf <= 0 and ent_pdf > 0:
            for m in movs_ord:
                m["pend_rest"] = 0.0
        ca = round(sum(m["pend_rest"] for m in movs_ord), 3)
        disp = max(0.0, round(pend_pdf - ea - ca, 3))
        saldos[mat] = {
            "total_pdf": tot_pdf,
            "entregada_pdf": ent_pdf,
            "pendiente_pdf": pend_pdf,
            "entregada_app": ea,
            "en_curso_app": ca,
            "disponible": disp,
            "pedidos": refs.get(mat, []),
        }
    return saldos


def actualizar_hoja_proyectos(wb):
    """Regenera la hoja 'Proyectos' del Excel con el saldo actualizado de cada PDF."""
    indice = cargar_indice_proyectos()
    if not indice:
        return
    if "Proyectos" in wb.sheetnames:
        ws = wb["Proyectos"]
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
    else:
        ws = wb.create_sheet("Proyectos")
        ws.append(COLUMNAS_HOJA_PROYECTOS)
        for c, _ in enumerate(COLUMNAS_HOJA_PROYECTOS, start=1):
            celda = ws.cell(row=1, column=c)
            celda.fill = FILL_CAB
            celda.font = FUENTE_CAB
            celda.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "A2"
        anchos = {
            "A": 22, "B": 12, "C": 14, "D": 40, "E": 8, "F": 14, "G": 48,
            "H": 10, "I": 12, "J": 14, "K": 14, "L": 15, "M": 14, "N": 12,
            "O": 14, "P": 28, "Q": 18,
        }
        for col, ancho in anchos.items():
            ws.column_dimensions[col].width = ancho

    ahora = datetime.now().strftime("%Y-%m-%d %H:%M")
    for proy in indice.values():
        saldos = calcular_saldos_proyecto(wb, proy)
        for idx_it, it in enumerate(proy.get("items") or [], start=1):
            mat = normalizar_matricula(it.get("matricula"))
            s = saldos.get(mat) or {}
            disp = s.get("disponible", 0.0)
            ca = s.get("en_curso_app", 0.0)
            pend_pdf = s.get("pendiente_pdf", 0.0)
            if (pend_pdf <= 0 and s.get("entregada_pdf", 0.0) > 0) or (pend_pdf <= 0 and ca <= 0):
                est = "ENTREGADO ERP"
            elif disp <= 0 and ca <= 0:
                est = "COMPLETO"
            elif disp <= 0 and ca > 0:
                est = "SOLICITADO"
            elif s.get("entregada_app", 0.0) > 0 or ca > 0 or s.get("entregada_pdf", 0.0) > 0:
                est = "PARCIAL"
            else:
                est = "PENDIENTE"
            ln_raw = it.get("linea")
            ln_str = str(ln_raw if ln_raw is not None else "").strip()
            ln_m = re.fullmatch(r"0*([1-9]\d*)(?:[.,]0+)?", ln_str)
            ln_val = int(ln_m.group(1)) if ln_m else idx_it
            ws.append([
                proy.get("id", ""),
                proy.get("codigo", ""),
                proy.get("requerimiento", ""),
                proy.get("referencia", ""),
                ln_val,
                mat,
                str(it.get("descripcion") or ""),
                str(it.get("um") or "Pieza"),
                cantidad_texto(s.get("total_pdf", 0.0)),
                cantidad_texto(s.get("entregada_pdf", 0.0)),
                cantidad_texto(pend_pdf),
                cantidad_texto(ca),
                cantidad_texto(s.get("entregada_app", 0.0)),
                cantidad_texto(disp),
                est,
                ", ".join(s.get("pedidos") or []),
                ahora,
            ])


def buscar_empleado(wb, legajo):
    ws = wb["Empleados"]
    legajo = normalizar_legajo(legajo)
    for fila in range(2, ws.max_row + 1):
        if normalizar_legajo(ws.cell(row=fila, column=1).value) == legajo:
            return fila
    return None


def agregar_bitacora(wb, datos, accion, legajo, empleado, detalle):
    ws = wb["Bitacora"]
    disp = datos.get("dispositivo") or {}
    ws.append([
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        str(datos.get("nro_pedido") or datos.get("pedido") or datos.get("numero") or ""),
        accion,
        legajo,
        empleado,
        detalle,
        str(disp.get("id") or "") if isinstance(disp, dict) else "",
    ])


# ---------------------------------------------------------------------------
# Maestro de matrículas (para validar los ítems del pedido)
# ---------------------------------------------------------------------------
def _leer_filas_xlsx(ruta):
    wb = load_workbook(ruta, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    filas = list(ws.iter_rows(values_only=True))
    wb.close()
    return filas


def _leer_filas_xls(ruta):
    import xlrd  # solo se necesita si el maestro está en formato .xls
    libro = xlrd.open_workbook(ruta)
    hoja = libro.sheet_by_index(0)
    return [tuple(hoja.row_values(f)) for f in range(hoja.nrows)]


def cargar_maestro():
    """Índice {matrícula: datos} desde el maestro del repositorio (.xlsx o .xls)."""
    if MAESTRO.exists():
        filas = _leer_filas_xlsx(MAESTRO)
    elif MAESTRO_XLS.exists():
        try:
            filas = _leer_filas_xls(MAESTRO_XLS)
        except ImportError:
            print("AVISO: el maestro está en .xls y falta xlrd; se valida sin maestro.")
            return None
    else:
        return None

    indice = {}
    for i, fila in enumerate(filas):
        if i == 0 or not fila or fila[0] is None:
            continue
        matricula = normalizar_matricula(fila[0])
        descripcion = str(fila[1] or "").strip()
        um = str(fila[2] or "").strip() or "Pieza"
        if matricula and descripcion:
            indice[matricula] = {"matricula": matricula, "descripcion": descripcion, "um": um}
    return indice


# ---------------------------------------------------------------------------
# Cuentas, usos e imputación contable
# ---------------------------------------------------------------------------
CATALOGOS = RAIZ / "cuentas_usos.xlsx"


def normalizar_obra(o) -> str:
    return re.sub(r"[^0-9A-Za-z]", "", str(o or "")).upper()[:8]


def armar_imputacion(cuenta, centro_costo, ubicacion, uso, obra) -> str:
    """Formato fijo de 5 bloques:
    1-E-(cuenta)-(centro de costo)-(localizacion)-(uso)-(codigo)
    Ej.: 1-E-1555111-0642-3320-3401-26P01M01
    """
    cta = re.sub(r"[^0-9]", "", str(cuenta or ""))
    cc = re.sub(r"[^0-9A-Za-z]", "", str(centro_costo or "")).upper()
    ub = re.sub(r"[^0-9A-Za-z]", "", str(ubicacion or "")).upper()
    us = re.sub(r"[^0-9]", "", str(uso or ""))
    cod = re.sub(r"[^0-9A-Za-z]", "", str(obra or "")).upper()
    if not (cta and cc and ub and us and cod):
        return ""
    return f"1-E-{cta}-{cc}-{ub}-{us}-{cod}"


PATRON_IMPUTACION = re.compile(
    r"^1-E-[0-9]{7}-[0-9A-Z]{4}-[0-9A-Z]{4}-[0-9]{4,5}-[0-9A-Z]{8}$"
)


SALTO = "\n"

_INVISIBLES = dict.fromkeys(map(ord, "\u202a\u202b\u202c\u202d\u202e\u200e\u200f\u200b\ufeff"), None)
_CACHE_PLANES: dict[str, dict[str, str]] = {}


def _limpiar(valor) -> str:
    texto = str(valor if valor is not None else "").translate(_INVISIBLES)
    return re.sub(r"\s+", " ", texto.replace("\r", " ").replace("\n", " ")).strip()


def _sin_acentos(texto: str) -> str:
    t = unicodedata.normalize("NFD", str(texto or ""))
    return "".join(c for c in t if unicodedata.category(c) != "Mn").lower()


def _filas_de(ruta: Path):
    if ruta.suffix.lower() == ".xlsx":
        wb = load_workbook(ruta, read_only=True, data_only=True)
        try:
            hoja = wb[wb.sheetnames[0]]
            return [list(f) for f in hoja.iter_rows(values_only=True)]
        finally:
            wb.close()
    import xlrd
    libro = xlrd.open_workbook(str(ruta))
    hoja = libro.sheet_by_index(0)
    return [[hoja.cell_value(r, c) for c in range(hoja.ncols)] for r in range(hoja.nrows)]


def leer_plan(ruta: Path, encabezado: str) -> dict[str, str]:
    """
    Lee un plan oficial y devuelve {codigo: nombre}.
    Se busca la fila de encabezado (Cuenta / Centro de Costo / Uso) y se toman
    el código de la columna A y la descripción de la columna "Descripción".
    """
    clave = str(ruta)
    if clave in _CACHE_PLANES:
        return _CACHE_PLANES[clave]
    datos: dict[str, str] = {}
    if not ruta.exists():
        _CACHE_PLANES[clave] = datos
        return datos
    try:
        filas = _filas_de(ruta)
        cabecera = -1
        for i, fila in enumerate(filas[:40]):
            for celda in fila[:3]:
                if _sin_acentos(_limpiar(celda)).startswith(encabezado.lower()):
                    cabecera = i
                    break
            if cabecera >= 0:
                break
        if cabecera < 0:
            _CACHE_PLANES[clave] = datos
            return datos
        titulos = [_sin_acentos(_limpiar(c)) for c in filas[cabecera]]
        col_nombre = next((j for j, t in enumerate(titulos) if t.startswith("descrip")), 1)
        col_activo = next((j for j, t in enumerate(titulos) if t.startswith("activ")), None)
        for fila in filas[cabecera + 1:]:
            if not fila:
                continue
            crudo = _limpiar(fila[0])
            if re.fullmatch(r"\d+\.0+", crudo):
                crudo = crudo.split(".")[0]
            codigo = re.sub(r"[^0-9A-Za-z]", "", crudo).upper()
            nombre = _limpiar(fila[col_nombre]) if len(fila) > col_nombre else ""
            if not codigo or not nombre or codigo in datos:
                continue
            if nombre.lower().startswith(("total", "fin de informe", "descripci")):
                continue
            if col_activo is not None and len(fila) > col_activo:
                if _sin_acentos(_limpiar(fila[col_activo])).startswith(("no", "false", "0")):
                    continue
            if not re.fullmatch(r"[0-9]{4,8}", codigo):
                continue
            datos[codigo] = nombre
    except Exception:  # noqa: BLE001 - un plan roto no debe tumbar el pedido
        datos = {}
    _CACHE_PLANES[clave] = datos
    return datos


def plan_cuentas() -> dict[str, str]:
    return leer_plan(PLAN_CUENTAS, "cuenta") or dict(CUENTAS_DEFECTO)


def plan_centros() -> dict[str, str]:
    return leer_plan(PLAN_CENTROS, "centro de costo") or dict(CENTROS_DEFECTO)


def plan_usos() -> dict[str, str]:
    return leer_plan(PLAN_USOS, "uso") or leer_plan(PLAN_USOS_XLSX, "uso") or dict(USOS_DEFECTO)


def plan_ubicaciones() -> dict[str, str]:
    return (leer_plan(PLAN_UBICACIONES, "ubic")
            or leer_plan(PLAN_UBICACIONES_XLSX, "ubic")
            or {})


def _leer_catalogo(nombre_hoja, minimo_largo, maximo_largo):
    """Lee una hoja de cuentas_usos.xlsx: col A código, col B nombre."""
    if not CATALOGOS.exists():
        return {}
    try:
        wb = load_workbook(CATALOGOS, read_only=True, data_only=True)
        if nombre_hoja not in wb.sheetnames:
            wb.close()
            return {}
        ws = wb[nombre_hoja]
        datos = {}
        for i, fila in enumerate(ws.iter_rows(values_only=True)):
            if i == 0 or not fila or fila[0] is None:
                continue
            codigo = re.sub(r"[^0-9]", "", str(fila[0]))
            nombre = re.sub(r"\s+", " ", str(fila[1] or "")).strip()
            if minimo_largo <= len(codigo) <= maximo_largo and nombre:
                datos[codigo] = nombre
        wb.close()
        return datos
    except Exception:  # noqa: BLE001 - un catalogo roto no debe frenar el pedido
        return {}


def cargar_cuentas_personalizadas():
    return _leer_catalogo("Cuentas", 4, 10)


def cargar_usos_personalizados():
    return _leer_catalogo("Usos", 4, 4)


def cargar_nombres_cuentas():
    nombres = plan_cuentas()
    nombres.update(cargar_cuentas_personalizadas())
    return nombres


def cargar_nombres_centros():
    return plan_centros()


def cargar_nombres_ubicaciones():
    return plan_ubicaciones()


def cargar_nombres_usos():
    nombres = plan_usos()
    nombres.update(cargar_usos_personalizados())
    return nombres


# ---------------------------------------------------------------------------
# Validación del pedido (todo o nada)
# ---------------------------------------------------------------------------
class ErrorPedido(Exception):
    pass


def validar_pedido(datos, wb, maestro):
    legajo = normalizar_legajo(datos.get("legajo"))
    if not legajo:
        raise ErrorPedido("falta_legajo")
    fila_emp = buscar_empleado(wb, legajo)
    if fila_emp is None:
        raise ErrorPedido("legajo_inexistente")
    ws_e = wb["Empleados"]
    activo = str(ws_e.cell(row=fila_emp, column=4).value or "SI").strip().upper()
    empleado = str(ws_e.cell(row=fila_emp, column=2).value or datos.get("usuario") or "").strip()
    if activo in ("NO", "FALSE", "0"):
        raise ErrorPedido("legajo_inactivo")

    proyecto_id = re.sub(r"\s+", " ", str(datos.get("proyecto_id") or "")).strip()[:120]
    proyecto_referencia = re.sub(r"\s+", " ", str(datos.get("proyecto_referencia") or "")).strip()[:200]
    pdf_version = a_entero(datos.get("pdf_version"), 1) or 1
    proyecto_info = buscar_proyecto_en_indice(cargar_indice_proyectos(), proyecto_id) if proyecto_id else None
    proyecto_items_map = {}
    if proyecto_info:
        for pit in (proyecto_info.get("items") or []):
            pm = normalizar_matricula(pit.get("matricula"))
            if pm:
                proyecto_items_map[pm] = pit

    cuenta_raw = re.sub(r"[^0-9]", "", str(datos.get("cuenta") or ""))
    centro_raw = re.sub(r"[^0-9A-Za-z]", "", str(datos.get("centro_costo") or datos.get("centroCosto") or "")).upper()[:8]
    imputacion_en_entrega = bool(proyecto_id) and (
        bool(datos.get("imputacion_en_entrega"))
        or (proyecto_info is not None and not proyecto_info.get("tiene_codigo") and not cuenta_raw and not centro_raw)
    )
    uso_en_entrega = imputacion_en_entrega or (bool(datos.get("uso_en_entrega")) and bool(proyecto_id))

    obra = normalizar_obra(datos.get("obra") or datos.get("codigo_obra"))
    if not obra and imputacion_en_entrega:
        obra = "00000000"
    if not re.fullmatch(r"[0-9A-Z]{8}", obra):
        raise ErrorPedido("codigo_obra_invalido")

    cuenta = cuenta_raw
    if cuenta:
        cuentas_validas = dict(plan_cuentas())
        cuentas_validas.update({c: n for c, n in cargar_cuentas_personalizadas().items()})
        if cuenta not in cuentas_validas:
            raise ErrorPedido("cuenta_invalida")
    elif not imputacion_en_entrega:
        raise ErrorPedido("cuenta_invalida")

    centro_costo = centro_raw
    if centro_costo:
        centros_validos = dict(plan_centros())
        centros_validos.update({c: n for c, n in _leer_catalogo("Centros", 1, 8).items()})
        if centro_costo not in centros_validos:
            raise ErrorPedido("centro_costo_no_en_plan")
    elif not imputacion_en_entrega:
        raise ErrorPedido("centro_costo_invalido")

    ubicacion = re.sub(r"[^0-9A-Za-z]", "", str(
        datos.get("ubicacion") or datos.get("localizacion") or "")).upper()[:8]
    if ubicacion:
        ubicaciones_validas = dict(plan_ubicaciones())
        ubicaciones_validas.update({u: n for u, n in _leer_catalogo("Ubicaciones", 4, 8).items()})
        if ubicacion not in ubicaciones_validas:
            raise ErrorPedido("ubicacion_no_en_plan")
    elif not imputacion_en_entrega:
        raise ErrorPedido("ubicacion_invalida")

    uso = re.sub(r"[^0-9]", "", str(datos.get("uso") or datos.get("uso_codigo") or ""))
    usos_validos = dict(plan_usos())
    usos_validos.update({u: n for u, n in cargar_usos_personalizados().items()})
    if uso:
        if uso not in usos_validos:
            raise ErrorPedido("uso_invalido")
    elif not uso_en_entrega:
        raise ErrorPedido("uso_invalido")

    observaciones = re.sub(r"\s+", " ", str(datos.get("observaciones") or "")).strip()
    if len(observaciones) < 3 or len(observaciones) > 500:
        raise ErrorPedido("observaciones_invalidas")

    if cuenta and centro_costo and ubicacion and uso:
        imputacion = armar_imputacion(cuenta, centro_costo, ubicacion, uso, obra)
        if not imputacion or not PATRON_IMPUTACION.match(imputacion):
            raise ErrorPedido("imputacion_invalida")
    else:
        imputacion = armar_imputacion_pendiente(
            cuenta, centro_costo, ubicacion, obra, imp_completa=imputacion_en_entrega
        )
        if not imputacion:
            raise ErrorPedido("imputacion_invalida")

    items = datos.get("items")
    if not isinstance(items, list) or not items:
        raise ErrorPedido("sin_items")
    if MAX_ITEMS and len(items) > MAX_ITEMS:
        raise ErrorPedido("demasiados_items")

    limpios = []
    for it in items:
        if not isinstance(it, dict):
            raise ErrorPedido("item_invalido")
        matricula = normalizar_matricula(it.get("matricula"))
        cantidad = a_float(it.get("cantidad"), 0.0)
        if not matricula:
            raise ErrorPedido("item_sin_matricula")
        if cantidad <= 0 or cantidad > MAX_CANTIDAD:
            raise ErrorPedido("cantidad_invalida")
        if maestro is not None:
            if matricula in maestro:
                info = maestro[matricula]
                descripcion, um = info["descripcion"], info["um"]
            elif matricula in proyecto_items_map:
                pit = proyecto_items_map[matricula]
                descripcion = re.sub(r"\s+", " ", str(pit.get("descripcion") or it.get("descripcion") or "")).strip()
                um = str(pit.get("um") or it.get("um") or "").strip() or "Pieza"
            else:
                raise ErrorPedido("matricula_no_en_maestro")
        else:
            descripcion = re.sub(r"\s+", " ", str(it.get("descripcion") or "")).strip()
            um = str(it.get("um") or "").strip() or "Pieza"
        if not descripcion:
            raise ErrorPedido("item_sin_descripcion")
        limpios.append({
            "matricula": matricula,
            "descripcion": descripcion,
            "um": um,
            "cantidad": cantidad,
        })

    # Materiales repetidos: se suman en una sola línea
    unicos = {}
    for it in limpios:
        if it["matricula"] in unicos:
            unicos[it["matricula"]]["cantidad"] += it["cantidad"]
        else:
            unicos[it["matricula"]] = dict(it)
    limpios = list(unicos.values())

    # Control antiduplicados del lado del servidor para pedidos de proyecto
    if proyecto_info:
        saldos = calcular_saldos_proyecto(wb, proyecto_info)
        for it in limpios:
            s = saldos.get(it["matricula"])
            if s is None:
                continue
            if it["cantidad"] > s["disponible"] + 0.0001:
                raise ErrorPedido(
                    f"excede_pendiente_proyecto ({it['matricula']}: "
                    f"pedido {cantidad_texto(it['cantidad'])}, "
                    f"disponible {cantidad_texto(s['disponible'])})"
                )

    total = sum(it["cantidad"] for it in limpios)

    return {
        "legajo": legajo,
        "empleado": empleado,
        "obra": obra,
        "ubicacion": ubicacion,
        "cuenta": cuenta,
        "centro_costo": centro_costo,
        "uso": uso,
        "imputacion": imputacion,
        "observaciones": observaciones,
        "items": limpios,
        "total": total,
        "fecha": str(datos.get("fecha") or datetime.now().strftime("%Y-%m-%d %H:%M")),
        "proyecto_id": proyecto_id,
        "proyecto_referencia": proyecto_referencia,
        "uso_en_entrega": uso_en_entrega,
        "pdf_version": pdf_version,
    }


# ---------------------------------------------------------------------------
# Operaciones
# ---------------------------------------------------------------------------
def crear_pedido(datos):
    wb = abrir_registro()
    maestro = cargar_maestro()
    pedido = validar_pedido(datos, wb, maestro)

    nro = str(datos.get("nro_pedido") or datos.get("pedido") or datos.get("numero") or "").strip().upper()
    if not re.fullmatch(r"P-[0-9]{8}-[0-9]{6}-[0-9]{4}", nro):
        ahora = datetime.now()
        nro = "P-" + ahora.strftime("%Y%m%d-%H%M%S") + "-" + str(ahora.microsecond).zfill(6)[:4]

    _, existentes = filas_como_dict(wb["Pedidos"])
    if any(str(r.get("N° PEDIDO") or "").strip().upper() == nro for r in existentes):
        raise ErrorPedido("pedido_duplicado")

    disp = datos.get("dispositivo") if isinstance(datos.get("dispositivo"), dict) else {}
    ws_p = wb["Pedidos"]
    cab_p, _ = filas_como_dict(ws_p)
    necesita_cols_proy = bool(pedido.get("proyecto_id")) or ("PROYECTO_ID" in cab_p)
    if necesita_cols_proy:
        cab_p = asegurar_columnas(ws_p, COLUMNAS_PROYECTO_EXTRA)
    ws_p.append([
        nro,                                   # N° PEDIDO
        pedido["fecha"],                       # FECHA
        pedido["legajo"],                      # LEGAJO
        pedido["empleado"],                    # EMPLEADO
        pedido["obra"],                        # CÓDIGO DE OBRA
        pedido["cuenta"],                      # CUENTA
        pedido["centro_costo"],                # CENTRO DE COSTO
        pedido["ubicacion"],                   # LOCALIZACIÓN
        pedido["uso"],                         # USO
        pedido["imputacion"],                  # IMPUTACIÓN
        pedido["observaciones"],               # OBSERVACIONES
        "PENDIENTE",                           # ESTADO
        len(pedido["items"]),                  # ÍTEMS
        cantidad_texto(pedido["total"]),       # CANTIDAD PEDIDA
        0,                                     # CANTIDAD ENTREGADA
        "",                                    # FECHA ENTREGA
        "",                                    # ENTREGADO POR
        str(disp.get("id") or ""),             # DISPOSITIVO
        str(disp.get("huella") or ""),         # HUELLA
    ])
    if necesita_cols_proy and pedido.get("proyecto_id"):
        fila_nueva = ws_p.max_row
        ws_p.cell(row=fila_nueva, column=cab_p.index("PROYECTO_ID") + 1, value=pedido["proyecto_id"])
        ws_p.cell(row=fila_nueva, column=cab_p.index("REFERENCIA_PROYECTO") + 1, value=pedido.get("proyecto_referencia") or "")
        ws_p.cell(row=fila_nueva, column=cab_p.index("PDF_VERSION") + 1, value=int(pedido.get("pdf_version") or 1))
    ws_d = wb["Detalle"]
    for it in pedido["items"]:
        ws_d.append([
            nro, pedido["fecha"], pedido["legajo"], pedido["obra"],
            it["matricula"], it["descripcion"], it["um"],
            cantidad_texto(it["cantidad"]),    # CANTIDAD
            0,                                 # CANTIDAD ENTREGADA
            cantidad_texto(it["cantidad"]),    # PENDIENTE
            "",                                # CAUSA
            "PENDIENTE",                       # ESTADO
        ])
    agregar_bitacora(wb, {**datos, "nro_pedido": nro}, "PEDIDO", pedido["legajo"],
                     pedido["empleado"],
                     f"{len(pedido['items'])} ítem(s) · {cantidad_texto(pedido['total'])} en total · "
                     f"obra {pedido['obra']} · imputación {pedido['imputacion']}"
                     + (f" · ubicación {pedido['ubicacion']}" if pedido.get("ubicacion") else "")
                     + (f" · proyecto {pedido['proyecto_id']}" if pedido.get("proyecto_id") else ""))

    if pedido.get("proyecto_id"):
        actualizar_hoja_proyectos(wb)

    wb.save(REGISTRO)

    # Aviso por mail al encargado de suministro y a los responsables (no frena el pedido).
    enviar_mails_async(_asunto_mail("NUEVO PEDIDO", nro, pedido.get("obra"), pedido.get("observaciones"), proyecto_id=pedido.get("proyecto_id"), referencia=pedido.get("proyecto_referencia")), armar_mail_pedido(nro, pedido))
    return f"pedido {nro} registrado con {len(pedido['items'])} ítem(s)"


def obtener_numero(datos) -> str:
    return str(datos.get("nro_pedido") or datos.get("pedido") or datos.get("numero") or "").strip().upper()


def operador_autorizado(datos, solo_admin=False):
    legajo = normalizar_legajo(datos.get("legajo"))
    admin = normalizar_legajo(datos.get("admin_legajo"))
    permitidos = ADMIN_LEGAJOS if solo_admin else PUEDEN_DESPACHAR
    if legajo in permitidos and (not admin or admin == legajo):
        return legajo
    return None


def creador_autorizado(datos, legajo_pedido):
    """Anulación por parte de quien hizo el pedido.

    Devuelve el legajo del operador si es el CREADOR del pedido (y no hay un
    admin distinto mandando la orden). Es la vía para que un empleado común
    borre su propio pedido antes de que el almacén lo despache.
    """
    operador = normalizar_legajo(datos.get("legajo"))
    admin = normalizar_legajo(datos.get("admin_legajo"))
    pedido = normalizar_legajo(legajo_pedido)
    if not operador or not pedido:
        return None
    if operador != pedido:
        return None
    # si viene un admin distinto, manda la vía de administración
    if admin and admin != operador:
        return None
    return operador


def _fila_pedido(ws_p, cabecera, nro):
    for i, fila in enumerate(ws_p.iter_rows(min_row=2, values_only=True), start=2):
        if str(fila[0] or "").strip().upper() == nro:
            return i, {cabecera[k]: fila[k] for k in range(len(cabecera)) if k < len(fila)}
    return None, None


def _texto_causa(valor) -> str:
    return re.sub(r"\s+", " ", str(valor or "")).strip()


def _limpiar_item_entrega(it, permitidos):
    matricula = normalizar_matricula(it.get("matricula"))
    cantidad = a_float(it.get("cantidad"), 0.0)
    causa = _texto_causa(it.get("causa"))
    uso_raw = it.get("uso") or it.get("uso_codigo") or ""
    uso = re.sub(r"[^0-9]", "", str(uso_raw))
    if not matricula:
        raise ErrorPedido("item_sin_matricula")
    if matricula not in permitidos:
        raise ErrorPedido("item_fuera_del_pedido")
    if cantidad < 0 or cantidad > MAX_CANTIDAD:
        raise ErrorPedido("cantidad_invalida")
    if uso and not re.fullmatch(r"[0-9]{4,5}", uso):
        raise ErrorPedido("uso_invalido")
    return {"matricula": matricula, "cantidad": cantidad, "causa": causa, "uso": uso}


# ---------------------------------------------------------------------------
# Mails: los envía el Apps Script (MailApp) al recibir la acción. Acá se arma el
# texto y se deja en el log del workflow para que quede trazado qué se avisó.
# ---------------------------------------------------------------------------
def _lineas_mail(items, mostrar_causa=False):
    filas = []
    for i, it in enumerate(items, start=1):
        fila = f"{i:>2}. {it.get('matricula','')} · {it.get('descripcion','')} · {it.get('um','')}"
        fila += f" · pedido {cantidad_texto(float(it.get('cantidad') or 0))}"
        if "entregado" in it:
            fila += f" · entregado {cantidad_texto(float(it.get('entregado') or 0))}"
            fila += f" · pendiente {cantidad_texto(float(it.get('pendiente') or 0))}"
        if mostrar_causa and it.get("causa"):
            fila += f" · causa: {it['causa']}"
        filas.append(fila)
    return "\n".join(filas)


def armar_mail_pedido(nro, pedido) -> str:
    nombres_cuentas = cargar_nombres_cuentas()
    nombres_usos = cargar_nombres_usos()
    nombres_ubicaciones = cargar_nombres_ubicaciones()
    uso_txt = (
        f"{pedido['uso']} - {nombres_usos.get(pedido['uso'], '')}"
        if pedido.get("uso")
        else "A definir por el encargado del almacén al entregar"
    )
    cuenta_txt = (
        f"{pedido['cuenta']} - {nombres_cuentas.get(pedido['cuenta'], '')}"
        if pedido.get("cuenta")
        else "A definir por el encargado del almacén al entregar"
    )
    cc_txt = pedido.get("centro_costo") or "A definir por el encargado del almacén al entregar"
    linea_ref = (
        f"Referencia  : {pedido['proyecto_referencia']}\n"
        if pedido.get("proyecto_referencia")
        else ""
    )
    items_enviados = [i for i in pedido["items"] if float(i.get("cantidad") or 0) > 0]
    total_enviado = sum(float(i.get("cantidad") or 0) for i in items_enviados)
    return (
        f"PEDIDO DE MATERIALES {nro}\n"
        f"Almacén María Grande\n"
        f"{'-' * 62}\n"
        f"Solicitante : {pedido['empleado']} (Leg. {pedido['legajo']})\n"
        f"Fecha       : {pedido['fecha']}\n"
        f"Obra        : {pedido['obra']}\n"
        f"{linea_ref}"
        f"Cuenta      : {cuenta_txt}\n"
        f"Centro costo: {cc_txt}\n"
        f"Uso         : {uso_txt}\n"
        f"Imputación  : {pedido['imputacion']}\n"
        f"{('Ubicación   : ' + pedido['ubicacion'] + ' - ' + nombres_ubicaciones.get(pedido['ubicacion'], '')) if pedido.get('ubicacion') else ''}"
        f"{SALTO if pedido.get('ubicacion') else ''}"
        f"Observaciones: {pedido['observaciones']}\n"
        f"{'-' * 62}\n"
        f"{_lineas_mail(items_enviados)}\n"
        f"{'-' * 62}\n"
        f"Total: {len(items_enviados)} ítem(s) · {cantidad_texto(total_enviado)}\n"
        f"Pendiente de despacho por el encargado de suministro.\n"
    )


def armar_mail_entrega(reg) -> str:
    nombres_cuentas = cargar_nombres_cuentas()
    nombres_usos = cargar_nombres_usos()
    entregados = [
        i for i in reg["items"]
        if float(i.get("entregado_ahora", i.get("entregado", 0)) or 0) > 0
    ]
    return (
        f"ENTREGA DE MATERIALES · PEDIDO {reg['nro']} · REMITO {reg['remito']}\n"
        f"Almacén María Grande\n"
        f"{'-' * 62}\n"
        f"Solicitante : {reg['empleado']} (Leg. {reg['legajo']})\n"
        f"Obra        : {reg['obra']}\n"
        f"Cuenta      : {reg['cuenta']} - {nombres_cuentas.get(reg['cuenta'], '')}\n"
        f"Uso         : {reg['uso']} - {nombres_usos.get(reg['uso'], '')}\n"
        f"Imputación  : {reg['imputacion']}\n"
        f"{(('Ubicación   : ' + reg['ubicacion']) + chr(10)) if reg.get('ubicacion') else ''}"
        f"Estado      : {reg['estado']}\n"
        f"Despachó    : {reg['entregado_por']} · {reg['fecha_entrega']}\n"
        f"Observaciones del despacho: {reg['observaciones_despacho']}\n"
        f"{'-' * 62}\n"
        f"{_lineas_mail(entregados, mostrar_causa=True)}\n"
        f"{'-' * 62}\n"
        f"Entregado {cantidad_texto(sum(float(i['entregado']) for i in entregados))} · "
        f"Pedido {cantidad_texto(sum(float(i['cantidad']) for i in entregados))} · "
        f"Pendiente {cantidad_texto(sum(float(i['pendiente']) for i in entregados))}\n"
    )


def _asunto_mail(prefijo: str, nro: str, obra=None, obs=None, proyecto_id=None, referencia=None) -> str:
    partes = [f"{prefijo} {nro}".strip()]
    obra_txt = re.sub(r"[^0-9A-Za-z]", "", str(obra or "")).upper()[:8]
    pid = str(proyecto_id or "").strip()
    cod_id, req_id = (pid.split("__", 1) + [""])[:2] if "__" in pid else ("", "")
    proy_cod = re.sub(r"[^0-9A-Za-z]", "", cod_id).upper()[:16] if cod_id.upper() not in ("", "SIN-COD", "NULL") else ""
    proy_req = req_id.strip()
    etiqueta, codigo_ref, es_req = "", "", False
    if obra_txt and obra_txt != "00000000":
        etiqueta, codigo_ref = f"Obra {obra_txt}", obra_txt
    elif proy_cod and proy_cod != "00000000":
        etiqueta, codigo_ref = f"Obra {proy_cod}", proy_cod
    elif proy_req and (pid or obra_txt == "00000000"):
        etiqueta, codigo_ref, es_req = f"Req. {proy_req}", proy_req, True
    elif obra_txt:
        etiqueta, codigo_ref = f"Obra {obra_txt}", obra_txt
    raw_obs = str(obs or "").strip() or str(referencia or "").strip()
    sin_anul = re.sub(r"\s*\|\s*Anulaci[oó]n\s*:.*$", "", raw_obs, flags=re.I).strip()
    obs_txt = re.sub(r"\s+", " ", sin_anul or raw_obs).strip()
    if obs_txt and codigo_ref and not es_req:
        rx = re.compile(rf"^(?:Proyecto\s+)?{re.escape(codigo_ref)}\s*[—–\-:]\s*", re.I)
        while rx.match(obs_txt):
            sig = rx.sub("", obs_txt, count=1).strip()
            if not sig:
                break
            obs_txt = sig
    elif obs_txt and es_req:
        sin_sc = re.sub(r"^Proyecto\s*\(sin\s+c[oó]digo\)\s*[—–\-:]\s*", "", obs_txt, flags=re.I).strip()
        if sin_sc:
            obs_txt = sin_sc
    if len(obs_txt) > 90:
        obs_txt = obs_txt[:89].strip() + "…"
    if etiqueta:
        partes.append(etiqueta)
    if obs_txt:
        partes.append(obs_txt)
    return " · ".join(partes)


def enviar_mails_async(asunto, cuerpo):
    """El envío real lo hace el Apps Script con MailApp. Acá queda la traza."""
    print("MAIL -> " + asunto)
    for linea in cuerpo.strip().splitlines():
        print("  | " + linea)
    return None


def registrar_entrega(datos):
    """
    Entrega/despacho por línea. Enzo escribe cuánto entrega de cada material y
    la causa si no completa lo pedido. Con la entrega:
      · se actualiza el Detalle (entregado, pendiente, causa y estado por línea),
      · se pone el estado del Pedido en ENTREGADO (total) o PARCIAL (faltantes),
      · se numera el Remito del pedido (R-...),
      · se envían los mails con el detalle de lo suministrado y lo pendiente.
    """
    wb = abrir_registro()
    operador = operador_autorizado(datos)
    if not operador:
        raise ErrorPedido("no_autorizado")
    nro = obtener_numero(datos)
    if not nro:
        raise ErrorPedido("falta_numero_pedido")

    ws_p = wb["Pedidos"]
    cabecera, _ = filas_como_dict(ws_p)
    fila_pedido, reg = _fila_pedido(ws_p, cabecera, nro)
    if fila_pedido is None:
        raise ErrorPedido("pedido_inexistente")
    estado_actual = str(reg.get("ESTADO") or "").strip().upper()
    if estado_actual == "ANULADO":
        raise ErrorPedido("pedido_anulado_no_se_entrega")

    # Reglas de quién entrega
    fila_emp = buscar_empleado(wb, operador)
    nombre_operador = str(wb["Empleados"].cell(row=fila_emp, column=2).value or "") if fila_emp else ""
    es_encargado = operador in ENCARGADO_LEGAJOS

    obs_despacho = _texto_causa(datos.get("observaciones"))
    if len(obs_despacho) < 3:
        raise ErrorPedido("observaciones_invalidas")

    # Si el pedido vino de un proyecto PDF sin imputación completa o sin Uso,
    # el encargado del almacén debe completarlos al registrar la entrega.
    cta_actual = re.sub(r"[^0-9]", "", str(reg.get("CUENTA") or ""))
    cta_nueva = re.sub(r"[^0-9]", "", str(datos.get("cuenta") or ""))
    cta_final = cta_actual
    if not cta_actual:
        if not cta_nueva:
            raise ErrorPedido("cuenta_obligatoria")
        cuentas_validas = dict(plan_cuentas())
        cuentas_validas.update(cargar_cuentas_personalizadas())
        if cta_nueva not in cuentas_validas:
            raise ErrorPedido("cuenta_invalida")
        cta_final = cta_nueva
    elif cta_nueva and cta_nueva != cta_actual:
        cuentas_validas = dict(plan_cuentas())
        cuentas_validas.update(cargar_cuentas_personalizadas())
        if cta_nueva not in cuentas_validas:
            raise ErrorPedido("cuenta_invalida")
        cta_final = cta_nueva

    cc_actual = re.sub(r"[^0-9A-Za-z]", "", str(reg.get("CENTRO DE COSTO") or "")).upper()[:8]
    cc_nuevo = re.sub(r"[^0-9A-Za-z]", "", str(datos.get("centro_costo") or datos.get("centroCosto") or "")).upper()[:8]
    cc_final = cc_actual
    if not cc_actual:
        if not cc_nuevo:
            raise ErrorPedido("centro_costo_obligatorio")
        centros_validos = dict(plan_centros())
        centros_validos.update(_leer_catalogo("Centros", 1, 8))
        if cc_nuevo not in centros_validos:
            raise ErrorPedido("centro_costo_no_en_plan")
        cc_final = cc_nuevo
    elif cc_nuevo and cc_nuevo != cc_actual:
        centros_validos = dict(plan_centros())
        centros_validos.update(_leer_catalogo("Centros", 1, 8))
        if cc_nuevo not in centros_validos:
            raise ErrorPedido("centro_costo_no_en_plan")
        cc_final = cc_nuevo

    ub_actual = re.sub(r"[^0-9A-Za-z]", "", str(reg.get("LOCALIZACIÓN") or "")).upper()[:8]
    ub_nueva = re.sub(r"[^0-9A-Za-z]", "", str(datos.get("ubicacion") or datos.get("localizacion") or "")).upper()[:8]
    ub_final = ub_actual
    if not ub_actual:
        if not ub_nueva:
            raise ErrorPedido("ubicacion_obligatoria")
        ub_validas = dict(plan_ubicaciones())
        ub_validas.update(_leer_catalogo("Ubicaciones", 4, 8))
        if ub_nueva not in ub_validas:
            raise ErrorPedido("ubicacion_no_en_plan")
        ub_final = ub_nueva
    elif ub_nueva and ub_nueva != ub_actual:
        ub_validas = dict(plan_ubicaciones())
        ub_validas.update(_leer_catalogo("Ubicaciones", 4, 8))
        if ub_nueva not in ub_validas:
            raise ErrorPedido("ubicacion_no_en_plan")
        ub_final = ub_nueva

    obra_actual = normalizar_obra(reg.get("CÓDIGO DE OBRA"))
    obra_nueva = normalizar_obra(datos.get("obra") or datos.get("codigo_obra"))
    obra_final = obra_actual
    if obra_nueva and obra_nueva != obra_actual:
        if not re.fullmatch(r"[0-9A-Z]{8}", obra_nueva):
            raise ErrorPedido("codigo_obra_invalido")
        obra_final = obra_nueva

    uso_actual = re.sub(r"[^0-9]", "", str(reg.get("USO") or ""))
    uso_nuevo = re.sub(r"[^0-9]", "", str(datos.get("uso") or datos.get("uso_codigo") or ""))
    usos_validos_cache = None

    def _validar_uso(codigo_uso: str) -> None:
        nonlocal usos_validos_cache
        if usos_validos_cache is None:
            usos_validos_cache = dict(plan_usos())
            usos_validos_cache.update(cargar_usos_personalizados())
        if codigo_uso not in usos_validos_cache:
            raise ErrorPedido("uso_invalido")

    ws_d = wb["Detalle"]
    cab_d, _ = filas_como_dict(ws_d)
    if "N° PEDIDO" not in cab_d:
        raise ErrorPedido("registro_invalido")
    col = {nombre: i for i, nombre in enumerate(cab_d, start=1)}
    lineas = {}
    for fila in ws_d.iter_rows(min_row=2, values_only=False):
        if str(fila[0].value or "").strip().upper() == nro:
            lineas[normalizar_matricula(fila[col["MATRÍCULA"] - 1].value)] = fila

    items = datos.get("items")
    if items is None:
        # Sin detalle por línea: se entrega TODO lo pendiente (compatibilidad).
        items = [{"matricula": m, "cantidad": a_float(f[col["CANTIDAD"] - 1].value) - a_float(f[col["CANTIDAD ENTREGADA"] - 1].value) if "CANTIDAD ENTREGADA" in col else a_float(f[col["CANTIDAD"] - 1].value)}
                 for m, f in lineas.items()]
    if not isinstance(items, list) or not items:
        raise ErrorPedido("sin_items")

    # Validación total o nada (incluyendo uso opcional por línea entregada)
    limpios = [_limpiar_item_entrega(it, lineas.keys()) for it in items]
    entregados_limpios = [x for x in limpios if x["cantidad"] > 0]
    if not entregados_limpios:
        raise ErrorPedido("entrega_vacia")
    for x in entregados_limpios:
        if x["uso"]:
            _validar_uso(x["uso"])
    if not uso_actual and not uso_nuevo:
        if all(x["uso"] for x in entregados_limpios):
            uso_nuevo = entregados_limpios[0]["uso"]
        else:
            raise ErrorPedido("uso_obligatorio")
    uso_final = uso_actual
    if not uso_actual:
        _validar_uso(uso_nuevo)
        uso_final = uso_nuevo
    elif uso_nuevo and uso_nuevo != uso_actual:
        _validar_uso(uso_nuevo)
        uso_final = uso_nuevo

    usos_ent_distintos = sorted({(x["uso"] or uso_final) for x in entregados_limpios if (x["uso"] or uso_final)})
    hay_uso_por_linea = any(x["uso"] for x in entregados_limpios) and (
        len(usos_ent_distintos) > 1 or bool(datos.get("uso_por_linea")) or any(x["uso"] and x["uso"] != uso_final for x in entregados_limpios)
    )
    if hay_uso_por_linea and "USO" not in col:
        cab_d = asegurar_columnas(ws_d, ["USO"])
        col = {nombre: i for i, nombre in enumerate(cab_d, start=1)}

    detalle_final = []
    for matricula, fila_celda in lineas.items():
        cantidad = a_float(fila_celda[col["CANTIDAD"] - 1].value)
        entregada_previa = a_float(fila_celda[col["CANTIDAD ENTREGADA"] - 1].value) if "CANTIDAD ENTREGADA" in col else 0.0
        caja = next((x for x in limpios if x["matricula"] == matricula), None)
        causa = caja["causa"] if caja else ""
        entregada = caja["cantidad"] if caja else 0.0
        uso_linea = (caja["uso"] if (caja and caja.get("uso")) else "") or (uso_final if hay_uso_por_linea and entregada > 0 else "")
        pendiente_previo = max(0.0, cantidad - entregada_previa)
        if entregada > pendiente_previo + 0.0001:
            raise ErrorPedido("entrega_mayor_al_pendiente")
        entregada_total = min(cantidad, entregada_previa + entregada)
        pendiente = max(0.0, cantidad - entregada_total)
        if pendiente > 0 and len(causa) < 3:
            raise ErrorPedido("causa_obligatoria")
        if pendiente <= 0:
            estado = "ENTREGADO"
        elif entregada_total > 0:
            estado = "PARCIAL"
        else:
            estado = "PENDIENTE"
        detalle_final.append({
            "matricula": matricula,
            "descripcion": str(fila_celda[col["DESCRIPCIÓN"] - 1].value or "") if "DESCRIPCIÓN" in col else "",
            "um": str(fila_celda[col["UM"] - 1].value or "") if "UM" in col else "",
            "cantidad": cantidad,
            "entregado": entregada_total,
            "entregado_ahora": entregada,
            "pendiente": pendiente,
            "causa": causa,
            "uso": uso_linea,
            "estado": estado,
            "fila": fila_celda,
        })

        # Se escribe en la hoja
        if "CANTIDAD ENTREGADA" in col:
            fila_celda[col["CANTIDAD ENTREGADA"] - 1].value = cantidad_texto(entregada_total)
        if "PENDIENTE" in col:
            fila_celda[col["PENDIENTE"] - 1].value = cantidad_texto(pendiente)
        if "CAUSA" in col:
            fila_celda[col["CAUSA"] - 1].value = causa
        if "ESTADO" in col:
            fila_celda[col["ESTADO"] - 1].value = estado
        if uso_linea and "USO" in col:
            ws_d.cell(row=fila_celda[0].row, column=col["USO"], value=uso_linea)

    total_pedido = sum(d["cantidad"] for d in detalle_final)
    total_entregado = sum(d["entregado"] for d in detalle_final)
    total_pendiente = sum(d["pendiente"] for d in detalle_final)
    estado_pedido = "ENTREGADO" if total_pendiente <= 0 else "PARCIAL"

    # Número de remito estable para el pedido: R-AAAAMMDD-...
    numero_remito = str(reg.get("N° REMITO") or "").strip() if "N° REMITO" in cabecera else ""
    if not numero_remito:
        numero_remito = "R-" + nro.replace("P-", "", 1)

    ws_p.cell(row=fila_pedido, column=cabecera.index("ESTADO") + 1, value=estado_pedido)
    ws_p.cell(row=fila_pedido, column=cabecera.index("CANTIDAD ENTREGADA") + 1, value=cantidad_texto(total_entregado))
    ws_p.cell(row=fila_pedido, column=cabecera.index("FECHA ENTREGA") + 1, value=datetime.now().strftime("%Y-%m-%d %H:%M"))
    ws_p.cell(row=fila_pedido, column=cabecera.index("ENTREGADO POR") + 1,
              value=f"{nombre_operador} · Leg. {operador}")
    # Si el pedido era PENDIENTE (sin entregas previas) y el proyecto ya avanzó de
    # pdf_version por una actualización del ERP, se alinea PDF_VERSION para que esta
    # entrega posterior al corte sí se compute en el saldo.
    if estado_actual == "PENDIENTE" and "PDF_VERSION" in cabecera and "PROYECTO_ID" in cabecera:
        pid_reg = str(reg.get("PROYECTO_ID") or "").strip()
        if pid_reg:
            p_info = buscar_proyecto_en_indice(cargar_indice_proyectos(), pid_reg)
            if p_info:
                ver_act = int(p_info.get("pdf_version") or 1)
                ver_ped = a_entero(reg.get("PDF_VERSION"), 1) or 1
                cortes_items = {
                    normalizar_matricula(it.get("matricula")): (a_entero(it.get("corte_version"), 0) or 0)
                    for it in (p_info.get("items") or [])
                }
                tiene_corte_erp = any(cortes_items.get(normalizar_matricula(d.get("matricula")), 0) > ver_ped for d in detalle_final)
                if ver_act > ver_ped and not tiene_corte_erp:
                    ws_p.cell(row=fila_pedido, column=cabecera.index("PDF_VERSION") + 1, value=ver_act)
    imputacion_final = str(reg.get("IMPUTACIÓN") or "")
    cambio_imp = (
        (cta_final and cta_final != cta_actual)
        or (cc_final and cc_final != cc_actual)
        or (ub_final and ub_final != ub_actual)
        or (obra_final and obra_final != obra_actual)
        or (uso_final and uso_final != uso_actual)
    )
    if cambio_imp:
        if cta_final and "CUENTA" in cabecera:
            ws_p.cell(row=fila_pedido, column=cabecera.index("CUENTA") + 1, value=cta_final)
        if cc_final and "CENTRO DE COSTO" in cabecera:
            ws_p.cell(row=fila_pedido, column=cabecera.index("CENTRO DE COSTO") + 1, value=cc_final)
        if ub_final and "LOCALIZACIÓN" in cabecera:
            ws_p.cell(row=fila_pedido, column=cabecera.index("LOCALIZACIÓN") + 1, value=ub_final)
        if obra_final and "CÓDIGO DE OBRA" in cabecera:
            ws_p.cell(row=fila_pedido, column=cabecera.index("CÓDIGO DE OBRA") + 1, value=obra_final)
        if uso_final and "USO" in cabecera:
            ws_p.cell(row=fila_pedido, column=cabecera.index("USO") + 1, value=uso_final)
        imp_calc = armar_imputacion(cta_final, cc_final, ub_final or "1551", uso_final, obra_final)
        if imp_calc:
            imputacion_final = imp_calc
            if "IMPUTACIÓN" in cabecera:
                ws_p.cell(row=fila_pedido, column=cabecera.index("IMPUTACIÓN") + 1, value=imputacion_final)
        for df in detalle_final:
            if "IMPUTACIÓN" in col:
                uso_df = df.get("uso") or uso_final
                imp_df = armar_imputacion(cta_final, cc_final, ub_final or "1551", uso_df, obra_final) or imp_calc
                if imp_df:
                    ws_d.cell(row=df["fila"][0].row, column=col["IMPUTACIÓN"], value=imp_df)
            if obra_final and obra_final != obra_actual and "CÓDIGO DE OBRA" in col:
                ws_d.cell(row=df["fila"][0].row, column=col["CÓDIGO DE OBRA"], value=obra_final)
    elif hay_uso_por_linea and "IMPUTACIÓN" in col:
        for df in detalle_final:
            if df.get("uso"):
                imp_df = armar_imputacion(cta_final, cc_final, ub_final or "1551", df["uso"], obra_final)
                if imp_df:
                    ws_d.cell(row=df["fila"][0].row, column=col["IMPUTACIÓN"], value=imp_df)
    if "OBSERVACIONES" in cabecera:
        ws_p.cell(row=fila_pedido, column=cabecera.index("OBSERVACIONES") + 1,
                  value=(str(reg.get("OBSERVACIONES") or "") + " | Despacho: " + obs_despacho).strip(" |")[:500])

    nota_imp = ""
    if len(usos_ent_distintos) > 1:
        nota_imp = f" · usos por línea: {', '.join(usos_ent_distintos)}"
    elif cambio_imp:
        nota_imp = f" · imputación asignada {imputacion_final}" if (cta_final != cta_actual or cc_final != cc_actual or ub_final != ub_actual or obra_final != obra_actual) else f" · uso asignado {uso_final}"
    agregar_bitacora(wb, {**datos, "nro_pedido": nro}, "ENTREGA", operador, nombre_operador,
                     f"Remito {numero_remito} · entregado {cantidad_texto(total_entregado)} de "
                     f"{cantidad_texto(total_pedido)} · pendiente {cantidad_texto(total_pendiente)}"
                     + nota_imp)

    if str(reg.get("PROYECTO_ID") or "").strip():
        actualizar_hoja_proyectos(wb)

    wb.save(REGISTRO)

    detalle_registro = {
        "nro": nro,
        "fecha": str(reg.get("FECHA") or ""),
        "legajo": normalizar_legajo(reg.get("LEGAJO")),
        "empleado": str(reg.get("EMPLEADO") or ""),
        "obra": obra_final or str(reg.get("CÓDIGO DE OBRA") or ""),
        "cuenta": cta_final or str(reg.get("CUENTA") or ""),
        "centro_costo": cc_final or str(reg.get("CENTRO DE COSTO") or ""),
        "ubicacion": ub_final or str(reg.get("LOCALIZACIÓN") or ""),
        "uso": uso_final or str(reg.get("USO") or ""),
        "imputacion": imputacion_final,
        "observaciones": str(reg.get("OBSERVACIONES") or ""),
        "observaciones_despacho": obs_despacho,
        "entregado_por": f"{nombre_operador} · Leg. {operador}",
        "fecha_entrega": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "estado": estado_pedido,
        "remito": numero_remito,
        "items": detalle_final,
    }
    enviar_mails_async(_asunto_mail("ENTREGA PEDIDO", nro, detalle_registro.get("obra"), detalle_registro.get("observaciones_pedido") or detalle_registro.get("observaciones"), proyecto_id=reg.get("PROYECTO_ID"), referencia=reg.get("REFERENCIA_PROYECTO")), armar_mail_entrega(detalle_registro))
    return (f"entrega del pedido {nro} registrada · remito {numero_remito} · "
            f"entregado {cantidad_texto(total_entregado)} / pedido {cantidad_texto(total_pedido)}")


def cambiar_estado_pedido(datos, nuevo_estado):
    """Anulación (o entregado directo sin detalle).

    Puede anular:
      · el CREADOR del pedido, mientras siga PENDIENTE (borra el suyo)
      · los administradores y el encargado de suministro (cualquier pedido)
    """
    wb = abrir_registro()
    nro_tmp = obtener_numero(datos)
    operador = operador_autorizado(datos, solo_admin=(nuevo_estado == "ANULADO"))
    if not operador and nuevo_estado == "ANULADO":
        operador = creador_autorizado(datos, datos.get("legajo_pedido"))
    if not operador:
        raise ErrorPedido("no_autorizado")
    # El "entregado" siempre pasa por la entrega por línea: así queda el remito y el mail.
    if nuevo_estado == "ENTREGADO":
        return registrar_entrega(datos)

    nro = obtener_numero(datos)
    if not nro:
        raise ErrorPedido("falta_numero_pedido")

    ws_p = wb["Pedidos"]
    cabecera, registros = filas_como_dict(ws_p)
    if "N° PEDIDO" not in cabecera:
        raise ErrorPedido("registro_invalido")
    fila_objetivo = None
    estado_actual = ""
    for i, reg in enumerate(registros, start=2):
        if str(reg.get("N° PEDIDO") or "").strip().upper() == nro:
            fila_objetivo = i
            estado_actual = str(reg.get("ESTADO") or "").strip().upper()
            break
    if fila_objetivo is None:
        raise ErrorPedido("pedido_inexistente")
    if estado_actual == nuevo_estado:
        raise ErrorPedido("pedido_ya_en_ese_estado")

    if nuevo_estado == "ANULADO":
        # Solo se borra un pedido que sigue pendiente: si el almacén ya
        # entregó (o entregó en parte), no se puede anular desde la app.
        if estado_actual != "PENDIENTE":
            raise ErrorPedido("pedido_no_pendiente")
        # El que no es administrador solo puede borrar SU pedido.
        if operador not in ADMIN_LEGAJOS and operador not in PUEDEN_DESPACHAR:
            legajo_del_pedido = normalizar_legajo(
                ws_p.cell(row=fila_objetivo, column=cabecera.index("LEGAJO") + 1).value
                if "LEGAJO" in cabecera else "")
            if legajo_del_pedido != operador:
                raise ErrorPedido("pedido_de_otro")

    ws_p.cell(row=fila_objetivo, column=cabecera.index("ESTADO") + 1, value=nuevo_estado)
    obs = _texto_causa(datos.get("observaciones"))
    if obs and "OBSERVACIONES" in cabecera:
        previo = str(ws_p.cell(row=fila_objetivo, column=cabecera.index("OBSERVACIONES") + 1).value or "")
        ws_p.cell(row=fila_objetivo, column=cabecera.index("OBSERVACIONES") + 1,
                  value=(previo + " | Anulación: " + obs).strip(" |")[:500])

    ws_d = wb["Detalle"]
    cab_d, _ = filas_como_dict(ws_d)
    if "N° PEDIDO" in cab_d and "ESTADO" in cab_d:
        col_nro = cab_d.index("N° PEDIDO") + 1
        col_est = cab_d.index("ESTADO") + 1
        for fila in range(2, ws_d.max_row + 1):
            if str(ws_d.cell(row=fila, column=col_nro).value or "").strip().upper() == nro:
                ws_d.cell(row=fila, column=col_est, value=nuevo_estado)

    fila_emp = buscar_empleado(wb, operador)
    nombre_operador = str(wb["Empleados"].cell(row=fila_emp, column=2).value or "") if fila_emp else ""
    agregar_bitacora(wb, {**datos, "nro_pedido": nro}, nuevo_estado, operador, nombre_operador,
                     f"Anulación de {nro}" + (f" · {obs}" if obs else ""))
    if "PROYECTO_ID" in cabecera:
        pid_anulado = str(ws_p.cell(row=fila_objetivo, column=cabecera.index("PROYECTO_ID") + 1).value or "").strip()
        if pid_anulado:
            actualizar_hoja_proyectos(wb)
    wb.save(REGISTRO)
    return f"pedido {nro} → {nuevo_estado}"


def actualizar_pin(datos, resetear=False):
    wb = abrir_registro()
    legajo = normalizar_legajo(datos.get("legajo"))
    if not legajo:
        raise ErrorPedido("falta_legajo")
    fila = buscar_empleado(wb, legajo)
    ws_e = wb["Empleados"]
    if fila is None:
        ws_e.append([legajo, str(datos.get("usuario") or "").strip().upper() or legajo,
                     None, "SI", None, "Alta automática desde la app",
                     datetime.now().strftime("%Y-%m-%d %H:%M")])
        fila = ws_e.max_row

    if resetear:
        admin = normalizar_legajo(datos.get("admin_legajo"))
        if admin not in ADMIN_LEGAJOS:
            raise ErrorPedido("no_autorizado")
        fila_admin = buscar_empleado(wb, admin)
        nombre_admin = str(ws_e.cell(row=fila_admin, column=2).value or "") if fila_admin else ""
        ws_e.cell(row=fila, column=3, value="")
        ws_e.cell(row=fila, column=5, value=datetime.now().strftime("%Y-%m-%d %H:%M"))
        ws_e.cell(row=fila, column=6, value=f"PIN restablecido por {nombre_admin} (Leg. {admin})")
        detalle = f"PIN restablecido por legajo {admin}"
    else:
        sal = str(datos.get("sal") or "").strip()
        pin_hash = str(datos.get("pin_hash") or "").strip().lower()
        if not re.fullmatch(r"[a-f0-9]{64}", pin_hash):
            raise ErrorPedido("pin_hash_invalido")
        ws_e.cell(row=fila, column=3, value=f"{sal}${pin_hash}")
        ws_e.cell(row=fila, column=5, value=datetime.now().strftime("%Y-%m-%d %H:%M"))
        ws_e.cell(row=fila, column=6, value="PIN creado por el empleado")
        detalle = "Alta/cambio de PIN"

    agregar_bitacora(wb, datos, "PIN_RESET" if resetear else "PIN_ALTA",
                     legajo, str(ws_e.cell(row=fila, column=2).value or ""), detalle)
    wb.save(REGISTRO)
    return f"PIN {'restablecido' if resetear else 'guardado'} para legajo {legajo}"


def validar_login(datos):
    """Acción 'login': valida legajo + PIN contra la hoja Empleados (opcional)."""
    wb = abrir_registro()
    legajo = normalizar_legajo(datos.get("legajo"))
    pin = str(datos.get("pin") or "").strip()
    fila = buscar_empleado(wb, legajo)
    if fila is None or not pin:
        return {"ok": False, "motivo": "credenciales"}
    ws_e = wb["Empleados"]
    activo = str(ws_e.cell(row=fila, column=4).value or "SI").strip().upper()
    if activo in ("NO", "FALSE", "0"):
        return {"ok": False, "motivo": "inactivo"}
    guardado = ws_e.cell(row=fila, column=3).value
    if estado_pin_valido(guardado, legajo, pin):
        return {"ok": True, "nombre": str(ws_e.cell(row=fila, column=2).value or "")}
    return {"ok": False, "motivo": "credenciales"}


# ---------------------------------------------------------------------------
# Punto de entrada
# ---------------------------------------------------------------------------
def main():
    crudo = os.environ.get("DATOS", "").strip()
    if not crudo:
        print("ERROR: falta la variable DATOS (client_payload del dispatch).")
        return 2
    try:
        datos = json.loads(crudo)
    except json.JSONDecodeError as exc:
        print(f"ERROR: DATOS no es JSON válido: {exc}")
        return 2

    # El Apps Script agrupa campos en "pedido" / "entrega" para no pasar de
    # 10 claves en el repository_dispatch: se aplanan acá.
    for bloque in ("pedido", "entrega"):
        anidado = datos.get(bloque)
        if isinstance(anidado, dict):
            for clave, valor in anidado.items():
                datos.setdefault(clave, valor)

    accion = str(datos.get("accion") or datos.get("operacion") or "pedido").strip().lower()

    try:
        if accion == "login":
            print(json.dumps(validar_login(datos), ensure_ascii=False))
            return 0
        if accion in ("pin_establecer", "pin_alta", "pin"):
            print(actualizar_pin(datos, resetear=False))
            return 0
        if accion in ("pin_resetear", "pin_reset"):
            print(actualizar_pin(datos, resetear=True))
            return 0
        if accion in ACCION_ENTREGAR:
            print(cambiar_estado_pedido(datos, "ENTREGADO"))
            return 0
        if accion in ACCION_ANULAR:
            print(cambiar_estado_pedido(datos, "ANULADO"))
            return 0
        if accion in ("pedido", "pedido_nuevo"):
            print(crear_pedido(datos))
            return 0
        print(f"ERROR: acción desconocida: {accion}")
        return 2
    except ErrorPedido as exc:
        # Se informa al Apps Script (que responde ok:false) y la Action falla a propósito:
        # no se escribe nada en el Excel.
        print(f"RECHAZADO: {exc}")
        return 3


if __name__ == "__main__":
    sys.exit(main())
