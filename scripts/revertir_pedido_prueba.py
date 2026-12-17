#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Revierte uno o más pedidos de prueba en Pedidos_Maria_Grande.xlsx sin tocar
el resto de los pedidos reales ni los PDFs/índice de proyectos, y recalcula
la hoja "Proyectos" para devolver los saldos disponibles a su estado previo.

NO envía correos ni modifica proyectos/indice.json.

Uso:
  python3 scripts/revertir_pedido_prueba.py --pedidos 1234
  python3 scripts/revertir_pedido_prueba.py --pedidos P-20261217-101500-1234 --limpiar-bitacora --aplicar
"""
from __future__ import annotations

import argparse
import re
import sys
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
import procesar_pedido as pp  # noqa: E402

RE_SUFIJO_4 = re.compile(r"^[#-]?(\d{4})$")


def _parsear_lista(valores: list[str]) -> list[str]:
    out: list[str] = []
    for item in valores:
        for parte in str(item or "").replace(";", ",").split(","):
            s = parte.strip().upper()
            if s and s not in out:
                out.append(s)
    return out


def _indice_pedidos_libro(wb: openpyxl.Workbook) -> dict[str, str]:
    """Devuelve {N°_PEDIDO_UPPER: resumen} leyendo Pedidos, Detalle y Bitacora."""
    info: dict[str, str] = {}
    if "Pedidos" in wb.sheetnames:
        ws_p = wb["Pedidos"]
        cab = [str(c.value or "").strip().upper() for c in ws_p[1]]
        if "N° PEDIDO" in cab:
            cn = cab.index("N° PEDIDO") + 1
            cf = (cab.index("FECHA") + 1) if "FECHA" in cab else None
            ce = (cab.index("EMPLEADO") + 1) if "EMPLEADO" in cab else None
            cs = (cab.index("ESTADO") + 1) if "ESTADO" in cab else None
            for r in range(2, ws_p.max_row + 1):
                nro = str(ws_p.cell(r, cn).value or "").strip().upper()
                if not nro:
                    continue
                partes = []
                if cf and ws_p.cell(r, cf).value:
                    partes.append(str(ws_p.cell(r, cf).value).strip())
                if ce and ws_p.cell(r, ce).value:
                    partes.append(str(ws_p.cell(r, ce).value).strip())
                if cs and ws_p.cell(r, cs).value:
                    partes.append(str(ws_p.cell(r, cs).value).strip())
                info[nro] = " · ".join(partes)
    if "Detalle" in wb.sheetnames:
        ws_d = wb["Detalle"]
        cab_d = [str(c.value or "").strip().upper() for c in ws_d[1]]
        if "N° PEDIDO" in cab_d:
            cd = cab_d.index("N° PEDIDO") + 1
            for r in range(2, ws_d.max_row + 1):
                nro = str(ws_d.cell(r, cd).value or "").strip().upper()
                if nro and nro not in info:
                    info[nro] = "solo Detalle"
    if "Bitacora" in wb.sheetnames:
        ws_b = wb["Bitacora"]
        cab_b = [str(c.value or "").strip().upper() for c in ws_b[1]]
        if "N° PEDIDO" in cab_b:
            cb = cab_b.index("N° PEDIDO") + 1
            ini = 2
        else:
            cb = 2
            ini = 1
        for r in range(ini, ws_b.max_row + 1):
            nro = str(ws_b.cell(r, cb).value or "").strip().upper()
            if nro and nro not in info:
                info[nro] = "solo Bitacora"
    return info


def _resolver_objetivos(wb: openpyxl.Workbook, terminos: list[str]) -> set[str]:
    """Resuelve números completos o sufijos de 4 dígitos; aborta si hay ambigüedad."""
    indice = _indice_pedidos_libro(wb)
    objetivos: set[str] = set()
    for term in terminos:
        m = RE_SUFIJO_4.match(term)
        if m:
            dig = m.group(1)
            coinc = sorted(n for n in indice if n == dig or n.endswith(f"-{dig}"))
            if len(coinc) == 1:
                objetivos.add(coinc[0])
            elif len(coinc) > 1:
                detalle = "; ".join(f"{n} ({indice[n]})" if indice[n] else n for n in coinc)
                raise ValueError(
                    f"Los últimos 4 dígitos '{dig}' coinciden con {len(coinc)} pedidos: {detalle}. "
                    "Indicá el N° de pedido completo para evitar borrar el equivocado."
                )
            else:
                objetivos.add(dig)
        else:
            objetivos.add(term)
    return objetivos


def revertir_pedidos(
    ruta: Path,
    numeros: list[str],
    limpiar_bitacora: bool = False,
    aplicar: bool = False,
) -> dict[str, object]:
    terminos = _parsear_lista(numeros)
    if not terminos:
        raise ValueError("Indicá al menos un número de pedido (o sus últimos 4 dígitos).")
    if not ruta.exists():
        raise FileNotFoundError(f"No existe {ruta}")

    wb = openpyxl.load_workbook(ruta)
    objetivos = _resolver_objetivos(wb, terminos)
    eliminados_p = 0
    eliminados_d = 0
    eliminados_b = 0
    encontrados: list[str] = []

    if "Pedidos" in wb.sheetnames:
        ws_p = wb["Pedidos"]
        cab = [str(c.value or "").strip().upper() for c in ws_p[1]]
        if "N° PEDIDO" not in cab:
            raise ValueError('La hoja "Pedidos" no tiene columna "N° PEDIDO".')
        col_nro = cab.index("N° PEDIDO") + 1
        col_est = (cab.index("ESTADO") + 1) if "ESTADO" in cab else None
        for r in range(ws_p.max_row, 1, -1):
            val = str(ws_p.cell(r, col_nro).value or "").strip().upper()
            if val in objetivos:
                est = str(ws_p.cell(r, col_est).value or "").strip() if col_est else ""
                encontrados.append(f"{val} ({est})" if est else val)
                if aplicar:
                    ws_p.delete_rows(r)
                eliminados_p += 1

    if "Detalle" in wb.sheetnames:
        ws_d = wb["Detalle"]
        cab_d = [str(c.value or "").strip().upper() for c in ws_d[1]]
        if "N° PEDIDO" in cab_d:
            col_d = cab_d.index("N° PEDIDO") + 1
            for r in range(ws_d.max_row, 1, -1):
                val = str(ws_d.cell(r, col_d).value or "").strip().upper()
                if val in objetivos:
                    if aplicar:
                        ws_d.delete_rows(r)
                    eliminados_d += 1

    if limpiar_bitacora and "Bitacora" in wb.sheetnames:
        ws_b = wb["Bitacora"]
        cab_b = [str(c.value or "").strip().upper() for c in ws_b[1]]
        if "N° PEDIDO" in cab_b:
            col_b = cab_b.index("N° PEDIDO") + 1
            inicio = 2
        else:
            # La hoja Bitacora puede venir sin cabecera en fila 1 (col B = N° pedido)
            col_b = 2
            inicio = 1
        for r in range(ws_b.max_row, inicio - 1, -1):
            val = str(ws_b.cell(r, col_b).value or "").strip().upper()
            if val in objetivos:
                if aplicar:
                    ws_b.delete_rows(r)
                eliminados_b += 1

    if aplicar and (eliminados_p > 0 or eliminados_d > 0 or eliminados_b > 0):
        pp.actualizar_hoja_proyectos(wb)
        wb.save(ruta)

    modo = "APLICADO" if aplicar else "SIMULACIÓN"
    print(f"[{modo}] Pedidos buscados: {', '.join(sorted(objetivos))}")
    print(f"  · Encontrados en Pedidos: {eliminados_p} -> {', '.join(sorted(encontrados)) or '(ninguno)'}")
    print(f"  · Filas en Detalle      : {eliminados_d}")
    print(f"  · Filas en Bitacora     : {eliminados_b}" + (" (se conservaron)" if not limpiar_bitacora else ""))
    if aplicar and (eliminados_p > 0 or eliminados_d > 0 or eliminados_b > 0):
        print("  · Hoja 'Proyectos' recalculada y registro guardado.")
    elif not aplicar:
        print("  · Agregá --aplicar para ejecutar los cambios.")

    return {
        "pedidos": eliminados_p,
        "detalle": eliminados_d,
        "bitacora": eliminados_b,
        "resueltos": sorted(objetivos),
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Revierte pedidos de prueba en Pedidos_Maria_Grande.xlsx (sin mails).")
    ap.add_argument("--pedidos", nargs="+", required=True, help="Últimos 4 dígitos (ej. 1234) o N° completo, separados por espacio o coma")
    ap.add_argument("--limpiar-bitacora", action="store_true", help="Elimina también las filas del pedido en Bitacora")
    ap.add_argument("--aplicar", action="store_true", help="Aplica los cambios (sin esto solo simula)")
    ap.add_argument("--archivo", default=str(pp.REGISTRO), help="Ruta al archivo Excel")
    args = ap.parse_args(argv)

    try:
        res = revertir_pedidos(
            Path(args.archivo),
            args.pedidos,
            limpiar_bitacora=args.limpiar_bitacora,
            aplicar=args.aplicar,
        )
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 2

    if res["pedidos"] == 0 and res["detalle"] == 0:
        print("AVISO: no se encontró ningún pedido con esos números.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
