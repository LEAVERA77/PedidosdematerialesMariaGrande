#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Revierte uno o más pedidos de prueba en Pedidos_Maria_Grande.xlsx sin tocar
el resto de los pedidos reales ni los PDFs/índice de proyectos, y recalcula
la hoja "Proyectos" para devolver los saldos disponibles a su estado previo.

NO envía correos ni modifica proyectos/indice.json.

Uso:
  python3 scripts/revertir_pedido_prueba.py --pedidos P-20261217-101500-1234
  python3 scripts/revertir_pedido_prueba.py --pedidos P-20261217-101500-1234 --limpiar-bitacora --aplicar
"""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))
import procesar_pedido as pp  # noqa: E402


def _parsear_lista(valores: list[str]) -> list[str]:
    out: list[str] = []
    for item in valores:
        for parte in str(item or "").replace(";", ",").split(","):
            s = parte.strip().upper()
            if s and s not in out:
                out.append(s)
    return out


def revertir_pedidos(
    ruta: Path,
    numeros: list[str],
    limpiar_bitacora: bool = False,
    aplicar: bool = False,
) -> dict[str, int]:
    objetivos = set(_parsear_lista(numeros))
    if not objetivos:
        raise ValueError("Indicá al menos un número de pedido.")
    if not ruta.exists():
        raise FileNotFoundError(f"No existe {ruta}")

    wb = openpyxl.load_workbook(ruta)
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
    if aplicar and eliminados_p > 0:
        print("  · Hoja 'Proyectos' recalculada y registro guardado.")
    elif not aplicar:
        print("  · Agregá --aplicar para ejecutar los cambios.")

    return {
        "pedidos": eliminados_p,
        "detalle": eliminados_d,
        "bitacora": eliminados_b,
    }


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="Revierte pedidos de prueba en Pedidos_Maria_Grande.xlsx (sin mails).")
    ap.add_argument("--pedidos", nargs="+", required=True, help="N° de pedido (separados por espacio o coma)")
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
