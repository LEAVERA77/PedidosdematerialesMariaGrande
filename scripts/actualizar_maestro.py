#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Camino corto cuando cambia el maestro de matrículas:

  1. Convierte "Maestro de matrículas ENERSA 2026.xls" (si existiera en formato
     viejo) a .xlsx cuando todavía no está el .xlsx.
  2. Regenera la lista de respaldo (src/maestro.js).
  3. Vuelve a armar index.html.

Uso:
    python scripts/actualizar_maestro.py

Si preferís editar el maestro en Excel, guardalo directamente como .xlsx con el
nombre "Maestro de matrículas ENERSA 2026.xlsx" y ejecutá este script igual: el
paso 1 se saltea solo.
"""
from __future__ import annotations

import subprocess
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
XLS = RAIZ / "Maestro de matrículas ENERSA 2026.xls"
XLSX = RAIZ / "Maestro de matrículas ENERSA 2026.xlsx"


def convertir_xls() -> None:
    if XLSX.exists() or not XLS.exists():
        return
    try:
        import xlrd  # type: ignore
    except ImportError:
        print("AVISO: falta xlrd (pip install xlrd) para convertir el .xls.")
        return
    from openpyxl import Workbook

    libro = xlrd.open_workbook(XLS)
    hoja = libro.sheet_by_index(0)
    wb = Workbook()
    ws = wb.active
    ws.title = "Materiales"
    for f in range(hoja.nrows):
        fila = []
        for c in range(3):
            valor = hoja.cell_value(f, c)
            if isinstance(valor, str):
                valor = " ".join(valor.split())
            fila.append(valor)
        ws.append(fila)
    ws.column_dimensions["A"].width = 16
    ws.column_dimensions["B"].width = 95
    ws.column_dimensions["C"].width = 14
    ws.freeze_panes = "A2"
    wb.save(XLSX)
    print(f"Convertido: {XLS.name} → {XLSX.name} ({hoja.nrows - 1} materiales)")


def ejecutar(script: str) -> None:
    ruta = RAIZ / "scripts" / script
    print(f"Ejecutando {ruta.name}...")
    resultado = subprocess.run([sys.executable, str(ruta)], cwd=RAIZ)
    if resultado.returncode != 0:
        raise SystemExit(f"Falló {script}")


def main() -> int:
    convertir_xls()
    ejecutar("generar_maestro_embebido.py")
    ejecutar("build.py")
    print("\nListo: maestro respaldado y index.html regenerado.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
