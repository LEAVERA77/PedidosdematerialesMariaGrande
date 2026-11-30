#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Crea Pedidos_Maria_Grande.xlsx con las hojas y los 25 empleados (sin PIN).
Si el archivo ya existe, NO lo toca: los pedidos y PIN vigentes se conservan.

Uso:  python scripts/crear_registro_inicial.py
"""
from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill

RAIZ = Path(__file__).resolve().parent.parent
REGISTRO = RAIZ / "Pedidos_Maria_Grande.xlsx"

HOJAS = {
    "Empleados": ["LEGAJO", "APELLIDO Y NOMBRE", "PIN", "ACTIVO",
                  "PIN ACTUALIZADO", "NOTAS", "ALTA"],
    "Pedidos": ["N° PEDIDO", "FECHA", "LEGAJO", "EMPLEADO", "CÓDIGO DE OBRA",
                "CUENTA", "CENTRO DE COSTO", "USO", "IMPUTACIÓN", "OBSERVACIONES",
                "ESTADO", "ÍTEMS", "CANTIDAD PEDIDA", "CANTIDAD ENTREGADA",
                "FECHA ENTREGA", "ENTREGADO POR", "DISPOSITIVO", "HUELLA"],
    "Detalle": ["N° PEDIDO", "FECHA", "LEGAJO", "CÓDIGO DE OBRA", "MATRÍCULA",
                "DESCRIPCIÓN", "UM", "CANTIDAD", "CANTIDAD ENTREGADA",
                "PENDIENTE", "CAUSA", "ESTADO"],
    "Bitacora": ["FECHA", "N° PEDIDO", "ACCIÓN", "LEGAJO", "EMPLEADO",
                 "DETALLE", "DISPOSITIVO"],
}

# Mismos 25 legajos que Materiales No Matriculados. El PIN lo crea cada
# empleado en su primer ingreso (columna PIN vacía).
EMPLEADOS = [
    ("10246", "VERA, LEANDRO FEDERICO"),
    ("11123", "ECKERT, ENZO EMANUEL"),
    ("11166", "OLGIATTI, DUILIO JOAQUIN"),
    ("11188", "CIARROCA, ENZO SIMON"),
    ("11339", "CESARIO, LEANDRO IVAN"),
    ("11422", "CIARROCCA, MANUEL SANTIAGO"),
    ("11440", "GRILLE, EMILIANO GABRIEL"),
    ("12065", "NARVAEZ, RAUL JORGE"),
    ("12318", "VALLE, ROBERTO OMAR"),
    ("12320", "GOMEZ, ALEJANDRO DAVID"),
    ("12322", "ALTAMIRANO, RODOLFO HERNAN"),
    ("12323", "GOMEZ, GERARDO ISIDORO"),
    ("12324", "RETAMAR, CARLOS HERNAN"),
    ("12325", "NUÑEZ, HECTOR EDUARDO"),
    ("12663", "MONZÓN, HUGO CESAR"),
    ("12684", "MAIER, FERNANDO"),
    ("13810", "ISAAC, LEANDRO"),
    ("13870", "GIMENEZ, ROSENDO EMANUEL"),
    ("16088", "MATEO, LUCAS JUAN MARCOS"),
    ("17902", "ALBARENQUE, FERNANDO"),
    ("18286", "MIGNOLA, LUIS GABRIEL"),
    ("18287", "FERNANDEZ, ARIEL ROBERTO FABIAN"),
    ("18288", "BATTISTI, ELIAS IMANOL"),
    ("18289", "VARELA, LUIS ALBERTO"),
    ("18406", "LARA, DIEGO VALENTIN"),
]

FILL_CAB = PatternFill("solid", fgColor="0F172A")
FUENTE_CAB = Font(color="FFFFFF", bold=True)


def main() -> int:
    if REGISTRO.exists():
        print(f"{REGISTRO.name} ya existe: no se modifica (se conservan pedidos y PIN).")
        return 0

    wb = Workbook()
    wb.remove(wb.active)
    for nombre, columnas in HOJAS.items():
        ws = wb.create_sheet(nombre)
        ws.append(columnas)
        for c in range(1, len(columnas) + 1):
            celda = ws.cell(row=1, column=c)
            celda.fill = FILL_CAB
            celda.font = FUENTE_CAB
            celda.alignment = Alignment(horizontal="center")
        ws.freeze_panes = "A2"

    ws_e = wb["Empleados"]
    for legajo, nombre in EMPLEADOS:
        ws_e.append([legajo, nombre, None, "SI", None, "PIN lo crea el empleado en su primer ingreso", "Inicial"])
    # La columna PIN se deja VACÍA (None) para forzar la creación en el primer ingreso.

    anchos = {
        "Empleados": {"A": 10, "B": 32, "C": 16, "D": 8, "E": 16, "F": 34, "G": 10},
        "Pedidos": {"A": 26, "B": 18, "C": 10, "D": 30, "E": 12, "F": 12, "G": 14,
                    "H": 8, "I": 30, "J": 46, "K": 12, "L": 8, "M": 14, "N": 16,
                    "O": 18, "P": 26, "Q": 16, "R": 40},
        "Detalle": {"A": 26, "B": 18, "C": 10, "D": 12, "E": 14, "F": 58, "G": 12,
                    "H": 12, "I": 16, "J": 12, "K": 34, "L": 12},
        "Bitacora": {"A": 20, "B": 26, "C": 12, "D": 10, "E": 30, "F": 60, "G": 16},
    }
    for hoja, cols in anchos.items():
        for col, ancho in cols.items():
            wb[hoja].column_dimensions[col].width = ancho

    wb.save(REGISTRO)
    print(f"Creado {REGISTRO.name}: 4 hojas y {len(EMPLEADOS)} empleados (sin PIN). El encargado de suministro es el Leg. 11123 (ECKERT, ENZO EMANUEL).")
    return 0


if __name__ == "__main__":
    sys.exit(main())
