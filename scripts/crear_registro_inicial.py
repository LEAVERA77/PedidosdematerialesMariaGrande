#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Crea Pedidos_Maria_Grande.xlsx con las hojas y los 25 empleados (sin PIN).
Si el archivo ya existe, sólo agrega las columnas nuevas: los pedidos y PIN se conservan.

Uso:  python scripts/crear_registro_inicial.py
"""
from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill

RAIZ = Path(__file__).resolve().parent.parent
REGISTRO = RAIZ / "Pedidos_Maria_Grande.xlsx"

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

# Mismos 25 legajos que Materiales No Matriculados. El PIN lo crea cada
# empleado en su primer ingreso (columna PIN vacía).
EMPLEADOS = [
    ("10246", "VERA, LEANDRO FEDERICO"),
    ("10486", "GRIMALDI, GABRIEL"),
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
    ("13871", "ESTEBENET, JONATHAN"),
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


def migrar_columnas(wb) -> list[str]:
    """Agrega las columnas nuevas sin tocar los datos ni los pedidos existentes.

    v2.1 sumó LOCALIZACIÓN a la hoja Pedidos (entre CENTRO DE COSTO y USO).
    Se inserta la columna vacía y se corren los títulos; las filas ya cargadas
    quedan con la celda de localización en blanco.
    """
    cambios = []
    for hoja, columnas in HOJAS.items():
        if hoja not in wb.sheetnames:
            continue
        ws = wb[hoja]
        actuales = [str(ws.cell(row=1, column=i).value or "").strip() for i in range(1, len(columnas) + 2)]
        faltantes = [c for c in columnas if c not in actuales]
        if not faltantes:
            continue
        # insertar cada columna faltante en la posición que le corresponde
        for col in faltantes:
            destino = columnas.index(col) + 1
            ws.insert_cols(destino)
            ws.cell(row=1, column=destino, value=col)
            cambios.append(f"{hoja}: + {col} (columna {destino})")
    return cambios


def main() -> int:
    if REGISTRO.exists():
        wb = load_workbook(REGISTRO)
        cambios = migrar_columnas(wb)
        if cambios:
            wb.save(REGISTRO)
            print(f"{REGISTRO.name}: columnas migradas → " + "; ".join(cambios))
        else:
            print(f"{REGISTRO.name} ya existe y está al día: no se modifica.")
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
                    "H": 14, "I": 8, "J": 36, "K": 46, "L": 12, "M": 8, "N": 14,
                    "O": 16, "P": 18, "Q": 26, "R": 16, "S": 40},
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
