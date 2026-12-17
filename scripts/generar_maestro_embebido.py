#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Regenera src/maestro.js (lista de respaldo del buscador) a partir del
"Maestro de matrículas ENERSA 2026.xlsx".

Uso:
    python scripts/generar_maestro_embebido.py

Cuándo usarlo: cada vez que el maestro cambie y se vuelva a subir al repo.
La app usa primero el Excel del repositorio; esta lista es solo el respaldo
para cuando no hay red o el archivo no se puede leer.
"""
from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import load_workbook

RAIZ = Path(__file__).resolve().parent.parent
MAESTRO = RAIZ / "Maestro de matrículas ENERSA 2026.xlsx"
DESTINO = RAIZ / "src" / "maestro.js"


def main() -> int:
    if not MAESTRO.exists():
        print(f"ERROR: no existe {MAESTRO.name}")
        return 1

    wb = load_workbook(MAESTRO, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]
    filas = []
    for i, fila in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        if not fila or fila[0] is None:
            continue
        matricula = str(fila[0]).strip()
        descripcion = " ".join(str(fila[1] or "").split())
        um = str(fila[2] or "").strip() or "Pieza"
        if matricula and descripcion:
            filas.append((matricula, descripcion, um))
    wb.close()

    if not filas:
        print("ERROR: el maestro no tiene filas válidas.")
        return 1

    lineas = [f"{m}|{d}|{u}" for m, d, u in filas]
    texto = "\n".join(lineas)
    for prohibido in ("`", "\\", "${"):
        if prohibido in texto:
            print(f"ERROR: el texto contiene el carácter prohibido {prohibido!r}.")
            return 1

    contenido = (
        "/**\n"
        " * Lista de respaldo del maestro de matrículas (se usa solo si no se puede leer el Excel).\n"
        " * Formato por línea:  matricula|descripcion|unidad de medida\n"
        f" * Total: {len(filas)} materiales. Archivo GENERADO — no editar a mano.\n"
        " * Regenerar con:  python scripts/generar_maestro_embebido.py\n"
        " */\n"
        "window.MAESTRO_EMBEBIDO_RAW = `\n"
        f"{texto}\n"
        "`;\n"
        f"window.MAESTRO_EMBEBIDO_TOTAL = {len(filas)};\n"
    )
    DESTINO.write_text(contenido, encoding="utf-8")
    print(f"{DESTINO.relative_to(RAIZ)} regenerado con {len(filas)} materiales.")
    print("Ahora ejecutá:  python scripts/build.py")
    return 0


if __name__ == "__main__":
    sys.exit(main())
