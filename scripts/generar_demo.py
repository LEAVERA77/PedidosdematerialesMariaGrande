#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera Pedidos_Maria_Grande.demo.xlsx con pedidos de ejemplo para probar
"Mis pedidos" y el panel del almacén sin tocar el registro real.

Uso:  python scripts/generar_demo.py

El demo también deja un PIN de prueba:
    Legajo 11188 (CIARROCA, ENZO SIMON) → PIN 4821
"""
from __future__ import annotations

import importlib.util
import json
import os
import shutil
import sys
import tempfile
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))

import crear_registro_inicial as inicial  # noqa: E402

spec = importlib.util.spec_from_file_location("procesar", RAIZ / "scripts" / "procesar_pedido.py")
procesar = importlib.util.module_from_spec(spec)
spec.loader.exec_module(procesar)


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="pedidos_demo_"))
    try:
        procesar.REGISTRO = tmp / "Pedidos_Maria_Grande.xlsx"
        procesar.MAESTRO = RAIZ / "Maestro de matrículas ENERSA 2026.xlsx"
        inicial.REGISTRO = procesar.REGISTRO
        inicial.main()

        def ejecutar(datos):
            os.environ["DATOS"] = json.dumps(datos, ensure_ascii=False)
            return procesar.main()

        base = {
            "accion": "pedido",
            "legajo": "11188",
            "usuario": "CIARROCA, ENZO SIMON",
            "dispositivo": {"id": "DV-8F31C2A47B90", "huella": "b" * 64},
        }
        def datos(nro, fecha, obra, cuenta, cc, ubicacion, uso, obs, items):
            return dict(base, nro_pedido=nro, fecha=fecha, obra=obra, cuenta=cuenta,
                        centro_costo=cc, ubicacion=ubicacion, uso=uso,
                        observaciones=obs, items=items)

        # 1) Pedido viejo: ya despachado completo por el encargado (11123)
        ejecutar(datos("P-20261128-091512-4821", "2026-11-28 09:15", "26P02M01",
                       "5120100", "0253", "3320", "3401", "Reparación de línea de MT en zona rural",
                       [{"matricula": "01511306473", "cantidad": 5},
                        {"matricula": "01531010028", "cantidad": 2.5}]))
        ejecutar({"accion": "pedido_entregar", "nro_pedido": "P-20261128-091512-4821",
                  "legajo": "11123", "admin_legajo": "11123", "encargado": "ECKERT, ENZO EMANUEL",
                  "observaciones": "Entrega completa según lo solicitado",
                  "items": [{"matricula": "01511306473", "cantidad": 5},
                            {"matricula": "01531010028", "cantidad": 2.5}]})

        # 2) Pedido pendiente (para probar el despacho parcial)
        ejecutar(datos("P-20261130-101500-1234", "2026-11-30 10:15", "26P02M02",
                       "1555111", "0262", "1550", "3301", "Cambio de medidores en barrio Norte",
                       [{"matricula": "01700101084", "cantidad": 2},
                        {"matricula": "01700130088", "cantidad": 4},
                        {"matricula": "03306005029", "cantidad": 8}]))

        # 3) Pedido anulado
        ejecutar(datos("P-20261130-113002-7731", "2026-11-30 11:30", "00000000",
                       "5120400", "0254", "3348", "3403", "Mantenimiento de subestación",
                       [{"matricula": "7001000012", "cantidad": 1},
                        {"matricula": "01511306473", "cantidad": 12}]))
        ejecutar({"accion": "pedido_anular", "nro_pedido": "P-20261130-113002-7731",
                  "legajo": "12684", "observaciones": "Solicitud cargada por duplicado"})

        # 4) Pedido con entrega parcial y su causa (remito con pendiente)
        ejecutar(datos("P-20261130-120000-5555", "2026-11-30 12:00", "26P03M01",
                       "1550341", "0263", "3350", "3701", "Cambio de transformador en SETD",
                       [{"matricula": "01700101084", "cantidad": 10},
                        {"matricula": "03306005029", "cantidad": 6}]))
        ejecutar({"accion": "pedido_entregar", "nro_pedido": "P-20261130-120000-5555",
                  "legajo": "11123", "admin_legajo": "11123", "encargado": "ECKERT, ENZO EMANUEL",
                  "observaciones": "Se entrega lo disponible; el resto ingresa la semana próxima",
                  "items": [{"matricula": "01700101084", "cantidad": 7,
                             "causa": "Falta stock en almacén: ingresan 3 el martes"},
                            {"matricula": "03306005029", "cantidad": 6}]})

        sal = "a1b2c3d4"
        ejecutar({"accion": "pin_establecer", "legajo": "11188", "sal": sal,
                  "pin_hash": procesar.sha256(sal + "|11188|4821"),
                  "usuario": "CIARROCA, ENZO SIMON"})

        destino = RAIZ / "Pedidos_Maria_Grande.demo.xlsx"
        shutil.copy(procesar.REGISTRO, destino)
        print(f"Demo generado: {destino.name}")
        print("Para probar en local, subilo al repo como Pedidos_Maria_Grande.xlsx.")
        print("PIN de prueba → Legajo 11188 · PIN 4821 (CIARROCA, ENZO SIMON)")
        print("Encargado de suministro → Legajo 11123 (ECKERT, ENZO EMANUEL)")
        return 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())
