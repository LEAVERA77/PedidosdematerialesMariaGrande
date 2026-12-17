#!/usr/bin/env python3
"""Pruebas de backend para proyectos PDF/Excel, saldo antiduplicados y Uso diferido."""
import io
import json
import os
import shutil
import subprocess
import sys
import tempfile
from contextlib import redirect_stdout
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(RAIZ / "scripts"))

import procesar_pedido as pp  # noqa: E402
import procesar_proyectos as pproy  # noqa: E402

pasan = 0
fallan = 0


def ok(cond, msg):
    global pasan, fallan
    if cond:
        pasan += 1
        print(f"  ✓ {msg}")
    else:
        fallan += 1
        print(f"  ✗ {msg}")


def correr():
    tmp = Path(tempfile.mkdtemp(prefix="proy_test_"))
    try:
        print("\n• Parser Python sobre PDF de muestra y Excel sintético")
        pdf_muestra = RAIZ / "proyectos" / "pdfs" / "26P03M12-VALDEZ VALERIA.pdf"
        ok(pdf_muestra.exists(), "PDF de muestra presente en proyectos/pdfs/")
        maestro = pproy.cargar_maestro()
        res_pdf = pproy.parsear_archivo_proyecto(pdf_muestra, maestro=maestro, subido_por="VERA", subido_legajo="10246")
        ok(len(res_pdf) == 1 and len(res_pdf[0]["items"]) == 12, "extrae 1 proyecto con 12 ítems del PDF")
        ok(res_pdf[0]["codigo"] == "26P03M12" and res_pdf[0]["cuenta"] == "1555111"
           and res_pdf[0]["centro_costo"] == "0642" and res_pdf[0]["ubicacion"] == "1551",
           "asigna imputación fija para proyecto con código")

        # Excel sintético (con código, duplicado, fuera de maestro y sin código)
        wb_in = openpyxl.Workbook()
        ws = wb_in.active
        ws.append(["Requerimiento", "Proyecto", "Fecha", "Línea", "Matrícula", "Descripción",
                   "Cantidad Total", "Cantidad entregada", "Cantidad pendiente", "Referencia"])
        ws.append(["26P88M01_1", "26P88M01", "01-dic-26", 1, "03102013525", "Cable", 10, 0, 10, "TEST EXCEL"])
        ws.append(["26P88M01_1", "26P88M01", "01-dic-26", 2, "03102013525", "Cable", 5, 2, 3, "TEST EXCEL"])
        ws.append(["26P88M01_1", "26P88M01", "01-dic-26", 3, "99887766554", "Especial proyecto", 4, 0, 4, "TEST EXCEL"])
        ws.append(["REQ_X", "", "01-dic-26", 1, "03102013525", "Cable", 2, 0, 2, "SIN COD"])
        xlsx_in = tmp / "lote.xlsx"
        wb_in.save(xlsx_in)
        res_x = pproy.parsear_archivo_proyecto(xlsx_in, maestro=maestro, subido_por="VERA", subido_legajo="10246")
        ok(len(res_x) == 2, "Excel sintético produce 2 proyectos")
        con_c = next(p for p in res_x if p["tiene_codigo"])
        sin_c = next(p for p in res_x if not p["tiene_codigo"])
        cable_x = next(i for i in con_c["items"] if i["matricula"] == "03102013525")
        ok(cable_x["cantidad_total"] == 15 and cable_x["cantidad_entregada_pdf"] == 2 and cable_x["cantidad_pendiente_pdf"] == 13,
           "fusiona matrículas duplicadas en Excel")
        ok(sin_c["id"].startswith("SIN-COD__") and sin_c["uso_en_entrega"] is False,
           "fila sin col. B genera SIN-COD sin uso diferido")

        print("\n• Backend procesar_pedido.py: pedido diferido, saldos y entrega")
        reg_tmp = tmp / "Pedidos_Maria_Grande.xlsx"
        idx_tmp = tmp / "indice.json"
        shutil.copy2(RAIZ / "Pedidos_Maria_Grande.xlsx", reg_tmp)
        idx_tmp.write_text(json.dumps({"version": 1, "proyectos": res_x}, ensure_ascii=False, indent=2), encoding="utf-8")

        orig_reg, orig_idx = pp.REGISTRO, pp.INDICE_PROYECTOS
        pp.REGISTRO = reg_tmp
        pp.INDICE_PROYECTOS = idx_tmp
        try:
            # 1) Pedido normal sin uso -> rechazado
            err_norm = None
            try:
                with redirect_stdout(io.StringIO()):
                    pp.crear_pedido({
                        "nro_pedido": "P-20261217-100001-0001", "legajo": "10246", "obra": "26P88M01",
                        "cuenta": "1555111", "centro_costo": "0642", "ubicacion": "1551", "uso": "",
                        "observaciones": "Normal sin uso",
                        "items": [{"matricula": "03102013525", "cantidad": 1}],
                    })
            except pp.ErrorPedido as e:
                err_norm = str(e)
            ok(err_norm == "uso_invalido", f"pedido normal sin uso rechazado ({err_norm})")

            # 2) Pedido de proyecto sin uso (incluye matrícula fuera de Maestro del PDF)
            with redirect_stdout(io.StringIO()):
                pp.crear_pedido({
                    "nro_pedido": "P-20261217-100002-0002", "legajo": "10246", "obra": "26P88M01",
                    "cuenta": "1555111", "centro_costo": "0642", "ubicacion": "1551", "uso": "",
                    "uso_en_entrega": True, "proyecto_id": "26P88M01__26P88M01_1",
                    "proyecto_referencia": "TEST EXCEL", "pdf_version": 1,
                    "observaciones": "Proyecto 26P88M01",
                    "items": [
                        {"matricula": "03102013525", "cantidad": 10},
                        {"matricula": "99887766554", "cantidad": 2},
                    ],
                })
            wb = openpyxl.load_workbook(reg_tmp)
            _, peds = pp.filas_como_dict(wb["Pedidos"])
            p_row = next(r for r in peds if r.get("N° PEDIDO") == "P-20261217-100002-0002")
            ok(p_row["IMPUTACIÓN"] == "1-E-1555111-0642-1551-PENDIENTE-26P88M01",
               "guarda imputación con PENDIENTE en Uso")
            ok(p_row["PROYECTO_ID"] == "26P88M01__26P88M01_1" and p_row["REFERENCIA_PROYECTO"] == "TEST EXCEL",
               "agrega columnas PROYECTO_ID y REFERENCIA_PROYECTO")
            ok("Proyectos" in wb.sheetnames, "crea hoja Proyectos en el Excel")
            _, p_hoja = pp.filas_como_dict(wb["Proyectos"])
            c_hoja = next(r for r in p_hoja if r["PROYECTO_ID"] == "26P88M01__26P88M01_1" and r["MATRÍCULA"] == "03102013525")
            ok(float(c_hoja["SOLICITADO APP"]) == 10 and float(c_hoja["DISPONIBLE"]) == 3,
               "hoja Proyectos refleja 10 solicitado y 3 disponible (13 - 10)")

            # 3) Exceso de saldo -> rechazado
            err_exc = None
            try:
                with redirect_stdout(io.StringIO()):
                    pp.crear_pedido({
                        "nro_pedido": "P-20261217-100003-0003", "legajo": "10486", "obra": "26P88M01",
                        "cuenta": "1555111", "centro_costo": "0642", "ubicacion": "1551", "uso": "",
                        "uso_en_entrega": True, "proyecto_id": "26P88M01__26P88M01_1",
                        "observaciones": "Excede",
                        "items": [{"matricula": "03102013525", "cantidad": 4}],
                    })
            except pp.ErrorPedido as e:
                err_exc = str(e)
            ok(err_exc and err_exc.startswith("excede_pendiente_proyecto"), f"rechaza exceso ({err_exc})")

            # 4) Entrega sin uso -> rechazada
            err_uso = None
            try:
                with redirect_stdout(io.StringIO()):
                    pp.registrar_entrega({
                        "nro_pedido": "P-20261217-100002-0002", "legajo": "11123",
                        "observaciones": "Intento sin uso",
                        "items": [{"matricula": "03102013525", "cantidad": 6, "causa": "Parcial"},
                                  {"matricula": "99887766554", "cantidad": 2, "causa": ""}],
                    })
            except pp.ErrorPedido as e:
                err_uso = str(e)
            ok(err_uso == "uso_obligatorio", f"entrega sin uso rechazada ({err_uso})")

            # 5) Entrega parcial con uso 3401 -> OK, recalcula imputación y actualiza hoja Proyectos
            with redirect_stdout(io.StringIO()):
                pp.registrar_entrega({
                    "nro_pedido": "P-20261217-100002-0002", "legajo": "11123", "uso": "3401",
                    "observaciones": "Entrega parcial 1",
                    "items": [{"matricula": "03102013525", "cantidad": 6, "causa": "Falta stock"},
                              {"matricula": "99887766554", "cantidad": 2, "causa": ""}],
                })
            wb = openpyxl.load_workbook(reg_tmp)
            _, peds = pp.filas_como_dict(wb["Pedidos"])
            p_row = next(r for r in peds if r.get("N° PEDIDO") == "P-20261217-100002-0002")
            ok(str(p_row["USO"]) == "3401" and p_row["IMPUTACIÓN"] == "1-E-1555111-0642-1551-3401-26P88M01",
               "entrega guarda Uso 3401 y recalcula imputación en Pedidos")
            ok(p_row["ESTADO"] == "PARCIAL", "estado queda PARCIAL")
            _, p_hoja = pp.filas_como_dict(wb["Proyectos"])
            c_hoja = next(r for r in p_hoja if r["PROYECTO_ID"] == "26P88M01__26P88M01_1" and r["MATRÍCULA"] == "03102013525")
            ok(float(c_hoja["ENTREGADO APP"]) == 6 and float(c_hoja["SOLICITADO APP"]) == 4 and float(c_hoja["DISPONIBLE"]) == 3,
               "hoja Proyectos refleja 6 entregado, 4 en curso, 3 disponible")

            # 6) Segunda entrega completa (sin volver a mandar uso)
            with redirect_stdout(io.StringIO()):
                pp.registrar_entrega({
                    "nro_pedido": "P-20261217-100002-0002", "legajo": "11123",
                    "observaciones": "Completa resto",
                    "items": [{"matricula": "03102013525", "cantidad": 4, "causa": ""}],
                })
            wb = openpyxl.load_workbook(reg_tmp)
            _, peds = pp.filas_como_dict(wb["Pedidos"])
            p_row = next(r for r in peds if r.get("N° PEDIDO") == "P-20261217-100002-0002")
            ok(p_row["ESTADO"] == "ENTREGADO", "segunda entrega completa el pedido")

            # 7) Pedido de los 3 restantes + anulación -> restaura disponible
            with redirect_stdout(io.StringIO()):
                pp.crear_pedido({
                    "nro_pedido": "P-20261217-100004-0004", "legajo": "10246", "obra": "26P88M01",
                    "cuenta": "1555111", "centro_costo": "0642", "ubicacion": "1551", "uso": "",
                    "uso_en_entrega": True, "proyecto_id": "26P88M01__26P88M01_1",
                    "observaciones": "Últimos 3",
                    "items": [{"matricula": "03102013525", "cantidad": 3}],
                })
            with redirect_stdout(io.StringIO()):
                pp.cambiar_estado_pedido({"nro_pedido": "P-20261217-100004-0004", "legajo": "10246", "observaciones": "Cancela"}, "ANULADO")
            wb = openpyxl.load_workbook(reg_tmp)
            _, p_hoja = pp.filas_como_dict(wb["Proyectos"])
            c_hoja = next(r for r in p_hoja if r["PROYECTO_ID"] == "26P88M01__26P88M01_1" and r["MATRÍCULA"] == "03102013525")
            ok(float(c_hoja["DISPONIBLE"]) == 3 and float(c_hoja["SOLICITADO APP"]) == 0,
               "anular pedido restaura disponible a 3")

            # 8) main() aplana bloque anidado "pedido" y "entrega"
            env = dict(os.environ)
            env["DATOS"] = json.dumps({
                "accion": "pedido", "nro_pedido": "P-20261217-100005-0005", "legajo": "10246",
                "pedido": {"obra": "26P88M01", "cuenta": "1555111", "centro_costo": "0642",
                           "ubicacion": "1551", "uso": "", "uso_en_entrega": True,
                           "proyecto_id": "26P88M01__26P88M01_1", "observaciones": "Anidado"},
                "items": [{"matricula": "03102013525", "cantidad": 1}],
            })
            old_argv = sys.argv
            old_env = os.environ.get("DATOS")
            try:
                os.environ["DATOS"] = env["DATOS"]
                sys.argv = ["procesar_pedido.py"]
                with redirect_stdout(io.StringIO()):
                    rc1 = pp.main()
                ok(rc1 == 0, "main() aplana payload con bloque 'pedido'")
                os.environ["DATOS"] = json.dumps({
                    "accion": "pedido_entregar", "nro_pedido": "P-20261217-100005-0005", "legajo": "11123",
                    "legajo_pedido": "10246",
                    "entrega": {"uso": "3401", "uso_en_entrega": True, "observaciones": "OK anidado"},
                    "items": [{"matricula": "03102013525", "cantidad": 1, "causa": ""}],
                })
                with redirect_stdout(io.StringIO()):
                    rc2 = pp.main()
                ok(rc2 == 0, "main() aplana payload con bloque 'entrega'")
            finally:
                sys.argv = old_argv
                if old_env is None:
                    os.environ.pop("DATOS", None)
                else:
                    os.environ["DATOS"] = old_env

            # 9) Corte ERP (pdf_version=2) no resta dos veces
            con_c_v2 = dict(con_c, pdf_version=2, corte_en="2026-12-17 12:00:00",
                            items=[dict(cable_x, cantidad_entregada_pdf=13, cantidad_pendiente_pdf=2)])
            wb = openpyxl.load_workbook(reg_tmp)
            saldos_v2 = pp.calcular_saldos_proyecto(wb, con_c_v2)
            ok(saldos_v2["03102013525"]["disponible"] == 2 and saldos_v2["03102013525"]["entregada_app"] == 0,
               "corte ERP (pdf_version=2) ignora entregas de pdf_version=1")
            # 10) Números de línea siempre enteros en Python y en hoja Proyectos
            ok(pproy.normalizar_linea(1) == 1 and pproy.normalizar_linea("04.0") == 4 and pproy.normalizar_linea("7,00") == 7,
               "normalizar_linea acepta enteros y decimales .0 / ,0")
            ok(all(pproy.normalizar_linea(x) is None for x in (0, "0", -2, 1.5, "1.5", "1, 2", "abc", "", None, True)),
               "normalizar_linea descarta cero, negativos, decimales y texto")
            dup_py = pproy.agrupar_proyectos([
                {"requerimiento": "R1", "proyecto": "26P03M99", "fecha_requisicion": "", "linea": "05.0",
                 "matricula": "03102013525", "descripcion": "Cable", "cantidad_total": 10,
                 "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10, "referencia": ""},
                {"requerimiento": "R1", "proyecto": "26P03M99", "fecha_requisicion": "", "linea": "2,0",
                 "matricula": "03102013525", "descripcion": "Cable", "cantidad_total": 5,
                 "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 5, "referencia": ""},
                {"requerimiento": "R1", "proyecto": "26P03M99", "fecha_requisicion": "", "linea": "1.5",
                 "matricula": "03001080024", "descripcion": "Poste", "cantidad_total": 1,
                 "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 1, "referencia": ""},
            ], "proyectos/pdfs/dup.pdf")
            its_py = dup_py[0]["items"]
            ok(its_py[0]["linea"] == 2 and isinstance(its_py[0]["linea"], int) and its_py[0].get("lineas_origen") == [2, 5],
               "agrupar_proyectos mantiene entero único 2 y lineas_origen [2, 5]")
            ok(isinstance(its_py[1]["linea"], int) and its_py[1]["linea"] >= 1 and its_py[1]["linea"] != 2,
               "agrupar_proyectos asigna entero libre cuando linea es inválida")
            wb_chk = openpyxl.load_workbook(reg_tmp)
            if "Proyectos" in wb_chk.sheetnames:
                ws_p = wb_chk["Proyectos"]
                vals_ln = [ws_p.cell(r, 5).value for r in range(2, ws_p.max_row + 1)]
                ok(all(isinstance(v, int) and v >= 1 for v in vals_ln),
                   f"hoja Proyectos guarda LÍNEA como int positivo: {vals_ln[:5]}")
        finally:
            pp.REGISTRO = orig_reg
            pp.INDICE_PROYECTOS = orig_idx

        # Verificar que Pedidos_Maria_Grande.xlsx real no se haya tocado
        diff_rc = subprocess.run(["git", "-C", str(RAIZ), "diff", "--quiet", "Pedidos_Maria_Grande.xlsx"]).returncode
        ok(diff_rc == 0, "Pedidos_Maria_Grande.xlsx real permanece sin modificar")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)

    print("\n──────────────────────────────────────────")
    print(f"Pruebas backend proyectos: {pasan} correctas, {fallan} fallidas")
    sys.exit(1 if fallan else 0)


if __name__ == "__main__":
    correr()
