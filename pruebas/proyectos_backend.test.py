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
        ok(sin_c["id"] == "SIN-COD__REQ_X" and sin_c["uso_en_entrega"] is True and sin_c["imputacion_en_entrega"] is True,
           "fila sin col. B genera SIN-COD__REQ_X con imputación diferida")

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
            # 9b) Corte ERP por ítem (corte_version): solo el ítem modificado ignora v1
            con_c_item = dict(con_c, pdf_version=2, corte_en="", items=[
                dict(cable_x, cantidad_entregada_pdf=13, cantidad_pendiente_pdf=2, corte_version=2),
                {"linea": 2, "matricula": "03999999001", "descripcion": "Extra", "um": "Pieza",
                 "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
            ])
            saldos_item = pp.calcular_saldos_proyecto(wb, con_c_item)
            ok(saldos_item["03102013525"]["disponible"] == 2 and saldos_item["03102013525"]["entregada_app"] == 0,
               "corte_version por ítem ignora entregas v1 en Python")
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
            # 11) Flujo completo de proyecto NULL / no es obra (imputación diferida)
            with redirect_stdout(io.StringIO()):
                pp.crear_pedido({
                    "nro_pedido": "P-20261217-100006-0006", "legajo": "10246", "obra": "",
                    "cuenta": "", "centro_costo": "", "ubicacion": "", "uso": "",
                    "imputacion_en_entrega": True, "uso_en_entrega": True,
                    "proyecto_id": "SIN-COD__REQ_X", "proyecto_referencia": "SIN COD",
                    "observaciones": "[PRUEBA] Pedido NULL sin imputación",
                    "items": [{"matricula": "03102013525", "cantidad": 2}],
                })
            wb = openpyxl.load_workbook(reg_tmp)
            _, peds = pp.filas_como_dict(wb["Pedidos"])
            p_null = next(r for r in peds if r.get("N° PEDIDO") == "P-20261217-100006-0006")
            ok(p_null["CÓDIGO DE OBRA"] == "00000000" and "PENDIENTE" in str(p_null["IMPUTACIÓN"]),
               "pedido NULL guarda obra 00000000 e imputación PENDIENTE")
            for campo_falta, payload_e, cod_esp in [
                ("cuenta", {"centro_costo": "0253", "ubicacion": "1551", "uso": "3401"}, "cuenta_obligatoria"),
                ("centro", {"cuenta": "5120100", "ubicacion": "1551", "uso": "3401"}, "centro_costo_obligatorio"),
                ("ubicacion", {"cuenta": "5120100", "centro_costo": "0253", "uso": "3401"}, "ubicacion_obligatoria"),
                ("uso", {"cuenta": "5120100", "centro_costo": "0253", "ubicacion": "1551"}, "uso_obligatorio"),
            ]:
                err_f = None
                try:
                    with redirect_stdout(io.StringIO()):
                        pp.registrar_entrega(dict(
                            {"nro_pedido": "P-20261217-100006-0006", "legajo": "11123",
                             "observaciones": "Falta campo",
                             "items": [{"matricula": "03102013525", "cantidad": 2, "causa": ""}]},
                            **payload_e,
                        ))
                except pp.ErrorPedido as e:
                    err_f = str(e)
                ok(err_f == cod_esp, f"entrega NULL sin {campo_falta} rechazada ({err_f})")
            with redirect_stdout(io.StringIO()):
                pp.registrar_entrega({
                    "nro_pedido": "P-20261217-100006-0006", "legajo": "11123",
                    "cuenta": "5120100", "centro_costo": "0253", "ubicacion": "1551",
                    "uso": "3401", "obra": "00000000",
                    "observaciones": "Entrega NULL completa",
                    "items": [{"matricula": "03102013525", "cantidad": 2, "causa": ""}],
                })
            wb = openpyxl.load_workbook(reg_tmp)
            _, peds = pp.filas_como_dict(wb["Pedidos"])
            p_null = next(r for r in peds if r.get("N° PEDIDO") == "P-20261217-100006-0006")
            ok(p_null["ESTADO"] == "ENTREGADO"
               and str(p_null["CUENTA"]) == "5120100"
               and str(p_null["CENTRO DE COSTO"]) == "0253"
               and str(p_null["LOCALIZACIÓN"]) == "1551"
               and str(p_null["USO"]) == "3401"
               and p_null["IMPUTACIÓN"] == "1-E-5120100-0253-1551-3401-00000000",
               "entrega NULL guarda imputación completa en Pedidos")

            # 12) fusionar_proyectos agrega nuevos y sobrescribe solo lo entregado en ERP que cambió
            idx_m = {"version": 1, "proyectos": [{
                "id": "26P03M12__26P03M12_1", "requerimiento": "26P03M12_1",
                "referencia": "VALDEZ", "pdf_version": 1, "archivo_pdf": "proyectos/pdfs/v1.pdf",
                "items": [
                    {"linea": 1, "matricula": "03102013525", "descripcion": "Cable", "um": "Metro",
                     "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
                    {"linea": 2, "matricula": "03001080024", "descripcion": "Poste", "um": "Pieza",
                     "cantidad_total": 4, "cantidad_entregada_pdf": 1, "cantidad_pendiente_pdf": 3},
                ],
            }]}
            g0, om0 = pproy.fusionar_proyectos(idx_m, [
                {"id": "OTRO__26P03M12_1", "requerimiento": "26P03M12_1", "referencia": "OTRA",
                 "items": [
                     {"linea": 1, "matricula": "03102013525", "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
                     {"linea": 2, "matricula": "03001080024", "cantidad_total": 4, "cantidad_entregada_pdf": 1, "cantidad_pendiente_pdf": 3},
                 ]},
                {"id": "SIN-COD__2563914", "requerimiento": "2563914", "items": []},
            ])
            ok(g0 == ["2563914"] and om0 == ["26P03M12_1"] and len(idx_m["proyectos"]) == 2
               and idx_m["proyectos"][0]["id"] == "26P03M12__26P03M12_1"
               and idx_m["proyectos"][0]["pdf_version"] == 1,
               "fusionar_proyectos agrega nuevos y omite existentes sin cambios ERP")
            g1, om1 = pproy.fusionar_proyectos(idx_m, [
                {"id": "OTRO__26P03M12_1", "requerimiento": "26P03M12_1", "referencia": "NO PISAR",
                 "archivo_pdf": "proyectos/pdfs/v2.pdf",
                 "items": [
                     {"linea": 9, "matricula": "03102013525", "cantidad_total": 10, "cantidad_entregada_pdf": 6, "cantidad_pendiente_pdf": 4},
                     {"linea": 2, "matricula": "03001080024", "cantidad_total": 4, "cantidad_entregada_pdf": 1, "cantidad_pendiente_pdf": 3},
                     {"linea": 2, "matricula": "03999000111", "descripcion": "Nuevo", "um": "Pieza",
                      "cantidad_total": 3, "cantidad_entregada_pdf": 1, "cantidad_pendiente_pdf": 2},
                 ]},
            ])
            p_upd = idx_m["proyectos"][0]
            ok(g1 == ["26P03M12_1"] and om1 == [] and p_upd["pdf_version"] == 2
               and p_upd["referencia"] == "VALDEZ" and p_upd["id"] == "26P03M12__26P03M12_1"
               and p_upd["archivo_pdf"] == "proyectos/pdfs/v2.pdf"
               and len(p_upd.get("historial_pdfs") or []) == 1
               and p_upd["items"][0]["cantidad_entregada_pdf"] == 6 and p_upd["items"][0]["cantidad_pendiente_pdf"] == 4
               and p_upd["items"][0].get("corte_version") == 2 and p_upd["items"][0]["linea"] == 1
               and "corte_version" not in p_upd["items"][1]
               and len(p_upd["items"]) == 3 and p_upd["items"][2]["linea"] == 3 and p_upd["items"][2].get("corte_version") == 2,
               "fusionar_proyectos sobrescribe ERP solo en ítems cambiados (corte_version=2), conserva metadatos e ítem intacto y agrega nuevos ítems")

            # 12b) fusionar_proyectos con eliminar_ausentes=True (solo Eckert 11123 puede dar bajas; Vera 10246 no)
            bajas_vera = []
            pproy.fusionar_proyectos(
                idx_m,
                [{"id": "SIN-COD__2563914", "requerimiento": "2563914", "items": []}],
                eliminar_ausentes=True, usuario="VERA", legajo="10246", eliminados_out=bajas_vera,
            )
            ok(bajas_vera == [] and len(idx_m["proyectos"]) == 2,
               "fusionar_proyectos: Vera (10246) NO elimina obras ausentes aunque eliminar_ausentes=True")
            bajas_sync = []
            g_s, om_s = pproy.fusionar_proyectos(
                idx_m,
                [{"id": "SIN-COD__2563914", "requerimiento": "2563914", "items": []}],
                eliminar_ausentes=True, usuario="ECKERT, ENZO EMANUEL", legajo="11123", eliminados_out=bajas_sync,
            )
            ok(bajas_sync == ["26P03M12_1"] and len(idx_m["proyectos"]) == 1
               and idx_m["proyectos"][0]["id"] == "SIN-COD__2563914"
               and len(idx_m.get("eliminados") or []) == 1
               and idx_m["eliminados"][0]["id"] == "26P03M12__26P03M12_1"
               and idx_m["eliminados"][0]["motivo_eliminacion"] == "ausente_en_pdf_erp",
               "fusionar_proyectos(eliminar_ausentes=True) mueve obras faltantes del PDF a eliminados")
            # Si la obra vuelve a figurar en un PDF posterior, sale de eliminados
            pproy.fusionar_proyectos(idx_m, [
                {"id": "26P03M12__26P03M12_1", "requerimiento": "26P03M12_1", "items": []},
            ])
            ok(len(idx_m["proyectos"]) == 2 and len(idx_m.get("eliminados") or []) == 0,
               "reincorporar una obra quita su copia previa de eliminados")

            # 13) revertir_pedido_prueba.py: últimos 4 dígitos, dry-run, --aplicar y ambigüedad
            import revertir_pedido_prueba as rev
            with redirect_stdout(io.StringIO()):
                r_dry = rev.revertir_pedidos(reg_tmp, ["0006"], limpiar_bitacora=True, aplicar=False)
            ok(r_dry["pedidos"] == 1 and r_dry["detalle"] == 1 and r_dry["bitacora"] >= 1
               and r_dry["resueltos"] == ["P-20261217-100006-0006"],
               f"revertir por últimos 4 dígitos resuelve el N° completo ({r_dry})")
            wb_dry = openpyxl.load_workbook(reg_tmp)
            ok(any(r.get("N° PEDIDO") == "P-20261217-100006-0006" for r in pp.filas_como_dict(wb_dry["Pedidos"])[1]),
               "revertir dry-run no borra el registro")
            # Prefijo '#' también funciona
            with redirect_stdout(io.StringIO()):
                r_hash = rev.revertir_pedidos(reg_tmp, ["#0006"], limpiar_bitacora=True, aplicar=False)
            ok(r_hash["resueltos"] == ["P-20261217-100006-0006"], "revertir acepta sufijo '#0006'")
            # Ambigüedad: dos pedidos que terminan igual -> rechaza sin borrar
            wb_amb = openpyxl.load_workbook(reg_tmp)
            ws_pa = wb_amb["Pedidos"]
            fila_copia = [ws_pa.cell(2, c).value for c in range(1, ws_pa.max_column + 1)]
            cab_pa = [str(c.value or "").strip().upper() for c in ws_pa[1]]
            fila_copia[cab_pa.index("N° PEDIDO")] = "P-20261218-999999-0006"
            ws_pa.append(fila_copia)
            reg_amb = tmp / "amb.xlsx"
            wb_amb.save(reg_amb)
            err_amb = None
            try:
                rev.revertir_pedidos(reg_amb, ["0006"], limpiar_bitacora=True, aplicar=True)
            except ValueError as e:
                err_amb = str(e)
            ok(err_amb is not None and "coinciden con 2 pedidos" in err_amb,
               "revertir aborta si los últimos 4 dígitos coinciden con más de un pedido")
            # Aplicar con solo los últimos 4 dígitos
            with redirect_stdout(io.StringIO()):
                rev.revertir_pedidos(reg_tmp, ["0006"], limpiar_bitacora=True, aplicar=True)
            wb_rev = openpyxl.load_workbook(reg_tmp)
            ok(not any(r.get("N° PEDIDO") == "P-20261217-100006-0006" for r in pp.filas_como_dict(wb_rev["Pedidos"])[1]),
               "revertir --aplicar elimina el pedido de prueba de Pedidos")
            ok(not any(r.get("N° PEDIDO") == "P-20261217-100006-0006" for r in pp.filas_como_dict(wb_rev["Detalle"])[1]),
               "revertir --aplicar elimina sus ítems de Detalle")
            ok(not any(str(wb_rev["Bitacora"].cell(row, 2).value or "") == "P-20261217-100006-0006" for row in range(2, wb_rev["Bitacora"].max_row + 1)),
               "revertir --limpiar-bitacora elimina sus entradas de Bitacora")
            _, p_hrev = pp.filas_como_dict(wb_rev["Proyectos"])
            n_hrev = next(r for r in p_hrev if r["PROYECTO_ID"] == "SIN-COD__REQ_X")
            ok(float(n_hrev["DISPONIBLE"]) == 2 and float(n_hrev["ENTREGADO APP"]) == 0,
               "revertir --aplicar restaura saldo disponible en hoja Proyectos")

            # 14) normalizar_codigo descarta NULL/NONE/00000000
            ok(all(pproy.normalizar_codigo(x) == "" for x in ("", "NULL", "null", "NONE", "N/A", "00000000", None)),
               "normalizar_codigo descarta NULL y centinelas")
            ok(pproy.normalizar_codigo("26P03M12") == "26P03M12", "normalizar_codigo conserva código válido")

            # 15) armar_mail_entrega excluye ítems no entregados en esta entrega (entregado_ahora=0)
            cuerpo_ent_f = pp.armar_mail_entrega({
                "nro": "P-20261217-100002-0002", "remito": "R-20261217-100002-0002", "legajo": "10246",
                "empleado": "VERA", "obra": "26P88M01", "cuenta": "1555111", "centro_costo": "0642",
                "ubicacion": "1551", "uso": "3401", "imputacion": "1-E-1555111-0642-1551-3401-26P88M01",
                "estado": "PARCIAL", "entregado_por": "ECKERT", "fecha_entrega": "2026-12-17 11:00",
                "observaciones_despacho": "Parcial",
                "items": [
                    {"matricula": "03102013525", "descripcion": "Cable", "um": "Metro", "cantidad": 10, "entregado": 4, "entregado_ahora": 4, "pendiente": 6, "causa": "Solo 4"},
                    {"matricula": "99887766554", "descripcion": "No entregado", "um": "Pieza", "cantidad": 2, "entregado": 0, "entregado_ahora": 0, "pendiente": 2, "causa": "Sin stock"},
                ],
            })
            ok("03102013525" in cuerpo_ent_f and "99887766554" not in cuerpo_ent_f,
               "armar_mail_entrega solo incluye materiales entregados (> 0)")
            # 16) Prevalencia ERP en calcular_saldos_proyecto y fusionar_proyectos (solo cambio de total no crea corte_version)
            idx_t = {"version": 1, "proyectos": [{
                "id": "26P88M01__26P88M01_1", "codigo": "26P88M01", "requerimiento": "26P88M01_1",
                "pdf_version": 1, "corte_en": "",
                "items": [
                    {"linea": 1, "matricula": "00000000001", "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
                    {"linea": 2, "matricula": "00000000002", "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
                    {"linea": 3, "matricula": "00000000003", "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
                    {"linea": 4, "matricula": "00000000004", "cantidad_total": 24, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 24},
                ],
            }], "eliminados": []}
            pproy.fusionar_proyectos(idx_t, [{
                "id": "26P88M01__26P88M01_1", "requerimiento": "26P88M01_1", "archivo_pdf": "proyectos/pdfs/t2.pdf",
                "items": [
                    {"linea": 1, "matricula": "00000000001", "cantidad_total": 10, "cantidad_entregada_pdf": 10, "cantidad_pendiente_pdf": 0},
                    {"linea": 2, "matricula": "00000000002", "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
                    {"linea": 3, "matricula": "00000000003", "cantidad_total": 15, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 15},
                    {"linea": 4, "matricula": "00000000004", "cantidad_total": 24, "cantidad_entregada_pdf": 6, "cantidad_pendiente_pdf": 18},
                ],
            }])
            pt = idx_t["proyectos"][0]
            ok(pt["items"][0].get("corte_version") == 2 and pt["items"][0]["erp_cortes"][0]["delta"] == 10,
               "fusionar_proyectos guarda corte_version=2 y erp_cortes cuando ERP entrega")
            ok("corte_version" not in pt["items"][1] and "corte_version" not in pt["items"][2],
               "fusionar_proyectos NO crea corte_version si ERP no entregó (ni siquiera al subir solo el total)")
            ok(pt["items"][2]["cantidad_total"] == 15 and pt["items"][2]["cantidad_pendiente_pdf"] == 15,
               "fusionar_proyectos actualiza total/pendiente sin borrar corte previo")
            from openpyxl import Workbook, load_workbook
            wb_t = Workbook()
            ws_p = wb_t.active; ws_p.title = "Pedidos"
            ws_p.append(["N° PEDIDO", "FECHA", "ESTADO", "PROYECTO_ID", "PDF_VERSION"])
            ws_p.append(["P-T1", "2026-12-17 08:00", "PENDIENTE", pt["id"], 1])
            ws_d = wb_t.create_sheet("Detalle")
            ws_d.append(["N° PEDIDO", "MATRÍCULA", "CANTIDAD", "CANTIDAD ENTREGADA"])
            ws_d.append(["P-T1", "00000000001", 10, 0])
            ws_d.append(["P-T1", "00000000002", 10, 0])
            ws_d.append(["P-T1", "00000000003", 10, 0])
            ws_d.append(["P-T1", "00000000004", 10, 0])
            sal_t = pp.calcular_saldos_proyecto(wb_t, pt)
            ok(sal_t["00000000001"]["en_curso_app"] == 0 and sal_t["00000000001"]["disponible"] == 0,
               "Python: ERP entregó total -> en_curso_app=0 (no queda Solicitado)")
            ok(sal_t["00000000002"]["en_curso_app"] == 10 and sal_t["00000000002"]["disponible"] == 0,
               "Python: ERP sin entrega -> conserva en_curso_app=10")
            ok(sal_t["00000000003"]["en_curso_app"] == 10 and sal_t["00000000003"]["disponible"] == 5,
               "Python: solo subió total (10->15) sin entrega ERP -> conserva 10 solicitados y suma 5 disp")
            ok(sal_t["00000000004"]["en_curso_app"] == 4 and sal_t["00000000004"]["disponible"] == 14,
               "Python: ERP entregó parcial (6 de 10) -> 4 siguen solicitados y 14 disponibles")

            # 17) Guard PDF_VERSION en registrar_entrega cuando un ítem tuvo corte_version > ver_ped + ENTREGADO ERP en hoja Proyectos
            reg_g = tmp / "reg_guard.xlsx"
            idx_g = tmp / "idx_guard.json"
            shutil.copy(orig_reg, reg_g)
            idx_g_data = {
                "version": 1, "eliminados": [],
                "proyectos": [{
                    "id": "26P55M01__R1", "codigo": "26P55M01", "requerimiento": "R1",
                    "referencia": "PRUEBA GUARD", "tiene_codigo": True, "pdf_version": 2,
                    "items": [
                        {"linea": 1, "matricula": "00000000001", "descripcion": "MAT A", "um": "Pieza", "cantidad_total": 10, "cantidad_entregada_pdf": 10, "cantidad_pendiente_pdf": 0, "corte_version": 2, "erp_cortes": [{"ver": 2, "ent_antes": 0, "ent_despues": 10, "delta": 10}]},
                        {"linea": 2, "matricula": "00000000002", "descripcion": "MAT B", "um": "Pieza", "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
                    ],
                }],
            }
            idx_g.write_text(json.dumps(idx_g_data), encoding="utf-8")
            wb_g = load_workbook(reg_g)
            wsp_g, wsd_g = wb_g["Pedidos"], wb_g["Detalle"]
            hp_g = {wsp_g.cell(1, c).value: c for c in range(1, wsp_g.max_column + 1)}
            hd_g = {wsd_g.cell(1, c).value: c for c in range(1, wsd_g.max_column + 1)}
            rg = wsp_g.max_row + 1
            for k, v in {
                "N° PEDIDO": "P-TEST-GUARD", "FECHA": "2026-12-17 09:00", "LEGAJO": "10246",
                "EMPLEADO": "VERA", "CÓDIGO DE OBRA": "26P55M01", "ESTADO": "PENDIENTE",
                "ÍTEMS": 2, "CANTIDAD PEDIDA": 20, "CANTIDAD ENTREGADA": 0,
                "PROYECTO_ID": "26P55M01__R1", "REFERENCIA_PROYECTO": "PRUEBA GUARD", "PDF_VERSION": 1,
                "OBSERVACIONES": "obs", "IMPUTACIÓN": "1-E-1555111-0642-1551-3401-26P55M01",
                "CUENTA": "1555111", "CENTRO DE COSTO": "0642", "LOCALIZACIÓN": "1551", "USO": "3401",
            }.items():
                if k in hp_g:
                    wsp_g.cell(rg, hp_g[k], v)
            for mat, desc in [("00000000001", "MAT A"), ("00000000002", "MAT B")]:
                rdg = wsd_g.max_row + 1
                for k, v in {
                    "N° PEDIDO": "P-TEST-GUARD", "FECHA": "2026-12-17 09:00", "LEGAJO": "10246",
                    "OBRA": "26P55M01", "MATRÍCULA": mat, "DESCRIPCIÓN": desc, "UM": "Pieza",
                    "CANTIDAD": 10, "CANTIDAD ENTREGADA": 0, "PENDIENTE": 10, "ESTADO": "PENDIENTE",
                }.items():
                    if k in hd_g:
                        wsd_g.cell(rdg, hd_g[k], v)
            wb_g.save(reg_g)
            pp.REGISTRO, pp.INDICE_PROYECTOS = reg_g, idx_g
            wb_g = load_workbook(reg_g)
            pp.actualizar_hoja_proyectos(wb_g)
            wspr_g = wb_g["Proyectos"]
            hpr_g = {wspr_g.cell(1, c).value: c for c in range(1, wspr_g.max_column + 1)}
            est_hoja = {str(wspr_g.cell(i, hpr_g["MATRÍCULA"]).value): wspr_g.cell(i, hpr_g["ESTADO"]).value for i in range(2, wspr_g.max_row + 1)}
            ok(est_hoja.get("00000000001") == "ENTREGADO ERP" and est_hoja.get("00000000002") == "SOLICITADO",
               "actualizar_hoja_proyectos marca ENTREGADO ERP para ítem entregado y SOLICITADO para pendiente")
            pp.registrar_entrega({
                "nro_pedido": "P-TEST-GUARD", "legajo": "11123", "observaciones": "Entrega MAT B",
                "items": [
                    {"matricula": "00000000001", "cantidad": 0, "causa": "Ya entregado por ERP"},
                    {"matricula": "00000000002", "cantidad": 10, "causa": ""},
                ],
            })
            wb_g2 = load_workbook(reg_g)
            ver_fin = int(wb_g2["Pedidos"].cell(rg, hp_g["PDF_VERSION"]).value)
            sal_fin = pp.calcular_saldos_proyecto(wb_g2, idx_g_data["proyectos"][0])
            ok(ver_fin == 1, "registrar_entrega conserva PDF_VERSION=1 cuando un ítem tiene corte_version > ver_ped")
            ok(sal_fin["00000000001"]["en_curso_app"] == 0 and sal_fin["00000000001"]["entregada_pdf"] == 10
               and sal_fin["00000000002"]["entregada_app"] == 10 and sal_fin["00000000002"]["disponible"] == 0,
               "saldos tras entrega parcial con corte ERP: MAT A=10 ERP (0 curso), MAT B=10 app (0 disp)")
            # 18) _asunto_mail espejo de Code.gs (dedupe, Req. para SIN-COD__, strip '| Anulación:')
            ok(pp._asunto_mail("NUEVO PEDIDO", "P-1", "26P42M03", "Proyecto 26P42M03 — 26P42M03 - Dist MG") == "NUEVO PEDIDO P-1 · Obra 26P42M03 · Dist MG",
               "_asunto_mail evita repetir el código de proyecto en el asunto")
            ok(pp._asunto_mail("NUEVO PEDIDO", "P-2", "00000000", "Proyecto (sin código) — ANKER", proyecto_id="SIN-COD__2563914") == "NUEVO PEDIDO P-2 · Req. 2563914 · ANKER",
               "_asunto_mail usa Req. <nro> en proyecto sin código")
            ok(pp._asunto_mail("ENTREGA PEDIDO", "P-3", "26P14M01", "DIST MG | Anulación: x") == "ENTREGA PEDIDO P-3 · Obra 26P14M01 · DIST MG",
               "_asunto_mail limpia sufijo | Anulación:")

            # 19) Prevalencia del encargado de almacén (11123) y rechazo de fechas como código
            idx_enc = {"version": 1, "actualizado_en": "", "proyectos": [{
                "id": "26P91M01__26P91M01_1", "codigo": "26P91M01", "requerimiento": "26P91M01_1",
                "referencia": "Preliminar", "tiene_codigo": True, "pdf_version": 1,
                "subido_por": "VERA", "subido_legajo": "10246", "archivo_pdf": "proyectos/pdfs/a.pdf",
                "items": [
                    {"linea": 1, "matricula": "00000000001", "descripcion": "A", "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10},
                    {"linea": 2, "matricula": "00000000009", "descripcion": "Extra", "cantidad_total": 1, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 1},
                ],
            }]}
            g_e, om_e = pproy.fusionar_proyectos(idx_enc, [{
                "id": "26P91M01__26P91M01_1", "codigo": "26P91M01", "requerimiento": "26P91M01_1",
                "referencia": "Oficial Eckert", "tiene_codigo": True, "archivo_pdf": "proyectos/pdfs/e.pdf",
                "items": [{"linea": 1, "matricula": "00000000001", "descripcion": "A", "cantidad_total": 10, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 10}],
            }], usuario="ECKERT, ENZO EMANUEL", legajo="11123")
            pe = idx_enc["proyectos"][0]
            ok(g_e == ["26P91M01_1"] and pe.get("cargado_por_encargado") is True and pe["subido_legajo"] == "11123"
               and pe["referencia"] == "Oficial Eckert" and len(pe["items"]) == 1 and "corte_version" not in pe["items"][0],
               "fusionar_proyectos: Eckert (11123) sobrescribe obra de otro usuario sin cortar ítems sin entrega ERP")
            prot_py, bajas_py = [], []
            g_a, om_a = pproy.fusionar_proyectos(idx_enc, [{
                "id": "26P91M01__26P91M01_1", "codigo": "26P91M01", "requerimiento": "26P91M01_1",
                "referencia": "Pisar", "tiene_codigo": True, "archivo_pdf": "proyectos/pdfs/a2.pdf",
                "items": [{"linea": 1, "matricula": "00000000001", "descripcion": "A", "cantidad_total": 10, "cantidad_entregada_pdf": 9, "cantidad_pendiente_pdf": 1}],
            }, {
                "id": "26P92M01__26P92M01_1", "codigo": "26P92M01", "requerimiento": "26P92M01_1",
                "tiene_codigo": True, "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 1, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 1}],
            }], eliminar_ausentes=True, usuario="VERA", legajo="10246", eliminados_out=bajas_py, protegidos_out=prot_py)
            ok(prot_py == ["26P91M01_1"] and not bajas_py and idx_enc["proyectos"][0]["items"][0]["cantidad_entregada_pdf"] == 0,
               "fusionar_proyectos: admin no encargado no puede sobrescribir ni eliminar obra de Eckert")
            ok(pproy.normalizar_codigo("20-jul-26") == "" and pproy.normalizar_codigo("20JUL26") == "" and pproy.normalizar_codigo("26P14M01") == "26P14M01",
               "normalizar_codigo rechaza fechas compactas/separadas y acepta códigos de obra")

            # 20) v2.11: permisos estrictos (solo 11123 y 10246), Vera solo-nuevos por código, Eckert unifica e ids_anteriores en procesar_pedido
            bloqueo_ok = True
            for leg_no in ("12684", "16088", "11188", "10486"):
                try:
                    pproy.fusionar_proyectos({"version": 1, "proyectos": []}, [], legajo=leg_no)
                    bloqueo_ok = False
                except PermissionError:
                    pass
            ok(bloqueo_ok, "fusionar_proyectos rechaza con PermissionError a 12684, 16088, 11188 y 10486")
            rc_cli = pproy.main([str(pdf_muestra), "--legajo", "12684", "--solo-mostrar"])
            ok(rc_cli == 4, "CLI procesar_proyectos.py devuelve rc=4 para legajo no autorizado")

            idx_v = {"version": 1, "proyectos": [{
                "id": "26P70M01__26P70M01_1", "codigo": "26P70M01", "requerimiento": "26P70M01_1",
                "tiene_codigo": True, "subido_legajo": "10246", "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 5, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 5}],
            }]}
            gv, omv = pproy.fusionar_proyectos(idx_v, [
                {"id": "26P70M01__26P70M01_2", "codigo": "26P70M01", "requerimiento": "26P70M01_2", "tiene_codigo": True, "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 9, "cantidad_entregada_pdf": 4, "cantidad_pendiente_pdf": 5}]},
                {"id": "26P71M01__26P71M01_1", "codigo": "26P71M01", "requerimiento": "26P71M01_1", "tiene_codigo": True, "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 2, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 2}]},
            ], legajo="10246", usuario="VERA")
            ok(gv == ["26P71M01_1"] and omv == ["26P70M01_2"] and len(idx_v["proyectos"]) == 2
               and idx_v["proyectos"][0]["items"][0]["cantidad_total"] == 5,
               "Vera (10246) solo agrega código nuevo (26P71M01) y omite cualquier otro req de código existente (26P70M01)")

            idx_u = {"version": 1, "proyectos": [
                {"id": "26P80M01__26P80M01_1", "codigo": "26P80M01", "requerimiento": "26P80M01_1", "tiene_codigo": True, "subido_legajo": "10246", "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 4, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 4}]},
                {"id": "20OCT26__26P80M01", "codigo": "20OCT26", "requerimiento": "26P80M01", "tiene_codigo": True, "subido_legajo": "11123", "cargado_por_encargado": True, "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 4, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 4}]},
            ]}
            unif_py = []
            pproy.fusionar_proyectos(idx_u, [
                {"id": "26P80M01__26P80M01_1", "codigo": "26P80M01", "requerimiento": "26P80M01_1", "tiene_codigo": True, "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 4, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 4}]},
            ], legajo="11123", usuario="ECKERT", unificados_out=unif_py)
            ok(len(idx_u["proyectos"]) == 1 and len(unif_py) == 1
               and idx_u["proyectos"][0]["id"] == "26P80M01__26P80M01_1"
               and "20OCT26__26P80M01" in (idx_u["proyectos"][0].get("ids_anteriores") or []),
               "Eckert (11123) unifica duplicado fecha corrupta en Python y preserva ids_anteriores")
            ok(pp.buscar_proyecto_en_indice({"26P80M01__26P80M01_1": idx_u["proyectos"][0]}, "20OCT26__26P80M01") is idx_u["proyectos"][0],
               "procesar_pedido.buscar_proyecto_en_indice resuelve alias desde ids_anteriores")
            idx_c = {"version": 1, "proyectos": [{"id": "15NOV26__26P85M01", "codigo": "15NOV26", "requerimiento": "26P85M01", "tiene_codigo": True, "subido_legajo": "11123", "cargado_por_encargado": True, "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 1, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 1}]}]}
            pproy.fusionar_proyectos(idx_c, [{"id": "26P85M01__26P85M01_1", "codigo": "26P85M01", "requerimiento": "26P85M01_1", "tiene_codigo": True, "items": [{"linea": 1, "matricula": "00000000001", "cantidad_total": 1, "cantidad_entregada_pdf": 0, "cantidad_pendiente_pdf": 1}]}], legajo="11123", usuario="ECKERT")
            ok(len(idx_c["proyectos"]) == 1 and idx_c["proyectos"][0]["id"] == "26P85M01__26P85M01_1" and "15NOV26__26P85M01" in (idx_c["proyectos"][0].get("ids_anteriores") or []),
               "Eckert (11123) promueve id canónico al reparar entrada corrupta sola y guarda el anterior en ids_anteriores")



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
