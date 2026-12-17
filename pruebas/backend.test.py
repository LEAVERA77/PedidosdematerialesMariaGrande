#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Pruebas del backend (GitHub Action) sin tocar el registro real.
Uso:  python pruebas/backend.test.py
      (requiere: pip install openpyxl)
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
sys.path.insert(0, str(RAIZ / 'scripts'))

spec = importlib.util.spec_from_file_location('procesar', RAIZ / 'scripts' / 'procesar_pedido.py')
mod = importlib.util.module_from_spec(spec)
spec.loader.exec_module(mod)

from openpyxl import load_workbook  # noqa: E402

pasadas = 0
falladas = 0

M1 = '01511306473'   # Aceite para transformador · Litro
M2 = '01531010028'   # Gránulos absorbentes de líquidos · Kilogramo


def ok(cond, msg):
    global pasadas, falladas
    if cond:
        pasadas += 1
    else:
        falladas += 1
        print('  ✗ ' + msg)


def grupo(n):
    print('\n• ' + n)


def ejecutar(datos: dict) -> int:
    """Ejecuta main() del backend con DATOS inyectado."""
    os.environ['DATOS'] = json.dumps(datos, ensure_ascii=False)
    return mod.main()


tmp = Path(tempfile.mkdtemp(prefix='pedidos_test_'))
try:
    # --- Registro inicial de prueba (mismo generador que el real) ----------
    mod.REGISTRO = tmp / 'Pedidos_Maria_Grande.xlsx'
    mod.MAESTRO = RAIZ / 'Maestro de matrículas ENERSA 2026.xlsx'

    import crear_registro_inicial as inicial
    inicial.REGISTRO = mod.REGISTRO
    inicial.main()

    grupo('Registro inicial (versión 2)')
    wb = load_workbook(mod.REGISTRO)
    ok(set(wb.sheetnames) == {'Empleados', 'Pedidos', 'Detalle', 'Bitacora'}, 'tiene las 4 hojas')
    ok(wb['Empleados'].max_row == 28, 'tiene los 27 empleados (sin PIN)')
    ok(all(wb['Empleados'].cell(row=f, column=3).value in (None, '') for f in range(2, 29)),
       'ningún PIN viene precargado')
    cab_p = [c.value for c in wb['Pedidos'][1]]
    cab_d = [c.value for c in wb['Detalle'][1]]
    ok(len(cab_p) == 19 and 'IMPUTACIÓN' in cab_p and 'CENTRO DE COSTO' in cab_p and 'LOCALIZACIÓN' in cab_p,
       'Pedidos tiene las 19 columnas nuevas (cuenta, centro, localización, uso, imputación)')
    ok(len(cab_d) == 12 and 'CANTIDAD ENTREGADA' in cab_d and 'CAUSA' in cab_d and 'PENDIENTE' in cab_d,
       'Detalle tiene las 12 columnas nuevas (entregado, pendiente, causa)')
    fila_enc = next(f for f in range(2, wb['Empleados'].max_row + 1)
                    if wb['Empleados'].cell(row=f, column=1).value == '11123')
    ok('ECKERT' in str(wb['Empleados'].cell(row=fila_enc, column=2).value),
       'el encargado de suministro es el Leg. 11123 (ECKERT, ENZO EMANUEL)')
    wb.close()

    pedido = {
        'accion': 'pedido',
        'nro_pedido': 'P-20261130-101500-1234',
        'fecha': '2026-11-30 10:15',
        'legajo': '11188',
        'usuario': 'CIARROCA, ENZO SIMON',
        'obra': 'ab12cd34',
        'cuenta': '5120100',
        'centro_costo': '0253',
        'ubicacion': '3320',
        'uso': '3401',
        'observaciones': 'Materiales para la reparación de la línea de media tensión',
        'items': [
            {'matricula': M1, 'descripcion': 'Aceite para transformador', 'um': 'Litro', 'cantidad': 100},
            {'matricula': M2, 'descripcion': 'Gránulos absorbentes de líquidos', 'um': 'Kilogramo', 'cantidad': 6},
            {'matricula': M1, 'cantidad': 10},  # repetido: se debe sumar
        ],
        'dispositivo': {'id': 'DV-ABC123DEF456', 'huella': 'a' * 64},
        'origen': 'prueba',
    }

    grupo('Alta de pedido (17 columnas + imputación)')
    ok(ejecutar(pedido) == 0, 'el alta termina sin error')
    wb = load_workbook(mod.REGISTRO)
    ws_p, ws_d = wb['Pedidos'], wb['Detalle']
    ok(ws_p.max_row == 2, 'se agregó 1 fila a Pedidos')
    ok(ws_d.max_row == 3, 'el material repetido quedó en una sola línea del Detalle (2 ítems)')
    ok(ws_p.cell(row=2, column=5).value == 'AB12CD34', 'el Código de Obra se guarda en mayúscula')
    ok(ws_p.cell(row=2, column=6).value == '5120100', 'guarda la cuenta contable')
    ok(ws_p.cell(row=2, column=7).value == '0253', 'guarda el centro de costo')
    ok(ws_p.cell(row=2, column=8).value == '3320', 'guarda la localización')
    ok(ws_p.cell(row=2, column=9).value == '3401', 'guarda el uso')
    ok(ws_p.cell(row=2, column=10).value == '1-E-5120100-0253-3320-3401-AB12CD34',
       'arma la imputación 1-E-cuenta-cc-localización-uso-obra')
    ok(ws_p.cell(row=2, column=12).value == 'PENDIENTE', 'el pedido nace PENDIENTE')
    ok(float(ws_p.cell(row=2, column=14).value) == 116, 'cantidad pedida sumada (100+10+6 = 116)')
    ok(float(ws_p.cell(row=2, column=15).value) == 0, 'cantidad entregada arranca en 0')
    ok(ws_d.cell(row=2, column=8).value == 110, 'la línea repetida del Detalle suma (100+10)')
    ok(ws_d.cell(row=2, column=10).value == 110, 'el pendiente inicial es igual a lo pedido')
    ok(wb['Bitacora'].max_row == 2, 'quedó registro en la Bitácora')
    wb.close()

    grupo('Validaciones del pedido (todo o nada)')
    antes = mod.REGISTRO.read_bytes()
    ok(ejecutar(pedido) == 3, 'reenviar el mismo número de pedido se rechaza (sin duplicar)')
    ok(mod.REGISTRO.read_bytes() == antes, 'el rechazo no modificó el registro')

    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101601-0002', obra='AB12')) == 3,
       'Código de Obra de 4 caracteres se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101602-0003', obra='AB12-CD34')) == 0,
       'Código de Obra "AB12-CD34" se acepta (sin separadores → 8 alfanuméricos)')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101602-0003b', obra='00000000')) == 0,
       'Código de Obra 00000000 (mantenimiento) se acepta')

    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101603-0004', legajo='99999')) == 3, 'legajo inexistente se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101604-0005', items=[])) == 3, 'pedido sin ítems se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101605-0006',
                     items=[{'matricula': '00000000000', 'cantidad': 1}])) == 3, 'matrícula inexistente se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101606-0007',
                     items=[{'matricula': M1, 'cantidad': -2}])) == 3, 'cantidad negativa se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101607-0008',
                     items=[{'matricula': M1, 'cantidad': 0}])) == 3, 'cantidad cero se rechaza')

    # Campos obligatorios nuevos
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101608-0009', cuenta='9999998')) == 3,
       'cuenta que no está en el plan se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101608-0009', cuenta='5120')) == 3,
       'cuenta con formato inválido se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101610-0011', centro_costo='4501')) == 3,
       'centro de costo que no está en el plan se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101609-0010b', cuenta='5120400',
                     centro_costo='0262', uso='3404')) == 0,
       'cuenta, centro y uso del plan oficial se aceptan')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101609-0010', uso='9999')) == 3, 'uso desconocido se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101610-0011', centro_costo='')) == 3,
       'centro de costo vacío se rechaza')
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101611-0012', observaciones='ok')) == 3,
       'observaciones de menos de 3 caracteres se rechazan')

    # Prohibido: pedido con 15 ítems (sin límite)
    muchos = [{'matricula': M1, 'cantidad': 1} for _ in range(15)]
    ok(ejecutar(dict(pedido, nro_pedido='P-20261130-101612-0013', items=muchos)) == 0,
       'un pedido con 15 líneas se acepta (ítems sin límite)')

    wb = load_workbook(mod.REGISTRO)
    ok(wb['Pedidos'].max_row == 6, 'pasaron solo los 5 pedidos válidos (los rechazos no escribieron)')
    wb.close()

    grupo('Despacho del encargado (entrega parcial con causa)')
    base_entrega = {
        'accion': 'pedido_entregar',
        'nro_pedido': 'P-20261130-101500-1234',
        'legajo': '11123',
        'admin_legajo': '11123',
        'encargado': 'ECKERT, ENZO EMANUEL',
        'observaciones': 'Se entrega lo disponible en el almacén',
        'items': [
            {'matricula': M1, 'cantidad': 80, 'causa': 'Falta stock: ingresan 30 L el jueves'},
            {'matricula': M2, 'cantidad': 6},
        ],
    }
    ok(ejecutar(base_entrega) == 0, 'el encargado de suministro (11123) puede despachar')
    wb = load_workbook(mod.REGISTRO)
    ws_p, ws_d = wb['Pedidos'], wb['Detalle']
    ok(ws_p.cell(row=2, column=12).value == 'PARCIAL', 'el pedido queda PARCIAL (quedan pendientes)')
    ok(float(ws_p.cell(row=2, column=15).value) == 86, 'cantidad entregada del pedido (80+6)')
    ok('11123' in str(ws_p.cell(row=2, column=17).value), 'queda registrado quién despachó')
    ok('Despacho: Se entrega lo disponible' in str(ws_p.cell(row=2, column=11).value),
       'la observación del despacho se guarda en el pedido')
    ok(ws_d.cell(row=2, column=9).value == 80 and ws_d.cell(row=2, column=10).value == 30,
       'la línea 1 queda 80 entregado / 30 pendiente')
    ok('jueves' in str(ws_d.cell(row=2, column=11).value), 'la causa del faltante queda en el Detalle')
    ok(ws_d.cell(row=2, column=12).value == 'PARCIAL', 'la línea con faltante queda PARCIAL')
    ok(ws_d.cell(row=3, column=12).value == 'ENTREGADO', 'la línea completa queda ENTREGADO')
    wb.close()

    grupo('Controles del despacho')
    ok(ejecutar(dict(base_entrega, nro_pedido='P-20261130-101500-1234', legajo='11188',
                     admin_legajo='11188')) == 3, 'un empleado común no puede despachar')
    ok(ejecutar(dict(base_entrega, observaciones='')) == 3,
       'las observaciones del despacho son obligatorias')
    ok(ejecutar(dict(base_entrega, items=[{'matricula': M2, 'cantidad': 20,
                                          'causa': 'Sin stock'}])) == 3,
       'no se puede entregar más de lo que quedó pendiente')
    ok(ejecutar(dict(base_entrega, items=[{'matricula': M1, 'cantidad': 5}])) == 3,
       'si entrega menos que el pendiente, la causa es obligatoria')
    ok(ejecutar(dict(base_entrega, items=[{'matricula': '00000000000', 'cantidad': 1,
                                          'causa': 'x'}])) == 3,
       'no se puede entregar una matrícula ajena al pedido')
    ok(ejecutar(dict(base_entrega, items=[{'matricula': M1, 'cantidad': 0}])) == 3,
       'una entrega sin cantidades se rechaza')

    grupo('Segunda entrega: completa el pedido')
    ok(ejecutar(dict(base_entrega, observaciones='Llega el resto del aceite',
                     items=[{'matricula': M1, 'cantidad': 30}])) == 0,
       'el remanente se entrega en una segunda vuelta')
    wb = load_workbook(mod.REGISTRO)
    ws_p, ws_d = wb['Pedidos'], wb['Detalle']
    ok(ws_p.cell(row=2, column=12).value == 'ENTREGADO', 'el pedido pasa a ENTREGADO')
    ok(float(ws_p.cell(row=2, column=14).value) == 116, 'entregado total 116')
    ok(ws_d.cell(row=2, column=9).value == 110 and ws_d.cell(row=2, column=10).value == 0,
       'la línea 1 queda completa (110/0)')
    wb.close()

    grupo('Anulación (solo administradores)')
    ok(ejecutar({'accion': 'pedido_anular', 'nro_pedido': 'P-20261130-101612-0013',
                 'legajo': '11123', 'observaciones': 'no debería'}) == 3,
       'el encargado no puede anular pedidos')
    # Un empleado común SÍ puede anular el suyo (ver grupo "El creador borra su pedido"),
    # pero no el de otra persona.
    ok(ejecutar({'accion': 'pedido_anular', 'nro_pedido': 'P-20261130-101612-0013',
                 'legajo': '11188', 'legajo_pedido': '10246',
                 'observaciones': 'no debería'}) == 3,
       'un empleado común no puede anular el pedido de otro')
    ok(ejecutar({'accion': 'pedido_anular', 'nro_pedido': 'P-20261130-101612-0013',
                 'legajo': '12684', 'observaciones': 'Pedido duplicado'}) == 0,
       'el administrador anula con observaciones')
    wb = load_workbook(mod.REGISTRO)
    ws_a = wb['Pedidos']
    fila_anul = next(f for f in range(2, ws_a.max_row + 1)
                     if ws_a.cell(row=f, column=1).value == 'P-20261130-101612-0013')
    ok(ws_a.cell(row=fila_anul, column=12).value == 'ANULADO', 'el pedido queda ANULADO')
    ok('Pedido duplicado' in str(ws_a.cell(row=fila_anul, column=11).value),
       'guarda el motivo de la anulación')
    ok(ejecutar({'accion': 'pedido_anular', 'nro_pedido': 'P-20261130-101612-0013',
                 'legajo': '12684', 'observaciones': 'otra vez'}) == 3,
       'un pedido anulado no se vuelve a anular')
    ok(ejecutar(dict(base_entrega, nro_pedido='P-20261130-101612-0013')) == 3,
       'un pedido ANULADO no se entrega')
    wb.close()

    grupo('El creador borra su propio pedido')
    # Pedido del empleado 11188 (CIARROCA), todavía pendiente
    pedido_ciarroca = {
        'accion': 'pedido', 'nro_pedido': 'P-20261130-120000-7777',
        'fecha': '2026-11-30 12:00', 'legajo': '11188', 'usuario': 'CIARROCA, ENZO SIMON',
        'obra': '26P01M01', 'cuenta': '1555111', 'centro_costo': '0642',
        'ubicacion': '3320', 'uso': '3401', 'observaciones': 'Prueba de borrado',
        'items': [{'matricula': '01511306473', 'descripcion': 'Aceite para transformador',
                   'um': 'Litro', 'cantidad': 1}],
        'dispositivo': {'id': 'DV-TEST', 'huella': 'x'},
    }
    ok(ejecutar(pedido_ciarroca) == 0, 'el empleado 11188 carga su pedido')

    ok(ejecutar({'accion': 'pedido_anular', 'nro_pedido': 'P-20261130-120000-7777',
                 'legajo': '11188', 'legajo_pedido': '11188'}) == 0,
       'el creador borra su pedido SIN escribir motivo')
    wb = load_workbook(mod.REGISTRO)
    ws_b = wb['Pedidos']
    fila_b = next(f for f in range(2, ws_b.max_row + 1)
                  if ws_b.cell(row=f, column=1).value == 'P-20261130-120000-7777')
    ok(ws_b.cell(row=fila_b, column=12).value == 'ANULADO', 'su pedido queda ANULADO en el registro')
    wb.close()

    # Otro empleado no puede borrarlo
    pedido_gimenez = dict(pedido_ciarroca, nro_pedido='P-20261130-120000-8888',
                          legajo='13870', usuario='GIMENEZ, RAUL')
    ok(ejecutar(pedido_gimenez) == 0, 'el empleado 13870 carga otro pedido')
    ok(ejecutar({'accion': 'pedido_anular', 'nro_pedido': 'P-20261130-120000-8888',
                 'legajo': '11188', 'legajo_pedido': '11188'}) == 3,
       'el creador NO puede borrar el pedido de otra persona')
    ok(ejecutar({'accion': 'pedido_anular', 'nro_pedido': 'P-20261130-120000-8888',
                 'legajo': '13870', 'legajo_pedido': '13870',
                 'observaciones': 'Ya no lo necesito'}) == 0,
       'el dueño sí lo borra y el motivo queda guardado')
    wb = load_workbook(mod.REGISTRO)
    ws_b = wb['Pedidos']
    fila_b = next(f for f in range(2, ws_b.max_row + 1)
                  if ws_b.cell(row=f, column=1).value == 'P-20261130-120000-8888')
    ok('Ya no lo necesito' in str(ws_b.cell(row=fila_b, column=11).value),
       'el motivo escrito por el creador queda en OBSERVACIONES')
    wb.close()

    # Un pedido ya entregado no se puede borrar
    ok(ejecutar({'accion': 'pedido_anular', 'nro_pedido': 'P-20261130-101613-0014',
                 'legajo': '11188', 'legajo_pedido': '11188'}) == 3,
       'un pedido ya entregado no se puede borrar')

    grupo('PIN: alta y login')
    sal = 'a1b2c3d4'
    pin = '4821'
    h = mod.sha256(sal + '|11188|' + pin)
    ok(ejecutar({'accion': 'pin_establecer', 'legajo': '11188', 'sal': sal,
                 'pin_hash': h, 'usuario': 'CIARROCA, ENZO SIMON'}) == 0, 'el alta de PIN se registra')
    wb = load_workbook(mod.REGISTRO)
    fila = next(f for f in range(2, wb['Empleados'].max_row + 1)
                if wb['Empleados'].cell(row=f, column=1).value == '11188')
    celda = wb['Empleados'].cell(row=fila, column=3).value
    wb.close()
    ok(celda == sal + '$' + h, 'el PIN se guarda como SAL$HASH (nunca en texto)')
    ok(mod.estado_pin_valido(celda, '11188', '4821') is True, 'el PIN correcto valida')
    ok(mod.estado_pin_valido(celda, '11188', '0000') is False, 'un PIN incorrecto no valida')

    ok(ejecutar({'accion': 'login', 'legajo': '11188', 'pin': '4821'}) == 0, 'login válido ejecuta ok')
    ok(ejecutar({'accion': 'login', 'legajo': '11188', 'pin': '1111'}) == 0, 'login inválido ejecuta ok (responde ok:false)')

    grupo('Reset de PIN (solo administradores)')
    ok(ejecutar({'accion': 'pin_resetear', 'legajo': '11188', 'admin_legajo': '11188'}) == 3,
       'un empleado común no puede restablecer PIN')
    ok(ejecutar({'accion': 'pin_resetear', 'legajo': '11188', 'admin_legajo': '12684'}) == 0,
       'un administrador sí puede restablecer PIN')
    wb = load_workbook(mod.REGISTRO)
    fila = next(f for f in range(2, wb['Empleados'].max_row + 1)
                if wb['Empleados'].cell(row=f, column=1).value == '11188')
    ok(wb['Empleados'].cell(row=fila, column=3).value in (None, ''), 'la celda PIN queda vacía')
    wb.close()

    grupo('Mails (cuerpo que arma el backend)')
    cuerpo_pedido = mod.armar_mail_pedido('P-20261130-101500-1234', {
        'empleado': 'CIARROCA, ENZO SIMON', 'legajo': '11188', 'fecha': '2026-11-30 10:15',
        'obra': 'AB12CD34', 'cuenta': '5120100', 'centro_costo': '0253', 'ubicacion': '3320',
        'uso': '3401', 'imputacion': '1-E-5120100-0253-3320-3401-AB12CD34',
        'observaciones': 'Materiales para la obra', 'items': pedido['items'], 'total': 116,
    })
    ok('1-E-5120100-0253-3320-3401-AB12CD34' in cuerpo_pedido, 'el mail del pedido lleva la imputación')
    ok('Materiales' in cuerpo_pedido, 'el mail del pedido lleva el nombre de la cuenta')
    ok('3401 - Redes 0,380/0,220 kV' in cuerpo_pedido, 'el mail del pedido lleva el nombre del uso')

    cuerpo_entrega = mod.armar_mail_entrega({
        'nro': 'P-20261130-101500-1234', 'remito': 'R-20261130-101500-1234', 'legajo': '11188',
        'empleado': 'CIARROCA, ENZO SIMON', 'obra': 'AB12CD34', 'cuenta': '5120100',
        'centro_costo': '0253', 'ubicacion': '3320', 'uso': '3401',
        'imputacion': '1-E-5120100-0253-3320-3401-AB12CD34',
        'estado': 'PARCIAL', 'entregado_por': 'ECKERT, ENZO EMANUEL · Leg. 11123',
        'fecha_entrega': '2026-11-30 13:00', 'observaciones_despacho': 'Se entrega lo disponible',
        'items': [
            {'matricula': M1, 'descripcion': 'Aceite para transformador', 'um': 'Litro',
             'cantidad': 110, 'entregado': 80, 'pendiente': 30, 'causa': 'Falta stock'},
            {'matricula': M2, 'descripcion': 'Gránulos', 'um': 'Kilogramo', 'cantidad': 6,
             'entregado': 6, 'pendiente': 0, 'causa': ''},
        ],
    })
    ok('REMITO R-20261130-101500-1234' in cuerpo_entrega, 'el mail de entrega lleva el remito')
    ok('causa: Falta stock' in cuerpo_entrega, 'el mail de entrega lleva la causa del faltante')
    ok('Pendiente 30' in cuerpo_entrega, 'el mail de entrega lleva el pendiente')

    grupo('Bitácora')
    wb = load_workbook(mod.REGISTRO)
    acciones = [wb['Bitacora'].cell(row=f, column=3).value for f in range(2, wb['Bitacora'].max_row + 1)]
    wb.close()
    for esperada in ('PEDIDO', 'ENTREGA', 'PIN_ALTA', 'PIN_RESET', 'ANULADO'):
        ok(esperada in acciones, f'la bitácora registró {esperada}')

finally:
    shutil.rmtree(tmp, ignore_errors=True)

print('\n──────────────────────────────────────────')
print(f'Pruebas backend: {pasadas} correctas, {falladas} fallidas')
if falladas:
    sys.exit(1)
print('✅ Todo OK')
