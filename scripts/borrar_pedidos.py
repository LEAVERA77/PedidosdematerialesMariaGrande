#!/usr/bin/env python3
"""
Borra pedidos del registro por legajo y estado. NO envía ningún mail.

    python3 scripts/borrar_pedidos.py --legajo 10246                  # sólo simula
    python3 scripts/borrar_pedidos.py --legajo 10246 --estados PENDIENTE ANULADO --aplicar

· Borra la fila de la hoja "Pedidos" y sus líneas en "Detalle".
· NO borra nada de la hoja "Bitacora": ahí queda una entrada BORRADO por
  pedido, con el legajo de quien pidió la limpieza. Es la trazabilidad del
  almacén: un pedido puede dejar de existir como pedido, pero no se puede
  hacer desaparecer el hecho de que existió.
· Los pedidos por los que ya pasó algo (ENTREGADO, entrega parcial) NO se
  tocan salvo que se pase --forzar.
"""
import argparse
import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl

RAIZ = Path(__file__).resolve().parent.parent
REGISTRO = RAIZ / 'Pedidos_Maria_Grande.xlsx'
ESTADOS_VALIDOS = ('PENDIENTE', 'ANULADO', 'ENTREGADO')


def columna(cabecera, nombre):
    for i, c in enumerate(cabecera):
        if str(c).strip().upper() == nombre:
            return i
    raise SystemExit(f'No encontré la columna "{nombre}" en el registro.')


def main():
    ap = argparse.ArgumentParser(description='Borra pedidos del registro (sin mails).')
    ap.add_argument('--legajo', required=True, help='Legajo del solicitante')
    ap.add_argument('--estados', nargs='+', default=['PENDIENTE', 'ANULADO'],
                    choices=ESTADOS_VALIDOS, help='Estados a borrar')
    ap.add_argument('--aplicar', action='store_true', help='Sin esto sólo muestra qué haría')
    ap.add_argument('--forzar', action='store_true', help='Incluye pedidos con entregas')
    ap.add_argument('--archivo', default=str(REGISTRO))
    args = ap.parse_args()

    legajo = str(args.legajo).strip()
    estados = tuple(e.upper() for e in args.estados)

    ruta = Path(args.archivo)
    wb = openpyxl.load_workbook(ruta)
    if 'Pedidos' not in wb.sheetnames:
        raise SystemExit('El registro no tiene la hoja "Pedidos".')
    ps = wb['Pedidos']
    cab = [c.value for c in ps[1]]
    i_nro = columna(cab, 'N° PEDIDO')
    i_leg = columna(cab, 'LEGAJO')
    i_est = columna(cab, 'ESTADO')
    i_emp = columna(cab, 'EMPLEADO') if 'EMPLEADO' in [str(c).upper() for c in cab] else None
    i_obs = columna(cab, 'OBSERVACIONES') if 'OBSERVACIONES' in [str(c).upper() for c in cab] else None
    i_ent = columna(cab, 'CANTIDAD ENTREGADA') if 'CANTIDAD ENTREGADA' in [str(c).upper() for c in cab] else None

    candidatos = []
    for f in range(ps.max_row, 1, -1):
        if str(ps.cell(f, i_leg + 1).value or '').strip() != legajo:
            continue
        estado = str(ps.cell(f, i_est + 1).value or '').strip().upper()
        if estado not in estados:
            continue
        entregado = 0
        if i_ent is not None:
            try:
                entregado = float(ps.cell(f, i_ent + 1).value or 0)
            except (TypeError, ValueError):
                entregado = 0
        if entregado > 0 and not args.forzar:
            print(f'  · se omite {ps.cell(f, i_nro+1).value} ({estado}): ya tiene {entregado:g} entregado')
            continue
        candidatos.append({
            'fila': f,
            'nro': ps.cell(f, i_nro + 1).value,
            'estado': estado,
            'empleado': ps.cell(f, i_emp + 1).value if i_emp is not None else '',
            'observaciones': (ps.cell(f, i_obs + 1).value if i_obs is not None else '') or '',
        })

    if not candidatos:
        print(f'No hay pedidos de {legajo} en estado {"/".join(estados)}.')
        return 0

    print(f'Pedidos de {legajo} a borrar ({len(candidatos)}):')
    for c in candidatos:
        print(f'  · {c["nro"]}  {c["estado"]:<10} {str(c["observaciones"])[:50]}')

    if not args.aplicar:
        print('\n(simulación: nada se modificó. Agregá --aplicar para borrar de verdad)')
        return 0

    # copia de seguridad antes de tocar nada
    respaldo = ruta.with_name(ruta.stem + '_antes_de_borrar.xlsx')
    shutil.copy(ruta, respaldo)
    print(f'\nRespaldo: {respaldo.name}')

    numeros = {str(c['nro']) for c in candidatos}
    for c in sorted(candidatos, key=lambda x: x['fila'], reverse=True):
        ps.delete_rows(c['fila'])
    print(f'Eliminadas {len(candidatos)} filas de "Pedidos".')

    if 'Detalle' in wb.sheetnames:
        ds = wb['Detalle']
        cabd = [x.value for x in ds[1]]
        j = columna(cabd, 'N° PEDIDO')
        quitadas = 0
        for f in range(ds.max_row, 1, -1):
            if str(ds.cell(f, j + 1).value or '') in numeros:
                ds.delete_rows(f)
                quitadas += 1
        print(f'Eliminadas {quitadas} líneas de "Detalle".')

    if 'Bitacora' in wb.sheetnames:
        bs = wb['Bitacora']
        if bs.cell(1, 1).value == 'FECHA':
            bs.delete_rows(1)
        ahora = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        empleado = candidatos[0]['empleado'] or ''
        for c in sorted(candidatos, key=lambda x: str(x['nro'])):
            bs.append([ahora, c['nro'], 'BORRADO', legajo, empleado,
                       f'Pedido {c["estado"]} eliminado del registro (borrado por legajo)',
                       'BACKUP'])
        bs.append([ahora, '', 'LIMPIEZA', legajo, empleado,
                   f'Borrados {len(candidatos)} pedido(s): ' + ', '.join(sorted(numeros)),
                   'BACKUP'])
        print(f'Bitacora: {len(candidatos)} BORRADO + 1 LIMPIEZA (no se borra la bitácora).')

    wb.save(ruta)
    print(f'\nListo. {len(candidatos)} pedido(s) borrado(s). NO se envió ningún mail.')
    return 0


if __name__ == '__main__':
    sys.exit(main())
