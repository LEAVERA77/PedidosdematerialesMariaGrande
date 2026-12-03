#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Genera src/catalogos.js con los planes oficiales de ENERSA subidos al repositorio:

    Plan_de_Cuentas.xlsx              → cuentas contables       (880)
    Plan de Centros de Costos.xlsx    → centros de costo        (243)
    Plan_de_Usos.xls                  → usos                    (423)
    Plan de Ubicaciones Geograficas.xls → ubicaciones geográficas (158)

Esos archivos son la única fuente de verdad de la imputación:

    1-E-<Cuenta>-<Centro de costo>-<Uso>-<Código de obra>

Uso:
    python scripts/generar_catalogos.py

Si un plan no está, el catálogo correspondiente queda vacío en lugar de romper
el build (la app muestra el aviso correspondiente).
"""
from __future__ import annotations

import datetime as dt
import json
import re
import unicodedata
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent

PLANES = {
    'cuentas': ['Plan_de_Cuentas.xlsx', 'Plan_de_Cuentas.xls'],
    'centros': ['Plan de Centros de Costos.xlsx', 'Plan de Centros de Costos.xls'],
    'usos': ['Plan_de_Usos.xls', 'Plan_de_Usos.xlsx'],
    'ubicaciones': ['Plan de Ubicaciones Geograficas.xls', 'Plan de Ubicaciones Geograficas.xlsx'],
}

# Marca direccional y espacios invisibles que traen los reportes de Oracle.
INVISIBLES = dict.fromkeys(map(ord, '\u202a\u202b\u202c\u202d\u202e\u200e\u200f\u200b\ufeff'), None)

# Fila de encabezado de cada plan: (columna del código, texto que la identifica)
CABECERAS = {
    'cuentas': ('Cuenta', ('cuenta',)),
    'centros': ('Centro de Costo', ('centro de costo',)),
    'usos': ('Uso', ('uso',)),
    'ubicaciones': ('Ubic.Geográfica', ('ubic.geogr', 'ubicacion', 'ubicación', 'ubic')),
}


def limpiar(valor) -> str:
    if valor is None:
        return ''
    texto = str(valor).translate(INVISIBLES)
    texto = texto.replace('\r', ' ').replace('\n', ' ')
    return re.sub(r'\s+', ' ', texto).strip()


def codigo_limpio(valor) -> str:
    return re.sub(r'[^0-9A-Za-z]', '', limpiar(valor)).upper()


def sin_acentos(texto: str) -> str:
    return ''.join(c for c in unicodedata.normalize('NFD', texto)
                   if unicodedata.category(c) != 'Mn').lower()


def leer_filas(ruta: Path):
    """Devuelve las filas del primer libro/hoja como listas de celdas."""
    sufijo = ruta.suffix.lower()
    if sufijo == '.xlsx':
        from openpyxl import load_workbook
        wb = load_workbook(ruta, read_only=True, data_only=True)
        try:
            hoja = wb[wb.sheetnames[0]]
            return [list(fila) for fila in hoja.iter_rows(values_only=True)]
        finally:
            wb.close()
    if sufijo == '.xls':
        import xlrd
        libro = xlrd.open_workbook(str(ruta))
        hoja = libro.sheet_by_index(0)
        return [[hoja.cell_value(r, c) for c in range(hoja.ncols)] for r in range(hoja.nrows)]
    raise ValueError(f'Formato no soportado: {ruta.name}')


def buscar_plan(clave: str) -> Path | None:
    for nombre in PLANES[clave]:
        ruta = RAIZ / nombre
        if ruta.exists() and ruta.stat().st_size > 500:
            return ruta
    return None


def leer_plan(clave: str):
    """Devuelve (archivo, actualizado, [(codigo, nombre, activo), ...])."""
    ruta = buscar_plan(clave)
    if ruta is None:
        return None, '', []

    filas = leer_filas(ruta)
    col_codigo, alias = CABECERAS[clave]

    # 1) ubicar la fila de encabezado y la columna del nombre
    cabecera = -1
    for i, fila in enumerate(filas[:40]):
        for j, celda in enumerate(fila[:3]):
            texto = sin_acentos(limpiar(celda))
            if texto in alias or any(texto.startswith(a) for a in alias):
                cabecera = i
                break
        if cabecera >= 0:
            break
    if cabecera < 0:
        return ruta.name, '', []

    titulos = [sin_acentos(limpiar(c)) for c in filas[cabecera]]
    col_nombre = next((j for j, t in enumerate(titulos) if t.startswith('descrip')), 1)
    col_activo = next((j for j, t in enumerate(titulos) if t.startswith('activ')), None)

    # 2) leer las filas válidas
    registros = []
    vistos = set()
    for fila in filas[cabecera + 1:]:
        if not fila:
            continue
        crudo_codigo = limpiar(fila[0] if len(fila) > 0 else '')
        nombre = limpiar(fila[col_nombre]) if len(fila) > col_nombre else ''
        # columnas numéricas de Excel llegan como 5120100.0
        if re.fullmatch(r'\d+\.0+', crudo_codigo):
            crudo_codigo = crudo_codigo.split('.')[0]
        codigo = re.sub(r'[^0-9A-Za-z]', '', crudo_codigo).upper()
        if not codigo or not nombre or codigo in vistos:
            continue
        if nombre.lower().startswith(('total', 'fin de informe', 'descripci')):
            continue
        if sin_acentos(nombre) in alias or codigo.lower() == 'cuenta':
            continue
        # Códigos reales del plan oficial:
        #   cuentas      → 7 dígitos (5120100)
        #   centros/usos → 4 o 5 dígitos (0642, 3401)
        #   ubicaciones  → 4 o 5 dígitos, y además los que llevan prefijo S
        #                  (S, S000, S151…S310) que son las ubicaciones de
        #                  sumaria. Ese prefijo es parte del código: si se
        #                  descarta por "no ser numérico" se pierden 11
        #                  ubicaciones del plan oficial.
        if clave == 'cuentas':
            patron = r'[0-9]{7}'
        elif clave == 'ubicaciones':
            patron = r'[0-9]{4,5}|S[0-9]{0,3}'
        else:
            patron = r'[0-9]{4,5}'
        if not re.fullmatch(patron, codigo):
            continue
        activo = 'SI'
        if col_activo is not None and len(fila) > col_activo:
            crudo = sin_acentos(limpiar(fila[col_activo]))
            activo = 'NO' if crudo.startswith(('no', 'false', '0')) else 'SI'
        vistos.add(codigo)
        registros.append((codigo, nombre, activo))

    # 3) fecha del reporte (fila "Fecha Informe:" si existe)
    actualizado = ''
    for fila in filas[:6]:
        for celda in fila:
            texto = limpiar(celda)
            if re.match(r'^\d{2}-[A-Za-z]{3}-\d{4}', texto):
                actualizado = texto
                break
        if actualizado:
            break

    return ruta.name, actualizado, registros


def a_js(clave: str, registros) -> str:
    lineas = []
    for codigo, nombre, activo in registros:
        item = {'codigo': codigo, 'nombre': nombre}
        if activo == 'NO':
            item['activo'] = False
        lineas.append('        ' + json.dumps(item, ensure_ascii=False) + ',')
    return '\n'.join(lineas)


def main() -> int:
    salida = {}
    resumen = []
    for clave in ('cuentas', 'centros', 'usos', 'ubicaciones'):
        archivo, actualizado, registros = leer_plan(clave)
        salida[clave] = registros
        activos = len([r for r in registros if r[2] != 'NO'])
        resumen.append((clave, archivo, len(registros), activos, actualizado))
        if archivo is None:
            print(f'  AVISO: falta el plan de {clave}: queda vacío.')

    hoy = dt.date.today().isoformat()
    partes = [
        '/**',
        ' * ENERSA · PLANES OFICIALES (generado por scripts/generar_catalogos.py)',
        ' * =====================================================================',
        ' * Fuente: los cuatro planes subidos al repositorio.',
        ' *   Plan_de_Cuentas.xlsx                → CATALOGO_CUENTAS',
        ' *   Plan de Centros de Costos.xlsx      → CATALOGO_CENTROS',
        ' *   Plan_de_Usos.xls                    → CATALOGO_USOS',
        ' *   Plan de Ubicaciones Geograficas.xls → CATALOGO_UBICACIONES',
        ' *',
        ' * NO EDITAR A MANO: volver a correr  python scripts/generar_catalogos.py',
        ' */',
        '(function (global) {',
        "    'use strict';",
        '',
        '    const CATALOGO_CUENTAS = [',
        a_js('cuentas', salida['cuentas']),
        '    ];',
        '',
        '    const CATALOGO_CENTROS = [',
        a_js('centros', salida['centros']),
        '    ];',
        '',
        '    const CATALOGO_USOS = [',
        a_js('usos', salida['usos']),
        '    ];',
        '',
        '    const CATALOGO_UBICACIONES = [',
        a_js('ubicaciones', salida['ubicaciones']),
        '    ];',
        '',
        "    const META = {'generado': '" + hoy + "', 'detalle': [",
    ]
    for clave, archivo, total, activos, actualizado in resumen:
        partes.append(
            "        {'clave': '%s', 'archivo': %s, 'registros': %d, 'activos': %d, 'reporte': %s},"
            % (clave, json.dumps(archivo, ensure_ascii=False), total, activos,
               json.dumps(actualizado, ensure_ascii=False)))
    partes += [
        '    ]};',
        '',
        '    global.CATALOGO_CUENTAS = CATALOGO_CUENTAS;',
        '    global.CATALOGO_CENTROS = CATALOGO_CENTROS;',
        '    global.CATALOGO_USOS = CATALOGO_USOS;',
        '    global.CATALOGO_UBICACIONES = CATALOGO_UBICACIONES;',
        '    global.CATALOGOS_META = META;',
        '',
        '    if (typeof module !== \'undefined\' && module.exports) {',
        '        module.exports = META;',
        '    }',
        "})(typeof window !== 'undefined' ? window : globalThis);",
        '',
    ]
    destino = RAIZ / 'src' / 'catalogos.js'
    destino.write_text('\n'.join(partes), encoding='utf-8')

    print('src/catalogos.js generado')
    for clave, archivo, total, activos, actualizado in resumen:
        print(f'  {clave:<12} {total:>4} registros ({activos} activos) · {archivo or "FALTA"}'
              + (f' · reporte {actualizado}' if actualizado else ''))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
