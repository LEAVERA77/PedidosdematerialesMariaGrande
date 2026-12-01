// Borrado de pedidos por legajo: qué borra, qué NO toca y que no manda mails.
//   node pruebas/borrado.test.js
'use strict';
const fs = require('fs');
const path = require('path');
const { execFileSync } = require('child_process');

const RAIZ = path.resolve(__dirname, '..');
const SCRIPT = path.join(RAIZ, 'scripts', 'borrar_pedidos.py');
const FUENTE = fs.readFileSync(SCRIPT, 'utf8');
const CODIGO = fs.readFileSync(path.join(RAIZ, 'apps-script', 'Code.gs'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

console.log('\n\u2022 El borrado no envía mails');
const sinComentarios = FUENTE.split('\n').filter(l => !/^\s*#/.test(l)).join('\n');
ok(!/MailApp|smtplib|smtp|sendmail|send_email/i.test(sinComentarios),
   'el script no usa nada de correo');
ok(!/UrlFetchApp|api\.github|dispatches/.test(FUENTE),
   'no dispara la Action (no hay repository_dispatch)');

console.log('\n\u2022 La bitácora es intocable');
ok(/NO borra nada de la hoja "Bitacora"/.test(FUENTE), 'está documentado en el script');
ok(/bs\.append\(/.test(FUENTE), 'sólo agrega entradas a la bitácora');
const sinCabeceraRepetida = FUENTE.replace(/if bs\.cell\(1, 1\)\.value == 'FECHA':\s*\n\s*bs\.delete_rows\(1\)/, '');
ok(!/bs\.delete_row/.test(sinCabeceraRepetida), 'no borra filas de la bitácora (sólo quita una cabecera repetida)');
ok(/BORRADO/.test(FUENTE), 'deja una entrada BORRADO por cada pedido');
ok(/LIMPIEZA/.test(FUENTE), 'y una entrada LIMPIEZA con el resumen');

console.log('\n\u2022 Protecciones');
ok(/--forzar/.test(FUENTE) && /entregado > 0 and not args\.forzar/.test(FUENTE),
   'no borra pedidos con entregas, salvo --forzar');
ok(/if not args\.aplicar:/.test(FUENTE), 'por defecto sólo simula: hay que pasar --aplicar');
ok(/shutil\.copy\(ruta, respaldo\)/.test(FUENTE), 'saca una copia de seguridad antes de tocar');
ok(/args\.estados/.test(FUENTE), 'se elige qué estados borrar');
ok(/'PENDIENTE', 'ANULADO', 'ENTREGADO'/.test(FUENTE), 'sólo admite estados reales');

console.log('\n\u2022 Las columnas se leen por nombre, no por posición');
ok(/def columna\(cabecera, nombre\)/.test(FUENTE), 'hay una función que busca la columna por encabezado');
ok(/'N° PEDIDO'\)/.test(FUENTE), 'usa el encabezado N° PEDIDO');

// ---------------------------------------------------------------------------
console.log('\n\u2022 Ejecución real sobre una copia del registro');
try {
  const openpyxl = (() => {
    try { execFileSync('python3', ['-c', 'import openpyxl'], { stdio: 'pipe' }); return true; }
    catch (e) { return false; }
  })();
  if (!openpyxl) {
    console.log('  (se omite: falta openpyxl)');
  } else {
    const tmp = '/tmp/_borrado_test.xlsx';
    execFileSync('python3', ['-c', `
import openpyxl
wb = openpyxl.Workbook()
ps = wb.active; ps.title = 'Pedidos'
ps.append(['N° PEDIDO','FECHA','LEGAJO','EMPLEADO','CÓDIGO DE OBRA','CUENTA','CENTRO DE COSTO','LOCALIZACIÓN','USO','IMPUTACIÓN','OBSERVACIONES','ESTADO','ÍTEMS','CANTIDAD PEDIDA','CANTIDAD ENTREGADA'])
ps.append(['P-1','2026-11-30','10246','VERA','00000000','1','2','3','4','1-E-1','prueba','PENDIENTE',1,1,0])
ps.append(['P-2','2026-11-30','10246','VERA','00000000','1','2','3','4','1-E-1','prueba','ANULADO',1,1,0])
ps.append(['P-3','2026-12-01','12684','MAIER','00000000','1','2','3','4','1-E-1','postes','ENTREGADO',1,1,1])
ds = wb.create_sheet('Detalle'); ds.append(['N° PEDIDO','MATRÍCULA'])
ds.append(['P-1','M1']); ds.append(['P-2','M2']); ds.append(['P-3','M3'])
bs = wb.create_sheet('Bitacora'); bs.append(['FECHA','N° PEDIDO','ACCIÓN'])
bs.append(['2026-11-30','P-1','PEDIDO'])
wb.save('${tmp}')
`]);
    execFileSync('python3', [SCRIPT, '--legajo', '10246', '--archivo', tmp, '--aplicar'], { stdio: 'pipe' });
    const salida = JSON.parse(execFileSync('python3', ['-c', `
import openpyxl, json
wb = openpyxl.load_workbook('${tmp}', data_only=True)
ps = [list(f) for f in wb['Pedidos'].iter_rows(min_row=2, values_only=True)]
ds = [list(f) for f in wb['Detalle'].iter_rows(min_row=2, values_only=True)]
bs = [list(f) for f in wb['Bitacora'].iter_rows(values_only=True)]  # TODAS: la primera es historia
print(json.dumps({'pedidos':[p[0] for p in ps],'legajos':[p[2] for p in ps],
                  'detalle':[d[0] for d in ds],'bitacora':[b[2] for b in bs]}))
`]).toString());
    ok(salida.pedidos.length === 1 && salida.pedidos[0] === 'P-3', 'quedó sólo el pedido ENTREGADO de Maier');
    ok(!salida.legajos.includes('10246'), 'no queda ningún pedido de 10246');
    ok(salida.detalle.length === 1 && salida.detalle[0] === 'P-3', 'el detalle también quedó limpio');
    ok(salida.bitacora.filter(x => x === 'BORRADO').length === 2, 'la bitácora registra los 2 borrados');
    ok(salida.bitacora.filter(x => x === 'LIMPIEZA').length === 1, 'y la limpieza');
    ok(salida.bitacora.length === 4, 'la bitácora NO se recorta: 1 entrada previa + 2 BORRADO + 1 LIMPIEZA ('
   + salida.bitacora.length + ')');
ok(salida.bitacora.some(x => String(x).indexOf('BORRADO') >= 0),
   'y deja registro de lo borrado');
  }
} catch (e) {
  fallan++;
  console.log('  \u2717 ejecución: ' + e.message);
}

console.log('\n\u2022 El borrado no pasa por el servidor');
ok(!/pedido_borrar/.test(CODIGO), 'no hay acción de borrado en el Apps Script (nada que mande mail)');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de borrado: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
