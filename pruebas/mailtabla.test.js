// Prueba que el mail lleve la tabla de materiales tipo planilla.
// Ejecuta el Code.gs real con MailApp simulado.
//   node pruebas/mailtabla.test.js
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const RAIZ = path.resolve(__dirname, '..');
const CODIGO = fs.readFileSync(path.join(RAIZ, 'apps-script', 'Code.gs'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (cond, msj) => { if (cond) { pasan++; console.log('  \u2713 ' + msj); } else { fallan++; console.log('  \u2717 ' + msj); } };

function ejecutar(guion, datos) {
  const capturado = {};
  const ctx = {
    Logger: { log: () => {} },
    Utilities: { computeDigest: () => [0], DigestAlgorithm: { SHA_256: 1 }, Charset: { UTF_8: 1 } },
    MailApp: {
      sendEmail: (para, asunto, cuerpo, opciones) => {
        capturado.para = para; capturado.asunto = asunto;
        capturado.cuerpo = cuerpo; capturado.opciones = opciones || {};
      },
      getRemainingDailyQuota: () => 1500
    },
    UrlFetchApp: { fetch: () => ({ getResponseCode: () => 204, getContentText: () => '' }) },
    ContentService: { MimeType: { JSON: 'json' }, createTextOutput: (t) => ({ setMimeType: () => t }) },
    SpreadsheetApp: { openById: () => ({ getSheetByName: () => null, insertSheet: () => null }) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'test@enersa.com.ar' }) },
    console
  };
  ctx.globalThis = ctx;
  const c = vm.createContext(ctx);
  vm.runInContext(CODIGO, c);
  vm.runInContext('var __datos = ' + JSON.stringify(datos) + ';', c);
  vm.runInContext(guion, c);
  return capturado;
}

const PEDIDO = {
  nro_pedido: 'P-20261130-210000-0001', legajo: '10246', usuario: 'VERA, LEANDRO FEDERICO',
  fecha: '30/11/2026 21:00', obra: '26P01M01', cuenta: '1555111', centro_costo: '0642',
  ubicacion: '3320', uso: '3401', observaciones: 'Reposición de stock',
  items: [
    { matricula: '03290501023', descripcion: 'Abrazadera Ø 160 mm. para poste', um: 'Pieza', cantidad: 2 },
    { matricula: '01511306473', descripcion: 'Aceite para transformador', um: 'Litro', cantidad: 1.5 },
    { matricula: '01700101084', descripcion: 'Medidor monofásico <simple> & directo', um: 'Pieza', cantidad: 10 }
  ]
};

console.log('\n\u2022 Mail de pedido nuevo: tabla incrustada');
let r = ejecutar('enviarMailPedido_(__datos)', PEDIDO);
const html = r.opciones.htmlBody || '';

ok(!!html, 'el mail lleva htmlBody (antes era solo texto)');
ok(/<table/.test(html), 'la tabla está incrustada');
ok(/<th[^>]*>Matrícula<\/th>/.test(html), 'tiene columna "Matrícula"');
ok(/<th[^>]*>Descripción<\/th>/.test(html), 'tiene columna "Descripción"');
ok(/<th[^>]*>Cantidad<\/th>/.test(html), 'tiene columna "Cantidad"');

console.log('\n\u2022 La matrícula va en su propia celda (se puede copiar la columna)');
PEDIDO.items.forEach((it) => {
  const patron = new RegExp('<td[^>]*>' + it.matricula + '<\\/td>');
  ok(patron.test(html), 'matrícula ' + it.matricula + ' en un <td> propio');
});
ok((html.match(/<tr>/g) || []).length >= 3, 'una fila de tabla por material (' +
   (html.match(/<tr>/g) || []).length + ' filas en total)');

console.log('\n\u2022 Escapado de caracteres peligrosos');
ok(html.indexOf('<simple>') === -1, 'los < > del texto se escapan');
ok(html.indexOf('&lt;simple&gt;') >= 0, 'se ve el texto escapado correctamente');

console.log('\n\u2022 Texto plano de respaldo con columnas separadas por tabulación');
ok(/\t/.test(r.cuerpo), 'el texto plano usa tabulaciones (pegable a Excel)');
ok(r.cuerpo.indexOf('03290501023\t') >= 0, 'la matrícula va seguida de tabulación');
ok(r.cuerpo.indexOf('MATRÍCULA') >= 0, 'el encabezado de la tabla está en el texto plano');

console.log('\n\u2022 Datos del pedido en el mail');
[['VERA, LEANDRO FEDERICO', 'solicitante'], ['1-E-1555111-0642-3320-3401-26P01M01', 'imputación'],
 ['Reposición de stock', 'observaciones'], ['26P01M01', 'obra']].forEach((par) => {
  ok(html.indexOf(par[0]) >= 0, 'aparece ' + par[1]);
});

console.log('\n\u2022 Un solo destinatario: el almacenista');
ok(r.para.split(',').length === 1, 'el mail del pedido va a una casilla (' + r.para.split(',').length + ')');
ok(r.para.indexOf('EECKERT@ENERSA.COM.AR') >= 0, 'va al encargado de suministro (Leg. 11123)');
ok(r.para.indexOf('LVERA@ENERSA.COM.AR') < 0, 'NO se copia al solicitante');
ok(r.para.indexOf('GGRIMALDI@ENERSA.COM.AR') < 0, 'NO se copia al resto de la lista');

console.log('\n\u2022 Mail de entrega: tabla con pedido / entregado / pendiente');
r = ejecutar('enviarMailEntrega_(__datos)', {
  nro_pedido: 'P-20261130-210000-0001', legajo: '11123', usuario: 'ECKERT',
  usuario_pedido: 'VERA, LEANDRO FEDERICO', obra: '26P01M01', imputacion: '1-E-1555111-0642-3320-3401-26P01M01',
  fecha: '30/11/2026 22:00', encargado: 'ECKERT, EDGARDO', observaciones: '',
  items: [{ matricula: '03290501023', descripcion: 'Abrazadera', um: 'Pieza', cantidad: 1, pedido: 2, causa: 'Sin stock' }]
});
const h2 = r.opciones.htmlBody || '';
ok(!!h2, 'el mail de entrega también lleva HTML');
ok(/<th[^>]*>Entregado<\/th>/.test(h2), 'tiene columna "Entregado"');
ok(/<th[^>]*>Pendiente<\/th>/.test(h2), 'tiene columna "Pendiente"');
ok(/<td[^>]*>03290501023<\/td>/.test(h2), 'la matrícula va en celda propia');
ok(h2.indexOf('Sin stock') >= 0, 'muestra la causa del faltante');

console.log('\n\u2022 Mail de anulación');
r = ejecutar('enviarMailAnulacion_(__datos)', {
  nro_pedido: 'P-20261130-210000-0001', legajo: '11123', fecha: '30/11/2026 22:30',
  observaciones: 'Pedido duplicado',
  items: [{ matricula: '03290501023', descripcion: 'Abrazadera', um: 'Pieza', cantidad: 2 }]
});
ok(!!(r.opciones.htmlBody || ''), 'el mail de anulación lleva HTML');
ok((r.opciones.htmlBody || '').indexOf('03290501023') >= 0, 'lista los materiales anulados');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de tabla en el mail: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
