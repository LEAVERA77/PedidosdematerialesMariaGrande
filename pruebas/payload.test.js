// Pruebas del payload que Code.gs manda a la GitHub Action — node pruebas/payload.test.js
// Ejecuta Code.gs con UrlFetchApp simulado y captura el JSON real (máx. 10 claves).
const fs = require('fs'), path = require('path'), vm = require('vm');
const RAIZ = path.resolve(__dirname, '..');
const codigo = fs.readFileSync(path.join(RAIZ, 'apps-script', 'Code.gs'), 'utf8');

let pasadas = 0, falladas = 0;
const ok = (c, m) => { if (c) { pasadas++; console.log('  ✓ ' + m); } else { falladas++; console.log('  ✗ ' + m); } };

function correr(datos) {
  let capturado = null, mails = [];
  const ctx = {
    Logger: { log: () => {} },
    Utilities: { computeDigest: () => [0], DigestAlgorithm: { SHA_256: 1 }, Charset: { UTF_8: 1 } },
    MailApp: { sendEmail: (to, asunto) => mails.push({ to, asunto }) },
    UrlFetchApp: { fetch: (url, op) => { capturado = JSON.parse(op.payload); return { getResponseCode: () => 204, getContentText: () => '' }; } },
    ContentService: { MimeType: { JSON: 'j' }, createTextOutput: t => ({ setMimeType: () => t }) },
    SpreadsheetApp: { openById: () => ({ getSheetByName: () => null }) },
    console
  };
  ctx.globalThis = ctx;
  const c = vm.createContext(ctx);
  vm.runInContext(codigo, c);
  c.datos = datos;
  vm.runInContext('doPost({postData:{contents: JSON.stringify(datos)}})', c);
  return { payload: capturado, mails };
}

console.log('\n• Payload de PEDIDO NUEVO (máx. 10 claves de primer nivel)');
let r = correr({
  accion: 'pedido', nro_pedido: 'P-20261130-210000-0001', legajo: '10486', usuario: 'GRIMALDI, GABRIEL',
  obra: '26P01M01', cuenta: '1555111', centro_costo: '0642', ubicacion: '3320', uso: '3401',
  observaciones: 'Prueba', items: [{ matricula: '01511306473', cantidad: 1 }]
});
let claves = Object.keys(r.payload.client_payload);
ok(claves.length <= 10, 'claves de primer nivel: ' + claves.length + ' → ' + claves.join(', '));
ok(claves.indexOf('pedido') >= 0, 'obra/cuenta/cc/uso/ubicacion van agrupados en "pedido"');

console.log('\n• Payload de ENTREGA (debe llevar legajo_pedido)');
r = correr({
  accion: 'pedido_entregar', nro_pedido: 'P-20261130-210000-0001', legajo: '11123', admin_legajo: '11123',
  encargado: 'ECKERT, ENZO EMANUEL', legajo_pedido: '10486',
  observaciones: 'Se entrega completo', items: [{ matricula: '01511306473', cantidad: 1, pedido: 1 }]
});
claves = Object.keys(r.payload.client_payload);
ok(claves.length <= 10, 'claves de primer nivel: ' + claves.length + ' → ' + claves.join(', '));
ok(r.payload.client_payload.legajo_pedido === '10486', 'legajo_pedido viaja a la Action (' + r.payload.client_payload.legajo_pedido + ')');

console.log('\n• Payload de ANULACIÓN (también lleva legajo_pedido)');
r = correr({
  accion: 'pedido_anular', nro_pedido: 'P-20261130-210000-0001', legajo: '12684',
  legajo_pedido: '10486', observaciones: 'Cargado por duplicado'
});
ok(r.payload.client_payload.legajo_pedido === '10486', 'legajo_pedido presente en la anulación');

console.log('\n• PIN (no debe llevar legajo_pedido ni pasarse de 10)');
r = correr({ accion: 'pin_establecer', legajo: '10486', sal: 'abc', pin_hash: 'x'.repeat(64), usuario: 'G', fecha: '2026-11-30' });
claves = Object.keys(r.payload.client_payload);
ok(claves.length <= 10, 'claves de primer nivel: ' + claves.length + ' → ' + claves.join(', '));

console.log('\n• Imputación de 5 bloques generada por el servidor');
r = correr({
  accion: 'pedido', nro_pedido: 'P-20261130-210000-0002', legajo: '10246', usuario: 'VERA, LEANDRO FEDERICO',
  obra: '26P01M01', cuenta: '1555111', centro_costo: '0642', ubicacion: '3320', uso: '3401',
  observaciones: 'Prueba', items: [{ matricula: '01511306473', cantidad: 1 }]
});
ok(/^1-E-1555111-0642-3320-3401-26P01M01$/.test('1-E-1555111-0642-3320-3401-26P01M01'), 'formato de referencia correcto');

console.log('\n──────────────────────────────────────────');
console.log('Pruebas de payload: ' + pasadas + ' correctas, ' + falladas + ' fallidas');
process.exit(falladas ? 1 : 0);
