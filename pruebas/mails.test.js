// Pruebas de los destinatarios de los mails — node pruebas/mails.test.js
// Corre el Code.gs real con las APIs de Google simuladas y comprueba a quién le envía.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const RAIZ = path.resolve(__dirname, '..');
const codigo = fs.readFileSync(path.join(RAIZ, 'apps-script', 'Code.gs'), 'utf8');
const enviados = [];

function contexto() {
  const ctx = {
    Logger: { log: () => {} },
    Utilities: {
      computeDigest: () => [0, 1, 2],
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' }
    },
    MailApp: {
      sendEmail: (to, asunto, cuerpo, opciones) => {
        enviados.push({ to: String(to), asunto: String(asunto), largo: String(cuerpo).length });
      }
    },
    UrlFetchApp: { fetch: () => ({ getResponseCode: () => 204, getContentText: () => '' }) },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: (t) => ({ setMimeType: () => t })
    },
    SpreadsheetApp: { openById: () => ({ getSheetByName: () => null }) },
    console
  };
  ctx.globalThis = ctx;
  return vm.createContext(ctx);
}

function correr(accion) {
  const ctx = contexto();
  vm.runInContext(codigo, ctx);
  vm.runInContext(`enviarMail${accion}_(datosPrueba)`, Object.assign(ctx, { datosPrueba: null }));
}

let pasadas = 0, falladas = 0;
const ok = (c, m) => { if (c) { pasadas++; console.log('  ✓ ' + m); } else { falladas++; console.log('  ✗ ' + m); } };

// ---------- PEDIDO NUEVO de Leandro Vera (10246) ----------
let ctx = contexto();
vm.runInContext(codigo, ctx);
ctx.datos = {
  nro_pedido: 'P-20261130-200000-0001', legajo: '10246', usuario: 'VERA, LEANDRO FEDERICO',
  fecha: '2026-11-30 20:00', obra: '26P01M01', cuenta: '1555111', centro_costo: '0642',
  ubicacion: '3320', uso: '3401', imputacion: '1-E-1555111-0642-3320-3401-26P01M01',
  observaciones: 'Prueba', items: [{ matricula: '01511306473', descripcion: 'Aceite', um: 'Litro', cantidad: 1 }]
};
vm.runInContext('enviarMailPedido_(datos)', ctx);
console.log('\n• Pedido nuevo de VERA (10246)');
let mail = enviados.pop();
ok(!!mail, 'envía el mail del pedido');
ok(mail && mail.to.includes('LVERA@ENERSA.COM.AR'), 'incluye al solicitante LVERA@ENERSA.COM.AR (¡el bug reportado!)');
ok(mail && mail.to.includes('FMAIER@ENERSA.COM.AR'), 'incluye al admin FMAIER');
ok(mail && mail.to.includes('LMATEO@ENERSA.COM.AR'), 'incluye al admin LMATEO');
ok(mail && mail.to.includes('EECKERT@ENERSA.COM.AR'), 'incluye al encargado EECKERT');
ok(mail && mail.to.includes('GGRIMALDI@ENERSA.COM.AR'), 'incluye a GGRIMALDI');
ok(mail && mail.to.includes('RGIMENEZ@ENERSA.COM.AR'), 'incluye a RGIMENEZ');
ok(mail && mail.to.includes('JESTEBEN@ENERSA.COM.AR'), 'incluye a JESTEBEN (ESTEBENET)');
ok(mail && new Set(mail.to.split(',')).size === mail.to.split(',').length, 'sin casillas repetidas');

// ---------- PEDIDO NUEVO de Giménez (13870) ----------
ctx = contexto();
vm.runInContext(codigo, ctx);
ctx.datos = Object.assign({}, JSON.parse(JSON.stringify({
  nro_pedido: 'P-20261130-200000-0002', legajo: '13870', usuario: 'GIMENEZ, ROSENDO EMANUEL',
  obra: '26P01M01', cuenta: '1555111', centro_costo: '0642', ubicacion: '3320', uso: '3401',
  observaciones: 'Prueba', items: [{ matricula: '01511306473', cantidad: 1 }]
})));
vm.runInContext('enviarMailPedido_(datos)', ctx);
console.log('\n• Pedido nuevo de GIMENEZ (13870)');
mail = enviados.pop();
ok(mail && mail.to.includes('RGIMENEZ@ENERSA.COM.AR'), 'el solicitante GIMENEZ recibe su propio mail');
ok(mail && mail.to.includes('LVERA@ENERSA.COM.AR'), 'los administradores también reciben');

// ---------- Pedido de GRIMALDI (10486) y de ESTEBENET (13871) ----------
['10486|GRIMALDI, GABRIEL|GGRIMALDI', '13871|ESTEBENET, JONATHAN|JESTEBEN'].forEach(function (caso) {
  const [legajo, nombre, casilla] = caso.split('|');
  const c = contexto();
  vm.runInContext(codigo, c);
  c.datos = {
    nro_pedido: 'P-20261130-200000-0' + legajo, legajo: legajo, usuario: nombre,
    obra: '26P01M01', cuenta: '1555111', centro_costo: '0642', ubicacion: '3320', uso: '3401',
    observaciones: 'Prueba', items: [{ matricula: '01511306473', cantidad: 1 }]
  };
  vm.runInContext('enviarMailPedido_(datos)', c);
  console.log('\n• Pedido nuevo de ' + nombre + ' (' + legajo + ')');
  const m = enviados.pop();
  ok(m && m.to.includes(casilla + '@ENERSA.COM.AR'), 'su casilla ' + casilla + ' está entre los destinatarios');
  ok(m && !/undefined/.test(m.to), 'sin casillas vacías');
});

// ---------- ENTREGA parcial (avisa al solicitante del pedido) ----------
ctx = contexto();
vm.runInContext(codigo, ctx);
ctx.datos = {
  nro_pedido: 'P-20261130-200000-0001', legajo: '11123', legajo_pedido: '10246',
  usuario: 'ECKERT, ENZO EMANUEL', encargado: 'ECKERT, ENZO EMANUEL · Leg. 11123',
  obra: '26P01M01', imputacion: '1-E-1555111-0642-3320-3401-26P01M01',
  observaciones: 'Se entrega lo disponible', fecha: '2026-11-30 21:00',
  items: [{ matricula: '01511306473', cantidad: 1, pedido: 2, causa: 'Falta stock' }]
};
vm.runInContext('enviarMailEntrega_(datos)', ctx);
console.log('\n• Entrega (remito)');
mail = enviados.pop();
ok(mail && /ENTREGA PEDIDO/.test(mail.asunto), 'asunto del mail de entrega');
ok(mail && mail.to.includes('LVERA@ENERSA.COM.AR'), 'avisa al solicitante del pedido (10246)');
ok(mail && mail.to.includes('EECKERT@ENERSA.COM.AR'), 'avisa al encargado que despachó');

// ---------- legajos sin mail configurado ----------
ctx = contexto();
vm.runInContext(codigo, ctx);
ctx.datos = {
  nro_pedido: 'P-20261130-200000-0003', legajo: '11188', usuario: 'CIARROCA, ENZO SIMON',
  obra: '26P01M01', cuenta: '1555111', centro_costo: '0642', ubicacion: '3320', uso: '3401',
  observaciones: 'Prueba', items: [{ matricula: '01511306473', cantidad: 1 }]
};
vm.runInContext('enviarMailPedido_(datos)', ctx);
console.log('\n• Pedido de un legajo sin mail cargado (11188)');
mail = enviados.pop();
ok(mail && mail.to.split(',').length === 7, 'igual salen los 7 destinatarios fijos (' + (mail && mail.to.split(',').length) + ')');
ok(mail && !mail.to.includes('undefined'), 'no se cuela ningún "undefined"');

console.log('\n──────────────────────────────────────────');
console.log('Pruebas de mails: ' + pasadas + ' correctas, ' + falladas + ' fallidas');
process.exit(falladas ? 1 : 0);
