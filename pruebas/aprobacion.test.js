// Aprobación del pedido: el SOLICITANTE recibe el mail con el detalle.
// Reproduce el caso real: Fernando Maier (12684) carga un pedido y Eckert
// (11123) lo aprueba. Antes, el aviso salía sólo al almacenista.
//   node pruebas/aprobacion.test.js
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const RAIZ = path.resolve(__dirname, '..');
const CODIGO = fs.readFileSync(path.join(RAIZ, 'apps-script', 'Code.gs'), 'utf8');
const APP = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

/** Arma un Apps Script en memoria con las APIs de Google simuladas. */
const PROPS_MAIL_MOCK = {
  MAILS_POR_LEGAJO_JSON: JSON.stringify({
    '10246': 'LVERA@EJEMPLO.LOCAL',
    '10486': 'GGRIMALDI@EJEMPLO.LOCAL',
    '11123': 'EECKERT@EJEMPLO.LOCAL',
    '12684': 'FMAIER@EJEMPLO.LOCAL',
    '13870': 'RGIMENEZ@EJEMPLO.LOCAL',
    '13871': 'JESTEBEN@EJEMPLO.LOCAL',
    '16088': 'LMATEO@EJEMPLO.LOCAL'
  }),
  CASILLAS_ALMACEN: 'EECKERT@EJEMPLO.LOCAL',
  CASILLAS_ADMIN: 'LVERA@EJEMPLO.LOCAL,FMAIER@EJEMPLO.LOCAL,LMATEO@EJEMPLO.LOCAL'
};
function taller() {
  const props = Object.assign({}, PROPS_MAIL_MOCK);
  const enviados = [];
  const ctx = {
    Logger: { log: () => {} },
    MailApp: {
      sendEmail: (to, asunto, cuerpo) => enviados.push({ to: String(to), asunto: String(asunto), cuerpo: String(cuerpo) }),
      getRemainingDailyQuota: () => 80
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: k => (k in props ? props[k] : null),
        setProperty: (k, v) => { props[k] = v; }
      })
    },
    SpreadsheetApp: { openById: () => { throw new Error('sin planilla de respaldo'); } },
    UrlFetchApp: { fetch: () => ({ getResponseCode: () => 204, getContentText: () => '' }) },
    Utilities: { formatDate: () => '' },
    ContentService: { createTextOutput: () => ({ setMimeType: () => ({ getContent: () => '{}' }) }), MimeType: { JSON: 'JSON' } }
  };
  vm.createContext(ctx);
  vm.runInContext(CODIGO, ctx);
  return { props, enviados, llamar: nombre => vm.runInContext(nombre, ctx) };
}

const CAMPOS = ['legajo_pedido', 'solicitante_legajo', 'usuario_pedido', 'obra', 'imputacion'];
function limpiar(d) { CAMPOS.forEach(c => { delete d[c]; }); return d; }

// ---------------------------------------------------------------------------
console.log('\n\u2022 Alta del pedido: queda anotado quién lo pidió');
{
  const t = taller();
  t.llamar('registrarIndicePedido_')('P-20261201-053909-2508', '12684', 'MAIER, FERNANDO');
  ok(t.props['pedido_P-20261201-053909-2508'] === '12684|MAIER, FERNANDO',
     'el índice guarda legajo + nombre');
  ok(t.llamar('buscarSolicitante_')('P-20261201-053909-2508') === '12684',
     'se puede recuperar el legajo por número de pedido');
  ok(t.llamar('buscarSolicitante_')('P-20261201-000000-0000') === '',
     'un pedido desconocido devuelve vacío, no rompe');
}

// ---------------------------------------------------------------------------
console.log('\n\u2022 Aprobación: el solicitante recibe el detalle');
{
  const t = taller();
  t.llamar('registrarIndicePedido_')('P-20261201-053909-2508', '12684', 'MAIER, FERNANDO');

  // Eckert aprueba. El navegador NO manda legajo_pedido (era el bug).
  const datos = limpiar({
    accion: 'pedido_entregar',
    nro_pedido: 'P-20261201-053909-2508',
    legajo: '11123',
    encargado: 'ECKERT, ENZO EMANUEL',
    observaciones: 'Se entrega completo segun pedido',
    fecha: '2026-12-01 10:20',
    items: [
      { matricula: 'MAT-00123', descripcion: 'POSTE DE HORMIGON 8 m', cantidad: 2, pedido: 2, um: 'UN' },
      { matricula: 'MAT-00456', descripcion: 'CABLE PREENSAMBLADO 3x35', cantidad: 100, pedido: 150, um: 'M', causa: 'Falta stock' }
    ]
  });
  const completos = t.llamar('completarDatosEntrega_')(datos);
  ok(completos.legajo_pedido === '12684', 'resuelve el legajo del solicitante desde el índice');

  const r = t.llamar('enviarMailEntrega_')(completos);
  ok(r.enviado === true, 'el mail sale');
  ok(r.para.indexOf('FMAIER@EJEMPLO.LOCAL') >= 0, 'FMAIER@EJEMPLO.LOCAL está entre los destinatarios');
  ok(r.para.indexOf('EECKERT@EJEMPLO.LOCAL') >= 0, 'y el almacenista también, como respaldo');
  ok(r.para.length === 2, 'sin administradores ni terceros (' + r.para.length + ' casillas)');

  const mail = t.enviados[0];
  ok(/MAIER, FERNANDO · Leg\. 12684/.test(mail.cuerpo), 'el cuerpo dice quién lo pidió (no "undefined")');
  ok(/P-20261201-053909-2508/.test(mail.asunto), 'el asunto trae el número de pedido');
  ok(/ENTREGA/.test(mail.asunto), 'y el asunto dice que es una ENTREGA');
  ok(/MAT-00123/.test(mail.cuerpo) && /MAT-00456/.test(mail.cuerpo),
     'el detalle lleva TODOS los materiales');
  ok(/POSTE DE HORMIGON/.test(mail.cuerpo), 'con la descripción de cada uno');
  ok(/Falta stock/.test(mail.cuerpo), 'y la causa de lo no entregado');
  ok(/PENDIENTE/.test(mail.cuerpo.replace(/\s+/g, ' ')) || /Pendiente/.test(mail.cuerpo),
     'muestra lo pendiente');
}

// ---------------------------------------------------------------------------
console.log('\n\u2022 Si el navegador ya manda el legajo, no se duplica');
{
  const t = taller();
  t.llamar('registrarIndicePedido_')('P-1', '12684', 'MAIER, FERNANDO');
  const d = t.llamar('completarDatosEntrega_')({
    nro_pedido: 'P-1', legajo: '11123', legajo_pedido: '12684',
    items: [{ matricula: 'M', descripcion: 'D', cantidad: 1, um: 'UN' }]
  });
  const r = t.llamar('enviarMailEntrega_')(d);
  ok(r.para.length === new Set(r.para).size, 'las casillas no se repiten');
  ok(r.para[0] === 'FMAIER@EJEMPLO.LOCAL', 'el solicitante va primero');
}

// ---------------------------------------------------------------------------
console.log('\n\u2022 Solicitante sin casilla configurada');
{
  const t = taller();
  t.llamar('registrarIndicePedido_')('P-2', '12065', '');
  const d = t.llamar('completarDatosEntrega_')({
    nro_pedido: 'P-2', legajo: '11123',
    items: [{ matricula: 'M', descripcion: 'D', cantidad: 1, um: 'UN' }]
  });
  ok(d.legajo_pedido === '12065', 'igual resuelve el legajo');
  ok(t.llamar('mailDeLegajo_')('12065') === '', 'pero no tiene casilla');
  const r = t.llamar('enviarMailEntrega_')(d);
  ok(r.para.length === 1 && r.para[0] === 'EECKERT@EJEMPLO.LOCAL',
     'el almacenista igual se entera de la entrega');
}

// ---------------------------------------------------------------------------
console.log('\n\u2022 La app no deja aprobar sin saber a quién avisar');
ok(/SIN SOLICITANTE NO SE APRUEBA/.test(APP), 'hay un control explícito antes de aprobar');
ok(/if \(!legajoSolicitante\) \{[\s\S]{0,400}no se puede aprobar sin poder avisarle/.test(APP),
   'y corta con un mensaje claro');
ok(/solicitante_legajo: legajoSolicitante/.test(APP), 'manda las dos claves (compatibilidad)');
ok(/usuario_pedido:/.test(APP), 'y el nombre del solicitante');
ok(/resp\.mail && resp\.mail\.para/.test(APP), 'el toast muestra a quién le llegó');

// ---------------------------------------------------------------------------
console.log('\n\u2022 El diagnóstico ?mailtest lo deja verificar');
ok(/destinatarios_entrega/.test(CODIGO), 'muestra los destinatarios de una entrega');
ok(/el_solicitante_recibe_entrega/.test(CODIGO), 'y si el solicitante quedaría avisado');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de aprobación: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
