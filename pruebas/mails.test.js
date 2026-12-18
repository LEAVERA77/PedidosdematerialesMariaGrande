// Pruebas de los destinatarios de los mails — node pruebas/mails.test.js
// Corre el Code.gs real con las APIs de Google simuladas y comprueba a quién le envía.
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const RAIZ = path.resolve(__dirname, '..');
const codigo = fs.readFileSync(path.join(RAIZ, 'apps-script', 'Code.gs'), 'utf8');
const enviados = [];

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
function contexto() {
  const store = Object.assign({}, PROPS_MAIL_MOCK);
  const ctx = {
    Logger: { log: () => {} },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => (k in store ? store[k] : null), setProperty: (k, v) => { store[k] = String(v); } }) },
    Utilities: {
      computeDigest: () => [0, 1, 2],
      DigestAlgorithm: { SHA_256: 'SHA_256' },
      Charset: { UTF_8: 'UTF_8' }
    },
    MailApp: {
      sendEmail: (to, asunto, cuerpo, opciones) => {
        enviados.push({ to: String(to), asunto: String(asunto), cuerpo: String(cuerpo), largo: String(cuerpo).length });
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
ok(mail && mail.to === 'EECKERT@EJEMPLO.LOCAL', 'va SOLO al almacenista: ' + (mail && mail.to));
ok(mail && !mail.to.includes('LVERA@EJEMPLO.LOCAL'), 'no se copia al solicitante en su propio pedido');
ok(mail && !mail.to.includes('FMAIER@EJEMPLO.LOCAL'), 'no se copia al admin FMAIER');
ok(mail && !mail.to.includes('LMATEO@EJEMPLO.LOCAL'), 'no se copia al admin LMATEO');
ok(mail && !mail.to.includes('GGRIMALDI@EJEMPLO.LOCAL'), 'no se copia a GGRIMALDI');
ok(mail && !mail.to.includes('RGIMENEZ@EJEMPLO.LOCAL'), 'no se copia a RGIMENEZ');
ok(mail && !mail.to.includes('JESTEBEN@EJEMPLO.LOCAL'), 'no se copia a ESTEBENET');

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
ok(mail && mail.to === 'EECKERT@EJEMPLO.LOCAL', 'el pedido de GIMENEZ también va solo al almacenista');
ok(mail && !mail.to.includes('RGIMENEZ@EJEMPLO.LOCAL'), 'GIMENEZ no recibe copia de su propio pedido');
ok(mail && !mail.to.includes('LVERA@EJEMPLO.LOCAL'), 'los administradores no reciben el pedido nuevo');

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
  ok(m && m.to === 'EECKERT@EJEMPLO.LOCAL', 'va solo al almacenista, no a ' + casilla);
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
ok(mail && mail.to.includes('LVERA@EJEMPLO.LOCAL'), 'avisa al solicitante del pedido (10246)');
ok(mail && mail.to.includes('EECKERT@EJEMPLO.LOCAL'), 'avisa al encargado que despachó');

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
ok(mail && mail.to.split(',').length === 1, 'el pedido va a una sola casilla (' + (mail && mail.to.split(',').length) + ')');
ok(mail && !mail.to.includes('undefined'), 'no se cuela ningún "undefined"');

// ---------- POLÍTICA DE DESTINATARIOS POR TIPO DE AVISO ----------
console.log('\n• Política: un mail del solicitante al almacenista');
ctx = contexto();
vm.runInContext(codigo, ctx);
const destinatariosDe = (tipo, legajos) =>
  vm.runInContext('destinatarios_(' + JSON.stringify(legajos) + ", '" + tipo + "')", ctx);

const pedidoNuevo = destinatariosDe('pedido', ['10246']);
ok(pedidoNuevo.length === 1, 'PEDIDO NUEVO → 1 destinatario (' + pedidoNuevo.length + ')');
ok(pedidoNuevo[0] === 'EECKERT@EJEMPLO.LOCAL', 'PEDIDO NUEVO → el almacenista (Leg. 11123)');

const entrega = destinatariosDe('entrega', ['10246']);
ok(entrega.indexOf('LVERA@EJEMPLO.LOCAL') >= 0, 'ENTREGA → avisa al solicitante del pedido');
ok(entrega.indexOf('EECKERT@EJEMPLO.LOCAL') >= 0, 'ENTREGA → avisa al almacenista');
ok(entrega.length === 2, 'ENTREGA → 2 destinatarios, sin administradores (' + entrega.length + ')');

const anulacion = destinatariosDe('anulacion', ['10246']);
ok(anulacion.indexOf('LVERA@EJEMPLO.LOCAL') >= 0, 'ANULACIÓN → al solicitante');
ok(anulacion.indexOf('EECKERT@EJEMPLO.LOCAL') >= 0, 'ANULACIÓN → al almacenista');
ok(anulacion.indexOf('FMAIER@EJEMPLO.LOCAL') >= 0 && anulacion.indexOf('LMATEO@EJEMPLO.LOCAL') >= 0,
   'ANULACIÓN → suma a los administradores (trazabilidad)');

console.log('\n• Sin repetidos ni vacíos');
['pedido', 'entrega', 'anulacion'].forEach(function (tipo) {
  const l = destinatariosDe(tipo, ['10246', '10246', '11188', '']);
  ok(l.length === new Set(l).size, tipo + ': sin casillas repetidas');
  ok(l.every(function (m) { return m.indexOf('@') > 0; }), tipo + ': todas son casillas válidas');
});

console.log('\n• El almacenista es el único que despacha');
ok(pedidoNuevo.indexOf('EECKERT@EJEMPLO.LOCAL') === 0, 'el almacenista está primero en la lista');

console.log('\n──────────────────────────────────────────');
console.log('\n• El SOLICITANTE recibe el aviso cuando se aprueba su pedido');
ok(/function completarDatosEntrega_/.test(codigo), 'existe completarDatosEntrega_()');
ok(/completarDatosEntrega_\(datos\)/.test(codigo), 'se llama antes de armar el mail de entrega');
ok(/destinatarios_\(legajosDelPedido_\(datos\), 'entrega'\)/.test(codigo),
   'la entrega avisa al solicitante + almacenista');
ok(/function buscarSolicitante_/.test(codigo), 'hay respaldo para resolver el solicitante');
ok(/getProperty\('pedido_' \+ nro\)/.test(codigo), 'lo busca en el índice de pedidos del script');
ok(/function registrarIndicePedido_/.test(codigo), 'y lo anota al crear el pedido');
ok(/registrarIndicePedido_\(datos.nro_pedido, datos.legajo, datos.usuario\)/.test(codigo),
   'el alta del pedido deja el rastro de quién lo pidió');
ok(/function nombreSolicitante_/.test(codigo), 'el mail muestra el nombre, no sólo el legajo');
ok(/NOMBRES_POR_LEGAJO/.test(codigo), 'hay tabla de nombres por legajo');
ok(/solicitante: \{/.test(codigo) && /avisado:/.test(codigo),
   'la respuesta dice si el solicitante fue avisado');

console.log('\n• Asunto incluye número de pedido, código de obra y observaciones');
{
  const c = contexto();
  vm.runInContext(codigo, c);
  vm.runInContext(`enviarMailPedido_(${JSON.stringify({
    nro_pedido: 'P-20261217-101010-1234', legajo: '10246', usuario: 'VERA, LEANDRO FEDERICO',
    obra: '26P03M12', cuenta: '1555111', centro_costo: '0642', ubicacion: '1551', uso: '3401',
    observaciones: 'Proyecto VALDEZ\n  primera etapa',
    items: [{ matricula: '01511306473', cantidad: 2 }]
  })})`, c);
  const mPed = enviados.pop();
  ok(mPed && mPed.asunto.includes('P-20261217-101010-1234') && mPed.asunto.includes('Obra 26P03M12') &&
     mPed.asunto.includes('Proyecto VALDEZ primera etapa') && !/[\r\n]/.test(mPed.asunto),
     'asunto de pedido nuevo trae nro, obra y observaciones en una línea: ' + (mPed && mPed.asunto));
  ok(mPed && mPed.asunto.indexOf('Obra 26P03M12') < mPed.asunto.indexOf('VERA, LEANDRO'),
     'obra aparece antes del nombre del usuario para no cortarse en el buzón');

  vm.runInContext(`enviarMailEntrega_(${JSON.stringify({
    nro_pedido: 'P-20261217-101010-1234', legajo: '11123', legajo_pedido: '10246',
    obra: '26P03M12', observaciones: 'Entrega parcial',
    observaciones_pedido: 'Proyecto VALDEZ primera etapa',
    items: [{ matricula: '01511306473', pedido: 2, cantidad: 1 }]
  })})`, c);
  const mEnt = enviados.pop();
  ok(mEnt && mEnt.asunto.includes('ENTREGA PEDIDO P-20261217-101010-1234') &&
     mEnt.asunto.includes('Obra 26P03M12') &&
     mEnt.asunto.includes('Proyecto VALDEZ primera etapa') &&
     mEnt.asunto.includes('Remito R-20261217-101010-1234'),
     'asunto de entrega trae nro, obra, observaciones del pedido y remito: ' + (mEnt && mEnt.asunto));

  vm.runInContext(`enviarMailAnulacion_(${JSON.stringify({
    nro_pedido: 'P-20261217-101010-1234', legajo: '10246',
    obra: '26P03M12', observaciones: 'Duplicado',
    observaciones_pedido: 'Proyecto VALDEZ primera etapa'
  })})`, c);
  const mAnu = enviados.pop();
  ok(mAnu && mAnu.asunto.includes('PEDIDO ANULADO P-20261217-101010-1234') &&
     mAnu.asunto.includes('Obra 26P03M12') &&
     mAnu.asunto.includes('Proyecto VALDEZ primera etapa'),
     'asunto de anulación trae nro, obra y observaciones del pedido: ' + (mAnu && mAnu.asunto));

  const obsLarga = 'A'.repeat(130);
  vm.runInContext(`enviarMailPedido_(${JSON.stringify({
    nro_pedido: 'P-20261217-101010-9999', legajo: '10246', usuario: 'TEST',
    obra: '00000000', cuenta: '1555111', centro_costo: '0642', ubicacion: '1551', uso: '3401',
    observaciones: obsLarga, items: [{ matricula: '01511306473', cantidad: 1 }]
  })})`, c);
  const mLargo = enviados.pop();
  ok(mLargo && mLargo.asunto.includes('…') && !mLargo.asunto.includes('A'.repeat(100)),
     'observaciones muy largas se recortan limpiamente con …');
  // Pedido manual (sin proyecto_id) también guarda pedido_meta_<nro> para recuperar obra y obs al entregar/anular
  vm.runInContext(`registrarMetaPedido_(${JSON.stringify({
    nro_pedido: 'P-20261218-090000-4444', obra: '26P04M09',
    observaciones: 'MUNICIPALIDAD DE MARIA GRANDE - 9 VIVIENDAS - FOMUVI'
  })})`, c);
  vm.runInContext(`(() => {
    const d = completarDatosEntrega_({ nro_pedido: 'P-20261218-090000-4444', legajo: '10246', observaciones: 'Se reemplaza por el 6793' });
    enviarMailAnulacion_(d);
  })()`, c);
  const mAnuMeta = enviados.pop();
  ok(mAnuMeta && mAnuMeta.asunto === 'PEDIDO ANULADO P-20261218-090000-4444 · Obra 26P04M09 · MUNICIPALIDAD DE MARIA GRANDE - 9 VIVIENDAS - FOMUVI',
     'anulación sin obra/obs en payload recupera ambos de pedido_meta_ (incluso sin proyecto_id): ' + (mAnuMeta && mAnuMeta.asunto));
  ok(mAnuMeta && mAnuMeta.cuerpo.includes('Obra / Proy. : Obra 26P04M09') && mAnuMeta.cuerpo.includes('Obs. pedido  : MUNICIPALIDAD DE MARIA GRANDE - 9 VIVIENDAS - FOMUVI'),
     'cuerpo de anulación incluye Obra / Proy. y Obs. pedido');

  vm.runInContext(`(() => {
    const d = completarDatosEntrega_({ nro_pedido: 'P-20261218-090000-4444', legajo: '11123', observaciones: 'Todos los materiales fueron entregados', items: [{ matricula: '01', descripcion: 'X', um: 'Pieza', cantidad: 1, pedido: 1 }] });
    enviarMailEntrega_(d);
  })()`, c);
  const mEntMeta = enviados.pop();
  ok(mEntMeta && mEntMeta.asunto === 'ENTREGA PEDIDO P-20261218-090000-4444 · Obra 26P04M09 · MUNICIPALIDAD DE MARIA GRANDE - 9 VIVIENDAS - FOMUVI · Remito R-20261218-090000-4444',
     'entrega rápida recupera obra y observaciones originales del pedido: ' + (mEntMeta && mEntMeta.asunto));

  // Deduplicación de prefijo repetido 'Proyecto 26P42M03 — 26P42M03 - '
  vm.runInContext(`enviarMailPedido_(${JSON.stringify({
    nro_pedido: 'P-20261218-055753-9023', legajo: '10246', usuario: 'VERA',
    obra: '26P42M03', observaciones: 'Proyecto 26P42M03 — 26P42M03 - Dist MG - COBB',
    items: [{ matricula: '01', descripcion: 'X', um: 'Pieza', cantidad: 1 }]
  })})`, c);
  const mDup = enviados.pop();
  ok(mDup && mDup.asunto === 'NUEVO PEDIDO P-20261218-055753-9023 · Obra 26P42M03 · Dist MG - COBB · VERA',
     'asunto evita repetir el código de proyecto cuando ya empieza con Proyecto <cod> —: ' + (mDup && mDup.asunto));

  // Proyecto sin código (NULL -> obra 00000000): muestra Req. <nro> en vez de Obra 00000000
  vm.runInContext(`enviarMailPedido_(${JSON.stringify({
    nro_pedido: 'P-20261218-091000-5555', legajo: '10246', usuario: 'VERA',
    obra: '00000000', proyecto_id: 'SIN-COD__2563914', proyecto_requerimiento: '2563914',
    observaciones: 'Proyecto (sin código) — ANKER',
    items: [{ matricula: '01', descripcion: 'X', um: 'Pieza', cantidad: 1 }]
  })})`, c);
  const mNull = enviados.pop();
  ok(mNull && mNull.asunto === 'NUEVO PEDIDO P-20261218-091000-5555 · Req. 2563914 · ANKER · VERA',
     'proyecto sin código usa Req. <requerimiento> en vez de Obra 00000000: ' + (mNull && mNull.asunto));

  // Prioridad: proyecto_referencia vence a nota de despacho si observaciones_pedido falta, y quita '| Anulación:'
  vm.runInContext(`enviarMailEntrega_(${JSON.stringify({
    nro_pedido: 'P-20261218-092000-6666', legajo: '11123', obra: '26P04M08',
    proyecto_referencia: 'NORVIAL ARG SA - PQUE IND CERRITO',
    observaciones: 'Todos los materiales fueron entregados',
    items: [{ matricula: '01', descripcion: 'X', um: 'Pieza', cantidad: 1, pedido: 1 }]
  })})`, c);
  const mRef = enviados.pop();
  ok(mRef && mRef.asunto.includes('Obra 26P04M08 · NORVIAL ARG SA - PQUE IND CERRITO · Remito'),
     'proyecto_referencia se prioriza sobre nota genérica de entrega cuando falta observaciones_pedido: ' + (mRef && mRef.asunto));

  vm.runInContext(`enviarMailAnulacion_(${JSON.stringify({
    nro_pedido: 'P-20261214-081411-5805', legajo: '10246', obra: '26P14M01',
    observaciones_pedido: 'DIST MG - MT CALLE TRABAJADOR | Anulación: viejo motivo',
    observaciones: 'Se reemplaza'
  })})`, c);
  const mStrip = enviados.pop();
  ok(mStrip && mStrip.asunto === 'PEDIDO ANULADO P-20261214-081411-5805 · Obra 26P14M01 · DIST MG - MT CALLE TRABAJADOR',
     'se quita sufijo | Anulación: de observaciones_pedido en el asunto: ' + (mStrip && mStrip.asunto));

  // Mantenimiento común (00000000 sin proyecto_id) conserva Obra 00000000
  vm.runInContext(`enviarMailPedido_(${JSON.stringify({
    nro_pedido: 'P-20261218-093000-7777', legajo: '10246', usuario: 'VERA',
    obra: '00000000', observaciones: 'Mantenimiento línea rural',
    items: [{ matricula: '01', descripcion: 'X', um: 'Pieza', cantidad: 1 }]
  })})`, c);
  const mMant = enviados.pop();
  ok(mMant && mMant.asunto === 'NUEVO PEDIDO P-20261218-093000-7777 · Obra 00000000 · Mantenimiento línea rural · VERA',
     'mantenimiento 00000000 sin proyecto conserva Obra 00000000: ' + (mMant && mMant.asunto));
}

console.log('Pruebas de mails: ' + pasadas + ' correctas, ' + falladas + ' fallidas');
process.exit(falladas ? 1 : 0);
