// Consulta de pedidos: Grimaldi, Estebenet y Giménez ven TODO, sin operar.
//   node pruebas/consulta.test.js
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const RAIZ = path.resolve(__dirname, '..');
const APP = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');
const GS = fs.readFileSync(path.join(RAIZ, 'apps-script', 'Code.gs'), 'utf8');
const BUILT = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

console.log('\n\u2022 Los tres legajos están en la app');
ok(/const CONSULTA_PEDIDOS = \{/.test(APP), 'existe CONSULTA_PEDIDOS');
[['10486', 'GRIMALDI'], ['13871', 'ESTEBENET'], ['13870', 'GIMENEZ']].forEach(function (par) {
  ok(new RegExp("'" + par[0] + "': \\{ nombre: '" + par[1]).test(APP), par[1] + ' (' + par[0] + ')');
});
const inicio = APP.indexOf('const CONSULTA_PEDIDOS = {');
const bloqueConsulta = APP.slice(inicio, APP.indexOf('};', inicio));
ok((bloqueConsulta.match(/'\d{5}': \{ nombre:/g) || []).length === 3, 'son exactamente tres en CONSULTA_PEDIDOS');
ok(!/10246|12684|16088|11123/.test(bloqueConsulta), 'no incluye administradores ni al almacenista');

console.log('\n\u2022 Ven todo, pero no operan');
ok(/function esConsulta\(legajo\)/.test(APP), 'existe esConsulta()');
ok(/function puedeVerTodos\(legajo\)[\s\S]{0,80}puedeDespachar\(legajo\) \|\| esConsulta\(legajo\)/.test(APP),
   'puedeVerTodos = operadores + consulta');
ok(/\$?\('verPedidosBtn'\)\.style\.display = puedeVerTodos\(sesion\.legajo\)/.test(APP),
   'el botón "Todos los pedidos" usa puedeVerTodos');
ok(/verDespachoBtn'\)\.style\.display = puedeDespachar\(sesion\.legajo\)/.test(APP),
   'Despacho sigue siendo solo de operadores');
ok(/adminPinBtn'\)\.style\.display = esAdmin\(sesion\.legajo\)/.test(APP),
   'Administrar PIN sigue siendo solo de administradores');
ok(!/puedeDespachar[\s\S]{0,60}esConsulta/.test(APP.split('function puedeVerTodos')[0]),
   'esConsulta NO se coló dentro de puedeDespachar');

console.log('\n\u2022 En el listado ven el pedido de cualquier persona');
ok(/\{ mostrarEmpleado: true, acciones: modo \}/.test(APP), 'las tarjetas muestran el empleado');
ok(/const modo = puedeDespachar\(sesion\.legajo\) \? 'administracion' : 'consulta'/.test(APP),
   'y el modo depende del permiso');
ok(/if \(opts\.acciones === 'consulta'\)/.test(APP), 'existe el modo "consulta" en la tarjeta');
ok(/const entregado = p\.estado === 'ENTREGADO' \|\|/.test(APP), 'el remito solo si algo se entregó');

console.log('\n\u2022 "Mis pedidos" también muestra todo');
ok(/const todos = puedeVerTodos\(sesion\.legajo\);/.test(APP), 'usa puedeVerTodos');
ok(/const lista = todos \? pedidos : pedidos\.filter/.test(APP), 'con permiso, no filtra por legajo');
ok(/const miLegajo = sesion \? sesion\.legajo : ''/.test(APP) &&
   /const ajeno = function \(p\) \{ return comoConsulta && p\.legajo !== miLegajo; \}/.test(APP),
   'distingue los pedidos de otros');
ok(/if \(ajeno\(p\)\) \{\s*opciones\.acciones = 'consulta';/.test(APP),
   'y los ajenos no se pueden borrar');
ok(/Pedidos y estados/.test(APP), 'el botón cambia de nombre');

// ---------------------------------------------------------------------------
console.log('\n\u2022 El Apps Script coincide');
const ctx = { console: { log: () => {} }, Logger: { log: () => {} },
  MailApp: { sendEmail: () => {}, getRemainingDailyQuota: () => 90 },
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => null, setProperty: () => {} }) },
  SpreadsheetApp: { openById: () => null },
  UrlFetchApp: { fetch: () => ({ getResponseCode: () => 204, getContentText: () => '' }) },
  Utilities: { formatDate: () => '' } };
vm.createContext(ctx);
vm.runInContext(GS, ctx);
const g = n => vm.runInContext(n, ctx);

ok(/const SUPERVISOR_LEGAJOS = \['10486', '13871', '13870'\]/.test(GS), 'SUPERVISOR_LEGAJOS con los tres');
ok(/function puedeVerTodos_\(legajo\)/.test(GS), 'existe puedeVerTodos_()');
['10486', '13871', '13870'].forEach(function (l) {
  ok(g('puedeVerTodos_') ? g('puedeVerTodos_')(l) === true : /puedeVerTodos_/.test(GS),
     l + ' puede ver todos');
  ok(g('puedeDespachar_') ? g('puedeDespachar_')(l) === false : /puedeDespachar_/.test(GS),
     l + ' NO puede despachar');
  ok(g('esAdmin_') ? g('esAdmin_')(l) === false : /esAdmin_/.test(GS), l + ' NO es administrador');
});
ok(g('puedeVerTodos_') ? g('puedeVerTodos_')('11123') === true : true, 'el almacenista sigue viendo todo');
ok(g('puedeVerTodos_') ? g('puedeVerTodos_')('11188') === false : true, 'un empleado común no ve todo');
ok(g('puedeDespachar_') ? g('puedeDespachar_')('11123') === true : true, 'el almacenista sigue despachando');
ok(/supervisores: SUPERVISOR_LEGAJOS\.join/.test(GS), 'doGet informa los supervisores');

console.log('\n\u2022 Está compilado');
ok(/CONSULTA_PEDIDOS/.test(BUILT) && /puedeVerTodos/.test(BUILT), 'index.html trae el permiso');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de consulta: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
