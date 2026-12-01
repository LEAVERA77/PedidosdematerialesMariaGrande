// Tipo de pedido: los cuatro radios y los valores que impone cada uno.
//   node pruebas/tipopedido.test.js
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const RAIZ = path.resolve(__dirname, '..');
const APP = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');
const HTML = fs.readFileSync(path.join(RAIZ, 'src', 'cuerpo.html'), 'utf8');
const CSS = fs.readFileSync(path.join(RAIZ, 'src', 'estilos.css'), 'utf8');
const NUCLEO = fs.readFileSync(path.join(RAIZ, 'src', 'nucleo.js'), 'utf8');
const BUILT = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

// ---------------------------------------------------------------------------
// Sacar TIPOS_PEDIDO del código real y validarlo contra los planes oficiales.
const ctx = { console: { log: () => {} } };
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(RAIZ, 'src', 'catalogos.js'), 'utf8'), ctx);
const bloque = APP.match(/const TIPOS_PEDIDO = \{[\s\S]*?\n    \};/);
vm.runInContext(bloque[0].replace('const TIPOS_PEDIDO', 'this.TIPOS_PEDIDO'), ctx);
const TIPOS = ctx.TIPOS_PEDIDO;

const buscar = (lista, cod) => (lista || []).find(x => String(x.codigo) === String(cod));

console.log('\n\u2022 Los cuatro tipos existen con su nombre');
[['mantenimiento', 'Mantenimiento'], ['obras', 'Obras'],
 ['cruces', 'Cruces de calle'], ['conexiones', 'Conexiones Nuevas']].forEach(function (par) {
  ok(TIPOS[par[0]] && TIPOS[par[0]].nombre === par[1], 'existe "' + par[1] + '"');
});
ok(Object.keys(TIPOS).length === 4, 'son exactamente cuatro (no hay de más)');

console.log('\n\u2022 Mantenimiento: 5120100 · 0642 · obra 00000000');
ok(TIPOS.mantenimiento.cuenta === '5120100', 'cuenta 5120100');
ok(TIPOS.mantenimiento.centroCosto === '0642', 'centro de costo 0642');
ok(TIPOS.mantenimiento.obra === '00000000', 'obra fija 00000000');
ok(TIPOS.mantenimiento.uso === null, 'uso libre');

console.log('\n\u2022 Obras: 1555111 · 0642 · uso y obra libres');
ok(TIPOS.obras.cuenta === '1555111', 'cuenta 1555111');
ok(TIPOS.obras.centroCosto === '0642', 'centro de costo 0642');
ok(TIPOS.obras.uso === null, 'uso libre');
ok(TIPOS.obras.obra === null, 'obra libre');

console.log('\n\u2022 Cruces de calle: 1555111 · 0642 · uso 3401 · obra libre');
ok(TIPOS.cruces.cuenta === '1555111', 'cuenta 1555111');
ok(TIPOS.cruces.centroCosto === '0642', 'centro de costo 0642');
ok(TIPOS.cruces.uso === '3401', 'uso 3401');
ok(TIPOS.cruces.obra === null, 'obra libre');

console.log('\n\u2022 Conexiones Nuevas: 1555111 · 0643 · uso 5000 · obra libre');
ok(TIPOS.conexiones.cuenta === '1555111', 'cuenta 1555111');
ok(TIPOS.conexiones.centroCosto === '0643', 'centro de costo 0643');
ok(TIPOS.conexiones.uso === '5000', 'uso 5000');
ok(TIPOS.conexiones.obra === null, 'obra libre');

console.log('\n\u2022 La localización es 1551 en los cuatro');
ok(/const LOCALIZACION_FIJA = '1551'/.test(APP), 'la localización fija sigue en 1551');
ok(!/localizacion|ubicacion/i.test(bloque[0]), 'el tipo de pedido no toca la localización');
ok(Object.keys(TIPOS).every(k => !TIPOS[k].ubicacion), 'ningún tipo define localización propia');

console.log('\n\u2022 Todos los códigos existen en los planes oficiales');
[['mantenimiento', 'cuenta', 'CATALOGO_CUENTAS'], ['obras', 'cuenta', 'CATALOGO_CUENTAS'],
 ['cruces', 'cuenta', 'CATALOGO_CUENTAS'], ['conexiones', 'cuenta', 'CATALOGO_CUENTAS']].forEach(function (t) {
  ok(!!buscar(ctx[t[2]], TIPOS[t[0]][t[1]]), t[0] + ': cuenta ' + TIPOS[t[0]][t[1]] + ' está en el plan');
});
['mantenimiento', 'obras', 'cruces', 'conexiones'].forEach(function (k) {
  ok(!!buscar(ctx.CATALOGO_CENTROS, TIPOS[k].centroCosto),
     k + ': CC ' + TIPOS[k].centroCosto + ' está en el plan');
});
[['cruces', '3401'], ['conexiones', '5000']].forEach(function (par) {
  ok(!!buscar(ctx.CATALOGO_USOS, par[1]), par[0] + ': uso ' + par[1] + ' está en el plan');
});

console.log('\n\u2022 Los radio buttons');
ok(/name="tipoPedido"/.test(HTML) && /type="radio"/.test(HTML), 'son radios de verdad');
ok((HTML.match(/name="tipoPedido"/g) || []).length === 4, 'hay cuatro radios');
['mantenimiento', 'obras', 'cruces', 'conexiones'].forEach(function (v) {
  ok(new RegExp('name="tipoPedido" value="' + v + '"').test(HTML), 'existe el radio ' + v);
});
ok(/role="radiogroup"/.test(HTML), 'el grupo está anunciado como radiogroup');
ok((HTML.match(/checked/g) || []).length >= 1, 'siempre hay uno marcado');

console.log('\n\u2022 Comportamiento en la app');
ok(/function aplicarTipoPedido/.test(APP), 'existe aplicarTipoPedido()');
ok(/addEventListener\('change'/.test(APP), 'los radios escuchan el cambio');
ok(/function fijarCombo/.test(APP) && /function liberarCombo/.test(APP),
   'hay fijar y liberar para los combos');
ok(/function fijarObra/.test(APP) && /function liberarObra/.test(APP),
   'y para el código de obra');
ok(/if \(valoresFijos\[campo\]\) return valoresFijos\[campo\];/.test(APP),
   'valorCombo devuelve el fijo, no lo que haya en pantalla');
ok(/entrada\.readOnly = true/.test(APP), 'lo fijo queda de sólo lectura');
ok(/if \(valoresFijos\.obra\) \{[\s\S]{0,300}return \{ ok: true, valor: valoresFijos\.obra/.test(APP),
   'evaluarObra respeta la obra fija');
ok(/if \(valoresFijos\[campo\]\) return;\s+\/\/ lo impone el tipo de pedido/.test(APP),
   'limpiarFormulario no borra lo que impone el tipo');

console.log('\n\u2022 Estilos');
ok(/\.tipo-opciones \{[\s\S]{0,120}grid-template-columns: repeat\(4/.test(CSS), 'cuatro columnas en pantalla ancha');
ok(/@media screen and \(max-width: 900px\)[\s\S]{0,120}tipo-opciones'?\}?[\s\S]{0,80}repeat\(2/.test(CSS) ||
   /max-width: 900px[\s\S]{0,120}repeat\(2, minmax\(0, 1fr\)\)/.test(CSS), 'dos columnas en tablet');
ok(/max-width: 480px[\s\S]{0,120}grid-template-columns: 1fr/.test(CSS), 'una columna en celular');
ok(/input\[type="radio"\]:checked/.test(CSS), 'el elegido se ve distinto');

console.log('\n\u2022 Está en el HTML compilado');
ok(/TIPOS_PEDIDO/.test(BUILT) && /name="tipoPedido"/.test(BUILT), 'index.html trae el selector');
ok(/Conexiones Nuevas/.test(BUILT) && /Cruces de calle/.test(BUILT), 'con las cuatro opciones');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de tipo de pedido: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
