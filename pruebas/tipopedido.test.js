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
// Primero el mapa de sufijos y la función que arma el código del año, tal
// como están escritos en src/app.js (no una copia aparte): TIPOS_PEDIDO los usa.
const bloqueAnio = APP.match(/const OBRA_ANIO = \{[\s\S]*?\n    \};/)[0];
vm.runInContext(bloqueAnio.replace('const OBRA_ANIO', 'this.OBRA_ANIO'), ctx);
const OBRA_ANIO = ctx.OBRA_ANIO;
const bloqueArmar = APP.match(/function armarObraDelAnio\([\s\S]*?\n    \}/)[0];
vm.runInContext(bloqueArmar.replace('function armarObraDelAnio', 'this.armarObraDelAnio = function'), ctx);
const armarObraDelAnio = ctx.armarObraDelAnio;

const bloqueNombres = APP.match(/const NOMBRE_OBRA_BASE = \{[\s\S]*?\n    \};/)[0];
vm.runInContext(bloqueNombres.replace('const NOMBRE_OBRA_BASE', 'this.NOMBRE_OBRA_BASE'), ctx);
const NOMBRE_OBRA_BASE = ctx.NOMBRE_OBRA_BASE;
const bloqueNombreFn = APP.match(/function armarNombreObraDelAnio\([\s\S]*?\n    \}/)[0];
vm.runInContext(bloqueNombreFn.replace('function armarNombreObraDelAnio', 'this.armarNombreObraDelAnio = function'), ctx);
const armarNombreObraDelAnio = ctx.armarNombreObraDelAnio;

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

console.log('\n\u2022 Cruces de calle: 1555111 · 0642 · uso 3401 · obra del año');
ok(TIPOS.cruces.cuenta === '1555111', 'cuenta 1555111');
ok(TIPOS.cruces.centroCosto === '0642', 'centro de costo 0642');
ok(TIPOS.cruces.uso === '3401', 'uso 3401');
ok(TIPOS.cruces.obra === null, 'obra no fija: la arma el año corriente');
ok(OBRA_ANIO.cruces === 'P01M01', 'sufijo de Cruces = P01M01');

console.log('\n\u2022 Conexiones Nuevas: 1555111 · 0643 · uso 5000 · obra del año');
ok(TIPOS.conexiones.cuenta === '1555111', 'cuenta 1555111');
ok(TIPOS.conexiones.centroCosto === '0643', 'centro de costo 0643');
ok(TIPOS.conexiones.uso === '5000', 'uso 5000');
ok(TIPOS.conexiones.obra === null, 'obra no fija: la arma el año corriente');
ok(OBRA_ANIO.conexiones === 'P02M01', 'sufijo de Conexiones = P02M01');

console.log('\n\u2022 La obra del año corriente: XXP01M01 y XXP02M01');
const ANIO_ACTUAL = new Date().getFullYear();
const AA = String(ANIO_ACTUAL).slice(-2).padStart(2, '0');
ok(/new Date\(\)\.getFullYear\(\)/.test(bloqueArmar), 'la función toma el año del sistema');
ok(armarObraDelAnio('P01M01', 2026) === '26P01M01', '2026 \u2192 Cruces 26P01M01');
ok(armarObraDelAnio('P02M01', 2026) === '26P02M01', '2026 \u2192 Conexiones 26P02M01');
ok(armarObraDelAnio('P01M01', 2027) === '27P01M01', '2027 \u2192 27P01M01 (el año cambia solo)');
ok(armarObraDelAnio('P02M01', 2027) === '27P02M01', '2027 \u2192 27P02M01');
ok(armarObraDelAnio('P01M01', 2100) === '00P01M01', '2100 \u2192 00P01M01 (siempre dos dígitos)');
ok(armarObraDelAnio(OBRA_ANIO.cruces) === AA + 'P01M01',
   'hoy (' + ANIO_ACTUAL + ') Cruces \u2192 ' + AA + 'P01M01');
ok(armarObraDelAnio(OBRA_ANIO.conexiones) === AA + 'P02M01',
   'hoy (' + ANIO_ACTUAL + ') Conexiones \u2192 ' + AA + 'P02M01');

console.log('\n\u2022 El nombre que se lee en el desglose de la imputación');
ok(NOMBRE_OBRA_BASE.cruces === 'Cruces de calle María Grande', 'base de Cruces: ' + NOMBRE_OBRA_BASE.cruces);
ok(NOMBRE_OBRA_BASE.conexiones === 'Altas de suministro Bajo María Grande',
   'base de Conexiones: ' + NOMBRE_OBRA_BASE.conexiones);
ok(armarNombreObraDelAnio('cruces', 2026) === 'Cruces de calle María Grande - 2026',
   '2026 \u2192 ' + armarNombreObraDelAnio('cruces', 2026));
ok(armarNombreObraDelAnio('conexiones', 2026) === 'Altas de suministro Bajo María Grande - 2026',
   '2026 \u2192 ' + armarNombreObraDelAnio('conexiones', 2026));
ok(armarNombreObraDelAnio('cruces', 2027) === 'Cruces de calle María Grande - 2027',
   '2027 \u2192 ' + armarNombreObraDelAnio('cruces', 2027));
ok(armarNombreObraDelAnio('conexiones', 2031) === 'Altas de suministro Bajo María Grande - 2031',
   '2031 \u2192 ' + armarNombreObraDelAnio('conexiones', 2031));
ok(armarNombreObraDelAnio('obras', 2026) === '', 'Obras (obra libre) no tiene nombre fijo');
ok(armarNombreObraDelAnio('mantenimiento', 2026) === '', 'Mantenimiento tampoco');
ok(/function nombreDeObra/.test(APP), 'hay una función que resuelve el nombre del código en pantalla');
ok(/\['Obra', obra\.valor, nombreDeObra\(obra\.valor\)\]/.test(APP),
   'el desglose usa ese nombre en el bloque Obra');
ok(/if \(valor !== armarObraDelAnio\(sufijo\)\) return '';/.test(APP),
   'sólo pone nombre si el código es exactamente la obra del año de ese tipo');
ok(/no hay nombre que mostrar|queda el texto de ayuda/.test(APP),
   'en Obras queda el texto de ayuda (no inventa un nombre)');
ok(armarNombreObraDelAnio(OBRA_ANIO.cruces ? 'cruces' : 'cruces') ===
   'Cruces de calle María Grande - ' + ANIO_ACTUAL,
   'hoy (' + ANIO_ACTUAL + ') el nombre de Cruces lleva el año corriente');

console.log('\n\u2022 Esa obra queda fija y no editable');
ok(/const sufijoObra = OBRA_ANIO\[tipoPedidoActual\(\)\]/.test(APP),
   'aplicarTipoPedido busca el sufijo del tipo elegido');
ok(/valoresFijos\.obra = obraDelAnio;[\s\S]{0,120}fijarObra\(obraDelAnio/.test(APP),
   'la guarda como obra fija y la fija en el campo');
ok(/obra del año corriente/.test(APP), 'el campo avisa que es la obra del año');
ok(/fijarObra\([\s\S]{0,160}readOnly/.test(APP) || /readOnly = true/.test(APP),
   'el campo queda de sólo lectura');
ok(/function actualizarDetalleObraAnio/.test(APP), 'las tarjetas se reescriben con el año real');
ok(/data-obra-anio="cruces"/.test(HTML) && /data-obra-anio="conexiones"/.test(HTML),
   'el HTML marca las dos tarjetas');
ok(/Obra \d{2}P01M01/.test(HTML) && /Obra \d{2}P02M01/.test(HTML),
   'index.html trae un código de referencia en ambas tarjetas');
ok(TIPOS.mantenimiento.obra === '00000000' && TIPOS.obras.obra === null,
   'Mantenimiento y Obras siguen como antes');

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
