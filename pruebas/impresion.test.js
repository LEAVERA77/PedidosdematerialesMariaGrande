// Impresión: A4 vertical en el comprobante y observaciones SIEMPRE visibles.
//   node pruebas/impresion.test.js
'use strict';
const fs = require('fs');
const path = require('path');

const RAIZ = path.resolve(__dirname, '..');
const APP = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');
const CSS = fs.readFileSync(path.join(RAIZ, 'src', 'estilos.css'), 'utf8');
const HTML = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

console.log('\n\u2022 Orientación: el comprobante sale en A4 vertical');
ok(/window\.imprimirComprobante = function \(\) \{[\s\S]{0,900}prepararHoja\('vertical'\)/.test(APP),
   'imprimirComprobante() declara hoja vertical');
ok(/mostrarComprobante[\s\S]{0,3000}prepararHoja\('vertical'\)/.test(APP),
   'al abrir el comprobante ya queda preparada la A4 vertical');
ok(/PAGINA_IMPRESION = \{ vertical: 'A4 portrait'/.test(APP),
   'vertical = A4 portrait');
ok(/@page \{ size: A4 portrait; margin: 12mm 10mm; \}/.test(CSS),
   'la hoja por defecto del CSS es A4 vertical');

console.log('\n\u2022 El remito también en vertical');
ok(/mostrarRemito[\s\S]{0,2600}prepararHoja\('vertical'\)/.test(APP) ||
   /prepararHoja\('vertical'\);\s*\n\s*\$\(.remitoModal.\)\.style\.display/.test(APP),
   'el remito se abre en A4 vertical');

console.log('\n\u2022 Observaciones en el COMPROBANTE del pedido');
ok(/bloqueObservaciones\(datos\.observaciones\)/.test(APP),
   'el comprobante imprime las observaciones como bloque');
ok(/function bloqueObservaciones/.test(APP), 'existe el bloque de observaciones');
ok(/receipt-obs-texto/.test(APP) && /white-space: pre-wrap !important/.test(CSS),
   'el texto respeta los saltos de línea y no se recorta');

console.log('\n\u2022 Observaciones en el REMITO');
ok(/bloqueObservaciones\(p\.observaciones, 'Observaciones del pedido'\)/.test(APP),
   'el remito muestra las observaciones del pedido');
ok(/bloqueObservaciones\(p\.observacionesDespacho, 'Observaciones del despacho'\)/.test(APP),
   'y también las del despacho (antes se pisaban)');

console.log('\n\u2022 Observaciones en el LISTADO de pedidos');
ok(/class="table-stock cols-15"/.test(APP), 'la tabla del listado tiene 15 columnas');
ok(/<th>Observaciones<\/th>/.test(APP), 'con una columna "Observaciones"');
ok(/observacionesDe\(card\)/.test(APP), 'cada fila trae la observación del pedido');

console.log('\n\u2022 Las columnas entran en la hoja');
[['14', 14], ['15', 15]].forEach(function (par) {
  const re = new RegExp('cols-' + par[0] + ' th:nth-child\\(\\d+\\)\\s*\\{\\s*width:\\s*([\\d.]+)%', 'g');
  let m, suma = 0, cuantas = 0;
  while ((m = re.exec(CSS)) !== null) { suma += parseFloat(m[1]); cuantas++; }
  ok(cuantas === par[1], 'cols-' + par[0] + ': están las ' + par[1] + ' columnas (' + cuantas + ')');
  ok(Math.abs(suma - 100) < 0.01, 'cols-' + par[0] + ': los anchos suman 100 % (' + suma.toFixed(1) + ' %)');
});

console.log('\n\u2022 Reglas de impresión que protegen las observaciones');
ok(/#printArea \.receipt-obs \{[\s\S]{0,600}break-inside: avoid/.test(CSS),
   'el bloque no se parte entre dos páginas');
ok(/#printArea \.receipt-obs-texto \{[\s\S]{0,300}max-height: none !important/.test(CSS),
   'no se le pone altura máxima al texto');
ok(/#printArea \.receipt-obs-texto \{[\s\S]{0,300}overflow: visible !important/.test(CSS),
   'no se lo recorta con overflow');
ok(/print-color-adjust: exact/.test(CSS), 'el recuadro conserva el fondo al imprimir');

console.log('\n\u2022 El ticket no se encoge al ancho fijo de pantalla');
ok(/#printArea \.receipt,[\s\S]{0,300}max-width: 100% !important/.test(CSS),
   'al imprimir ocupa todo el ancho útil de la A4');
ok(/\.receipt-datos \{[\s\S]{0,200}grid-template-columns: 1fr 1fr/.test(CSS),
   'los datos van en dos columnas, sin apilarse');

console.log('\n• Remito e impresión: A4 vertical, escala 99 %, copia única (sin duplicado)');
ok(/const COPIAS_REMITO = \['ORIGINAL'\]/.test(APP), 'define una sola copia (ORIGINAL)');
ok(!/DUPLICADO/.test(APP), 'no contiene DUPLICADO en la app');
ok(!/ORIGINAL Y DUPLICADO/.test(APP), 'no muestra la leyenda ORIGINAL Y DUPLICADO');
ok(!/classList\.add\('salto-hoja'\)/.test(APP), 'no inserta salto de página entre copias');
ok(/const ESCALA_REMITO = 0\.99/.test(APP), 'la escala es 99 %');
ok(/COPIAS_REMITO\.forEach/.test(APP), 'imprime la copia configurada');
ok(/copia\.setAttribute\('data-copia', sello\)/.test(APP), 'la copia queda identificada');
ok(/classList\.add\('remito', 'copia-remito'\)/.test(APP), 'y marcada para el CSS de impresión');
ok(/documentElement\.classList\.add\('hoja-remito'\)/.test(APP), 'activa el modo remito al imprimir');
ok(/#printArea \.sello-copia \{[\s\S]{0,400}text-transform: uppercase/.test(CSS), 'el sello va en mayúsculas');
ok(/html\.hoja-remito #printArea \.copia-remito:last-child \{[\s\S]{0,120}break-after: auto/.test(CSS),
   'la copia no deja una hoja en blanco');
ok(/zoom: var\(--escala-remito, 0\.99\)/.test(CSS), 'el CSS aplica la escala del 99 %');
ok((APP.match(/if \(prevPrint\) prevPrint\.remove\(\)/g) || []).length === 3,
   'las 3 funciones de impresión limpian cualquier #printArea previo');

console.log('\n\u2022 Anchos de columna: ninguna tabla de impresión se reparte en tercios');

// Con table-layout:fixed y sin <colgroup> el navegador reparte el ancho en
// partes iguales: en el comprobante "Cant." y "UM" se comían un tercio de la
// hoja cada una. Cada variante de receipt-table declara su colgroup y sus
// anchos, y esos anchos tienen que sumar el 100 %.
// El <colgroup> se comprueba sobre index.html porque app.js lo arma
// concatenando varios strings.

// --- Comprobante (3 columnas) ---
ok(/cols-recibo-3"><colgroup>/.test(APP) &&
   /<col class="r3-material"><col class="r3-cant"><col class="r3-um">/.test(APP),
   'el comprobante declara las 3 columnas de su colgroup');
ok((APP.match(/class="receipt-table"/g) || []).length === 0,
   'no queda ninguna receipt-table sin clase de variante');

// Anchos de pantalla (fuera de @media print)
const cssPantalla = CSS.slice(0, CSS.indexOf('@media print'));
const cssImpresion = CSS.slice(CSS.indexOf('@media print'));
const sumar = (txt, re) => {
    re.lastIndex = 0;                       // el regex es global: se reusa
    let m, total = 0, n = 0;
    while ((m = re.exec(txt)) !== null) { total += Number(m[1]); n++; }
    re.lastIndex = 0;
    return { total: Math.round(total * 100) / 100, n: n };
};
const rec3 = sumar(cssPantalla, /\.receipt-table\.cols-recibo-3 col\.r3-[a-z]+ +\{ width: ([\d.]+)%/g);
ok(rec3.n === 3 && Math.abs(rec3.total - 100) < 0.01,
   'los 3 anchos del comprobante suman 100 % (suma: ' + rec3.total + ' %)');
ok(/\.receipt-table\.cols-recibo-3 col\.r3-material \{ width: (\d+)%/.test(cssPantalla) &&
   Number(RegExp.$1) >= 60,
   'la columna Material se lleva m\u00e1s del 60 % del ancho');

const rec3p = sumar(cssImpresion, /#printArea \.receipt-table\.cols-recibo-3 col\.r3-[a-z]+ +\{ width: ([\d.]+)%/g);
ok(rec3p.n === 3 && Math.abs(rec3p.total - 100) < 0.01,
   'en impresi\u00f3n los 3 anchos tambi\u00e9n suman 100 % (suma: ' + rec3p.total + ' %)');
ok(/col\.r3-cant +\{ width: (\d+)%/.test(cssImpresion) && Number(RegExp.$1) <= 20,
   'en impresi\u00f3n Cant. ocupa como mucho el 20 % (no un tercio)');
ok(/col\.r3-um +\{ width: (\d+)%/.test(cssImpresion) && Number(RegExp.$1) <= 20,
   'en impresi\u00f3n UM ocupa como mucho el 20 % (no un tercio)');

// --- Remito (7 columnas) ---
ok(/cols-remito-7"><colgroup><col class="c-mat"><col class="c-desc"><col class="c-um">/.test(APP),
   'el remito declara las 7 columnas de su colgroup');
// Las 7 columnas se declaran una por una (nada de reutilizar una clase en
// varias columnas: lo que sobra lo reparte el navegador y la tabla queda
// despareja). Por eso la suma tiene que dar 100 % exacto.
const rem7 = sumar(cssPantalla,
                   /\.receipt-table\.cols-remito-7 col\.c-[a-z0-9]+ +\{ width: ([\d.]+)%/g);
ok(rem7.n === 7 && Math.abs(rem7.total - 100) < 0.01,
   'los 7 anchos del remito suman 100 % (suma: ' + rem7.total + ' %)');
ok(/\.receipt-table\.cols-remito-7 col\.c-n1 +\{ width: 8%/.test(cssPantalla) &&
   /\.receipt-table\.cols-remito-7 col\.c-n2 +\{ width: 8%/.test(cssPantalla) &&
   /\.receipt-table\.cols-remito-7 col\.c-n3 +\{ width: 8%/.test(cssPantalla),
   'Ped. / Entr. / Pend. tienen cada una su propio ancho');
ok(/\.receipt-table\.cols-remito-7 col\.c-desc +\{ width: (\d+)%/.test(cssPantalla) &&
   Number(RegExp.$1) >= 28,
   'en el remito la columna Material se lleva el espacio que necesita');

// --- El listado de pedidos (15 columnas) ---
const cols15 = sumar(cssImpresion, /#printArea table\.cols-15 th:nth-child\(\d+\) +\{ width: ([\d.]+)%/g);
ok(cols15.n === 15 && Math.abs(cols15.total - 100) < 0.01,
   'las 15 columnas del listado suman 100 % (suma: ' + cols15.total + ' %)');

console.log('\n\u2022 El botón del comprobante');
ok(/Imprimir en A4/.test(HTML), 'el botón dice "Imprimir en A4"');
ok(/imprimirComprobante\(\)/.test(HTML), 'sigue llamando a imprimirComprobante()');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de impresión: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
