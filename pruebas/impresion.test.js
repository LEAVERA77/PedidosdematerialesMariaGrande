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

console.log('\n• Remito: A4 vertical, escala 99 %, ORIGINAL y DUPLICADO');
ok(/const COPIAS_REMITO = \['ORIGINAL', 'DUPLICADO'\]/.test(APP), 'define las dos copias');
ok(/const ESCALA_REMITO = 0\.99/.test(APP), 'la escala es 99 %');
ok(/COPIAS_REMITO\.forEach/.test(APP), 'imprime una copia por cada sello');
ok(/copia\.setAttribute\('data-copia', sello\)/.test(APP), 'cada copia queda identificada');
ok(/classList\.add\('remito', 'copia-remito'\)/.test(APP), 'y marcada para el CSS de impresión');
ok(/classList\.add\('salto-hoja'\)/.test(APP), 'separa ORIGINAL de DUPLICADO');
ok(/documentElement\.classList\.add\('hoja-remito'\)/.test(APP), 'activa el modo remito al imprimir');
ok(/#printArea \.sello-copia \{[\s\S]{0,400}text-transform: uppercase/.test(CSS), 'el sello va en mayúsculas');
ok(/html\.hoja-remito #printArea \.salto-hoja \{[\s\S]{0,160}page-break-after: always/.test(CSS),
   'el salto de página funciona también en navegadores viejos');
ok(/html\.hoja-remito #printArea \.copia-remito:last-child \{[\s\S]{0,120}break-after: auto/.test(CSS),
   'la última copia no deja una hoja en blanco');
ok(/ORIGINAL Y DUPLICADO/.test(APP), 'la leyenda ORIGINAL Y DUPLICADO está en el remito');
ok(/zoom: var\(--escala-remito, 0\.99\)/.test(CSS), 'el CSS aplica la escala del 99 %');

console.log('\n\u2022 El botón del comprobante');
ok(/Imprimir en A4/.test(HTML), 'el botón dice "Imprimir en A4"');
ok(/imprimirComprobante\(\)/.test(HTML), 'sigue llamando a imprimirComprobante()');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de impresión: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
