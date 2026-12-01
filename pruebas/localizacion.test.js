// Localización fija del Almacén María Grande: SIEMPRE 1551.
//   node pruebas/localizacion.test.js
'use strict';
const fs = require('fs');
const path = require('path');

const RAIZ = path.resolve(__dirname, '..');
const APP = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');
const HTML = fs.readFileSync(path.join(RAIZ, 'src', 'cuerpo.html'), 'utf8');
const CSS = fs.readFileSync(path.join(RAIZ, 'src', 'estilos.css'), 'utf8');
const NUCLEO = fs.readFileSync(path.join(RAIZ, 'src', 'nucleo.js'), 'utf8');
const BUILT = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

console.log('\n\u2022 La constante');
ok(/const LOCALIZACION_FIJA = '1551'/.test(APP), "LOCALIZACION_FIJA = '1551'");
ok(/LOCALIZACION_FIJA = null/.test(APP), 'se documenta cómo desactivarla (null)');
ok(/1551[\s\S]{0,60}Area María Grande/.test(NUCLEO) || /'1551', nombre: 'Area María Grande'/.test(NUCLEO),
   '1551 existe en el plan de ubicaciones como Area María Grande');

console.log('\n\u2022 Se fija al cargar y se vuelve a fijar al limpiar');
ok(/cargarCatalogoCuentasUsos\(\);[\s\S]{0,300}fijarLocalizacion\(\);/.test(APP),
   'se fija al iniciar los combos (después de cargar los catálogos)');
ok(/function fijarLocalizacion\(\)/.test(APP), 'existe fijarLocalizacion()');
ok(/function limpiarFormulario[\s\S]{0,900}fijarLocalizacion\(\)/.test(APP),
   'limpiarFormulario() la vuelve a fijar');
ok(/if \(campo === 'ubicacion' && LOCALIZACION_FIJA\) return;\s+\/\/ la localización no se limpia/.test(APP),
   'el bucle de limpieza la saltea');

console.log('\n\u2022 El valor enviado no depende de ningún otro campo');
ok(/function valorCombo\(campo\) \{\s*\n\s*if \(campo === 'ubicacion' && LOCALIZACION_FIJA\) return LOCALIZACION_FIJA;/.test(APP),
   'valorCombo("ubicacion") devuelve siempre 1551');
ok(/if \(campo === 'ubicacion' && LOCALIZACION_FIJA\) \{ fijarLocalizacion\(\); return; \}/.test(APP),
   'el combo se niega a limpiarla');

console.log('\n\u2022 El campo está bloqueado');
ok(/campo\.readOnly = true/.test(APP), 'se pone readOnly por código');
ok(/campo\.setAttribute\('aria-readonly', 'true'\)/.test(APP), 'y se anuncia como sólo lectura');
ok(/readonly aria-readonly="true"/.test(HTML), 'el HTML ya lo trae bloqueado');
ok(/id="ubicacionValor" value="1551"/.test(HTML), 'el valor oculto arranca en 1551');
ok(/flecha\.disabled = true/.test(APP), 'se desactiva la flecha del combo');
ok(/classList\.add\('existente', 'combo-fijo'\)/.test(APP), 'se marca la caja como fija');
ok(/\.combo-fijo input\[type="text"\]/.test(CSS), 'hay estilo propio para el campo fijo');

console.log('\n\u2022 No se puede forzar desde el navegador');
ok(/function blindarLocalizacion\(\)/.test(APP), 'existe blindarLocalizacion()');
ok(/\['input', 'change', 'blur'\]\.forEach/.test(APP),
   'escucha input, change y blur: se recompone sola');
ok(/blindarLocalizacion\(\);\s*\n\s*\}/.test(APP), 'se activa al iniciar los combos');
ok(/if \(!campo \|\| campo\.dataset\.blindada === LOCALIZACION_FIJA\) return;/.test(APP),
   'no se enganchan los listeners dos veces');

console.log('\n\u2022 Se ve como dato, no como selector');
ok(/fas fa-lock/.test(HTML) && /no se puede cambiar/.test(HTML), 'el texto de ayuda lo explica');
ok(/Fija en/.test(APP), 'el hint se reescribe al fijarla');
ok(/pintarEtiquetaElegida\('ubicacionEtiqueta', 'Localización', LOCALIZACION_FIJA/.test(APP),
   'la etiqueta de abajo muestra la localización fija');

console.log('\n\u2022 La imputación usa 1551');
ok(/1551/.test(BUILT) && /LOCALIZACION_FIJA/.test(BUILT), 'index.html compilado trae la constante');
ok(!/placeholder="Ej\.: 3320/.test(HTML), 'ya no invita a elegir otra localización');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de localización: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
