// Localización del Almacén María Grande: viene en 1551 y se puede cambiar.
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

console.log('\n\u2022 Viene puesta al cargar y vuelve al limpiar');
ok(/cargarCatalogoCuentasUsos\(\);[\s\S]{0,300}fijarLocalizacion\(\);/.test(APP),
   'se fija al iniciar los combos (después de cargar los catálogos)');
ok(/function fijarLocalizacion\(\)/.test(APP), 'existe fijarLocalizacion()');
ok(/function limpiarFormulario[\s\S]{0,900}fijarLocalizacion\(\)/.test(APP),
   'limpiarFormulario() la vuelve a fijar');
ok(!/if \(campo === 'ubicacion' && LOCALIZACION_FIJA\) return;/.test(APP),
   'el bucle de limpieza ya no la saltea (se limpia como los demás)');

console.log('\n\u2022 Lo que se envía es la localización que quedó elegida');
ok(!/if \(campo === 'ubicacion' && LOCALIZACION_FIJA\) return LOCALIZACION_FIJA;/.test(APP),
   'valorCombo ya no fuerza 1551: devuelve lo elegido');
ok(/const ubicacion = valorCombo\('ubicacion'\);[\s\S]{0,4000}armarImputacion\(cuenta, cc\.valor, ubicacionCodigo/.test(APP),
   'la imputación se arma con esa localización');
ok(!/if \(campo === 'ubicacion' && LOCALIZACION_FIJA\) \{ fijarLocalizacion\(\); return; \}/.test(APP),
   'el combo ya no se niega a limpiarla');
ok(/N\.validarUbicacion\(ubicacion, UBICACIONES\)/.test(APP),
   'se valida contra el plan de ubicaciones al enviar');

console.log('\n\u2022 El campo es EDITABLE (se puede cambiar la localización)');
ok(/campo\.readOnly = false/.test(APP), 'se le quita el readOnly');
ok(/campo\.removeAttribute\('readonly'\)/.test(APP), 'y el atributo del HTML');
ok(!/readonly aria-readonly="true"/.test(HTML), 'el HTML ya NO lo trae bloqueado');
ok(/id="ubicacionValor" value="1551"/.test(HTML), 'el valor oculto arranca en 1551');
ok(/flecha\.disabled = false/.test(APP), 'la flecha del combo queda habilitada');
ok(/classList\.remove\('combo-fijo'\)/.test(APP), 'se saca la marca de campo fijo');
ok(/\.combo-fijo input\[type="text"\]/.test(CSS), 'el estilo de campo fijo sigue existiendo (por si se usa en otro lado)');

console.log('\n\u2022 Lo que elige el usuario se respeta');
ok(/function blindarLocalizacion\(\)/.test(APP), 'existe blindarLocalizacion()');
ok(!/\['input', 'change', 'blur'\]\.forEach/.test(APP),
   'ya NO revierte lo escrito en cada tecla');
ok(/addEventListener\('blur', function \(\) \{[\s\S]{0,200}fijarLocalizacion\(\)/.test(APP),
   'al salir del campo vacío vuelve al 1551 por defecto');
ok(/if \(!valorCombo\('ubicacion'\) && LOCALIZACION_FIJA\)/.test(APP),
   'sólo actúa si el campo quedó sin valor válido');
ok(/campo\.dataset\.vigilada === '1'/.test(APP),
   'no se enganchan los listeners dos veces');
ok(/const texto = String\(\(campo && campo\.value\) \|\| ''\)\.trim\(\);[\s\S]{0,120}if \(!texto && LOCALIZACION_FIJA\)/.test(APP),
   'fijarLocalizacion sólo completa si el campo está sin texto (no pisa lo elegido)');

console.log('\n\u2022 Se explica que viene puesta y que se puede cambiar');
ok(/Viene en 1551/.test(HTML), 'el texto de ayuda lo dice');
ok(/cambiala desde la lista/.test(HTML), 'y explica cómo cambiarla');
ok(!/no se puede cambiar/.test(HTML), 'ya no dice que no se puede cambiar');
ok(/function pintarEtiquetaLocalizacion/.test(APP),
   'la etiqueta de abajo sigue mostrando el nombre de la localización');
ok(/pintarEtiquetaElegida\('ubicacionEtiqueta', 'Localización', codigo/.test(APP),
   'y se actualiza con el código elegido');

console.log('\n\u2022 La imputación arranca con 1551');
ok(/1551/.test(BUILT) && /LOCALIZACION_FIJA/.test(BUILT), 'index.html compilado trae la constante');
ok(/LOCALIZACION_OBLIGATORIA = true/.test(APP), 'la localización es obligatoria');

console.log('\n\u2022 El código escrito a mano también cuenta');
ok(/if \(!codigo && texto\) \{[\s\S]{0,200}const escrito = buscarEnPlan\(estado\.plan, texto\)/.test(APP),
   'si se escribe un código del plan sin elegirlo, se completa el valor oculto');
ok(/if \(campo === 'ubicacion'\) \{[\s\S]{0,300}buscarEnPlan\(UBICACIONES/.test(APP),
   'valorCombo("ubicacion") resuelve el texto escrito contra el plan');
ok(!/if \(campo === 'ubicacion' && LOCALIZACION_FIJA\) return LOCALIZACION_FIJA;/.test(APP),
   'no se fuerza 1551 cuando el usuario eligió otra');

console.log('\n\u2022 Elegir un tipo de pedido vuelve a poner 1551');
ok(/function reponerLocalizacion\(\)/.test(APP), 'existe reponerLocalizacion()');
const rep = (function () {
  const i = APP.indexOf('function reponerLocalizacion');
  let p = 0, ab = false;
  for (let j = i; j < APP.length; j++) {
    if (APP[j] === '{') { p++; ab = true; }
    else if (APP[j] === '}') { p--; if (ab && p === 0) return APP.slice(i, j + 1); }
  }
  return '';
})();
ok(/campo\.value = LOCALIZACION_FIJA/.test(rep), 'escribe 1551 en el campo');
ok(/oculto\) oculto\.value = LOCALIZACION_FIJA/.test(rep), 'y en el valor oculto');
ok(!/if \(!texto/.test(rep), 'repone aunque el campo ya tenga otra localización (no pregunta)');
const aplicar = (function () {
  const i = APP.indexOf('function aplicarTipoPedido');
  let p = 0, ab = false;
  for (let j = i; j < APP.length; j++) {
    if (APP[j] === '{') { p++; ab = true; }
    else if (APP[j] === '}') { p--; if (ab && p === 0) return APP.slice(i, j + 1); }
  }
  return '';
})();
ok(/reponerLocalizacion\(\)/.test(aplicar),
   'aplicarTipoPedido() la repone: vale para los cuatro tipos');
ok(/radio\.addEventListener\('change'/.test(APP), 'el cambio de tipo dispara el reseteo');
ok(/opcion\.addEventListener\('click'/.test(APP),
   'presionar el tipo que YA estaba marcado también repone (no dispara change)');
ok(!/campo\.readOnly = true/.test(rep) && !/setAttribute\('readonly'/.test(rep),
   'repone sin volver a bloquear el campo: después se puede cambiar');

console.log('\n\u2022 1551 figura en los cuatro tipos de pedido');
['Mantenimiento', 'Obras', 'Cruces de calle', 'Conexiones Nuevas'].forEach(function (tipo) {
  const re = new RegExp(tipo + ': [^"]*localización 1551');
  ok(re.test(APP), tipo + ' menciona la localización 1551');
});

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de localización: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
