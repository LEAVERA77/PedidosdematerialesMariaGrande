// Catálogo de ubicaciones: tiene que ser EXACTAMENTE el plan oficial.
//
// El generador (scripts/generar_catalogos.py) descartaba los códigos con
// prefijo S del plan de ubicaciones (S, S000, S151…S310 — las ubicaciones de
// sumaria), porque sólo aceptaba 4 o 5 dígitos. Eran 11 ubicaciones del plan
// oficial que no se podían elegir.
//
//   node pruebas/ubicaciones.test.js
'use strict';
const fs = require('fs');
const path = require('path');

const RAIZ = path.resolve(__dirname, '..');
const CAT = fs.readFileSync(path.join(RAIZ, 'src', 'catalogos.js'), 'utf8');
const GEN = fs.readFileSync(path.join(RAIZ, 'scripts', 'generar_catalogos.py'), 'utf8');
const APP = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');
const BUILT = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

/** Lee CATALOGO_UBICACIONES del archivo generado. */
function leerUbicaciones(fuente) {
    const i = fuente.indexOf('const CATALOGO_UBICACIONES = [');
    if (i < 0) return [];
    const j = fuente.indexOf('];', i);
    const re = /\{"codigo":\s*"([^"]*)",\s*"nombre":\s*"([^"]*)"/g;
    let m, salida = [];
    while ((m = re.exec(fuente.slice(i, j))) !== null) salida.push({ codigo: m[1], nombre: m[2] });
    return salida;
}

const ubic = leerUbicaciones(CAT);

console.log('\n\u2022 El plan oficial está completo');
ok(ubic.length === 169, 'hay 169 ubicaciones, las del plan oficial (hay ' + ubic.length + ')');
ok(new Set(ubic.map(u => u.codigo)).size === ubic.length, 'no hay códigos repetidos');
ok(!ubic.some(u => u.nombre.toLowerCase() === 'total'), 'no se cuela la fila "Total" del Excel');

console.log('\n\u2022 Las ubicaciones de sumaria (prefijo S) están');
[['S', 'Sumaria Sin Distrito y Mantenimiento'], ['S000', 'Sumaria No Aplica'], ['S151', 'Paraná'],
 ['S152', 'Uruguay'], ['S153', 'Nogoyá'], ['S154', 'Gualeguay'], ['S155', 'María Grande'],
 ['S158', 'San Salvador'], ['S159', 'Chajarí'], ['S210', 'General Zona Este'],
 ['S310', 'General Zona Oeste']].forEach(function (par) {
    const hallada = ubic.find(function (u) { return u.codigo === par[0]; });
    ok(!!hallada && hallada.nombre === par[1], par[0] + ' · ' + par[1] + (hallada ? '' : '  ← FALTA'));
});

console.log('\n\u2022 Las de María Grande y el resto del plan');
ok(ubic.some(u => u.codigo === '1551' && u.nombre === 'Area María Grande'), '1551 · Area María Grande');
ok(ubic.some(u => u.codigo === '3320' && /Mar[ií]a Grande/.test(u.nombre)), '3320 · S.E.T. María Grande');
ok(ubic.some(u => u.codigo === '1550' && /Mar[ií]a Grande/.test(u.nombre)), '1550 · Distrito María Grande');
ok(ubic.some(u => u.codigo === '1556' && /Hasenkamp/.test(u.nombre)), '1556 · Area Hasenkamp');
ok(ubic.some(u => u.codigo === '1557' && /Cerrito/.test(u.nombre)), '1557 · Area Cerrito');

console.log('\n\u2022 El generador acepta los códigos con S');
ok(/patron = r'\[0-9\]\{4,5\}\|S\[0-9\]\{0,3\}'/.test(GEN),
   'el patrón de ubicaciones contempla S, S000 y Sxxx');
ok(/clave == 'ubicaciones'/.test(GEN), 'la regla es específica de ubicaciones');
ok(/clave == 'cuentas':\s*\n\s*patron = r'\[0-9\]\{7\}'/.test(GEN),
   'las cuentas siguen exigiendo 7 dígitos');

console.log('\n\u2022 El combo de ubicación deja elegir cualquier fila');
ok(/combos\.ubicacion = prepararCombo\('ubicacion', null, \{[\s\S]{0,200}limite: 200/.test(APP),
   'el tope de la lista es 200 (antes 60 y se cortaba el plan)');
const iFocus = APP.indexOf("entrada.addEventListener('focus'");
ok(iFocus > 0 && /valorCombo\(campo\) && String\(entrada\.value \|\| ''\)\.trim\(\)/.test(APP.slice(iFocus, iFocus + 400)),
   'al entrar al campo con un valor puesto se abre con el plan completo');
ok(/estado\.recienAbierto/.test(APP) && /estado\.tocado/.test(APP),
   'ese "mostrar todo" vale sólo para la primera pintada (al escribir vuelve a filtrar)');

console.log('\n\u2022 Lo compilado trae el plan completo');
ok(/S155/.test(BUILT) && /Sumaria No Aplica/.test(BUILT), 'index.html incluye las ubicaciones con S');
ok((BUILT.match(/"codigo": "S\d{3}"/g) || []).length >= 10, 'y están todas las Sxxx');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de ubicaciones: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
