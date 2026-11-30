/**
 * Pruebas del núcleo de búsqueda y validaciones (sin dependencias).
 * Uso:  node pruebas/nucleo.test.js
 */
'use strict';
const fs = require('fs');
const path = require('path');

const RAIZ = path.resolve(__dirname, '..');

// Planes oficiales (src/catalogos.js) → globalThis, igual que en el navegador.
const sandboxPlan = {};
new Function('window', fs.readFileSync(path.join(RAIZ, 'src', 'catalogos.js'), 'utf8'))(sandboxPlan);
globalThis.CATALOGO_CUENTAS = sandboxPlan.CATALOGO_CUENTAS;
globalThis.CATALOGO_CENTROS = sandboxPlan.CATALOGO_CENTROS;
globalThis.CATALOGO_USOS = sandboxPlan.CATALOGO_USOS;
globalThis.CATALOGO_UBICACIONES = sandboxPlan.CATALOGO_UBICACIONES;

const N = require(path.join(RAIZ, 'src', 'nucleo.js'));

// ---------------------------------------------------------------------------
// Carga del maestro embebido (window.MAESTRO_EMBEBIDO_RAW)
// ---------------------------------------------------------------------------
const sandbox = { window: {} };
const fuenteMaestro = fs.readFileSync(path.join(RAIZ, 'src', 'maestro.js'), 'utf8');
new Function('window', fuenteMaestro)(sandbox.window);
const filas = N.parsearMaestroEmbebido(sandbox.window.MAESTRO_EMBEBIDO_RAW);
const INDICE = N.construirIndice(filas);

let pasadas = 0;
let falladas = 0;

function ok(condicion, mensaje) {
    if (condicion) { pasadas++; return; }
    falladas++;
    console.error('  ✗ ' + mensaje);
}

function igual(actual, esperado, mensaje) {
    if (JSON.stringify(actual) === JSON.stringify(esperado)) { pasadas++; return; }
    falladas++;
    console.error('  ✗ ' + mensaje + '\n      esperado: ' + JSON.stringify(esperado) + '\n      recibido: ' + JSON.stringify(actual));
}

function contiene(lista, predicado, mensaje) {
    if (lista.some(predicado)) { pasadas++; return; }
    falladas++;
    console.error('  ✗ ' + mensaje);
}

function grupo(nombre) { console.log('\n• ' + nombre); }

// ---------------------------------------------------------------------------
grupo('Maestro embebido');
igual(filas.length, 2264, 'el maestro embebido tiene 2264 materiales');
igual(INDICE.length, 2264, 'el índice incluye las 2264 filas (las 2 descripciones repetidas tienen matrículas distintas)');
ok(INDICE.every(m => /^[0-9A-Z]{10,11}$/.test(m.matricula)), 'todas las matrículas son alfanuméricas de 10-11 caracteres');
ok(INDICE.every(m => m.um && m.descripcion), 'todos los materiales tienen UM y descripción');

// ---------------------------------------------------------------------------
grupo('Normalización');
igual(N.normalizarTexto('  Unión   Cu  '), 'union cu', 'normalizarTexto quita acentos y espacios');
igual(N.normalizarTexto('Gránulos Absorbentes'), 'granulos absorbentes', 'normalizarTexto quita tildes');
igual(N.normalizarMatricula(' 01511-306.473 '), '01511306473', 'normalizarMatricula limpia signos');
igual(N.normalizarObra('ab-12 cd34'), 'AB12CD34', 'normalizarObra deja 8 alfanuméricos en mayúscula');
igual(N.normalizarObra('ABCD1234567'), 'ABCD1234', 'normalizarObra corta a 8');

// ---------------------------------------------------------------------------
grupo('Código de Obra (8 caracteres alfanuméricos)');
igual(N.validarObra('').ok, false, 'vacío no es válido');
igual(N.validarObra('ABC123').ok, false, '6 caracteres no es válido');
igual(N.validarObra('ABC1234').ok, false, '7 caracteres no es válido');
igual(N.validarObra('ABC12345').ok, true, '8 caracteres válido');
igual(N.validarObra('Obra 2026').ok, true, '"Obra 2026" queda como "OBRA2026" (8 alfanuméricos) → válido');
igual(N.validarObra('Obra 20260').valor, 'OBRA2026', '"Obra 20260" se corta a OBRA2026');
igual(N.validarObra('OBRA2026').ok, true, '"OBRA2026" válido');
igual(N.validarObra('A1B2C3D4').ok, true, 'alfanumérico mixto válido');
igual(N.validarObra('A1B2C3D4X').valor, 'A1B2C3D4', 'se corta a 8 caracteres');

// ---------------------------------------------------------------------------
grupo('Búsqueda por nombre');
{
    const r = N.buscarEnIndice(INDICE, 'aceite para transformador');
    ok(r.length > 0, 'encuentra "aceite para transformador"');
    igual(r[0].matricula, '01511306473', 'el primero es el aceite (matrícula exacta)');
    igual(r[0].um, 'Litro', 'la UM del aceite es Litro');
}
{
    const r = N.buscarEnIndice(INDICE, 'granulos');
    ok(r.length > 0, '"granulos" (sin tilde) encuentra resultados');
    contiene(r, m => m.matricula === '01531010028', '"granulos" encuentra "Gránulos absorbentes"');
}
{
    const r = N.buscarEnIndice(INDICE, 'union');
    ok(r.length > 0, '"union" (sin tilde) encuentra "Unión"');
    contiene(r, m => /uni[oó]n/i.test(m.descripcion), 'alguna descripción tiene Unión');
}
{
    const r = N.buscarEnIndice(INDICE, 'medidor monofasico');
    ok(r.length > 0, '"medidor monofasico" encuentra resultados sin importar acentos');
    ok(r.every(m => /medidor/i.test(m.descripcion)), 'todos los resultados contienen "medidor"');
}
{
    const r = N.buscarEnIndice(INDICE, 'transfor');
    ok(r.length > 0, 'búsqueda parcial "transfor" funciona');
    ok(r.slice(0, 3).every(m => /transfor/i.test(m.descripcion)), 'los primeros resultados son transformadores');
}
{
    const r = N.buscarEnIndice(INDICE, 'cable');
    ok(r.length > 0, '"cable" devuelve resultados');
    ok(r.length <= 12, 'la búsqueda se limita a 12 sugerencias');
}

// ---------------------------------------------------------------------------
grupo('Búsqueda por matrícula');
{
    const r = N.buscarEnIndice(INDICE, '01511306473');
    igual(r[0] && r[0].matricula, '01511306473', 'matrícula completa devuelve ese material primero');
    igual(r[0].descripcion, 'Aceite para transformador', 'la descripción es la correcta');
}
{
    const r = N.buscarEnIndice(INDICE, '0153101');
    ok(r.length > 0, 'prefijo de matrícula encuentra resultados');
    ok(r.every(m => m.matricula.startsWith('0153101')), 'todos los resultados empiezan con el prefijo');
}
{
    const r = N.buscarEnIndice(INDICE, '0000000');
    igual(r.length, 0, 'un número inexistente no devuelve resultados');
}
// ---- Prefijo parcial: el almacenista escribe solo los primeros dígitos ----
{
    const r = N.buscarEnIndice(INDICE, '0329', 500);
    ok(r.length >= 50, 'la matrícula parcial "0329" devuelve todo el grupo (' + r.length + ')');
    igual(r[0].matricula, '03290501023', 'el primero del grupo va arriba');
    // Los que empiezan con 0329 van primero; después pueden aparecer los que
    // mencionan ese número en la descripción ("lo reemplaza la 03292504026").
    const prefijo = r.filter(m => m.matricula.startsWith('0329'));
    const otros = r.filter(m => !m.matricula.startsWith('0329'));
    ok(prefijo.length >= 50, 'al menos 50 materiales arrancan con 0329 (' + prefijo.length + ')');
    ok(otros.length === 0 || r.indexOf(otros[0]) > r.indexOf(prefijo[prefijo.length - 1]),
        'los que solo mencionan el número en la descripción van después');
}
{
    // "329" sin el cero del comienzo también encuentra "0329…"
    const r = N.buscarEnIndice(INDICE, '329', 500);
    ok(r.some(m => m.matricula.startsWith('0329')), '"329" encuentra las matrículas que arrancan con 0329');
}
{
    // Dos dígitos ya buscan: es lo que se tipea antes de que aparezca la lista
    const r = N.buscarEnIndice(INDICE, '03', 500);
    ok(r.length > 0, 'dos dígitos ya devuelven resultados');
    ok(r.every(m => m.matricula.indexOf('03') >= 0), 'todos contienen lo tipeado');
}
{
    // buscarPorMatricula completa sola solo cuando el prefijo es único
    igual((N.buscarPorMatricula(INDICE, '0151130647') || {}).matricula, '01511306473',
        'un prefijo único completa la matrícula sola');
    igual(N.buscarPorMatricula(INDICE, '0329'), null,
        'un prefijo ambiguo NO elige solo: obliga a seleccionar de la lista');
}

// ---------------------------------------------------------------------------
grupo('Tolerancia a errores de tipeo');
{
    const r = N.buscarEnIndice(INDICE, 'trasnformador');
    ok(r.length > 0, '"trasnformador" (error de tipeo) encuentra resultados');
    contiene(r, m => /transformador/i.test(m.descripcion), 'encuentra transformador');
}
{
    const r = N.buscarEnIndice(INDICE, 'medidor monofascio');
    ok(r.length > 0, '"medidor monofascio" (error) encuentra resultados');
}
{
    const r = N.buscarEnIndice(INDICE, 'zzzzqqq');
    igual(r.length, 0, 'un texto sin sentido no devuelve resultados');
}

// ---------------------------------------------------------------------------
grupo('Exactos y cantidades');
{
    const m = N.buscarExacto(INDICE, 'ACEITE PARA TRANSFORMADOR');
    ok(m && m.matricula === '01511306473', 'buscarExacto ignora mayúsculas');
    const p = N.buscarPorMatricula(INDICE, '015-113-06473');
    ok(p && p.descripcion === 'Aceite para transformador', 'buscarPorMatricula limpia signos');
}
igual(N.validarCantidad('5'), null, 'cantidad 5 válida');
igual(N.validarCantidad('2,5'), null, 'cantidad 2,5 válida');
igual(N.validarCantidad('0'), 'La cantidad tiene que ser mayor que cero.', 'cantidad 0 rechazada');
igual(N.validarCantidad('-3'), 'La cantidad tiene que ser un número positivo.', 'cantidad negativa rechazada');
igual(N.validarCantidad(''), 'Ingresá la cantidad.', 'cantidad vacía rechazada');
igual(N.validarCantidad('abc'), 'La cantidad tiene que ser un número positivo.', 'cantidad no numérica rechazada');
igual(N.formatearCantidad(2.5), '2,5', 'formatearCantidad usa coma decimal');
igual(N.formatearCantidad(10), '10', 'formatearCantidad entera');


// ---------------------------------------------------------------------------
grupo('Planes oficiales de imputación (Excel del repositorio)');
{
    const cuentas = N.catalogoCuentas();
    const centros = N.catalogoCentros();
    const usos = N.catalogoUsos();
    const ubicaciones = N.catalogoUbicaciones();
    ok(cuentas.length > 700, 'el plan de cuentas trae las cuentas reales (' + cuentas.length + ')');
    ok(centros.length > 150, 'el plan de centros de costo trae los centros reales (' + centros.length + ')');
    ok(usos.length > 350, 'el plan de usos trae los usos reales (' + usos.length + ')');
    ok(ubicaciones.length > 100, 'el plan de ubicaciones trae las ubicaciones (' + ubicaciones.length + ')');

    // las cuentas que pidió el usuario están y son de 7 dígitos
    ['5120100', '1555111', '1550341', '1550312', '5120400'].forEach(function (c) {
        ok(cuentas.some(function (x) { return x.codigo === c; }), 'la cuenta ' + c + ' está en el plan');
    });
    ok(cuentas.every(function (c) { return /^[0-9]{1,7}$/.test(c.codigo); }),
       'todas las cuentas son numéricas');
    // los usos que pidió el usuario están
    ['3401', '3403', '3404', '3751', '3701', '3301', '3201'].forEach(function (u) {
        ok(usos.some(function (x) { return x.codigo === u; }), 'el uso ' + u + ' está en el plan');
    });
    ok(centros.some(function (c) { return c.codigo === '0253' && c.nombre === 'Almacenes'; }),
       'el centro 0253 es Almacenes');
    ok(ubicaciones.some(function (u) { return u.codigo === '3320'; }),
       'la ubicación 3320 (S.E.T. María Grande) está en el plan');
}

grupo('Validación contra el plan (cuenta, centro de costo y uso)');
{
    const cuentas = N.catalogoCuentas();
    const centros = N.catalogoCentros();
    const usos = N.catalogoUsos();

    ok(N.validarCuenta('5120100', cuentas).ok === true, '5120100 es una cuenta válida');
    ok(N.validarCuenta('9999998', cuentas).ok === false, 'una cuenta que no está en el plan se rechaza');
    ok(N.validarCuenta('', cuentas).ok === false, 'la cuenta vacía se rechaza');

    ok(N.validarCentroCosto('0253', centros).ok === true, 'el centro 0253 es válido');
    ok(N.validarCentroCosto('4501', centros).ok === false, 'el centro 4501 (inventado) se rechaza');
    ok(N.validarCentroCosto('', centros).ok === false, 'el centro vacío se rechaza');

    ok(N.validarUso('3401', usos).ok === true, 'el uso 3401 es válido');
    ok(N.validarUso('9999', usos).ok === false, 'un uso que no está en el plan se rechaza');
}

grupo('Imputación contable (1-E-cuenta-centro-localización-uso-código)');
{
    ok(N.armarImputacion('1555111', '0642', '3320', '3401', '26P01M01') === '1-E-1555111-0642-3320-3401-26P01M01',
       'arma la imputación de 5 bloques con el formato fijo');
    ok(N.armarImputacion('1555111', '0262', '1550', '3301', '00000000') === '1-E-1555111-0262-1550-3301-00000000',
       'funciona con el código de mantenimiento 00000000');
    ok(N.armarImputacion('5120100', '', '3320', '3401', '26P02M01') === '', 'sin centro de costo no arma la imputación');
    ok(N.armarImputacion('5120100', '0253', '', '3401', '26P02M01') === '', 'sin localización no arma la imputación');
    ok(N.armarImputacion('', '0253', '3320', '3401', '26P02M01') === '', 'sin cuenta no arma la imputación');
    ok(N.armarImputacion('5120100', '0253', '3320', '3401', '26P02').length > 0,
       'con un código corto igual arma (la longitud la controla validarObra)');
    ok(/^1-E-[0-9]{7}-[0-9A-Z]{4}-[0-9A-Z]{4}-[0-9]{4,5}-[0-9A-Z]{8}$/.test(
        N.armarImputacion('5120400', '0254', '3348', '3404', '26P03M01')),
       'la imputación respeta el patrón 1-E-00000000-0000-0000-0000-00000000');

    const partes = N.partesImputacion('1-E-1555111-0642-3320-3401-26P01M01');
    ok(partes && partes.cuenta === '1555111' && partes.centroCosto === '0642'
        && partes.ubicacion === '3320' && partes.uso === '3401' && partes.obra === '26P01M01',
       'desglosa correctamente los cinco bloques');
    ok(N.partesImputacion('1-E-1555111-0642-3401-26P01M01') === null,
       'el formato viejo de 4 bloques ya no es válido');

    ok(N.validarUbicacion('3320', N.catalogoUbicaciones()).ok === true, 'la localización 3320 es válida');
    ok(N.validarUbicacion('', N.catalogoUbicaciones()).ok === false, 'la localización vacía se rechaza');
    ok(N.validarUbicacion('9999', N.catalogoUbicaciones()).ok === false,
       'una localización que no está en el plan se rechaza');

    // el plan se puede ampliar sin perder lo que ya tenía
    const ampliado = N.normalizarCuentas(N.catalogoCuentas().concat([{ codigo: '1555200', nombre: 'Herramientas' }]), 0);
    ok(ampliado.some(function (c) { return c.codigo === '1555200'; }), 'se puede sumar una cuenta nueva');
}

// ---------------------------------------------------------------------------
grupo('Desempeño del índice');
{
    const t0 = Date.now();
    for (let i = 0; i < 200; i++) N.buscarEnIndice(INDICE, 'medidor');
    const ms = (Date.now() - t0) / 200;
    ok(ms < 25, 'búsqueda promedio < 25 ms (fue ' + ms.toFixed(1) + ' ms)');
    console.log('    búsqueda promedio: ' + ms.toFixed(1) + ' ms sobre ' + INDICE.length + ' materiales');
}

// ---------------------------------------------------------------------------
console.log('\n──────────────────────────────────────────');
console.log('Pruebas: ' + pasadas + ' correctas, ' + falladas + ' fallidas');
if (falladas > 0) process.exit(1);
console.log('✅ Todo OK');
