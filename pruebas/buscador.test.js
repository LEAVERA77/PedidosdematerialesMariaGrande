// Buscador de pedidos: coincidencia por palabras, no por frase exacta.
// Extrae las funciones reales de src/app.js y las ejecuta.
//   node pruebas/buscador.test.js
'use strict';
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const RAIZ = path.resolve(__dirname, '..');
const N = require(path.join(RAIZ, 'src', 'nucleo.js'));
const FUENTE = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (cond, msj) => { if (cond) { pasan++; console.log('  \u2713 ' + msj); } else { fallan++; console.log('  \u2717 ' + msj); } };

/** Copia una función completa (con sus llaves balanceadas) del app.js. */
function extraer(nombre) {
    const inicio = FUENTE.indexOf('function ' + nombre);
    if (inicio < 0) throw new Error('no se encontró ' + nombre);
    let prof = 0, abierto = false;
    for (let i = inicio; i < FUENTE.length; i++) {
        if (FUENTE[i] === '{') { prof++; abierto = true; }
        else if (FUENTE[i] === '}') { prof--; if (abierto && prof === 0) return FUENTE.slice(inicio, i + 1); }
    }
    throw new Error('no se pudo cerrar ' + nombre);
}

const contexto = {
    Nucleo: N,
    normalizarTexto: N.normalizarTexto,
    nombreDeCuenta: (c) => ({ '1555111': 'EMPRESAS CONSTRUCTORAS', '5120100': 'MATERIALES' }[c] || ''),
    nombreDeUso: (c) => ({ '3401': 'MANTENIMIENTO DE REDES' }[c] || ''),
    nombreDeCentro: (c) => ({ '0642': 'ALMACEN MARIA GRANDE' }[c] || ''),
    nombreDeUbicacion: (c) => ({ '1551': 'S.E.T. MARIA GRANDE' }[c] || ''),
    console
};
contexto.globalThis = contexto;
vm.createContext(contexto);
['textoBuscablePedido', 'coincidePedido'].forEach((f) => vm.runInContext(extraer(f), contexto));
vm.runInContext('var __txt = textoBuscablePedido; var __coin = coincidePedido;', contexto);

const PEDIDO = {
    nro: 'P-20261130-123620-2696',
    fecha: '2026-11-30 12:36',
    legajo: '10246',
    empleado: 'VERA, LEANDRO FEDERICO',
    obra: '20P01M01',
    cuenta: '1555111',
    centroCosto: '0642',
    ubicacion: '1551',
    usoCodigo: '3401',
    imputacion: '1-E-1555111-0642-1551-3401-20P01M01',
    observaciones: 'Reposición de stock',
    estate: '', estado: 'PENDIENTE',
    entregadoPor: '',
    dispositivo: 'DV-ABC',
    detalle: [
        { matricula: '03290501023', descripcion: 'Abrazadera Ø 160 mm. para poste', um: 'Pieza', causa: '' },
        { matricula: '01511306473', descripcion: 'Aceite para transformador', um: 'Litro', causa: '' }
    ]
};

const texto = contexto.__txt(PEDIDO);
const busca = (q) => contexto.__coin(texto, q);

console.log('\n\u2022 El texto indexado incluye todo lo relevante');
ok(texto.indexOf('10246') >= 0, 'legajo');
ok(texto.indexOf('vera, leandro federico') >= 0, 'empleado');
ok(texto.indexOf('empresas constructoras') >= 0, 'NOMBRE de la cuenta (no solo el código)');
ok(texto.indexOf('almacen maria grande') >= 0, 'NOMBRE del centro de costo');
ok(texto.indexOf('s.e.t. maria grande') >= 0, 'NOMBRE de la localización');
ok(texto.indexOf('1551') >= 0, 'código de localización (antes faltaba)');
ok(texto.indexOf('abrazadera') >= 0, 'material del detalle');
ok(texto.indexOf('pieza') >= 0, 'unidad de medida del detalle');

console.log('\n\u2022 Una sola palabra');
[['VERA', 'empleado'], ['10246', 'legajo'], ['2696', 'número de pedido'],
 ['20P01M01', 'obra'], ['abrazadera', 'material'], ['0329', 'prefijo de matrícula'],
 ['aceite', 'otro material'], ['pendiente', 'estado'], ['empresas constructoras', 'nombre de la cuenta'],
 ['maria grande', 'localización por nombre']].forEach((par) => {
    ok(busca(par[0]), '"' + par[0] + '" encuentra por ' + par[1]);
});

console.log('\n\u2022 VARIAS palabras en cualquier orden (esto era lo que fallaba)');
ok(busca('vera 10246'), '"vera 10246" → antes NO encontraba nada');
ok(busca('10246 vera'), 'al revés también');
ok(busca('abrazadera 03290501023'), 'material + matrícula');
ok(busca('vera aceite'), 'empleado + material de otra línea');
ok(busca('20P01M01 vera 10246'), 'tres palabras');

console.log('\n\u2022 Mayúsculas, acentos y espacios de más');
ok(busca('VERA'), 'mayúsculas');
ok(busca('  vera  10246  '), 'espacios de más');
ok(busca('reposicion'), 'sin acento (el registro dice "Reposición")');
ok(busca('ABRAZADERA'), 'mayúsculas en el material');

console.log('\n\u2022 Prefijos parciales');
ok(busca('ver'), '"ver" (sin terminar)');
ok(busca('1024'), '"1024"');
ok(busca('abraz'), '"abraz"');

console.log('\n\u2022 Lo que NO debe encontrar');
ok(!busca('zzzz'), 'texto inexistente');
ok(!busca('vera 99999'), 'una palabra que no está invalida toda la búsqueda');
ok(!busca('gimenez'), 'otro empleado que no es el del pedido');

console.log('\n\u2022 Búsqueda vacía = todos los pedidos');
ok(busca('') === true, 'consulta vacía deja pasar el pedido');
ok(busca('   ') === true, 'solo espacios también');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas del buscador: ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
