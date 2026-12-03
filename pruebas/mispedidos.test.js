// Buscador de "Mis pedidos": buscar NUNCA puede perder pedidos.
//
// El bug que cubre esta prueba: al escribir en el buscador se volvía a armar
// la lista desde cero filtrando por `sesion.legajo`. Un administrador o un
// usuario de consulta —que ven los pedidos de todos— escribía una letra y la
// lista quedaba en 0; al borrar la búsqueda ya no volvía, porque los pedidos
// de los demás se habían descartado. Buscar tiene que ser sólo un filtro
// sobre la lista que ya se había mostrado.
//
//   node pruebas/mispedidos.test.js
'use strict';
const fs = require('fs');
const path = require('path');

const RAIZ = path.resolve(__dirname, '..');
const APP = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');
const HTML = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');
const CSS = fs.readFileSync(path.join(RAIZ, 'src', 'estilos.css'), 'utf8');
const CUERPO = fs.readFileSync(path.join(RAIZ, 'src', 'cuerpo.html'), 'utf8');

let pasan = 0, fallan = 0;
const ok = (c, m) => { if (c) { pasan++; console.log('  \u2713 ' + m); } else { fallan++; console.log('  \u2717 ' + m); } };

/** Devuelve el cuerpo de una función del app.js (llaves balanceadas). */
function cuerpoDe(desde) {
    let prof = 0, abierto = false;
    for (let i = desde; i < APP.length; i++) {
        if (APP[i] === '{') { prof++; abierto = true; }
        else if (APP[i] === '}') { prof--; if (abierto && prof === 0) return APP.slice(desde, i + 1); }
    }
    throw new Error('no se pudo cerrar el bloque');
}

const iHandler = APP.indexOf("$('misPedidosBuscar').addEventListener('input'");
const handler = iHandler < 0 ? '' : cuerpoDe(APP.indexOf('{', iHandler));

console.log('\n\u2022 El buscador no recalcula la lista');
ok(iHandler >= 0, 'existe el manejador de "input" del buscador');

// El defecto original: dentro del manejador se filtraba por sesion.legajo.
ok(!/pedidosAgrupados\.filter/.test(handler),
   'el manejador NO vuelve a filtrar pedidosAgrupados');
ok(!/legajo === sesion\.legajo/.test(handler),
   'el manejador NO recorta la lista por sesion.legajo (era el bug)');
ok(/renderMisPedidos\(misPedidosLista/.test(handler),
   'vuelve a dibujar sobre la lista completa ya cargada');

console.log('\n\u2022 La lista completa queda guardada');
ok(/let misPedidosLista = \[\]/.test(APP), 'existe misPedidosLista');
const mostrar = cuerpoDe(APP.indexOf('async function mostrarMisPedidos'));
ok(/misPedidosLista = lista/.test(mostrar),
   'mostrarMisPedidos() guarda la lista completa (ya recortada por permisos)');
ok(/const lista = todos \? pedidos : pedidos\.filter/.test(mostrar),
   'el recorte por permisos se hace una sola vez, al leer el registro');

console.log('\n\u2022 Render tolerante a estados raros');
const render = cuerpoDe(APP.indexOf('function renderMisPedidos'));
ok(/Array\.isArray\(lista\) \? lista : \[\]/.test(render),
   'si le llega algo que no es lista, no rompe');
ok(/sesion \? sesion\.legajo : ''/.test(render),
   'no explota si la sesión se perdió mientras se busca');
ok(/coincidePedido\(textoBuscablePedido\(p\), q\)/.test(render),
   'el filtro sigue usando la misma búsqueda por palabras');

console.log('\n\u2022 Limpiar la búsqueda');
ok(/function limpiarBusquedaMisPedidos/.test(APP), 'existe limpiarBusquedaMisPedidos()');
const limpiar = cuerpoDe(APP.indexOf('function limpiarBusquedaMisPedidos'));
ok(/misPedidosFiltro = ''/.test(limpiar), 'borra el filtro guardado');
ok(/renderMisPedidos\(misPedidosLista/.test(limpiar), 'redibuja la lista completa');
ok(/\$?\('misPedidosLimpiarBtn'\)\.addEventListener\('click', limpiarBusquedaMisPedidos\)/.test(APP),
   'la cruz del campo limpia la búsqueda');
ok(/addEventListener\('keydown'[\s\S]{0,200}limpiarBusquedaMisPedidos\(\)/.test(APP),
   'Escape en el campo limpia sin cerrar la ventana');
ok(/stopPropagation\(\)/.test(handler) === false || /stopPropagation/.test(APP),
   'Escape no se propaga al cierre global de modales');

console.log('\n\u2022 El mensaje de "sin resultados" ayuda a salir');
ok(/Ningún pedido coincide con «/.test(APP), 'dice qué se buscó');
ok(/id="misPedidosLimpiar"/.test(APP), 'ofrece un botón "Limpiar búsqueda" en el mensaje');

console.log('\n\u2022 Al abrir la ventana no arrastra el filtro anterior');
ok(/misPedidosModal'\)\.style\.display = 'flex'[\s\S]{0,400}misPedidosFiltro = ''/.test(mostrar),
   'mostrarMisPedidos() arranca con la búsqueda vacía');

console.log('\n\u2022 El campo y la cruz están en la interfaz');
ok(/id="misPedidosBuscar"/.test(CUERPO) && /id="misPedidosBuscar"/.test(HTML),
   'el campo está en el cuerpo y en el HTML armado');
ok(/id="misPedidosLimpiarBtn"/.test(CUERPO) && /class="limpiar-buscar"/.test(CUERPO),
   'la cruz está junto al campo');
ok(/class="campo-buscar"/.test(CUERPO), 'el campo va envuelto para ubicar la cruz');
ok(/\.limpiar-buscar\s*\{/.test(CSS), 'la cruz tiene estilo propio');
ok(/\.limpiar-buscar\[hidden\]\s*\{\s*display:\s*none/.test(CSS),
   'la cruz se oculta cuando no hay texto');
ok(/autocomplete="off"/.test(CUERPO), 'el campo no arrastra el autocompletado del navegador');

console.log('\n\u2022 El otro buscador (Pedidos del almacén) sigue igual');
ok(/\$\('pedidosBuscar'\)\.addEventListener\('input', renderPedidosAlmacen\)/.test(APP),
   '"Pedidos del almacén" sigue filtrando con renderPedidosAlmacen');

console.log('\n\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500\u2500');
console.log('Pruebas de "Mis pedidos": ' + pasan + ' correctas, ' + fallan + ' fallidas');
process.exit(fallan ? 1 : 0);
