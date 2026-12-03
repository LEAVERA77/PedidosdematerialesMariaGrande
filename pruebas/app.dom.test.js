/**
 * Pruebas de interfaz con jsdom (no se ejecutan en el sandbox de Arena, sí en una PC):
 *   npm install --no-save jsdom
 *   node pruebas/app.dom.test.js
 */
'use strict';
const fs = require('fs');
const path = require('path');
const { JSDOM } = require('jsdom');

const RAIZ = path.resolve(__dirname, '..');
let HTML = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');

// El entorno de prueba no descarga CDNs: se quitan los <script>/<link> externos.
HTML = HTML.replace(/<script src="https:\/\/[^"]+"><\/script>/g, '')
           .replace(/<link rel="stylesheet" href="https:\/\/[^"]+">/g, '');

const esperas = [];

/**
 * Excel de pedidos igual al real (19 columnas en "Pedidos", 12 en "Detalle").
 * Se usa para probar "Mis pedidos" sin tocar la red.
 */
function armarRegistroPrueba(XLSX) {
    const wb = XLSX.utils.book_new();
    const pedidos = [
        ['N° PEDIDO', 'FECHA', 'LEGAJO', 'EMPLEADO', 'CÓDIGO DE OBRA', 'CUENTA', 'CENTRO DE COSTO',
         'LOCALIZACIÓN', 'USO', 'IMPUTACIÓN', 'OBSERVACIONES', 'ESTADO', 'ÍTEMS', 'CANTIDAD PEDIDA',
         'CANTIDAD ENTREGADA', 'FECHA ENTREGA', 'ENTREGADO POR', 'DISPOSITIVO', 'HUELLA'],
        ['P-20261130-120000-7777', '2026-11-30 12:00', '11188', 'CIARROCA, ENZO SIMON', '26P01M01',
         '1555111', '0642', '3320', '3401', '1-E-1555111-0642-3320-3401-26P01M01', 'Pendiente de probar',
         'PENDIENTE', 1, 3, 0, '', '', 'DV-TEST', 'x'],
        ['P-20261129-090000-1111', '2026-11-29 09:00', '11188', 'CIARROCA, ENZO SIMON', '26P01M01',
         '1555111', '0642', '3320', '3401', '1-E-1555111-0642-3320-3401-26P01M01', 'Ya despachado',
         'ENTREGADO', 1, 2, 2, '2026-11-29 10:00', 'ECKERT · Leg. 11123', 'DV-TEST', 'x']
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(pedidos), 'Pedidos');
    const detalle = [
        ['N° PEDIDO', 'FECHA', 'LEGAJO', 'CÓDIGO DE OBRA', 'MATRÍCULA', 'DESCRIPCIÓN', 'UM',
         'CANTIDAD', 'CANTIDAD ENTREGADA', 'PENDIENTE', 'CAUSA', 'ESTADO'],
        ['P-20261130-120000-7777', '2026-11-30 12:00', '11188', '26P01M01', '01511306473',
         'Aceite para transformador', 'Litro', 3, 0, 3, '', 'PENDIENTE'],
        ['P-20261129-090000-1111', '2026-11-29 09:00', '11188', '26P01M01', '01511306473',
         'Aceite para transformador', 'Litro', 2, 2, 0, '', 'ENTREGADO']
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(detalle), 'Detalle');
    const empleados = [
        ['LEGAJO', 'NOMBRE', 'PIN', 'ACTIVO', 'PIN_SAL', 'PIN_HASH', 'NOTAS'],
        ['11188', 'CIARROCA, ENZO SIMON', '', 'SI', '', '', ''],
        ['10246', 'VERA, LEANDRO FEDERICO', '', 'SI', '', '', '']
    ];
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(empleados), 'Empleados');
    return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' })).buffer;
}
const dom = new JSDOM(HTML, {
    runScripts: 'dangerously',
    pretendToBeVisual: true,
    url: 'https://leavera77.github.io/PedidosdematerialesMariaGrande/',
    beforeParse(window) {
        // fetch simulado: imita al Web App de Apps Script (el backend real responde
        // JSON). Si no hay URL configurada, la app no llega a hacer el fetch.
        // Excel de pedidos que devuelve el "repositorio" simulado: un pedido
        // PENDIENTE del legajo 11188 y otro ENTREGADO del mismo legajo.
        window.__registroBytes = null;
        window.fetch = (url, opciones) => {
            const esExcel = /Pedidos_Maria_Grande\.xlsx/i.test(String(url));
            if (esExcel) {
                const bytes = window.__registroBytes;
                return Promise.resolve({
                    ok: !!bytes, status: bytes ? 200 : 404,
                    json: () => Promise.reject(new Error('no json')),
                    text: () => Promise.resolve(''),
                    arrayBuffer: () => Promise.resolve(bytes || new ArrayBuffer(0))
                });
            }
            let datos = {};
            try { datos = JSON.parse((opciones && opciones.body) || '{}'); } catch (e) { datos = {}; }
            window.__ultimaAccion = datos;
            const respuesta = datos.accion === 'login'
                ? { ok: false, motivo: 'metodo_no_soportado' }
                : { ok: true, registrado: true, nro_pedido: datos.nro_pedido || 'P-20261130-000000-0000' };
            return Promise.resolve({
                ok: true, status: 200,
                json: () => Promise.resolve(respuesta),
                text: () => Promise.resolve(JSON.stringify(respuesta)),
                arrayBuffer: () => Promise.resolve(new ArrayBuffer(0))
            });
        };
        // XLSX real (el repo ya lo usa para exportar): así el registro simulado
        // se puede leer de verdad al probar "Mis pedidos".
        try {
            window.XLSX = require(path.join(RAIZ, 'node_modules', 'xlsx'));
        } catch (e) {
            window.XLSX = undefined;
        }
        window.alert = () => {};
        window.confirm = () => true;
        window.print = () => {};
        window.TextEncoder = TextEncoder;
    }
});

const { window } = dom;
const { document } = window;
const $ = (id) => document.getElementById(id);
let pasadas = 0, falladas = 0;
const ok = (c, m) => { if (c) { pasadas++; return; } falladas++; console.error('  ✗ ' + m); };
const grupo = (n) => console.log('\n• ' + n);

function disparar(el, tipo) { el.dispatchEvent(new window.Event(tipo, { bubbles: true })); }
function escribir(el, valor) { el.value = valor; disparar(el, 'input'); }

setTimeout(() => {
    grupo('Estructura');
    ok(!!$('loginModal'), 'existe la pantalla de identificación');
    ok($('loginModal').style.display === 'flex', 'la identificación está abierta al iniciar');
    ok(!!$('codigoObra'), 'existe el campo Código de Obra');
    ok($('itemsContainer').querySelectorAll('.item-row').length === 1, 'arranca con una fila de material');
    ok($('enviarPedidoBtn').disabled === true, 'sin sesión no se puede enviar');
    ok($('addItemBtn').disabled === true, 'sin sesión no se pueden agregar materiales');
    ok($('codigoObra').disabled === true, 'sin sesión el Código de Obra está bloqueado');
    ok($('verPedidosBtn').style.display === 'none', 'el panel de administración está oculto para empleados');
    ok($('verDespachoBtn').style.display === 'none', 'el botón de despacho está oculto sin sesión');
    ok(!!$('remitoModal') && !!$('remitoContent'), 'existe la ventana de remito');
    ok(!!$('cuenta') && !!$('centroCosto') && !!$('usoCodigo'), 'existen Cuenta, Centro de costo y Uso');
    ok(!!$('cuentaLista') && !!$('centroCostoLista') && !!$('usoCodigoLista'), 'los tres tienen lista de búsqueda');
    ok(!!$('ubicacion'), 'existe Ubicación geográfica (opcional)');
    ok(!!window.CATALOGO_CUENTAS && window.CATALOGO_CUENTAS.length > 700,
       'el plan de cuentas viene embebido en el HTML');
    ok(!!window.CATALOGO_CENTROS && window.CATALOGO_CENTROS.length > 150,
       'el plan de centros de costo viene embebido');

    grupo('Índice de materiales (respaldo embebido, sin red)');
    const input = $('itemsContainer').querySelector('.material-input');
    escribir(input, 'aceite para trans');
    const box = $('itemsContainer').querySelector('.suggestions-box');
    ok(box.style.display === 'block', 'aparecen sugerencias al escribir');
    const items = box.querySelectorAll('.sug-item');
    ok(items.length > 0, 'hay al menos una sugerencia');
    const primero = items[0];
    ok(primero && primero.querySelector('.sug-matricula').textContent === '01511306473', 'la sugerencia muestra la matrícula 01511306473');
    ok(primero && /Litro/.test(primero.querySelector('.sug-um').textContent), 'la sugerencia muestra la UM (Litro)');

    // elegir con mousedown (igual que el navegador)
    const ev = new window.Event('mousedown', { bubbles: true });
    primero.dispatchEvent(ev);
    const fila = $('itemsContainer').querySelector('.item-row');
    ok(fila.querySelector('.material-matricula').value === '01511306473', 'al elegir se inserta la matrícula');
    ok(fila.querySelector('.unit-input').value === 'Litro', 'al elegir se completa la unidad de medida');
    ok(fila.querySelector('.material-input').value === 'Aceite para transformador', 'el nombre queda canónico');

    grupo('Búsqueda por matrícula parcial (0329...)');
    const inputMat = $('itemsContainer').querySelector('.material-input');
    escribir(inputMat, '0329');
    const boxMat = $('itemsContainer').querySelector('.suggestions-box');
    const sugsMat = boxMat.querySelectorAll('.sug-item');
    ok(sugsMat.length >= 20, 'con "0329" aparece todo el grupo de materiales (' + sugsMat.length + ')');
    ok(Array.prototype.every.call(sugsMat, function (n) {
        return n.querySelector('.sug-matricula').textContent.indexOf('0329') >= 0;
    }), 'todas las sugerencias contienen 0329');
    ok(/de \d+ materiales/.test(boxMat.querySelector('.sug-pie') ? boxMat.querySelector('.sug-pie').textContent : ''),
       'la lista avisa cuántos materiales coinciden en total');
    // "329" sin el cero del comienzo también encuentra el grupo
    escribir(inputMat, '329');
    const conCeros = Array.prototype.filter.call(
        $('itemsContainer').querySelectorAll('.sug-item'),
        function (n) { return n.querySelector('.sug-matricula').textContent.indexOf('0329') === 0; });
    ok(conCeros.length >= 20, 'escribiendo "329" también aparecen los que arrancan con 0329 (' + conCeros.length + ')');

    // Escribir en el buscador descarta la selección anterior: se vuelve a elegir
    // el material para que el resto de las pruebas siga con la fila cargada.
    escribir(inputMat, 'aceite para trans');
    $('itemsContainer').querySelector('.suggestions-box .sug-item')
        .dispatchEvent(new window.Event('mousedown', { bubbles: true }));
    ok($('itemsContainer').querySelector('.material-matricula').value === '01511306473',
       'después de buscar por prefijo se puede volver a elegir un material');

    grupo('Código de Obra');
    escribir($('codigoObra'), 'ab-12cd34x');
    ok($('codigoObra').value === 'AB12CD34', 'el código se normaliza a 8 alfanuméricos en mayúscula');
    ok($('obraHint').className.indexOf('ok') >= 0, 'el aviso marca el código como válido');
    escribir($('codigoObra'), 'ab-12');
    ok($('obraHint').className.indexOf('error') >= 0, 'un código corto se marca como inválido');

    grupo('Identificación (legajo)');
    escribir($('legajoInput'), '11188');
    $('loginForm').dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
    setTimeout(() => {
        ok($('pasoCrearPin').style.display === 'block', 'un legajo sin PIN pasa a crear el PIN');
        ok(/CIARROCA/.test($('crearNombre').textContent), 'muestra el nombre del empleado');

        // crear PIN
        escribir($('pinNuevo'), '1234');
        escribir($('pinNuevo2'), '1234');
        $('loginForm').dispatchEvent(new window.Event('submit', { bubbles: true, cancelable: true }));
        setTimeout(() => {
            grupo('Sesión');
            ok($('loginModal').style.display === 'none', 'la identificación se cierra (PIN local válido)');
            ok($('sessionBar').style.display === 'flex', 'aparece la barra de sesión');
            ok($('enviarPedidoBtn').disabled === false, 'con sesión se habilita Enviar pedido');
            ok($('codigoObra').disabled === false, 'con sesión se habilita el Código de Obra');
            ok($('verMisPedidosBtn').style.display === 'inline-flex', 'el empleado ve "Mis pedidos"');
            ok($('verPedidosBtn').style.display === 'none', 'el empleado NO ve el panel del almacén');

            grupo('Validación del pedido');
            escribir($('codigoObra'), 'OBRA2026');
            fila.querySelector('.qty-input').value = '3';
            // Sin cuenta/centro/uso/observaciones, el envío tiene que frenarse
            $('enviarPedidoBtn').click();
            setTimeout(() => {
                ok(/Cuenta/i.test($('toast').textContent), 'sin cuenta no deja enviar: "' + $('toast').textContent + '"');

                grupo('Imputación con nombre en el listbox');
                // La etiqueta debajo de cada combo muestra el nombre de lo elegido
                ok($('cuentaEtiqueta') && $('centroEtiqueta') && $('usoEtiqueta') && $('ubicacionEtiqueta'),
                   'cada imputación tiene su etiqueta de nombre');
                ok($('imputacionDesglose'), 'el recuadro de imputación tiene desglose por bloque');


                grupo('Imputación (cuenta + centro de costo + uso desde los planes)');
                // se escribe en los buscadores y se elige de la lista
                escribir($('cuenta'), '5120100');
                const liCuenta = $('cuentaLista').querySelector('li[data-i]');
                ok(!!liCuenta, 'el buscador de cuentas encuentra 5120100');
                liCuenta.dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                ok($('cuentaValor').value === '5120100', 'la cuenta elegida queda en el valor oculto');

                escribir($('centroCosto'), 'almacenes');
                const liCentro = $('centroCostoLista').querySelector('li[data-i]');
                ok(!!liCentro && /0253/.test(liCentro.textContent), 'el buscador de centros encuentra Almacenes (0253)');
                liCentro.dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                ok($('centroCostoValor').value === '0253', 'el centro de costo elegido queda en el valor oculto');

                escribir($('usoCodigo'), '3401');
                const liUso = $('usoCodigoLista').querySelector('li[data-i]');
                ok(!!liUso, 'el buscador de usos encuentra 3401');
                liUso.dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                ok($('usoCodigoValor').value === '3401', 'el uso elegido queda en el valor oculto');

                escribir($('ubicacion'), '3320');
                const liUbic = $('ubicacionLista').querySelector('li[data-i]');
                ok(!!liUbic, 'el buscador de localizaciones encuentra 3320');
                liUbic.dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                ok($('ubicacionValor').value === '3320', 'la localización elegida queda en el valor oculto');
                ok(/—/.test($('cuenta').value) && $('cuenta').value.length > 12,
                   'el campo de cuenta queda con "código — nombre": ' + $('cuenta').value.slice(0, 45));
                ok(/MATERIALES/i.test($('cuentaEtiqueta').textContent.toUpperCase()),
                   'la etiqueta de cuenta muestra el nombre del plan: ' + $('cuentaEtiqueta').textContent.trim());
                ok(/ALMACEN/i.test($('centroEtiqueta').textContent.toUpperCase()),
                   'la etiqueta del centro de costo muestra el nombre: ' + $('centroEtiqueta').textContent.trim());
                ok($('ubicacionEtiqueta').textContent.length > 10,
                   'la etiqueta de localización muestra a qué corresponde: ' + $('ubicacionEtiqueta').textContent.trim().slice(0,40));
                ok(/Cuenta/.test($('imputacionDesglose').textContent) &&
                   /Localización/.test($('imputacionDesglose').textContent),
                   'el desglose de la imputación lista cada bloque con su nombre');

                ok($('imputacionValor').textContent === '1-E-5120100-0253-3320-3401-OBRA2026',
                   'la imputación se arma en pantalla (5 bloques): ' + $('imputacionValor').textContent);
                escribir($('observacionesPedido'), 'Materiales para la obra');

                grupo('Validación: cantidad inválida');
                fila.querySelector('.qty-input').value = '0';
                $('enviarPedidoBtn').click();
                setTimeout(() => {
                    ok(/mayor que cero/.test($('toast').textContent), 'cantidad 0 se rechaza');

                    grupo('Ítems sin límite');
                    for (let i = 0; i < 24; i++) $('addItemBtn').click();
                    ok($('itemsContainer').querySelectorAll('.item-row').length === 25,
                       'se pueden agregar 25 filas (sin límite de 10)');
                    for (let i = 0; i < 22; i++) {
                        const q = $('itemsContainer').querySelectorAll('.remove-item');
                        q[q.length - 1].click();
                    }
                    ok($('itemsContainer').querySelectorAll('.item-row').length === 3,
                       'se pueden quitar filas hasta dejar 3');

                    grupo('Observaciones obligatorias');
                    ok(!!$('observacionesPedido'), 'existe el campo de observaciones del pedido');

                    grupo('Envío al backend (fetch simulado = Apps Script)');
                    // quedan 3 filas del bloque anterior: se dejan solo las que
                    // tengan material cargado (una) y se reapunta a ella
                    (function dejarUnaFila() {
                        const filas = Array.from($('itemsContainer').querySelectorAll('.item-row'));
                        filas.slice(1).forEach(function (f) {
                            const b = f.querySelector('.remove-item');
                            if (b) b.click();
                        });
                    })();
                    const filaEnvio = $('itemsContainer').querySelector('.item-row');
                    ok(!!filaEnvio, 'después de cada intento queda una fila lista para cargar');
                    escribir(filaEnvio.querySelector('.material-input'), 'aceite para trans');
                    const sug = filaEnvio.querySelector('.suggestions-box .sug-item');
                    if (sug) sug.dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                    filaEnvio.querySelector('.qty-input').value = '3';
                    escribir($('codigoObra'), 'OBRA2026');
                    escribir($('cuenta'), '5120100');
                    $('cuentaLista').querySelector('li[data-i]').dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                    escribir($('centroCosto'), 'almacenes');
                    $('centroCostoLista').querySelector('li[data-i]').dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                    escribir($('usoCodigo'), '3401');
                    $('usoCodigoLista').querySelector('li[data-i]').dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                    escribir($('ubicacion'), '3320');
                    $('ubicacionLista').querySelector('li[data-i]').dispatchEvent(new window.Event('mousedown', { bubbles: true }));
                    escribir($('observacionesPedido'), 'Materiales para la obra');
                    $('enviarPedidoBtn').click();
                    setTimeout(() => {
                        const t1 = $('toast').textContent;
                        ok(/enviado al almacén/i.test(t1),
                           'con el backend configurado el pedido se envía: "' + t1 + '"');
                        ok($('imputacionValor').textContent.indexOf('OBRA2026') < 0,
                           'al enviarse el pedido la imputación se limpia: ' + $('imputacionValor').textContent.trim());
                        ok(!$('cuentaValor').value, 'la cuenta queda vacía después del envío');

                        grupo('Sin backend configurado');
                        // se borra la URL guardada y se apunta a un equipo sin /exec
                        try { window.localStorage.removeItem('pedidos_mg_backend_v1'); } catch (e) { /* nada */ }
                        const guardada = window.CONFIG_URL_PRUEBA;
                        $('enviarPedidoBtn').click();
                        setTimeout(() => {
                            const t = $('toast').textContent;
                            ok(/Código de Obra|backend|Ayuda/i.test(t),
                               'sin backend (o sin datos) el envío no pasa en silencio: "' + t + '"');

                            grupo('Mis pedidos: el creador borra los pendientes');
                            (function () {
                                const XLSXw = window.XLSX;
                                if (!XLSXw) {
                                    ok(false, 'XLSX no disponible: no se pudo preparar el registro simulado');
                                    return;
                                }
                                window.__registroBytes = armarRegistroPrueba(XLSXw);
                                window.__ultimaAccion = null;

                                // se abre "Mis pedidos" con el registro simulado
                                $('verMisPedidosBtn').click();
                                setTimeout(function () {
                                    const body = $('misPedidosBody');
                                    const tarjetas = body.querySelectorAll('.pedido-card');
                                    ok(tarjetas.length === 2, 'aparecen los dos pedidos del legajo 11188 (' + tarjetas.length + ')');

                                    const botonesBorrar = body.querySelectorAll('[data-borrar]');
                                    ok(botonesBorrar.length === 1,
                                       'solo el pedido PENDIENTE ofrece borrar (' + botonesBorrar.length + ' botón)');
                                    ok(botonesBorrar[0] && botonesBorrar[0].dataset.borrar === 'P-20261130-120000-7777',
                                       'el botón apunta al pedido pendiente propio');
                                    ok(/Borrar pedido/i.test(botonesBorrar[0].textContent),
                                       'el botón dice "Borrar pedido"');
                                    ok(body.querySelectorAll('[data-anular]').length === 0,
                                       'en "Mis pedidos" no aparece el "Anular" del almacén');
                                    ok(body.querySelectorAll('[data-entregar]').length === 0,
                                       'el solicitante no puede marcar entregado');
                                    ok(body.querySelectorAll('[data-remito]').length === 2,
                                       'los dos pedidos permiten imprimir el remito');

                                    // al pedido ENTREGADO no se le ofrece borrar
                                    const entregado = Array.prototype.find.call(tarjetas, function (t) {
                                        return /1111/.test(t.querySelector('.id').textContent);
                                    });
                                    ok(entregado && !entregado.querySelector('[data-borrar]'),
                                       'el pedido ya entregado no se puede borrar');

                                    // se borra el pendiente: prompt -> motivo vacío
                                    window.prompt = function () { return ''; };
                                    botonesBorrar[0].click();
                                    setTimeout(function () {
                                        const env = window.__ultimaAccion || {};
                                        ok(env.accion === 'pedido_anular', 'manda la acción pedido_anular');
                                        ok(env.legajo === '11188' && env.legajo_pedido === '11188',
                                           'manda el legajo del creador y el del pedido');
                                        ok(env.nro_pedido === 'P-20261130-120000-7777', 'manda el número correcto');
                                        ok(/borrado/i.test($('toast').textContent),
                                           'confirma el borrado: "' + $('toast').textContent + '"');

                                        grupo('Mis pedidos: cancelar no borra');
                                        window.prompt = function () { return null; };   // cancelar
                                        window.__ultimaAccion = null;
                                        $('verMisPedidosBtn').click();
                                        setTimeout(function () {
                                            const otro = $('misPedidosBody').querySelector('[data-borrar]');
                                            if (otro) otro.click();
                                            setTimeout(function () {
                                                ok(window.__ultimaAccion === null,
                                                   'si se cancela el diálogo no se manda nada al backend');

                                                grupo('Buscador del panel del almacén');
                                                // El legajo de prueba (11188) no es administrador, así que
                                                // se prueba el filtro por la función de "Mis pedidos", que
                                                // usa el mismo coincidePedido() y textoBuscablePedido().
                                                // OJO: antes esta prueba buscaba "vera" (que NO está en sus
                                                // pedidos) y se conformaba con 0 resultados; así nunca
                                                // detectó que la lista se perdía al filtrar. Ahora se busca
                                                // algo que SÍ está y se verifica que la lista vuelva entera.
                                                $('misPedidosModal').style.display = 'none';
                                                const escribirBuscar = function (valor) {
                                                    $('misPedidosBuscar').value = valor;
                                                    $('misPedidosBuscar').dispatchEvent(new window.Event('input', { bubbles: true }));
                                                };
                                                escribirBuscar('aceite');
                                                setTimeout(function () {
                                                    const conAceite = $('misPedidosBody').querySelectorAll('.pedido-card');
                                                    ok(conAceite.length === 2,
                                                       'buscar "aceite" (material de los dos pedidos) los sigue mostrando (' +
                                                       conAceite.length + ')');

                                                    escribirBuscar('zzzz');
                                                    setTimeout(function () {
                                                        const vacio = $('misPedidosBody').textContent;
                                                        ok(/Ningún pedido coincide/i.test(vacio),
                                                           'una búsqueda sin resultados avisa: "' +
                                                           vacio.trim().slice(0, 50) + '"');
                                                        ok(/«zzzz»/.test(vacio),
                                                           'el aviso dice qué se buscó');
                                                        ok(!/no existe|error|undefined/i.test(vacio),
                                                           'el mensaje de vacío es claro, sin errores');

                                                        escribirBuscar('');
                                                        setTimeout(function () {
                                                            const tarjetasOtraVez = $('misPedidosBody').querySelectorAll('.pedido-card');
                                                            ok(tarjetasOtraVez.length === 2,
                                                               'al borrar la búsqueda vuelven los dos pedidos (' + tarjetasOtraVez.length + ')');

                                                            // La cruz del campo también tiene que restaurar la lista.
                                                            escribirBuscar('aceite');
                                                            $('misPedidosLimpiarBtn').click();
                                                            setTimeout(function () {
                                                                ok($('misPedidosBody').querySelectorAll('.pedido-card').length === 2,
                                                                   'la cruz de limpiar restaura la lista completa');
                                                                ok($('misPedidosBuscar').value === '',
                                                                   'la cruz deja el campo vacío');

                                                                console.log('\n──────────────────────────────────────────');
                                                                console.log('Pruebas DOM: ' + pasadas + ' correctas, ' + falladas + ' fallidas');
                                                                if (falladas) process.exit(1);
                                                                console.log('✅ Todo OK');
                                                            }, 300);
                                                        }, 300);
                                                    }, 300);
                                                }, 300);

                                            }, 300);
                                        }, 500);
                                    }, 500);
                                }, 600);
                            })();

                            console.log('---');
                        }, 300);
                    }, 400);
                }, 400);       // envío ok
            }, 200);
        }, 400);
    }, 400);
}, 600);
