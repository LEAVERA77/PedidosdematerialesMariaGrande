/**
 * ENERSA · Pedido de Materiales · Almacén María Grande
 * NÚCLEO — lógica pura, sin DOM. Se usa en el navegador (index.html) y en las pruebas.
 * ---------------------------------------------------------------------------
 * - normalización de textos (sin acentos, sin mayúsculas, sin signos)
 * - construcción del ÍNDICE de materiales (matrícula + descripción + UM)
 * - búsqueda tolerante por nombre, palabras y matrícula
 * - validaciones (Código de Obra de 8 caracteres, cantidades)
 */
(function (global) {
    'use strict';

    /**
     * Normaliza para comparar: sin acentos, sin mayúsculas, espacios simples.
     * "Unión" → "union" · "  Gránulos   absorbentes " → "granulos absorbentes"
     */
    function normalizarTexto(t) {
        return String(t === undefined || t === null ? '' : t)
            .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
            .replace(/\s+/g, ' ').trim().toLowerCase();
    }

    /** Clave de búsqueda: normaliza y cambia todo lo que no sea letra/número por espacio. */
    function palabrasClave(t) {
        return normalizarTexto(t).replace(/[^a-z0-9]+/g, ' ').replace(/\s+/g, ' ').trim();
    }

    /** Matrícula en formato canónico: solo letras y números, sin espacios. */
    function normalizarMatricula(m) {
        return String(m === undefined || m === null ? '' : m).replace(/[^0-9A-Za-z]/g, '').toUpperCase();
    }

    /** Legajo: solo letras y números, en mayúscula. */
    function normalizarLegajo(v) {
        return String(v === undefined || v === null ? '' : v).replace(/[^0-9A-Za-z]/g, '').toUpperCase();
    }

    /** Código de Obra: 8 caracteres alfanuméricos, en mayúscula. */
    function normalizarObra(v) {
        return String(v === undefined || v === null ? '' : v).replace(/[^0-9A-Za-z]/g, '').toUpperCase().slice(0, 8);
    }

    /**
     * Valida el Código de Obra.
     * @returns {{ok:boolean, valor:string, mensaje:string}}
     */
    function validarObra(valor) {
        const v = normalizarObra(valor);
        if (!v) return { ok: false, valor: v, mensaje: 'El Código de Obra es obligatorio.' };
        if (v.length < 8) return { ok: false, valor: v, mensaje: 'Faltan ' + (8 - v.length) + ' carácter(es): el código debe tener 8.' };
        if (!/^[A-Z0-9]{8}$/.test(v)) return { ok: false, valor: v, mensaje: 'El Código de Obra debe tener 8 caracteres alfanuméricos, sin separadores (ej.: 26P02M01 o 00000000).' };
        return { ok: true, valor: v, mensaje: 'Código de Obra válido.' };
    }

    // =====================================================================
    // PLANES OFICIALES DE IMPUTACIÓN
    // =====================================================================
    // Los catálogos completos vienen en src/catalogos.js (generado desde los
    // cuatro Excel oficiales del repositorio). Si ese archivo no está cargado
    // (por ejemplo en las pruebas de Node), quedan estos juegos mínimos.
    const CUENTAS_DEFECTO = [
        { codigo: '5120100', nombre: 'Materiales' },
        { codigo: '1555111', nombre: 'Materiales' },
        { codigo: '1550341', nombre: 'Transform.De Distribucion' },
        { codigo: '1550312', nombre: 'Transformadores En Reserva' },
        { codigo: '5120400', nombre: 'Materiales de Seguridad' }
    ];

    const CENTROS_DEFECTO = [
        { codigo: '0000', nombre: 'No Aplicable' },
        { codigo: '0253', nombre: 'Almacenes' },
        { codigo: '0254', nombre: 'Suministros' },
        { codigo: '0262', nombre: 'Suministros' },
        { codigo: '0263', nombre: 'Planificación y Gestión de Materiales' }
    ];

    const USOS_DEFECTO = [
        { codigo: '3401', nombre: 'Redes 0,380/0,220 kV Obras y Depreciaciones' },
        { codigo: '3403', nombre: 'Redes 0,380/0,220 kV Mantenimiento Preventivo' },
        { codigo: '3404', nombre: 'Redes 0,380/0,220 kV Mantenimiento Correctivo' },
        { codigo: '3751', nombre: 'S.E.T.D. 13,2/BT - 7,62/BT Obras y Depreciaciones' },
        { codigo: '3701', nombre: 'S.E.T.D. 33/BT - 19,05/BT Obras y Depreciaciones' },
        { codigo: '3301', nombre: 'Líneas 13,2/7,62 kV Obras y Depreciaciones' },
        { codigo: '3201', nombre: 'Líneas 33/19,05 kV Obras y Depreciaciones' }
    ];

    const UBICACIONES_DEFECTO = [
        { codigo: '0000', nombre: 'No Aplicable' },
        { codigo: '1550', nombre: 'Distrito María Grande' },
        { codigo: '1551', nombre: 'Area María Grande' },
        { codigo: '3320', nombre: 'S.E.T.María Grande' }
    ];

    /**
     * Toma los planes embebidos (src/catalogos.js) o, si no están, los de respaldo.
     * En Node el archivo catalogos.js se carga antes que el núcleo y deja las
     * listas en globalThis; en el HTML queda como variable global de la página.
     */
    function planEmbebido(nombreGlobal, respaldo) {
        const g = (typeof globalThis !== 'undefined' ? globalThis : {});
        if (Array.isArray(g[nombreGlobal]) && g[nombreGlobal].length) return g[nombreGlobal];
        try {
            if (typeof eval === 'function') {
                const lista = eval(nombreGlobal);
                if (Array.isArray(lista) && lista.length) return lista;
            }
        } catch (e) { /* no está cargado */ }
        return respaldo;
    }

    function catalogoCuentas() {
        return normalizarCuentas(planEmbebido('CATALOGO_CUENTAS', CUENTAS_DEFECTO), 7);
    }

    function catalogoCentros() {
        return normalizarCentros(planEmbebido('CATALOGO_CENTROS', CENTROS_DEFECTO));
    }

    function catalogoUsos() {
        return normalizarUsos(planEmbebido('CATALOGO_USOS', USOS_DEFECTO));
    }

    function catalogoUbicaciones() {
        return normalizarCentros(planEmbebido('CATALOGO_UBICACIONES', UBICACIONES_DEFECTO));
    }

    /**
     * Filtra y ordena por código un catálogo de códigos + nombre.
     * `largo` es la cantidad de dígitos del código (0 = cualquiera entre 1 y 12).
     * Se descartan los registros marcados como inactivos en el plan oficial.
     */
    function normalizarCatalogo(lista, largo) {
        const salida = [];
        const vistos = new Set();
        (Array.isArray(lista) ? lista : []).forEach(function (c) {
            if (!c || c.activo === false) return;
            const codigo = String(c.codigo === undefined ? (c.cod || '') : c.codigo).replace(/[^0-9A-Za-z]/g, '').toUpperCase();
            const nombre = String(c.nombre || c.descripcion || '').replace(/\s+/g, ' ').trim();
            if (!codigo || !nombre || vistos.has(codigo)) return;
            if (largo && codigo.length !== largo) return;
            if (!largo && (codigo.length < 1 || codigo.length > 12)) return;
            vistos.add(codigo);
            salida.push({ codigo: codigo, nombre: nombre });
        });
        salida.sort(function (a, b) { return a.codigo.localeCompare(b.codigo, 'es', { numeric: true }); });
        return salida;
    }

    /** Cuentas contables del plan oficial (7 dígitos). */
    function normalizarCuentas(lista, largo) {
        return normalizarCatalogo(lista, largo === undefined ? 7 : largo);
    }

    /** Usos del plan oficial (4 dígitos; hay un caso de 5). */
    function normalizarUsos(lista) {
        return normalizarCatalogo(lista, 0);
    }

    /** Localización geográfica: obligatoria y tiene que existir en el plan. */
    function validarUbicacion(valor, catalogo) {
        const v = String(valor || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        if (!v) return { ok: false, valor: v, mensaje: 'La Localización es obligatoria.' };
        const plan = Array.isArray(catalogo) && catalogo.length ? catalogo : null;
        if (plan) {
            const hallado = plan.find(function (u) { return u.codigo === v; });
            if (!hallado) return { ok: false, valor: v, mensaje: 'La localización ' + v + ' no existe en el plan de ubicaciones.' };
            return { ok: true, valor: v, mensaje: hallado.nombre };
        }
        return { ok: true, valor: v, mensaje: 'Localización: ' + v };
    }

    /** Centros de costo y ubicaciones geográficas (4 dígitos). */
    function normalizarCentros(lista) {
        return normalizarCatalogo(lista, 0);
    }

    /**
     * Imputación contable con el formato fijo de 5 bloques:
     *      1-E-(cuenta)-(centro de costo)-(localización)-(uso)-(código)
     * Ej.: 1-E-1555111-0642-3320-3401-26P01M01
     * Cuenta 7 dígitos · centro de costo 4 · localización 4 · uso 4-5 · obra 8.
     */
    function armarImputacion(cuenta, centroCosto, ubicacion, uso, codigoObra) {
        const cta = String(cuenta || '').replace(/[^0-9]/g, '');
        const cc = String(centroCosto || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        const ub = String(ubicacion || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        const us = String(uso || '').replace(/[^0-9]/g, '');
        const cod = String(codigoObra || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        if (!cta || !cc || !ub || !us || !cod) return '';
        return '1-E-' + cta + '-' + cc + '-' + ub + '-' + us + '-' + cod;
    }

    /** Desglosa una imputación 1-E-... en sus cinco partes (o null si no cierra). */
    function partesImputacion(texto) {
        const m = String(texto || '').trim().toUpperCase()
            .match(/^1-E-([0-9]{7})-([0-9A-Z]{4})-([0-9A-Z]{4})-([0-9]{4,5})-([0-9A-Z]{8})$/);
        if (!m) return null;
        return { cuenta: m[1], centroCosto: m[2], ubicacion: m[3], uso: m[4], obra: m[5] };
    }

    /** Centro de costo: obligatorio y tiene que existir en el plan. */
    function validarCentroCosto(valor, catalogo) {
        const v = String(valor || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase().slice(0, 8);
        if (!v) return { ok: false, valor: v, mensaje: 'El Centro de costo es obligatorio.' };
        const plan = Array.isArray(catalogo) && catalogo.length ? catalogo : null;
        if (plan) {
            const hallado = plan.find(function (c) { return c.codigo === v; });
            if (!hallado) {
                return { ok: false, valor: v, mensaje: 'El Centro de costo ' + v + ' no existe en el plan de centros de costo.' };
            }
            return { ok: true, valor: v, mensaje: hallado.codigo + ' · ' + hallado.nombre };
        }
        return { ok: true, valor: v, mensaje: 'Centro de costo: ' + v };
    }

    /** Cuenta contable: obligatoria y del plan (7 dígitos). */
    function validarCuenta(valor, catalogo) {
        const v = String(valor || '').replace(/[^0-9]/g, '');
        if (!v) return { ok: false, valor: v, mensaje: 'La Cuenta contable es obligatoria.' };
        const plan = Array.isArray(catalogo) && catalogo.length ? catalogo : null;
        if (plan) {
            const hallado = plan.find(function (c) { return c.codigo === v; });
            if (!hallado) return { ok: false, valor: v, mensaje: 'La cuenta ' + v + ' no existe en el plan de cuentas.' };
            return { ok: true, valor: v, mensaje: hallado.nombre };
        }
        if (v.length !== 7) return { ok: false, valor: v, mensaje: 'La cuenta contable tiene 7 dígitos.' };
        return { ok: true, valor: v, mensaje: 'Cuenta: ' + v };
    }

    /** Uso: obligatorio y del plan. */
    function validarUso(valor, catalogo) {
        const v = String(valor || '').replace(/[^0-9]/g, '');
        if (!v) return { ok: false, valor: v, mensaje: 'El Uso es obligatorio.' };
        const plan = Array.isArray(catalogo) && catalogo.length ? catalogo : null;
        if (plan) {
            const hallado = plan.find(function (u) { return u.codigo === v; });
            if (!hallado) return { ok: false, valor: v, mensaje: 'El uso ' + v + ' no existe en el plan de usos.' };
            return { ok: true, valor: v, mensaje: hallado.nombre };
        }
        return { ok: true, valor: v, mensaje: 'Uso: ' + v };
    }

    /**
     * Construye el índice de materiales a partir de filas [matrícula, descripción, UM].
     * Se calculan las claves de búsqueda una sola vez (por eso la búsqueda es rápida
     * con más de 2.000 materiales).
     */
    function construirIndice(filas, opciones) {
        const opts = opciones || {};
        const descartarNoUtilizados = !!opts.descartarNoUtilizados;
        const vistos = new Set();
        const indice = [];
        (filas || []).forEach(function (fila) {
            if (!fila) return;
            const matricula = normalizarMatricula(fila[0]);
            const descripcion = String(fila[1] === undefined || fila[1] === null ? '' : fila[1]).replace(/\s+/g, ' ').trim();
            const um = String(fila[2] === undefined || fila[2] === null ? '' : fila[2]).trim() || 'Pieza';
            if (!matricula || !descripcion) return;
            if (descartarNoUtilizados && /no se utiliza/i.test(descripcion)) return;
            const clave = matricula + '|' + normalizarTexto(descripcion);
            if (vistos.has(clave)) return;
            vistos.add(clave);
            const claveNombre = palabrasClave(descripcion);
            indice.push({
                matricula: matricula,
                descripcion: descripcion,
                um: um,
                claveNombre: claveNombre,
                palabras: claveNombre ? claveNombre.split(' ') : [],
                claveMatricula: matricula.toLowerCase(),
                searchString: claveNombre + ' ' + normalizarTexto(um) + ' ' + matricula.toLowerCase()
            });
        });
        indice.sort(function (a, b) {
            return a.descripcion.localeCompare(b.descripcion, 'es', { sensitivity: 'base' });
        });
        return indice;
    }

    /** Distancia de edición (Levenshtein) con dos filas. */
    function levenshtein(a, b) {
        a = String(a); b = String(b);
        if (a === b) return 0;
        if (!a.length) return b.length;
        if (!b.length) return a.length;
        let previa = new Array(b.length + 1);
        let actual = new Array(b.length + 1);
        for (let j = 0; j <= b.length; j++) previa[j] = j;
        for (let i = 1; i <= a.length; i++) {
            actual[0] = i;
            for (let j = 1; j <= b.length; j++) {
                const costo = a.charCodeAt(i - 1) === b.charCodeAt(j - 1) ? 0 : 1;
                actual[j] = Math.min(previa[j] + 1, actual[j - 1] + 1, previa[j - 1] + costo);
            }
            const tmp = previa; previa = actual; actual = tmp;
        }
        return previa[b.length];
    }

    /** Tolerancia de error de tipeo según el largo de la palabra. */
    function toleranciaPalabra(largo) {
        if (largo <= 4) return 1;
        if (largo <= 8) return 2;
        return 3;
    }

    /**
     * Búsqueda en el índice.
     * Criterios (de mayor a menor prioridad):
     *   1. matrícula (si se escribe un número, o parte de él)
     *   2. coincidencia exacta de la descripción
     *   3. todas las palabras buscadas al inicio de alguna palabra de la descripción
     *   4. todas las palabras aparecen en la descripción (en cualquier orden)
     *   5. todas las palabras aparecen en la descripción + UM
     *   6. texto contenido en la descripción o en el conjunto
     *   7. tolerancia a errores de tipeo (distancia de edición)
     * @returns {Array} hasta `limite` materiales (objetos del índice), sin repetir.
     */
    function buscarEnIndice(indice, consulta, limite) {
        const max = limite || 12;
        const crudo = String(consulta === undefined || consulta === null ? '' : consulta).trim();
        if (crudo.length < 2) return [];
        const q = palabrasClave(crudo);
        if (!q) return [];
        const palabrasQ = q.split(' ');
        const qTexto = normalizarTexto(crudo);
        const qMatricula = normalizarMatricula(crudo);
        const esNumero = /^[0-9]+$/.test(qMatricula) && /^[0-9\s.\-/]+$/.test(crudo);

        const porMatricula = [];
        const porPrevio = [];   // texto tipeado sin los ceros/guiones del comienzo
        const porTexto = [];
        const porError = [];

        for (let i = 0; i < indice.length; i++) {
            const m = indice[i];
            let score = 0;

            if (esNumero && qMatricula.length >= 2) {
                if (m.claveMatricula === qMatricula) score = 1200;
                else if (m.claveMatricula.startsWith(qMatricula)) score = 1100 - (m.claveMatricula.length - qMatricula.length);
                else if (m.claveMatricula.indexOf(qMatricula) >= 0) score = 900;
            }

            if (!score) {
                if (m.claveNombre === q) score = 1000;
                else if (m.claveNombre.startsWith(q + ' ')) score = 900 - (m.claveNombre.length - q.length) * 0.01;
                else if (palabrasQ.every(function (w) { return m.palabras.some(function (p) { return p.indexOf(w) === 0; }); })) score = 800;
                else if (palabrasQ.every(function (w) { return m.claveNombre.indexOf(w) >= 0; })) score = 700;
                else if (palabrasQ.every(function (w) { return m.searchString.indexOf(w) >= 0; })) score = 600;
                else if (m.claveNombre.indexOf(q) >= 0) score = 500;
                else if (m.searchString.indexOf(qTexto) >= 0) score = 400;
            }

            if (score) {
                const destino = (esNumero && qMatricula.length >= 2 && score >= 900) ? porMatricula : porTexto;
                destino.push({ m: m, score: score });
                continue;
            }

            // --- Tolerancia a errores de tipeo (solo palabras de 4+ letras) ---
            let distanciaTotal = 0;
            let todas = true;
            for (let k = 0; k < palabrasQ.length; k++) {
                const w = palabrasQ[k];
                if (w.length < 4) { todas = false; break; }
                let mejor = Infinity;
                for (let p = 0; p < m.palabras.length; p++) {
                    const d = levenshtein(w, m.palabras[p]);
                    if (d < mejor) mejor = d;
                }
                if (mejor > toleranciaPalabra(w.length)) { todas = false; break; }
                distanciaTotal += mejor;
            }
            if (todas && palabrasQ.length) {
                porError.push({ m: m, score: 300 - distanciaTotal * 10 });
            }
        }

        const ordenar = (arr) => arr.sort(function (a, b) {
            if (b.score !== a.score) return b.score - a.score;
            return a.m.descripcion.localeCompare(b.m.descripcion, 'es', { sensitivity: 'base' });
        });
        // El almacenista escribe los últimos dígitos ("329" por "03290501023").
        // Se completa con los ceros del comienzo y se busca otra vez.
        if (esNumero && qMatricula.length >= 2 && !qMatricula.startsWith('0')) {
            const conCeros = '0' + qMatricula;
            for (let i = 0; i < indice.length; i++) {
                const m = indice[i];
                if (m.claveMatricula.startsWith(conCeros)) {
                    porPrevio.push({ m: m, score: 1100 - (m.claveMatricula.length - conCeros.length) });
                }
            }
        }

        ordenar(porMatricula); ordenar(porPrevio); ordenar(porTexto); ordenar(porError);

        const salida = [];
        const vistos = new Set();
        const agregar = (lista) => {
            for (let i = 0; i < lista.length && salida.length < max; i++) {
                const m = lista[i].m;
                if (vistos.has(m.matricula + '|' + m.descripcion)) continue;
                vistos.add(m.matricula + '|' + m.descripcion);
                salida.push(m);
            }
        };
        agregar(porMatricula); agregar(porPrevio); agregar(porTexto);
        if (salida.length < max) agregar(porError);
        return salida;
    }

    /** Devuelve el material del índice cuya descripción coincide exacta (normalizada) o null. */
    function buscarExacto(indice, texto) {
        const q = normalizarTexto(texto);
        if (!q) return null;
        for (let i = 0; i < indice.length; i++) {
            if (indice[i].claveNombre === q) return indice[i];
        }
        return null;
    }

    /**
     * Devuelve el material del índice con esa matrícula o null.
     * Si se escribe solo el comienzo ("0329") y hay UN único material que
     * empieza así, lo devuelve; si hay varios, devuelve null y el usuario
     * elige de la lista (nunca adivina).
     */
    function buscarPorMatricula(indice, matricula) {
        const m = normalizarMatricula(matricula);
        if (!m) return null;
        let unico = null;
        let cuantos = 0;
        for (let i = 0; i < indice.length; i++) {
            const clave = indice[i].claveMatricula || normalizarMatricula(indice[i].matricula);
            if (clave === m) return indice[i];
            if (m.length >= 4 && clave.indexOf(m) === 0) {
                cuantos++;
                unico = indice[i];
                if (cuantos > 1) return null;
            }
        }
        return cuantos === 1 ? unico : null;
    }

    /**
     * Valida una cantidad. Devuelve null si es correcta o el motivo del error.
     */
    function validarCantidad(texto) {
        const crudo = String(texto === undefined || texto === null ? '' : texto).trim();
        if (!crudo) return 'Ingresá la cantidad.';
        if (!/^\d*[.,]?\d+$/.test(crudo.replace(/\s/g, ''))) return 'La cantidad tiene que ser un número positivo.';
        const valor = Number(crudo.replace(',', '.'));
        if (!Number.isFinite(valor)) return 'La cantidad tiene que ser un número.';
        if (valor <= 0) return 'La cantidad tiene que ser mayor que cero.';
        if (valor >= 1000000) return 'La cantidad es demasiado grande.';
        return null;
    }

    function formatearCantidad(n) {
        const num = Number(n);
        if (!Number.isFinite(num)) return String(n);
        return Number.isInteger(num) ? String(num) : num.toFixed(2).replace(/\.?0+$/, '').replace('.', ',');
    }

    /**
     * Parsea el maestro embebido (respaldo cuando no se puede leer el Excel).
     * Formato: una línea por material → "matricula|descripcion|UM"
     */
    function parsearMaestroEmbebido(texto) {
        return String(texto || '').split('\n').map(function (linea) {
            const t = linea.trim();
            if (!t) return null;
            const partes = t.split('|');
            if (partes.length < 2) return null;
            return [partes[0], partes[1], partes[2] || 'Pieza'];
        }).filter(Boolean);
    }

    const Nucleo = {
        normalizarTexto: normalizarTexto,
        palabrasClave: palabrasClave,
        normalizarMatricula: normalizarMatricula,
        normalizarLegajo: normalizarLegajo,
        normalizarObra: normalizarObra,
        validarObra: validarObra,
        validarCentroCosto: validarCentroCosto,
        validarCuenta: validarCuenta,
        validarUso: validarUso,
        normalizarCatalogo: normalizarCatalogo,
        normalizarCentros: normalizarCentros,
        catalogoCuentas: catalogoCuentas,
        catalogoCentros: catalogoCentros,
        catalogoUsos: catalogoUsos,
        catalogoUbicaciones: catalogoUbicaciones,
        armarImputacion: armarImputacion,
        partesImputacion: partesImputacion,
        validarUbicacion: validarUbicacion,
        normalizarCuentas: normalizarCuentas,
        normalizarUsos: normalizarUsos,
        CUENTAS_DEFECTO: CUENTAS_DEFECTO,
        CENTROS_DEFECTO: CENTROS_DEFECTO,
        USOS_DEFECTO: USOS_DEFECTO,
        UBICACIONES_DEFECTO: UBICACIONES_DEFECTO,
        construirIndice: construirIndice,
        buscarEnIndice: buscarEnIndice,
        buscarExacto: buscarExacto,
        buscarPorMatricula: buscarPorMatricula,
        levenshtein: levenshtein,
        toleranciaPalabra: toleranciaPalabra,
        validarCantidad: validarCantidad,
        formatearCantidad: formatearCantidad,
        parsearMaestroEmbebido: parsearMaestroEmbebido
    };

    if (typeof module !== 'undefined' && module.exports) module.exports = Nucleo;
    global.Nucleo = Nucleo;
})(typeof window !== 'undefined' ? window : globalThis);
