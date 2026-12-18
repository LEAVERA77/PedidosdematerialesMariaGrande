/**
 * Pedido de Materiales · Almacén María Grande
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

    // =====================================================================
    // PROYECTOS (PDF / EXCEL) — parser puro, búsqueda y control de saldos
    // =====================================================================
    const PROYECTO_DEFECTO = {
        cuenta: '1555111',
        centroCosto: '0642',
        ubicacion: '1551'
    };

    /**
     * Imputación visible en pantalla/comprobante. Cuando un pedido proviene de
     * un proyecto con código en col. B y el Uso aún lo debe definir el
     * encargado del almacén al entregar, muestra el hueco de Uso explícito.
     */
    function armarImputacionVisible(cuenta, centroCosto, ubicacion, uso, codigoObra, usoEnEntrega, imputacionEnEntrega) {
        const completa = armarImputacion(cuenta, centroCosto, ubicacion, uso, codigoObra);
        if (completa) return completa;
        const cta = String(cuenta || '').replace(/[^0-9]/g, '');
        const cc = String(centroCosto || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        const ub = String(ubicacion || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        const cod = String(codigoObra || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        if (imputacionEnEntrega) {
            return '1-E-' + (cta || 'PENDIENTE') + '-' + (cc || 'PENDIENTE') + '-' + (ub || 'PENDIENTE') + '-PENDIENTE-' + (cod || '00000000');
        }
        if (usoEnEntrega && cta && cc && ub && cod) {
            return '1-E-' + cta + '-' + cc + '-' + ub + '-PENDIENTE-' + cod;
        }
        return '';
    }

    /** Limpia espacios y saltos de línea de una celda de PDF/Excel. */
    function limpiarCeldaProyecto(v) {
        if (v === undefined || v === null) return '';
        return String(v).replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim();
    }

    /**
     * Normaliza un número de línea de proyecto a entero positivo (1, 2, 3…).
     * Acepta enteros o decimales terminados en cero ("1", 1, "01", "1.0", "1,00");
     * descarta decimales reales, cero, negativos o texto devolviendo null.
     */
    function normalizarLineaProyecto(v) {
        if (v === undefined || v === null || v === '') return null;
        if (typeof v === 'number') {
            if (!Number.isFinite(v) || v < 1) return null;
            if (Math.abs(v - Math.round(v)) > 1e-6) return null;
            return Math.round(v);
        }
        const s = limpiarCeldaProyecto(v);
        const m = s.match(/^0*([1-9]\d*)(?:[.,]0+)?$/);
        if (!m) return null;
        const n = parseInt(m[1], 10);
        return Number.isSafeInteger(n) && n >= 1 ? n : null;
    }

    const CODIGOS_PROYECTO_VACIOS = {
        '': true, NULL: true, NONE: true, NA: true, ND: true,
        SIN: true, SINCODIGO: true, NINGUNO: true, NINGUNA: true
    };

    /** Detecta si un token parece una fecha corta (ej. "20-jul-26", "16ABR25", "18/12/2026"). */
    function esFechaProyectoToken(v) {
        const raw = limpiarCeldaProyecto(v);
        if (!raw) return false;
        if (/^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$/.test(raw)) return true;
        if (/^\d{1,2}[-/][a-zA-Z]{3}[-/]\d{2,4}$/.test(raw)) return true;
        const compact = raw.replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        return /^\d{1,2}(?:ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|SET|OCT|NOV|DIC|JAN|APR|AUG|DEC)\d{2,4}$/.test(compact);
    }

    /** Normaliza código de proyecto (solo letras y números en mayúscula; NULL/vacíos/fechas → ''). */
    function normalizarCodigoProyecto(v) {
        const s = String(v === undefined || v === null ? '' : v).replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        if (CODIGOS_PROYECTO_VACIOS[s] || /^0+$/.test(s) || esFechaProyectoToken(v)) return '';
        return s;
    }

    /** Indica si una entrada del índice tiene un código corrupto con forma de fecha (pre-v2.10). */
    function esEntradaFechaCorruptaProyecto(p) {
        if (!p || typeof p !== 'object') return false;
        const codRaw = limpiarCeldaProyecto(p.codigo);
        if (codRaw && esFechaProyectoToken(codRaw)) return true;
        const idRaw = String(p.id || '').trim();
        const sep = idRaw.indexOf('__');
        if (sep > 0 && esFechaProyectoToken(idRaw.slice(0, sep))) return true;
        return false;
    }

    /** Código de obra efectivo: devuelve normalizarCodigoProyecto(p.codigo) o, si la entrada es corrupta con fecha, intenta extraer el código desde requerimiento. */
    function codigoEfectivoProyecto(p) {
        if (!p || typeof p !== 'object') return '';
        const cod = normalizarCodigoProyecto(p.codigo);
        if (cod && p.tiene_codigo !== false) return cod;
        if (esEntradaFechaCorruptaProyecto(p)) {
            const reqRaw = limpiarCeldaProyecto(p.requerimiento).toUpperCase();
            const base = reqRaw.replace(/(?:_[0-9]+)+$/, '').trim();
            const cand = normalizarCodigoProyecto(base);
            if (cand && cand.length >= 6 && cand.length <= 14 && /[A-Z]/.test(cand) && /[0-9]/.test(cand)) {
                return cand;
            }
        }
        return '';
    }

    /** Verifica si un proyecto coincide con un id de pedido (id actual o cualquiera de ids_anteriores absorbidos). */
    function proyectoContieneId(proyecto, pid) {
        if (!proyecto || typeof proyecto !== 'object') return false;
        const objetivo = String(pid || '').trim().toUpperCase();
        if (!objetivo) return false;
        if (String(proyecto.id || '').trim().toUpperCase() === objetivo) return true;
        const prevs = proyecto.ids_anteriores;
        if (Array.isArray(prevs)) {
            for (let i = 0; i < prevs.length; i++) {
                if (String(prevs[i] || '').trim().toUpperCase() === objetivo) return true;
            }
        }
        return false;
    }

    /** Clave canónica de deduplicación: número de requerimiento (col. A), o id si falta. */
    function claveRequerimientoProyecto(p) {
        if (p && typeof p === 'object') {
            const req = limpiarCeldaProyecto(p.requerimiento).toUpperCase().replace(/[^0-9A-Za-z_-]+/g, '');
            if (req) return req;
            return limpiarCeldaProyecto(p.id).toUpperCase();
        }
        return limpiarCeldaProyecto(p).toUpperCase().replace(/[^0-9A-Za-z_-]+/g, '');
    }

    /**
     * Parsea números en formato argentino o inglés:
     *   "2" → 2 · "2,5" → 2.5 · "2.5" → 2.5 · "1.250,50" → 1250.5
     *   "1,250.50" → 1250.5 · "1.250" → 1250 · "0.500" → 0.5
     */
    function parsearNumeroLocal(valor) {
        if (valor === undefined || valor === null) return null;
        if (typeof valor === 'number') return Number.isFinite(valor) ? valor : null;
        let s = String(valor).replace(/\s+/g, '');
        if (!s || !/^-?\d[\d.,]*$/.test(s)) return null;
        const tienePunto = s.indexOf('.') >= 0;
        const tieneComa = s.indexOf(',') >= 0;
        if (tienePunto && tieneComa) {
            if (s.lastIndexOf(',') > s.lastIndexOf('.')) {
                s = s.replace(/\./g, '').replace(',', '.');
            } else {
                s = s.replace(/,/g, '');
            }
        } else if (tieneComa) {
            s = s.replace(',', '.');
        } else if (/^-?[1-9]\d{0,2}(\.\d{3})+$/.test(s)) {
            s = s.replace(/\./g, '');
        }
        const n = Number(s);
        return Number.isFinite(n) ? n : null;
    }

    function redondearCantidad(n) {
        const r = Math.round((Number(n) || 0) * 1000) / 1000;
        return Math.abs(r) < 1e-9 ? 0 : r;
    }

    function slugProyecto(texto, max) {
        const s = normalizarTexto(texto).replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
        return (s.slice(0, max || 40) || 'PROYECTO').toUpperCase();
    }

    function hashCortoTexto(texto) {
        let h = 2166136261;
        const s = String(texto || '');
        for (let i = 0; i < s.length; i++) {
            h ^= s.charCodeAt(i);
            h = Math.imul(h, 16777619);
        }
        return ((h >>> 0).toString(16).padStart(8, '0')).slice(0, 6).toUpperCase();
    }

    function sanitizarNombrePdf(nombre) {
        let base = String(nombre || '').split(/[/\\]/).pop() || '';
        base = base.replace(/[\x00-\x1f<>:"/\\|?*]+/g, ' ').replace(/\s+/g, ' ').trim();
        if (!base) base = 'proyecto.pdf';
        return base;
    }

    const COLS_PROYECTO = [
        'requerimiento', 'proyecto', 'fecha', 'linea', 'matricula',
        'descripcion', 'cantidad_total', 'cantidad_entregada',
        'cantidad_pendiente', 'referencia'
    ];

    function esTextoEncabezadoProyecto(texto) {
        const t = normalizarTexto(texto);
        const pistas = ['matric', 'descrip', 'proyect', 'requerim', 'referenc', 'cantidad', 'pendien', 'entrega', 'linea', 'fecha'];
        let hits = 0;
        for (let i = 0; i < pistas.length; i++) {
            if (t.indexOf(pistas[i]) >= 0) hits++;
        }
        return hits >= 3;
    }

    function mapearCabeceraAoa(cabecera) {
        const mapa = {};
        (cabecera || []).forEach(function (raw, i) {
            const t = normalizarTexto(raw);
            if (!t) return;
            if (t.indexOf('requerim') >= 0 || (t.indexOf('numero') >= 0 && t.indexOf('re') >= 0 && t.indexOf('lin') < 0) || t.indexOf('nro req') === 0) {
                if (mapa.requerimiento === undefined) mapa.requerimiento = i;
            } else if (t.indexOf('proyect') >= 0) {
                if (mapa.proyecto === undefined) mapa.proyecto = i;
            } else if (t.indexOf('fecha') >= 0) {
                if (mapa.fecha === undefined) mapa.fecha = i;
            } else if (t.indexOf('linea') >= 0 || t === 'item' || t.indexOf('renglon') >= 0) {
                if (mapa.linea === undefined) mapa.linea = i;
            } else if (t.indexOf('matric') >= 0) {
                if (mapa.matricula === undefined) mapa.matricula = i;
            } else if (t.indexOf('descrip') >= 0 || t.indexOf('material') >= 0) {
                if (mapa.descripcion === undefined) mapa.descripcion = i;
            } else if (t.indexOf('pend') >= 0) {
                if (mapa.cantidad_pendiente === undefined) mapa.cantidad_pendiente = i;
            } else if (t.indexOf('entr') >= 0) {
                if (mapa.cantidad_entregada === undefined) mapa.cantidad_entregada = i;
            } else if (t.indexOf('total') >= 0 || t.indexOf('tota') >= 0 || t.indexOf('solic') >= 0 || t.indexOf('sum') >= 0 || t.indexOf('cant') >= 0) {
                if (mapa.cantidad_total === undefined) mapa.cantidad_total = i;
            } else if (t.indexOf('referenc') >= 0 || t.indexOf('observ') >= 0) {
                if (mapa.referencia === undefined) mapa.referencia = i;
            }
        });
        if ((cabecera || []).length >= 10) {
            const pos = {
                requerimiento: 0, proyecto: 1, fecha: 2, linea: 3, matricula: 4,
                descripcion: 5, cantidad_total: 6, cantidad_entregada: 7,
                cantidad_pendiente: 8, referencia: 9
            };
            if ((mapa.matricula === undefined || mapa.matricula === 4) &&
                (mapa.descripcion === undefined || mapa.descripcion === 5)) {
                return pos;
            }
            Object.keys(pos).forEach(function (k) {
                if (mapa[k] === undefined) mapa[k] = pos[k];
            });
        }
        return mapa;
    }

    function construirFilaCrudaProyecto(celdas) {
        const rawMat = limpiarCeldaProyecto(celdas.matricula);
        let mat = normalizarMatricula(/^\d+\.0+$/.test(rawMat) ? rawMat.split('.')[0] : rawMat);
        if (!mat || !/\d{4,}/.test(mat)) return null;

        let tot = parsearNumeroLocal(celdas.cantidad_total);
        let ent = parsearNumeroLocal(celdas.cantidad_entregada);
        let pend = parsearNumeroLocal(celdas.cantidad_pendiente);
        if (tot === null && pend === null) return null;
        if (ent === null) ent = 0;
        if (tot === null) tot = (pend || 0) + ent;
        if (pend === null) pend = Math.max(0, tot - ent);
        if (tot < 0 || ent < 0 || pend < 0) return null;

        const linea = normalizarLineaProyecto(celdas.linea);

        return {
            requerimiento: limpiarCeldaProyecto(celdas.requerimiento),
            proyecto: normalizarCodigoProyecto(celdas.proyecto),
            fecha_requisicion: limpiarCeldaProyecto(celdas.fecha),
            linea: linea,
            matricula: mat,
            descripcion: limpiarCeldaProyecto(celdas.descripcion),
            cantidad_total: Math.max(0, redondearCantidad(tot)),
            cantidad_entregada_pdf: Math.max(0, redondearCantidad(ent)),
            cantidad_pendiente_pdf: Math.max(0, redondearCantidad(pend)),
            referencia: (function (r) { return /^NULL$/i.test(r) ? '' : r; })(limpiarCeldaProyecto(celdas.referencia))
        };
    }

    /**
     * Detecta la coordenada X inicial de cada una de las 10 columnas A..J a
     * partir de la fila de encabezado devuelta por pdf.js (incluso cuando
     * pdf.js fusiona dos encabezados contiguos como "Número línea Matrícula").
     */
    function detectarColumnasPdf(filaItems) {
        const patrones = [
            { clave: 'requerimiento', re: /numero\s+de\s+re(?:querimiento)?|\bnro\.?\s*req/i },
            { clave: 'proyecto', re: /proyecto|\bproy\.?\b/i },
            { clave: 'fecha', re: /fecha\s+requisi(?:cion)?|\bfecha\b/i },
            { clave: 'linea', re: /numero\s+linea|\bnro\.?\s*linea|\blinea\b/i },
            { clave: 'matricula', re: /matricula|\bmatric\.?\b/i },
            { clave: 'descripcion', re: /descripcion|\bdescrip\.?\b/i },
            { clave: 'cantidad_total', re: /cantidad\s+tota(?:l)?|cantidad\s+sum|\bcant\.?\s*total|\bsolicitada/i },
            { clave: 'cantidad_entregada', re: /cantidad\s+entr(?:egada(?:\s+sum)?)?|entregada/i },
            { clave: 'cantidad_pendiente', re: /cantidad\s+pen(?:diente)?|pendiente/i },
            { clave: 'referencia', re: /referencia/i }
        ];
        const encontrados = {};
        const origenItem = {};
        filaItems.forEach(function (it, idxIt) {
            const norm = normalizarTexto(it.str);
            if (!norm) return;
            patrones.forEach(function (p) {
                if (encontrados[p.clave] !== undefined) return;
                const m = p.re.exec(norm);
                if (!m) return;
                const ratio = norm.length > 0 ? (m.index / norm.length) : 0;
                encontrados[p.clave] = it.x + ratio * (it.w || 0);
                origenItem[p.clave] = idxIt;
            });
        });
        if (encontrados.cantidad_total !== undefined && encontrados.cantidad_pendiente !== undefined &&
            (encontrados.cantidad_entregada === undefined || origenItem.cantidad_total === origenItem.cantidad_entregada) &&
            encontrados.cantidad_pendiente > encontrados.cantidad_total + 10) {
            encontrados.cantidad_entregada = (encontrados.cantidad_total + encontrados.cantidad_pendiente) / 2;
        }
        const presentes = COLS_PROYECTO.filter(function (c) { return encontrados[c] !== undefined; });
        if (presentes.length < 4 || encontrados.matricula === undefined || encontrados.cantidad_total === undefined) {
            return null;
        }
        return encontrados;
    }

    function indiceColumnaPorX(colsOrdenadas, x) {
        let elegido = 0;
        for (let i = 0; i < colsOrdenadas.length; i++) {
            if (x >= colsOrdenadas[i].x - 2.5) elegido = i;
            else break;
        }
        return colsOrdenadas[elegido].clave;
    }

    /**
     * Asigna los ítems de una fila de pdf.js a las columnas A..J.
     * Maneja tanto celdas separadas (Excel "Guardar como PDF") como celdas
     * pegadas por pdf.js ("26P03M12_1 26P03M12", "1 03001080024 Poste...",
     * "2 VALDEZ VALERIA - ...").
     */
    function extraerCeldasFilaPdf(filaItems, colsMapa) {
        const colsOrdenadas = COLS_PROYECTO
            .filter(function (c) { return colsMapa[c] !== undefined; })
            .map(function (c) { return { clave: c, x: colsMapa[c] }; })
            .sort(function (a, b) { return a.x - b.x; });

        const buckets = {};
        COLS_PROYECTO.forEach(function (c) { buckets[c] = ''; });
        const agregar = function (clave, texto) {
            const t = limpiarCeldaProyecto(texto);
            if (!t) return;
            buckets[clave] = buckets[clave] ? (buckets[clave] + ' ' + t) : t;
        };

        const xProy = colsMapa.proyecto;
        const xFecha = colsMapa.fecha;
        const xMat = colsMapa.matricula;
        const xDesc = colsMapa.descripcion;
        const xCantTot = colsMapa.cantidad_total;
        const xCantEnt = colsMapa.cantidad_entregada;
        const xRef = colsMapa.referencia;

        const tieneSpanProy = xProy !== undefined && filaItems.some(function (o) {
            const s = String((o && o.str) || '').trim();
            return !!s && o.x >= xProy - 2.5 && (xFecha === undefined || o.x < xFecha - 2);
        });
        const tieneSpanCantTot = xCantTot !== undefined && filaItems.some(function (o) {
            const s = String((o && o.str) || '').trim();
            return !!s && o.x >= xCantTot - 2.5 && (xCantEnt === undefined || o.x < xCantEnt - 2) && parsearNumeroLocal(s) !== null;
        });

        filaItems.forEach(function (it) {
            const str = String(it.str || '').trim();
            if (!str) return;
            const x = it.x;
            const xEnd = x + (it.w || 0);

            // 1) Requerimiento largo o pegado a Proyecto (Microsoft Print To PDF)
            if (xProy !== undefined && x < xProy - 2.5) {
                if (tieneSpanProy) {
                    agregar('requerimiento', str);
                    return;
                }
                if (xEnd > xProy + 2 && (xFecha === undefined || xEnd < xFecha + 12)) {
                    const mNull = !/^NULL$/i.test(str) && str.match(/^(.+?)\s*NULL$/i);
                    if (mNull && mNull[1].trim()) {
                        agregar('requerimiento', mNull[1].trim());
                        agregar('proyecto', 'NULL');
                        return;
                    }
                    const mDup = str.match(/^([0-9A-Za-z]{6,10}[_\-][0-9A-Za-z_\-]*?)\s*([0-9A-Za-z]{6,10})$/);
                    if (mDup && mDup[1].toUpperCase().indexOf(mDup[2].toUpperCase()) === 0) {
                        agregar('requerimiento', mDup[1].trim());
                        agregar('proyecto', mDup[2].trim());
                        return;
                    }
                    const mObra = str.match(/^([0-9A-Za-z_\-.\/]{3,}?)\s*(\d{2}[A-Za-z]\d{2}[A-Za-z]\d{2})$/);
                    if (mObra && mObra[1].trim() && !esFechaProyectoToken(mObra[2])) {
                        agregar('requerimiento', mObra[1].trim());
                        agregar('proyecto', mObra[2].trim());
                        return;
                    }
                    if (str.indexOf(' ') >= 0) {
                        const partes = str.split(/\s+/);
                        if (partes.length === 2 && !esFechaProyectoToken(partes[1]) && (xFecha === undefined || xEnd < xFecha + 2)) {
                            agregar('requerimiento', partes[0]);
                            agregar('proyecto', partes[1]);
                            return;
                        }
                    }
                }
            }

            // 1b) Descripción larga desbordada sobre Cantidad Total (ya hay span numérico propio)
            if (xDesc !== undefined && xCantTot !== undefined && tieneSpanCantTot &&
                x >= xDesc - 2.5 && x < xCantTot - 2.5 && xEnd > xCantTot - 1 &&
                parsearNumeroLocal(str) === null) {
                agregar('descripcion', str);
                return;
            }

            // 2) Línea + Matrícula + Descripción pegados (ej. "1 03001080024 Poste de eucalipto CCA 8m")
            if (xMat !== undefined && x < xMat - 1 && (xDesc === undefined || xEnd > xDesc - 2)) {
                const m3 = str.match(/^(\d{1,5})\s+(\d{6,14})\s+(.+)$/);
                if (m3 && (xCantTot === undefined || xEnd < xCantTot + 5)) {
                    agregar('linea', m3[1]);
                    agregar('matricula', m3[2]);
                    agregar('descripcion', m3[3]);
                    return;
                }
                const m2 = str.match(/^(\d{1,5})\s+(\d{6,14})$/);
                if (m2) {
                    agregar('linea', m2[1]);
                    agregar('matricula', m2[2]);
                    return;
                }
            }

            // 3) Matrícula + Descripción pegados (ej. "03001080024 Poste...")
            if (xMat !== undefined && xDesc !== undefined && x >= xMat - 3 && x < xDesc - 2 && xEnd > xDesc + 2) {
                const md = str.match(/^(\d{6,14})\s+(.+)$/);
                if (md && (xCantTot === undefined || xEnd < xCantTot + 5)) {
                    agregar('matricula', md[1]);
                    agregar('descripcion', md[2]);
                    return;
                }
            }

            // 4) Cantidad pendiente + Referencia pegados (ej. "2 VALDEZ VALERIA - ...")
            if (xRef !== undefined && x < xRef - 1.5 && xEnd > xRef + 2) {
                const colInicio = indiceColumnaPorX(colsOrdenadas, x);
                if (colInicio === 'cantidad_pendiente') {
                    const mr = str.match(/^(\d[\d.,]*)\s+(.+)$/);
                    if (mr) {
                        agregar('cantidad_pendiente', mr[1]);
                        agregar('referencia', mr[2]);
                        return;
                    }
                }
            }

            // 5) Si cruza algún límite de columna, dividir por tokens usando posición proporcional
            const colIni = indiceColumnaPorX(colsOrdenadas, x);
            const colFin = indiceColumnaPorX(colsOrdenadas, Math.max(x, xEnd - 0.5));
            if (colIni === colFin || str.indexOf(' ') < 0) {
                agregar(colIni, str);
                return;
            }
            const len = str.length;
            const reTok = /\S+/g;
            let match;
            while ((match = reTok.exec(str)) !== null) {
                const tok = match[0];
                const tx = x + (match.index / len) * (it.w || 0);
                const tMid = x + ((match.index + tok.length / 2) / len) * (it.w || 0);
                const destino = indiceColumnaPorX(colsOrdenadas, tok.length <= 3 ? tMid : tx);
                agregar(destino, tok);
            }
        });

        return buckets;
    }

    function heredarRequerimientoSiCorresponde(filasPrevias, actual) {
        if (!actual || actual.requerimiento || !filasPrevias || !filasPrevias.length) return;
        const prev = filasPrevias[filasPrevias.length - 1];
        if (!prev || !prev.requerimiento) return;
        if (actual.proyecto !== prev.proyecto) return;
        if (actual.fecha_requisicion && prev.fecha_requisicion && actual.fecha_requisicion !== prev.fecha_requisicion) return;
        if (actual.linea === null || actual.linea > 1 || (prev.linea !== null && actual.linea > prev.linea)) {
            actual.requerimiento = prev.requerimiento;
        }
    }

    /**
     * Parsea las páginas extraídas por pdf.js (`page.getTextContent().items`)
     * y devuelve los proyectos agrupados con el mismo formato que
     * `proyectos/indice.json`.
     */
    function parsearFilasPdfProyecto(paginasItems, opciones) {
        const opts = opciones || {};
        const filasCrud = [];
        let colsMapa = null;

        (paginasItems || []).forEach(function (itemsPagina) {
            const lista = (Array.isArray(itemsPagina) ? itemsPagina : []).map(function (it) {
                if (!it || typeof it.str !== 'string' || !it.str.trim()) return null;
                const tr = it.transform || [];
                const x = it.x !== undefined ? Number(it.x) : Number(tr[4] || 0);
                const y = it.y !== undefined ? Number(it.y) : Number(tr[5] || 0);
                const w = it.w !== undefined ? Number(it.w) : Number(it.width || 0);
                return { x: x, y: y, w: w, str: it.str };
            }).filter(Boolean);

            // Agrupar por coordenada Y con tolerancia de ±2.5 pt
            lista.sort(function (a, b) {
                if (Math.abs(b.y - a.y) > 2.5) return b.y - a.y;
                return a.x - b.x;
            });
            const filas = [];
            lista.forEach(function (it) {
                const ultima = filas.length ? filas[filas.length - 1] : null;
                if (ultima && Math.abs(ultima.y - it.y) <= 2.5) {
                    ultima.items.push(it);
                } else {
                    filas.push({ y: it.y, items: [it] });
                }
            });

            filas.forEach(function (fila) {
                fila.items.sort(function (a, b) { return a.x - b.x; });
                const textoLinea = fila.items.map(function (i) { return i.str.trim(); }).join(' ');
                if (esTextoEncabezadoProyecto(textoLinea)) {
                    const detectado = detectarColumnasPdf(fila.items);
                    if (detectado) colsMapa = detectado;
                    return;
                }
                if (!colsMapa) {
                    const mf = textoLinea.match(/^(?:(\S+)\s+)?(?:(\S+)\s+)?(?:(\d{1,2}[-/][a-zA-Z0-9]{2,3}[-/]\d{2,4})\s+)?(?:(\d{1,5})\s+)?(\d{7,14})\s+(.+?)\s+(\d[\d.,]*)\s+(\d[\d.,]*)\s+(\d[\d.,]*)(?:\s+(.*))?$/);
                    if (mf) {
                        let rReq = mf[1] || '', rProy = mf[2] || '', rFec = mf[3] || '';
                        if (!rFec && esFechaProyectoToken(rProy)) { rFec = rProy; rProy = rReq; rReq = ''; }
                        else if (!rFec && !rProy && esFechaProyectoToken(rReq)) { rFec = rReq; rReq = ''; }
                        const row = construirFilaCrudaProyecto({
                            requerimiento: rReq, proyecto: rProy, fecha: rFec,
                            linea: mf[4] || '', matricula: mf[5], descripcion: mf[6],
                            cantidad_total: mf[7], cantidad_entregada: mf[8],
                            cantidad_pendiente: mf[9], referencia: mf[10] || ''
                        });
                        if (row) { heredarRequerimientoSiCorresponde(filasCrud, row); filasCrud.push(row); }
                    }
                    return;
                }

                const celdas = extraerCeldasFilaPdf(fila.items, colsMapa);
                const parsed = construirFilaCrudaProyecto(celdas);
                if (parsed) {
                    heredarRequerimientoSiCorresponde(filasCrud, parsed);
                    filasCrud.push(parsed);
                } else if (filasCrud.length && !celdas.matricula && !celdas.cantidad_total) {
                    // Posible continuación de descripción o referencia en segunda línea
                    const prev = filasCrud[filasCrud.length - 1];
                    if (celdas.descripcion && !celdas.requerimiento && !celdas.proyecto) {
                        prev.descripcion = limpiarCeldaProyecto(prev.descripcion + ' ' + celdas.descripcion);
                    }
                    if (celdas.referencia && !celdas.requerimiento && !celdas.proyecto) {
                        prev.referencia = limpiarCeldaProyecto(prev.referencia + ' ' + celdas.referencia);
                    }
                }
            });
        });

        return agruparProyectosDesdeFilas(filasCrud, opts);
    }

    /**
     * Parsea una matriz AOA (array de filas) proveniente de SheetJS (.xls/.xlsx)
     * en los mismos objetos de proyecto que el parser de PDF.
     */
    function parsearTablaProyecto(aoa, opciones) {
        const opts = opciones || {};
        let mapa = {
            requerimiento: 0, proyecto: 1, fecha: 2, linea: 3, matricula: 4,
            descripcion: 5, cantidad_total: 6, cantidad_entregada: 7,
            cantidad_pendiente: 8, referencia: 9
        };
        let cabeceraVista = false;
        const filasCrud = [];
        (aoa || []).forEach(function (row) {
            if (!Array.isArray(row)) return;
            const limpias = row.map(limpiarCeldaProyecto);
            if (!limpias.some(Boolean)) return;
            if (esTextoEncabezadoProyecto(limpias.join(' '))) {
                if (!cabeceraVista) {
                    mapa = mapearCabeceraAoa(limpias);
                    cabeceraVista = true;
                }
                return;
            }
            const get = function (k) {
                const i = mapa[k];
                return (i !== undefined && i >= 0 && i < limpias.length) ? limpias[i] : '';
            };
            const parsed = construirFilaCrudaProyecto({
                requerimiento: get('requerimiento'), proyecto: get('proyecto'),
                fecha: get('fecha'), linea: get('linea'), matricula: get('matricula'),
                descripcion: get('descripcion'), cantidad_total: get('cantidad_total'),
                cantidad_entregada: get('cantidad_entregada'),
                cantidad_pendiente: get('cantidad_pendiente'), referencia: get('referencia')
            });
            if (parsed) { heredarRequerimientoSiCorresponde(filasCrud, parsed); filasCrud.push(parsed); }
        });
        return agruparProyectosDesdeFilas(filasCrud, opts);
    }

    /**
     * Agrupa filas parseadas por (código de proyecto, requerimiento), fusiona
     * matrículas repetidas dentro del mismo requerimiento y completa UM/estado
     * contra el maestro (si se provee).
     */
    function agruparProyectosDesdeFilas(filas, opciones) {
        const opts = opciones || {};
        const nombreArchivo = sanitizarNombrePdf(opts.nombreArchivo || 'proyecto.pdf');
        const archivoPdf = opts.archivoPdf || ('proyectos/pdfs/' + nombreArchivo);
        const maestroLista = Array.isArray(opts.maestro) ? opts.maestro : [];
        const maestroMap = {};
        maestroLista.forEach(function (m) {
            if (m && m.matricula) maestroMap[normalizarMatricula(m.matricula)] = m;
        });

        const stem = nombreArchivo.replace(/\.[^.]+$/, '');
        const grupos = {};
        const ordenGrupos = [];

        (filas || []).forEach(function (f) {
            if (!f) return;
            const codigo = normalizarCodigoProyecto(f.proyecto);
            const tieneCodigo = !!codigo;
            const req = limpiarCeldaProyecto(f.requerimiento).toUpperCase();
            const reqId = req.replace(/[^0-9A-Za-z_-]+/g, '');
            let pid;
            if (tieneCodigo) {
                pid = reqId ? (codigo + '__' + reqId) : codigo;
            } else if (reqId) {
                pid = 'SIN-COD__' + reqId;
            } else {
                const suf = slugProyecto(f.referencia || stem);
                pid = 'SIN-COD__' + suf + '_' + hashCortoTexto(stem + '|' + suf);
            }

            let g = grupos[pid];
            if (!g) {
                g = {
                    id: pid,
                    codigo: tieneCodigo ? codigo : '',
                    requerimiento: req,
                    fecha_requisicion: limpiarCeldaProyecto(f.fecha_requisicion),
                    referencia: limpiarCeldaProyecto(f.referencia),
                    tiene_codigo: tieneCodigo,
                    cuenta: tieneCodigo ? PROYECTO_DEFECTO.cuenta : '',
                    centro_costo: tieneCodigo ? PROYECTO_DEFECTO.centroCosto : '',
                    ubicacion: tieneCodigo ? PROYECTO_DEFECTO.ubicacion : '',
                    uso_en_entrega: true,
                    imputacion_en_entrega: !tieneCodigo,
                    archivo_pdf: archivoPdf,
                    pdf_version: 1,
                    corte_en: '',
                    subido_por: opts.subidoPor || '',
                    subido_legajo: opts.subidoLegajo || '',
                    subido_en: opts.subidoEn || '',
                    itemsMap: {},
                    itemsOrden: []
                };
                grupos[pid] = g;
                ordenGrupos.push(pid);
            } else {
                if (!g.fecha_requisicion && f.fecha_requisicion) g.fecha_requisicion = limpiarCeldaProyecto(f.fecha_requisicion);
                if (!g.referencia && f.referencia) g.referencia = limpiarCeldaProyecto(f.referencia);
            }

            let mat = normalizarMatricula(f.matricula);
            let infoM = maestroMap[mat] || null;
            if (!infoM && mat.length === 10 && maestroMap['0' + mat]) {
                mat = '0' + mat;
                infoM = maestroMap[mat];
            }
            const desc = limpiarCeldaProyecto(f.descripcion) || (infoM ? infoM.descripcion : '');
            const um = infoM ? infoM.um : (limpiarCeldaProyecto(f.um) || 'Pieza');
            const enMaestro = maestroLista.length ? !!infoM : (f.en_maestro !== false);

            const prev = g.itemsMap[mat];
            const ln = normalizarLineaProyecto(f.linea);
            if (!prev) {
                g.itemsMap[mat] = {
                    linea: ln,
                    _lineas: ln !== null ? [ln] : [],
                    matricula: mat,
                    descripcion: desc,
                    um: um,
                    en_maestro: enMaestro,
                    cantidad_total: Number(f.cantidad_total) || 0,
                    cantidad_entregada_pdf: Number(f.cantidad_entregada_pdf) || 0,
                    cantidad_pendiente_pdf: Number(f.cantidad_pendiente_pdf) || 0
                };
                g.itemsOrden.push(mat);
            } else {
                if (ln !== null) {
                    if (prev._lineas.indexOf(ln) < 0) prev._lineas.push(ln);
                    prev._lineas.sort(function (a, b) { return a - b; });
                    prev.linea = prev._lineas[0];
                }
                prev.cantidad_total = redondearCantidad(prev.cantidad_total + (Number(f.cantidad_total) || 0));
                prev.cantidad_entregada_pdf = redondearCantidad(prev.cantidad_entregada_pdf + (Number(f.cantidad_entregada_pdf) || 0));
                prev.cantidad_pendiente_pdf = redondearCantidad(prev.cantidad_pendiente_pdf + (Number(f.cantidad_pendiente_pdf) || 0));
            }
        });

        return ordenGrupos.map(function (pid) {
            const g = grupos[pid];
            const usadas = {};
            g.itemsOrden.forEach(function (m) {
                const n = g.itemsMap[m].linea;
                if (n !== null) usadas[n] = true;
            });
            g.items = g.itemsOrden.map(function (m, idx) {
                const it = g.itemsMap[m];
                let n = it.linea;
                if (n === null) {
                    n = idx + 1;
                    while (usadas[n]) n++;
                    usadas[n] = true;
                }
                it.linea = n;
                if (it._lineas && it._lineas.length > 1) {
                    it.lineas_origen = it._lineas.slice();
                }
                delete it._lineas;
                it.cantidad_total = redondearCantidad(it.cantidad_total);
                it.cantidad_entregada_pdf = redondearCantidad(it.cantidad_entregada_pdf);
                it.cantidad_pendiente_pdf = redondearCantidad(it.cantidad_pendiente_pdf);
                return it;
            });
            delete g.itemsMap;
            delete g.itemsOrden;
            return g;
        }).filter(function (g) { return g.items.length > 0; });
    }

    /**
     * Calcula los saldos reales de un proyecto combinando:
     *   - las cantidades del PDF (`cantidad_total`, `cantidad_entregada_pdf`, `cantidad_pendiente_pdf`)
     *   - los pedidos registrados en `Pedidos_Maria_Grande.xlsx` vinculados a `proyecto.id`
     *   - los pedidos recién enviados en este navegador (todavía sincronizando en GitHub Actions)
     *
     * Los pedidos ANULADOS no descuentan saldo (el material vuelve a quedar disponible).
     * Los pedidos PENDIENTE y PARCIAL reservan su saldo pendiente (`en_curso_app`) para
     * impedir que se solicite dos veces el mismo material.
     */
    function calcularEstadoProyecto(proyecto, pedidos, recientesLocales) {
        const pid = String((proyecto && proyecto.id) || '').trim();
        const codigo = normalizarCodigoProyecto(proyecto && proyecto.codigo);
        const tieneCodigo = !!(proyecto && proyecto.tiene_codigo && codigo);
        const pdfVersion = Number((proyecto && proyecto.pdf_version) || 1);
        const corteEn = String((proyecto && proyecto.corte_en) || '').trim();

        const vinculados = [];
        const manualesObra = [];
        const nrosVistos = {};

        (Array.isArray(pedidos) ? pedidos : []).forEach(function (p) {
            if (!p) return;
            const pPid = String(p.proyectoId || p.proyecto_id || '').trim();
            const est = String(p.estado || 'PENDIENTE').toUpperCase();
            if (pPid && proyectoContieneId(proyecto, pPid)) {
                vinculados.push(p);
                if (p.nro) nrosVistos[String(p.nro).toUpperCase()] = true;
            } else if (!pPid && tieneCodigo && est !== 'ANULADO') {
                const obraP = normalizarCodigoProyecto(p.obra);
                if (obraP && obraP === codigo) manualesObra.push(p);
            }
        });

        let sincronizandoCount = 0;
        (Array.isArray(recientesLocales) ? recientesLocales : []).forEach(function (r) {
            if (!r) return;
            const rPid = String(r.proyectoId || r.proyecto_id || '').trim();
            const rNro = String(r.nro || '').toUpperCase();
            if (!rPid || !proyectoContieneId(proyecto, rPid) || (rNro && nrosVistos[rNro])) return;
            vinculados.push(Object.assign({}, r, { estado: 'PENDIENTE', sincronizando: true }));
            sincronizandoCount++;
        });

        const movimientos = {};

        vinculados.forEach(function (p) {
            const est = String(p.estado || 'PENDIENTE').toUpperCase();
            if (est === 'ANULADO') return;
            const pVer = Number(p.pdfVersion || p.pdf_version || 1);
            const det = Array.isArray(p.detalle) ? p.detalle : (Array.isArray(p.items) ? p.items : []);
            det.forEach(function (d) {
                const mat = normalizarMatricula(d.matricula);
                if (!mat) return;
                const cant = Number(d.cantidad) || 0;
                const ent = Number(d.cantidadEntregada !== undefined ? d.cantidadEntregada : (d.cantidad_entregada || 0)) || 0;
                const pend = (est === 'PENDIENTE' || est === 'PARCIAL') ? Math.max(0, redondearCantidad(cant - ent)) : 0;
                if (!movimientos[mat]) movimientos[mat] = [];
                movimientos[mat].push({
                    nro: p.nro || '',
                    fecha: p.fecha || '',
                    empleado: p.empleado || p.usuario || '',
                    legajo: p.legajo || '',
                    estado: est,
                    cantidad: cant,
                    entregada: ent,
                    pendiente: pend,
                    sincronizando: !!p.sincronizando,
                    pdfVersion: pVer,
                    anteriorCorte: false,
                    pendienteVigente: pend,
                    cubiertoErp: 0
                });
            });
        });

        let totalPdfSum = 0, entPdfSum = 0, pendPdfSum = 0, entAppSum = 0, curAppSum = 0, dispSum = 0;
        let itemsDisp = 0, itemsComp = 0, itemsSol = 0;

        const items = (Array.isArray(proyecto && proyecto.items) ? proyecto.items : []).map(function (it) {
            const mat = normalizarMatricula(it.matricula);
            const totalPdf = Number(it.cantidad_total) || 0;
            const entPdf = Number(it.cantidad_entregada_pdf) || 0;
            const pendPdf = (it.cantidad_pendiente_pdf !== undefined && it.cantidad_pendiente_pdf !== null)
                ? Number(it.cantidad_pendiente_pdf)
                : Math.max(0, redondearCantidad(totalPdf - entPdf));
            // Regla de prevalencia ERP:
            // - Las entregas registradas en la app previas al corte_version se reemplazan
            //   por lo informado en el ERP (siempre prevalece el ERP).
            // - Lo solicitado (PENDIENTE/PARCIAL) se mantiene vigente si el ERP no lo
            //   entregó; si el ERP registró entregas nuevas (erp_cortes), cada delta
            //   absorbe primero entregas previas de la app y luego lo pendiente FIFO.
            const corteItem = Number(it.corte_version) || 0;
            const versionCorte = corteItem > 1 ? corteItem : (corteEn ? pdfVersion : 0);
            const movsOrd = (movimientos[mat] || []).map(function (m, idx) {
                return { m: m, idx: idx, entRest: m.entregada, pendRest: m.pendiente, cubierto: 0 };
            });
            movsOrd.sort(function (a, b) {
                if (a.m.pdfVersion !== b.m.pdfVersion) return a.m.pdfVersion - b.m.pdfVersion;
                const fc = String(a.m.fecha || '').localeCompare(String(b.m.fecha || ''));
                if (fc !== 0) return fc;
                return String(a.m.nro || '').localeCompare(String(b.m.nro || ''));
            });
            let entA = 0;
            movsOrd.forEach(function (w) {
                if (w.m.entregada > 0 && (!versionCorte || w.m.pdfVersion >= versionCorte)) {
                    entA = redondearCantidad(entA + w.m.entregada);
                }
            });
            const cortesLista = Array.isArray(it.erp_cortes) ? it.erp_cortes.slice().sort(function (a, b) {
                return (Number(a && a.ver) || 0) - (Number(b && b.ver) || 0);
            }) : [];
            if (cortesLista.length) {
                cortesLista.forEach(function (c) {
                    const cVer = Number(c && c.ver) || 0;
                    let delta = (c && c.delta !== undefined && c.delta !== null)
                        ? Number(c.delta)
                        : ((Number(c && c.ent_despues) || 0) - (Number(c && c.ent_antes) || 0));
                    delta = redondearCantidad(delta || 0);
                    if (!(cVer > 0) || !(delta > 0)) return;
                    for (let i = 0; i < movsOrd.length && delta > 0; i++) {
                        const w = movsOrd[i];
                        if (w.m.pdfVersion >= cVer || w.entRest <= 0) continue;
                        const usa = redondearCantidad(Math.min(delta, w.entRest));
                        w.entRest = redondearCantidad(w.entRest - usa);
                        delta = redondearCantidad(delta - usa);
                    }
                    for (let i = 0; i < movsOrd.length && delta > 0; i++) {
                        const w = movsOrd[i];
                        if (w.m.pdfVersion >= cVer || w.pendRest <= 0) continue;
                        const usa = redondearCantidad(Math.min(delta, w.pendRest));
                        w.pendRest = redondearCantidad(w.pendRest - usa);
                        w.cubierto = redondearCantidad(w.cubierto + usa);
                        delta = redondearCantidad(delta - usa);
                    }
                });
            } else if (versionCorte > 0) {
                movsOrd.forEach(function (w) {
                    if (w.m.pdfVersion < versionCorte && w.pendRest > 0) {
                        w.cubierto = redondearCantidad(w.cubierto + w.pendRest);
                        w.pendRest = 0;
                    }
                });
            }
            if (pendPdf <= 0 && entPdf > 0) {
                movsOrd.forEach(function (w) {
                    if (w.pendRest > 0) {
                        w.cubierto = redondearCantidad(w.cubierto + w.pendRest);
                        w.pendRest = 0;
                    }
                });
            }
            let curA = 0;
            movsOrd.forEach(function (w) { curA = redondearCantidad(curA + w.pendRest); });
            const movsItem = new Array(movsOrd.length);
            movsOrd.forEach(function (w) {
                const entCortada = !!(versionCorte && w.m.pdfVersion < versionCorte);
                movsItem[w.idx] = Object.assign({}, w.m, {
                    pendienteVigente: w.pendRest,
                    cubiertoErp: w.cubierto,
                    anteriorCorte: (entCortada && w.pendRest <= 0) || (w.m.pendiente > 0 && w.pendRest <= 0 && w.cubierto > 0)
                });
            });
            const disp = Math.max(0, redondearCantidad(pendPdf - entA - curA));
            const entTotal = redondearCantidad(Math.min(totalPdf, entPdf + entA));

            let estadoItem = 'pendiente';
            if (pendPdf <= 0 && entPdf > 0) estadoItem = 'completo_erp';
            else if (pendPdf <= 0 && curA <= 0) estadoItem = 'completo_erp';
            else if (disp <= 0 && curA <= 0) estadoItem = 'completo';
            else if (disp <= 0 && curA > 0) estadoItem = 'solicitado';
            else if (entA > 0 || curA > 0 || entPdf > 0) estadoItem = 'parcial';

            totalPdfSum += totalPdf;
            entPdfSum += entPdf;
            pendPdfSum += pendPdf;
            entAppSum += entA;
            curAppSum += curA;
            dispSum += disp;
            if (disp > 0) itemsDisp++;
            if (estadoItem === 'completo' || estadoItem === 'completo_erp') itemsComp++;
            if (estadoItem === 'solicitado') itemsSol++;

            return Object.assign({}, it, {
                matricula: mat,
                cantidad_total: totalPdf,
                cantidad_entregada_pdf: entPdf,
                cantidad_pendiente_pdf: pendPdf,
                entregada_app: entA,
                en_curso_app: curA,
                entregada_total: entTotal,
                disponible: disp,
                estado_item: estadoItem,
                movimientos: movsItem
            });
        });

        const entTotalSum = redondearCantidad(Math.min(totalPdfSum, entPdfSum + entAppSum));
        const pctEnt = totalPdfSum > 0 ? Math.min(100, Math.round((entTotalSum / totalPdfSum) * 100)) : 0;
        const pctCur = totalPdfSum > 0 ? Math.min(100 - pctEnt, Math.round((curAppSum / totalPdfSum) * 100)) : 0;
        let estadoProyecto = 'PENDIENTE';
        if (items.length && dispSum <= 0 && curAppSum <= 0) estadoProyecto = 'COMPLETO';
        else if (items.length && dispSum <= 0 && curAppSum > 0) estadoProyecto = 'SOLICITADO';
        else if (entTotalSum > 0 || curAppSum > 0) estadoProyecto = 'PARCIAL';

        vinculados.sort(function (a, b) { return String(b.fecha || '').localeCompare(String(a.fecha || '')); });
        manualesObra.sort(function (a, b) { return String(b.fecha || '').localeCompare(String(a.fecha || '')); });

        const enCursoMapa = {};
        items.forEach(function (it) {
            (it.movimientos || []).forEach(function (m) {
                if (!(m.pendienteVigente > 0)) return;
                const clave = String(m.nro || ('TMP|' + m.fecha + '|' + m.legajo)).toUpperCase();
                if (!enCursoMapa[clave]) {
                    enCursoMapa[clave] = {
                        nro: m.nro || '',
                        fecha: m.fecha || '',
                        empleado: m.empleado || '',
                        legajo: m.legajo || '',
                        pendiente: 0,
                        items: 0,
                        sincronizando: !!m.sincronizando
                    };
                }
                enCursoMapa[clave].pendiente = redondearCantidad(enCursoMapa[clave].pendiente + m.pendienteVigente);
                enCursoMapa[clave].items += 1;
                if (m.sincronizando) enCursoMapa[clave].sincronizando = true;
            });
        });
        const pedidosEnCurso = Object.keys(enCursoMapa).map(function (k) { return enCursoMapa[k]; })
            .sort(function (a, b) { return String(b.fecha || '').localeCompare(String(a.fecha || '')) || String(a.nro || '').localeCompare(String(b.nro || '')); });

        return {
            items: items,
            pedidos_vinculados: vinculados,
            pedidos_en_curso: pedidosEnCurso,
            pedidos_manuales_obra: manualesObra,
            resumen: {
                total_items: items.length,
                items_disponibles: itemsDisp,
                items_completos: itemsComp,
                items_solicitados: itemsSol,
                total_pdf: redondearCantidad(totalPdfSum),
                entregada_pdf: redondearCantidad(entPdfSum),
                pendiente_pdf: redondearCantidad(pendPdfSum),
                entregada_app: redondearCantidad(entAppSum),
                entregada_total: entTotalSum,
                en_curso_app: redondearCantidad(curAppSum),
                disponible: redondearCantidad(dispSum),
                pct_entregado: pctEnt,
                pct_en_curso: pctCur,
                estado_proyecto: estadoProyecto,
                pedidos_en_curso_count: pedidosEnCurso.length,
                sincronizando_count: sincronizandoCount
            }
        };
    }

    /**
     * Filtra proyectos por búsqueda libre (código col. B, requerimiento col. A,
     * referencia col. J, nombre de archivo, matrícula o descripción de ítem) y
     * por estado opcional.
     */
    function buscarProyectos(proyectosConEstado, consulta, filtro) {
        const palabras = palabrasClave(consulta || '').split(' ').filter(Boolean);
        const f = String(filtro || 'TODOS').toUpperCase();
        return (Array.isArray(proyectosConEstado) ? proyectosConEstado : []).filter(function (entry) {
            const p = entry.proyecto || entry;
            const res = entry.estado && entry.estado.resumen ? entry.estado.resumen : null;
            if (f === 'PENDIENTES' && res && res.disponible <= 0) return false;
            if (f === 'EN_CURSO' && res && res.en_curso_app <= 0) return false;
            if (f === 'COMPLETOS' && res && res.estado_proyecto !== 'COMPLETO') return false;
            if (f === 'SIN_CODIGO' && p.tiene_codigo) return false;
            if (!palabras.length) return true;
            const partes = [
                p.codigo, p.requerimiento, p.referencia, p.archivo_pdf,
                p.fecha_requisicion, p.subido_por, p.id
            ];
            (p.items || []).forEach(function (it) {
                partes.push(it.matricula, it.descripcion);
            });
            const bolsa = palabrasClave(partes.join(' '));
            for (let i = 0; i < palabras.length; i++) {
                if (bolsa.indexOf(palabras[i]) < 0) return false;
            }
            return true;
        });
    }

    function resumirCambioErpProyecto(prev, nuevo) {
        if (!prev || !nuevo) return { cambio: false, modificados: [], agregados: [], eliminados: [], cambio_meta: false };
        const porMat = {};
        (Array.isArray(prev.items) ? prev.items : []).forEach(function (it) {
            const mat = normalizarMatricula(it && it.matricula);
            if (mat) porMat[mat] = it;
        });
        const modificados = [];
        const agregados = [];
        (Array.isArray(nuevo.items) ? nuevo.items : []).forEach(function (nit) {
            const mat = normalizarMatricula(nit && nit.matricula);
            if (!mat) return;
            const totN = redondearCantidad(Number(nit.cantidad_total) || 0);
            const entN = redondearCantidad(Number(nit.cantidad_entregada_pdf) || 0);
            const pendN = (nit.cantidad_pendiente_pdf !== undefined && nit.cantidad_pendiente_pdf !== null)
                ? redondearCantidad(Number(nit.cantidad_pendiente_pdf) || 0)
                : Math.max(0, redondearCantidad(totN - entN));
            const pit = porMat[mat];
            if (!pit) {
                agregados.push({
                    matricula: mat,
                    descripcion: nit.descripcion || '',
                    um: nit.um || 'Pieza',
                    total: totN,
                    entregada: entN,
                    pendiente: pendN
                });
                return;
            }
            const totP = redondearCantidad(Number(pit.cantidad_total) || 0);
            const entP = redondearCantidad(Number(pit.cantidad_entregada_pdf) || 0);
            const pendP = (pit.cantidad_pendiente_pdf !== undefined && pit.cantidad_pendiente_pdf !== null)
                ? redondearCantidad(Number(pit.cantidad_pendiente_pdf) || 0)
                : Math.max(0, redondearCantidad(totP - entP));
            if (Math.abs(entN - entP) > 1e-6 || Math.abs(pendN - pendP) > 1e-6 || Math.abs(totN - totP) > 1e-6) {
                modificados.push({
                    matricula: mat,
                    descripcion: pit.descripcion || nit.descripcion || '',
                    um: pit.um || nit.um || 'Pieza',
                    total_antes: totP,
                    total_despues: totN,
                    entregada_antes: entP,
                    entregada_despues: entN,
                    pendiente_antes: pendP,
                    pendiente_despues: pendN,
                    entregada_cambio: Math.abs(entN - entP) > 1e-6 || (pendN <= 0 && entN > 0 && pendP > 0)
                });
            }
        });
        const nuevosMats = {};
        (Array.isArray(nuevo.items) ? nuevo.items : []).forEach(function (nit) {
            const mat = normalizarMatricula(nit && nit.matricula);
            if (mat) nuevosMats[mat] = true;
        });
        const eliminados = [];
        (Array.isArray(prev.items) ? prev.items : []).forEach(function (pit) {
            const mat = normalizarMatricula(pit && pit.matricula);
            if (mat && !nuevosMats[mat]) {
                eliminados.push({
                    matricula: mat,
                    descripcion: pit.descripcion || '',
                    um: pit.um || 'Pieza',
                    total: redondearCantidad(Number(pit.cantidad_total) || 0),
                    entregada: redondearCantidad(Number(pit.cantidad_entregada_pdf) || 0),
                    pendiente: redondearCantidad(Number(pit.cantidad_pendiente_pdf) || 0)
                });
            }
        });
        const refN = limpiarCeldaProyecto(nuevo.referencia), refP = limpiarCeldaProyecto(prev.referencia);
        const fecN = limpiarCeldaProyecto(nuevo.fecha_requisicion), fecP = limpiarCeldaProyecto(prev.fecha_requisicion);
        const codN = normalizarCodigoProyecto(nuevo.codigo), codP = normalizarCodigoProyecto(prev.codigo);
        const reqN = limpiarCeldaProyecto(nuevo.requerimiento).toUpperCase(), reqP = limpiarCeldaProyecto(prev.requerimiento).toUpperCase();
        const cambioMeta = !!((refN && refN !== refP) || (fecN && fecN !== fecP) || (codN && codN !== codP) || (reqN && reqN !== reqP));
        return {
            cambio: modificados.length > 0 || agregados.length > 0,
            modificados: modificados,
            agregados: agregados,
            eliminados: eliminados,
            cambio_meta: cambioMeta
        };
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
        armarImputacionVisible: armarImputacionVisible,
        partesImputacion: partesImputacion,
        validarUbicacion: validarUbicacion,
        normalizarCuentas: normalizarCuentas,
        normalizarUsos: normalizarUsos,
        CUENTAS_DEFECTO: CUENTAS_DEFECTO,
        CENTROS_DEFECTO: CENTROS_DEFECTO,
        USOS_DEFECTO: USOS_DEFECTO,
        UBICACIONES_DEFECTO: UBICACIONES_DEFECTO,
        PROYECTO_DEFECTO: PROYECTO_DEFECTO,
        construirIndice: construirIndice,
        buscarEnIndice: buscarEnIndice,
        buscarExacto: buscarExacto,
        buscarPorMatricula: buscarPorMatricula,
        levenshtein: levenshtein,
        toleranciaPalabra: toleranciaPalabra,
        validarCantidad: validarCantidad,
        formatearCantidad: formatearCantidad,
        parsearMaestroEmbebido: parsearMaestroEmbebido,
        limpiarCeldaProyecto: limpiarCeldaProyecto,
        normalizarLineaProyecto: normalizarLineaProyecto,
        esFechaProyectoToken: esFechaProyectoToken,
        normalizarCodigoProyecto: normalizarCodigoProyecto,
        esEntradaFechaCorruptaProyecto: esEntradaFechaCorruptaProyecto,
        codigoEfectivoProyecto: codigoEfectivoProyecto,
        proyectoContieneId: proyectoContieneId,
        claveRequerimientoProyecto: claveRequerimientoProyecto,
        parsearNumeroLocal: parsearNumeroLocal,
        redondearCantidad: redondearCantidad,
        sanitizarNombrePdf: sanitizarNombrePdf,
        parsearFilasPdfProyecto: parsearFilasPdfProyecto,
        parsearTablaProyecto: parsearTablaProyecto,
        agruparProyectosDesdeFilas: agruparProyectosDesdeFilas,
        calcularEstadoProyecto: calcularEstadoProyecto,
        resumirCambioErpProyecto: resumirCambioErpProyecto,
        buscarProyectos: buscarProyectos
    };

    if (typeof module !== 'undefined' && module.exports) module.exports = Nucleo;
    global.Nucleo = Nucleo;
})(typeof window !== 'undefined' ? window : globalThis);
