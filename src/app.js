/* =============================================================================
   Pedido de Materiales · Almacén María Grande
   -----------------------------------------------------------------------------
   App estática (GitHub Pages). El backend es un Google Apps Script
   (apps-script/Code.gs) que dispara una GitHub Action; la Action escribe el
   registro Pedidos_Maria_Grande.xlsx en este repositorio.

   El buscador de materiales usa el "Maestro de matrículas 2026.xlsx" que está
   en el repositorio: cada material tiene MATRÍCULA + DESCRIPCIÓN + UM PRIMARIA.
   La matrícula se inserta sola al elegir la sugerencia y también se puede
   buscar por número de matrícula.
   ============================================================================= */
document.addEventListener('DOMContentLoaded', function () {
    'use strict';

    // =========================================================================
    // 1. CONFIGURACIÓN
    // =========================================================================
    const CONFIG = {
        GH_USUARIO: 'LEAVERA77',
        GH_REPO: 'PedidosdematerialesMariaGrande',
        GH_RAMA: 'main',

        // Excel del maestro de matrículas: se prueban en orden (se usa el primero
        // que exista en el repositorio). El .xlsx es el formato recomendado; el
        // .xls original también se lee, por si todavía no se convirtió.
        MAESTRO_ARCHIVOS: ['Maestro de matrículas 2026.xlsx'],

        // Excel donde la GitHub Action escribe los pedidos y los empleados
        REGISTRO_ARCHIVO: 'Pedidos_Maria_Grande.xlsx',

        // URL del Web App de Google Apps Script (termina en /exec).
        // Pegar acá la URL DESPUÉS de implementar apps-script/Code.gs.
        URL_APPS_SCRIPT: 'https://script.google.com/macros/s/AKfycbz7Qs8S9nKL4DLkr9B-dQszVoEp-tFSiOcvk9ZGLqyHbEfQ-SbXaar_bKPnn5onjZKS/exec',

        // Validación del PIN también en el servidor (requiere Code.gs + SPREADSHEET_ID)
        USAR_VALIDACION_SERVIDOR: false,

        HORAS_SESION: 12,
        MAX_INTENTOS: 5,
        // Cantidad de ítems por pedido: sin límite (0 = ilimitado)
        MAX_ITEMS: 0,
        // Buscador de materiales: se buscan hasta N coincidencias y se muestran
        // las primeras. Con "0329" entran los 58 del grupo en la cuenta del aviso.
        MAX_SUGERENCIAS_TOTAL: 400,
        MAX_SUGERENCIAS_VISIBLES: 40,
        // Archivo opcional del repositorio con cuentas y usos (se puede editar sin tocar el código)
        CATALOGOS_ARCHIVO: 'cuentas_usos.xlsx',
        // La API de api.github.com suele estar bloqueada por el proxy de la empresa.
        // Con true se usa solo el mismo sitio y raw.githubusercontent.com.
        SIN_API_GITHUB: true,
        DIAS_REGISTRO: 180,
        CLAVE_BACKEND: 'pedidos_mg_backend_v1',
        CLAVE_SESION: 'pedidos_mg_sesion_v1',
        CLAVE_DEVICE: 'pedidos_mg_device_v1',
        CLAVE_MAESTRO_CACHE: 'pedidos_mg_maestro_cache_v3',
        CLAVE_PIN_PENDIENTE: 'pedidos_mg_pin_pendiente_v1',
        PROYECTOS_INDICE: 'proyectos/indice.json',
        CLAVE_PROYECTOS_RECIENTES: 'pedidos_mg_proyectos_recientes_v1',
        PDFJS_URL: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
        PDFJS_WORKER_URL: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',

        // Cada cuánto se pregunta si hay una versión nueva del sitio.
        MS_REVISION_VERSION: 120000,

        // Marca (por pestaña, en sessionStorage) de que esta copia vieja ya se
        // recargó una vez para buscar la versión nueva. Evita el bucle.
        CLAVE_RESCATE_VERSION: 'pedidos_mg_rescate_version_v1',

        // Si la página no se cargó como /index.html (otro nombre de archivo o
        // abierta desde el disco), no hay contra qué comparar: no se revisa.
        REVISAR_VERSION: /\/(index\.html)?$/.test(location.pathname)
    };

    // =========================================================================
    // 2. LEGAJOS Y ADMINISTRADORES (igual que Materiales No Matriculados)
    // =========================================================================
    // Encargado de suministro: es quien entrega el material y completa el
    // despacho (cantidad entregada por línea + causa de lo no entregado).
    /**
     * LOCALIZACIÓN POR DEFECTO
     * ----------------------------------------------------------------------
     * Todos los pedidos del Almacén María Grande se imputan a la localización
     * 1551 · "Área María Grande" (bloque 5 de la imputación). Viene puesta y
     * no se puede vaciar, pero SÍ se puede cambiar: si el pedido corresponde a
     * otra localización, se elige del plan como cualquier otro campo.
     *
     * Así se cumplen las dos cosas: el caso normal (1551) no obliga a elegir
     * nada, y el raro (otra localización) no queda bloqueado.
     *
     * Con LOCALIZACION_FIJA = null y LOCALIZACION_OBLIGATORIA = false el campo
     * arranca vacío.
     */
    const LOCALIZACION_FIJA = '1551';
    /** La localización siempre tiene valor: sin ella no se arma la imputación. */
    const LOCALIZACION_OBLIGATORIA = true;

    /**
     * TIPO DE PEDIDO
     * ----------------------------------------------------------------------
     * Al elegir el tipo, la mitad de la imputación se completa sola y queda
     * bloqueada. Lo que dice `null` queda libre para que lo elija quien carga
     * el pedido.
     *
     *                        cuenta      CC      uso     obra
     *   Mantenimiento        5120100     0642    libre   00000000
     *   Obras                1555111     0642    libre   libre
     *   Cruces de calle      1555111     0642    3401    libre
     *   Conexiones Nuevas    1555111     0643    5000    libre
     *
     * La localización NO depende del tipo: en los cuatro viene 1551
     * (LOCALIZACION_FIJA), y se puede cambiar si el pedido es de otra.
     */
    /**
     * OBRAS AUTOMÁTICAS POR TIPO
     * ----------------------------------------------------------------------
     * Cruces de calle y Conexiones Nuevas no eligen el código de obra: lo
     * arma el sistema con el AÑO CORRIENTE en los dos primeros dígitos.
     *
     *   Cruces de calle    →  XXP01M01   (2026 → 26P01M01)
     *   Conexiones Nuevas  →  XXP02M01   (2026 → 26P02M01)
     *
     * El nombre de cada obra sigue la misma idea: el tipo + «María Grande» +
     * el año en curso, que es lo que se lee en el desglose de la imputación.
     *
     * Si el año cambia, el código y el nombre cambian solos: no hay que tocar
     * código. El nombre de Obras (obra libre) lo escribe el usuario, así que
     * ese bloque no puede mostrar ninguno.
     */
    const OBRA_ANIO = {
        cruces: 'P01M01',
        conexiones: 'P02M01'
    };

    /** Nombre de las obras que arma el sistema (se muestra en el desglose). */
    const NOMBRE_OBRA_BASE = {
        cruces: 'Cruces de calle María Grande',
        conexiones: 'Altas de suministro Bajo María Grande'
    };

    /** Código de obra de un tipo que usa el año corriente (armarObraDelAnio). */
    function armarObraDelAnio(sufijo, anio) {
        const aa = String((anio === undefined ? new Date().getFullYear() : anio)).slice(-2).padStart(2, '0');
        return aa + sufijo;
    }

    /**
     * Nombre legible de la obra del año (para el desglose de la imputación).
     *   Cruces      → «Cruces de calle María Grande - 2026»
     *   Conexiones  → «Altas de suministro Bajo María Grande - 2026»
     * El año va completo (cuatro dígitos) porque es el nombre, no el código.
     */
    function armarNombreObraDelAnio(tipo, anio) {
        const base = NOMBRE_OBRA_BASE[tipo];
        if (!base) return '';
        const anioCompleto = (anio === undefined ? new Date().getFullYear() : anio);
        return base + ' - ' + anioCompleto;
    }

    const TIPOS_PEDIDO = {
        mantenimiento: {
            nombre: 'Mantenimiento',
            detalle: 'Mantenimiento: cuenta 5120100 · C. costo 0642 · localización 1551 · obra 00000000',
            cuenta: '5120100', centroCosto: '0642', uso: null, obra: '00000000'
        },
        obras: {
            nombre: 'Obras',
            detalle: 'Obras: cuenta 1555111 · C. costo 0642 · localización 1551 · uso y obra a elección',
            cuenta: '1555111', centroCosto: '0642', uso: null, obra: null
        },
        cruces: {
            nombre: 'Cruces de calle',
            detalle: 'Cruces de calle: cuenta 1555111 · C. costo 0642 · localización 1551 · uso 3401 · obra ' + armarObraDelAnio(OBRA_ANIO.cruces),
            cuenta: '1555111', centroCosto: '0642', uso: '3401', obra: null
        },
        conexiones: {
            nombre: 'Conexiones Nuevas',
            detalle: 'Conexiones Nuevas: cuenta 1555111 · C. costo 0643 · localización 1551 · uso 5000 · obra ' + armarObraDelAnio(OBRA_ANIO.conexiones),
            cuenta: '1555111', centroCosto: '0643', uso: '5000', obra: null
        }
    };

    /** Valores que impone el tipo elegido. Lo llena aplicarTipoPedido(). */
    const valoresFijos = { cuenta: '', centroCosto: '', uso: '', obra: '' };

    /** Texto original de cada ayuda, para restaurarlo al liberar el campo. */
    const HINTS_ORIGINALES = {};

    const ENCARGADO_SUMINISTRO = {
        '11123': { nombre: 'ECKERT, ENZO EMANUEL' }
    };

    /** Solo puede agregar obras nuevas (discriminando por código de obra); nunca sobrescribe ni quita. */
    const CARGA_PROYECTOS_SOLO_NUEVOS = {
        '10246': { nombre: 'VERA, LEANDRO FEDERICO' }
    };

    /**
     * CONSULTA DE PEDIDOS
     * ----------------------------------------------------------------------
     * Estos legajos pueden ver TODOS los pedidos del almacén —los de cualquier
     * persona— y su estado: pendiente, entregado o anulado. Solo miran: no
     * despachan, no anulan, no entregan y no borran nada. Para darle el mismo
     * permiso a otro legajo alcanza con agregarlo acá (y en SUPERVISORES del
     * Apps Script, solo si tiene que recibir avisos por mail).
     */
    const CONSULTA_PEDIDOS = {
        '10486': { nombre: 'GRIMALDI, GABRIEL' },
        '13871': { nombre: 'ESTEBENET, JONATHAN' },
        '13870': { nombre: 'GIMENEZ, ROSENDO EMANUEL' }
    };

    const ADMIN_PINES = {
        '12684': { nombre: 'MAIER, FERNANDO',          alcance: 'todos',  protegidos: [] },
        '16088': { nombre: 'MATEO, LUCAS JUAN MARCOS', alcance: 'todos',  protegidos: [] },
        '10246': { nombre: 'VERA, LEANDRO FEDERICO',   alcance: 'excepto', protegidos: ['12684', '16088'] }
    };

    const LEGAJOS = [
        { legajo: '10246', nombre: 'VERA, LEANDRO FEDERICO' },
        { legajo: '10486', nombre: 'GRIMALDI, GABRIEL' },
        { legajo: '11123', nombre: 'ECKERT, ENZO EMANUEL' },
        { legajo: '11166', nombre: 'OLGIATTI, DUILIO JOAQUIN' },
        { legajo: '11188', nombre: 'CIARROCA, ENZO SIMON' },
        { legajo: '11339', nombre: 'CESARIO, LEANDRO IVAN' },
        { legajo: '11422', nombre: 'CIARROCCA, MANUEL SANTIAGO' },
        { legajo: '11440', nombre: 'GRILLE, EMILIANO GABRIEL' },
        { legajo: '12065', nombre: 'NARVAEZ, RAUL JORGE' },
        { legajo: '12318', nombre: 'VALLE, ROBERTO OMAR' },
        { legajo: '12320', nombre: 'GOMEZ, ALEJANDRO DAVID' },
        { legajo: '12322', nombre: 'ALTAMIRANO, RODOLFO HERNAN' },
        { legajo: '12323', nombre: 'GOMEZ, GERARDO ISIDORO' },
        { legajo: '12324', nombre: 'RETAMAR, CARLOS HERNAN' },
        { legajo: '12325', nombre: 'NUÑEZ, HECTOR EDUARDO' },
        { legajo: '12663', nombre: 'MONZÓN, HUGO CESAR' },
        { legajo: '12684', nombre: 'MAIER, FERNANDO' },
        { legajo: '13810', nombre: 'ISAAC, LEANDRO' },
        { legajo: '13870', nombre: 'GIMENEZ, ROSENDO EMANUEL' },
        { legajo: '13871', nombre: 'ESTEBENET, JONATHAN' },
        { legajo: '16088', nombre: 'MATEO, LUCAS JUAN MARCOS' },
        { legajo: '17902', nombre: 'ALBARENQUE, FERNANDO' },
        { legajo: '18286', nombre: 'MIGNOLA, LUIS GABRIEL' },
        { legajo: '18287', nombre: 'FERNANDEZ, ARIEL ROBERTO FABIAN' },
        { legajo: '18288', nombre: 'BATTISTI, ELIAS IMANOL' },
        { legajo: '18289', nombre: 'VARELA, LUIS ALBERTO' },
        { legajo: '18406', nombre: 'LARA, DIEGO VALENTIN' }
    ];
    let empleados = LEGAJOS.map(function (e) { return { legajo: e.legajo, nombre: e.nombre, activo: true, alta: 'código' }; });

    // Atajos al núcleo (lógica pura definida en src/nucleo.js)
    const N = window.Nucleo;

    // Catálogos de imputación (se pueden ampliar desde cuentas_usos.xlsx del repo)
    // Planes oficiales de imputación (src/catalogos.js, generado desde los Excel).
    let CUENTAS = N.catalogoCuentas();
    let CENTROS = N.catalogoCentros();
    let USOS = N.catalogoUsos();
    let UBICACIONES = N.catalogoUbicaciones();
    let cuentasBuscables = [];
    const normalizarTexto = N.normalizarTexto;
    const normalizarLegajo = N.normalizarLegajo;

    // =========================================================================
    // 3. UTILIDADES
    // =========================================================================
    const $ = function (id) { return document.getElementById(id); };

    function escaparHTML(t) {
        return String(t === undefined || t === null ? '' : t)
            .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
            .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
    }

    const toastEl = $('toast');
    function showToast(msg, isError) {
        toastEl.textContent = msg;
        toastEl.className = 'toast show' + (isError ? ' error' : '');
        clearTimeout(window.__toastTimeout);
        window.__toastTimeout = setTimeout(function () { toastEl.classList.remove('show'); }, 4500);
    }

    function hexAleatorio(bytes) {
        const arr = new Uint8Array(bytes);
        if (window.crypto && window.crypto.getRandomValues) window.crypto.getRandomValues(arr);
        else for (let i = 0; i < bytes; i++) arr[i] = Math.floor(Math.random() * 256);
        return Array.from(arr).map(function (b) { return b.toString(16).padStart(2, '0'); }).join('');
    }

    function leerAlmacen(clave) {
        try { return localStorage.getItem(clave); } catch (e) { return null; }
    }
    function guardarAlmacen(clave, valor) {
        try { localStorage.setItem(clave, valor); return true; } catch (e) { return false; }
    }

    /** Fecha local (Argentina) en formato YYYY-MM-DD. */
    function fechaHoyLocal() {
        const d = new Date();
        const off = d.getTimezoneOffset() * 60000;
        return new Date(d.getTime() - off).toISOString().slice(0, 10);
    }

    function horaLocal() {
        return new Date().toLocaleTimeString('es-AR', { hour: '2-digit', minute: '2-digit' });
    }

    function fechaHoraLocal() {
        return fechaHoyLocal() + ' ' + horaLocal();
    }

    function formatearFecha(f) {
        const s = String(f || '').trim();
        const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}:\d{2}))?/);
        if (!m) return s;
        const fecha = m[3] + '/' + m[2] + '/' + m[1];
        return m[4] ? fecha + ' ' + m[4] : fecha;
    }

    function haceDias(dias) {
        const d = new Date();
        d.setDate(d.getDate() - dias);
        const off = d.getTimezoneOffset() * 60000;
        return new Date(d.getTime() - off).toISOString().slice(0, 10);
    }

    // SHA-256 en JavaScript puro (funciona también abriendo el HTML como archivo local)
    function sha256(texto) {
        const bytes = new TextEncoder().encode(texto);
        const K = [0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,
                   0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,
                   0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,
                   0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,
                   0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,
                   0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,
                   0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,
                   0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2];
        const H = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
        const len = bytes.length;
        const total = Math.ceil((len + 9) / 64) * 64;
        const buf = new Uint8Array(total);
        buf.set(bytes); buf[len] = 0x80;
        const view = new DataView(buf.buffer);
        view.setUint32(total - 8, Math.floor(len / 0x20000000));
        view.setUint32(total - 4, (len * 8) >>> 0);
        const rotr = function (x, n) { return (x >>> n) | (x << (32 - n)); };
        const W = new Uint32Array(64);
        for (let off = 0; off < total; off += 64) {
            for (let i = 0; i < 16; i++) W[i] = view.getUint32(off + i * 4);
            for (let i = 16; i < 64; i++) {
                const s0 = rotr(W[i-15], 7) ^ rotr(W[i-15], 18) ^ (W[i-15] >>> 3);
                const s1 = rotr(W[i-2], 17) ^ rotr(W[i-2], 19) ^ (W[i-2] >>> 10);
                W[i] = (W[i-16] + s0 + W[i-7] + s1) >>> 0;
            }
            let a = H[0], b = H[1], c = H[2], d = H[3], e = H[4], f = H[5], g = H[6], h = H[7];
            for (let i = 0; i < 64; i++) {
                const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25);
                const t1 = (h + S1 + ((e & f) ^ (~e & g)) + K[i] + W[i]) >>> 0;
                const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22);
                const t2 = (S0 + ((a & b) ^ (a & c) ^ (b & c))) >>> 0;
                h = g; g = f; f = e; e = (d + t1) >>> 0; d = c; c = b; b = a; a = (t1 + t2) >>> 0;
            }
            H[0] = (H[0] + a) >>> 0; H[1] = (H[1] + b) >>> 0; H[2] = (H[2] + c) >>> 0; H[3] = (H[3] + d) >>> 0;
            H[4] = (H[4] + e) >>> 0; H[5] = (H[5] + f) >>> 0; H[6] = (H[6] + g) >>> 0; H[7] = (H[7] + h) >>> 0;
        }
        return H.map(function (x) { return x.toString(16).padStart(8, '0'); }).join('');
    }

    // =========================================================================
    // 4. HUELLA / ID DEL DISPOSITIVO
    // =========================================================================
    function obtenerDeviceId() {
        let id = leerAlmacen(CONFIG.CLAVE_DEVICE);
        if (!id) {
            id = 'DV-' + hexAleatorio(6).toUpperCase();
            guardarAlmacen(CONFIG.CLAVE_DEVICE, id);
        }
        return id;
    }

    function detectarSO(ua) {
        if (/Windows NT 10/i.test(ua)) return 'Windows 10/11';
        if (/Windows/i.test(ua)) return 'Windows';
        if (/Android ([0-9.]+)/i.test(ua)) return 'Android ' + ua.match(/Android ([0-9.]+)/i)[1];
        if (/iPhone|iPad|iPod/i.test(ua)) return 'iOS';
        if (/Mac OS X/i.test(ua)) return 'macOS';
        if (/Linux/i.test(ua)) return 'Linux';
        return 'Desconocido';
    }

    function detectarNavegador(ua) {
        if (/Edg\//i.test(ua)) return 'Edge ' + (ua.match(/Edg\/([0-9]+)/) || [])[1];
        if (/OPR\//i.test(ua)) return 'Opera ' + (ua.match(/OPR\/([0-9]+)/) || [])[1];
        if (/Chrome\/([0-9]+)/i.test(ua) && !/Chromium/i.test(ua)) return 'Chrome ' + ua.match(/Chrome\/([0-9]+)/)[1];
        if (/Firefox\/([0-9]+)/i.test(ua)) return 'Firefox ' + ua.match(/Firefox\/([0-9]+)/)[1];
        if (/Safari\//i.test(ua)) return 'Safari';
        return 'Desconocido';
    }

    const DISPOSITIVO = (function () {
        const nav = window.navigator;
        const scr = window.screen || {};
        const ua = nav.userAgent || '';
        const estable = {
            ua: ua,
            plataforma: nav.platform || '',
            idioma: nav.language || '',
            idiomas: (nav.languages || []).join('|'),
            nucleos: nav.hardwareConcurrency || 0,
            memoria: nav.deviceMemory || 0,
            pantalla: (scr.width || 0) + 'x' + (scr.height || 0) + 'x' + (scr.colorDepth || 0),
            dpr: window.devicePixelRatio || 1,
            zona: (window.Intl && Intl.DateTimeFormat().resolvedOptions().timeZone) || '',
            touch: nav.maxTouchPoints || 0,
            movil: /Mobi|Android|iPhone|iPad/i.test(ua) ? 1 : 0
        };
        const huella = sha256(JSON.stringify(estable));
        const huellaCorta = huella.slice(0, 12).toUpperCase().replace(/(.{4})(?=.)/g, '$1-');
        return {
            id: obtenerDeviceId(),
            huella: huella,
            huellaCorta: huellaCorta,
            estable: estable,
            so: detectarSO(ua),
            navegador: detectarNavegador(ua),
            resumen: detectarSO(ua) + ' · ' + detectarNavegador(ua) + ' · ' + (scr.width || 0) + 'x' + (scr.height || 0)
        };
    })();

    function datosDispositivo() {
        return {
            id: DISPOSITIVO.id,
            huella: DISPOSITIVO.huella,
            huella_corta: DISPOSITIVO.huellaCorta,
            resumen: DISPOSITIVO.resumen,
            so: DISPOSITIVO.so,
            navegador: DISPOSITIVO.navegador,
            ua: DISPOSITIVO.estable.ua,
            pantalla: DISPOSITIVO.estable.pantalla,
            zona: DISPOSITIVO.estable.zona,
            idioma: DISPOSITIVO.estable.idioma,
            timestamp: new Date().toISOString()
        };
    }

    function renderDetalleDispositivo() {
        const filas = [
            ['ID de dispositivo', DISPOSITIVO.id],
            ['Huella (SHA-256)', DISPOSITIVO.huella],
            ['Huella corta', DISPOSITIVO.huellaCorta],
            ['Sistema operativo', DISPOSITIVO.so],
            ['Navegador', DISPOSITIVO.navegador],
            ['Pantalla', DISPOSITIVO.estable.pantalla + ' @' + DISPOSITIVO.estable.dpr + 'x'],
            ['Zona horaria', DISPOSITIVO.estable.zona],
            ['Idioma', DISPOSITIVO.estable.idioma],
            ['Núcleos / Memoria', DISPOSITIVO.estable.nucleos + ' / ' + (DISPOSITIVO.estable.memoria || 'n/d') + ' GB'],
            ['Touch', DISPOSITIVO.estable.touch],
            ['User-Agent', DISPOSITIVO.estable.ua]
        ];
        $('deviceDetailTable').innerHTML = filas.map(function (f) {
            return '<tr><td>' + escaparHTML(f[0]) + '</td><td>' + escaparHTML(f[1]) + '</td></tr>';
        }).join('');
    }

    // =========================================================================
    // 5. ÍNDICE DE MATERIALES (maestro de matrículas)
    // =========================================================================
    let MATERIALES = [];              // índice activo
    let MATERIALES_LISTO = false;
    let MATERIALES_ORIGEN = '';       // 'excel' | 'respaldo'
    let cargaMateriales = null;

    function leerMaestroEmbebido() {
        return N.parsearMaestroEmbebido(window.MAESTRO_EMBEBIDO_RAW || '');
    }

    function usarRespaldoEmbebido() {
        MATERIALES = N.construirIndice(leerMaestroEmbebido());
        MATERIALES_ORIGEN = 'respaldo';
        MATERIALES_LISTO = MATERIALES.length > 0;
        return MATERIALES_LISTO;
    }

    function usarCacheLocal() {
        try {
            const raw = leerAlmacen(CONFIG.CLAVE_MAESTRO_CACHE);
            if (!raw) return false;
            const cache = JSON.parse(raw);
            if (!cache || !Array.isArray(cache.filas) || !cache.filas.length) return false;
            MATERIALES = N.construirIndice(cache.filas);
            MATERIALES_ORIGEN = 'cache';
            MATERIALES_LISTO = MATERIALES.length > 0;
            return MATERIALES_LISTO;
        } catch (e) { return false; }
    }

    /** fetch con tiempo límite: si la red se cuelga, no bloquea la app. */
    async function fetchConTiempo(url, opciones, ms) {
        const limite = ms || 15000;
        const ctrl = new AbortController();
        const timer = setTimeout(function () { ctrl.abort(); }, limite);
        let timerDuro = null;
        const tope = new Promise(function (_, rechazar) {
            timerDuro = setTimeout(function () { rechazar(new Error('tiempo de espera agotado')); }, limite + 1000);
        });
        try {
            const opciones2 = Object.assign({}, opciones || {}, { signal: ctrl.signal });
            return await Promise.race([fetch(url, opciones2), tope]);
        } finally {
            clearTimeout(timer);
            clearTimeout(timerDuro);
        }
    }

    /**
     * Descarga un archivo del repositorio.
     * El orden importa: primero el mismo sitio (GitHub Pages lo sirve junto al
     * index.html), después raw.githubusercontent (un solo salto) y al final la
     * API de GitHub. Si algo está bloqueado por el proxy de la empresa, con el
     * primero alcanza y se evita el "ERR_CONNECTION_RESET" de api.github.com.
     */
    function armarFuentes(nombreArchivo, bust) {
        const relativa = nombreArchivo.split('/').map(encodeURIComponent).join('/');
        const absoluta = encodeURIComponent(nombreArchivo);
        const fuentes = [];
        // 1) El propio sitio (GitHub Pages): mismo dominio, sin saltos, inmune al proxy.
        if (location.protocol === 'http:' || location.protocol === 'https:') {
            fuentes.push({ url: './' + relativa + '?' + bust, api: false });
        }
        // 2) raw.githubusercontent.com (preserva subcarpetas como proyectos/indice.json)
        fuentes.push({ url: 'https://raw.githubusercontent.com/' + CONFIG.GH_USUARIO + '/' + CONFIG.GH_REPO + '/' + CONFIG.GH_RAMA + '/' + relativa + '?' + bust, api: false });
        // La API solo como último recurso: en muchas redes de empresa está bloqueada.
        if (!CONFIG.SIN_API_GITHUB) {
            fuentes.push({ url: 'https://api.github.com/repos/' + CONFIG.GH_USUARIO + '/' + CONFIG.GH_REPO + '/contents/' + relativa + '?ref=' + CONFIG.GH_RAMA + '&' + bust, api: true });
        }
        return fuentes;
    }

    async function descargarArchivoRepo(nombreArchivo, timeoutMs) {
        const bust = 't=' + Date.now() + '-' + Math.random().toString(16).slice(2);
        const fuentes = armarFuentes(nombreArchivo, bust);
        let ultimoError = null;
        for (let i = 0; i < fuentes.length; i++) {
            const fuente = fuentes[i];
            try {
                const res = await fetchConTiempo(fuente.url, {
                    cache: 'no-store',
                    headers: fuente.api ? { 'Accept': 'application/vnd.github.raw' } : {}
                }, timeoutMs);
                if (!res.ok) throw new Error('HTTP ' + res.status);
                let buffer = await res.arrayBuffer();
                const inicio = new TextDecoder().decode(buffer.slice(0, 48)).trimStart();
                if (inicio.startsWith('{')) {
                    const json = JSON.parse(new TextDecoder().decode(buffer));
                    if ((fuente.api || json.encoding === 'base64') && typeof json.content === 'string') {
                        const bin = atob(String(json.content || '').replace(/\s/g, ''));
                        const bytes = new Uint8Array(bin.length);
                        for (let j = 0; j < bin.length; j++) bytes[j] = bin.charCodeAt(j);
                        buffer = bytes.buffer;
                    }
                }
                return buffer;
            } catch (e) {
                ultimoError = e;
            }
        }
        throw new Error('No se pudo leer "' + nombreArchivo + '" del repositorio' + (ultimoError ? ' (' + ultimoError.message + ')' : '') + '.');
    }

    /** Lee el maestro de matrículas desde el Excel del repositorio (.xlsx o .xls). */
    async function leerMaestroDesdeRed() {
        let buffer = null;
        let ultimoError = null;
        for (const archivo of CONFIG.MAESTRO_ARCHIVOS) {
            try {
                buffer = await descargarArchivoRepo(archivo, 12000);
                break;
            } catch (e) { ultimoError = e; }
        }
        if (!buffer) throw ultimoError || new Error('No se encontró el maestro de matrículas.');
        await asegurarXlsx();
        const wb = XLSX.read(buffer, { type: 'array' });
        const hoja = wb.Sheets[wb.SheetNames[0]];
        const aoa = XLSX.utils.sheet_to_json(hoja, { header: 1, raw: false, defval: '' });
        const filas = [];
        for (let i = 0; i < aoa.length; i++) {
            const row = aoa[i] || [];
            if (i === 0 && /matr/i.test(String(row[0] || ''))) continue;   // cabecera
            const m = String(row[0] || '').trim();
            const d = String(row[1] || '').trim();
            const u = String(row[2] || '').trim() || 'Pieza';
            if (m && d) filas.push([m, d, u]);
        }
        if (!filas.length) throw new Error('El maestro no tenía filas válidas.');
        return filas;
    }

    /**
     * El índice queda disponible al instante (copia local o lista embebida) y se
     * actualiza en segundo plano con el Excel del repositorio. Así el buscador
     * nunca depende de la red ni se queda esperando.
     */
    function inicializarIndice() {
        if (!MATERIALES_LISTO) {
            if (!usarCacheLocal()) usarRespaldoEmbebido();
        }
        renderEstadoBuscador();
        cargaMateriales = (async function () {
            try {
                const filas = await leerMaestroDesdeRed();
                MATERIALES = N.construirIndice(filas);
                MATERIALES_ORIGEN = 'excel';
                MATERIALES_LISTO = true;
                guardarAlmacen(CONFIG.CLAVE_MAESTRO_CACHE, JSON.stringify({ ts: Date.now(), filas: filas }));
                renderEstadoBuscador();
                return true;
            } catch (e) {
                console.warn('[Pedidos MG] No se pudo leer el maestro del repositorio:', e.message);
                renderEstadoBuscador();
                return MATERIALES_LISTO;
            }
        })();
        return cargaMateriales;
    }

    /**
     * Los catálogos salen de los planes oficiales (Plan_de_Cuentas.xlsx,
     * Plan de Centros de Costos.xlsx, Plan_de_Usos.xls y
     * Plan de Ubicaciones Geograficas.xls → src/catalogos.js).
     * Si además existe cuentas_usos.xlsx en el repo, se suman sus códigos
     * (sirve para cuentas nuevas sin regenerar el build).
     */
    async function cargarCatalogosDesdeRepo() {
        try {
            const buffer = await descargarArchivoRepo(CONFIG.CATALOGOS_ARCHIVO, 8000);
            await asegurarXlsx();
            const wb = XLSX.read(buffer, { type: 'array' });
            const leerHoja = function (nombre) {
                if (!wb.SheetNames.includes(nombre)) return [];
                const aoa = XLSX.utils.sheet_to_json(wb.Sheets[nombre], { header: 1, raw: false, defval: '' });
                const filas = [];
                for (let i = 1; i < aoa.length; i++) {
                    const row = aoa[i] || [];
                    if (!row[0]) continue;
                    filas.push({ codigo: String(row[0]).trim(), nombre: String(row[1] || '').trim() });
                }
                return filas;
            };
            const cuentas = leerHoja('Cuentas');
            const centros = leerHoja('Centros');
            const usos = leerHoja('Usos');
            if (cuentas.length) CUENTAS = N.normalizarCuentas(CUENTAS.concat(cuentas), 0);
            if (centros.length) CENTROS = N.normalizarCentros(CENTROS.concat(centros));
            if (usos.length) USOS = N.normalizarUsos(USOS.concat(usos));
            cargarCatalogoCuentasUsos();
            console.info('[Pedidos MG] Catálogos ampliados desde ' + CONFIG.CATALOGOS_ARCHIVO + '.');
        } catch (e) {
            // Sin archivo extra se usan solo los planes oficiales: no es un error.
        }
    }

    function recargarMaestroDesdeRed() {
        renderEstadoBuscador('Actualizando el índice desde el repositorio...');
        cargaMateriales = null;
        return inicializarIndice();
    }

    function renderEstadoBuscador(mensaje) {
        const punto = $('buscadorPunto');
        const texto = $('buscadorTexto');
        const boton = $('buscadorRecargar');
        const contenedor = $('buscadorEstado');
        if (!punto || !texto) return;
        if (contenedor) contenedor.title = '';
        if (!MATERIALES_LISTO) {
            punto.className = 'punto local';
            texto.textContent = mensaje || 'Cargando el índice de materiales...';
            if (boton) boton.style.display = 'none';
            return;
        }
        const origenes = {
            excel: 'maestro del repositorio',
            cache: 'copia guardada en este equipo',
            respaldo: 'lista de respaldo del código'
        };
        const origen = origenes[MATERIALES_ORIGEN] || MATERIALES_ORIGEN;
        punto.className = 'punto' + (MATERIALES_ORIGEN === 'excel' ? '' : ' local');
        texto.textContent = (mensaje ? mensaje + ' ' : '') + 'Índice listo: ' +
            MATERIALES.length.toLocaleString('es-AR') + ' materiales (' + origen + ').';
        if (contenedor) contenedor.title = 'Índice: ' + MATERIALES.length + ' materiales · origen: ' + origen;
        if (boton) boton.style.display = MATERIALES_ORIGEN === 'excel' ? 'none' : 'inline';
    }

    // =========================================================================
    // 6. FILAS DE MATERIALES DEL PEDIDO
    // =========================================================================
    const itemsContainer = $('itemsContainer');
    let itemCount = 0;
    const MIN_ITEMS = 1;

    function actualizarContador() {
        const filas = itemsContainer.querySelectorAll('.item-row');
        const contador = $('itemsContador');
        if (contador) {
            contador.textContent = CONFIG.MAX_ITEMS > 0
                ? filas.length + ' de ' + CONFIG.MAX_ITEMS
                : filas.length + ' ítem(s) · sin límite';
        }
    }

    function updateRemoveButtons() {
        const rows = itemsContainer.querySelectorAll('.item-row');
        rows.forEach(function (row) {
            const btn = row.querySelector('.remove-item');
            if (btn) btn.disabled = (rows.length <= MIN_ITEMS);
        });
        actualizarContador();
    }

    function crearFilaItem() {
        const rowId = 'item-' + itemCount;
        const rowDiv = document.createElement('div');
        rowDiv.className = 'item-row';
        rowDiv.id = rowId;
        rowDiv.innerHTML =
            '<div class="material-col">' +
                '<input type="text" class="material-input" placeholder="Buscar material por nombre o matrícula..." autocomplete="off" spellcheck="false">' +
                '<input type="hidden" class="material-matricula" value="">' +
                '<input type="hidden" class="material-desc" value="">' +
                '<div class="matricula-linea"></div>' +
                '<div class="suggestions-box" id="sug-' + rowId + '"></div>' +
            '</div>' +
            '<div class="qty-col"><input type="text" class="qty-input" placeholder="Cant." inputmode="decimal" autocomplete="off"></div>' +
            '<div class="unit-col"><input type="text" class="unit-input" placeholder="Unidad" readonly></div>' +
            '<div class="action-col"><button type="button" class="remove-item btn-icon" title="Quitar material"><i class="fas fa-trash"></i></button></div>';
        itemsContainer.appendChild(rowDiv);
        itemCount++;

        const materialInput = rowDiv.querySelector('.material-input');
        const matriculaInput = rowDiv.querySelector('.material-matricula');
        const descInput = rowDiv.querySelector('.material-desc');
        const suggestionsBox = rowDiv.querySelector('.suggestions-box');
        const unitInput = rowDiv.querySelector('.unit-input');
        const qtyInput = rowDiv.querySelector('.qty-input');
        const matriculaLinea = rowDiv.querySelector('.matricula-linea');

        let resultadosActuales = [];
        let indiceActivo = -1;

        function limpiarSeleccion() {
            matriculaInput.value = '';
            descInput.value = '';
            unitInput.value = '';
            matriculaLinea.innerHTML = '';
            rowDiv.classList.remove('seleccionado');
        }

        function mostrarMatricula(material) {
            matriculaLinea.innerHTML = '<span style="font-size:0.72rem; color:var(--text-muted);">Matrícula</span>' +
                '<span class="chip">' + escaparHTML(material.matricula) + '</span>' +
                '<span style="font-size:0.72rem; color:var(--text-muted);">·</span>' +
                '<span class="chip um">' + escaparHTML(material.um) + '</span>';
            rowDiv.classList.add('seleccionado');
        }

        function marcarActivo(i) {
            const nodos = suggestionsBox.querySelectorAll('.sug-item');
            nodos.forEach(function (n, k) { n.classList.toggle('activo', k === i); });
            indiceActivo = i;
            if (i >= 0 && nodos[i]) nodos[i].scrollIntoView({ block: 'nearest' });
        }

        function elegir(material) {
            materialInput.value = material.descripcion;
            matriculaInput.value = material.matricula;
            descInput.value = material.descripcion;
            unitInput.value = material.um;
            mostrarMatricula(material);
            suggestionsBox.style.display = 'none';
            suggestionsBox.innerHTML = '';
            indiceActivo = -1;
            qtyInput.focus();
        }

        function renderSugerencias(lista, total) {
            resultadosActuales = lista;
            indiceActivo = -1;
            if (!lista.length) {
                suggestionsBox.innerHTML = '<div class="sug-vacio">Sin coincidencias. Probá con otra palabra o con la matrícula.</div>';
                suggestionsBox.style.display = 'block';
                return;
            }
            const cuantos = (total && total > lista.length)
                ? '<div class="sug-pie">' + lista.length + ' de ' + total +
                  ' materiales que coinciden · seguí escribiendo para afinar</div>'
                : '';
            suggestionsBox.innerHTML = lista.map(function (m, i) {
                return '<div class="sug-item" data-i="' + i + '" title="' + escaparHTML(m.descripcion) + '">' +
                    '<span class="sug-matricula">' + escaparHTML(m.matricula) + '</span>' +
                    '<span class="sug-desc">' + escaparHTML(m.descripcion) + '</span>' +
                    '<span class="sug-um">' + escaparHTML(m.um) + '</span>' +
                '</div>';
            }).join('') + cuantos;
            suggestionsBox.style.display = 'block';
            suggestionsBox.querySelectorAll('.sug-item').forEach(function (div) {
                div.addEventListener('mousedown', function (ev) {
                    ev.preventDefault();
                    elegir(resultadosActuales[Number(div.dataset.i)]);
                });
            });
        }

        materialInput.addEventListener('input', function () {
            const query = materialInput.value;
            limpiarSeleccion();
            matriculaLinea.innerHTML = '';
            if (query.trim().length < 2) {
                suggestionsBox.style.display = 'none';
                suggestionsBox.innerHTML = '';
                return;
            }
            buscarYMostrar(query);
        });

        function buscarYMostrar(consulta) {
            // Se piden muchos resultados y se muestran los primeros: así el aviso
            // "N de M" es real y la matrícula parcial ("0329") lista todo el grupo.
            const todos = N.buscarEnIndice(MATERIALES, consulta, CONFIG.MAX_SUGERENCIAS_TOTAL);
            renderSugerencias(todos.slice(0, CONFIG.MAX_SUGERENCIAS_VISIBLES), todos.length);
        }

        materialInput.addEventListener('focus', function () {
            if (materialInput.value.trim().length >= 2) {
                buscarYMostrar(materialInput.value);
            }
        });

        materialInput.addEventListener('keydown', function (e) {
            if (suggestionsBox.style.display === 'none' || !resultadosActuales.length) return;
            if (e.key === 'ArrowDown') { e.preventDefault(); marcarActivo(Math.min(indiceActivo + 1, resultadosActuales.length - 1)); }
            else if (e.key === 'ArrowUp') { e.preventDefault(); marcarActivo(Math.max(indiceActivo - 1, 0)); }
            else if (e.key === 'Enter') { e.preventDefault(); if (indiceActivo >= 0) elegir(resultadosActuales[indiceActivo]); }
            else if (e.key === 'Escape') { suggestionsBox.style.display = 'none'; }
        });

        materialInput.addEventListener('blur', function () {
            setTimeout(function () {
                suggestionsBox.style.display = 'none';
                // Si escribió la descripción completa o la matrícula exacta, se completa sola.
                if (!matriculaInput.value) {
                    const texto = materialInput.value.trim();
                    if (!texto) return;
                    let exacto = N.buscarExacto(MATERIALES, texto);
                    if (!exacto) {
                        const porMatricula = N.buscarPorMatricula(MATERIALES, texto);
                        if (porMatricula) exacto = porMatricula;
                    }
                    if (exacto) elegir(exacto);
                }
            }, 160);
        });

        qtyInput.addEventListener('input', function () {
            qtyInput.value = qtyInput.value.replace(/[^0-9.,]/g, '');
        });

        rowDiv.querySelector('.remove-item').addEventListener('click', function () {
            if (itemsContainer.children.length <= MIN_ITEMS) { showToast('Debe haber al menos un material.', true); return; }
            rowDiv.remove();
            updateRemoveButtons();
        });

        updateRemoveButtons();
        if (!sesion) rowDiv.querySelectorAll('input').forEach(function (i) { i.disabled = true; });
    }

    // =========================================================================
    // 7. IDENTIFICACIÓN: LEGAJO + PIN (mismo criterio que Materiales No Matriculados)
    // =========================================================================
    let sesion = null;
    let intentosFallidos = 0;
    let bloqueadoHasta = 0;
    let pasoActual = 'legajo';
    let empleadoActual = null;
    let cargaEmpleados = null;

    function esAdmin(legajo) {
        return Object.prototype.hasOwnProperty.call(ADMIN_PINES, normalizarLegajo(legajo));
    }

    function esEncargado(legajo) {
        return Object.prototype.hasOwnProperty.call(ENCARGADO_SUMINISTRO, normalizarLegajo(legajo));
    }

    function esCargaSoloNuevos(legajo) {
        const l = normalizarLegajo(legajo);
        return Object.prototype.hasOwnProperty.call(CARGA_PROYECTOS_SOLO_NUEVOS, l) && !esEncargado(l);
    }

    /** Quién puede subir PDF/Excel de proyectos: Enzo Eckert (11123) y Leandro Vera (10246, solo nuevos). */
    function puedeCargarProyectos(legajo) {
        return esEncargado(legajo) || esCargaSoloNuevos(legajo);
    }

    /** Quién puede despachar/entregar pedidos: el encargado de suministro y los administradores. */
    function puedeDespachar(legajo) {
        return esEncargado(legajo) || esAdmin(legajo);
    }

    /** Consulta: ve todos los pedidos, pero no opera sobre ellos. */
    function esConsulta(legajo) {
        return Object.prototype.hasOwnProperty.call(CONSULTA_PEDIDOS, normalizarLegajo(legajo));
    }

    /** Quién puede VER todos los pedidos (los de cualquier usuario). */
    function puedeVerTodos(legajo) {
        return puedeDespachar(legajo) || esConsulta(legajo);
    }

    function puedeResetearPin(adminLegajo, legajoObjetivo) {
        const admin = ADMIN_PINES[normalizarLegajo(adminLegajo)];
        if (!admin) return false;
        if (admin.alcance === 'todos') return true;
        return admin.protegidos.indexOf(normalizarLegajo(legajoObjetivo)) === -1;
    }

    function motivoNoReset(adminLegajo, legajoObjetivo) {
        if (!ADMIN_PINES[normalizarLegajo(adminLegajo)]) return 'Tu legajo no está autorizado para restablecer PIN.';
        return 'Solo ' + ADMIN_PINES['12684'].nombre + ' o ' + ADMIN_PINES['16088'].nombre +
            ' pueden restablecer el PIN del legajo ' + normalizarLegajo(legajoObjetivo) + '.';
    }

    function buscarEmpleado(legajo) {
        const l = normalizarLegajo(legajo);
        return empleados.find(function (e) { return normalizarLegajo(e.legajo) === l; }) || null;
    }

    // No bloquea el ingreso: la lista interna está embebida y la hoja Empleados
    // del registro se suma en segundo plano (con un tope de 4 segundos).
    function listaEmpleados() {
        if (!cargaEmpleados) cargaEmpleados = cargarEmpleadosDesdeRegistro();
        return Promise.race([
            cargaEmpleados,
            new Promise(function (resolver) { setTimeout(resolver, 4000); })
        ]);
    }

    function crearSal() { return hexAleatorio(4); }

    function hashPin(sal, legajo, pin) {
        return sha256(sal + '|' + normalizarLegajo(legajo) + '|' + String(pin).trim());
    }

    function leerPinPendiente(legajo) {
        try {
            const raw = leerAlmacen(CONFIG.CLAVE_PIN_PENDIENTE);
            if (!raw) return null;
            const p = JSON.parse(raw);
            if (!p || normalizarLegajo(p.legajo) !== normalizarLegajo(legajo)) return null;
            if (Date.now() - (p.ts || 0) > 7 * 24 * 3600 * 1000) return null;
            return p;
        } catch (e) { return null; }
    }

    function guardarPinPendiente(legajo, sal, hash) {
        guardarAlmacen(CONFIG.CLAVE_PIN_PENDIENTE, JSON.stringify({ legajo: normalizarLegajo(legajo), sal: sal, hash: hash, ts: Date.now() }));
    }

    function borrarPinPendiente() {
        try { localStorage.removeItem(CONFIG.CLAVE_PIN_PENDIENTE); } catch (e) {}
    }

    // La celda PIN admite: "SAL$HASH" (actual) · hash de 64 hex · texto plano
    function estadoPin(emp) {
        const valor = emp && emp.pin !== undefined && emp.pin !== null ? String(emp.pin).trim() : '';
        if (valor.indexOf('$') > 0) {
            const partes = valor.split('$');
            if (partes.length === 2 && partes[1]) return { tipo: 'sal', sal: partes[0], hash: partes[1].toLowerCase(), origen: 'registro' };
        }
        if (/^[a-f0-9]{64}$/i.test(valor)) return { tipo: 'hash', hash: valor.toLowerCase(), origen: 'registro' };
        if (valor) return { tipo: 'plano', valor: valor, origen: 'registro' };
        const pend = leerPinPendiente(emp.legajo);
        if (pend) return { tipo: 'sal', sal: pend.sal, hash: pend.hash, origen: 'local' };
        return { tipo: 'sin' };
    }

    function pinCoincide(pin, emp) {
        const p = String(pin || '').trim();
        if (!p) return false;
        const estado = estadoPin(emp);
        if (estado.tipo === 'sin') return false;
        if (estado.tipo === 'sal') return hashPin(estado.sal, emp.legajo, p) === estado.hash;
        if (estado.tipo === 'hash') return sha256(p) === estado.hash;
        if (estado.tipo === 'plano') {
            if (estado.valor === p) return true;
            if (/^[0-9]+$/.test(estado.valor) && /^[0-9]+$/.test(p)) return Number(estado.valor) === Number(p);
            return false;
        }
        return false;
    }

    // ---- Envío al backend ----
    /**
     * URL del backend. Se puede fijar en CONFIG.URL_APPS_SCRIPT (queda para todos)
     * o guardar desde la app (Ayuda → Conexión con el almacén), que la deja en
     * este navegador. Lo guardado desde la app tiene prioridad.
     */
    /** ¿El error significa "no hay backend configurado" (con cualquiera de sus textos)? */
    function esFaltaBackend(motivo) {
        return /falta configurar la URL|Falta conectar el almacén|Falta la direcci[oó]n del backend|CONFIG\.URL_APPS_SCRIPT/i.test(String(motivo || ''));
    }

    function urlBackend() {
        let guardada = '';
        try { guardada = String(localStorage.getItem(CONFIG.CLAVE_BACKEND) || '').trim(); } catch (e) { guardada = ''; }
        if (!guardada) return CONFIG.URL_APPS_SCRIPT;
        return /^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(guardada) ? guardada : '';
    }

    function describirUrlBackend() {
        if (!urlBackend()) return 'sin configurar';
        return CONFIG.URL_APPS_SCRIPT && urlBackend() === CONFIG.URL_APPS_SCRIPT ? 'configurada' : 'configurada en este navegador';
    }

    function iniciarConfiguradorBackend() {
        const entrada = $('backendUrl');
        const estado = $('backendEstado');
        if (!entrada || !estado) return;

        function refrescar() {
            const url = urlBackend();
            entrada.value = url;
            if (url) {
                estado.className = 'config-backend-estado ok';
                estado.innerHTML = '<i class="fas fa-circle-check"></i> Backend ' + describirUrlBackend() + '. Los pedidos ya se pueden enviar.';
            } else {
                estado.className = 'config-backend-estado error';
                estado.innerHTML = '<i class="fas fa-triangle-exclamation"></i> Todavía no hay backend: los pedidos no se pueden enviar. ' +
                    'Pegá la dirección del Web App de Apps Script (termina en <code>/exec</code>).';
            }
        }

        $('backendGuardar').addEventListener('click', function () {
            const valor = String(entrada.value || '').trim();
            if (!/^https:\/\/script\.google\.com\/macros\/s\/[A-Za-z0-9_-]+\/exec$/.test(valor)) {
                showToast('La dirección tiene que empezar con https://script.google.com/macros/s/ y terminar en /exec.', true);
                entrada.focus();
                return;
            }
            try { localStorage.setItem(CONFIG.CLAVE_BACKEND, valor); } catch (e) { /* modo privado */ }
            refrescar();
            showToast('Conexión guardada en este navegador.');
        });

        const borrar = $('backendBorrar');
        if (borrar) borrar.addEventListener('click', function () {
            try { localStorage.removeItem(CONFIG.CLAVE_BACKEND); } catch (e) { /* nada */ }
            refrescar();
            showToast('Se borró la dirección guardada.');
        });

        refrescar();
    }

    async function enviarAlBackend(payload) {
        const url = urlBackend();
        if (!url) {
            throw new Error('Falta conectar el almacén: abrí «Ayuda» → «Conexión con el almacén» y pegá la dirección del backend.');
        }
        const res = await fetch(url, {
            method: 'POST',
            headers: { 'Content-Type': 'text/plain;charset=utf-8' },
            body: JSON.stringify(payload)
        });
        if (!res.ok) throw new Error('No se pudo conectar con el servidor (HTTP ' + res.status + ').');
        return leerRespuestaBackend(res);
    }

    async function leerRespuestaBackend(res) {
        try {
            const texto = await res.text();
            if (!texto) return { ok: true };
            const data = JSON.parse(texto);
            if (data && typeof data === 'object') {
                if (data.ok === false) {
                    return Object.assign({}, data, { ok: false, motivo: data.motivo || data.detalle || 'rechazado', data: data });
                }
                return Object.assign({}, data, { ok: true, data: data });
            }
            return { ok: true };
        } catch (e) {
            return { ok: true };
        }
    }

    async function enviarAccionPin(payload) {
        const cuerpo = Object.assign({ fecha: fechaHoraLocal() }, payload, { dispositivo: datosDispositivo() });
        return enviarAlBackend(cuerpo);
    }

    // Comprueba en segundo plano que el PIN llegó al Excel del registro
    async function confirmarPinEnRegistro(legajo, hashEsperado, mensajeOk, mensajeAviso) {
        const esperado = String(hashEsperado || '').toLowerCase();
        for (let i = 0; i < 8; i++) {
            await new Promise(function (r) { setTimeout(r, 20000); });
            try {
                const { workbook } = await leerRegistro();
                if (!workbook.SheetNames.includes('Empleados')) continue;
                const filas = XLSX.utils.sheet_to_json(workbook.Sheets['Empleados'], { header: 1 });
                for (let f = 1; f < filas.length; f++) {
                    const row = filas[f] || [];
                    if (normalizarLegajo(row[0]) !== normalizarLegajo(legajo)) continue;
                    const celda = String(row[2] === undefined || row[2] === null ? '' : row[2]).trim().toLowerCase();
                    if (esperado === '' ? celda === '' : celda.endsWith(esperado)) {
                        cargaEmpleados = cargarEmpleadosDesdeRegistro();
                        showToast(mensajeOk);
                        return true;
                    }
                    break;
                }
            } catch (e) { /* reintenta */ }
        }
        showToast(mensajeAviso, true);
        return false;
    }

    // ---- Pantalla ----
    function mostrarPaso(paso) {
        pasoActual = paso;
        $('pasoLegajo').style.display = paso === 'legajo' ? 'block' : 'none';
        $('pasoPin').style.display = paso === 'pin' ? 'block' : 'none';
        $('pasoCrearPin').style.display = paso === 'crear' ? 'block' : 'none';
        $('loginError').textContent = '';
        if (paso === 'legajo') setTimeout(function () { $('legajoInput').focus(); }, 80);
        if (paso === 'pin') setTimeout(function () { $('pinInput').focus(); }, 80);
        if (paso === 'crear') setTimeout(function () { $('pinNuevo').focus(); }, 80);
    }

    function abrirLogin(mensaje) {
        $('loginError').textContent = mensaje || '';
        $('legajoInput').value = '';
        $('pinInput').value = '';
        $('pinNuevo').value = '';
        $('pinNuevo2').value = '';
        empleadoActual = null;
        $('loginModal').style.display = 'flex';
        mostrarPaso('legajo');
        if (mensaje) $('loginError').textContent = mensaje;
    }

    function mostrarEmpleadoEnPaso(emp) {
        $('pinNombre').textContent = emp.nombre;
        $('pinLegajoMostrar').textContent = normalizarLegajo(emp.legajo);
        $('crearNombre').textContent = emp.nombre;
        $('crearLegajoMostrar').textContent = normalizarLegajo(emp.legajo);
    }

    async function continuarConLegajo() {
        const legajo = normalizarLegajo($('legajoInput').value);
        if (!legajo) { $('loginError').textContent = 'Ingresá tu número de legajo.'; $('legajoInput').focus(); return; }

        $('btnLegajo').disabled = true;
        $('btnLegajoText').textContent = 'Verificando...';
        const emp = buscarEmpleado(legajo) || (await listaEmpleados(), buscarEmpleado(legajo));
        $('btnLegajo').disabled = false;
        $('btnLegajoText').textContent = 'Continuar';

        if (!emp) {
            $('loginError').textContent = 'No encontramos ese legajo. Verificalo o consultá con el responsable del almacén.';
            return;
        }
        if (emp.activo === false) {
            $('loginError').textContent = 'El legajo está inactivo. Consultá con el responsable del almacén.';
            return;
        }
        empleadoActual = emp;
        mostrarEmpleadoEnPaso(emp);
        const estado = estadoPin(emp);
        if (estado.tipo === 'sin') mostrarPaso('crear');
        else { $('pinInput').value = ''; mostrarPaso('pin'); }
    }

    async function ingresarConPin() {
        if (!empleadoActual) { mostrarPaso('legajo'); return; }
        if (Date.now() < bloqueadoHasta) {
            $('loginError').textContent = 'Demasiados intentos. Esperá ' + Math.ceil((bloqueadoHasta - Date.now()) / 1000) + ' s.';
            return;
        }
        const pin = $('pinInput').value.trim();
        if (!pin) { $('loginError').textContent = 'Ingresá tu PIN.'; $('pinInput').focus(); return; }

        if (!pinCoincide(pin, empleadoActual)) {
            intentosFallidos++;
            if (intentosFallidos >= CONFIG.MAX_INTENTOS) {
                bloqueadoHasta = Date.now() + 60000;
                intentosFallidos = 0;
                $('loginError').textContent = 'Demasiados intentos fallidos. Esperá 1 minuto.';
            } else {
                $('loginError').textContent = 'PIN incorrecto.' + (intentosFallidos >= 3 ? ' (' + (CONFIG.MAX_INTENTOS - intentosFallidos) + ' intentos restantes)' : '');
            }
            $('pinInput').value = '';
            $('pinInput').focus();
            return;
        }

        if (CONFIG.USAR_VALIDACION_SERVIDOR) {
            const srv = await validarEnServidor(empleadoActual.legajo, pin);
            if (srv.soportado && !srv.ok) {
                $('loginError').textContent = 'El servidor rechazó las credenciales.';
                return;
            }
        }
        intentosFallidos = 0;
        finalizarIngreso(empleadoActual);
    }

    async function crearPin() {
        if (!empleadoActual) { mostrarPaso('legajo'); return; }
        const pin1 = $('pinNuevo').value.trim();
        const pin2 = $('pinNuevo2').value.trim();
        if (!/^[0-9]{4,8}$/.test(pin1)) {
            $('loginError').textContent = 'El PIN debe tener entre 4 y 8 dígitos.';
            $('pinNuevo').focus();
            return;
        }
        if (pin1 !== pin2) {
            $('loginError').textContent = 'Los PIN no coinciden.';
            $('pinNuevo2').focus();
            return;
        }

        const sal = crearSal();
        const hash = hashPin(sal, empleadoActual.legajo, pin1);
        const btn = $('btnCrearPinText');
        btn.textContent = 'Guardando...';
        $('btnCrearPin').disabled = true;

        try {
            const resp = await enviarAccionPin({
                accion: 'pin_establecer',
                legajo: normalizarLegajo(empleadoActual.legajo),
                sal: sal,
                pin_hash: hash,
                usuario: empleadoActual.nombre,
                operacion: 'PIN_ESTABLECIDO'
            });
            if (resp.ok === false) throw new Error(resp.motivo || 'El servidor rechazó el alta del PIN.');

            guardarPinPendiente(empleadoActual.legajo, sal, hash);
            empleadoActual.pin = sal + '$' + hash;
            finalizarIngreso(empleadoActual);
            showToast('✅ PIN creado. Guardándolo en el servidor...');
            confirmarPinEnRegistro(
                empleadoActual.legajo, hash,
                '✅ Tu PIN quedó guardado. La próxima vez ingresá con legajo + PIN.',
                '⚠ El PIN funciona en este equipo, pero todavía no se sincronizó. Si no podés entrar desde otro equipo, avisá a un administrador.'
            );
        } catch (e) {
            const motivo = String(e.message || '');
            if (esFaltaBackend(motivo)) {
                // Todavía no se configuró el backend: el PIN queda solo en este equipo.
                guardarPinPendiente(empleadoActual.legajo, sal, hash);
                empleadoActual.pin = sal + '$' + hash;
                finalizarIngreso(empleadoActual);
                showToast('⚠ PIN guardado solo en este equipo: falta configurar el backend (Apps Script) para usarlo en otros.', true);
                return;
            }
            $('loginError').textContent = /rechaz|payload|inválid|invalid/i.test(motivo)
                ? 'No se pudo guardar el PIN: el servidor no lo aceptó. Avisá al administrador del almacén (revisar Code.gs en Apps Script).'
                : 'No se pudo guardar el PIN (' + (motivo || 'sin conexión') + '). Revisá la conexión e intentá de nuevo.';
        } finally {
            btn.textContent = 'Guardar PIN e ingresar';
            $('btnCrearPin').disabled = false;
        }
    }

    function finalizarIngreso(emp) {
        guardarSesion({ legajo: normalizarLegajo(emp.legajo), nombre: emp.nombre });
        $('loginModal').style.display = 'none';
        aplicarSesionUI();
        showToast('✅ Bienvenido/a ' + emp.nombre + ' (Leg. ' + normalizarLegajo(emp.legajo) + ')');
    }

    async function validarEnServidor(legajo, pin) {
        try {
            const ctrl = new AbortController();
            const timer = setTimeout(function () { ctrl.abort(); }, 8000);
            const res = await fetch(urlBackend(), {
                method: 'POST',
                headers: { 'Content-Type': 'text/plain;charset=utf-8' },
                body: JSON.stringify({ accion: 'login', legajo: legajo, pin: pin }),
                signal: ctrl.signal
            });
            clearTimeout(timer);
            const data = await res.json();
            if (data && data.ok === true) return { soportado: true, ok: true, nombre: data.nombre || '' };
            if (data && data.ok === false) return { soportado: true, ok: false, motivo: data.motivo || 'credenciales' };
            return { soportado: false };
        } catch (e) {
            return { soportado: false };
        }
    }

    // ---- Sesión ----
    function guardarSesion(datos) {
        sesion = {
            legajo: datos.legajo,
            nombre: datos.nombre,
            admin: esAdmin(datos.legajo),
            inicio: Date.now(),
            vence: Date.now() + CONFIG.HORAS_SESION * 3600 * 1000,
            dispositivo_id: DISPOSITIVO.id,
            dispositivo_huella: DISPOSITIVO.huella
        };
        try { sessionStorage.setItem(CONFIG.CLAVE_SESION, JSON.stringify(sesion)); } catch (e) {}
    }

    function recuperarSesion() {
        try {
            const raw = sessionStorage.getItem(CONFIG.CLAVE_SESION);
            if (!raw) return null;
            const s = JSON.parse(raw);
            if (!s || !s.legajo || !s.vence || Date.now() > s.vence) return null;
            return s;
        } catch (e) { return null; }
    }

    function cerrarSesion(mensaje) {
        sesion = null;
        try { sessionStorage.removeItem(CONFIG.CLAVE_SESION); } catch (e) {}
        $('sessionBar').style.display = 'none';
        $('usuarioDisplay').value = '';
        $('adminPinBtn').style.display = 'none';
        $('verMisPedidosBtn').style.display = 'none';
        $('verDespachoBtn').style.display = 'none';
        $('verPedidosBtn').style.display = 'none';
        $('misPedidosModal').style.display = 'none';
        $('despachoModal').style.display = 'none';
        $('pedidosModal').style.display = 'none';
        modeBadge.textContent = 'Identifíquese con su legajo';
        modeBadge.style.color = 'var(--text-muted)';
        aplicarBloqueoUI();
        abrirLogin(mensaje);
    }

    function aplicarSesionUI() {
        if (!sesion) return;
        $('sessionBar').style.display = 'flex';
        $('sessionNombre').textContent = sesion.nombre;
        $('sessionLegajo').textContent = sesion.legajo;
        const restante = Math.max(0, Math.round((sesion.vence - Date.now()) / 3600000));
        $('sessionValidez').textContent = restante > 0 ? 'sesión válida ~' + restante + ' h' : 'sesión por vencer';
        $('usuarioDisplay').value = sesion.nombre + ' — Leg. ' + sesion.legajo;
        $('deviceChipText').textContent = DISPOSITIVO.id + ' · ' + DISPOSITIVO.huellaCorta;
        $('adminPinBtn').style.display = esAdmin(sesion.legajo) ? 'inline-flex' : 'none';
        if ($('verProyectosBtn')) $('verProyectosBtn').style.display = 'inline-flex';
        if ($('proyectosBanner')) $('proyectosBanner').style.display = 'flex';
        if ($('cargarProyectoBannerBtn')) $('cargarProyectoBannerBtn').style.display = puedeCargarProyectos(sesion.legajo) ? 'inline-flex' : 'none';
        // "Mis pedidos" se llama distinto si además puede ver los de todos.
        $('verMisPedidosBtn').style.display = 'inline-flex';
        $('verMisPedidosBtn').innerHTML = puedeVerTodos(sesion.legajo)
            ? '<i class="fas fa-list-check"></i> Pedidos y estados'
            : '<i class="fas fa-list-check"></i> Mis pedidos';
        $('verMisPedidosBtn').title = puedeVerTodos(sesion.legajo)
            ? 'Todos los pedidos del almacén, de cualquier usuario'
            : 'Los pedidos que cargaste vos';
        $('verDespachoBtn').style.display = puedeDespachar(sesion.legajo) ? 'inline-flex' : 'none';
        // "Pedidos del almacén": los administradores ven y operan; Grimaldi,
        // Estebenet y Giménez ven todo en modo consulta (sin botones de acción).
        $('verPedidosBtn').style.display = puedeVerTodos(sesion.legajo) ? 'inline-flex' : 'none';
        if ($('verPedidosBtn')) {
            $('verPedidosBtn').innerHTML = puedeDespachar(sesion.legajo)
                ? '<i class="fas fa-history"></i> Pedidos del almacén'
                : '<i class="fas fa-list-check"></i> Todos los pedidos';
            $('verPedidosBtn').title = puedeDespachar(sesion.legajo)
                ? 'Ver todos los pedidos y operar sobre ellos'
                : 'Ver todos los pedidos y su estado (solo consulta)';
        }
        if (!puedeVerTodos(sesion.legajo)) $('pedidosModal').style.display = 'none';
        if (!puedeDespachar(sesion.legajo)) $('despachoModal').style.display = 'none';
        if (typeof precargarResumenProyectos === 'function') precargarResumenProyectos();
        $('despachoTitulo').textContent = esEncargado(sesion.legajo) ? 'Despacho · Encargado de suministro' : 'Despacho de pedidos';
        modeBadge.textContent = 'Listo para cargar el pedido';
        modeBadge.style.color = 'var(--text-muted)';
        aplicarBloqueoUI();
    }

    function aplicarBloqueoUI() {
        const tiene = !!sesion;
        if (!tiene) {
            if ($('verProyectosBtn')) $('verProyectosBtn').style.display = 'none';
            if ($('proyectosBanner')) $('proyectosBanner').style.display = 'none';
            if ($('cargarProyectoBannerBtn')) $('cargarProyectoBannerBtn').style.display = 'none';
            if ($('proyectosModal')) $('proyectosModal').style.display = 'none';
        }
        $('enviarPedidoBtn').disabled = !tiene;
        $('observacionesPedido').disabled = !tiene;
        ['cuenta', 'centroCosto', 'usoCodigo', 'ubicacion', 'cuentaValor', 'centroCostoValor',
            'usoCodigoValor', 'ubicacionValor'].forEach(function (id) {
            const el = $(id);
            if (el) el.disabled = !tiene;
        });
        $('fecha').disabled = !tiene;
        $('codigoObra').disabled = !tiene;
        $('addItemBtn').disabled = !tiene;
        itemsContainer.querySelectorAll('input').forEach(function (i) { i.disabled = !tiene; });
    }

    // =========================================================================
    // 8. CÓDIGO DE OBRA (8 caracteres alfanuméricos)
    // =========================================================================
    const codigoObra = $('codigoObra');
    const obraHint = $('obraHint');

    function evaluarObra() {
        // La obra fija (Mantenimiento = 00000000) no depende de lo que haya en pantalla.
        if (valoresFijos.obra) {
            codigoObra.value = valoresFijos.obra;
            codigoObra.classList.add('valido');
            codigoObra.classList.remove('invalido');
            codigoObra.setAttribute('aria-invalid', 'false');
            return { ok: true, valor: valoresFijos.obra, mensaje: 'Obra fija ' + valoresFijos.obra + '.' };
        }
        const valorOriginal = codigoObra.value;
        const limpio = N.normalizarObra(valorOriginal);
        if (codigoObra.value !== limpio) codigoObra.value = limpio;
        const v = N.validarObra(limpio);
        codigoObra.classList.toggle('valido', v.ok);
        codigoObra.classList.toggle('invalido', !!limpio && !v.ok);
        obraHint.className = 'obra-hint' + (v.ok ? ' ok' : (limpio ? ' error' : ''));
        if (!limpio) {
            obraHint.innerHTML = '<i class="fas fa-circle-info"></i> 8 caracteres alfanuméricos (letras y números).';
        } else if (v.ok) {
            obraHint.innerHTML = '<i class="fas fa-circle-check"></i> ' + escaparHTML(v.mensaje);
        } else {
            obraHint.innerHTML = '<i class="fas fa-triangle-exclamation"></i> ' + escaparHTML(v.mensaje);
        }
        codigoObra.setAttribute('aria-invalid', v.ok ? 'false' : 'true');
        return v;
    }

    // =========================================================================
    // 9. VALIDACIÓN Y ENVÍO DEL PEDIDO
    // =========================================================================
    function generarNroPedido() {
        const d = new Date();
        const p = function (n) { return String(n).padStart(2, '0'); };
        return 'P-' + d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + '-' + p(d.getHours()) + p(d.getMinutes()) + p(d.getSeconds()) + '-' + Math.floor(1000 + Math.random() * 9000);
    }

    function marcarError(input) {
        input.classList.add('error-shake');
        setTimeout(function () { input.classList.remove('error-shake'); }, 450);
    }

    function validateAndCollect() {
        if (!sesion) { abrirLogin('Tenés que identificarte con tu legajo para hacer un pedido.'); return null; }
        if (!$('fecha').value) { showToast('La fecha es obligatoria.', true); $('fecha').focus(); return null; }

        const obra = evaluarObra();
        if (!obra.ok) { showToast(obra.mensaje, true); codigoObra.focus(); return null; }

        const cuenta = valorCombo('cuenta');
        const vCuenta = N.validarCuenta(cuenta, CUENTAS);
        if (!vCuenta.ok) { showToast(vCuenta.mensaje, true); $('cuenta').focus(); return null; }
        const cc = N.validarCentroCosto(valorCombo('centroCosto') || $('centroCosto').value, CENTROS);
        if (!cc.ok) { showToast(cc.mensaje, true); $('centroCosto').focus(); return null; }
        const uso = valorCombo('usoCodigo');
        const vUso = N.validarUso(uso, USOS);
        if (!vUso.ok) { showToast(vUso.mensaje, true); $('usoCodigo').focus(); return null; }
        const ubicacion = valorCombo('ubicacion');
        const vUbicacion = N.validarUbicacion(ubicacion, UBICACIONES);
        if (!vUbicacion.ok) { showToast(vUbicacion.mensaje, true); $('ubicacion').focus(); return null; }
        const ubicacionCodigo = vUbicacion.valor;
        const observaciones = $('observacionesPedido').value.replace(/\s+/g, ' ').trim();
        if (observaciones.length < 3) {
            showToast('El código y las observaciones son obligatorios (mínimo 3 caracteres).', true);
            $('observacionesPedido').focus();
            return null;
        }

        const filas = itemsContainer.querySelectorAll('.item-row');
        const items = [];
        let primerError = '';
        let inputError = null;

        filas.forEach(function (row) {
            const materialInput = row.querySelector('.material-input');
            const matriculaInput = row.querySelector('.material-matricula');
            const descInput = row.querySelector('.material-desc');
            const qtyInput = row.querySelector('.qty-input');
            const unitInput = row.querySelector('.unit-input');
            let material = null;

            if (matriculaInput.value) {
                material = N.buscarPorMatricula(MATERIALES, matriculaInput.value);
            } else {
                material = N.buscarExacto(MATERIALES, materialInput.value);
            }

            if (!material) {
                if (!primerError) {
                    primerError = materialInput.value.trim()
                        ? 'Elegí el material desde la lista de sugerencias (así queda con su matrícula).'
                        : 'Cargá al menos un material del maestro.';
                    inputError = materialInput;
                }
                marcarError(materialInput);
                return;
            }

            matriculaInput.value = material.matricula;
            materialInput.value = material.descripcion;
            descInput.value = material.descripcion;
            unitInput.value = material.um;

            const problema = N.validarCantidad(qtyInput.value);
            if (problema) {
                if (!primerError) { primerError = material.descripcion + ': ' + problema; inputError = qtyInput; }
                marcarError(qtyInput);
                return;
            }

            items.push({
                matricula: material.matricula,
                descripcion: material.descripcion,
                um: material.um,
                cantidad: Number(String(qtyInput.value).replace(',', '.'))
            });
        });

        if (primerError) {
            showToast(primerError, true);
            if (inputError) inputError.focus();
            return null;
        }
        if (items.length === 0) { showToast('Agregá al menos un material al pedido.', true); return null; }

        // Materiales repetidos (misma matrícula): se suman en una sola línea.
        const unicos = [];
        items.forEach(function (it) {
            const previo = unicos.find(function (u) { return u.matricula === it.matricula; });
            if (previo) previo.cantidad += it.cantidad;
            else unicos.push(it);
        });

        const total = unicos.reduce(function (a, it) { return a + it.cantidad; }, 0);
        if (total >= 1000000) { showToast('La cantidad total del pedido es demasiado grande.', true); return null; }

        const imputacion = N.armarImputacion(cuenta, cc.valor, ubicacionCodigo, uso, obra.valor);
        return {
            fecha: $('fecha').value + ' ' + horaLocal(),
            obra: obra.valor,
            cuenta: cuenta,
            cuentaNombre: nombreDeCuenta(cuenta),
            centroCosto: cc.valor,
            centroCostoNombre: nombreDeCentro(cc.valor),
            usoCodigo: uso,
            usoNombre: nombreDeUso(uso),
            ubicacion: ubicacionCodigo,
            ubicacionNombre: nombreDeUbicacion(ubicacionCodigo),
            observaciones: observaciones,
            imputacion: imputacion,
            items: unicos
        };
    }

    function buscarEnPlan(plan, codigo) {
        const c = String(codigo || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        return plan.find(function (x) { return x.codigo === c; }) || null;
    }

    function nombreDeCuenta(codigo) {
        const c = buscarEnPlan(CUENTAS, codigo);
        return c ? c.nombre : '';
    }

    function nombreDeCentro(codigo) {
        const c = buscarEnPlan(CENTROS, codigo);
        return c ? c.nombre : '';
    }

    function nombreDeUso(codigo) {
        const u = buscarEnPlan(USOS, codigo);
        return u ? u.nombre : '';
    }

    function nombreDeUbicacion(codigo) {
        const u = buscarEnPlan(UBICACIONES, codigo);
        return u ? u.nombre : '';
    }

    // =====================================================================
    // SELECTOR CON BÚSQUEDA (cuenta · centro de costo · uso · ubicación)
    // =====================================================================
    // Con 815 cuentas y 402 usos no alcanza un <select>: se escribe el código o
    // parte del nombre y se elige de la lista. El valor elegido queda en el
    // input oculto #<campo>Valor.
    const combos = {};

    // id de la caja contenedora: cuenta → comboCuenta, centroCosto → comboCentro
    const CAJAS_COMBO = {
        cuenta: 'comboCuenta',
        centroCosto: 'comboCentro',
        usoCodigo: 'comboUso',
        ubicacion: 'comboUbicacion'
    };

    function prepararCombo(campo, obtenerPlan, opciones) {
        const opts = opciones || {};
        const caja = $(CAJAS_COMBO[campo] || ('combo' + campo));
        if (!caja) return null;
        const entrada = $(campo);
        const oculto = $(campo + 'Valor');
        const lista = $(campo + 'Lista');
        const estado = { campo: campo, plan: [], filtrados: [], indice: -1, abierto: false, limite: opts.limite || 60 };

        function items(plan) {
            return plan.map(function (x) {
                return {
                    valor: x.codigo,
                    texto: x.codigo + ' — ' + x.nombre,
                    codigo: x.codigo,
                    nombre: x.nombre,
                    clave: N.palabrasClave(x.codigo + ' ' + x.nombre)
                };
            });
        }

        /**
         * Prioriza: código exacto (1000) · código que empieza igual (900) · nombre
         * que empieza igual (800) · nombre con la frase completa (700) · nombre
         * que empieza con la primera palabra (600) · todas las palabras (500).
         */
        function puntaje(it, q, crudo) {
            const cod = N.palabrasClave(it.codigo);
            const nom = N.palabrasClave(it.nombre);
            const frase = N.palabrasClave(crudo);
            const terminos = q.split(' ').filter(Boolean);
            if (terminos.some(function (t) { return it.clave.indexOf(t) < 0; })) return 0;
            if (cod === frase) return 1000;
            if (cod.indexOf(frase) === 0) return 900;
            if (nom.indexOf(frase) === 0) return 800;
            if (terminos.length > 1 && nom.indexOf(frase) >= 0) return 700;
            if (nom.indexOf(terminos[0]) === 0) return 600;
            return 500;
        }

        function pintar() {
            const crudo = String(entrada.value || '').trim();
            const q = N.palabrasClave(crudo);
            // El "mostrar todo" vale SÓLO para la primera pintada tras abrir:
            // en cuanto se escribe o se borra, manda el texto del campo.
            const sinFiltro = !!estado.recienAbierto && !estado.tocado;
            estado.recienAbierto = false;
            const terminos = sinFiltro ? [] : (q ? q.split(' ') : []);
            let filtrados = estado.plan;
            if (terminos.length) {
                filtrados = estado.plan
                    .map(function (it) { return { it: it, puntos: puntaje(it, q, crudo) }; })
                    .filter(function (x) { return x.puntos > 0; })
                    .sort(function (a, b) { return b.puntos - a.puntos; })
                    .map(function (x) { return x.it; });
            }
            estado.filtrados = filtrados.slice(0, estado.limite);
            estado.indice = estado.filtrados.length ? 0 : -1;
            if (!estado.filtrados.length) {
                lista.innerHTML = '<li class="vacia">Sin coincidencias en el plan oficial.</li>';
            } else {
                lista.innerHTML = estado.filtrados.map(function (it, i) {
                    return '<li role="option" data-i="' + i + '"' + (i === 0 ? ' class="activa"' : '') + '>' +
                        '<span class="cod">' + escaparHTML(it.codigo) + '</span>' +
                        '<span class="nom">' + escaparHTML(it.nombre) + '</span>' +
                        '<i class="fas fa-check ticket-check" aria-hidden="true"></i></li>';
                }).join('') +
                (filtrados.length > estado.filtrados.length
                    ? '<li class="mas">Mostrando ' + estado.filtrados.length + ' de ' + filtrados.length + ' · seguí escribiendo para afinar</li>'
                    : '');
            }
            lista.querySelectorAll('li[data-i]').forEach(function (li) {
                li.addEventListener('mousedown', function (ev) {
                    ev.preventDefault();
                    elegir(Number(li.dataset.i));
                });
            });
        }

        function abrir() {
            estado.abierto = true;
            // Si se entra al campo con un valor ya elegido, la primera pintada
            // muestra el plan completo (si no, filtraría por el propio texto y
            // se vería una sola fila). El flag se consume en pintar().
            if (entrada.dataset.abriendo === '1') {
                delete entrada.dataset.abriendo;
                estado.recienAbierto = true;
            }
            // Si lo que quedó escrito no es un código del plan (p. ej. "9999" que
            // no existe), se descarta al volver a abrir el combo: así no se
            // concatena con lo que se escriba después ("99993320").
            // Solo se descarta si lo escrito no coincide con NADA del plan
            // (si hay sugerencias por nombre, p. ej. "almacenes", se respeta).
            if (entrada.value && !valorCombo(campo)) {
                const q = N.palabrasClave(entrada.value);
                const hayAlguna = String(entrada.value).trim() === '' ||
                    estado.plan.some(function (it) { return puntaje(it, q, entrada.value) > 0; });
                if (!hayAlguna) { entrada.value = ''; oculto.value = ''; }
            }
            caja.setAttribute('aria-expanded', 'true');
            lista.classList.add('abierta');
            entrada.setAttribute('aria-expanded', 'true');
            // Si ya hay algo elegido, se arranca con ese ítem resaltado en la lista.
            const elegido = valorCombo(campo);
            if (elegido && !String(entrada.value || '').trim()) entrada.value = '';
            // siempre se repinta: el usuario puede seguir escribiendo con la lista abierta
            pintar();
            if (elegido) {
                const pos = estado.filtrados.findIndex(function (it) { return it.codigo === elegido; });
                if (pos >= 0) {
                    estado.indice = pos;
                    lista.querySelectorAll('li[data-i]').forEach(function (li) {
                        li.classList.toggle('activa', Number(li.dataset.i) === pos);
                    });
                }
            }
        }

        function cerrar() {
            estado.abierto = false;
            estado.tocado = false;
            estado.recienAbierto = false;
            lista.classList.remove('abierta');
            entrada.setAttribute('aria-expanded', 'false');
        }

        function marcarValidez() {
            const texto = String(entrada.value || '').trim();
            let codigo = String(oculto.value || '');
            // Si se escribió un código del plan sin elegirlo de la lista, el
            // oculto tiene que acompañar: si no, la imputación muestra el
            // código pero el pedido viaja sin localización.
            if (!codigo && texto) {
                const escrito = buscarEnPlan(estado.plan, texto);
                if (escrito) { codigo = escrito.codigo; oculto.value = codigo; }
            }
            caja.classList.remove('existente', 'invalido');
            if (!texto && !codigo) return;
            // Ya hay algo elegido: se respeta tal cual y se pinta la caja en verde.
            if (codigo && buscarEnPlan(estado.plan, codigo)) { caja.classList.add('existente'); return; }
            // Se acepta un código escrito a mano (sin elegir de la lista), pero sin
            // cambiarle el texto al usuario: solo se completa el valor y el nombre.
            const directo = buscarEnPlan(estado.plan, texto);
            if (directo) {
                oculto.value = directo.codigo;
                caja.classList.add('existente');
                if (!entrada.value) entrada.value = directo.codigo + ' — ' + directo.nombre;
            }
        }

        function elegir(i) {
            const it = estado.filtrados[i];
            if (!it) return;
            oculto.value = it.codigo;
            // Queda a la vista el nombre completo: "1555111 — Energía Eléctrica…"
            entrada.value = it.codigo + ' — ' + it.nombre;
            entrada.title = it.codigo + ' — ' + it.nombre;
            caja.classList.add('existente');
            caja.classList.remove('invalido');
            cerrar();
            if (opts.alElegir) opts.alElegir(it.codigo, it.nombre);
        }

        entrada.addEventListener('focus', function () {
            // Con un valor ya elegido ("1551 — Area María Grande") abrir la lista
            // filtrada por ese texto mostraría una sola fila. Al entrar al campo
            // se muestra el plan completo para poder elegir otra.
            if (valorCombo(campo) && String(entrada.value || '').trim()) {
                entrada.dataset.abriendo = '1';
            }
            abrir();
        });
        entrada.addEventListener('input', function () {
            estado.tocado = true;          // ya escribió: se filtra por el texto
            oculto.value = '';
            caja.classList.remove('existente', 'invalido');
            abrir();
            if (opts.alEscribir) opts.alEscribir();
        });
        entrada.addEventListener('keydown', function (ev) {
            if (ev.key === 'ArrowDown' || ev.key === 'ArrowUp') {
                if (!estado.abierto) { abrir(); return; }
                ev.preventDefault();
                const total = estado.filtrados.length;
                if (!total) return;
                estado.indice = (estado.indice + (ev.key === 'ArrowDown' ? 1 : -1) + total) % total;
                lista.querySelectorAll('li[data-i]').forEach(function (li) {
                    const activo = Number(li.dataset.i) === estado.indice;
                    li.classList.toggle('activa', activo);
                    if (activo) li.scrollIntoView({ block: 'nearest' });
                });
            } else if (ev.key === 'Enter') {
                if (estado.abierto && estado.indice >= 0) {
                    ev.preventDefault();
                    elegir(estado.indice);
                }
            } else if (ev.key === 'Escape') {
                cerrar();
            } else if (ev.key === 'Tab') {
                cerrar();
                marcarValidez();
            }
        });
        entrada.addEventListener('blur', function () {
            setTimeout(function () {
                cerrar();
                marcarValidez();
                // La localización nunca queda vacía: si se escribió algo que no
                // es del plan, el hint lo marca en rojo y al enviar se rechaza.
                if (campo === 'ubicacion') {
                    if (!String(entrada.value || '').trim() && String(oculto.value || '').trim()) {
                        // quedó el valor pero no el texto: se recompone
                        const nom = nombreDePlan(estado.plan, oculto.value) || '';
                        entrada.value = oculto.value + (nom ? ' — ' + nom : '');
                    }
                    pintarEtiquetaLocalizacion();
                }
            }, 120);
        });
        caja.querySelector('.combo-flecha').addEventListener('click', function () {
            if (estado.abierto) { cerrar(); return; }
            entrada.value = '';
            oculto.value = '';
            entrada.focus();
            abrir();
        });

        estado.cargar = function (plan, mensajeVacio) {
            estado.plan = items(plan || []);
            if (!estado.plan.length) {
                lista.innerHTML = '<li class="vacia">' + escaparHTML(mensajeVacio || 'El plan no está cargado.') + '</li>';
            }
            return estado;
        };
        estado.limpiar = function () {
            entrada.value = '';
            entrada.title = '';
            oculto.value = '';
            caja.classList.remove('existente', 'invalido');
            cerrar();
        };
        estado.valor = function () { return String(oculto.value || ''); };
        estado.pintar = pintar;
        return estado;
    }

    /** Deja vacíos obra, cuenta, centro de costo, uso, ubicación y observaciones. */
    function limpiarFormulario() {
        $('observacionesPedido').value = '';
        $('codigoObra').value = '';
        ['cuenta', 'centroCosto', 'usoCodigo', 'ubicacion'].forEach(function (campo) {
            if (valoresFijos[campo]) return;                          // lo impone el tipo de pedido
            if (combos[campo]) combos[campo].limpiar();
            if ($(campo)) $(campo).value = '';
            if ($(campo + 'Valor')) $(campo + 'Valor').value = '';
        });
        if (valoresFijos.obra) $('codigoObra').value = valoresFijos.obra;
        // queda vacía y fijarLocalizacion() le vuelve a poner el 1551
        fijarLocalizacion();
        evaluarObra();
        actualizarImputacion();
    }

    function iniciarCombos() {
        combos.cuenta = prepararCombo('cuenta', null, {
            alElegir: actualizarImputacion, alEscribir: actualizarImputacion
        });
        combos.centroCosto = prepararCombo('centroCosto', null, {
            alElegir: actualizarImputacion, alEscribir: actualizarImputacion
        });
        combos.usoCodigo = prepararCombo('usoCodigo', null, {
            alElegir: actualizarImputacion, alEscribir: actualizarImputacion
        });
        // El plan de ubicaciones tiene 169 filas: con el tope genérico de 60
        // la lista quedaba cortada y no se veía todo el plan oficial. Se
        // muestran las 169 y el buscador sigue afinando al escribir.
        combos.ubicacion = prepararCombo('ubicacion', null, {
            alElegir: actualizarImputacion, alEscribir: actualizarImputacion,
            limite: 200
        });
        cargarCatalogoCuentasUsos();
        guardarHintsOriginales();
        conectarTipoPedido();
        fijarLocalizacion();
        blindarLocalizacion();
    }

    /** Guarda el HTML de las ayudas para poder restaurarlas al liberar un campo. */
    function guardarHintsOriginales() {
        if (HINTS_ORIGINALES.listo) return;
        ['cuenta', 'centroCosto', 'usoCodigo', 'obra'].forEach(function (campo) {
            const id = campo === 'obra' ? 'obraHint' : (campo === 'centroCosto' ? 'centroCostoHint' : campo + 'Hint');
            const nodo = $(id);
            if (nodo) HINTS_ORIGINALES[campo] = nodo.innerHTML;
        });
        HINTS_ORIGINALES.listo = true;
    }

    /** Los radio buttons del tipo de pedido. */
    function conectarTipoPedido() {
        const radios = document.querySelectorAll('input[name="tipoPedido"]');
        if (!radios.length) return;
        radios.forEach(function (radio) {
            radio.addEventListener('change', function () {
                aplicarTipoPedido();
                showToast('Tipo: ' + TIPOS_PEDIDO[tipoPedidoActual()].nombre + ' · imputación actualizada.');
            });
            // Presionar el tipo que YA está marcado no dispara "change" (el
            // valor no cambió), pero el usuario igual espera que la
            // localización vuelva a 1551. Por eso se escucha el clic en la
            // opción y, si ya era la elegida, se repone la localización.
            const opcion = radio.closest('label.tipo-opcion');
            if (opcion) {
                opcion.addEventListener('click', function () {
                    if (radio.checked && !opcion.dataset.reponiendo) {
                        // el clic en la opción ya marcada: se repone igual
                        reponerLocalizacion();
                        actualizarImputacion();
                    }
                });
            }
        });
        aplicarTipoPedido();          // arranca con el que venga marcado
    }

    /**
     * Ya NO se revierte lo que se escribe: la localización se puede cambiar a
     * propósito. Lo único que se vigila es que no quede vacía, porque forma
     * parte de la imputación (1-E-Cuenta-CC-Localización-Uso-Código).
     */
    function blindarLocalizacion() {
        const campo = $('ubicacion');
        if (!campo || campo.dataset.vigilada === '1') return;
        campo.dataset.vigilada = '1';
        // Al salir del campo sin valor válido se vuelve al 1551 por defecto.
        campo.addEventListener('blur', function () {
            if (!valorCombo('ubicacion') && LOCALIZACION_FIJA) {
                if ($('ubicacionValor')) $('ubicacionValor').value = LOCALIZACION_FIJA;
                fijarLocalizacion();
            }
        });
    }

    /**
     * Deja la Localización en LOCALIZACION_FIJA: valor, nombre a la vista y
     * campo bloqueado. Se vuelve a llamar después de cada limpiarFormulario(),
     * que es lo que pasa al terminar de cargar un pedido.
     */
    /** Nombre legible de un código en el plan que corresponda. */
    function nombreDeCampo(campo, codigo) {
        const plan = campo === 'cuenta' ? CUENTAS : campo === 'centroCosto' ? CENTROS :
                     campo === 'usoCodigo' ? USOS : UBICACIONES;
        return nombreDePlan(plan, codigo);
    }

    /**
     * Bloquea un combo con un valor fijo: lo escribe, lo deja de sólo lectura,
     * esconde la flecha y explica por qué no se puede tocar.
     */
    function fijarCombo(campo, codigo, motivo) {
        const nombre = nombreDeCampo(campo, codigo);
        const entrada = $(campo);
        const oculto = $(campo + 'Valor');
        if (oculto) oculto.value = codigo;
        if (entrada) {
            entrada.value = codigo + (nombre ? ' — ' + nombre : '');
            entrada.title = entrada.value;
            entrada.readOnly = true;
            entrada.setAttribute('aria-readonly', 'true');
        }
        const caja = $(CAJAS_COMBO[campo] || ('combo' + campo));
        if (caja) {
            caja.classList.add('existente', 'combo-fijo');
            const flecha = caja.querySelector('.combo-flecha');
            if (flecha) { flecha.disabled = true; flecha.style.display = 'none'; }
        }
        const hint = $(campo === 'centroCosto' ? 'centroCostoHint' : campo + 'Hint');
        if (hint) {
            hint.className = 'obra-hint ok';
            hint.innerHTML = '<i class="fas fa-lock"></i> ' + escaparHTML(motivo || ('Fijo en ' + codigo));
        }
    }

    /** Devuelve el combo a como estaba: editable y vacío. */
    function liberarCombo(campo) {
        const entrada = $(campo);
        const oculto = $(campo + 'Valor');
        if (oculto) oculto.value = '';
        if (entrada) {
            entrada.value = '';
            entrada.title = '';
            entrada.readOnly = false;
            entrada.removeAttribute('aria-readonly');
        }
        const caja = $(CAJAS_COMBO[campo] || ('combo' + campo));
        if (caja) {
            caja.classList.remove('existente', 'combo-fijo');
            const flecha = caja.querySelector('.combo-flecha');
            if (flecha) { flecha.disabled = false; flecha.style.display = ''; }
        }
        const hint = $(campo === 'centroCosto' ? 'centroCostoHint' : campo + 'Hint');
        if (hint) {
            hint.className = 'obra-hint';
            hint.innerHTML = HINTS_ORIGINALES[campo] || '';
        }
        if (combos[campo]) combos[campo].limpiar();
    }

    /** Bloquea el código de obra (es un input normal, no un combo). */
    function fijarObra(codigo, motivo) {
        const entrada = $('codigoObra');
        if (!entrada) return;
        entrada.value = codigo;
        entrada.readOnly = true;
        entrada.setAttribute('aria-readonly', 'true');
        entrada.dataset.fija = codigo;
        const hint = $('obraHint');
        if (hint) {
            hint.className = 'obra-hint ok';
            hint.innerHTML = '<i class="fas fa-lock"></i> ' + escaparHTML(motivo || ('Fijo en ' + codigo));
        }
    }

    /** Devuelve el código de obra a editable y vacío. */
    function liberarObra() {
        const entrada = $('codigoObra');
        if (!entrada) return;
        entrada.value = '';
        entrada.readOnly = false;
        entrada.removeAttribute('aria-readonly');
        delete entrada.dataset.fija;
        const hint = $('obraHint');
        if (hint) {
            hint.className = 'obra-hint';
            hint.innerHTML = HINTS_ORIGINALES.obra || '<i class="fas fa-circle-info"></i> 8 caracteres alfanuméricos (letras y números).';
        }
    }

    /**
     * Reescribe en las tarjetas el código de obra que depende del año
     * (Cruces 26P01M01 · Conexiones 26P02M01). El HTML trae un valor de
     * referencia; acá se calcula con el año real.
     */
    function actualizarDetalleObraAnio() {
        document.querySelectorAll('[data-obra-anio]').forEach(function (nodo) {
            const sufijo = OBRA_ANIO[nodo.dataset.obraAnio];
            if (!sufijo) return;
            const codigo = armarObraDelAnio(sufijo);
            nodo.textContent = nodo.textContent.replace(/Obra\s+\S+$/, 'Obra ' + codigo);
        });
    }

    /** Clave del tipo elegido en los radio buttons. */
    function tipoPedidoActual() {
        const marcado = document.querySelector('input[name="tipoPedido"]:checked');
        return marcado ? marcado.value : 'obras';
    }

    /**
     * Aplica el tipo elegido: completa y bloquea lo que corresponde, libera el
     * resto y vuelve a fijar la localización (siempre 1551).
     */
    function aplicarTipoPedido() {
        const tipo = TIPOS_PEDIDO[tipoPedidoActual()] || TIPOS_PEDIDO.obras;

        [['cuenta', 'cuenta'], ['centroCosto', 'centroCosto'], ['usoCodigo', 'uso']].forEach(function (par) {
            const campo = par[0];
            const clave = par[1];
            const fijo = tipo[clave];
            valoresFijos[campo] = fijo || '';
            if (fijo) fijarCombo(campo, fijo, tipo.nombre + ': ' + fijo);
            else liberarCombo(campo);
        });

        // Cruces de calle y Conexiones Nuevas: la obra la arma el sistema con
        // el año corriente (26P01M01 / 26P02M01). Los demás tipos usan la
        // obra fija del tipo o dejan el campo libre.
        const sufijoObra = OBRA_ANIO[tipoPedidoActual()];
        if (sufijoObra) {
            const obraDelAnio = armarObraDelAnio(sufijoObra);
            valoresFijos.obra = obraDelAnio;
            fijarObra(obraDelAnio, tipo.nombre + ': obra del año corriente · ' + obraDelAnio);
        } else {
            valoresFijos.obra = tipo.obra || '';
            if (tipo.obra) fijarObra(tipo.obra, tipo.nombre + ': obra ' + tipo.obra);
            else liberarObra();
        }

        // la leyenda del tipo elegido
        const leyenda = $('tipoPedidoDetalle');
        if (leyenda) leyenda.textContent = tipo.detalle;

        // Las tarjetas de Cruces y Conexiones muestran el código de obra, que
        // depende del año corriente: se reescribe para que no quede el del HTML.
        actualizarDetalleObraAnio();

        // Cada vez que se elige un tipo de pedido (los cuatro: Mantenimiento,
        // Obras, Cruces de calle y Conexiones Nuevas) la localización vuelve a
        // 1551. Después el usuario la puede cambiar a la que necesite: esto no
        // la bloquea, sólo la repone al cambiar de tipo.
        reponerLocalizacion();
        evaluarObra();
        actualizarImputacion();
    }

    /**
     * Pone la Localización en LOCALIZACION_FIJA (1551) SIEMPRE, pise lo que
     * hubiera. Se usa al elegir un tipo de pedido. El campo sigue editable:
     * el usuario puede cambiarlo después y no se le vuelve a tocar hasta que
     * presione otro tipo.
     */
    function reponerLocalizacion() {
        const campo = $('ubicacion');
        const oculto = $('ubicacionValor');
        const caja = $('comboUbicacion');
        if (!LOCALIZACION_FIJA) {
            // sin valor por defecto: se deja el campo como esté
            return;
        }
        const nombre = nombreDePlan(UBICACIONES, LOCALIZACION_FIJA) || '';
        if (campo) {
            campo.value = LOCALIZACION_FIJA + (nombre ? ' — ' + nombre : '');
            campo.title = campo.value;
        }
        if (oculto) oculto.value = LOCALIZACION_FIJA;
        if (caja) {
            caja.classList.add('existente');
            caja.classList.remove('invalido');
        }
        // el combo también tiene que quedar apuntando a 1551 (su estado interno
        // es el que usa valorCombo para armar la imputación)
        if (combos.ubicacion && combos.ubicacion.valor) combos.ubicacion.valor();
        pintarEtiquetaLocalizacion();
    }

    /**
     * Deja la Localización en su valor por defecto (1551) y EDITABLE: el campo
     * se puede cambiar como cualquier otro. Sólo se completa si está vacío, así
     * limpiar el formulario no borra la localización que eligió el usuario.
     * Se vuelve a llamar al cambiar el tipo de pedido y al terminar de cargar
     * un pedido (limpiarFormulario).
     */
    function fijarLocalizacion() {
        const campo = $('ubicacion');
        const oculto = $('ubicacionValor');
        const caja = $('comboUbicacion');
        const hint = $('ubicacionHint');

        // Campo editable: sin candado, sin readonly y con la flecha a la vista
        // (si no se limpia, el CSS .combo-fijo lo dejaría gris y sin flecha).
        if (campo) {
            campo.readOnly = false;
            campo.removeAttribute('readonly');
            campo.removeAttribute('aria-readonly');
            delete campo.dataset.fija;
            delete campo.dataset.blindada;
        }
        if (caja) {
            caja.classList.remove('combo-fijo');
            const flecha = caja.querySelector('.combo-flecha');
            if (flecha) { flecha.disabled = false; flecha.removeAttribute('aria-hidden'); flecha.style.display = ''; }
        }

        // Sólo se completa si el campo NO tiene texto: una elección del usuario
        // (aunque ya haya quedado en el input oculto) no se toca nunca.
        const texto = String((campo && campo.value) || '').trim();
        if (!texto && LOCALIZACION_FIJA) {
            // sólo se completa si está vacía: nunca pisa una elección del usuario
            if (oculto) oculto.value = LOCALIZACION_FIJA;
            const nombre = nombreDePlan(UBICACIONES, LOCALIZACION_FIJA) || '';
            if (campo) {
                campo.value = LOCALIZACION_FIJA + (nombre ? ' — ' + nombre : '');
                campo.title = campo.value;
            }
            if (caja) caja.classList.add('existente');
            if (oculto) oculto.value = LOCALIZACION_FIJA;
        }

        if (hint) {
            hint.className = 'obra-hint ok';
            hint.innerHTML = '<i class="fas fa-location-dot"></i> Viene en ' + escaparHTML(LOCALIZACION_FIJA) +
                             (LOCALIZACION_OBLIGATORIA ? '. Es obligatoria: si el pedido es de otra ' +
                              'localización, cambiala desde la lista o escribiendo el código.' : '.');
        }
        pintarEtiquetaLocalizacion();
    }

    /** Etiqueta de abajo: muestra el nombre de la localización que quedó elegida. */
    function pintarEtiquetaLocalizacion() {
        const codigo = valorCombo('ubicacion');
        pintarEtiquetaElegida('ubicacionEtiqueta', 'Localización', codigo, function (c) {
            return nombreDePlan(UBICACIONES, c);
        });
    }

    function etiquetaCuenta(codigo) {
        const n = nombreDeCuenta(codigo);
        return codigo + (n ? ' - ' + n : '');
    }

    function etiquetaUso(codigo) {
        const n = nombreDeUso(codigo);
        return codigo + (n ? ' - ' + n : '');
    }

    // ---- Catálogos: selectores + imputación en vivo ----
    function cargarCatalogoCuentasUsos() {
        if (combos.cuenta) combos.cuenta.cargar(CUENTAS, 'No se pudo cargar el plan de cuentas.');
        if (combos.centroCosto) combos.centroCosto.cargar(CENTROS, 'No se pudo cargar el plan de centros de costo.');
        if (combos.usoCodigo) combos.usoCodigo.cargar(USOS, 'No se pudo cargar el plan de usos.');
        if (combos.ubicacion) combos.ubicacion.cargar(UBICACIONES, 'No se pudo cargar el plan de ubicaciones.');
        actualizarImputacion();
    }

    function valorCombo(campo) {
        if (campo === 'obra') return valoresFijos.obra || '';
        // La localización (y cualquier combo) puede quedar con el código escrito
        // a mano: se resuelve contra el plan para no depender sólo del input
        // oculto. Si no es un código del plan, NO se inventa nada.
        if (campo === 'ubicacion') {
            const c = combos.ubicacion;
            if (c && c.valor()) return c.valor();
            const directo = buscarEnPlan(UBICACIONES, $('ubicacion') ? $('ubicacion').value : '');
            return directo ? directo.codigo : '';
        }
        if (valoresFijos[campo]) return valoresFijos[campo];
        const c = combos[campo];
        if (c && c.valor()) return c.valor();
        // compatibilidad: si el campo se completó a mano y coincide con el plan
        const planCampo = (campo === 'cuenta' || campo === 'proyCuenta' || campo === 'despachoCuenta') ? CUENTAS
            : (campo === 'centroCosto' || campo === 'proyCentro' || campo === 'despachoCentro') ? CENTROS
            : (campo === 'usoCodigo' || campo === 'proyUso' || campo === 'despachoUso') ? USOS
            : UBICACIONES;
        const directo = buscarEnPlan(planCampo, $(campo) ? $(campo).value : '');
        return directo ? directo.codigo : '';
    }

    /** Nombre de un código en cualquiera de los cuatro planes. */
    function nombreDePlan(plan, codigo) {
        const hallado = buscarEnPlan(plan || [], codigo);
        return hallado ? hallado.nombre : '';
    }

    /** Pinta la etiqueta que muestra el nombre de lo elegido ("Cuenta: …"). */
    function pintarEtiquetaElegida(idEtiqueta, rotulo, codigo, obtenerNombre) {
        const nodo = $(idEtiqueta);
        if (!nodo) return;
        if (!codigo) {
            nodo.textContent = '';
            nodo.style.display = 'none';
            return;
        }
        const nombre = obtenerNombre(codigo);
        nodo.innerHTML = '<i class="fas fa-check-circle"></i> <strong>' + escaparHTML(rotulo) + ':</strong> ' +
            '<span class="etq-nombre">' + escaparHTML(nombre || '(sin nombre en el plan)') + '</span>';
        nodo.style.display = 'block';
    }

    /**
     * Nombre legible del código de obra que está en pantalla.
     *
     * Las obras de Cruces de calle y Conexiones Nuevas las arma el sistema con
     * el año corriente: ahí va el nombre completo («Cruces de calle María
     * Grande - 2026»). En Obras la obra la escribe el usuario, así que no hay
     * nombre que mostrar y queda el texto de ayuda de siempre.
     */
    function nombreDeObra(codigo) {
        const valor = String(codigo || '').trim().toUpperCase();
        if (!valor) return '';
        const tipo = tipoPedidoActual();
        const sufijo = OBRA_ANIO[tipo];
        if (!sufijo) return '';
        // Sólo si es exactamente la obra del año de ese tipo: si el usuario
        // cambió de tipo (o el año cambió), no se le pone un nombre que no es.
        if (valor !== armarObraDelAnio(sufijo)) return '';
        return armarNombreObraDelAnio(tipo);
    }

    /** Muestra la imputación en vivo y el estado de cada campo. */
    function actualizarImputacion() {
        const cuenta = valorCombo('cuenta');
        const centro = valorCombo('centroCosto');
        const uso = valorCombo('usoCodigo');
        const obra = N.validarObra($('codigoObra').value);

        const ubicacion = valorCombo('ubicacion');
        const imputacion = N.armarImputacion(cuenta, centro, ubicacion, uso, obra.valor);
        const valor = $('imputacionValor');
        valor.textContent = imputacion || '1-E-' + (cuenta || '…') + '-' + (centro || '…') + '-' + (ubicacion || '…') + '-' + (uso || '…') + '-' + (obra.valor || '…');
        valor.classList.toggle('incompleta', !imputacion);

        // Desglose legible: cada bloque de la imputación con su nombre.
        const desglose = $('imputacionDesglose');
        if (desglose) {
            const bloques = [
                ['Cuenta', cuenta, nombreDeCuenta(cuenta)],
                ['Centro de costo', centro, nombreDePlan(CENTROS, centro)],
                ['Localización', ubicacion, nombreDePlan(UBICACIONES, ubicacion)],
                ['Uso', uso, nombreDeUso(uso)],
                ['Obra', obra.valor, nombreDeObra(obra.valor)]
            ];
            desglose.innerHTML = bloques.map(function (b) {
                const cargado = !!b[1];
                return '<div class="desglose-item' + (cargado ? ' cargado' : '') + '">' +
                    '<span class="desglose-rotulo">' + escaparHTML(b[0]) + '</span>' +
                    '<span class="desglose-codigo">' + escaparHTML(b[1] || '—') + '</span>' +
                    '<span class="desglose-nombre">' + escaparHTML(b[2] || (b[0] === 'Obra' ? 'código de obra' : 'sin elegir')) + '</span>' +
                '</div>';
            }).join('');
        }

        // Nombre de cada componente ya elegido: así el listbox no queda solo con
        // el número y se lee qué se está imputando.
        pintarEtiquetaElegida('cuentaEtiqueta', 'Cuenta', cuenta, nombreDeCuenta);
        pintarEtiquetaElegida('centroEtiqueta', 'Centro', centro, function (c) { return nombreDePlan(CENTROS, c); });
        pintarEtiquetaElegida('usoEtiqueta', 'Uso', uso, nombreDeUso);
        pintarEtiquetaElegida('ubicacionEtiqueta', 'Localización', ubicacion, function (c) { return nombreDePlan(UBICACIONES, c); });

        const vCuenta = N.validarCuenta(cuenta, CUENTAS);
        const hintCuenta = $('cuentaHint');
        hintCuenta.className = 'obra-hint' + (cuenta ? (vCuenta.ok ? ' ok' : ' error') : '');
        hintCuenta.innerHTML = cuenta
            ? (vCuenta.ok ? '<i class="fas fa-circle-check"></i> ' + escaparHTML(vCuenta.mensaje) : '<i class="fas fa-triangle-exclamation"></i> ' + escaparHTML(vCuenta.mensaje))
            : '<i class="fas fa-circle-info"></i> Cuenta contable del gasto (plan de cuentas).';

        const cc = N.validarCentroCosto(centro || $('centroCosto').value, CENTROS);
        const hintCc = $('centroCostoHint');
        hintCc.className = 'obra-hint' + (cc.valor ? (cc.ok ? ' ok' : ' error') : '');
        hintCc.innerHTML = cc.valor
            ? (cc.ok ? '<i class="fas fa-circle-check"></i> ' + escaparHTML(cc.mensaje) : '<i class="fas fa-triangle-exclamation"></i> ' + escaparHTML(cc.mensaje))
            : '<i class="fas fa-circle-info"></i> Lo indica el sector solicitante (obligatorio).';

        const vUbic = N.validarUbicacion(ubicacion, UBICACIONES);
        const hintUbic = $('ubicacionHint');
        if (hintUbic) {
            hintUbic.className = 'obra-hint' + (ubicacion ? (vUbic.ok ? ' ok' : ' error') : '');
            hintUbic.innerHTML = ubicacion
                ? (vUbic.ok ? '<i class="fas fa-circle-check"></i> ' + escaparHTML(vUbic.mensaje) : '<i class="fas fa-triangle-exclamation"></i> ' + escaparHTML(vUbic.mensaje))
                : '<i class="fas fa-circle-info"></i> Localización geográfica según el plan de ubicaciones.';
        }

        const vUso = N.validarUso(uso, USOS);
        const hintUso = $('usoHint');
        hintUso.className = 'obra-hint' + (uso ? (vUso.ok ? ' ok' : ' error') : '');
        hintUso.innerHTML = uso
            ? (vUso.ok ? '<i class="fas fa-circle-check"></i> ' + escaparHTML(vUso.mensaje) : '<i class="fas fa-triangle-exclamation"></i> ' + escaparHTML(vUso.mensaje))
            : '<i class="fas fa-circle-info"></i> Uso según el plan de usos.';
        return imputacion;
    }

    let comprobanteActual = null;

    /**
     * Observaciones como BLOQUE, no como fila "Rótulo ... valor".
     * Antes iban en un <p> con justify-content:space-between: un texto largo
     * quedaba apretado contra el margen derecho y se perdía al imprimir.
     */
    function bloqueObservaciones(texto, rotulo) {
        const contenido = String(texto === undefined || texto === null ? '' : texto).trim();
        return '<div class="receipt-obs' + (contenido ? '' : ' vacia') + '">' +
            '<span class="receipt-obs-rotulo">' + escaparHTML(rotulo || 'Observaciones') + '</span>' +
            '<div class="receipt-obs-texto">' +
                (contenido ? escaparHTML(contenido) : 'Sin observaciones.') +
            '</div>' +
        '</div>';
    }

    function mostrarComprobante(datos, nroPedido) {
        // El comprobante se imprime SIEMPRE en A4 vertical: la orientación se
        // deja preparada desde que se abre el modal, así "Imprimir ticket"
        // no depende de la hoja que haya quedado de una impresión anterior.
        prepararHoja('vertical');
        comprobanteActual = { datos: datos, nro: nroPedido, fechaHora: new Date().toLocaleString('es-AR') };
        const filas = datos.items.map(function (i) {
            return '<tr><td>' + escaparHTML(i.descripcion) + '<br><span class="chip">' + escaparHTML(i.matricula) + '</span></td>' +
                '<td class="cant">' + escaparHTML(N.formatearCantidad(i.cantidad)) + '</td>' +
                '<td>' + escaparHTML(i.um) + '</td></tr>';
        }).join('');

        $('receiptContent').innerHTML =
            '<h3>ALMACÉN MARÍA GRANDE</h3>' +
            '<div class="receipt-nro">Pedido N° ' + escaparHTML(nroPedido) + '</div>' +
            '<div class="receipt-datos">' +
                '<p><span>Fecha:</span> <strong>' + escaparHTML(datos.fecha) + '</strong></p>' +
                '<p><span>Empleado:</span> <strong>' + escaparHTML(sesion ? sesion.nombre : '') + '</strong></p>' +
                '<p><span>Legajo:</span> <strong>' + escaparHTML(sesion ? sesion.legajo : '') + '</strong></p>' +
                '<p><span>Código de Obra:</span> <strong>' + escaparHTML(datos.imputacionEnEntrega && datos.obra === '00000000' ? '00000000 (no es obra)' : datos.obra) + '</strong></p>' +
                (datos.proyectoReferencia ? '<p class="ancho-total"><span>Referencia:</span> <strong>' + escaparHTML(datos.proyectoReferencia) + '</strong></p>' : '') +
                (datos.imputacionEnEntrega
                    ? '<p class="ancho-total"><span>Imputación:</span> <strong>A definir por el encargado del almacén al entregar</strong></p>'
                    : ((!datos.usoCodigo && datos.usoEnEntrega ? '<p class="ancho-total"><span>Uso:</span> <strong>A definir por el almacén al entregar</strong></p>' : '') +
                       '<p class="ancho-total"><span>Imputación:</span> <strong class="mono">' + escaparHTML(datos.imputacion || '') + '</strong></p>')) +
            '</div>' +
            bloqueObservaciones(datos.observaciones) +
            '<table class="receipt-table cols-recibo-3"><colgroup>' +
                '<col class="r3-material"><col class="r3-cant"><col class="r3-um"></colgroup>' +
                '<thead><tr><th>Material / Matrícula</th><th class="c-num">Cant.</th><th class="c-um">UM</th></tr></thead>' +
            '<tbody>' + filas + '</tbody></table>' +
            '<div class="receipt-footer">' +
                '<p>Estado: <strong>PENDIENTE DE ENTREGA</strong></p>' +
                '<p style="display:block; margin-top:0.5rem;">Firma del responsable: ____________________</p>' +
                '<span class="receipt-dev">Dispositivo: ' + escaparHTML(DISPOSITIVO.id) + ' · Huella ' + escaparHTML(DISPOSITIVO.huellaCorta) + '<br>' + escaparHTML(DISPOSITIVO.resumen) + '</span>' +
                '<p style="display:block; margin-top:0.5rem;">Comprobante generado automáticamente</p>' +
            '</div>';
        // El comprobante se imprime SIEMPRE en A4 vertical (prepararHoja al inicio).
        $('receiptModal').style.display = 'flex';
    }

    async function procesarPedido() {
        const datos = validateAndCollect();
        if (!datos) return;

        const nroPedido = generarNroPedido();
        const loader = $('loader');
        const enviarBtn = $('enviarPedidoBtn');
        loader.style.display = 'block';
        enviarBtn.disabled = true;
        modeBadge.textContent = 'Enviando pedido...';
        modeBadge.style.color = 'var(--accent-color)';

        try {
            const payload = {
                accion: 'pedido',
                nro_pedido: nroPedido,
                fecha: datos.fecha,
                legajo: sesion.legajo,
                usuario: sesion.nombre,
                obra: datos.obra,
                cuenta: datos.cuenta,
                centro_costo: datos.centroCosto,
                uso: datos.usoCodigo,
                ubicacion: datos.ubicacion || '',
                imputacion: datos.imputacion,
                observaciones: datos.observaciones,
                items: datos.items,
                dispositivo: datosDispositivo(),
                origen: location.origin + location.pathname
            };

            const respuesta = await enviarAlBackend(payload);
            if (respuesta.ok === false) {
                throw new Error('El servidor no registró el pedido: ' + (respuesta.motivo || 'error desconocido'));
            }

            const estadoMail = (respuesta && respuesta.mail) || null;
            if (estadoMail && estadoMail.enviado === false) {
                showToast('⚠ Pedido ' + nroPedido + ' registrado, pero los mails NO salieron: ' +
                          (estadoMail.error || 'error de Gmail'), true);
            } else if (estadoMail && estadoMail.enviado === true) {
                const cuantas = estadoMail.para.length;
                showToast('✅ Pedido ' + nroPedido + ' enviado al almacén' +
                          (cuantas === 1 ? ' · aviso al encargado de suministro.' : ' · mail a ' + cuantas + ' casillas.'));
            } else {
                showToast('✅ Pedido ' + nroPedido + ' enviado al almacén.');
            }
            datos.nro = nroPedido;
            mostrarComprobante(datos, nroPedido);
            confirmarPedidoEnRegistro(datos, nroPedido);

            // Limpia el formulario (la obra y el centro de costo cambian por pedido)
            limpiarFormulario();
            actualizarImputacion();
            itemsContainer.innerHTML = '';
            itemCount = 0;
            crearFilaItem();
            updateRemoveButtons();
            $('fecha').value = fechaHoyLocal();
        } catch (error) {
            showToast(error.message, true);
        } finally {
            loader.style.display = 'none';
            enviarBtn.disabled = !sesion;
            modeBadge.textContent = sesion ? 'Esperando acción' : 'Identifíquese con su legajo';
            modeBadge.style.color = 'var(--text-muted)';
        }
    }

    // El Excel del registro tarda 1-2 minutos en reflejarse (GitHub Actions + CDN)
    async function confirmarPedidoEnRegistro(datos, nroPedido) {
        for (let i = 0; i < 8; i++) {
            await new Promise(function (r) { setTimeout(r, 20000); });
            try {
                const { workbook } = await leerRegistro();
                if (!workbook.SheetNames.includes('Pedidos')) continue;
                const filas = XLSX.utils.sheet_to_json(workbook.Sheets['Pedidos'], { header: 1 });
                const encontrado = filas.some(function (row) {
                    return row && String(row[0] || '').trim() === nroPedido;
                });
                if (encontrado) {
                    showToast('✅ Pedido ' + nroPedido + ' confirmado en el registro del almacén.');
                    return true;
                }
            } catch (e) { /* reintenta */ }
        }
        showToast('⚠ El servidor aceptó el pedido, pero todavía no aparece en el registro. Revisá "Mis pedidos" en 1-2 minutos.', true);
        return false;
    }

    // =========================================================================
    // 10. REGISTRO DE PEDIDOS (lectura del Excel del repositorio)
    // =========================================================================
    let registroCache = null;       // { ts, workbook }
    let pedidosAgrupados = [];
    let promesaXlsx = null;

    function asegurarXlsx() {
        if (window.XLSX && typeof window.XLSX.read === 'function') return Promise.resolve(window.XLSX);
        if (promesaXlsx) return promesaXlsx;
        const urls = [
            'https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js',
            'https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js',
            'https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js'
        ];
        promesaXlsx = new Promise(function (resolve, reject) {
            let idx = 0;
            function intentar() {
                if (window.XLSX && typeof window.XLSX.read === 'function') { resolve(window.XLSX); return; }
                if (idx >= urls.length) {
                    promesaXlsx = null;
                    reject(new Error('No se pudo cargar la librería XLSX para leer el registro Excel.'));
                    return;
                }
                const s = document.createElement('script');
                s.src = urls[idx++];
                s.async = true;
                const t = setTimeout(function () { s.onerror = s.onload = null; intentar(); }, 8000);
                s.onload = function () { clearTimeout(t); if (window.XLSX && typeof window.XLSX.read === 'function') resolve(window.XLSX); else intentar(); };
                s.onerror = function () { clearTimeout(t); intentar(); };
                (document.head || document.documentElement).appendChild(s);
            }
            intentar();
        });
        return promesaXlsx;
    }

    async function leerRegistro(forzar) {
        if (!forzar && registroCache && Date.now() - registroCache.ts < 45000) return registroCache;
        const [buffer] = await Promise.all([
            descargarArchivoRepo(CONFIG.REGISTRO_ARCHIVO),
            asegurarXlsx()
        ]);
        const workbook = XLSX.read(buffer, { type: 'array' });
        registroCache = { ts: Date.now(), workbook: workbook };
        return registroCache;
    }

    async function cargarEmpleadosDesdeRegistro() {
        try {
            const { workbook } = await leerRegistro();
            if (!workbook.SheetNames.includes('Empleados')) return;
            const ws = workbook.Sheets['Empleados'];
            const json = XLSX.utils.sheet_to_json(ws, { header: 1 });
            let sumados = 0;
            for (let i = 1; i < json.length; i++) {
                const row = json[i];
                if (!row || row[0] === undefined || row[0] === null || row[0] === '') continue;
                const legajo = normalizarLegajo(row[0]);
                if (!legajo) continue;
                const nombre = String(row[1] || '').trim() || legajo;
                const pinRaw = row[2] === undefined || row[2] === null ? '' : String(row[2]).trim();
                const activoRaw = row[3] === undefined || row[3] === null ? 'SI' : String(row[3]).trim().toUpperCase();
                const registro = {
                    legajo: legajo,
                    nombre: nombre.toUpperCase(),
                    activo: !(activoRaw === 'NO' || activoRaw === 'FALSE' || activoRaw === '0'),
                    alta: 'registro'
                };
                if (pinRaw) registro.pin = pinRaw;
                const idx = empleados.findIndex(function (e) { return normalizarLegajo(e.legajo) === legajo; });
                if (idx >= 0) empleados[idx] = Object.assign({}, empleados[idx], registro);
                else { empleados.push(registro); sumados++; }
            }
            if (sumados > 0) console.info('[Pedidos MG] ' + sumados + ' legajo(s) agregados desde la hoja Empleados.');
        } catch (e) {
            console.warn('[Pedidos MG] No se pudo leer la hoja Empleados; se usa la lista interna.', e.message);
        }
    }

    // Columnas de la hoja Pedidos (orden exacto del Excel)
    /**
     * Índice de cada columna por NOMBRE de encabezado.
     * El Excel tiene 19 columnas y el orden cambió al agregar LOCALIZACIÓN
     * (la imputación pasó a 5 bloques). Leer por posición corría todo un
     * lugar: ESTADO caía en OBSERVACIONES y ningún pedido figuraba como
     * PENDIENTE. Con los nombres, agregar columnas no rompe nada.
     */
    const COLUMNAS_PEDIDO = {
        'nro': 'N° PEDIDO',
        'fecha': 'FECHA',
        'legajo': 'LEGAJO',
        'empleado': 'EMPLEADO',
        'obra': 'CÓDIGO DE OBRA',
        'cuenta': 'CUENTA',
        'centroCosto': 'CENTRO DE COSTO',
        'ubicacion': 'LOCALIZACIÓN',
        'usoCodigo': 'USO',
        'imputacion': 'IMPUTACIÓN',
        'observaciones': 'OBSERVACIONES',
        'estado': 'ESTADO',
        'items': 'ÍTEMS',
        'cantidadTotal': 'CANTIDAD PEDIDA',
        'cantidadEntregada': 'CANTIDAD ENTREGADA',
        'fechaEntrega': 'FECHA ENTREGA',
        'entregadoPor': 'ENTREGADO POR',
        'dispositivo': 'DISPOSITIVO',
        'proyectoId': 'PROYECTO_ID',
        'referenciaProyecto': 'REFERENCIA_PROYECTO',
        'pdfVersion': 'PDF_VERSION'
    };

    function mapaDeColumnas(fila) {
        const mapa = {};
        (fila || []).forEach(function (celda, i) {
            const nombre = String(celda === undefined || celda === null ? '' : celda).trim().toUpperCase();
            if (nombre && mapa[nombre] === undefined) mapa[nombre] = i;
        });
        return mapa;
    }

    function celdaDe(fila, mapa, campo, columnas) {
        const nombre = (columnas || COLUMNAS_PEDIDO)[campo];
        const i = mapa[nombre];
        return i === undefined ? undefined : fila[i];
    }

    function normalizarFilaPedido(row, mapa) {
        const m = mapa || mapaDeColumnas(row);
        const texto = function (campo) { return String(celdaDe(row, m, campo) || '').trim(); };
        const numero = function (campo) { return Number(celdaDe(row, m, campo)) || 0; };
        return {
            nro: texto('nro'),
            fecha: texto('fecha'),
            legajo: normalizarLegajo(celdaDe(row, m, 'legajo')),
            empleado: texto('empleado'),
            obra: texto('obra').toUpperCase(),
            cuenta: texto('cuenta'),
            centroCosto: texto('centroCosto').toUpperCase(),
            ubicacion: texto('ubicacion').toUpperCase(),
            usoCodigo: texto('usoCodigo'),
            imputacion: texto('imputacion'),
            observaciones: texto('observaciones'),
            estado: (texto('estado') || 'PENDIENTE').toUpperCase(),
            items: numero('items'),
            cantidadTotal: numero('cantidadTotal'),
            cantidadEntregada: numero('cantidadEntregada'),
            fechaEntrega: texto('fechaEntrega'),
            entregadoPor: texto('entregadoPor'),
            dispositivo: texto('dispositivo'),
            proyectoId: texto('proyectoId'),
            referenciaProyecto: texto('referenciaProyecto'),
            pdfVersion: numero('pdfVersion') || 1
        };
    }

    // Columnas de la hoja Detalle (también por nombre)
    const COLUMNAS_DETALLE = {
        'nro': 'N° PEDIDO', 'fecha': 'FECHA', 'legajo': 'LEGAJO', 'obra': 'CÓDIGO DE OBRA',
        'matricula': 'MATRÍCULA', 'descripcion': 'DESCRIPCIÓN', 'um': 'UM',
        'cantidad': 'CANTIDAD', 'cantidadEntregada': 'CANTIDAD ENTREGADA',
        'saldo': 'PENDIENTE', 'causa': 'CAUSA', 'estado': 'ESTADO', 'uso': 'USO', 'imputacion': 'IMPUTACIÓN'
    };

    function normalizarFilaDetalle(row, mapa) {
        const m = mapa || mapaDeColumnas(row);
        const texto = function (campo) { return String(celdaDe(row, m, campo, COLUMNAS_DETALLE) || '').trim(); };
        const numero = function (campo) { return Number(celdaDe(row, m, campo, COLUMNAS_DETALLE)) || 0; };
        const cant = numero('cantidad');
        const entregada = numero('cantidadEntregada');
        const saldoCrudo = celdaDe(row, m, 'saldo', COLUMNAS_DETALLE);
        return {
            nro: texto('nro'),
            fecha: texto('fecha'),
            legajo: normalizarLegajo(celdaDe(row, m, 'legajo', COLUMNAS_DETALLE)),
            obra: texto('obra').toUpperCase(),
            matricula: texto('matricula'),
            descripcion: texto('descripcion'),
            um: texto('um'),
            cantidad: cant,
            cantidadEntregada: entregada,
            saldo: saldoCrudo === undefined || saldoCrudo === '' ? Math.max(0, cant - entregada) : Number(saldoCrudo) || 0,
            causa: texto('causa'),
            estado: (texto('estado') || 'PENDIENTE').toUpperCase(),
            uso: texto('uso').replace(/[^0-9]/g, ''),
            imputacion: texto('imputacion')
        };
    }

    async function obtenerPedidos(forzar) {
        const { workbook } = await leerRegistro(forzar);
        const pedidos = [];
        const detalles = {};
        if (workbook.SheetNames.includes('Pedidos')) {
            const filas = XLSX.utils.sheet_to_json(workbook.Sheets['Pedidos'], { header: 1 });
            const mapaP = mapaDeColumnas(filas[0]);
            for (let i = 1; i < filas.length; i++) {
                if (!filas[i] || !filas[i][0]) continue;
                const p = normalizarFilaPedido(filas[i], mapaP);
                if (p.nro) pedidos.push(p);
            }
        }
        if (workbook.SheetNames.includes('Detalle')) {
            const filas = XLSX.utils.sheet_to_json(workbook.Sheets['Detalle'], { header: 1 });
            const mapaD = mapaDeColumnas(filas[0]);
            for (let i = 1; i < filas.length; i++) {
                if (!filas[i] || !filas[i][0]) continue;
                const d = normalizarFilaDetalle(filas[i], mapaD);
                if (!detalles[d.nro]) detalles[d.nro] = [];
                detalles[d.nro].push(d);
            }
        }
        pedidos.forEach(function (p) { p.detalle = detalles[p.nro] || []; });
        pedidos.sort(function (a, b) { return String(b.fecha).localeCompare(String(a.fecha)); });
        pedidosAgrupados = pedidos;
        limpiarRecientesConfirmados(pedidos);
        return pedidos;
    }

    function fechaDe(valor) { return String(valor || '').slice(0, 10); }

    /**
     * Todo el texto por el que se puede buscar un pedido.
     * Se incluyen los NOMBRES de los planes (no solo los códigos) y la
     * localización, que antes faltaba.
     */
    function textoBuscablePedido(p) {
        const partes = [
            p.nro, p.fecha, p.legajo, p.empleado, p.obra,
            p.cuenta, nombreDeCuenta(p.cuenta),
            p.centroCosto, nombreDeCentro(p.centroCosto),
            p.ubicacion, nombreDeUbicacion(p.ubicacion),
            p.usoCodigo, nombreDeUso(p.usoCodigo),
            p.imputacion, p.entregadoPor, p.observaciones, p.estado,
            p.dispositivo, p.proyectoId, p.referenciaProyecto
        ];
        (p.detalle || []).forEach(function (d) {
            partes.push(d.matricula, d.descripcion, d.um, d.causa);
        });
        return normalizarTexto(partes.join(' '));
    }

    /**
     * Coincidencia por PALABRAS, no por frase exacta.
     * Antes se buscaba la frase entera como subcadena: "vera 10246" no
     * encontraba nada porque entre el nombre y el legajo hay otros datos
     * (el número de pedido). Ahora alcanza con que aparezcan todas las
     * palabras, en cualquier orden.
     * Además, si se escribe solo el comienzo de la palabra ("ver", "1024"),
     * también encuentra: se usa "empieza con".
     */
    function coincidePedido(texto, consulta) {
        const palabras = normalizarTexto(consulta).split(' ').filter(Boolean);
        if (!palabras.length) return true;
        for (let i = 0; i < palabras.length; i++) {
            const w = palabras[i];
            if (texto.indexOf(w) < 0) return false;
        }
        return true;
    }

    function chipEstado(estado) {
        const e = String(estado || '').toUpperCase();
        const clase = e === 'ENTREGADO' ? 'entregado' : (e === 'ANULADO' ? 'anulado' : (e === 'PARCIAL' ? 'parcial' : 'pendiente'));
        return '<span class="estado ' + clase + '">' + escaparHTML(e || 'PENDIENTE') + '</span>';
    }

    function totalesPedido(p) {
        const det = p.detalle || [];
        const pedidoTotal = det.reduce(function (a, d) { return a + (d.cantidad || 0); }, 0);
        const entregado = det.reduce(function (a, d) { return a + (d.cantidadEntregada || 0); }, 0);
        return { pedido: pedidoTotal, entregado: entregado, saldo: Math.max(0, pedidoTotal - entregado) };
    }

    function estadoLinea(d) {
        const entregada = d.cantidadEntregada || 0;
        if (entregada <= 0) return { texto: 'Sin entregar', clase: 'cero' };
        if (entregada >= d.cantidad) return { texto: 'Completo', clase: 'completo' };
        return { texto: 'Parcial', clase: 'parcial' };
    }

    function renderPedidoCard(p, opciones) {
        const opts = opciones || {};
        const tot = totalesPedido(p);
        const detalle = (p.detalle || []).map(function (d) {
            const est = estadoLinea(d);
            return '<tr>' +
                '<td><span class="chip">' + escaparHTML(d.matricula) + '</span></td>' +
                '<td>' + escaparHTML(d.descripcion) + '</td>' +
                '<td>' + escaparHTML(d.um) + '</td>' +
                '<td style="text-align:right; font-weight:600;">' + escaparHTML(N.formatearCantidad(d.cantidad)) + '</td>' +
                '<td style="text-align:right;">' + escaparHTML(N.formatearCantidad(d.cantidadEntregada || 0)) + '</td>' +
                '<td style="text-align:right; ' + ((d.saldo || 0) > 0 ? 'color:#b45309; font-weight:600;' : '') + '">' + escaparHTML(N.formatearCantidad(d.saldo || 0)) + '</td>' +
                '<td><span class="estado-linea ' + est.clase + '">' + est.texto + '</span></td>' +
                '<td style="font-size:0.8rem; color:var(--text-muted);">' + escaparHTML(d.causa || '—') + '</td>' +
            '</tr>';
        }).join('');

        return '<details class="pedido-card">' +
            '<summary>' +
                '<div class="pedido-cabecera">' +
                    '<span class="id">' + escaparHTML(p.nro) + '</span>' +
                    chipEstado(p.estado) +
                    '<span class="fecha">' + escaparHTML(formatearFecha(p.fecha)) + '</span>' +
                    (opts.mostrarEmpleado !== false ? '<span class="quien">' + escaparHTML(p.empleado) + ' · Leg. ' + escaparHTML(p.legajo) + '</span>' : '') +
                    '<span class="chip obra">' + (p.proyectoId && p.obra === '00000000' ? 'SIN OBRA' : ('OBRA ' + escaparHTML(p.obra))) + '</span>' +
                    (p.proyectoId ? '<span class="chip proyecto"><i class="fas fa-folder-open"></i> PROYECTO</span>' : '') +
                    (p.estado !== 'ANULADO' && (!p.cuenta || !p.centroCosto || !p.ubicacion)
                        ? '<span class="chip uso-pendiente"><i class="fas fa-tag"></i> IMPUTACIÓN PENDIENTE</span>'
                        : (!p.usoCodigo && p.estado !== 'ANULADO' ? '<span class="chip uso-pendiente"><i class="fas fa-tag"></i> USO PENDIENTE</span>' : '')) +
                '</div>' +
                '<div style="text-align:right; font-size:0.8rem; color:var(--text-muted);">' +
                    (p.detalle || []).length + ' ítem(s) · pedido ' + escaparHTML(N.formatearCantidad(tot.pedido)) +
                    ' · entregado ' + escaparHTML(N.formatearCantidad(tot.entregado)) +
                    ' · pendiente ' + escaparHTML(N.formatearCantidad(tot.saldo)) +
                '</div>' +
            '</summary>' +
            '<div class="pedido-meta">' +
                '<span><strong>Cuenta:</strong> ' + (p.cuenta ? escaparHTML(etiquetaCuenta(p.cuenta) || p.cuenta) : '<em>A definir al entregar</em>') + '</span>' +
                '<span><strong>Uso:</strong> ' + (p.usoCodigo ? escaparHTML(etiquetaUso(p.usoCodigo)) : '<em>A definir al entregar</em>') + '</span>' +
                '<span><strong>Centro de costo:</strong> ' + (p.centroCosto ? escaparHTML(p.centroCosto) : '<em>A definir al entregar</em>') + '</span>' +
                (p.referenciaProyecto ? '<span><strong>Referencia:</strong> ' + escaparHTML(p.referenciaProyecto) + '</span>' : '') +
                '<span><strong>Imputación:</strong> <span class="mono">' + escaparHTML(p.imputacion || '—') + '</span></span>' +
                '<span><strong>Observaciones:</strong> ' + escaparHTML(p.observaciones || '—') + '</span>' +
                (p.fechaEntrega ? '<span><strong>Despachado:</strong> ' + escaparHTML(formatearFecha(p.fechaEntrega)) + (p.entregadoPor ? ' · ' + escaparHTML(p.entregadoPor) : '') + '</span>' : '') +
                (p.dispositivo ? '<span><strong>Equipo:</strong> ' + escaparHTML(p.dispositivo) + '</span>' : '') +
            '</div>' +
            '<div class="pedido-detalle table-responsive">' +
                '<table class="table-stock"><thead><tr>' +
                    '<th>Matrícula</th><th>Material</th><th>UM</th>' +
                    '<th style="text-align:right;">Pedido</th><th style="text-align:right;">Entregado</th>' +
                    '<th style="text-align:right;">Pendiente</th><th>Estado</th><th>Causa</th>' +
                '</tr></thead>' +
                '<tbody>' + (detalle || '<tr><td colspan="8" class="tabla-vacia">Sin detalle registrado.</td></tr>') + '</tbody></table>' +
            '</div>' +
            (accionesDeLaTarjeta(p, opts)) +
        '</details>';
    }

    /**
     * Botones al pie de cada pedido.
     *   'mis-pedidos'   → el solicitante borra SU pedido (solo si está PENDIENTE)
     *   'solo-remito'   → ya despachado o anulado: solo se puede imprimir
     *   'despacho'      → encargado de suministro
     *   'administracion'→ administradores (entregar / anular / remito)
     */
    function accionesDeLaTarjeta(p, opts) {
        const nro = escaparHTML(p.nro);
        const remito = '<button type="button" class="btn btn-secondary btn-sm" data-remito="' + nro + '"><i class="fas fa-print"></i> Remito</button>';
        if (!opts.acciones) return '';

        if (opts.acciones === 'mis-pedidos') {
            if (p.estado !== 'PENDIENTE') {
                return '<div class="pedido-acciones">' + remito + '</div>';
            }
            return '<div class="pedido-acciones">' +
                '<button type="button" class="btn btn-danger btn-sm" data-borrar="' + nro + '">' +
                    '<i class="fas fa-trash-can"></i> Borrar pedido</button>' + remito +
                '</div>';
        }

        if (opts.acciones === 'solo-remito') {
            return '<div class="pedido-acciones">' + remito + '</div>';
        }

        // Consulta: mirar y nada más. El remito sólo aparece si se entregó algo.
        if (opts.acciones === 'consulta') {
            const entregado = p.estado === 'ENTREGADO' ||
                (p.detalle || []).some(function (d) { return (d.cantidadEntregada || 0) > 0; });
            return entregado ? '<div class="pedido-acciones">' + remito + '</div>' : '';
        }

        // Despacho y administración: solo con el pedido vivo
        const puedeEditarEntregas = sesion && String(sesion.legajo) === '10246';
        if (p.estado === 'ANULADO') {
            return '<div class="pedido-acciones">' + remito + '</div>';
        }
        if (p.estado === 'ENTREGADO') {
            const editar = puedeEditarEntregas
                ? '<button type="button" class="btn btn-primary btn-sm" data-despachar="' + nro + '"><i class="fas fa-pen-to-square"></i> Editar entregas</button>'
                : '';
            return '<div class="pedido-acciones">' + editar + remito + '</div>';
        }
        const primero = opts.acciones === 'despacho'
            ? '<button type="button" class="btn btn-success btn-sm" data-despachar="' + nro + '"><i class="fas fa-dolly"></i> Preparar entrega</button>'
            : (puedeEditarEntregas
                ? '<button type="button" class="btn btn-primary btn-sm" data-despachar="' + nro + '"><i class="fas fa-dolly"></i> Editar entregas</button>'
                : '') +
              '<button type="button" class="btn btn-success btn-sm" data-entregar="' + nro + '"><i class="fas fa-check"></i> Marcar entregado</button>';
        return '<div class="pedido-acciones">' + primero +
            '<button type="button" class="btn btn-danger btn-sm" data-anular="' + nro + '"><i class="fas fa-ban"></i> Anular pedido</button>' +
            remito + '</div>';
    }

    // ---- Mis pedidos ----
    let misPedidosFiltro = '';
    // Última lista COMPLETA leída del registro (ya recortada por permisos).
    // renderMisPedidos() sólo filtra sobre esto; así buscar y borrar la
    // búsqueda nunca pierde pedidos.
    let misPedidosLista = [];

    /** true si la sesión puede ver los pedidos de todos (despacho o consulta). */
    function pedidosVisiblesParaTodos() {
        return !!sesion && puedeVerTodos(sesion.legajo);
    }

    /** Vacía el buscador de "Mis pedidos" y vuelve a mostrar la lista completa. */
    function limpiarBusquedaMisPedidos() {
        misPedidosFiltro = '';
        const campo = $('misPedidosBuscar');
        if (campo) campo.value = '';
        const limpiar = $('misPedidosLimpiarBtn');
        if (limpiar) limpiar.hidden = true;
        renderMisPedidos(misPedidosLista, pedidosVisiblesParaTodos());
        if (campo) campo.focus();
    }

    async function mostrarMisPedidos() {
        if (!sesion) { abrirLogin('Identifícate para ver tus pedidos.'); return; }
        $('misPedidosModal').style.display = 'flex';
        // Se abre siempre con la lista completa: el filtro de la vez anterior
        // no tiene que quedar pegado (era parte del problema del buscador).
        misPedidosFiltro = '';
        if ($('misPedidosBuscar')) $('misPedidosBuscar').value = '';
        if ($('misPedidosLimpiarBtn')) $('misPedidosLimpiarBtn').hidden = true;
        $('misPedidosBody').innerHTML = '<p class="tabla-vacia"><i class="fas fa-circle-notch fa-spin"></i> Leyendo el registro de pedidos...</p>';
        try {
            const pedidos = await obtenerPedidos(true);
            // Con permiso de consulta (Grimaldi, Estebenet, Giménez) se ven todos
            // los pedidos de todos los usuarios; el resto ve sólo los propios.
            const todos = puedeVerTodos(sesion.legajo);
            const lista = todos ? pedidos : pedidos.filter(function (p) { return p.legajo === sesion.legajo; });
            misPedidosLista = lista;
            renderMisPedidos(lista, todos);
            $('misPedidosUpdatedAt').textContent = 'Datos al ' + new Date().toLocaleTimeString('es-AR');
        } catch (e) {
            $('misPedidosBody').innerHTML = '<p class="tabla-vacia">No se pudo leer el registro de pedidos.<br><small>' + escaparHTML(e.message) + '</small><br><br>Si es el primer pedido del almacén, el archivo todavía no existe: enviá un pedido y esperá 1-2 minutos.</p>';
        }
    }

    function renderMisPedidos(lista, todos) {
        lista = Array.isArray(lista) ? lista : [];
        const q = String(misPedidosFiltro || '').trim();
        const filtrados = !q ? lista : lista.filter(function (p) {
            return coincidePedido(textoBuscablePedido(p), q);
        });
        // Con el permiso de consulta se ve el nombre de quien pidió cada uno.
        const miLegajo = sesion ? sesion.legajo : '';
        const comoConsulta = !!todos && !!sesion && puedeVerTodos(sesion.legajo);
        const ajeno = function (p) { return comoConsulta && p.legajo !== miLegajo; };
        if (!filtrados.length) {
            // Sin resultados por la búsqueda: se dice QUÉ se buscó y se ofrece
            // limpiarlo, así no queda la sensación de que se perdieron pedidos.
            const sinResultado = lista.length
                ? 'Ningún pedido coincide con «' + escaparHTML(q) + '».' +
                  '<br><small>Se buscó en el número de pedido, el legajo, el empleado, el código de obra, ' +
                  'la imputación y los materiales. Probá con menos palabras.</small>' +
                  '<br><br><button type="button" class="btn btn-secondary btn-sm" id="misPedidosLimpiar">' +
                  '<i class="fas fa-eraser"></i> Limpiar búsqueda</button>'
                : (comoConsulta ? 'Todavía no hay pedidos en el registro.'
                                : 'Todavía no hiciste pedidos.<br><small>Cuando envíes el primero va a aparecer acá en 1-2 minutos.</small>');
            $('misPedidosBody').innerHTML = '<p class="tabla-vacia">' + sinResultado + '</p>';
            const limpiar = $('misPedidosBody').querySelector('#misPedidosLimpiar');
            if (limpiar) {
                limpiar.addEventListener('click', limpiarBusquedaMisPedidos);
            }
            return;
        }
        $('misPedidosBody').innerHTML = filtrados.map(function (p) {
            // En "Mis pedidos" el solicitante puede borrar los suyos mientras
            // sigan PENDIENTES (una vez despachados ya no). En consulta no se
            // borra nunca: son pedidos de otros.
            const opciones = { mostrarEmpleado: comoConsulta };
            if (ajeno(p)) {
                opciones.acciones = 'consulta';
            } else if (p.estado === 'PENDIENTE') {
                opciones.acciones = 'mis-pedidos';
            } else {
                opciones.acciones = 'solo-remito';
            }
            return renderPedidoCard(p, opciones);
        }).join('');
        $('misPedidosBody').querySelectorAll('[data-borrar]').forEach(function (b) {
            b.addEventListener('click', function () { borrarMiPedido(b.dataset.borrar); });
        });
        $('misPedidosBody').querySelectorAll('[data-remito]').forEach(function (b) {
            b.addEventListener('click', function () { imprimirRemito(b.dataset.remito); });
        });
    }

    /**
     * El creador borra su propio pedido. Queda ANULADO en el registro (no se
     * borra la fila: es la trazabilidad del almacén) pero desaparece de la
     * lista de pendientes.
     */
    function datosAsuntoPedido(pedido) {
        if (!pedido) {
            return { obra: '', observaciones_pedido: '', proyecto_id: '', proyecto_codigo: '', proyecto_requerimiento: '', proyecto_referencia: '' };
        }
        const proyId = String(pedido.proyectoId || '').trim();
        const sep = proyId.indexOf('__');
        const codId = sep > 0 ? proyId.slice(0, sep).trim().toUpperCase() : '';
        const reqId = sep > 0 ? proyId.slice(sep + 2).trim() : '';
        const proyCod = (codId && codId !== 'SIN-COD' && codId !== 'NULL') ? codId : '';
        const obsCruda = String(pedido.observaciones || '').trim();
        const obsBase = obsCruda.replace(/\s*\|\s*Anulaci[oó]n\s*:.*$/i, '').trim() || obsCruda;
        return {
            obra: String(pedido.obra || '').trim(),
            observaciones_pedido: obsBase,
            proyecto_id: proyId,
            proyecto_codigo: proyCod,
            proyecto_requerimiento: reqId,
            proyecto_referencia: String(pedido.referenciaProyecto || '').trim()
        };
    }

    async function borrarMiPedido(nro) {
        if (!sesion) { abrirLogin('Identifícate para borrar tus pedidos.'); return; }
        const nroNorm = String(nro || '').trim().toUpperCase();
        const pedido = (Array.isArray(pedidosAgrupados) ? pedidosAgrupados : []).find(function (p) {
            return String(p.nro || '').trim().toUpperCase() === nroNorm;
        }) || null;
        if (pedido && pedido.legajo && pedido.legajo !== sesion.legajo) {
            showToast('Solo podés borrar los pedidos que cargaste vos.', true);
            return;
        }
        if (pedido && pedido.estado !== 'PENDIENTE') {
            showToast('El pedido ' + nro + ' ya fue despachado o anulado: no se puede borrar.', true);
            return;
        }
        const motivo = prompt('¿Borrar el pedido ' + nro + '?\n\nEscribí el motivo (opcional). ' +
                              'El almacén lo va a ver anulado.', '');
        if (motivo === null) return;   // canceló

        showToast('Borrando el pedido ' + nro + '...');
        try {
            const metaAsunto = datosAsuntoPedido(pedido);
            const resp = await enviarAlBackend({
                accion: 'pedido_anular',
                nro_pedido: nro,
                legajo: sesion.legajo,
                legajo_pedido: (pedido && pedido.legajo) || sesion.legajo,
                observaciones: motivo || '',
                observaciones_pedido: metaAsunto.observaciones_pedido,
                obra: metaAsunto.obra,
                proyecto_id: metaAsunto.proyecto_id,
                proyecto_codigo: metaAsunto.proyecto_codigo,
                proyecto_requerimiento: metaAsunto.proyecto_requerimiento,
                proyecto_referencia: metaAsunto.proyecto_referencia,
                fecha: fechaHoraLocal(),
                dispositivo: datosDispositivo()
            });
            if (resp.ok === false) {
                throw new Error(traducirMotivo(resp.motivo) || 'el servidor rechazó la anulación');
            }
            registroCache = null;
            showToast('✅ Pedido ' + nro + ' borrado. El registro se actualiza en 1-2 minutos.');
            setTimeout(mostrarMisPedidos, 400);
        } catch (e) {
            showToast('No se pudo borrar: ' + e.message, true);
        }
    }

    /** Motivos del servidor en castellano, para mostrar en el toast. */
    function traducirMotivo(motivo) {
        const motivos = {
            no_autorizado: 'no estás autorizado para esta operación',
            pedido_de_otro: 'el pedido lo cargó otra persona: solo lo puede borrar quien lo hizo',
            pedido_no_pendiente: 'el pedido ya fue despachado: no se puede borrar',
            pedido_ya_en_ese_estado: 'el pedido ya estaba anulado',
            pedido_inexistente: 'el pedido no existe en el registro',
            falta_numero_pedido: 'faltó el número de pedido'
        };
        return motivos[String(motivo || '')] || motivo || '';
    }

    // ---- Pedidos del almacén (administradores) ----
    async function mostrarPedidosAlmacen() {
        if (!sesion || !puedeVerTodos(sesion.legajo)) {
            showToast('No estás autorizado para ver los pedidos de otros usuarios.', true);
            return;
        }
        $('pedidosModal').style.display = 'flex';
        $('pedidosBody').innerHTML = '<p class="tabla-vacia"><i class="fas fa-circle-notch fa-spin"></i> Leyendo el registro de pedidos...</p>';
        try {
            await obtenerPedidos(true);
            renderPedidosAlmacen();
            $('pedidosUpdatedAt').textContent = 'Datos al ' + new Date().toLocaleTimeString('es-AR');
        } catch (e) {
            $('pedidosBody').innerHTML = '<p class="tabla-vacia">No se pudo leer el registro de pedidos.<br><small>' + escaparHTML(e.message) + '</small></p>';
        }
    }

    function pedidosFiltradosAlmacen() {
        const q = String($('pedidosBuscar').value || '').trim();
        const estado = String($('pedidosEstado').value || '').toUpperCase();
        const rango = String($('pedidosFecha').value || '');
        const limite = haceDias(CONFIG.DIAS_REGISTRO);
        const hoy = fechaHoyLocal();
        const desde = rango === 'HOY' ? hoy : (rango === '7D' ? haceDias(7) : (rango === '30D' ? haceDias(30) : limite));
        return pedidosAgrupados.filter(function (p) {
            // Con una búsqueda escrita, la fecha y el estado no esconden el
            // resultado: si buscás "2696" querés verlo aunque sea viejo.
            const f = fechaDe(p.fecha);
            if (!q && f && f < desde) return false;
            if (!q && estado && p.estado !== estado) return false;
            if (q && estado && p.estado !== estado) return false;
            if (q && !coincidePedido(textoBuscablePedido(p), q)) return false;
            return true;
        });
    }

    function renderPedidosAlmacen() {
        const lista = pedidosFiltradosAlmacen();
        const pendientes = lista.filter(function (p) { return p.estado === 'PENDIENTE' || p.estado === 'PARCIAL'; }).length;
        const entregados = lista.filter(function (p) { return p.estado === 'ENTREGADO'; }).length;
        $('pedidosResumen').innerHTML =
            '<span style="font-size:0.82rem; color:#7c2d12; display:flex; gap:1.1rem; flex-wrap:wrap; align-items:center;">' +
            '<strong><i class="fas fa-hourglass-half"></i> ' + pendientes + ' pendiente(s)</strong>' +
            '<strong><i class="fas fa-check"></i> ' + entregados + ' entregado(s)</strong>' +
            '<span style="color:var(--text-muted);">' + lista.length + ' pedido(s) en los últimos ' + CONFIG.DIAS_REGISTRO + ' días</span>' +
            '</span>';
        if (!lista.length) {
            const q = String($('pedidosBuscar').value || '').trim();
            const estado = $('pedidosEstado').value;
            const rango = $('pedidosFecha').value;
            const detalles = [];
            if (q) detalles.push('búsqueda «' + escaparHTML(q) + '»');
            if (estado) detalles.push('estado ' + escaparHTML(estado));
            if (rango) detalles.push('fecha ' + escaparHTML(rango));
            $('pedidosBody').innerHTML = '<p class="tabla-vacia">' +
                (detalles.length
                    ? 'Ningún pedido coincide con: ' + detalles.join(' · ') + '.<br>' +
                      '<small>Probá borrando la búsqueda o eligiendo "Todos los estados".</small>'
                    : 'No hay pedidos en los últimos ' + CONFIG.DIAS_REGISTRO + ' días.') +
            '</p>';
            return;
        }
        // En consulta no hay botones de operación: sólo el remito de los pedidos
        // que llegaron a entregarse.
        const modo = puedeDespachar(sesion.legajo) ? 'administracion' : 'consulta';
        $('pedidosBody').innerHTML = lista.map(function (p) { return renderPedidoCard(p, { mostrarEmpleado: true, acciones: modo }); }).join('');
        $('pedidosBody').querySelectorAll('[data-despachar]').forEach(function (b) {
            b.addEventListener('click', function () {
                $('pedidosModal').style.display = 'none';
                $('despachoModal').style.display = 'flex';
                abrirDespacho(b.dataset.despachar);
            });
        });
        $('pedidosBody').querySelectorAll('[data-entregar]').forEach(function (b) {
            b.addEventListener('click', function () { cambiarEstadoPedido(b.dataset.entregar, 'ENTREGADO'); });
        });
        $('pedidosBody').querySelectorAll('[data-anular]').forEach(function (b) {
            b.addEventListener('click', function () { cambiarEstadoPedido(b.dataset.anular, 'ANULADO'); });
        });
        $('pedidosBody').querySelectorAll('[data-remito]').forEach(function (b) {
            b.addEventListener('click', function () { imprimirRemito(b.dataset.remito); });
        });
    }

    // Entregar / anular un pedido (solo administradores). El Excel se actualiza en
    // la GitHub Action: el estado cambia en 1-2 minutos.
    async function cambiarEstadoPedido(nro, nuevoEstado) {
        if (!sesion || !puedeDespachar(sesion.legajo)) { showToast('Solo el encargado de suministro y los administradores pueden cambiar el estado de un pedido.', true); return; }
        const esEntrega = nuevoEstado === 'ENTREGADO';
        if (esEntrega) {
            const pChk = (Array.isArray(pedidosAgrupados) ? pedidosAgrupados : []).find(function (x) {
                return String(x.nro || '').trim().toUpperCase() === String(nro || '').trim().toUpperCase();
            });
            if (pChk && (!pChk.usoCodigo || !pChk.cuenta || !pChk.centroCosto || !pChk.ubicacion)) {
                $('pedidosModal').style.display = 'none';
                $('despachoModal').style.display = 'flex';
                abrirDespacho(nro);
                showToast(!pChk.cuenta ? 'Este pedido requiere completar la imputación antes de registrar la entrega.' : 'Este pedido de proyecto requiere cargar el Uso antes de registrar la entrega.');
                return;
            }
        }
        const pregunta = esEntrega
            ? '¿Marcar el pedido ' + nro + ' como ENTREGADO?\nConfirmá que el material ya se entregó físicamente.'
            : '¿Anular el pedido ' + nro + '?';
        if (!confirm(pregunta)) return;

        let observaciones = '';
        let itemsEntrega = null;
        const pedido = (Array.isArray(pedidosAgrupados) ? pedidosAgrupados : []).find(function (p) {
            return String(p.nro || '').trim().toUpperCase() === String(nro || '').trim().toUpperCase();
        }) || null;
        if (esEntrega) {
            observaciones = 'Todos los materiales fueron entregados';
            itemsEntrega = (pedido && Array.isArray(pedido.detalle) ? pedido.detalle : [])
                .map(function (d) {
                    const resto = Math.max(0, N.redondearCantidad((Number(d.cantidad) || 0) - (Number(d.cantidadEntregada) || 0)));
                    return {
                        matricula: d.matricula,
                        descripcion: d.descripcion || '',
                        um: d.um || '',
                        pedido: Number(d.cantidad),
                        cantidad: resto,
                        causa: ''
                    };
                })
                .filter(function (d) { return d.cantidad > 0; });
            if (!itemsEntrega.length) {
                showToast('No se encontró el detalle de materiales del pedido ' + nro + '.', true);
                return;
            }
        } else {
            observaciones = prompt('Motivo de la anulación (opcional):') || '';
        }

        const legajoSolicitante = String((pedido && pedido.legajo) || legajoDelPedido(nro) || '').trim();
        const metaAsunto = datosAsuntoPedido(pedido);
        const payload = {
            accion: esEntrega ? 'pedido_entregar' : 'pedido_anular',
            nro_pedido: nro,
            legajo: sesion.legajo,
            admin_legajo: sesion.legajo,
            encargado: sesion.nombre || '',
            // legajo de quien pidió: el mail de entrega/anulación también le llega
            legajo_pedido: legajoSolicitante,
            solicitante_legajo: legajoSolicitante,
            usuario_pedido: pedido
                ? (pedido.empleado || '') + (legajoSolicitante ? ' · Leg. ' + legajoSolicitante : '')
                : '',
            obra: metaAsunto.obra,
            proyecto_id: metaAsunto.proyecto_id,
            proyecto_codigo: metaAsunto.proyecto_codigo,
            proyecto_requerimiento: metaAsunto.proyecto_requerimiento,
            proyecto_referencia: metaAsunto.proyecto_referencia,
            imputacion: (pedido && pedido.imputacion) || '',
            observaciones: observaciones,
            observaciones_pedido: metaAsunto.observaciones_pedido,
            fecha: fechaHoraLocal(),
            dispositivo: datosDispositivo()
        };
        if (esEntrega) payload.items = itemsEntrega;

        showToast('Enviando ' + (esEntrega ? 'entrega' : 'anulación') + ' de ' + nro + '...');
        try {
            const resp = await enviarAlBackend(payload);
            if (resp.ok === false) throw new Error(resp.motivo || 'el servidor rechazó la operación');
            registroCache = null;
            showToast('✅ Pedido ' + nro + ' → ' + nuevoEstado + '. El registro se actualiza en 1-2 minutos.', false);
            setTimeout(function () {
                if ($('despachoModal').style.display === 'flex') mostrarDespacho();
                if ($('pedidosModal').style.display === 'flex') mostrarPedidosAlmacen();
            }, 45000);
        } catch (e) {
            showToast('No se pudo cambiar el estado: ' + e.message, true);
        }
    }

    // =========================================================================
    // 10B. DESPACHO (encargado de suministro y administradores)
    //      Enzo escribe por línea cuánto entrega de cada material, deja la causa
    //      de lo que no puede suplir, y recién ahí se puede cerrar el pedido.
    // =========================================================================
    let despachoActual = null;      // pedido abierto en el formulario de despacho
    let despachoMismoUso = true;    // aplicar un mismo uso a todas las líneas entregadas

    /** Legajo de quien hizo el pedido, para avisarle también a él. */
    function legajoDelPedido(nro) {
        const buscado = String(nro || '').trim().toUpperCase();
        if (!buscado) return '';
        const lista = Array.isArray(pedidosAgrupados) ? pedidosAgrupados : [];
        for (let i = 0; i < lista.length; i++) {
            if (String(lista[i].nro || '').trim().toUpperCase() === buscado) return lista[i].legajo || '';
        }
        return '';
    }

    async function mostrarDespacho() {
        if (!sesion || !puedeDespachar(sesion.legajo)) {
            showToast('Solo el encargado de suministro y los administradores pueden despachar pedidos.', true);
            return;
        }
        $('despachoModal').style.display = 'flex';
        $('despachoBody').innerHTML = '<p class="tabla-vacia"><i class="fas fa-circle-notch fa-spin"></i> Leyendo el registro de pedidos...</p>';
        try {
            await obtenerPedidos(true);
            renderDespacho();
            $('despachoUpdatedAt').textContent = 'Datos al ' + new Date().toLocaleTimeString('es-AR');
        } catch (e) {
            $('despachoBody').innerHTML = '<p class="tabla-vacia">No se pudo leer el registro de pedidos.<br><small>' + escaparHTML(e.message) + '</small></p>';
        }
    }

    function pedidosParaDespacho() {
        const q = normalizarTexto($('despachoBuscar').value || '');
        const filtro = String($('despachoFiltro').value || 'PENDIENTE').toUpperCase();
        return pedidosAgrupados.filter(function (p) {
            const esParcial = p.estado === 'PARCIAL' || (p.estado === 'PENDIENTE' && tot(p, 'entregado') > 0);
            if (filtro === 'PENDIENTE' && p.estado !== 'PENDIENTE' && p.estado !== 'PARCIAL') return false;
            if (filtro === 'PARCIAL' && !esParcial) return false;
            if (filtro !== 'TODOS' && filtro !== 'PENDIENTE' && filtro !== 'PARCIAL' && p.estado !== filtro) return false;
            if (q && !coincidePedido(textoBuscablePedido(p), q)) return false;
            return true;
        });
    }

    function tot(p, campo) {
        return (p.detalle || []).reduce(function (a, d) {
            return a + (campo === 'entregado' ? (d.cantidadEntregada || 0) : (d.cantidad || 0));
        }, 0);
    }

    function renderDespacho() {
        const lista = pedidosParaDespacho();
        const pendientes = pedidosAgrupados.filter(function (p) { return p.estado === 'PENDIENTE' || p.estado === 'PARCIAL'; });
        const parciales = pendientes.filter(function (p) { return p.estado === 'PARCIAL' || tot(p, 'entregado') > 0; });
        $('despachoResumen').innerHTML =
            '<span style="font-size:0.82rem; color:#065f46; display:flex; gap:1.1rem; flex-wrap:wrap; align-items:center;">' +
            '<strong><i class="fas fa-hourglass-half"></i> ' + pendientes.length + ' pendiente(s)</strong>' +
            '<strong><i class="fas fa-dolly"></i> ' + parciales.length + ' con entrega parcial</strong>' +
            '<span style="color:var(--text-muted);">' + lista.length + ' pedido(s) en la lista</span>' +
            '</span>';
        if (!lista.length) {
            $('despachoBody').innerHTML = '<p class="tabla-vacia">No hay pedidos para despachar con este filtro.</p>';
            return;
        }
        $('despachoBody').innerHTML = lista.map(function (p) { return renderPedidoCard(p, { mostrarEmpleado: true, acciones: 'despacho' }); }).join('');
        $('despachoBody').querySelectorAll('[data-despachar]').forEach(function (b) {
            b.addEventListener('click', function () { abrirDespacho(b.dataset.despachar); });
        });
        $('despachoBody').querySelectorAll('[data-anular]').forEach(function (b) {
            b.addEventListener('click', function () { cambiarEstadoPedido(b.dataset.anular, 'ANULADO'); });
        });
        $('despachoBody').querySelectorAll('[data-remito]').forEach(function (b) {
            b.addEventListener('click', function () { imprimirRemito(b.dataset.remito); });
        });
    }

    function abrirDespacho(nro) {
        const pedido = pedidosAgrupados.find(function (p) { return p.nro === nro; });
        if (!pedido) { showToast('No se encontró el pedido ' + nro + '.', true); return; }
        if (!puedeDespachar(sesion.legajo)) { showToast('Solo el encargado de suministro puede despachar.', true); return; }
        despachoActual = JSON.parse(JSON.stringify(pedido));
        const usosPrevDet = (despachoActual.detalle || []).map(function (d) { return String(d.uso || '').replace(/[^0-9]/g, ''); }).filter(Boolean);
        despachoMismoUso = !(new Set(usosPrevDet).size > 1);
        renderFormularioDespacho();
    }

    function leerUsoTexto(valor) {
        const crudo = String(valor || '').trim();
        if (!crudo) return '';
        const directo = buscarEnPlan(USOS, crudo);
        if (directo) return directo.codigo;
        const m = crudo.match(/^\s*([0-9]{4,5})\b/);
        if (m) {
            const enc = buscarEnPlan(USOS, m[1]);
            return enc ? enc.codigo : '';
        }
        return '';
    }

    function leerUsoDespacho() {
        if (!despachoActual) return '';
        if (despachoActual.usoCodigo) return despachoActual.usoCodigo;
        return leerComboSimple('despachoUso', USOS);
    }

    function leerImputacionDespacho() {
        const p = despachoActual || {};
        const cuenta = p.cuenta || leerComboSimple('despachoCuenta', CUENTAS);
        const centro = p.centroCosto || leerComboSimple('despachoCentro', CENTROS);
        const ubicacion = p.ubicacion || leerComboSimple('despachoUbicacion', UBICACIONES);
        const uso = leerUsoDespacho();
        const obraInp = $('despachoObra') ? N.normalizarObra($('despachoObra').value) : '';
        const obra = obraInp || p.obra || '00000000';
        return { cuenta: cuenta, centro: centro, ubicacion: ubicacion, uso: uso, obra: obra };
    }

    function renderFormularioDespacho() {
        const p = despachoActual;
        if (!p) return;
        const faltaImpCompleta = !p.cuenta || !p.centroCosto || !p.ubicacion;
        const faltaUso = !p.usoCodigo;
        const mostrarColUso = faltaUso && !despachoMismoUso;
        const ubDespInit = p.ubicacion || LOCALIZACION_FIJA || '1551';
        const ubDespTxt = ubDespInit + (nombreDeUbicacion(ubDespInit) ? ' — ' + nombreDeUbicacion(ubDespInit) : '');
        const tienePrevio = (p.detalle || []).some(function (d) { return (d.cantidadEntregada || 0) > 0; });
        const datalistUsos = faltaUso
            ? '<datalist id="despachoUsosDatalist">' + USOS.map(function (u) {
                return '<option value="' + escaparHTML(u.codigo) + '">' + escaparHTML(u.codigo + ' — ' + u.nombre) + '</option>';
              }).join('') + '</datalist>'
            : '';
        const erpCubiertoPorMat = {};
        if (p.proyectoId && Array.isArray(proyectosIndice)) {
            const proyVinc = proyectosIndice.find(function (pr) { return N.proyectoContieneId(pr, p.proyectoId); });
            if (proyVinc) {
                const estVinc = N.calcularEstadoProyecto(proyVinc, pedidosAgrupados, []);
                (estVinc.items || []).forEach(function (itV) {
                    const mv = (itV.movimientos || []).find(function (m) { return String(m.nro || '').toUpperCase() === String(p.nro || '').toUpperCase(); });
                    if (mv && mv.cubiertoErp > 0) erpCubiertoPorMat[itV.matricula] = mv.cubiertoErp;
                });
            }
        }
        const filas = (p.detalle || []).map(function (d, i) {
            const entregada = Number(d.cantidadEntregada || 0);
            const resto = Math.max(0, N.redondearCantidad((Number(d.cantidad) || 0) - entregada));
            const completo = resto <= 0;
            const usoIni = String(d.uso || '').replace(/[^0-9]/g, '');
            const usoIniTxt = usoIni ? (usoIni + (nombreDeUso(usoIni) ? ' — ' + nombreDeUso(usoIni) : '')) : '';
            const celdaUso = faltaUso
                ? '<td class="col-uso-linea"' + (mostrarColUso ? '' : ' style="display:none;"') + '>' +
                    (completo
                        ? '<span style="font-size:0.75rem; color:var(--text-muted);">' + escaparHTML(usoIni || '—') + '</span>'
                        : '<input type="text" class="entrada-uso" data-linea="' + i + '" list="despachoUsosDatalist" autocomplete="off" spellcheck="false" value="' + escaparHTML(usoIniTxt) + '" placeholder="Cód. uso…" title="Uso contable para esta línea">') +
                  '</td>'
                : '';
            return '<tr data-linea="' + i + '" class="' + (completo ? 'agotado' : '') + '">' +
                '<td><span class="chip">' + escaparHTML(d.matricula) + '</span></td>' +
                '<td>' + escaparHTML(d.descripcion) + '<div class="restaante">UM: ' + escaparHTML(d.um) +
                    ' · pedido ' + escaparHTML(N.formatearCantidad(d.cantidad)) +
                    (entregada > 0 ? ' · <strong>ya entregado ' + escaparHTML(N.formatearCantidad(entregada)) + '</strong>' : '') +
                    (erpCubiertoPorMat[N.normalizarMatricula(d.matricula)] > 0 ? ' · <span style="color:var(--success-color); font-weight:700;">ya entregado por ERP: ' + escaparHTML(N.formatearCantidad(erpCubiertoPorMat[N.normalizarMatricula(d.matricula)])) + '</span>' : '') +
                '</div></td>' +
                '<td style="text-align:right; font-weight:600;">' + escaparHTML(N.formatearCantidad(resto)) + '</td>' +
                '<td class="cant-input">' + (completo
                    ? '<span class="estado-linea completo">Completo</span>'
                    : '<input type="text" inputmode="decimal" class="entrada-cantidad" data-linea="' + i + '" data-max="' + resto + '" value="" placeholder="0">') +
                '</td>' +
                '<td style="text-align:right;" class="saldo-linea">' + escaparHTML(N.formatearCantidad(resto)) + '</td>' +
                celdaUso +
                '<td class="causa-input"><input type="text" class="entrada-causa" data-linea="' + i + '" maxlength="120" value="' + escaparHTML(d.causa || '') + '" placeholder="' + (completo ? '—' : 'Causa si no se entrega todo') + '"' + (completo ? ' disabled' : '') + '></td>' +
            '</tr>';
        }).join('');

        const barraModoUso = faltaUso
            ? '<div class="despacho-uso-modo">' +
                '<label class="despacho-uso-check">' +
                    '<input type="checkbox" id="despachoMismoUsoCheck"' + (despachoMismoUso ? ' checked' : '') + '>' +
                    '<span>Aplicar el mismo uso a todas las líneas entregadas</span>' +
                '</label>' +
                '<button type="button" class="btn btn-secondary btn-sm" id="despachoAplicarUsoTodasBtn" title="Copia el uso elegido a todas las líneas de materiales entregados">' +
                    '<i class="fas fa-clone"></i> Aplicar a todas' +
                '</button>' +
              '</div>'
            : '';

        let cajaUso = '';
        if (faltaImpCompleta) {
            cajaUso = '<div class="despacho-uso-box">' +
                '<div style="font-weight:700; margin-bottom:0.45rem;"><i class="fas fa-tag"></i> Imputación contable completa (proyecto NULL / no es obra — obligatoria al entregar)</div>' +
                '<div class="proy-preview-grid">' +
                    (!p.cuenta
                        ? '<div><label for="despachoCuenta">Cuenta contable <span class="required"></span></label>' +
                          '<div class="combo" id="combodespachoCuenta">' +
                              '<input type="text" id="despachoCuenta" autocomplete="off" spellcheck="false" placeholder="Código o nombre de cuenta…" aria-autocomplete="list" aria-controls="despachoCuentaLista" role="combobox" aria-expanded="false">' +
                              '<button type="button" class="combo-flecha" tabindex="-1" aria-label="Ver cuentas"><i class="fas fa-chevron-down"></i></button>' +
                              '<input type="hidden" id="despachoCuentaValor" value="">' +
                              '<ul class="combo-lista" id="despachoCuentaLista" role="listbox"></ul>' +
                          '</div></div>'
                        : '') +
                    (!p.centroCosto
                        ? '<div><label for="despachoCentro">Centro de costo <span class="required"></span></label>' +
                          '<div class="combo" id="combodespachoCentro">' +
                              '<input type="text" id="despachoCentro" autocomplete="off" spellcheck="false" placeholder="Código o nombre de centro…" aria-autocomplete="list" aria-controls="despachoCentroLista" role="combobox" aria-expanded="false">' +
                              '<button type="button" class="combo-flecha" tabindex="-1" aria-label="Ver centros"><i class="fas fa-chevron-down"></i></button>' +
                              '<input type="hidden" id="despachoCentroValor" value="">' +
                              '<ul class="combo-lista" id="despachoCentroLista" role="listbox"></ul>' +
                          '</div></div>'
                        : '') +
                    (!p.ubicacion
                        ? '<div><label for="despachoUbicacion">Localización <span class="required"></span></label>' +
                          '<div class="combo" id="combodespachoUbicacion">' +
                              '<input type="text" id="despachoUbicacion" autocomplete="off" spellcheck="false" value="' + escaparHTML(ubDespTxt) + '" aria-autocomplete="list" aria-controls="despachoUbicacionLista" role="combobox" aria-expanded="false">' +
                              '<button type="button" class="combo-flecha" tabindex="-1" aria-label="Ver ubicaciones"><i class="fas fa-chevron-down"></i></button>' +
                              '<input type="hidden" id="despachoUbicacionValor" value="' + escaparHTML(ubDespInit) + '">' +
                              '<ul class="combo-lista" id="despachoUbicacionLista" role="listbox"></ul>' +
                          '</div></div>'
                        : '') +
                    (faltaUso
                        ? '<div><label for="despachoUso">Uso contable <span class="required"></span></label>' +
                          '<div class="combo" id="combodespachoUso">' +
                              '<input type="text" id="despachoUso" autocomplete="off" spellcheck="false" placeholder="Código o nombre del uso…" aria-autocomplete="list" aria-controls="despachoUsoLista" role="combobox" aria-expanded="false">' +
                              '<button type="button" class="combo-flecha" tabindex="-1" aria-label="Ver usos"><i class="fas fa-chevron-down"></i></button>' +
                              '<input type="hidden" id="despachoUsoValor" value="">' +
                              '<ul class="combo-lista" id="despachoUsoLista" role="listbox"></ul>' +
                          '</div></div>'
                        : '') +
                    '<div><label for="despachoObra">Código de obra (8 car.)</label>' +
                        '<input type="text" id="despachoObra" maxlength="8" value="' + escaparHTML(p.obra || '00000000') + '" placeholder="00000000" style="text-transform:uppercase;">' +
                        '<small style="font-size:0.7rem; color:var(--text-muted);">Dejá 00000000 si no corresponde a obra.</small></div>' +
                '</div>' +
                barraModoUso +
                '<div class="despacho-uso-hint" id="despachoUsoHint">Completá la imputación del plan oficial antes de registrar la entrega.</div>' +
              '</div>';
        } else if (faltaUso) {
            cajaUso = '<div class="despacho-uso-box">' +
                '<label for="despachoUso"><i class="fas fa-tag"></i> Uso contable (obligatorio para este pedido de proyecto) <span class="required"></span></label>' +
                '<div class="combo" id="combodespachoUso">' +
                    '<input type="text" id="despachoUso" autocomplete="off" spellcheck="false" placeholder="Escribí el código o el nombre del uso…" aria-autocomplete="list" aria-controls="despachoUsoLista" role="combobox" aria-expanded="false">' +
                    '<button type="button" class="combo-flecha" tabindex="-1" aria-label="Ver usos"><i class="fas fa-chevron-down"></i></button>' +
                    '<input type="hidden" id="despachoUsoValor" value="">' +
                    '<ul class="combo-lista" id="despachoUsoLista" role="listbox"></ul>' +
                '</div>' +
                barraModoUso +
                '<div class="despacho-uso-hint" id="despachoUsoHint">Elegí el Uso del plan oficial para completar la imputación antes de registrar la entrega.</div>' +
              '</div>';
        }

        $('despachoBody').innerHTML =
            '<div class="despacho-card" id="despachoForm">' +
                '<div class="despacho-cabecera">' +
                    '<span class="id">' + escaparHTML(p.nro) + '</span>' + chipEstado(p.estado) +
                    '<span class="fecha">' + escaparHTML(formatearFecha(p.fecha)) + '</span>' +
                    '<span><strong>' + escaparHTML(p.empleado) + '</strong> · Leg. ' + escaparHTML(p.legajo) + '</span>' +
                    '<span class="chip obra" id="despachoObraChip">' + (faltaImpCompleta && p.obra === '00000000' ? 'SIN OBRA' : ('OBRA ' + escaparHTML(p.obra))) + '</span>' +
                    (p.proyectoId ? '<span class="chip proyecto"><i class="fas fa-folder-open"></i> PROYECTO</span>' : '') +
                    (faltaImpCompleta
                        ? '<span class="chip uso-pendiente"><i class="fas fa-tag"></i> IMPUTACIÓN PENDIENTE</span>'
                        : (faltaUso ? '<span class="chip uso-pendiente"><i class="fas fa-tag"></i> USO PENDIENTE</span>' : '')) +
                '</div>' +
                '<div class="despacho-meta">' +
                    '<span><strong>Cuenta:</strong> <span id="despachoCuentaResumen">' + (p.cuenta ? escaparHTML(etiquetaCuenta(p.cuenta)) : '<em>A definir al entregar</em>') + '</span></span>' +
                    '<span><strong>Uso:</strong> <span id="despachoUsoResumen">' + (faltaUso ? '<em>A definir al entregar</em>' : escaparHTML(etiquetaUso(p.usoCodigo))) + '</span></span>' +
                    '<span><strong>Centro de costo:</strong> <span id="despachoCentroResumen">' + (p.centroCosto ? escaparHTML(p.centroCosto) : '<em>A definir al entregar</em>') + '</span></span>' +
                    '<span><strong>Localización:</strong> <span id="despachoUbicResumen">' + (p.ubicacion ? escaparHTML(p.ubicacion) : '<em>A definir al entregar</em>') + '</span></span>' +
                    (p.referenciaProyecto ? '<span><strong>Referencia:</strong> ' + escaparHTML(p.referenciaProyecto) + '</span>' : '') +
                    '<span><strong>Imputación:</strong> <span class="imp" id="despachoImpPreview">' + escaparHTML(p.imputacion) + '</span></span>' +
                    '<span><strong>Observaciones del solicitante:</strong> ' + escaparHTML(p.observaciones || '—') + '</span>' +
                '</div>' +
                cajaUso +
                (tienePrevio ? '<div class="proy-aviso info"><i class="fas fa-circle-info"></i><span>Este pedido ya tiene entregas previas. Ingresá únicamente las cantidades que entregás <strong>ahora</strong> (se suman al acumulado).</span></div>' : '') +
                '<div style="display:flex; justify-content:flex-end; margin-bottom:0.45rem;">' +
                    '<button type="button" class="btn btn-secondary btn-sm" id="despachoCompletarTodoBtn"><i class="fas fa-check-double"></i> Completar todo lo pendiente</button>' +
                '</div>' +
                '<div class="table-responsive">' + datalistUsos + '<table class="despacho-tabla"><thead><tr>' +
                    '<th>Matrícula</th><th>Material</th><th style="text-align:right;">' + (tienePrevio ? 'Resta' : 'Pedido') + '</th>' +
                    '<th>' + (tienePrevio ? 'Entrega hoy' : 'Entrega') + '</th><th style="text-align:right;">Pendiente</th>' +
                    (faltaUso ? '<th class="col-uso-linea"' + (mostrarColUso ? '' : ' style="display:none;"') + '>Uso</th>' : '') +
                    '<th>Causa</th>' +
                '</tr></thead><tbody>' + filas + '</tbody></table></div>' +
                '<div class="despacho-campos">' +
                    '<div><label for="despachoObservaciones">Observaciones del despacho <span class="required"></span></label>' +
                        '<input type="text" id="despachoObservaciones" maxlength="300" placeholder="Obligatorio: qué se entrega, qué falta, aclaraciones..." value="' + escaparHTML(p.observacionesDespacho || '') + '"></div>' +
                    '<div><label>Entrega</label>' +
                        '<input type="text" readonly value="' + escaparHTML((sesion ? sesion.nombre + ' · Leg. ' + sesion.legajo : '') + ' · ' + fechaHoraLocal()) + '"></div>' +
                '</div>' +
                '<div class="despacho-pie">' +
                    '<div class="totales" id="despachoTotales"></div>' +
                    '<div class="despacho-acciones">' +
                        '<button type="button" class="btn btn-secondary btn-sm" id="despachoCancelarBtn">Volver</button>' +
                        '<button type="button" class="btn btn-secondary btn-sm" id="despachoRemitoPrevBtn"><i class="fas fa-print"></i> Remito</button>' +
                        '<button type="button" class="btn btn-primary btn-sm" id="despachoGuardarBtn"><i class="fas fa-save"></i> Registrar entrega</button>' +
                    '</div>' +
                '</div>' +
            '</div>';

        function montarComboDesp(id, plan, inicial) {
            if (!$(id)) return;
            combos[id] = prepararCombo(id, function () { return plan; }, {
                alElegir: function () { recalcularDespacho(); },
                alEscribir: function () { recalcularDespacho(); }
            });
            if (combos[id]) combos[id].cargar(plan);
            if (inicial) {
                const enc = buscarEnPlan(plan, inicial);
                if (enc) {
                    if ($(id + 'Valor')) $(id + 'Valor').value = enc.codigo;
                    $(id).value = enc.codigo + ' — ' + enc.nombre;
                }
            }
            $(id).addEventListener('blur', function () { setTimeout(recalcularDespacho, 150); });
        }
        if (faltaImpCompleta) {
            montarComboDesp('despachoCuenta', CUENTAS, '');
            montarComboDesp('despachoCentro', CENTROS, '');
            montarComboDesp('despachoUbicacion', UBICACIONES, ubDespInit);
            if ($('despachoObra')) {
                $('despachoObra').addEventListener('input', function () {
                    const ob = N.normalizarObra($('despachoObra').value);
                    if ($('despachoObra').value !== ob) $('despachoObra').value = ob;
                    recalcularDespacho();
                });
            }
        }
        function sincronizarVisibilidadColUso() {
            const visible = faltaUso && !despachoMismoUso;
            $('despachoBody').querySelectorAll('.col-uso-linea').forEach(function (el) {
                el.style.display = visible ? '' : 'none';
            });
        }
        function aplicarUsoATodasLineas(mostrarAviso) {
            let codigo = leerComboSimple('despachoUso', USOS);
            if (!codigo) {
                const inputs = Array.from($('despachoBody').querySelectorAll('.entrada-uso'));
                for (let k = 0; k < inputs.length; k++) {
                    const c = leerUsoTexto(inputs[k].value);
                    if (c) { codigo = c; break; }
                }
            }
            if (!codigo) {
                if (mostrarAviso) showToast('Elegí primero un Uso contable para aplicar a todas las líneas.', true);
                if ($('despachoUso')) $('despachoUso').focus();
                return;
            }
            const enc = buscarEnPlan(USOS, codigo);
            const textoUso = enc ? (enc.codigo + ' — ' + enc.nombre) : codigo;
            if ($('despachoUsoValor')) $('despachoUsoValor').value = codigo;
            if ($('despachoUso') && !leerComboSimple('despachoUso', USOS)) $('despachoUso').value = textoUso;
            let aplicadas = 0;
            const filasInp = Array.from($('despachoBody').querySelectorAll('tr[data-linea]'));
            const hayConEntrega = filasInp.some(function (tr) {
                const ci = tr.querySelector('.entrada-cantidad');
                return ci && Number(String(ci.value || '').replace(',', '.')) > 0;
            });
            filasInp.forEach(function (tr) {
                const ui = tr.querySelector('.entrada-uso');
                if (!ui) return;
                const ci = tr.querySelector('.entrada-cantidad');
                const cant = ci ? (Number(String(ci.value || '').replace(',', '.')) || 0) : 0;
                if (!hayConEntrega || cant > 0) {
                    ui.value = textoUso;
                    aplicadas++;
                }
            });
            recalcularDespacho();
            if (mostrarAviso) {
                showToast('Uso ' + codigo + ' aplicado a ' + aplicadas + ' línea(s)' + (hayConEntrega ? ' con entrega.' : ' pendientes.'));
            }
        }
        if (faltaUso) {
            montarComboDesp('despachoUso', USOS, '');
            const chkMismo = $('despachoMismoUsoCheck');
            if (chkMismo) {
                chkMismo.addEventListener('change', function () {
                    despachoMismoUso = !!chkMismo.checked;
                    sincronizarVisibilidadColUso();
                    if (!despachoMismoUso) {
                        const actual = leerComboSimple('despachoUso', USOS);
                        if (actual) {
                            const enc = buscarEnPlan(USOS, actual);
                            const txt = enc ? (enc.codigo + ' — ' + enc.nombre) : actual;
                            $('despachoBody').querySelectorAll('.entrada-uso').forEach(function (ui) {
                                if (!String(ui.value || '').trim()) ui.value = txt;
                            });
                        }
                    }
                    recalcularDespacho();
                });
            }
            const btnTodas = $('despachoAplicarUsoTodasBtn');
            if (btnTodas) {
                btnTodas.addEventListener('click', function () { aplicarUsoATodasLineas(true); });
            }
            $('despachoBody').querySelectorAll('.entrada-uso').forEach(function (ui) {
                ui.addEventListener('input', recalcularDespacho);
                ui.addEventListener('change', function () {
                    const c = leerUsoTexto(ui.value);
                    if (c) {
                        const enc = buscarEnPlan(USOS, c);
                        if (enc) ui.value = enc.codigo + ' — ' + enc.nombre;
                    }
                    recalcularDespacho();
                });
            });
        }

        $('despachoCompletarTodoBtn').addEventListener('click', function () {
            $('despachoBody').querySelectorAll('.entrada-cantidad').forEach(function (inp) {
                const maxVal = Number(inp.dataset.max || 0);
                if (maxVal > 0) inp.value = N.formatearCantidad(maxVal);
            });
            if (!String($('despachoObservaciones').value || '').trim()) {
                $('despachoObservaciones').value = 'Todos los materiales pendientes fueron entregados';
            }
            recalcularDespacho();
        });
        $('despachoBody').querySelectorAll('.entrada-cantidad').forEach(function (inp) {
            inp.addEventListener('input', function () {
                inp.value = inp.value.replace(/[^0-9.,]/g, '');
                recalcularDespacho();
            });
        });
        $('despachoBody').querySelectorAll('.entrada-causa').forEach(function (inp) {
            inp.addEventListener('input', recalcularDespacho);
        });
        $('despachoObservaciones').addEventListener('input', recalcularDespacho);
        $('despachoCancelarBtn').addEventListener('click', function () { despachoActual = null; renderDespacho(); });
        $('despachoRemitoPrevBtn').addEventListener('click', function () { registrarDespacho(true); });
        $('despachoGuardarBtn').addEventListener('click', function () { registrarDespacho(false); });
        recalcularDespacho();
    }

    // Recalcula pendientes y totales mientras Enzo escribe.
    function recalcularDespacho() {
        if (!despachoActual) return;
        let totalPendInicial = 0, totalEntrega = 0;
        const errores = [], avisos = [];
        $('despachoBody').querySelectorAll('tr[data-linea]').forEach(function (tr) {
            const i = Number(tr.dataset.linea);
            const d = despachoActual.detalle[i];
            const entregadaPrev = Number(d.cantidadEntregada || 0);
            const pendPrev = Math.max(0, N.redondearCantidad((Number(d.cantidad) || 0) - entregadaPrev));
            const inp = tr.querySelector('.entrada-cantidad');
            const causa = tr.querySelector('.entrada-causa');
            let valor = 0;
            if (inp && pendPrev > 0) {
                const crudo = inp.value.trim();
                if (crudo) {
                    const problema = N.validarCantidad(crudo);
                    if (problema) errores.push(d.descripcion + ': ' + problema);
                    else {
                        valor = Number(crudo.replace(',', '.'));
                        if (valor > pendPrev + 0.0001) {
                            errores.push(d.descripcion + ': la entrega no puede superar el pendiente (' + N.formatearCantidad(pendPrev) + ').');
                            valor = 0;
                        }
                    }
                }
            }
            const resto = Math.max(0, N.redondearCantidad(pendPrev - valor));
            tr.querySelector('.saldo-linea').textContent = N.formatearCantidad(resto);
            totalPendInicial += pendPrev;
            totalEntrega += valor;
            if (resto > 0 && causa && String(causa.value || '').trim().length < 3) avisos.push(d.descripcion);
        });

        const faltaImpCompleta = !despachoActual.cuenta || !despachoActual.centroCosto || !despachoActual.ubicacion;
        const faltaUso = !despachoActual.usoCodigo;
        let usosLineaDistintos = [];
        let usosLineaFaltantes = 0;
        let usosLineaInvalidos = 0;
        if (faltaUso && !despachoMismoUso) {
            $('despachoBody').querySelectorAll('tr[data-linea]').forEach(function (tr) {
                const ci = tr.querySelector('.entrada-cantidad');
                const ui = tr.querySelector('.entrada-uso');
                if (!ui) return;
                const cant = ci ? (Number(String(ci.value || '').replace(',', '.')) || 0) : 0;
                const crudoU = String(ui.value || '').trim();
                const codU = leerUsoTexto(crudoU);
                if (cant > 0) {
                    if (!crudoU) { usosLineaFaltantes++; ui.classList.add('invalido'); }
                    else if (!codU) { usosLineaInvalidos++; ui.classList.add('invalido'); }
                    else {
                        ui.classList.remove('invalido');
                        if (usosLineaDistintos.indexOf(codU) < 0) usosLineaDistintos.push(codU);
                    }
                } else if (crudoU && !codU) {
                    ui.classList.add('invalido');
                } else {
                    ui.classList.remove('invalido');
                }
            });
        }
        if (faltaImpCompleta || faltaUso) {
            const dImp = leerImputacionDespacho();
            const usoPorLineaActivo = faltaUso && !despachoMismoUso;
            const usoEfectivo = usoPorLineaActivo
                ? (usosLineaDistintos.length === 1 ? usosLineaDistintos[0] : '')
                : dImp.uso;
            const ub = dImp.ubicacion || LOCALIZACION_FIJA || '1551';
            const imp = (dImp.cuenta && dImp.centro && dImp.ubicacion && usoEfectivo && N.validarObra(dImp.obra).ok)
                ? (N.armarImputacion(dImp.cuenta, dImp.centro, dImp.ubicacion, usoEfectivo, dImp.obra) || despachoActual.imputacion)
                : (usoPorLineaActivo && usosLineaDistintos.length > 1 && dImp.cuenta && dImp.centro && dImp.ubicacion
                    ? ('1-E-' + dImp.cuenta + '-' + dImp.centro + '-' + ub + '-VARIOS-' + dImp.obra)
                    : N.armarImputacionVisible(dImp.cuenta, dImp.centro, faltaImpCompleta ? dImp.ubicacion : ub, usoEfectivo, dImp.obra, faltaUso, faltaImpCompleta) || despachoActual.imputacion);
            if ($('despachoImpPreview')) $('despachoImpPreview').textContent = imp;
            if ($('despachoCuentaResumen')) $('despachoCuentaResumen').innerHTML = dImp.cuenta ? escaparHTML(etiquetaCuenta(dImp.cuenta)) : '<em>A definir al entregar</em>';
            if ($('despachoCentroResumen')) $('despachoCentroResumen').innerHTML = dImp.centro ? escaparHTML(dImp.centro) : '<em>A definir al entregar</em>';
            if ($('despachoUbicResumen')) $('despachoUbicResumen').innerHTML = (dImp.ubicacion || (!faltaImpCompleta ? ub : '')) ? escaparHTML(dImp.ubicacion || ub) : '<em>A definir al entregar</em>';
            if ($('despachoUsoResumen')) {
                if (usoPorLineaActivo && usosLineaDistintos.length > 1) {
                    $('despachoUsoResumen').textContent = usosLineaDistintos.join(', ') + ' (por línea)';
                } else if (usoEfectivo) {
                    $('despachoUsoResumen').textContent = etiquetaUso(usoEfectivo);
                } else {
                    $('despachoUsoResumen').innerHTML = usoPorLineaActivo ? '<em>Elegir por línea</em>' : '<em>A definir al entregar</em>';
                }
            }
            if ($('despachoObraChip') && faltaImpCompleta) $('despachoObraChip').textContent = dImp.obra === '00000000' ? 'SIN OBRA' : ('OBRA ' + dImp.obra);
            const usosOk = usoPorLineaActivo
                ? (usosLineaFaltantes === 0 && usosLineaInvalidos === 0 && (totalEntrega <= 0 || usosLineaDistintos.length > 0))
                : !!dImp.uso;
            const impLista = !!(dImp.cuenta && dImp.centro && dImp.ubicacion && usosOk && N.validarObra(dImp.obra).ok && (totalEntrega > 0 || !usoPorLineaActivo));
            if ($('despachoUsoHint')) {
                if (impLista) {
                    $('despachoUsoHint').innerHTML = '<i class="fas fa-circle-check" style="color:var(--success-color);"></i> Imputación final: <strong>' + escaparHTML(imp) + '</strong>' +
                        (usoPorLineaActivo && usosLineaDistintos.length > 1 ? ' (usos: ' + escaparHTML(usosLineaDistintos.join(', ')) + ')' : '');
                } else if (usoPorLineaActivo) {
                    $('despachoUsoHint').textContent = 'Indicá un Uso contable en cada línea entregada, o usá «Aplicar a todas» para copiar el mismo uso.';
                } else {
                    $('despachoUsoHint').textContent = faltaImpCompleta
                        ? 'Completá Cuenta, Centro de costo, Localización y Uso del plan oficial antes de registrar la entrega.'
                        : 'Elegí el Uso del plan oficial para completar la imputación antes de registrar la entrega.';
                }
            }
            if (faltaImpCompleta) {
                if (!N.validarObra(dImp.obra).ok) errores.unshift('Código de obra inválido (8 caracteres o 00000000).');
                else if (!dImp.cuenta) errores.unshift('Seleccioná la Cuenta contable del pedido.');
                else if (!dImp.centro) errores.unshift('Seleccioná el Centro de costo del pedido.');
                else if (!dImp.ubicacion) errores.unshift('Seleccioná la Localización del pedido.');
                else if (!usosOk) errores.unshift(usoPorLineaActivo
                    ? (usosLineaInvalidos ? 'Hay un Uso inválido en las líneas entregadas.' : 'Elegí el Uso en todas las líneas entregadas.')
                    : 'Seleccioná el Uso contable del pedido.');
            } else if (!usosOk) {
                errores.unshift(usoPorLineaActivo
                    ? (usosLineaInvalidos ? 'Hay un Uso inválido en las líneas entregadas.' : 'Elegí el Uso en todas las líneas entregadas (' + usosLineaFaltantes + ' pendiente/s).')
                    : 'Seleccioná el Uso contable del pedido.');
            }
        }

        const obs = String($('despachoObservaciones').value || '').trim();
        if (totalEntrega <= 0) errores.push('Cargá al menos una cantidad entregada.');
        if (!errores.length && obs.length < 3) errores.push('Completá las observaciones del despacho.');
        const saldoFinal = Math.max(0, N.redondearCantidad(totalPendInicial - totalEntrega));
        $('despachoTotales').innerHTML =
            '<span>Pendiente inicial: <strong>' + escaparHTML(N.formatearCantidad(totalPendInicial)) + '</strong></span>' +
            '<span>Entrega: <strong>' + escaparHTML(N.formatearCantidad(totalEntrega)) + '</strong></span>' +
            '<span>Queda pendiente: <strong style="color:' + (saldoFinal > 0 ? '#b45309' : '#047857') + ';">' + escaparHTML(N.formatearCantidad(saldoFinal)) + '</strong></span>' +
            (errores.length ? '<span style="color:var(--danger-color);"><i class="fas fa-triangle-exclamation"></i> ' + escaparHTML(errores[0]) + '</span>' : '') +
            (!errores.length && avisos.length ? '<span style="color:#b45309;"><i class="fas fa-triangle-exclamation"></i> Faltan causas: ' + escaparHTML(avisos[0]) + (avisos.length > 1 ? ' (+' + (avisos.length - 1) + ')' : '') + '</span>' : '');
        const boton = $('despachoGuardarBtn');
        if (boton) boton.disabled = errores.length > 0 || avisos.length > 0;
    }

    async function registrarDespacho(soloRemito) {
        if (!despachoActual) return;
        if (!puedeDespachar(sesion.legajo)) { showToast('Solo el encargado de suministro puede registrar entregas.', true); return; }
        const obs = String($('despachoObservaciones').value || '').replace(/\s+/g, ' ').trim();
        const items = [];
        const problemas = [];
        let total = 0;

        const faltaImpCompleta = !despachoActual.cuenta || !despachoActual.centroCosto || !despachoActual.ubicacion;
        const faltaUso = !despachoActual.usoCodigo;
        const usoPorLineaActivo = faltaUso && !despachoMismoUso;
        const dImp = leerImputacionDespacho();
        const usosEntDistintos = [];

        $('despachoBody').querySelectorAll('tr[data-linea]').forEach(function (tr) {
            const i = Number(tr.dataset.linea);
            const d = despachoActual.detalle[i];
            const inp = tr.querySelector('.entrada-cantidad');
            if (!inp) return;
            const entregadaPrev = Number(d.cantidadEntregada || 0);
            const pendPrev = Math.max(0, N.redondearCantidad((Number(d.cantidad) || 0) - entregadaPrev));
            if (pendPrev <= 0) return;
            const crudo = inp.value.trim();
            const causa = String(tr.querySelector('.entrada-causa').value || '').replace(/\s+/g, ' ').trim();
            const valor = crudo ? Number(crudo.replace(',', '.')) : 0;
            if (crudo) {
                const problema = N.validarCantidad(crudo);
                if (problema) { problemas.push(d.descripcion + ': ' + problema); return; }
                if (valor > pendPrev + 0.0001) { problemas.push(d.descripcion + ': entrega mayor al pendiente.'); return; }
            }
            const restoDespues = Math.max(0, N.redondearCantidad(pendPrev - valor));
            if (restoDespues > 0 && causa.length < 3) { problemas.push(d.descripcion + ': falta la causa de la entrega parcial.'); return; }
            let usoLinea = '';
            if (valor > 0 && (faltaUso || faltaImpCompleta)) {
                if (usoPorLineaActivo) {
                    const ui = tr.querySelector('.entrada-uso');
                    usoLinea = ui ? leerUsoTexto(ui.value) : '';
                    if (!soloRemito && !usoLinea) {
                        problemas.push(d.descripcion + ': elegí un Uso contable válido para esta línea.');
                        return;
                    }
                } else {
                    usoLinea = dImp.uso || despachoActual.usoCodigo || '';
                }
                if (usoLinea && usosEntDistintos.indexOf(usoLinea) < 0) usosEntDistintos.push(usoLinea);
            }
            const itemEnt = {
                matricula: d.matricula,
                descripcion: d.descripcion || '',
                um: d.um || '',
                pedido: Number(d.cantidad),
                cantidad: valor,
                causa: restoDespues > 0 ? causa : ''
            };
            if (usoLinea && valor > 0) itemEnt.uso = usoLinea;
            items.push(itemEnt);
            total += valor;
        });

        const cuentaFinal = dImp.cuenta || despachoActual.cuenta || '';
        const ccFinal = dImp.centro || despachoActual.centroCosto || '';
        const ubDesp = dImp.ubicacion || despachoActual.ubicacion || (faltaImpCompleta ? '' : (LOCALIZACION_FIJA || '1551'));
        const usoFinal = usoPorLineaActivo
            ? (usosEntDistintos[0] || dImp.uso || despachoActual.usoCodigo || '')
            : (dImp.uso || despachoActual.usoCodigo || '');
        const tieneMultiplesUsos = usosEntDistintos.length > 1;
        const obraFinal = (faltaImpCompleta ? dImp.obra : (despachoActual.obra || '')) || '00000000';
        if (!soloRemito) {
            if (faltaImpCompleta) {
                if (!N.validarObra(obraFinal).ok) { showToast('El código de obra debe tener 8 caracteres (o 00000000).', true); if ($('despachoObra')) $('despachoObra').focus(); return; }
                if (!cuentaFinal) { showToast('Seleccioná la Cuenta contable antes de registrar la entrega.', true); if ($('despachoCuenta')) $('despachoCuenta').focus(); return; }
                if (!ccFinal) { showToast('Seleccioná el Centro de costo antes de registrar la entrega.', true); if ($('despachoCentro')) $('despachoCentro').focus(); return; }
                if (!ubDesp) { showToast('Seleccioná la Localización antes de registrar la entrega.', true); if ($('despachoUbicacion')) $('despachoUbicacion').focus(); return; }
            }
            if ((faltaUso || faltaImpCompleta) && !usoPorLineaActivo && !usoFinal) {
                showToast('Seleccioná el Uso contable antes de registrar la entrega.', true);
                if ($('despachoUso')) $('despachoUso').focus();
                return;
            }
        }
        const impFinal = (cuentaFinal && ccFinal && ubDesp && usoFinal && N.validarObra(obraFinal).ok)
            ? (N.armarImputacion(cuentaFinal, ccFinal, ubDesp, usoFinal, obraFinal) || despachoActual.imputacion)
            : (despachoActual.imputacion || '');

        if (problemas.length) { showToast(problemas[0], true); return; }
        if (!items.length || total <= 0) { showToast('Cargá al menos una cantidad entregada.', true); return; }
        if (obs.length < 3) { showToast('Las observaciones del despacho son obligatorias.', true); $('despachoObservaciones').focus(); return; }

        if (soloRemito) {
            mostrarRemito(Object.assign({}, despachoActual, {
                obra: obraFinal,
                cuenta: cuentaFinal,
                centroCosto: ccFinal,
                ubicacion: ubDesp,
                usoCodigo: usoFinal,
                imputacion: impFinal,
                entrega: items, observacionesDespacho: obs,
                entregadoPor: sesion.nombre + ' · Leg. ' + sesion.legajo,
                fechaEntrega: fechaHoraLocal(), numeroRemito: '(vista previa sin registrar)'
            }));
            return;
        }

        const boton = $('despachoGuardarBtn');
        boton.disabled = true;
        boton.innerHTML = '<i class="fas fa-circle-notch fa-spin"></i> Registrando...';
        try {
            // SIN SOLICITANTE NO SE APRUEBA: si no se sabe a quién avisarle, el
        // pedido no puede quedar aprobado. Antes, cuando el registro no traía
        // el legajo, se mandaba vacío y el solicitante nunca recibía el mail.
        const legajoSolicitante = String(
            despachoActual.legajo || legajoDelPedido(despachoActual.nro) || ''
        ).trim();
        if (!legajoSolicitante) {
            showToast('No se pudo identificar al solicitante de ' + despachoActual.nro +
                      ': no se puede aprobar sin poder avisarle por mail.', true);
            return;
        }

        const resp = await enviarAlBackend({
                accion: 'pedido_entregar',
                nro_pedido: despachoActual.nro,
                legajo: sesion.legajo,
                admin_legajo: sesion.legajo,
                encargado: sesion.nombre,
                legajo_pedido: legajoSolicitante,
                solicitante_legajo: legajoSolicitante,
                usuario_pedido: (despachoActual.empleado || '') +
                    (legajoSolicitante ? ' · Leg. ' + legajoSolicitante : ''),
                obra: obraFinal,
                cuenta: cuentaFinal,
                centro_costo: ccFinal,
                ubicacion: ubDesp,
                uso: usoFinal,
                uso_en_entrega: faltaUso || faltaImpCompleta,
                uso_por_linea: tieneMultiplesUsos,
                imputacion_en_entrega: faltaImpCompleta,
                proyecto_id: despachoActual.proyectoId || '',
                proyecto_codigo: datosAsuntoPedido(despachoActual).proyecto_codigo,
                proyecto_requerimiento: datosAsuntoPedido(despachoActual).proyecto_requerimiento,
                proyecto_referencia: despachoActual.referenciaProyecto || '',
                imputacion: impFinal,
                observaciones: obs,
                observaciones_pedido: datosAsuntoPedido(despachoActual).observaciones_pedido,
                items: items,
                fecha: fechaHoraLocal(),
                dispositivo: datosDispositivo()
            });
            if (resp.ok === false) throw new Error(resp.motivo || 'el servidor rechazó la entrega');
            const numeroRemito = (resp && resp.remito) || ('R-' + String(despachoActual.nro || '').replace('P-', ''));
            const remito = Object.assign({}, despachoActual, {
                obra: obraFinal,
                cuenta: cuentaFinal,
                centroCosto: ccFinal,
                ubicacion: ubDesp,
                usoCodigo: usoFinal,
                imputacion: impFinal,
                entrega: items,
                observacionesDespacho: obs,
                entregadoPor: sesion.nombre + ' · Leg. ' + sesion.legajo,
                fechaEntrega: fechaHoraLocal(),
                numeroRemito: numeroRemito
            });
            // Confirmar a quién le llegó: si el solicitante no tiene casilla
            // configurada, hay que decirlo en pantalla y no dejarlo pasar.
            const destinatarios = (resp.mail && resp.mail.para) || [];
            const avisado = resp.solicitante ? resp.solicitante.avisado : null;
            if (avisado === false) {
                showToast('⚠ Pedido aprobado y remito ' + numeroRemito + ' emitido, pero ' +
                          (despachoActual.empleado || 'el solicitante') +
                          ' NO tiene casilla de mail configurada: no se le pudo avisar.', true);
            } else if (destinatarios.length) {
                showToast('✅ Pedido aprobado · Remito ' + numeroRemito +
                          '. Aviso enviado a ' + destinatarios.join(', ') + '.');
            } else {
                showToast('✅ Pedido aprobado · Remito ' + numeroRemito +
                          '. El registro se actualiza en 1-2 min.');
            }
            registroCache = null;
            despachoActual = null;
            mostrarRemito(remito);
            setTimeout(function () { mostrarDespacho(); }, 45000);
            renderDespacho();
        } catch (e) {
            showToast('No se pudo registrar la entrega: ' + e.message, true);
            boton.disabled = false;
            boton.innerHTML = '<i class="fas fa-save"></i> Registrar entrega';
        }
    }

    // =========================================================================
    // 10C. PROYECTOS (PDF / EXCEL)
    //      Permite subir el listado de materiales pendientes del ERP, buscarlo
    //      por código (col. B) o referencia (col. J), ver lo ya pedido/entregado
    //      y solicitar solo las cantidades disponibles sin duplicar.
    // =========================================================================
    let proyectosIndice = [];
    let proyectosIndiceTs = 0;
    let proyectosTabActual = 'buscar';
    let proyectosBusqueda = '';
    let proyectosFiltro = 'TODOS';
    let proyectoActivoId = '';
    let proyectoDetalleFiltro = '';
    let proyectoOcultarAgotados = false;
    let proyectoSeleccion = {};       // { matricula: { marcado, cantidad } }
    let proyectoCargaEstado = null;   // { nombreArchivo, base64, proyectos, sincronizarCompleto }
    let proyectosEliminados = [];     // papelera (indice.eliminados) para poder deshacer
    let proyectosPapeleraAbierta = false;
    let ultimoBorradoProyecto = null; // { ids, lote, texto, timer }
    let proyectoObsBorrador = '';
    let proyectoObsPid = '';
    let proyectoImpBorrador = {};
    let backendSoportaProyectos = null;
    let proyectosPedidosOk = true;
    let proyectosPedidosErr = '';
    let promesaPdfJs = null;

    function escSel(s) {
        return (window.CSS && typeof window.CSS.escape === 'function')
            ? window.CSS.escape(String(s || ''))
            : String(s || '').replace(/["\\]/g, '\\$&');
    }

    function cargarPdfJs() {
        if (window.pdfjsLib && window.pdfjsLib.getDocument) {
            try { window.pdfjsLib.GlobalWorkerOptions.workerSrc = CONFIG.PDFJS_WORKER_URL; } catch (e) {}
            return Promise.resolve(window.pdfjsLib);
        }
        if (promesaPdfJs) return promesaPdfJs;
        promesaPdfJs = new Promise(function (resolve, reject) {
            const timeout = setTimeout(function () {
                promesaPdfJs = null;
                reject(new Error('No se pudo cargar el lector de PDF (tiempo agotado). Podés subir el archivo Excel (.xls/.xlsx) como alternativa.'));
            }, 15000);
            function listo() {
                clearTimeout(timeout);
                if (window.pdfjsLib && window.pdfjsLib.getDocument) {
                    try { window.pdfjsLib.GlobalWorkerOptions.workerSrc = CONFIG.PDFJS_WORKER_URL; } catch (e) {}
                    resolve(window.pdfjsLib);
                } else {
                    promesaPdfJs = null;
                    reject(new Error('El lector de PDF no quedó disponible.'));
                }
            }
            const existente = document.querySelector('script[src*="pdf.min.js"]');
            if (existente) {
                existente.addEventListener('load', listo, { once: true });
                existente.addEventListener('error', function () {
                    clearTimeout(timeout);
                    promesaPdfJs = null;
                    reject(new Error('No se pudo descargar pdf.js desde el CDN.'));
                }, { once: true });
                setTimeout(function () { if (window.pdfjsLib) listo(); }, 250);
                return;
            }
            const s = document.createElement('script');
            s.src = CONFIG.PDFJS_URL;
            s.async = true;
            s.onload = listo;
            s.onerror = function () {
                clearTimeout(timeout);
                promesaPdfJs = null;
                reject(new Error('No se pudo descargar el lector de PDF. Verificá tu conexión o subí un archivo Excel (.xls/.xlsx).'));
            };
            document.head.appendChild(s);
        });
        return promesaPdfJs;
    }

    function leerArchivoComoBase64(file) {
        return new Promise(function (resolve, reject) {
            const reader = new FileReader();
            reader.onload = function () {
                const res = String(reader.result || '');
                const coma = res.indexOf(',');
                resolve(coma >= 0 ? res.slice(coma + 1) : res);
            };
            reader.onerror = function () { reject(new Error('No se pudo leer el archivo seleccionado.')); };
            reader.readAsDataURL(file);
        });
    }

    async function extraerProyectosDeArchivo(file) {
        if (!file) throw new Error('No se seleccionó ningún archivo.');
        const nombre = N.sanitizarNombrePdf(file.name);
        if (!/\.(pdf|xlsx|xls)$/i.test(nombre)) {
            throw new Error('Formato no soportado. Subí un archivo .pdf, .xlsx o .xls.');
        }
        if (file.size > 24 * 1024 * 1024) {
            throw new Error('El archivo supera el límite de 24 MB.');
        }
        const buffer = await file.arrayBuffer();
        const base64 = await leerArchivoComoBase64(file);
        let proyectos = [];

        if (/\.pdf$/i.test(nombre)) {
            const pdfjs = await cargarPdfJs();
            const bytes = new Uint8Array(buffer);
            let doc;
            try {
                doc = await pdfjs.getDocument({ data: bytes.slice() }).promise;
            } catch (errWorker) {
                doc = await pdfjs.getDocument({ data: bytes.slice(), disableWorker: true }).promise;
            }
            const paginas = [];
            for (let num = 1; num <= doc.numPages; num++) {
                const page = await doc.getPage(num);
                const tc = await page.getTextContent({ disableCombineTextItems: false });
                paginas.push(tc.items || []);
            }
            proyectos = N.parsearFilasPdfProyecto(paginas, { nombreArchivo: nombre, maestro: MATERIALES });
        } else {
            await asegurarXlsx();
            const wb = XLSX.read(buffer, { type: 'array' });
            const todasFilas = [];
            wb.SheetNames.forEach(function (sn) {
                const aoa = XLSX.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: '' });
                aoa.forEach(function (r) { todasFilas.push(r); });
            });
            proyectos = N.parsearTablaProyecto(todasFilas, { nombreArchivo: nombre, maestro: MATERIALES });
        }
        return { nombreArchivo: nombre, base64: base64, proyectos: proyectos };
    }

    function leerRecientesProyectos() {
        try {
            const crudo = localStorage.getItem(CONFIG.CLAVE_PROYECTOS_RECIENTES);
            const lista = crudo ? JSON.parse(crudo) : [];
            if (!Array.isArray(lista)) return [];
            const limite = Date.now() - 20 * 60 * 1000;
            const vigentes = lista.filter(function (x) { return x && Number(x.ts || 0) > limite; });
            if (vigentes.length !== lista.length) {
                localStorage.setItem(CONFIG.CLAVE_PROYECTOS_RECIENTES, JSON.stringify(vigentes));
            }
            return vigentes;
        } catch (e) {
            return [];
        }
    }

    function guardarRecienteProyecto(entry) {
        try {
            const lista = leerRecientesProyectos().filter(function (x) { return x.nro !== entry.nro; });
            lista.unshift(Object.assign({}, entry, { ts: Date.now() }));
            localStorage.setItem(CONFIG.CLAVE_PROYECTOS_RECIENTES, JSON.stringify(lista.slice(0, 30)));
        } catch (e) {}
    }

    function limpiarRecientesConfirmados(pedidos) {
        try {
            const lista = leerRecientesProyectos();
            if (!lista.length || !Array.isArray(pedidos)) return;
            const nros = {};
            pedidos.forEach(function (p) { if (p && p.nro) nros[String(p.nro).toUpperCase()] = true; });
            const restantes = lista.filter(function (r) { return !nros[String(r.nro || '').toUpperCase()]; });
            if (restantes.length !== lista.length) {
                localStorage.setItem(CONFIG.CLAVE_PROYECTOS_RECIENTES, JSON.stringify(restantes));
            }
        } catch (e) {}
    }

    function construirUrlPdfProyecto(rutaRel) {
        if (!rutaRel) return '';
        const limpia = String(rutaRel).split('/').filter(Boolean).map(encodeURIComponent).join('/');
        if (location.protocol === 'http:' || location.protocol === 'https:') {
            return './' + limpia;
        }
        return 'https://raw.githubusercontent.com/' + CONFIG.GH_USUARIO + '/' + CONFIG.GH_REPO + '/' + CONFIG.GH_RAMA + '/' + limpia;
    }

    function actualizarBadgeProyectosBanner() {
        const badge = $('proyectosBannerCount');
        if (!badge) return;
        const n = Array.isArray(proyectosIndice) ? proyectosIndice.length : 0;
        if (n > 0) {
            badge.textContent = n === 1 ? '1 cargado' : (n + ' cargados');
            badge.hidden = false;
        } else {
            badge.hidden = true;
        }
    }

    function aplicarIndiceProyectosRespuesta(data) {
        proyectosIndice = (data && Array.isArray(data.proyectos)) ? data.proyectos : [];
        proyectosEliminados = (data && Array.isArray(data.eliminados)) ? data.eliminados : [];
        if (!proyectosEliminados.length) proyectosPapeleraAbierta = false;
        proyectosIndiceTs = Date.now();
        actualizarBadgeProyectosBanner();
    }

    function registrarUltimoBorrado(ids, texto, lote) {
        if (ultimoBorradoProyecto && ultimoBorradoProyecto.timer) clearTimeout(ultimoBorradoProyecto.timer);
        if (!ids || !ids.length) { ultimoBorradoProyecto = null; return; }
        ultimoBorradoProyecto = {
            ids: ids.slice(),
            lote: lote || '',
            texto: texto || (ids.length === 1 ? 'Se eliminó 1 proyecto.' : ('Se eliminaron ' + ids.length + ' proyectos.')),
            timer: setTimeout(function () {
                ultimoBorradoProyecto = null;
                if ($('proyectosModal') && $('proyectosModal').style.display === 'flex' && proyectosTabActual === 'buscar') {
                    renderListaProyectos();
                }
            }, 30000)
        };
    }

    async function cargarIndiceProyectos(forzar) {
        if (!forzar && proyectosIndiceTs && (Date.now() - proyectosIndiceTs) < 30000) {
            return proyectosIndice;
        }
        const url = urlBackend();
        if (url) {
            try {
                const sep = url.indexOf('?') >= 0 ? '&' : '?';
                const res = await fetchConTiempo(url + sep + 'proyectos=1&t=' + Date.now(), { cache: 'no-store' }, 10000);
                if (res.ok) {
                    const data = await res.json();
                    if (data && data.ok !== false && Array.isArray(data.proyectos)) {
                        const verApp = data.app_version !== undefined ? parseFloat(data.app_version) : 0;
                        backendSoportaProyectos = !(verApp && verApp < 2.5);
                        if (data.app_version === undefined) backendSoportaProyectos = false;
                        aplicarIndiceProyectosRespuesta(data);
                        return proyectosIndice;
                    }
                    if (data && data.version && parseFloat(data.version) < 2.5) {
                        backendSoportaProyectos = false;
                    }
                }
            } catch (e) { /* sigue con respaldo del repo */ }
        }
        try {
            const buf = await descargarArchivoRepo(CONFIG.PROYECTOS_INDICE, 10000);
            const data = JSON.parse(new TextDecoder('utf-8').decode(buf));
            aplicarIndiceProyectosRespuesta(data);
            return proyectosIndice;
        } catch (e) {
            if (!proyectosIndiceTs) { proyectosIndice = []; proyectosEliminados = []; }
            actualizarBadgeProyectosBanner();
            throw e;
        }
    }

    function precargarResumenProyectos() {
        cargarIndiceProyectos(false).catch(function () {});
    }

    async function refrescarDatosProyectos(forzar) {
        const resultados = await Promise.allSettled([
            cargarIndiceProyectos(forzar),
            obtenerPedidos(forzar)
        ]);
        if (resultados[1].status === 'fulfilled') {
            proyectosPedidosOk = true;
            proyectosPedidosErr = '';
            limpiarRecientesConfirmados(pedidosAgrupados);
        } else {
            proyectosPedidosOk = false;
            proyectosPedidosErr = (resultados[1].reason && resultados[1].reason.message) || 'No se pudo leer el Excel de pedidos.';
        }
        if ($('proyectosUpdatedAt')) {
            $('proyectosUpdatedAt').textContent = 'Actualizado ' + new Date().toLocaleTimeString('es-AR');
        }
        return {
            indiceOk: resultados[0].status === 'fulfilled',
            indiceErr: resultados[0].status === 'rejected' ? resultados[0].reason : null,
            pedidosOk: proyectosPedidosOk
        };
    }

    function actualizarTabsProyectosUI() {
        const tabDet = $('proyTabDetalle');
        if (tabDet) {
            tabDet.style.display = proyectoActivoId ? 'inline-flex' : 'none';
            const activo = proyectosIndice.find(function (x) { return x.id === proyectoActivoId; });
            if ($('proyTabDetalleTexto')) {
                $('proyTabDetalleTexto').textContent = activo
                    ? (activo.codigo || activo.requerimiento || 'Sin código')
                    : 'Detalle';
            }
        }
        const puedeCargar = !!(sesion && puedeCargarProyectos(sesion.legajo));
        ['buscar', 'cargar', 'detalle'].forEach(function (t) {
            const btn = document.querySelector('[data-proy-tab="' + t + '"]');
            if (!btn) return;
            if (t === 'cargar') btn.style.display = puedeCargar ? 'inline-flex' : 'none';
            const on = proyectosTabActual === t;
            btn.classList.toggle('activo', on);
            btn.setAttribute('aria-selected', on ? 'true' : 'false');
        });
    }

    async function abrirProyectos(tab, forzar) {
        if (!sesion) { abrirLogin('Identifícate con tu legajo para ver los proyectos.'); return; }
        const puedeCargar = puedeCargarProyectos(sesion.legajo);
        proyectosTabActual = tab || 'buscar';
        if (proyectosTabActual === 'cargar' && !puedeCargar) {
            showToast('Solo Enzo Eckert y Leandro Vera pueden cargar listados de proyectos.', true);
            proyectosTabActual = 'buscar';
        }
        if (proyectosTabActual === 'detalle' && !proyectoActivoId) proyectosTabActual = 'buscar';
        $('proyectosModal').style.display = 'flex';
        actualizarTabsProyectosUI();
        if (proyectosTabActual === 'cargar') {
            renderVistaCargar();
            cargarIndiceProyectos(false).catch(function () {});
            return;
        }
        $('proyectosBody').innerHTML = '<p class="tabla-vacia"><i class="fas fa-circle-notch fa-spin"></i> Leyendo proyectos y saldos...</p>';
        const res = await refrescarDatosProyectos(!!forzar);
        actualizarTabsProyectosUI();
        if (!res.indiceOk && !proyectosIndice.length) {
            $('proyectosBody').innerHTML =
                '<div class="proy-aviso warn"><i class="fas fa-triangle-exclamation"></i><div>' +
                '<strong>No se pudo leer el índice de proyectos.</strong> ' + escaparHTML(res.indiceErr ? res.indiceErr.message : '') +
                (puedeCargar ? '<div style="margin-top:0.5rem;"><button type="button" class="btn btn-primary btn-sm" id="proyIrCargarErr"><i class="fas fa-file-arrow-up"></i> Cargar primer PDF</button></div>' : '') +
                '</div></div>';
            if ($('proyIrCargarErr')) $('proyIrCargarErr').addEventListener('click', function () { abrirProyectos('cargar'); });
            return;
        }
        renderVistaProyectosActual();
    }

    function renderVistaProyectosActual() {
        const puedeCargar = !!(sesion && puedeCargarProyectos(sesion.legajo));
        if (proyectosTabActual === 'cargar' && !puedeCargar) proyectosTabActual = 'buscar';
        actualizarTabsProyectosUI();
        if (proyectosTabActual === 'cargar') renderVistaCargar();
        else if (proyectosTabActual === 'detalle' && proyectoActivoId) renderDetalleProyecto(proyectoActivoId);
        else renderListaProyectos();
    }

    function chipEstadoProyecto(est) {
        const e = String(est || 'PENDIENTE').toUpperCase();
        if (e === 'COMPLETO') return '<span class="estado entregado">COMPLETO</span>';
        if (e === 'SOLICITADO') return '<span class="estado parcial">SOLICITADO</span>';
        if (e === 'PARCIAL') return '<span class="estado parcial">PARCIAL</span>';
        return '<span class="estado pendiente">PENDIENTE</span>';
    }

    function renderListaProyectos() {
        const recientes = leerRecientesProyectos();
        const conEstado = proyectosIndice.map(function (p) {
            return { proyecto: p, estado: N.calcularEstadoProyecto(p, pedidosAgrupados, recientes) };
        });
        const filtrados = N.buscarProyectos(conEstado, proyectosBusqueda, proyectosFiltro);

        const filtrosDef = [
            { id: 'TODOS', label: 'Todos (' + conEstado.length + ')' },
            { id: 'PENDIENTES', label: 'Con pendiente' },
            { id: 'EN_CURSO', label: 'En curso' },
            { id: 'COMPLETOS', label: 'Completos' },
            { id: 'SIN_CODIGO', label: 'Sin código' }
        ];

        const esGestor = !!(sesion && puedeDespachar(sesion.legajo));
        const puedeCargar = !!(sesion && puedeCargarProyectos(sesion.legajo));
        function resumirPedidosEnCursoHtml(listaPed) {
            if (!Array.isArray(listaPed) || !listaPed.length) return '';
            const visibles = listaPed.slice(0, 3).map(function (mp) {
                const nroCorto = mp.nro ? ('#' + String(mp.nro).slice(-4)) : '#';
                const apellido = String(mp.empleado || mp.legajo || '').split(',')[0].trim();
                return '<span style="display:inline-flex; align-items:center; gap:0.2rem; background:#fffbeb; border:1px solid #fde68a; color:#92400e; border-radius:4px; padding:0.05rem 0.35rem; font-weight:600;">' +
                    escaparHTML(nroCorto + (apellido ? ' ' + apellido : '')) + ' (' + escaparHTML(N.formatearCantidad(mp.pendiente)) + ' un.)' +
                    (mp.sincronizando ? ' · sync' : '') + '</span>';
            }).join(' ');
            const extra = listaPed.length > 3 ? ' <span style="color:#92400e; font-weight:600;">+' + (listaPed.length - 3) + ' más</span>' : '';
            return '<div style="margin-top:0.38rem; font-size:0.74rem; color:#92400e; display:flex; flex-wrap:wrap; align-items:center; gap:0.3rem;">' +
                '<span><i class="fas fa-clock"></i> Pedido sin entregar por ERP:</span> ' + visibles + extra + '</div>';
        }
        const cards = filtrados.map(function (entry) {
            const p = entry.proyecto;
            const r = entry.estado.resumen;
            const urlPdf = construirUrlPdfProyecto(p.archivo_pdf);
            const tituloCod = p.tiene_codigo
                ? '<span class="chip obra">' + escaparHTML(p.codigo) + '</span>'
                : '<span class="chip sin-codigo" title="No es obra — imputación a cargo del almacén al entregar">NO ES OBRA (NULL)</span>';
            return '<div class="proy-card" data-abrir-proy="' + escaparHTML(p.id) + '" tabindex="0" role="button">' +
                '<div class="proy-card-top">' +
                    '<div class="proy-card-titulo">' +
                        tituloCod +
                        (p.requerimiento ? '<span class="chip">Req. ' + escaparHTML(p.requerimiento) + '</span>' : '') +
                        chipEstadoProyecto(r.estado_proyecto) +
                        (esProyectoDeEncargado(p) ? '<span class="chip" style="background:#dbeafe; color:#1e40af;" title="Listado cargado por el encargado de almacén (siempre prevalece)"><i class="fas fa-shield-halved"></i> Almacén</span>' : '') +
                        (r.sincronizando_count > 0 ? '<span class="proy-mov-badge sync"><i class="fas fa-rotate fa-spin"></i> ' + r.sincronizando_count + ' sincronizando</span>' : '') +
                    '</div>' +
                    '<div style="display:flex; gap:0.4rem; align-items:center;">' +
                        (urlPdf ? '<a class="btn btn-secondary btn-sm" href="' + escaparHTML(urlPdf) + '" target="_blank" rel="noopener" data-stop-card="1" title="Abrir archivo original"><i class="fas fa-file-pdf"></i> PDF</a>' : '') +
                        (esGestor ? '<button type="button" class="btn btn-secondary btn-sm proy-btn-borrar" data-borrar-proy="' + escaparHTML(p.id) + '" data-stop-card="1" title="Borrar proyecto del listado"><i class="fas fa-trash-can"></i> Borrar</button>' : '') +
                        '<span class="btn btn-primary btn-sm">Abrir <i class="fas fa-chevron-right"></i></span>' +
                    '</div>' +
                '</div>' +
                '<div class="proy-card-ref">' + escaparHTML(p.referencia || '(Sin referencia)') + '</div>' +
                '<div class="proy-barra" title="Entregado ' + r.pct_entregado + '% · En curso ' + r.pct_en_curso + '%">' +
                    '<div class="proy-barra-ent" style="width:' + r.pct_entregado + '%"></div>' +
                    '<div class="proy-barra-cur" style="width:' + r.pct_en_curso + '%"></div>' +
                '</div>' +
                '<div class="proy-card-stats">' +
                    '<span><strong>' + r.items_disponibles + '</strong> de ' + r.total_items + ' ítems con saldo · ' +
                        'Disponible: <strong style="color:var(--primary-color);">' + escaparHTML(N.formatearCantidad(r.disponible)) + '</strong>' +
                        (r.en_curso_app > 0 ? ' · En curso: <strong style="color:#b45309;">' + escaparHTML(N.formatearCantidad(r.en_curso_app)) + '</strong>' : '') +
                        (r.entregada_total > 0 ? ' · Entregado: <strong style="color:var(--success-color);">' + escaparHTML(N.formatearCantidad(r.entregada_total)) + '</strong>' : '') +
                    '</span>' +
                    '<span class="proy-card-meta">' +
                        (p.fecha_requisicion ? '<span><i class="far fa-calendar"></i> ' + escaparHTML(p.fecha_requisicion) + '</span>' : '') +
                        (p.erp_actualizado_en ? '<span><i class="fas fa-arrows-rotate"></i> ERP ' + escaparHTML(p.erp_actualizado_en.slice(0, 10)) + '</span>' : '') +
                        (p.subido_por ? '<span><i class="far fa-user"></i> ' + escaparHTML(p.subido_por.split(',')[0]) + '</span>' : '') +
                    '</span>' +
                '</div>' +
                resumirPedidosEnCursoHtml(entry.estado.pedidos_en_curso) +
            '</div>';
        }).join('');

        const bannerUndo = ultimoBorradoProyecto
            ? '<div class="proy-undo-bar" id="proyUndoBar" role="status">' +
                '<span><i class="fas fa-rotate-left"></i> ' + escaparHTML(ultimoBorradoProyecto.texto) + '</span>' +
                '<div class="proy-undo-acciones">' +
                    '<button type="button" class="btn btn-primary btn-sm" id="proyDeshacerBorradoBtn"><i class="fas fa-rotate-left"></i> Deshacer</button>' +
                    '<button type="button" class="btn btn-secondary btn-sm" id="proyCerrarUndoBtn" aria-label="Cerrar aviso">×</button>' +
                '</div>' +
              '</div>'
            : '';

        const legActual = sesion ? N.normalizarLegajo(sesion.legajo) : '';
        const panelPapelera = (proyectosPapeleraAbierta && proyectosEliminados.length)
            ? '<div class="proy-papelera" id="proyPapeleraPanel">' +
                '<div style="display:flex; justify-content:space-between; align-items:center; gap:0.5rem;">' +
                    '<strong style="color:#991b1b; font-size:0.86rem;"><i class="fas fa-trash-arrow-up"></i> Proyectos eliminados (' + proyectosEliminados.length + ') — podés restaurarlos si fue por error</strong>' +
                    '<button type="button" class="btn btn-secondary btn-sm" id="proyCerrarPapeleraBtn">Ocultar</button>' +
                '</div>' +
                proyectosEliminados.slice().reverse().map(function (ep) {
                    const puedeRest = esGestor || (legActual && N.normalizarLegajo(ep.eliminado_legajo) === legActual);
                    const motivoTxt = ep.motivo_eliminacion === 'ausente_en_pdf_erp' ? 'Quitado por PDF ERP' : 'Borrado manual';
                    return '<div class="proy-papelera-item">' +
                        '<div>' +
                            '<strong>' + escaparHTML(ep.codigo || 'NO ES OBRA') + '</strong>' +
                            (ep.requerimiento ? ' · <span class="chip">Req. ' + escaparHTML(ep.requerimiento) + '</span>' : '') +
                            ' — ' + escaparHTML(ep.referencia || '(Sin referencia)') +
                            '<div style="font-size:0.74rem; color:var(--text-muted);">' +
                                escaparHTML(motivoTxt) +
                                (ep.eliminado_en ? ' · ' + escaparHTML(String(ep.eliminado_en).slice(0, 16)) : '') +
                                (ep.eliminado_por ? ' · ' + escaparHTML(String(ep.eliminado_por).split(',')[0]) : '') +
                            '</div>' +
                        '</div>' +
                        '<div style="display:flex; gap:0.35rem;">' +
                            (puedeRest ? '<button type="button" class="btn btn-primary btn-sm" data-restaurar-proy="' + escaparHTML(ep.id) + '"><i class="fas fa-rotate-left"></i> Restaurar</button>' : '') +
                            (esGestor ? '<button type="button" class="btn btn-secondary btn-sm proy-btn-borrar" data-purgar-proy="' + escaparHTML(ep.id) + '" title="Eliminar definitivamente (borra también el PDF si nadie más lo usa)"><i class="fas fa-xmark"></i> Definitivo</button>' : '') +
                        '</div>' +
                    '</div>';
                }).join('') +
              '</div>'
            : '';

        const avisoPedidos = !proyectosPedidosOk
            ? '<div class="proy-aviso warn" style="margin-bottom:0.65rem;"><i class="fas fa-triangle-exclamation"></i><div>' +
              '<strong>No se pudo leer el Excel de pedidos (<code>' + escaparHTML(CONFIG.REGISTRO_ARCHIVO) + '</code>).</strong> ' +
              'Los pedidos en curso cargados por usuarios aún no entregados por ERP podrían no mostrarse en esta vista. ' +
              (proyectosPedidosErr ? '<small>(' + escaparHTML(proyectosPedidosErr) + ')</small> ' : '') +
              'Presioná <strong>Actualizar</strong> para reintentar.' +
              '</div></div>'
            : '';

        $('proyectosBody').innerHTML =
            avisoPedidos +
            bannerUndo +
            '<div class="modal-search" style="padding:0 0 0.75rem 0; background:transparent; border:none;">' +
                '<div class="campo-buscar" style="flex:1 1 280px;">' +
                    '<input type="text" id="proyBuscarInput" value="' + escaparHTML(proyectosBusqueda) + '" placeholder="Buscar por código (ej. 26P03M12), referencia (ej. Valdez), requerimiento o material..." autocomplete="off" spellcheck="false">' +
                    '<button type="button" class="limpiar-buscar" id="proyBuscarLimpiar" aria-label="Borrar búsqueda"' + (proyectosBusqueda ? '' : ' hidden') + '><i class="fas fa-times"></i></button>' +
                '</div>' +
                (puedeCargar ? '<button type="button" class="btn btn-primary btn-sm" id="proyNuevoBtn"><i class="fas fa-plus"></i> Cargar PDF / Excel</button>' : '') +
            '</div>' +
            '<div class="proy-filtros">' +
                filtrosDef.map(function (f) {
                    return '<button type="button" class="proy-pill' + (proyectosFiltro === f.id ? ' activo' : '') + '" data-proy-filtro="' + f.id + '">' + escaparHTML(f.label) + '</button>';
                }).join('') +
                (proyectosEliminados.length
                    ? '<button type="button" class="proy-pill proy-pill-papelera' + (proyectosPapeleraAbierta ? ' activo' : '') + '" id="proyPapeleraBtn"><i class="fas fa-trash-arrow-up"></i> Papelera (' + proyectosEliminados.length + ')</button>'
                    : '') +
            '</div>' +
            panelPapelera +
            (filtrados.length
                ? '<div class="proy-lista">' + cards + '</div>'
                : '<p class="tabla-vacia">' + (conEstado.length
                    ? 'Ningún proyecto coincide con tu búsqueda.<br><small>Probá con otra palabra o limpiá el filtro.</small>'
                    : (puedeCargar
                        ? 'Todavía no hay proyectos cargados.<br><small>Hacé clic en <strong>«Cargar PDF / Excel»</strong> para subir el primero.</small>'
                        : 'Todavía no hay proyectos cargados.<br><small>Consultá con el encargado de almacén (Enzo Eckert) o Leandro Vera.</small>')) +
                  '</p>');

        if ($('proyDeshacerBorradoBtn') && ultimoBorradoProyecto) {
            $('proyDeshacerBorradoBtn').addEventListener('click', function () {
                const u = ultimoBorradoProyecto;
                if (u) restaurarProyectos(u.ids, u.lote);
            });
        }
        if ($('proyCerrarUndoBtn')) {
            $('proyCerrarUndoBtn').addEventListener('click', function () {
                if (ultimoBorradoProyecto && ultimoBorradoProyecto.timer) clearTimeout(ultimoBorradoProyecto.timer);
                ultimoBorradoProyecto = null;
                renderListaProyectos();
            });
        }
        if ($('proyPapeleraBtn')) {
            $('proyPapeleraBtn').addEventListener('click', function () {
                proyectosPapeleraAbierta = !proyectosPapeleraAbierta;
                renderListaProyectos();
            });
        }
        if ($('proyCerrarPapeleraBtn')) {
            $('proyCerrarPapeleraBtn').addEventListener('click', function () {
                proyectosPapeleraAbierta = false;
                renderListaProyectos();
            });
        }
        $('proyectosBody').querySelectorAll('[data-restaurar-proy]').forEach(function (b) {
            b.addEventListener('click', function () { restaurarProyectos([b.dataset.restaurarProy], ''); });
        });
        $('proyectosBody').querySelectorAll('[data-purgar-proy]').forEach(function (b) {
            b.addEventListener('click', function () {
                const ep = proyectosEliminados.find(function (x) { return x && x.id === b.dataset.purgarProy; });
                if (ep) eliminarProyecto(ep, true);
            });
        });
        $('proyectosBody').querySelectorAll('[data-borrar-proy]').forEach(function (b) {
            b.addEventListener('click', function (ev) {
                ev.stopPropagation();
                const obj = proyectosIndice.find(function (x) { return x && x.id === b.dataset.borrarProy; });
                if (obj) eliminarProyecto(obj, false);
            });
        });

        const inp = $('proyBuscarInput');
        if (inp) {
            inp.addEventListener('input', function () {
                proyectosBusqueda = inp.value;
                renderListaProyectos();
                const nuevo = $('proyBuscarInput');
                if (nuevo) { nuevo.focus(); nuevo.setSelectionRange(nuevo.value.length, nuevo.value.length); }
            });
        }
        if ($('proyBuscarLimpiar')) {
            $('proyBuscarLimpiar').addEventListener('click', function () {
                proyectosBusqueda = '';
                renderListaProyectos();
                if ($('proyBuscarInput')) $('proyBuscarInput').focus();
            });
        }
        if ($('proyNuevoBtn')) {
            $('proyNuevoBtn').addEventListener('click', function () {
                proyectosTabActual = 'cargar';
                renderVistaProyectosActual();
            });
        }
        $('proyectosBody').querySelectorAll('[data-proy-filtro]').forEach(function (b) {
            b.addEventListener('click', function () {
                proyectosFiltro = b.dataset.proyFiltro;
                renderListaProyectos();
            });
        });
        $('proyectosBody').querySelectorAll('[data-stop-card]').forEach(function (a) {
            a.addEventListener('click', function (ev) { ev.stopPropagation(); });
        });
        $('proyectosBody').querySelectorAll('[data-abrir-proy]').forEach(function (card) {
            function abrir() {
                const pid = card.dataset.abrirProy;
                if (proyectoActivoId !== pid) {
                    proyectoActivoId = pid;
                    proyectoSeleccion = {};
                    proyectoDetalleFiltro = '';
                }
                proyectosTabActual = 'detalle';
                renderVistaProyectosActual();
            }
            card.addEventListener('click', abrir);
            card.addEventListener('keydown', function (ev) {
                if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); abrir(); }
            });
        });
    }

    function normalizarLineaLocal(v) {
        return N.normalizarLineaProyecto ? N.normalizarLineaProyecto(v) : null;
    }

    function siguienteLineaEntera(items) {
        let max = 0;
        (items || []).forEach(function (it) {
            const n = normalizarLineaLocal(it && it.linea);
            if (n && n > max) max = n;
        });
        return max + 1;
    }

    function recalcularIdProyectoEditado(pr, nombreArchivo) {
        const cod = N.normalizarCodigoProyecto(pr.codigo);
        pr.codigo = cod || '';
        pr.tiene_codigo = !!pr.codigo;
        pr.cuenta = pr.tiene_codigo ? N.PROYECTO_DEFECTO.cuenta : '';
        pr.centro_costo = pr.tiene_codigo ? N.PROYECTO_DEFECTO.centroCosto : '';
        pr.ubicacion = pr.tiene_codigo ? N.PROYECTO_DEFECTO.ubicacion : '';
        pr.uso_en_entrega = true;
        pr.imputacion_en_entrega = !pr.tiene_codigo;
        const req = String(pr.requerimiento || '').trim().toUpperCase().replace(/[^0-9A-Za-z_-]/g, '');
        if (pr.tiene_codigo) {
            pr.id = req ? (pr.codigo + '__' + req) : pr.codigo;
        } else if (req) {
            pr.id = 'SIN-COD__' + req;
        } else if (!pr.id || pr.id.indexOf('SIN-COD__') !== 0) {
            const base = (pr.referencia || nombreArchivo || 'PROYECTO').replace(/[^0-9A-Za-z]+/g, '_').toUpperCase().slice(0, 28) || 'PROYECTO';
            let h = 2166136261;
            const semilla = base + '|' + req + '|' + (pr.items || []).map(function (i) { return i.matricula; }).join(',');
            for (let i = 0; i < semilla.length; i++) { h ^= semilla.charCodeAt(i); h = Math.imul(h, 16777619); }
            pr.id = 'SIN-COD__' + base + '_' + (h >>> 0).toString(16).slice(0, 6).toUpperCase();
        }
    }

    function esProyectoDeEncargado(p) {
        if (!p || typeof p !== 'object') return false;
        return !!(p.cargado_por_encargado || esEncargado(p.subido_legajo));
    }

    function clasificarLoteLocalProyectos(lista, legajoOperador) {
        const yoEnc = esEncargado(legajoOperador);
        const yoSoloNuevos = esCargaSoloNuevos(legajoOperador);
        const nuevosLista = [];
        const actualizables = [];
        const sinCambios = [];
        const protegidosLista = [];
        const existentesOmitidos = [];
        const duplicadosLista = [];
        const idsEmparejados = {};
        const idxUsados = {};
        const dupsPorPi = {};

        const cantPorCodigo = {};
        const loteUnico = [];
        const vistosLote = {};
        (lista || []).forEach(function (pr, pi) {
            if (!pr) return;
            const cr = N.claveRequerimientoProyecto(pr);
            const idU = String(pr.id || '').trim().toUpperCase();
            const cl = cr || idU;
            if (cl && vistosLote[cl]) return;
            if (cl) vistosLote[cl] = true;
            loteUnico.push({ pr: pr, pi: pi });
            const cod = pr.tiene_codigo !== false ? N.normalizarCodigoProyecto(pr.codigo) : '';
            if (cod) cantPorCodigo[cod] = (cantPorCodigo[cod] || 0) + 1;
        });

        if (yoSoloNuevos) {
            loteUnico.forEach(function (item) {
                const pr = item.pr;
                const pi = item.pi;
                const cod = pr.tiene_codigo !== false ? N.normalizarCodigoProyecto(pr.codigo) : '';
                const cr = N.claveRequerimientoProyecto(pr);
                const idU = String(pr.id || '').trim().toUpperCase();
                const coinc = proyectosIndice.filter(function (x) {
                    if (!x) return false;
                    if (cod && N.codigoEfectivoProyecto(x) === cod) return true;
                    const cx = N.claveRequerimientoProyecto(x);
                    if (cr && cx && cx === cr) return true;
                    return !!(idU && N.proyectoContieneId(x, idU));
                });
                if (coinc.length) {
                    if (coinc.some(esProyectoDeEncargado)) protegidosLista.push({ pr: pr, pi: pi, prev: coinc[0] });
                    else existentesOmitidos.push({ pr: pr, pi: pi, prev: coinc[0] });
                } else {
                    nuevosLista.push({ pr: pr, pi: pi });
                }
            });
            return {
                yoEnc: false, yoSoloNuevos: true,
                nuevosLista: nuevosLista, actualizables: actualizables, sinCambios: sinCambios,
                protegidosLista: protegidosLista, existentesOmitidos: existentesOmitidos,
                duplicadosLista: duplicadosLista, idsEmparejados: idsEmparejados, dupsPorPi: dupsPorPi
            };
        }

        function elegirMejor(cands, pr) {
            const crN = N.claveRequerimientoProyecto(pr);
            const idN = String(pr.id || '').trim().toUpperCase();
            let mejor = -1;
            let mejorPunt = -1;
            cands.forEach(function (ix) {
                if (idxUsados[ix] || !proyectosIndice[ix]) return;
                const ep = proyectosIndice[ix];
                let punt = 0;
                if (!N.esEntradaFechaCorruptaProyecto(ep)) punt += 100;
                if (crN && N.claveRequerimientoProyecto(ep) === crN) punt += 40;
                if (idN && String(ep.id || '').trim().toUpperCase() === idN) punt += 20;
                else if (idN && N.proyectoContieneId(ep, idN)) punt += 10;
                if (esProyectoDeEncargado(ep)) punt += 5;
                if (punt > mejorPunt) { mejorPunt = punt; mejor = ix; }
            });
            return mejor;
        }

        const targetsPorCodigo = {};
        const targetsPorReq = {};
        loteUnico.forEach(function (item) {
            const pr = item.pr;
            const pi = item.pi;
            const cr = N.claveRequerimientoProyecto(pr);
            const idU = String(pr.id || '').trim().toUpperCase();
            const cod = pr.tiene_codigo !== false ? N.normalizarCodigoProyecto(pr.codigo) : '';
            const cReq = [];
            const cId = [];
            const cCod = [];
            proyectosIndice.forEach(function (x, ix) {
                if (!x || idxUsados[ix]) return;
                if (cr && N.claveRequerimientoProyecto(x) === cr) cReq.push(ix);
                if (idU && N.proyectoContieneId(x, idU)) cId.push(ix);
                if (cod && cantPorCodigo[cod] === 1 && N.codigoEfectivoProyecto(x) === cod) {
                    const exr = N.claveRequerimientoProyecto(x);
                    const esBare = !String(x.requerimiento || '').trim() || exr === cod;
                    if (!esProyectoDeEncargado(x) || N.esEntradaFechaCorruptaProyecto(x) || esBare || (cr && exr === cr)) {
                        cCod.push(ix);
                    }
                }
            });
            let idxPrev = cr ? elegirMejor(cReq, pr) : -1;
            if (idxPrev < 0) idxPrev = elegirMejor(cId, pr);
            if (idxPrev < 0) idxPrev = elegirMejor(cCod, pr);

            const target = { pi: pi, pr: pr, prev: idxPrev >= 0 ? proyectosIndice[idxPrev] : null, idx: idxPrev };
            if (cod) {
                if (!targetsPorCodigo[cod]) targetsPorCodigo[cod] = [];
                targetsPorCodigo[cod].push(target);
            }
            if (cr && !targetsPorReq[cr]) targetsPorReq[cr] = target;

            if (idxPrev < 0) {
                nuevosLista.push({ pr: pr, pi: pi });
            } else {
                idxUsados[idxPrev] = true;
                const prev = proyectosIndice[idxPrev];
                if (prev.id) idsEmparejados[String(prev.id).trim().toUpperCase()] = true;
                const esDeEnc = esProyectoDeEncargado(prev);
                const diff = N.resumirCambioErpProyecto(prev, pr);
                const nElim = (diff.eliminados || []).length;
                const tomaTit = yoEnc && !esDeEnc;
                const reparaCorrupto = yoEnc && N.esEntradaFechaCorruptaProyecto(prev);
                const debeAct = yoEnc ? (diff.cambio || nElim > 0 || !!diff.cambio_meta || tomaTit || reparaCorrupto) : diff.cambio;
                if (debeAct) actualizables.push({ pr: pr, pi: pi, prev: prev, diff: diff, tomaTit: tomaTit, reparaCorrupto: reparaCorrupto });
                else sinCambios.push({ pr: pr, pi: pi, prev: prev, diff: diff });
            }
        });

        // Pasada 2 (solo Eckert): detectar duplicados que se unificarán/absorberán
        if (yoEnc) {
            proyectosIndice.forEach(function (ep, ix) {
                if (idxUsados[ix] || !ep) return;
                const uReq = N.claveRequerimientoProyecto(ep);
                const uCod = N.codigoEfectivoProyecto(ep);
                const uCorrupta = N.esEntradaFechaCorruptaProyecto(ep);
                const uBare = !String(ep.requerimiento || '').trim() || (uCod && uReq === uCod);
                let target = null;
                if (uCod && targetsPorCodigo[uCod] && targetsPorCodigo[uCod].length) {
                    if (uCorrupta || uBare || (uReq && !!targetsPorReq[uReq]) || !esProyectoDeEncargado(ep)) {
                        target = (uReq && targetsPorReq[uReq]) ? targetsPorReq[uReq] : targetsPorCodigo[uCod][0];
                    }
                } else if (!uCod && uReq && uReq !== 'NULL' && targetsPorReq[uReq]) {
                    target = targetsPorReq[uReq];
                }
                if (!target) return;
                if (ep.id) idsEmparejados[String(ep.id).trim().toUpperCase()] = true;
                dupsPorPi[target.pi] = (dupsPorPi[target.pi] || 0) + 1;
                const destinoId = (target.prev && !N.esEntradaFechaCorruptaProyecto(target.prev)) ? target.prev.id : target.pr.id;
                duplicadosLista.push({ ep: ep, destinoId: destinoId, targetPi: target.pi });
                // Si el destino estaba en sinCambios, pasarlo a actualizables para enviarlo y ejecutar la unificación
                const scIdx = sinCambios.findIndex(function (s) { return s.pi === target.pi; });
                if (scIdx >= 0) {
                    const sc = sinCambios.splice(scIdx, 1)[0];
                    actualizables.push({ pr: sc.pr, pi: sc.pi, prev: sc.prev, diff: sc.diff, tomaTit: false, unifica: true });
                }
            });
        }

        return {
            yoEnc: yoEnc, yoSoloNuevos: false,
            nuevosLista: nuevosLista, actualizables: actualizables, sinCambios: sinCambios,
            protegidosLista: protegidosLista, existentesOmitidos: existentesOmitidos,
            duplicadosLista: duplicadosLista, idsEmparejados: idsEmparejados, dupsPorPi: dupsPorPi
        };
    }

    function renderVistaCargar(mensajeError, cargando) {
        if (!sesion || !puedeCargarProyectos(sesion.legajo)) {
            $('proyectosBody').innerHTML =
                '<div class="proy-aviso warn"><i class="fas fa-lock"></i><div>' +
                '<strong>Sin permiso para cargar listados.</strong> Solo <strong>Enzo Eckert</strong> (leg. 11123, encargado de almacén) y <strong>Leandro Vera</strong> (leg. 10246, solo obras nuevas) pueden subir archivos PDF o Excel de proyectos.' +
                '</div></div>';
            return;
        }
        const avisoBackend = backendSoportaProyectos === false
            ? '<div class="proy-aviso warn"><i class="fas fa-triangle-exclamation"></i><div>' +
              '<strong>Falta actualizar el Apps Script a la versión 2.5.</strong> Podés previsualizar el archivo acá, pero para sincronizar bajas, borrar con deshacer y actualizar lo entregado en ERP un administrador debe volver a implementar <code>apps-script/Code.gs</code>.' +
              '</div></div>'
            : '';

        let contenidoPreview = '';
        if (cargando) {
            contenidoPreview = '<p class="tabla-vacia"><i class="fas fa-circle-notch fa-spin"></i> Analizando el archivo…</p>';
        } else if (proyectoCargaEstado) {
            const st = proyectoCargaEstado;
            const clas = clasificarLoteLocalProyectos(st.proyectos, sesion.legajo);
            const yoSoyEncargado = clas.yoEnc;
            const yoSoloNuevos = clas.yoSoloNuevos;
            const sinCambios = clas.sinCambios;
            const protegidosLista = clas.protegidosLista;
            const existentesOmitidos = clas.existentesOmitidos;
            const actualizables = clas.actualizables;
            const nuevosLista = clas.nuevosLista;
            const duplicadosLista = clas.duplicadosLista;
            const idsEmparejados = clas.idsEmparejados;
            const totalItemsAct = actualizables.reduce(function (a, e) {
                return a + e.diff.modificados.length + e.diff.agregados.length + (yoSoyEncargado ? (e.diff.eliminados || []).length : 0);
            }, 0);
            const cajaModo = yoSoloNuevos
                ? '<div class="proy-aviso info"><i class="fas fa-shield-halved"></i><div>' +
                  '<strong>Modo carga de obras nuevas (Leandro Vera):</strong> solo se agregarán las obras cuyo <strong>código de obra</strong> aún no exista en el listado (o requerimiento si es NULL). No se sobrescribe ni se quita ninguna obra ya cargada.' +
                  '</div></div>'
                : '';
            const cajaDuplicados = duplicadosLista.length
                ? '<div class="proy-aviso warn"><i class="fas fa-object-group"></i><div>' +
                  '<strong>Se unificarán ' + duplicadosLista.length + ' registro(s) duplicado(s) en tu listado:</strong> ' +
                  duplicadosLista.slice(0, 8).map(function (d) {
                      return '<code>' + escaparHTML(d.ep.id) + '</code> → <code>' + escaparHTML(d.destinoId) + '</code>';
                  }).join(', ') +
                  (duplicadosLista.length > 8 ? ' (+' + (duplicadosLista.length - 8) + ' más)' : '') +
                  '. Cualquier pedido pendiente vinculado a esos códigos anteriores quedará unido automáticamente a tu obra.' +
                  '</div></div>'
                : '';
            const cajaProtegidos = protegidosLista.length
                ? '<div class="proy-aviso info"><i class="fas fa-shield-halved"></i><div>' +
                  '<strong>' + protegidosLista.length + ' obra(s) ya fueron cargadas por el encargado de almacén y no se sobrescribirán:</strong> ' +
                  protegidosLista.map(function (e) {
                      const p = e.pr;
                      return '<code>' + escaparHTML(p.codigo || p.requerimiento || p.id) + '</code>' +
                          (p.codigo && p.requerimiento ? ' (Req. ' + escaparHTML(p.requerimiento) + ')' : '');
                  }).join(', ') +
                  '. Siempre prevalece el listado cargado por Enzo Eckert.</div></div>'
                : '';
            const cajaExistOmit = existentesOmitidos.length
                ? '<div class="proy-aviso ok"><i class="fas fa-filter"></i><div>' +
                  '<strong>' + existentesOmitidos.length + ' obra(s) omitida(s) porque su código de obra ya existe en el listado:</strong> ' +
                  existentesOmitidos.map(function (e) {
                      const p = e.pr;
                      return '<code>' + escaparHTML(p.codigo || p.requerimiento || p.id) + '</code>' +
                          (p.codigo && p.requerimiento ? ' (Req. ' + escaparHTML(p.requerimiento) + ')' : '');
                  }).join(', ') +
                  '.</div></div>'
                : '';
            const cajaExistente = cajaModo + cajaDuplicados + cajaProtegidos + cajaExistOmit + (actualizables.length
                ? '<div class="proy-aviso warn"><i class="fas fa-arrows-rotate"></i><div>' +
                  '<strong>' + actualizables.length + ' obra(s) ya guardada(s) se sobrescribirán/unificarán con tu carga de encargado de almacén' + (totalItemsAct ? ' (' + totalItemsAct + ' cambio/s en ítems)' : '') + ':</strong> ' +
                  'tu listado siempre prevalece. Se sobrescriben cantidades/ítems con tu archivo, <strong>manteniendo lo pedido por otros usuarios mientras no haya sido entregado por ERP</strong>.' +
                  '</div></div>'
                : '') +
                (sinCambios.length
                ? '<div class="proy-aviso ok"><i class="fas fa-shield-halved"></i><div>' +
                  '<strong>' + sinCambios.length + ' requerimiento(s) sin cambios se omitirán automáticamente:</strong> ' +
                  sinCambios.map(function (e) {
                      const p = e.pr;
                      return '<code>' + escaparHTML(p.requerimiento || p.codigo || p.id) + '</code>' +
                          (p.codigo ? ' (' + escaparHTML(p.codigo) + ')' : ' (NULL)');
                  }).join(', ') +
                  '.</div></div>'
                : '');

            const bloquesActualizables = actualizables.map(function (entry) {
                const pr = entry.pr;
                const d = entry.diff;
                const filasMod = d.modificados.map(function (m) {
                    return '<tr>' +
                        '<td><code>' + escaparHTML(m.matricula) + '</code></td>' +
                        '<td>' + escaparHTML(m.descripcion) + ' ' +
                            (m.entregada_cambio
                                ? '<span class="chip" style="background:#dcfce7; color:#166534; font-size:0.65rem;">Prevalece ERP</span>'
                                : '<span class="chip" style="font-size:0.65rem;">Conserva solicitado</span>') +
                        '</td>' +
                        '<td class="num">' + escaparHTML(N.formatearCantidad(m.entregada_antes)) + ' → <strong>' + escaparHTML(N.formatearCantidad(m.entregada_despues)) + '</strong></td>' +
                        '<td class="num">' + escaparHTML(N.formatearCantidad(m.pendiente_antes)) + ' → <strong>' + escaparHTML(N.formatearCantidad(m.pendiente_despues)) + '</strong></td>' +
                    '</tr>';
                }).join('');
                const filasAdd = d.agregados.map(function (m) {
                    return '<tr>' +
                        '<td><code>' + escaparHTML(m.matricula) + '</code></td>' +
                        '<td>' + escaparHTML(m.descripcion) + ' <span class="chip" style="font-size:0.65rem;">Nuevo ítem</span></td>' +
                        '<td class="num">— → <strong>' + escaparHTML(N.formatearCantidad(m.entregada)) + '</strong></td>' +
                        '<td class="num">— → <strong>' + escaparHTML(N.formatearCantidad(m.pendiente)) + '</strong></td>' +
                    '</tr>';
                }).join('');
                const filasElim = yoSoyEncargado ? (d.eliminados || []).map(function (m) {
                    return '<tr style="background:#fef2f2;">' +
                        '<td><code>' + escaparHTML(m.matricula) + '</code></td>' +
                        '<td>' + escaparHTML(m.descripcion) + ' <span class="chip" style="background:#fee2e2; color:#991b1b; font-size:0.65rem;">Se quita</span></td>' +
                        '<td class="num">' + escaparHTML(N.formatearCantidad(m.entregada)) + ' → —</td>' +
                        '<td class="num">' + escaparHTML(N.formatearCantidad(m.pendiente)) + ' → —</td>' +
                    '</tr>';
                }).join('') : '';
                const nCamb = d.modificados.length + d.agregados.length + (yoSoyEncargado ? (d.eliminados || []).length : 0);
                const etiqAccion = entry.reparaCorrupto
                    ? '<span class="chip" style="background:#dbeafe; color:#1e40af;"><i class="fas fa-wrench"></i> UNIFICA / REPARA</span>'
                    : (entry.unifica
                        ? '<span class="chip" style="background:#dbeafe; color:#1e40af;"><i class="fas fa-object-group"></i> UNIFICA (ALMACÉN)</span>'
                        : (entry.tomaTit
                            ? '<span class="chip" style="background:#dbeafe; color:#1e40af;"><i class="fas fa-shield-halved"></i> SOBRESCRIBE (ALMACÉN)</span>'
                            : '<span class="chip" style="background:#fef3c7; color:#92400e;">ACTUALIZA ERP</span>'));
                const resumenDer = nCamb > 0 ? (nCamb + ' cambio(s)') : (entry.unifica ? 'Absorbe duplicado(s)' : (entry.reparaCorrupto ? 'Corrige código fecha' : (entry.tomaTit ? 'Pasa a prevalecer almacén' : 'Metadatos')));
                return '<details class="proy-preview-bloque"' + (actualizables.length <= 2 ? ' open' : '') + '>' +
                    '<summary style="cursor:pointer; display:flex; flex-wrap:wrap; gap:0.45rem; align-items:center; font-weight:700; padding:0.2rem 0;">' +
                        etiqAccion +
                        (pr.tiene_codigo
                            ? '<span class="chip obra">' + escaparHTML(pr.codigo) + '</span>'
                            : '<span class="chip sin-codigo">NO ES OBRA (NULL)</span>') +
                        (pr.requerimiento ? '<span class="chip">Req. ' + escaparHTML(pr.requerimiento) + '</span>' : '') +
                        '<span style="color:var(--text-main);">' + escaparHTML(pr.referencia || entry.prev.referencia || '(Sin referencia)') + '</span>' +
                        '<span style="margin-left:auto; font-size:0.78rem; color:#92400e; font-weight:600;">' + escaparHTML(resumenDer) + '</span>' +
                    '</summary>' +
                    (nCamb > 0
                        ? '<div class="table-responsive" style="margin-top:0.55rem; max-height:240px; overflow:auto;">' +
                              '<table class="proy-tabla"><thead><tr>' +
                                  '<th>Matrícula</th><th>Descripción</th>' +
                                  '<th class="num">Entreg. ERP (antes → nuevo)</th><th class="num">Pendiente ERP (antes → nuevo)</th>' +
                              '</tr></thead><tbody>' + filasMod + filasAdd + filasElim + '</tbody></table>' +
                          '</div>'
                        : '<p style="margin:0.45rem 0 0.1rem; font-size:0.82rem; color:var(--text-muted);">Mismas cantidades de materiales; se sobrescribe la titularidad/archivo con la carga del encargado de almacén conservando los pedidos vigentes.</p>') +
                '</details>';
            }).join('');

            const colapsar = nuevosLista.length > 2;
            const bloques = nuevosLista.map(function (entry) {
                const pr = entry.pr;
                const pi = entry.pi;
                const impInfo = pr.tiene_codigo
                    ? '<div class="proy-aviso ok" style="margin:0.4rem 0 0.7rem;"><i class="fas fa-wand-magic-sparkles"></i><span>Con código de proyecto: se completará solo <strong>Cuenta 1555111 · C. costo 0642 · Loc. 1551</strong> y el <strong>Uso</strong> lo ingresará el encargado del almacén al entregar.</span></div>'
                    : '<div class="proy-aviso info" style="margin:0.4rem 0 0.7rem;"><i class="fas fa-building-circle-check"></i><span><strong>No es obra (proyecto vacío / NULL):</strong> el solicitante NO ingresa imputación. La imputación completa la cargará el <strong>encargado del almacén al entregar</strong>.</span></div>';
                const filas = (pr.items || []).map(function (it, ii) {
                    const lnVal = normalizarLineaLocal(it.linea);
                    const lnOrigen = Array.isArray(it.lineas_origen) && it.lineas_origen.length > 1
                        ? '<div style="font-size:0.66rem; color:var(--text-muted); text-align:center;" title="Matrícula repetida agrupada">(' + it.lineas_origen.join(' + ') + ')</div>'
                        : '';
                    return '<tr>' +
                        '<td style="text-align:center;"><input type="text" inputmode="numeric" pattern="[0-9]*" class="proy-edit" style="width:52px; min-width:44px; text-align:center;" data-pi="' + pi + '" data-ii="' + ii + '" data-campo="linea" value="' + (lnVal !== null ? lnVal : '') + '" placeholder="' + (ii + 1) + '" title="Número de línea (solo entero positivo)">' + lnOrigen + '</td>' +
                        '<td><input type="text" class="proy-edit" style="width:110px;" data-pi="' + pi + '" data-ii="' + ii + '" data-campo="matricula" value="' + escaparHTML(it.matricula || '') + '">' +
                            (it.en_maestro === false ? '<div style="font-size:0.68rem; color:#92400e;"><i class="fas fa-circle-exclamation"></i> No en Maestro</div>' : '') +
                        '</td>' +
                        '<td><input type="text" class="proy-edit" style="min-width:190px;" data-pi="' + pi + '" data-ii="' + ii + '" data-campo="descripcion" value="' + escaparHTML(it.descripcion || '') + '"></td>' +
                        '<td><input type="text" class="proy-edit" style="width:68px;" data-pi="' + pi + '" data-ii="' + ii + '" data-campo="um" value="' + escaparHTML(it.um || 'Pieza') + '"></td>' +
                        '<td class="num"><input type="text" inputmode="decimal" class="proy-edit" style="width:68px; text-align:right;" data-pi="' + pi + '" data-ii="' + ii + '" data-campo="cantidad_total" value="' + escaparHTML(N.formatearCantidad(it.cantidad_total)) + '"></td>' +
                        '<td class="num"><input type="text" inputmode="decimal" class="proy-edit" style="width:68px; text-align:right;" data-pi="' + pi + '" data-ii="' + ii + '" data-campo="cantidad_entregada_pdf" value="' + escaparHTML(N.formatearCantidad(it.cantidad_entregada_pdf)) + '"></td>' +
                        '<td class="num"><input type="text" inputmode="decimal" class="proy-edit" style="width:68px; text-align:right; font-weight:700;" data-pi="' + pi + '" data-ii="' + ii + '" data-campo="cantidad_pendiente_pdf" value="' + escaparHTML(N.formatearCantidad(it.cantidad_pendiente_pdf)) + '"></td>' +
                        '<td><button type="button" class="btn-icon" title="Quitar fila" data-del-pi="' + pi + '" data-del-ii="' + ii + '"><i class="fas fa-trash-can"></i></button></td>' +
                    '</tr>';
                }).join('');
                const resumenCard =
                    '<summary style="cursor:pointer; display:flex; flex-wrap:wrap; gap:0.45rem; align-items:center; font-weight:700; padding:0.2rem 0;">' +
                        (pr.tiene_codigo
                            ? '<span class="chip obra">' + escaparHTML(pr.codigo) + '</span>'
                            : '<span class="chip sin-codigo">NO ES OBRA (NULL)</span>') +
                        (pr.requerimiento ? '<span class="chip">Req. ' + escaparHTML(pr.requerimiento) + '</span>' : '') +
                        '<span style="color:var(--text-main);">' + escaparHTML(pr.referencia || '(Sin referencia)') + '</span>' +
                        '<span style="margin-left:auto; font-size:0.78rem; color:var(--text-muted); font-weight:600;">' + (pr.items || []).length + ' ítem(s)</span>' +
                    '</summary>';
                return '<details class="proy-preview-bloque"' + (colapsar ? '' : ' open') + '>' +
                    resumenCard +
                    '<div style="margin-top:0.65rem;">' +
                    '<div class="proy-preview-grid">' +
                        '<div><label>Código proyecto (col. B)</label><input type="text" data-hdr-pi="' + pi + '" data-hdr="codigo" value="' + escaparHTML(pr.codigo || '') + '" placeholder="Vacío / NULL si no es obra" maxlength="16"></div>' +
                        '<div><label>Requerimiento (col. A)</label><input type="text" data-hdr-pi="' + pi + '" data-hdr="requerimiento" value="' + escaparHTML(pr.requerimiento || '') + '" placeholder="Ej. 26P03M12_1"></div>' +
                        '<div><label>Fecha requisición</label><input type="text" data-hdr-pi="' + pi + '" data-hdr="fecha_requisicion" value="' + escaparHTML(pr.fecha_requisicion || '') + '"></div>' +
                        '<div class="ancho-2"><label>Referencia (col. J)</label><input type="text" data-hdr-pi="' + pi + '" data-hdr="referencia" value="' + escaparHTML(pr.referencia || '') + '" placeholder="Nombre / cliente / localidad"></div>' +
                    '</div>' +
                    impInfo +
                    '<div class="table-responsive" style="max-height:320px; overflow:auto;">' +
                        '<table class="proy-tabla"><thead><tr>' +
                            '<th style="text-align:center;">Lín.</th><th>Matrícula</th><th>Descripción</th><th>UM</th>' +
                            '<th class="num">Total</th><th class="num">Entreg.</th><th class="num">Pendiente</th><th></th>' +
                        '</tr></thead><tbody>' + filas + '</tbody></table>' +
                    '</div>' +
                    '<div style="margin-top:0.5rem;">' +
                        '<button type="button" class="btn btn-secondary btn-sm" data-add-row-pi="' + pi + '"><i class="fas fa-plus"></i> Agregar fila</button>' +
                    '</div>' +
                    '</div>' +
                '</details>';
            }).join('');

            const clavesSet = {};
            st.proyectos.forEach(function (pr) {
                const cr = N.claveRequerimientoProyecto(pr);
                const idU = String((pr && pr.id) || '').trim().toUpperCase();
                if (cr) clavesSet[cr] = true;
                if (idU) clavesSet[idU] = true;
            });
            const ausentesTodos = proyectosIndice.filter(function (prev) {
                if (!prev) return false;
                const cr = N.claveRequerimientoProyecto(prev);
                const idU = String(prev.id || '').trim().toUpperCase();
                if (idU && idsEmparejados[idU]) return false;
                return !(cr && clavesSet[cr]) && !(idU && clavesSet[idU]);
            });
            const ausentesProtegidos = [];
            const ausentes = yoSoyEncargado ? ausentesTodos : [];
            const syncOn = yoSoyEncargado && !!st.sincronizarCompleto && ausentes.length > 0;
            const cajaAusentes = ausentes.length
                ? '<div class="proy-aviso ' + (syncOn ? 'danger' : 'info') + '" style="flex-direction:column; align-items:stretch; gap:0.45rem;">' +
                    '<label style="display:flex; align-items:flex-start; gap:0.5rem; margin:0; cursor:pointer; font-weight:600;">' +
                        '<input type="checkbox" id="proySyncCompletoCheck" style="margin-top:0.2rem; width:16px; height:16px;"' + (st.sincronizarCompleto ? ' checked' : '') + '>' +
                        '<span>Este archivo contiene <strong>todas las obras aprobadas</strong>: quitar del listado las <strong>' + ausentes.length + ' obra(s)</strong> que no figuran en este PDF (quedan en <em>Papelera</em> para poder deshacer).</span>' +
                    '</label>' +
                    (st.proyectos.length === 1 && proyectosIndice.length > 1 && !st.sincronizarCompleto
                        ? '<small style="opacity:0.9;">Detectamos 1 sola obra en el archivo; la opción arranca destildada para no borrar las otras ' + ausentes.length + ' por error. Tildala si este PDF es el listado completo.</small>'
                        : '') +
                    (ausentesProtegidos.length
                        ? '<small style="opacity:0.9;"><i class="fas fa-shield-halved"></i> Otras ' + ausentesProtegidos.length + ' obra(s) cargadas por el encargado de almacén quedan protegidas y no se quitarán.</small>'
                        : '') +
                  '</div>' +
                  (syncOn
                      ? '<details class="proy-preview-bloque" style="border-color:#fecaca; background:#fef2f2;"' + (ausentes.length <= 5 ? ' open' : '') + '>' +
                            '<summary style="cursor:pointer; display:flex; flex-wrap:wrap; gap:0.45rem; align-items:center; font-weight:700; color:#991b1b; padding:0.2rem 0;">' +
                                '<span class="chip" style="background:#fee2e2; color:#991b1b;">SE QUITAN DEL LISTADO</span>' +
                                '<span>' + ausentes.length + ' obra(s) que no figuran en el nuevo PDF aprobado</span>' +
                            '</summary>' +
                            '<ul style="margin:0.5rem 0 0.2rem 1.15rem; font-size:0.83rem; color:#7f1d1d;">' +
                                ausentes.map(function (a) {
                                    return '<li><strong>' + escaparHTML(a.codigo || 'NO ES OBRA') + '</strong>' +
                                        (a.requerimiento ? ' (Req. ' + escaparHTML(a.requerimiento) + ')' : '') +
                                        ' — ' + escaparHTML(a.referencia || '(Sin referencia)') + '</li>';
                                }).join('') +
                            '</ul>' +
                        '</details>'
                      : '')
                : '';

            const totalItemsNuevos = nuevosLista.reduce(function (a, e) { return a + (e.pr.items || []).length; }, 0);
            const hayCambios = nuevosLista.length > 0 || actualizables.length > 0 || duplicadosLista.length > 0 || syncOn;
            const partesBtn = [];
            if (nuevosLista.length) partesBtn.push('agregar ' + nuevosLista.length + ' nueva(s)');
            if (actualizables.length) partesBtn.push('actualizar ' + actualizables.length);
            if (duplicadosLista.length) partesBtn.push('unificar ' + duplicadosLista.length + ' duplicado(s)');
            if (syncOn) partesBtn.push('quitar ' + ausentes.length + ' ausente(s)');
            const textoBtn = partesBtn.length
                ? (partesBtn.length === 1 ? partesBtn[0] : (partesBtn.slice(0, -1).join(', ') + ' y ' + partesBtn[partesBtn.length - 1])).replace(/^./, function (c) { return c.toUpperCase(); })
                : (yoSoloNuevos ? 'Sin obras nuevas para agregar' : 'Sin cambios para guardar');
            contenidoPreview =
                '<div class="proy-aviso info"><i class="fas fa-file-circle-check"></i><span>Archivo: <strong>' + escaparHTML(st.nombreArchivo) + '</strong> · ' +
                st.proyectos.length + ' requerimiento(s) detectado(s) · <strong>' + nuevosLista.length + ' nuevo(s)</strong> (' + totalItemsNuevos + ' material(es))' +
                (actualizables.length ? ' · <strong>' + actualizables.length + (yoSoyEncargado ? ' a sobrescribir/actualizar' : ' a actualizar ERP') + '</strong>' + (totalItemsAct ? ' (' + totalItemsAct + ' cambio/s)' : '') : '') +
                (duplicadosLista.length ? ' · <strong style="color:#b45309;">' + duplicadosLista.length + ' duplicado(s) a unificar</strong>' : '') +
                (protegidosLista.length ? ' · <strong style="color:#1e40af;">' + protegidosLista.length + ' protegida(s) por almacén</strong>' : '') +
                (existentesOmitidos.length ? ' · ' + existentesOmitidos.length + ' omitida(s) por código existente' : '') +
                (syncOn ? ' · <strong style="color:#991b1b;">' + ausentes.length + ' a quitar</strong>' : '') +
                (sinCambios.length ? ' · ' + sinCambios.length + ' sin cambios' : '') +
                '.' + (colapsar ? ' Hacé clic en cada requerimiento para expandir y revisar.' : '') + '</span></div>' +
                cajaAusentes +
                cajaExistente +
                bloquesActualizables +
                bloques +
                (!hayCambios
                    ? '<div class="proy-aviso ok"><i class="fas fa-circle-check"></i><span>Todos los requerimientos de este archivo ya están cargados con las mismas cantidades entregadas en ERP. No hay cambios para guardar.</span></div>'
                    : '') +
                '<div class="proy-submit-bar">' +
                    '<button type="button" class="btn btn-secondary btn-sm" id="proyCancelarCargaBtn"><i class="fas fa-rotate-left"></i> Elegir otro archivo</button>' +
                    '<button type="button" class="btn btn-primary" id="proyGuardarCargaBtn"' + (!hayCambios ? ' disabled' : '') + '><i class="fas fa-cloud-arrow-up"></i> ' +
                        textoBtn +
                    '</button>' +
                '</div>';
        }

        $('proyectosBody').innerHTML =
            avisoBackend +
            (mensajeError ? '<div class="proy-aviso danger"><i class="fas fa-circle-exclamation"></i><span>' + escaparHTML(mensajeError) + '</span></div>' : '') +
            (!proyectoCargaEstado
                ? '<div class="proy-dropzone" id="proyDropzone" tabindex="0" role="button">' +
                      '<i class="fas fa-file-arrow-up"></i>' +
                      '<p><strong>Arrastrá el PDF o Excel del proyecto acá</strong> o hacé clic para elegirlo</p>' +
                      '<small>Acepta PDF generado desde Excel (<code>Materiales pendientes PROYECTOS</code>) y archivos <code>.xls</code> / <code>.xlsx</code> (máx. 24 MB).</small>' +
                      '<input type="file" id="proyFileInput" accept=".pdf,.xlsx,.xls" hidden>' +
                  '</div>' +
                  '<div class="proy-aviso info" style="margin-top:0.85rem;"><i class="fas fa-circle-info"></i><div>' +
                      (esCargaSoloNuevos(sesion.legajo)
                          ? '<strong>Tu usuario (Leandro Vera) solo agrega obras nuevas:</strong> se discrimina por <strong>código de obra</strong> (o requerimiento si es NULL). Las obras ya existentes —en especial las cargadas por el encargado de almacén— no se sobrescriben ni se quitan.'
                          : '<strong>Como encargado de almacén (Enzo Eckert), tu listado siempre prevalece:</strong> al subir un archivo se sobrescriben/actualizan las obras coincidentes, se unifican duplicados y se conservan los pedidos realizados por otros usuarios que todavía no hayan sido entregados por ERP.') +
                  '</div></div>'
                : '') +
            contenidoPreview;

        const dz = $('proyDropzone');
        const fi = $('proyFileInput');
        async function manejarArchivo(file) {
            if (!file) return;
            proyectoCargaEstado = null;
            renderVistaCargar('', true);
            try {
                const ext = await extraerProyectosDeArchivo(file);
                if (!ext.proyectos.length) {
                    renderVistaCargar('No se detectaron filas de materiales en "' + file.name + '". Si el PDF es una imagen escaneada (sin texto seleccionable), subí el archivo Excel (.xls/.xlsx) original.', false);
                    return;
                }
                proyectoCargaEstado = {
                    nombreArchivo: ext.nombreArchivo,
                    base64: ext.base64,
                    proyectos: ext.proyectos,
                    sincronizarCompleto: !!(sesion && esEncargado(sesion.legajo)) && (ext.proyectos.length > 1 || proyectosIndice.length <= 1)
                };
                renderVistaCargar('', false);
            } catch (err) {
                renderVistaCargar(err.message || 'Error al procesar el archivo.', false);
            }
        }
        if (dz && fi) {
            dz.addEventListener('click', function () { fi.click(); });
            dz.addEventListener('keydown', function (ev) { if (ev.key === 'Enter' || ev.key === ' ') { ev.preventDefault(); fi.click(); } });
            dz.addEventListener('dragover', function (ev) { ev.preventDefault(); dz.classList.add('sobre'); });
            dz.addEventListener('dragleave', function () { dz.classList.remove('sobre'); });
            dz.addEventListener('drop', function (ev) {
                ev.preventDefault();
                dz.classList.remove('sobre');
                if (ev.dataTransfer && ev.dataTransfer.files && ev.dataTransfer.files[0]) {
                    manejarArchivo(ev.dataTransfer.files[0]);
                }
            });
            fi.addEventListener('change', function () {
                if (fi.files && fi.files[0]) manejarArchivo(fi.files[0]);
            });
        }

        if (proyectoCargaEstado) {
            const st = proyectoCargaEstado;
            $('proyectosBody').querySelectorAll('[data-hdr-pi]').forEach(function (inp) {
                inp.addEventListener('change', function () {
                    const pr = st.proyectos[Number(inp.dataset.hdrPi)];
                    if (!pr) return;
                    pr[inp.dataset.hdr] = String(inp.value || '').trim();
                    if (inp.dataset.hdr === 'codigo' || inp.dataset.hdr === 'requerimiento') {
                        recalcularIdProyectoEditado(pr, st.nombreArchivo);
                        renderVistaCargar('', false);
                    }
                });
            });
            $('proyectosBody').querySelectorAll('[data-pi][data-ii]').forEach(function (inp) {
                if (inp.dataset.campo === 'linea') {
                    inp.addEventListener('input', function () {
                        const raw = String(inp.value || '');
                        const mCero = raw.match(/^\s*0*([1-9]\d*)[.,]0+\s*$/);
                        const limpio = mCero ? mCero[1] : raw.replace(/[^0-9]/g, '');
                        if (inp.value !== limpio) inp.value = limpio;
                    });
                }
                inp.addEventListener('change', function () {
                    const pr = st.proyectos[Number(inp.dataset.pi)];
                    const it = pr && pr.items[Number(inp.dataset.ii)];
                    if (!it) return;
                    const campo = inp.dataset.campo;
                    if (campo.indexOf('cantidad_') === 0) {
                        const v = Math.max(0, N.parsearNumeroLocal(inp.value) || 0);
                        it[campo] = N.redondearCantidad(v);
                        if (campo === 'cantidad_total' || campo === 'cantidad_entregada_pdf') {
                            it.cantidad_pendiente_pdf = Math.max(0, N.redondearCantidad((it.cantidad_total || 0) - (it.cantidad_entregada_pdf || 0)));
                            renderVistaCargar('', false);
                        }
                    } else if (campo === 'linea') {
                        const ln = normalizarLineaLocal(inp.value);
                        it.linea = ln;
                        inp.value = ln !== null ? String(ln) : '';
                        delete it.lineas_origen;
                    } else if (campo === 'matricula') {
                        it.matricula = N.normalizarMatricula(inp.value);
                        const enc = N.buscarPorMatricula(MATERIALES, it.matricula);
                        it.en_maestro = !!enc;
                        if (enc) {
                            if (!it.descripcion) it.descripcion = enc.descripcion;
                            it.um = enc.um || it.um;
                        }
                    } else {
                        it[campo] = String(inp.value || '').trim();
                    }
                });
            });
            $('proyectosBody').querySelectorAll('[data-del-pi]').forEach(function (btn) {
                btn.addEventListener('click', function () {
                    const pr = st.proyectos[Number(btn.dataset.delPi)];
                    if (!pr) return;
                    pr.items.splice(Number(btn.dataset.delIi), 1);
                    if (!pr.items.length) st.proyectos.splice(Number(btn.dataset.delPi), 1);
                    if (!st.proyectos.length) proyectoCargaEstado = null;
                    renderVistaCargar('', false);
                });
            });
            $('proyectosBody').querySelectorAll('[data-add-row-pi]').forEach(function (btn) {
                btn.addEventListener('click', function () {
                    const pr = st.proyectos[Number(btn.dataset.addRowPi)];
                    if (!pr) return;
                    pr.items.push({
                        linea: siguienteLineaEntera(pr.items),
                        matricula: '', descripcion: '', um: 'Pieza', en_maestro: false,
                        cantidad_total: 1, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 1
                    });
                    renderVistaCargar('', false);
                });
            });
            if ($('proySyncCompletoCheck')) {
                $('proySyncCompletoCheck').addEventListener('change', function () {
                    st.sincronizarCompleto = !!$('proySyncCompletoCheck').checked;
                    renderVistaCargar('', false);
                });
            }
            if ($('proyCancelarCargaBtn')) {
                $('proyCancelarCargaBtn').addEventListener('click', function () {
                    proyectoCargaEstado = null;
                    renderVistaCargar('', false);
                });
            }
            if ($('proyGuardarCargaBtn')) {
                $('proyGuardarCargaBtn').addEventListener('click', enviarCargaProyecto);
            }
        }
    }

    async function enviarCargaProyecto() {
        if (!sesion || !puedeCargarProyectos(sesion.legajo)) {
            showToast('Solo Enzo Eckert y Leandro Vera pueden cargar listados de proyectos.', true);
            return;
        }
        const st = proyectoCargaEstado;
        if (!st || !st.proyectos.length) return;
        const limpios = [];
        for (let i = 0; i < st.proyectos.length; i++) {
            const pr = JSON.parse(JSON.stringify(st.proyectos[i]));
            recalcularIdProyectoEditado(pr, st.nombreArchivo);
            pr.items = (pr.items || []).filter(function (it) { return it.matricula && (it.cantidad_total > 0 || it.cantidad_pendiente_pdf > 0); });
            const usadas = {};
            pr.items.forEach(function (it) {
                const ln = normalizarLineaLocal(it.linea);
                if (ln !== null) usadas[ln] = true;
            });
            pr.items.forEach(function (it, idx) {
                let ln = normalizarLineaLocal(it.linea);
                if (ln === null) {
                    ln = idx + 1;
                    while (usadas[ln]) ln++;
                    usadas[ln] = true;
                }
                it.linea = ln;
                if (Array.isArray(it.lineas_origen)) {
                    const orig = it.lineas_origen.map(normalizarLineaLocal).filter(function (x, k, a) {
                        return x !== null && a.indexOf(x) === k;
                    }).sort(function (a, b) { return a - b; });
                    if (orig.length > 1) it.lineas_origen = orig;
                    else delete it.lineas_origen;
                }
            });
            if (pr.items.length) limpios.push(pr);
        }
        if (!limpios.length) {
            showToast('Cada proyecto necesita al menos un material con matrícula y cantidad.', true);
            return;
        }
        const clavesPresentes = [];
        const clavesMap = {};
        limpios.forEach(function (pr) {
            const cr = N.claveRequerimientoProyecto(pr);
            const idU = String((pr && pr.id) || '').trim().toUpperCase();
            if (cr && !clavesMap[cr]) { clavesMap[cr] = true; clavesPresentes.push(cr); }
            if (idU && !clavesMap[idU]) { clavesMap[idU] = true; clavesPresentes.push(idU); }
        });
        const clas = clasificarLoteLocalProyectos(limpios, sesion.legajo);
        const yoSoyEncargado = clas.yoEnc;
        const yoSoloNuevos = clas.yoSoloNuevos;
        const sincronizarCompleto = yoSoyEncargado && !!st.sincronizarCompleto && clavesPresentes.length > 0;
        const enviarPis = {};
        clas.nuevosLista.forEach(function (e) { enviarPis[e.pi] = true; });
        clas.actualizables.forEach(function (e) { enviarPis[e.pi] = true; });
        const aEnviar = limpios.filter(function (_, idx) { return !!enviarPis[idx]; });
        const actualizablesLocal = clas.actualizables.length;
        const protegidosLocal = clas.protegidosLista.length;
        const existentesOmitLocal = clas.existentesOmitidos.length;
        const idsEmp = clas.idsEmparejados;
        const ausentesLocal = sincronizarCompleto
            ? proyectosIndice.filter(function (prev) {
                if (!prev) return false;
                const cr = N.claveRequerimientoProyecto(prev);
                const idU = String(prev.id || '').trim().toUpperCase();
                if (idU && idsEmp[idU]) return false;
                return !(cr && clavesMap[cr]) && !(idU && clavesMap[idU]);
              }).length
            : 0;
        if (!aEnviar.length && ausentesLocal === 0) {
            if (protegidosLocal > 0 || (yoSoloNuevos && existentesOmitLocal > 0)) {
                showToast('No hay obras nuevas para agregar: ' + (protegidosLocal + existentesOmitLocal) + ' código(s) ya existen en el listado y no se sobrescriben.');
            } else {
                showToast('Todos los requerimientos ya están cargados con las mismas cantidades entregadas en ERP. No hay cambios.');
            }
            return;
        }
        const omitidosLocal = limpios.length - aEnviar.length;
        const btn = $('proyGuardarCargaBtn');
        if (btn) {
            btn.disabled = true;
            btn.innerHTML = '<i class="fas fa-circle-notch fa-spin"></i> Guardando en GitHub…';
        }
        try {
            const payloadCarga = {
                accion: 'proyecto_cargar',
                legajo: sesion.legajo,
                usuario: sesion.nombre,
                nombre_archivo: st.nombreArchivo,
                archivo_base64: st.base64,
                proyectos: aEnviar
            };
            if (yoSoyEncargado && clavesPresentes.length) {
                payloadCarga.claves_presentes = clavesPresentes;
            }
            if (sincronizarCompleto) {
                payloadCarga.sincronizar_completo = true;
            }
            const resp = await enviarAlBackend(payloadCarga);
            if (resp.ok === false) {
                if (resp.motivo === 'no_autorizado') {
                    renderVistaCargar(resp.detalle || 'Solo Enzo Eckert (11123) y Leandro Vera (10246) pueden cargar listados de proyectos.', false);
                    return;
                }
                if (resp.motivo === 'proyecto_existente' || (resp.motivo === 'sin_proyectos' && sincronizarCompleto && ausentesLocal > 0)) {
                    backendSoportaProyectos = false;
                    await cargarIndiceProyectos(true).catch(function () {});
                    renderVistaCargar('El servidor está en una versión anterior. Actualizá Apps Script a Code.gs v2.5 para sincronizar obras nuevas, entregados ERP y bajas.', false);
                    return;
                }
                if (resp.motivo === 'payload_invalido') {
                    backendSoportaProyectos = false;
                    renderVistaCargar('El servidor de Apps Script todavía está en una versión anterior. Hay que volver a implementar apps-script/Code.gs (versión 2.5) para guardar PDFs.', false);
                    return;
                }
                throw new Error(resp.detalle || resp.motivo || 'No se pudo guardar el proyecto.');
            }
            const r = resp.data || resp;
            if ((actualizablesLocal > 0 && r.actualizados === undefined) || (ausentesLocal > 0 && !Array.isArray(r.eliminados))) {
                backendSoportaProyectos = false;
                renderVistaCargar('El Apps Script activo todavía es anterior a la versión 2.5 y no aplicó todos los cambios del PDF. Volvé a implementar apps-script/Code.gs v2.5.', false);
                return;
            }
            if (r.indice && Array.isArray(r.indice.proyectos)) {
                aplicarIndiceProyectosRespuesta(r.indice);
            } else {
                proyectosIndiceTs = 0;
                await cargarIndiceProyectos(true).catch(function () {});
            }
            const guardados = Array.isArray(r.guardados) ? r.guardados : [];
            const actualizados = Array.isArray(r.actualizados) ? r.actualizados : [];
            const eliminados = Array.isArray(r.eliminados) ? r.eliminados : [];
            const unificados = Array.isArray(r.unificados) ? r.unificados : [];
            const itemsAct = Number(r.items_actualizados || 0) + Number(r.items_agregados || 0) + Number(r.items_eliminados || 0);
            const protegidosTotal = protegidosLocal + (Array.isArray(r.protegidos_encargado) ? r.protegidos_encargado.length : 0);
            const omitidosTotal = Math.max(0, omitidosLocal + (Array.isArray(r.omitidos) ? r.omitidos.length : 0) - protegidosTotal);
            proyectoCargaEstado = null;
            if (eliminados.length) {
                const etiqElim = eliminados.map(function (x) { return x.codigo || x.requerimiento || x.id; }).slice(0, 3).join(', ');
                registrarUltimoBorrado(
                    eliminados.map(function (x) { return x.id; }),
                    'Se quitaron ' + eliminados.length + ' obra(s) ausentes del PDF (' + etiqElim + (eliminados.length > 3 ? ', …' : '') + ').',
                    r.lote_eliminacion || ''
                );
                if (proyectoActivoId && eliminados.some(function (x) { return x.id === proyectoActivoId; })) {
                    proyectoActivoId = '';
                }
            }
            if (r.sin_cambios || (!guardados.length && !actualizados.length && !eliminados.length && !unificados.length)) {
                showToast('Sin cambios: todos los requerimientos ya estaban al día (' + (omitidosTotal + protegidosTotal) + ' omitido/s).');
            } else {
                const partes = [];
                if (guardados.length) partes.push(guardados.length + ' nueva(s)');
                if (actualizados.length) partes.push(actualizados.length + ' sobrescrita(s)/act.' + (itemsAct ? ' (' + itemsAct + ' ítem/s)' : ''));
                if (unificados.length) partes.push(unificados.length + ' unificada(s)');
                if (eliminados.length) partes.push(eliminados.length + ' quitada(s)');
                if (protegidosTotal) partes.push(protegidosTotal + ' protegida(s) por almacén');
                if (omitidosTotal) partes.push(omitidosTotal + (yoSoloNuevos ? ' omitida(s) por código' : ' sin cambios'));
                showToast('✅ ' + partes.join(' · ') + '.');
            }
            if (guardados.length === 1 && !actualizados.length && !eliminados.length) {
                proyectoActivoId = guardados[0].id;
                proyectoSeleccion = {};
                proyectosTabActual = 'detalle';
            } else if (actualizados.length === 1 && !guardados.length && !eliminados.length) {
                proyectoActivoId = actualizados[0].id;
                proyectoSeleccion = {};
                proyectosTabActual = 'detalle';
            } else {
                proyectosTabActual = 'buscar';
            }
            renderVistaProyectosActual();
        } catch (err) {
            showToast('Error al guardar: ' + err.message, true);
            if (btn) {
                btn.disabled = false;
                btn.innerHTML = '<i class="fas fa-cloud-arrow-up"></i> Guardar proyecto en el repositorio';
            }
        }
    }

    function leerComboSimple(campo, plan) {
        const hid = $(campo + 'Valor') ? String($(campo + 'Valor').value || '').trim() : '';
        if (hid && buscarEnPlan(plan, hid)) return buscarEnPlan(plan, hid).codigo;
        const txt = $(campo) ? String($(campo).value || '').trim() : '';
        const d = buscarEnPlan(plan, txt);
        return d ? d.codigo : '';
    }

    function renderDetalleProyecto(pid) {
        const p = proyectosIndice.find(function (x) { return x.id === pid; });
        if (!p) {
            proyectoActivoId = '';
            proyectosTabActual = 'buscar';
            renderListaProyectos();
            return;
        }
        const recientes = leerRecientesProyectos();
        const est = N.calcularEstadoProyecto(p, pedidosAgrupados, recientes);
        const r = est.resumen;
        const urlPdf = construirUrlPdfProyecto(p.archivo_pdf);
        const puedeBorrar = sesion && puedeDespachar(sesion.legajo);
        const puedeCargar = !!(sesion && puedeCargarProyectos(sesion.legajo));

        if (proyectoObsPid !== pid) {
            proyectoObsPid = pid;
            proyectoObsBorrador = 'Proyecto ' + (p.codigo ? p.codigo : '(sin código)') +
                (p.referencia ? ' — ' + p.referencia : '');
            proyectoImpBorrador = { ubicacion: '1551' };
        }
        const ubDef = proyectoImpBorrador.ubicacion || '1551';
        const ubTxt = ubDef + (nombreDeUbicacion(ubDef) ? ' — ' + nombreDeUbicacion(ubDef) : '');

        const qItem = N.palabrasClave(proyectoDetalleFiltro || '');
        const terminos = qItem ? qItem.split(' ').filter(Boolean) : [];
        const itemsVisibles = est.items.filter(function (it) {
            if (proyectoOcultarAgotados && it.disponible <= 0) return false;
            if (!terminos.length) return true;
            const bolsa = N.palabrasClave([it.linea, it.matricula, it.descripcion, it.um].join(' '));
            return terminos.every(function (t) { return bolsa.indexOf(t) >= 0; });
        });

        const filasHtml = itemsVisibles.map(function (it) {
            const agotado = it.disponible <= 0;
            const sel = proyectoSeleccion[it.matricula] || { marcado: false, cantidad: '' };
            const marcado = !agotado && !!sel.marcado;
            const valCant = !agotado ? (sel.cantidad !== undefined ? sel.cantidad : '') : '';
            const movsHtml = (it.movimientos || []).map(function (m) {
                const ape = String(m.empleado || m.legajo || '').split(',')[0].trim();
                const corto = String(m.nro || '').slice(-4);
                let cls = m.sincronizando ? 'sync' : (m.estado === 'ENTREGADO' ? 'ent' : 'cur');
                let txt = '';
                if (m.sincronizando) {
                    txt = '#' + corto + ' · ' + ape + ' · ' + N.formatearCantidad(m.cantidad) + ' (enviando…)';
                } else if (m.anteriorCorte) {
                    cls = 'corte';
                    const cantRef = m.estado === 'ENTREGADO' ? m.entregada : m.cantidad;
                    txt = '#' + corto + ' · ' + ape + ' · ' + N.formatearCantidad(cantRef) + (m.cubiertoErp > 0 ? ' (ya en ERP)' : ' (previo ERP)');
                } else if (m.cubiertoErp > 0 && m.pendienteVigente > 0) {
                    cls = 'cur';
                    txt = '#' + corto + ' · ' + ape + ' · ' + N.formatearCantidad(m.pendienteVigente) + ' PEND (' + N.formatearCantidad(m.cubiertoErp) + ' en ERP)';
                } else {
                    const cantVis = m.estado === 'ENTREGADO' ? m.entregada : (m.pendienteVigente !== undefined ? m.pendienteVigente : m.cantidad);
                    txt = '#' + corto + ' · ' + ape + ' · ' + N.formatearCantidad(cantVis) + ' ' + m.estado.slice(0, 4);
                }
                return '<span class="proy-mov-badge ' + cls + '" title="' + escaparHTML(m.nro + ' · ' + m.empleado + ' · ' + m.fecha + (m.cubiertoErp > 0 ? ' · cubierto por ERP: ' + N.formatearCantidad(m.cubiertoErp) : '')) + '">' + escaparHTML(txt) + '</span>';
            }).join('');

            let celdaPedir = '';
            if (agotado) {
                const lbl = it.estado_item === 'solicitado' ? 'Solicitado'
                    : (it.estado_item === 'completo_erp' ? 'Entregado por ERP' : 'Completo');
                const cls = it.estado_item === 'solicitado' ? 'parcial' : 'completo';
                celdaPedir = '<span class="estado-linea ' + cls + '">' + lbl + '</span>';
            } else {
                celdaPedir = '<input type="text" inputmode="decimal" class="proy-cant" data-proy-cant="' + escaparHTML(it.matricula) + '" data-max="' + it.disponible + '" value="' + escaparHTML(valCant) + '" placeholder="0">';
            }

            return '<tr data-proy-mat="' + escaparHTML(it.matricula) + '" class="' + (agotado ? 'agotado' : (marcado ? 'seleccionado' : '')) + '">' +
                '<td style="text-align:center;"><input type="checkbox" data-proy-chk="' + escaparHTML(it.matricula) + '" data-max="' + it.disponible + '"' + (marcado ? ' checked' : '') + (agotado ? ' disabled' : '') + ' aria-label="Seleccionar ' + escaparHTML(it.matricula) + '"></td>' +
                '<td class="num" style="color:var(--text-muted);"' +
                    (Array.isArray(it.lineas_origen) && it.lineas_origen.length > 1 ? ' title="Agrupa líneas ' + it.lineas_origen.join(' + ') + '"' : '') +
                    '>' + escaparHTML(normalizarLineaLocal(it.linea) !== null ? normalizarLineaLocal(it.linea) : (it.linea || '')) + '</td>' +
                '<td>' +
                    '<span class="chip">' + escaparHTML(it.matricula) + '</span> ' +
                    (it.en_maestro === false ? '<span class="chip sin-codigo" title="No figura en el Maestro de matrículas">Fuera de Maestro</span> ' : '') +
                    '<strong>' + escaparHTML(it.descripcion) + '</strong>' +
                    '<div style="font-size:0.73rem; color:var(--text-muted);">UM: ' + escaparHTML(it.um || 'Pieza') +
                        (it.cantidad_entregada_pdf > 0 ? ' · <span style="color:var(--success-color); font-weight:600;">Entregado por ERP: ' + escaparHTML(N.formatearCantidad(it.cantidad_entregada_pdf)) + '</span>' : '') +
                    '</div>' +
                    (movsHtml ? '<div class="proy-mov-lista">' + movsHtml + '</div>' : '') +
                '</td>' +
                '<td class="num">' + escaparHTML(N.formatearCantidad(it.cantidad_total)) + '</td>' +
                '<td class="num" style="color:var(--success-color);">' + escaparHTML(N.formatearCantidad(it.entregada_total)) + '</td>' +
                '<td class="num" style="color:#b45309;">' + (it.en_curso_app > 0 ? escaparHTML(N.formatearCantidad(it.en_curso_app)) : '—') + '</td>' +
                '<td class="num" style="font-weight:700; color:' + (it.disponible > 0 ? 'var(--primary-color)' : 'var(--text-muted)') + ';">' + escaparHTML(N.formatearCantidad(it.disponible)) + '</td>' +
                '<td class="num">' + celdaPedir + '</td>' +
            '</tr>';
        }).join('');

        const impPanel = p.tiene_codigo
            ? '<div class="proy-imputacion">' +
                  '<div class="proy-imputacion-fila">' +
                      '<span><strong>Obra:</strong> ' + escaparHTML(p.codigo) + '</span>' +
                      '<span><strong>Cuenta:</strong> 1555111 — ' + escaparHTML(nombreDeCuenta('1555111') || 'Materiales') + '</span>' +
                      '<span><strong>C. costo:</strong> 0642 — ' + escaparHTML(nombreDeCentro('0642') || 'Distribución Distrito Zona Oeste') + '</span>' +
                      '<span class="chip uso-pendiente"><i class="fas fa-tag"></i> Uso: lo define el almacén al entregar</span>' +
                  '</div>' +
                  '<div class="proy-imputacion-fila" style="align-items:flex-end;">' +
                      '<div style="flex:1 1 260px; max-width:360px;">' +
                          '<label for="proyUbicacion" style="display:block; font-size:0.74rem; font-weight:600; color:var(--text-muted); margin-bottom:0.2rem;">Localización (por defecto 1551 · modificable)</label>' +
                          '<div class="combo" id="comboproyUbicacion">' +
                              '<input type="text" id="proyUbicacion" autocomplete="off" spellcheck="false" value="' + escaparHTML(ubTxt) + '" aria-controls="proyUbicacionLista" role="combobox" aria-expanded="false">' +
                              '<button type="button" class="combo-flecha" tabindex="-1" aria-label="Ver ubicaciones"><i class="fas fa-chevron-down"></i></button>' +
                              '<input type="hidden" id="proyUbicacionValor" value="' + escaparHTML(ubDef) + '">' +
                              '<ul class="combo-lista" id="proyUbicacionLista" role="listbox"></ul>' +
                          '</div>' +
                      '</div>' +
                      '<div><div style="font-size:0.72rem; color:var(--text-muted);">Imputación preliminar</div>' +
                          '<span class="proy-imputacion-codigo" id="proyImpPreview">' + escaparHTML(N.armarImputacionVisible('1555111', '0642', '1551', '', p.codigo, true)) + '</span>' +
                      '</div>' +
                  '</div>' +
              '</div>'
            : '<div class="proy-imputacion">' +
                  '<div class="proy-aviso info" style="margin:0;"><i class="fas fa-building-circle-check"></i><div>' +
                      '<strong>No es una obra (proyecto NULL / sin código).</strong> No hace falta que completes la imputación: elegí los materiales que necesitás y el <strong>encargado del almacén</strong> cargará la cuenta, centro de costo, localización y uso correspondientes al momento de entregar.' +
                  '</div></div>' +
                  '<div style="margin-top:0.5rem;"><span style="font-size:0.74rem; color:var(--text-muted);">Imputación: </span><span class="proy-imputacion-codigo" id="proyImpPreview">A definir por el encargado del almacén al entregar</span></div>' +
              '</div>';

        const historialHtml = est.pedidos_vinculados.length
            ? '<details style="margin-top:1rem;"><summary style="cursor:pointer; font-weight:700; font-size:0.86rem; color:var(--primary-color); padding:0.4rem 0;"><i class="fas fa-clock-rotate-left"></i> Historial de pedidos de este proyecto (' + est.pedidos_vinculados.length + ')</summary>' +
              '<div style="margin-top:0.5rem;">' +
              est.pedidos_vinculados.map(function (pv) {
                  if (pv.sincronizando) {
                      return '<div class="proy-aviso info"><i class="fas fa-rotate fa-spin"></i><div><strong>' + escaparHTML(pv.nro) + '</strong> · ' + escaparHTML(pv.empleado || '') + ' · ' + escaparHTML(pv.fecha || '') + ' · ' + (pv.detalle || []).length + ' ítem(s) — sincronizando con el Excel…</div></div>';
                  }
                  return renderPedidoCard(pv, { mostrarEmpleado: true, acciones: 'solo-remito' });
              }).join('') +
              '</div></details>'
            : '';

        const manualesHtml = est.pedidos_manuales_obra.length
            ? '<div class="proy-aviso warn"><i class="fas fa-triangle-exclamation"></i><div>' +
              '<strong>Aviso:</strong> hay <strong>' + est.pedidos_manuales_obra.length + '</strong> pedido(s) manual(es) previo(s) con el código de obra <strong>' + escaparHTML(p.codigo) + '</strong> (cargados fuera de esta pantalla). Revisalos antes de pedir para no duplicar.' +
              '<details style="margin-top:0.35rem;"><summary style="cursor:pointer; font-weight:600;">Ver pedidos manuales</summary><div style="margin-top:0.4rem;">' +
              est.pedidos_manuales_obra.map(function (pm) { return renderPedidoCard(pm, { mostrarEmpleado: true, acciones: 'solo-remito' }); }).join('') +
              '</div></details></div></div>'
            : '';

        $('proyectosBody').innerHTML =
            '<div class="proy-detalle-cab">' +
                '<button type="button" class="btn btn-secondary btn-sm" id="proyVolverBtn"><i class="fas fa-arrow-left"></i> Volver a proyectos</button>' +
                '<div style="display:flex; gap:0.45rem; flex-wrap:wrap;">' +
                    (urlPdf ? '<a class="btn btn-secondary btn-sm" href="' + escaparHTML(urlPdf) + '" target="_blank" rel="noopener"><i class="fas fa-file-pdf"></i> Ver PDF original</a>' : '') +
                    (puedeCargar ? '<button type="button" class="btn btn-secondary btn-sm" id="proyActualizarPdfBtn"><i class="fas fa-file-arrow-up"></i> Subir nuevo PDF</button>' : '') +
                    (puedeBorrar ? '<button type="button" class="btn btn-danger btn-sm" id="proyEliminarBtn"><i class="fas fa-trash-can"></i> Eliminar</button>' : '') +
                '</div>' +
            '</div>' +
            '<div class="proy-detalle-hero">' +
                '<div class="proy-card-titulo">' +
                    (p.tiene_codigo ? '<span class="chip obra">OBRA ' + escaparHTML(p.codigo) + '</span>' : '<span class="chip sin-codigo" title="No es obra — imputación a cargo del almacén al entregar">NO ES OBRA (NULL)</span>') +
                    (p.requerimiento ? '<span class="chip">Req. ' + escaparHTML(p.requerimiento) + '</span>' : '') +
                    chipEstadoProyecto(r.estado_proyecto) +
                    (esProyectoDeEncargado(p) ? '<span class="chip" style="background:#dbeafe; color:#1e40af;" title="Listado cargado por el encargado de almacén (siempre prevalece)"><i class="fas fa-shield-halved"></i> Almacén</span>' : '') +
                    ((p.pdf_version || 1) > 1 ? '<span class="chip">v' + Number(p.pdf_version) + '</span>' : '') +
                '</div>' +
                '<h3 style="margin:0.4rem 0 0.2rem; font-size:1.05rem; color:var(--text-main);">' + escaparHTML(p.referencia || '(Sin referencia)') + '</h3>' +
                '<div class="proy-card-meta">' +
                    (p.fecha_requisicion ? '<span><i class="far fa-calendar"></i> Requisición: ' + escaparHTML(p.fecha_requisicion) + '</span>' : '') +
                    (p.subido_por ? '<span><i class="far fa-user"></i> Subido por ' + escaparHTML(p.subido_por) + (p.subido_en ? ' · ' + escaparHTML(p.subido_en.slice(0, 16)) : '') + '</span>' : '') +
                    (p.erp_actualizado_en ? '<span><i class="fas fa-arrows-rotate"></i> ERP act.: ' + escaparHTML(p.erp_actualizado_en.slice(0, 16)) + '</span>' : '') +
                    (p.corte_en ? '<span><i class="fas fa-scissors"></i> Corte ERP: ' + escaparHTML(p.corte_en.slice(0, 16)) + '</span>' : '') +
                '</div>' +
                '<div class="proy-barra" style="margin-top:0.65rem;">' +
                    '<div class="proy-barra-ent" style="width:' + r.pct_entregado + '%"></div>' +
                    '<div class="proy-barra-cur" style="width:' + r.pct_en_curso + '%"></div>' +
                '</div>' +
                '<div class="proy-kpis">' +
                    '<div class="proy-kpi"><span>Total PDF</span><strong>' + escaparHTML(N.formatearCantidad(r.total_pdf)) + '</strong></div>' +
                    '<div class="proy-kpi ent"><span>Entregado</span><strong>' + escaparHTML(N.formatearCantidad(r.entregada_total)) + ' (' + r.pct_entregado + '%)</strong></div>' +
                    '<div class="proy-kpi cur"><span>En curso / pedido</span><strong>' + escaparHTML(N.formatearCantidad(r.en_curso_app)) + '</strong></div>' +
                    '<div class="proy-kpi disp"><span>Disponible</span><strong>' + escaparHTML(N.formatearCantidad(r.disponible)) + '</strong></div>' +
                '</div>' +
            '</div>' +
            (!proyectosPedidosOk ? '<div class="proy-aviso warn"><i class="fas fa-triangle-exclamation"></i><span><strong>No se pudo leer el Excel de pedidos:</strong> los pedidos en curso aún no entregados por ERP podrían no reflejarse. Presioná <strong>Actualizar</strong> para reintentar.</span></div>' : '') +
            (r.sincronizando_count > 0 ? '<div class="proy-aviso info"><i class="fas fa-rotate fa-spin"></i><span>Tenés <strong>' + r.sincronizando_count + '</strong> pedido(s) recién enviado(s) desde este equipo. Sus cantidades ya están reservadas para evitar duplicados mientras se actualiza el Excel (1–2 min).</span></div>' : '') +
            ((Array.isArray(est.pedidos_en_curso) && est.pedidos_en_curso.length)
                ? '<div class="proy-aviso warn"><i class="fas fa-clock"></i><div><strong>Pedidos en curso aún no entregados por ERP:</strong> ' +
                  est.pedidos_en_curso.map(function (mp) {
                      const nroCorto = mp.nro ? ('#' + String(mp.nro).slice(-4)) : '#';
                      const ap = String(mp.empleado || mp.legajo || '').split(',')[0].trim();
                      return '<code>' + escaparHTML(nroCorto) + '</code> ' + escaparHTML(ap) + ' (' + escaparHTML(N.formatearCantidad(mp.pendiente)) + ' un.)';
                  }).join(' · ') +
                  '. Sus cantidades ya figuran descontadas del disponible hasta que ERP registre la entrega.</div></div>'
                : '') +
            manualesHtml +
            '<div class="proy-toolbar">' +
                '<input type="text" id="proyDetBuscar" value="' + escaparHTML(proyectoDetalleFiltro) + '" placeholder="Filtrar materiales de este proyecto por matrícula o nombre…">' +
                '<label class="chk"><input type="checkbox" id="proyOcultarChk"' + (proyectoOcultarAgotados ? ' checked' : '') + '> Ocultar sin saldo</label>' +
                '<button type="button" class="btn btn-secondary btn-sm" id="proySelTodoBtn"' + (r.items_disponibles <= 0 ? ' disabled' : '') + '><i class="fas fa-check-double"></i> Seleccionar disponibles</button>' +
                '<button type="button" class="btn btn-secondary btn-sm" id="proyLimpiarSelBtn"><i class="fas fa-eraser"></i> Limpiar</button>' +
            '</div>' +
            '<div class="table-responsive" style="max-height:360px; overflow:auto; border:1px solid var(--border-color); border-radius:var(--radius-sm);">' +
                '<table class="proy-tabla"><thead><tr>' +
                    '<th style="width:32px;"></th><th class="num" style="width:36px;">Lín.</th><th>Material / Seguimiento</th>' +
                    '<th class="num">Total</th><th class="num">Entreg.</th><th class="num">En curso</th>' +
                    '<th class="num">Disponible</th><th class="num" style="width:105px;">Pedir ahora</th>' +
                '</tr></thead><tbody>' +
                    (filasHtml || '<tr><td colspan="8" class="tabla-vacia">No hay materiales para mostrar con este filtro.</td></tr>') +
                '</tbody></table>' +
            '</div>' +
            impPanel +
            '<div class="field-group" style="margin-top:0.75rem;">' +
                '<label for="proyObservaciones">Observaciones del pedido <span class="required"></span></label>' +
                '<input type="text" id="proyObservaciones" maxlength="400" value="' + escaparHTML(proyectoObsBorrador) + '" placeholder="Referencia, urgencia, aclaraciones…">' +
            '</div>' +
            '<div class="proy-submit-bar">' +
                '<div id="proySelResumen" style="font-size:0.83rem;"></div>' +
                '<button type="button" class="btn btn-primary" id="proyEnviarPedidoBtn" disabled><i class="fas fa-paper-plane"></i> Solicitar materiales seleccionados</button>' +
            '</div>' +
            historialHtml;

        function actualizarImpDetalle() {
            const prev = $('proyImpPreview');
            if (!prev) return;
            if (p.tiene_codigo) {
                const ubAct = leerComboSimple('proyUbicacion', UBICACIONES);
                if (ubAct) proyectoImpBorrador.ubicacion = ubAct;
                const ub = ubAct || '1551';
                prev.textContent = N.armarImputacionVisible('1555111', '0642', ub, '', p.codigo, true);
            } else {
                prev.textContent = 'A definir por el encargado del almacén al entregar';
            }
            actualizarResumenSeleccion(p, est);
        }

        function montarComboProy(id, plan, inicial) {
            if (!$(id)) return;
            combos[id] = prepararCombo(id, function () { return plan; }, {
                alElegir: actualizarImpDetalle,
                alEscribir: actualizarImpDetalle
            });
            if (combos[id]) combos[id].cargar(plan);
            if (inicial) {
                const enc = buscarEnPlan(plan, inicial);
                if (enc) {
                    $(id + 'Valor').value = enc.codigo;
                    $(id).value = enc.codigo + ' — ' + enc.nombre;
                }
            }
            $(id).addEventListener('blur', function () { setTimeout(actualizarImpDetalle, 150); });
        }
        if (p.tiene_codigo) {
            montarComboProy('proyUbicacion', UBICACIONES, ubDef);
        }

        $('proyVolverBtn').addEventListener('click', function () {
            proyectosTabActual = 'buscar';
            renderVistaProyectosActual();
        });
        if ($('proyActualizarPdfBtn')) {
            $('proyActualizarPdfBtn').addEventListener('click', function () {
                proyectoCargaEstado = null;
                proyectosTabActual = 'cargar';
                renderVistaProyectosActual();
            });
        }
        if ($('proyEliminarBtn')) {
            $('proyEliminarBtn').addEventListener('click', function () { eliminarProyecto(p); });
        }
        $('proyDetBuscar').addEventListener('input', function (ev) {
            proyectoDetalleFiltro = ev.target.value;
            renderDetalleProyecto(pid);
            const nb = $('proyDetBuscar');
            if (nb) { nb.focus(); nb.setSelectionRange(nb.value.length, nb.value.length); }
        });
        $('proyOcultarChk').addEventListener('change', function (ev) {
            proyectoOcultarAgotados = !!ev.target.checked;
            renderDetalleProyecto(pid);
        });
        $('proySelTodoBtn').addEventListener('click', function () {
            est.items.forEach(function (it) {
                if (it.disponible > 0) {
                    proyectoSeleccion[it.matricula] = { marcado: true, cantidad: N.formatearCantidad(it.disponible) };
                }
            });
            renderDetalleProyecto(pid);
        });
        $('proyLimpiarSelBtn').addEventListener('click', function () {
            proyectoSeleccion = {};
            renderDetalleProyecto(pid);
        });
        $('proyectosBody').querySelectorAll('[data-proy-chk]').forEach(function (chk) {
            chk.addEventListener('change', function () {
                const mat = chk.dataset.proyChk;
                const maxV = Number(chk.dataset.max || 0);
                const tr = chk.closest('tr');
                const inpC = tr ? tr.querySelector('[data-proy-cant]') : null;
                if (chk.checked) {
                    const cur = proyectoSeleccion[mat] || { marcado: true, cantidad: '' };
                    cur.marcado = true;
                    if (!cur.cantidad || Number(String(cur.cantidad).replace(',', '.')) <= 0) {
                        cur.cantidad = N.formatearCantidad(maxV);
                    }
                    proyectoSeleccion[mat] = cur;
                    if (inpC) inpC.value = cur.cantidad;
                } else {
                    delete proyectoSeleccion[mat];
                    if (inpC) inpC.value = '';
                }
                if (tr) tr.classList.toggle('seleccionado', chk.checked);
                actualizarResumenSeleccion(p, est);
            });
        });
        $('proyectosBody').querySelectorAll('[data-proy-cant]').forEach(function (inp) {
            inp.addEventListener('input', function () {
                inp.value = inp.value.replace(/[^0-9.,]/g, '');
                const mat = inp.dataset.proyCant;
                const v = Number(inp.value.replace(',', '.')) || 0;
                const marcado = v > 0;
                proyectoSeleccion[mat] = { marcado: marcado, cantidad: inp.value };
                const tr = inp.closest('tr');
                if (tr) {
                    const chk = tr.querySelector('[data-proy-chk]');
                    if (chk) chk.checked = marcado;
                    tr.classList.toggle('seleccionado', marcado);
                }
                actualizarResumenSeleccion(p, est);
            });
        });
        $('proyObservaciones').addEventListener('input', function (ev) {
            proyectoObsBorrador = ev.target.value;
            actualizarResumenSeleccion(p, est);
        });
        $('proyEnviarPedidoBtn').addEventListener('click', function () { enviarPedidoProyecto(p, est); });
        $('proyectosBody').querySelectorAll('[data-remito]').forEach(function (b) {
            b.addEventListener('click', function () { imprimirRemito(b.dataset.remito); });
        });

        actualizarImpDetalle();
    }

    function actualizarResumenSeleccion(p, est) {
        let cantItems = 0, totalU = 0;
        const errores = [];
        est.items.forEach(function (it) {
            const sel = proyectoSeleccion[it.matricula];
            const inp = $('proyectosBody').querySelector('[data-proy-cant="' + escSel(it.matricula) + '"]');
            if (inp) inp.classList.remove('invalido');
            if (it.disponible <= 0) { if (sel) delete proyectoSeleccion[it.matricula]; return; }
            if (!sel || !sel.marcado) return;
            const crudo = String(sel.cantidad || '').trim();
            if (!crudo) { errores.push('Ingresá cantidad para ' + it.matricula); if (inp) inp.classList.add('invalido'); return; }
            const prob = N.validarCantidad(crudo);
            if (prob) { errores.push(it.matricula + ': ' + prob); if (inp) inp.classList.add('invalido'); return; }
            const v = Number(crudo.replace(',', '.'));
            if (v > it.disponible + 0.0001) {
                errores.push(it.matricula + ': supera el disponible (' + N.formatearCantidad(it.disponible) + ').');
                if (inp) inp.classList.add('invalido');
                return;
            }
            cantItems++;
            totalU += v;
        });

        if (cantItems === 0 && !errores.length) errores.push('Marcá al menos un material disponible.');
        if (!errores.length) {
            const obs = String($('proyObservaciones') ? $('proyObservaciones').value : '').trim();
            if (obs.length < 3) errores.push('Completá las observaciones.');
        }
        if (!errores.length && p.tiene_codigo) {
            if (!leerComboSimple('proyUbicacion', UBICACIONES)) errores.push('Seleccioná una Localización válida.');
        }

        const resEl = $('proySelResumen');
        if (resEl) {
            resEl.innerHTML = '<strong>' + cantItems + '</strong> material(es) · <strong>' + escaparHTML(N.formatearCantidad(N.redondearCantidad(totalU))) + '</strong> unidades' +
                (errores.length ? ' <span style="color:var(--danger-color); margin-left:0.5rem;"><i class="fas fa-circle-info"></i> ' + escaparHTML(errores[0]) + '</span>'
                    : ' <span style="color:var(--success-color); margin-left:0.5rem;"><i class="fas fa-circle-check"></i> Listo para enviar</span>');
        }
        const btn = $('proyEnviarPedidoBtn');
        if (btn) btn.disabled = errores.length > 0;
    }

    async function enviarPedidoProyecto(p, est) {
        const items = [];
        for (let i = 0; i < est.items.length; i++) {
            const it = est.items[i];
            if (it.disponible <= 0) continue;
            const sel = proyectoSeleccion[it.matricula];
            if (!sel || !sel.marcado) continue;
            const v = Number(String(sel.cantidad || '').replace(',', '.'));
            if (!v || v <= 0 || v > it.disponible + 0.0001) {
                showToast('Revisá la cantidad de ' + it.matricula + '.', true);
                return;
            }
            items.push({
                matricula: it.matricula,
                descripcion: it.descripcion || '',
                um: it.um || 'Pieza',
                cantidad: N.redondearCantidad(v)
            });
        }
        if (!items.length) { showToast('Seleccioná al menos un material.', true); return; }

        const obs = String($('proyObservaciones') ? $('proyObservaciones').value : '').replace(/\s+/g, ' ').trim();
        if (obs.length < 3) { showToast('Las observaciones son obligatorias.', true); return; }

        const esObra = !!p.tiene_codigo;
        const obra = esObra ? p.codigo : '00000000';
        const cuenta = esObra ? '1555111' : '';
        const cc = esObra ? '0642' : '';
        const ub = esObra ? (leerComboSimple('proyUbicacion', UBICACIONES) || '1551') : '';
        const uso = '';
        const usoEnEntrega = true;
        const imputacionEnEntrega = !esObra;
        const imp = N.armarImputacionVisible(cuenta, cc, ub, uso, obra, usoEnEntrega, imputacionEnEntrega);

        const btn = $('proyEnviarPedidoBtn');
        if (btn) {
            btn.disabled = true;
            btn.innerHTML = '<i class="fas fa-circle-notch fa-spin"></i> Enviando pedido…';
        }
        const nroPedido = generarNroPedido();
        const fecha = fechaHoyLocal() + ' ' + horaLocal();
        try {
            const payload = {
                accion: 'pedido',
                nro_pedido: nroPedido,
                fecha: fecha,
                legajo: sesion.legajo,
                usuario: sesion.nombre,
                obra: obra,
                cuenta: cuenta,
                centro_costo: cc,
                uso: uso,
                ubicacion: ub,
                imputacion: imp,
                observaciones: obs,
                proyecto_id: p.id,
                proyecto_codigo: p.codigo || '',
                proyecto_requerimiento: p.requerimiento || '',
                proyecto_referencia: p.referencia || '',
                uso_en_entrega: usoEnEntrega,
                imputacion_en_entrega: imputacionEnEntrega,
                pdf_version: Number(p.pdf_version) || 1,
                items: items,
                dispositivo: datosDispositivo(),
                origen: location.origin + location.pathname
            };
            const resp = await enviarAlBackend(payload);
            if (resp.ok === false) {
                if ((resp.motivo === 'uso_invalido' || resp.motivo === 'cuenta_invalida') && (usoEnEntrega || imputacionEnEntrega)) {
                    throw new Error('El Apps Script aún está en una versión anterior. Implementá Code.gs v2.5 primero.');
                }
                throw new Error(resp.detalle || resp.motivo || 'El servidor rechazó el pedido.');
            }
            const r = resp.data || resp;
            guardarRecienteProyecto({
                nro: nroPedido,
                proyectoId: p.id,
                pdfVersion: Number(p.pdf_version) || 1,
                fecha: fecha,
                legajo: sesion.legajo,
                empleado: sesion.nombre,
                obra: obra,
                detalle: items.map(function (x) { return { matricula: x.matricula, cantidad: x.cantidad, cantidadEntregada: 0 }; })
            });
            registroCache = null;
            proyectoSeleccion = {};

            const estadoMail = r.mail || null;
            if (estadoMail && estadoMail.enviado === false) {
                showToast('⚠ Pedido ' + nroPedido + ' registrado, pero el mail NO salió: ' + (estadoMail.error || 'error'), true);
            } else {
                showToast('✅ Pedido ' + nroPedido + ' enviado al almacén. ' +
                    (imputacionEnEntrega ? 'La imputación la definirá el encargado al entregar.' : 'El Uso lo definirá el encargado al entregar.'));
            }
            const datosComp = {
                fecha: fecha, obra: obra, cuenta: cuenta, centroCosto: cc,
                ubicacion: ub, usoCodigo: uso, usoEnEntrega: usoEnEntrega,
                imputacionEnEntrega: imputacionEnEntrega,
                proyectoReferencia: p.referencia || '',
                imputacion: imp, observaciones: obs, items: items
            };
            renderDetalleProyecto(p.id);
            mostrarComprobante(datosComp, nroPedido);
            confirmarPedidoEnRegistro(datosComp, nroPedido);
        } catch (err) {
            showToast('No se pudo enviar el pedido: ' + err.message, true);
            if (btn) {
                btn.disabled = false;
                btn.innerHTML = '<i class="fas fa-paper-plane"></i> Solicitar materiales seleccionados';
            }
        }
    }

    async function eliminarProyecto(p, definitivo) {
        if (!p || !sesion || !puedeDespachar(sesion.legajo)) return;
        const esDef = !!definitivo;
        const etiq = p.codigo || p.requerimiento || p.id;
        const msgConf = esDef
            ? ('¿Eliminar DEFINITIVAMENTE el proyecto "' + etiq + '" de la papelera?\nEsta acción no se puede deshacer (los pedidos ya registrados en el Excel NO se borran).')
            : ('¿Borrar el proyecto "' + etiq + '" del listado?\nPodrás deshacer el borrado desde «Deshacer» o la papelera. Los pedidos ya registrados en el Excel NO se borran.');
        if (!confirm(msgConf)) return;
        try {
            const resp = await enviarAlBackend({
                accion: 'proyecto_eliminar',
                proyecto_id: p.id,
                legajo: sesion.legajo,
                admin_legajo: sesion.legajo,
                usuario: sesion.nombre,
                definitivo: esDef
            });
            if (resp.ok === false) throw new Error(resp.detalle || resp.motivo || 'rechazado');
            const r = resp.data || resp;
            if (r.indice && Array.isArray(r.indice.proyectos)) {
                aplicarIndiceProyectosRespuesta(r.indice);
            } else {
                proyectosIndice = proyectosIndice.filter(function (x) { return x.id !== p.id; });
                proyectosEliminados = proyectosEliminados.filter(function (x) { return x.id !== p.id; });
                actualizarBadgeProyectosBanner();
            }
            if (proyectoActivoId === p.id) proyectoActivoId = '';
            proyectosTabActual = 'buscar';
            if (esDef) {
                showToast('Proyecto "' + etiq + '" eliminado definitivamente.');
            } else if (r.definitivo === undefined && !proyectosEliminados.some(function (x) { return x && x.id === p.id; })) {
                backendSoportaProyectos = false;
                showToast('Proyecto eliminado (actualizá Code.gs a v2.5 para habilitar la opción Deshacer).');
            } else {
                registrarUltimoBorrado([p.id], 'Se borró "' + etiq + '" del listado.', (r.eliminado && r.eliminado.lote_eliminacion) || '');
                showToast('Proyecto "' + etiq + '" borrado. Podés deshacer desde «Deshacer» o la papelera.');
            }
            renderVistaProyectosActual();
        } catch (err) {
            showToast('No se pudo eliminar: ' + err.message, true);
        }
    }

    async function restaurarProyectos(ids, lote) {
        if (!sesion) return;
        const listaIds = Array.isArray(ids) ? ids.filter(Boolean) : (ids ? [ids] : []);
        if (!listaIds.length && !lote) return;
        try {
            const resp = await enviarAlBackend({
                accion: 'proyecto_restaurar',
                proyecto_ids: listaIds,
                lote_eliminacion: lote || '',
                legajo: sesion.legajo,
                admin_legajo: sesion.legajo
            });
            if (resp.ok === false) {
                if (resp.motivo === 'payload_invalido') {
                    backendSoportaProyectos = false;
                    throw new Error('Actualizá Apps Script a Code.gs v2.5 para restaurar proyectos.');
                }
                throw new Error(resp.detalle || resp.motivo || 'rechazado');
            }
            const r = resp.data || resp;
            if (r.indice && Array.isArray(r.indice.proyectos)) {
                aplicarIndiceProyectosRespuesta(r.indice);
            } else {
                proyectosIndiceTs = 0;
                await cargarIndiceProyectos(true).catch(function () {});
            }
            if (ultimoBorradoProyecto && ultimoBorradoProyecto.timer) clearTimeout(ultimoBorradoProyecto.timer);
            ultimoBorradoProyecto = null;
            const nRest = Array.isArray(r.restaurados) ? r.restaurados.length : listaIds.length;
            showToast(nRest ? ('✅ Se restauraron ' + nRest + ' proyecto(s) al listado.') : 'No había proyectos pendientes de restaurar.');
            renderVistaProyectosActual();
        } catch (err) {
            showToast('No se pudo restaurar: ' + err.message, true);
        }
    }

    // ---- Remito imprimible (entregado + pendiente con causa) ----
    function mostrarRemito(p) {
        const ent = {};
        (p.entrega || []).forEach(function (it) { ent[it.matricula] = it; });
        const usosRem = [];
        (p.detalle || []).forEach(function (d) {
            const e = ent[d.matricula];
            const u = String((e && e.uso) || d.uso || '').replace(/[^0-9]/g, '');
            if (u && usosRem.indexOf(u) < 0) usosRem.push(u);
        });
        const usoPorLineaRem = usosRem.length > 1 || (usosRem.length === 1 && p.usoCodigo && usosRem[0] !== p.usoCodigo);
        const filas = (p.detalle || []).map(function (d) {
            const e = ent[d.matricula];
            const entregado = e
                ? Math.min(d.cantidad, (d.cantidadEntregada || 0) + e.cantidad)
                : (d.cantidadEntregada || 0);
            const pendiente = Math.max(0, d.cantidad - entregado);
            const causa = e && e.causa ? e.causa : (d.causa || '');
            const uLin = String((e && e.uso) || d.uso || '').replace(/[^0-9]/g, '');
            return '<tr><td class="c-mat">' + escaparHTML(d.matricula) + '</td><td>' + escaparHTML(d.descripcion) +
                (usoPorLineaRem && uLin ? '<div style="font-size:0.72rem;color:#475569;">Uso: ' + escaparHTML(etiquetaUso(uLin)) + '</div>' : '') +
                '</td><td>' + escaparHTML(d.um) + '</td>' +
                '<td class="cant">' + escaparHTML(N.formatearCantidad(d.cantidad)) + '</td>' +
                '<td class="cant">' + escaparHTML(N.formatearCantidad(entregado)) + '</td>' +
                '<td class="cant">' + escaparHTML(N.formatearCantidad(pendiente)) + '</td>' +
                '<td>' + escaparHTML(pendiente > 0 ? (causa || 'Sin causa indicada') : '—') + '</td></tr>';
        }).join('');
        const nro = p.numeroRemito || ('R-' + String(p.nro || '').replace('P-', ''));
        $('remitoContent').innerHTML =
            '<h3>ALMACÉN MARÍA GRANDE</h3>' +
            '<div class="receipt-nro">REMITO N° ' + escaparHTML(nro) + '</div>' +
            '<div class="receipt-datos">' +
                '<p><span>Pedido N°:</span> <strong>' + escaparHTML(p.nro) + '</strong></p>' +
                '<p><span>Fecha de entrega:</span> <strong>' + escaparHTML(p.fechaEntrega || fechaHoraLocal()) + '</strong></p>' +
                '<p><span>Solicitante:</span> <strong>' + escaparHTML(p.empleado) + ' · Leg. ' + escaparHTML(p.legajo) + '</strong></p>' +
                '<p><span>Entrega:</span> <strong>' + escaparHTML(p.entregadoPor || (sesion ? sesion.nombre + ' · Leg. ' + sesion.legajo : '')) + '</strong></p>' +
                '<p><span>Código de Obra:</span> <strong>' + escaparHTML(p.obra) + '</strong></p>' +
                (p.referenciaProyecto ? '<p class="ancho-total"><span>Referencia:</span> <strong>' + escaparHTML(p.referenciaProyecto) + '</strong></p>' : '') +
                (usoPorLineaRem ? '<p><span>Uso:</span> <strong>Varios (' + escaparHTML(usosRem.join(', ')) + ')</strong></p>' : (p.usoCodigo ? '<p><span>Uso:</span> <strong>' + escaparHTML(etiquetaUso(p.usoCodigo)) + '</strong></p>' : '')) +
                '<p class="ancho-total"><span>Imputación:</span> <strong class="mono">' + escaparHTML(p.imputacion) + '</strong></p>' +
            '</div>' +
            // Las dos observaciones, siempre: la del pedido y la del despacho.
            bloqueObservaciones(p.observaciones, 'Observaciones del pedido') +
            (String(p.observacionesDespacho || '').trim()
                ? bloqueObservaciones(p.observacionesDespacho, 'Observaciones del despacho')
                : '') +
            '<table class="receipt-table cols-remito-7"><colgroup><col class="c-mat"><col class="c-desc"><col class="c-um">' +
                '<col class="c-n1"><col class="c-n2"><col class="c-n3"><col class="c-causa"></colgroup>' +
                '<thead><tr><th>Matrícula</th><th>Material</th><th>UM</th>' +
                '<th class="c-num" title="Cantidad pedida">Ped.</th>' +
                '<th class="c-num" title="Cantidad entregada">Entr.</th>' +
                '<th class="c-num" title="Cantidad pendiente">Pend.</th>' +
                '<th>Causa</th></tr></thead><tbody>' + filas + '</tbody></table>' +
            '<div class="receipt-footer">' +
                '<div style="display:flex; justify-content:space-between; gap:1rem; margin-top:1.5rem; text-align:center;">' +
                    '<span>Firma quien entrega<br><small>' + escaparHTML(p.entregadoPor || '') + '</small></span>' +
                    '<span>Firma quien recibe<br><small>' + escaparHTML(p.empleado || '') + '</small></span></div>' +
                '<span class="receipt-dev">Dispositivo: ' + escaparHTML(DISPOSITIVO.id) + ' · Huella ' + escaparHTML(DISPOSITIVO.huellaCorta) + '<br>' + escaparHTML(DISPOSITIVO.resumen) + '</span>' +
                '<p style="display:block; margin-top:0.5rem;">Documento generado automáticamente</p>' +
            '</div>';
        prepararHoja('vertical');
        $('remitoModal').style.display = 'flex';
    }

    function imprimirRemito(nro) {
        const pedido = pedidosAgrupados.find(function (p) { return p.nro === nro; });
        if (!pedido) { showToast('No se encontró el pedido.', true); return; }
        mostrarRemito(pedido);
    }

    /** El remito se imprime en una sola hoja (sin duplicado). */
    const COPIAS_REMITO = ['ORIGINAL'];
    /** Escala de impresión del remito. 99 % evita que el pie se corra a otra hoja. */
    const ESCALA_REMITO = 0.99;

    /**
     * "Imprimir remito": A4 VERTICAL, ESCALA 99 %, una sola copia (ORIGINAL).
     */
    window.imprimirRemitoModal = function () {
        const contenido = $('remitoContent');
        if (!contenido || !contenido.innerHTML.trim()) {
            showToast('Todavía no hay un remito para imprimir.', true);
            return;
        }
        retirarHoja();
        const prevPrint = $('printArea');
        if (prevPrint) prevPrint.remove();
        const printArea = document.createElement('div');
        printArea.id = 'printArea';

        COPIAS_REMITO.forEach(function (sello) {
            const copia = contenido.cloneNode(true);
            copia.removeAttribute('id');
            copia.classList.add('remito', 'copia-remito');
            copia.style.width = '100%';
            copia.style.maxWidth = '100%';
            copia.setAttribute('data-copia', sello);
            // sello de la copia, arriba a la derecha
            const marca = document.createElement('div');
            marca.className = 'sello-copia';
            marca.textContent = sello;
            copia.insertBefore(marca, copia.firstChild);
            printArea.appendChild(copia);
        });

        document.body.appendChild(printArea);
        document.documentElement.classList.add('hoja-remito');
        document.documentElement.style.setProperty('--escala-remito', String(ESCALA_REMITO));
        prepararHoja('vertical');       // A4 portrait
        window.print();
        setTimeout(function () {
            printArea.remove();
            document.documentElement.classList.remove('hoja-remito');
            retirarHoja();
        }, 1600);
    };

    // =========================================================================
    // 11. IMPRESIÓN Y EXPORTACIÓN
    // =========================================================================
    function encabezadoImpresion(titulo, cantidadRegistros, extra) {
        const quien = sesion ? (sesion.nombre + ' · Leg. ' + sesion.legajo) : 'Sin sesión iniciada';
        const cont = document.createElement('div');
        cont.className = 'print-header';
        cont.innerHTML =
            '<div class="print-encabezado">' +
                '<div class="print-marca">Almacén María Grande</div>' +
                '<div class="print-titulo">' + escaparHTML(titulo) + '</div>' +
                '<div class="print-datos">' +
                    '<span><strong>Emitido:</strong> ' + new Date().toLocaleString('es-AR') + '</span>' +
                    '<span><strong>Registros:</strong> ' + cantidadRegistros + '</span>' +
                    (extra ? '<span>' + extra + '</span>' : '') +
                    '<span><strong>Operador:</strong> ' + escaparHTML(quien) + '</span>' +
                '</div>' +
            '</div>';
        return cont;
    }

    /**
     * Para imprimir sin salirse de la hoja.
     * Se usa una hoja A4 APAIXADA para los listados (14 columnas) y VERTICAL
     * para el ticket y el remito. En el navegador se inyecta una regla @page
     * temporal; al terminar se retira.
     */
    const PAGINA_IMPRESION = { vertical: 'A4 portrait', apaisada: 'A4 landscape' };
    let reglaPagina = null;

    function prepararHoja(orientacion) {
        retirarHoja();
        reglaPagina = document.createElement('style');
        reglaPagina.id = 'reglaPaginaImpresion';
        const tamano = PAGINA_IMPRESION[orientacion] || PAGINA_IMPRESION.vertical;
        const margen = orientacion === 'apaisada' ? '8mm 8mm' : '12mm 10mm';
        reglaPagina.textContent = '@page { size: ' + tamano + '; margin: ' + margen + '; }';
        document.head.appendChild(reglaPagina);
        document.documentElement.classList.toggle('hoja-apaisada', orientacion === 'apaisada');
    }

    function retirarHoja() {
        if (reglaPagina && reglaPagina.parentNode) reglaPagina.parentNode.removeChild(reglaPagina);
        reglaPagina = null;
        document.documentElement.classList.remove('hoja-apaisada');
    }

    /** Observaciones del pedido, leídas de la ficha en pantalla. */
    function observacionesDe(card) {
        const spans = card.querySelectorAll('.pedido-meta span');
        for (let i = 0; i < spans.length; i++) {
            const t = spans[i].textContent || '';
            if (/^Observaciones:/i.test(t.trim())) {
                return t.replace(/^Observaciones:/i, '').trim();
            }
        }
        return '';
    }

    window.imprimirPedidos = function (contenedorId, titulo) {
        const contenedor = $(contenedorId);
        const cards = contenedor ? contenedor.querySelectorAll('.pedido-card') : [];
        if (!cards.length) { alert('No hay pedidos para imprimir.'); return; }

        const prevPrint = $('printArea');
        if (prevPrint) prevPrint.remove();
        const printArea = document.createElement('div');
        printArea.id = 'printArea';
        // 14 columnas con table-layout:fixed y anchos declarados en el CSS de
        // impresión: la hoja entra siempre en A4 vertical, sin cortarse.
        let html = '<table class="table-stock cols-15"><thead><tr>' +
            '<th>Pedido</th><th>Fecha</th><th class="mono">Leg.</th><th>Empleado</th><th>Obra</th>' +
            '<th class="mono">Imputación</th><th class="mono">Matrícula</th><th>Material</th><th>UM</th>' +
            '<th class="num">Pedido</th><th class="num">Entreg.</th><th class="num">Pend.</th><th>Causa</th>' +
            '<th>Estado</th><th>Observaciones</th>' +
            '</tr></thead><tbody>';
        cards.forEach(function (card) {
            const nro = card.querySelector('.id') ? card.querySelector('.id').textContent : '';
            const fechaEl = card.querySelector('.fecha') ? card.querySelector('.fecha').textContent : '';
            const estadoEl = card.querySelector('.estado') ? card.querySelector('.estado').textContent : '';
            const obraEl = card.querySelector('.chip.obra') ? card.querySelector('.chip.obra').textContent : '';
            const quienEl = card.querySelector('.quien') ? card.querySelector('.quien').textContent : (sesion ? sesion.nombre + ' · Leg. ' + sesion.legajo : '');
            const impEl = card.querySelector('.pedido-meta .mono');
            const impresion = impEl ? impEl.textContent : '';
            card.querySelectorAll('.pedido-detalle tbody tr').forEach(function (tr) {
                const tds = tr.querySelectorAll('td');
                if (tds.length < 8) return;
                html += '<tr>' +
                    '<td class="mono">' + escaparHTML(nro) + '</td>' +
                    '<td>' + escaparHTML(fechaEl) + '</td>' +
                    '<td class="mono">' + escaparHTML(quienEl.replace(/.*Leg\.\s*/, '')) + '</td>' +
                    '<td>' + escaparHTML(quienEl.replace(/\s*·\s*Leg\..*/, '')) + '</td>' +
                    '<td class="mono">' + escaparHTML(obraEl.replace('OBRA ', '')) + '</td>' +
                    '<td class="mono">' + escaparHTML(impresion) + '</td>' +
                    '<td class="mono">' + escaparHTML(tds[0].textContent) + '</td>' +
                    '<td>' + escaparHTML(tds[1].textContent) + '</td>' +
                    '<td>' + escaparHTML(tds[2].textContent) + '</td>' +
                    '<td class="num">' + escaparHTML(tds[3].textContent) + '</td>' +
                    '<td class="num">' + escaparHTML(tds[4].textContent) + '</td>' +
                    '<td class="num">' + escaparHTML(tds[5].textContent) + '</td>' +
                    '<td>' + escaparHTML(tds[7].textContent) + '</td>' +
                    '<td>' + escaparHTML(estadoEl) + '</td>' +
                    '<td>' + escaparHTML(observacionesDe(card)) + '</td>' +
                '</tr>';
            });
        });
        html += '</tbody></table>';
        printArea.innerHTML = html;
        printArea.prepend(encabezadoImpresion(titulo || 'Pedidos', cards.length));
        document.body.appendChild(printArea);
        prepararHoja('apaisada');
        window.print();
        setTimeout(function () { printArea.remove(); retirarHoja(); }, 1500);
    };

    window.exportarPedidosExcel = function () {
        if (!sesion || !puedeDespachar(sesion.legajo)) { showToast('Solo el encargado de suministro y los administradores pueden exportar los pedidos.', true); return; }
        const lista = pedidosFiltradosAlmacen();
        if (!lista.length) { alert('No hay pedidos para exportar.'); return; }
        const pedidosAoa = [['N° Pedido','Fecha','Legajo','Empleado','Código de Obra','Cuenta','Centro de costo','Uso','Imputación','Observaciones','Estado','Ítems','Cantidad pedida','Cantidad entregada','Fecha entrega','Entregado por']];
        const detalleAoa = [['N° Pedido','Fecha','Legajo','Código de Obra','Matrícula','Descripción','UM','Cantidad pedida','Cantidad entregada','Pendiente','Causa','Estado']];
        lista.forEach(function (p) {
            pedidosAoa.push([p.nro, p.fecha, p.legajo, p.empleado, p.obra, p.cuenta, p.centroCosto, p.usoCodigo, p.imputacion,
                             p.observaciones, p.estado, p.items, p.cantidadTotal, p.cantidadEntregada, p.fechaEntrega, p.entregadoPor]);
            (p.detalle || []).forEach(function (d) {
                detalleAoa.push([d.nro, d.fecha, d.legajo, d.obra, d.matricula, d.descripcion, d.um,
                                 d.cantidad, d.cantidadEntregada || 0, d.saldo || 0, d.causa || '', d.estado]);
            });
        });
        const wb = XLSX.utils.book_new();
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(pedidosAoa), 'Pedidos');
        XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(detalleAoa), 'Detalle');
        XLSX.writeFile(wb, 'Pedidos_MariaGrande_' + fechaHoyLocal() + '.xlsx');
    };

    /**
     * Imprime el comprobante (ticket) del pedido en A4 VERTICAL.
     * Es lo que se usa al presionar "Enviar pedido": el ticket con los datos,
     * la imputación, las OBSERVACIONES y el detalle de materiales.
     */
    window.imprimirComprobante = function () {
        const contenido = $('receiptContent');
        if (!contenido || !contenido.innerHTML.trim()) {
            showToast('Todavía no hay un comprobante para imprimir.', true);
            return;
        }
        retirarHoja();
        const prevPrint = $('printArea');
        if (prevPrint) prevPrint.remove();
        const printArea = document.createElement('div');
        printArea.id = 'printArea';
        const ticket = contenido.cloneNode(true);
        ticket.removeAttribute('id');
        ticket.classList.add('ticket');
        ticket.style.width = '100%';
        ticket.style.maxWidth = '100%';
        printArea.innerHTML = '';
        printArea.appendChild(ticket);
        document.body.appendChild(printArea);
        prepararHoja('vertical');       // A4 portrait
        window.print();
        setTimeout(function () { printArea.remove(); retirarHoja(); }, 1600);
    };

    // =========================================================================
    // 12. ADMINISTRACIÓN DE PIN
    // =========================================================================
    function mostrarMensajeAdmin(texto, esError) {
        const el = $('adminMensaje');
        el.textContent = texto || '';
        el.style.color = esError ? 'var(--danger-color)' : '#047857';
    }

    function renderAdminTabla(filtro) {
        const q = normalizarTexto(filtro);
        const filas = empleados
            .filter(function (e) { return !q || normalizarTexto(e.legajo + ' ' + e.nombre).indexOf(q) >= 0; })
            .sort(function (a, b) { return a.nombre.localeCompare(b.nombre, 'es'); });
        $('adminTableBody').innerHTML = filas.map(function (e) {
            const estado = estadoPin(e);
            let etiqueta = 'Sin PIN';
            let clase = 'pendiente';
            if (estado.tipo !== 'sin') {
                etiqueta = estado.origen === 'local' ? 'PIN local (sin sincronizar)' : 'PIN definido';
                clase = estado.origen === 'local' ? 'pendiente' : 'entregado';
            }
            if (e.activo === false) { etiqueta = 'Inactivo'; clase = 'anulado'; }
            const boton = puedeResetearPin(sesion ? sesion.legajo : '', e.legajo)
                ? '<button type="button" class="btn btn-secondary btn-sm" data-reset="' + escaparHTML(e.legajo) + '"><i class="fas fa-key"></i> Restablecer</button>'
                : '';
            return '<tr>' +
                '<td class="mono">' + escaparHTML(e.legajo) + '</td>' +
                '<td>' + escaparHTML(e.nombre) + '</td>' +
                '<td><span class="estado ' + clase + '">' + escaparHTML(etiqueta) + '</span></td>' +
                '<td style="text-align:right;">' + boton + '</td>' +
            '</tr>';
        }).join('');
        $('adminTableBody').querySelectorAll('[data-reset]').forEach(function (b) {
            b.addEventListener('click', function () { restablecerPin(b.dataset.reset); });
        });
    }

    async function abrirAdmin() {
        if (!sesion || !esAdmin(sesion.legajo)) { showToast('Solo los administradores pueden gestionar PIN.', true); return; }
        $('adminModal').style.display = 'flex';
        $('adminBuscar').value = '';
        mostrarMensajeAdmin('', false);
        const admin = ADMIN_PINES[normalizarLegajo(sesion.legajo)];
        $('adminAlcance').textContent = admin.alcance === 'todos'
            ? 'Podés restablecer el PIN de cualquier empleado.'
            : 'Podés restablecer PIN, excepto los de ' + admin.protegidos.map(function (l) { return ADMIN_PINES[l] ? ADMIN_PINES[l].nombre : l; }).join(' y ') + '.';
        await listaEmpleados();
        renderAdminTabla('');
    }

    async function restablecerPin(legajo) {
        const objetivo = normalizarLegajo(legajo);
        if (!puedeResetearPin(sesion ? sesion.legajo : '', objetivo)) { mostrarMensajeAdmin(motivoNoReset(sesion ? sesion.legajo : '', objetivo), true); return; }
        const emp = buscarEmpleado(objetivo);
        if (!emp) { mostrarMensajeAdmin('No se encontró el legajo ' + objetivo + '.', true); return; }
        if (!confirm('¿Restablecer el PIN de ' + emp.nombre + ' (Leg. ' + objetivo + ')?\nAl ingresar, la persona va a crear un PIN nuevo.')) return;

        $('resetPinBtn').disabled = true;
        mostrarMensajeAdmin('Enviando restablecimiento...', false);
        try {
            const resp = await enviarAccionPin({
                accion: 'pin_resetear',
                legajo: objetivo,
                admin_legajo: normalizarLegajo(sesion.legajo),
                usuario: emp.nombre,
                operacion: 'PIN_RESTABLECIDO'
            });
            if (resp.ok === false) throw new Error(resp.motivo || 'El servidor rechazó el restablecimiento.');

            emp.pin = '';
            borrarPinPendiente();
            renderAdminTabla($('adminBuscar').value);
            mostrarMensajeAdmin('Restablecimiento enviado. El PIN queda vacío en 1-2 minutos: la persona crea uno nuevo al ingresar.', false);
            confirmarPinEnRegistro(objetivo, '',
                '✅ PIN restablecido en el registro del almacén.',
                '⚠ El servidor aceptó el cambio, pero todavía no aparece en el registro. Revisá en 1-2 minutos.');
        } catch (e) {
            mostrarMensajeAdmin('No se pudo restablecer: ' + e.message, true);
        } finally {
            $('resetPinBtn').disabled = false;
        }
    }

    // =========================================================================
    // 13. INICIALIZACIÓN Y EVENTOS
    // =========================================================================
    const modeBadge = $('modeBadge');

    // Login
    $('loginForm').addEventListener('submit', async function (e) {
        e.preventDefault();
        if (pasoActual === 'legajo') await continuarConLegajo();
        else if (pasoActual === 'pin') await ingresarConPin();
        else if (pasoActual === 'crear') await crearPin();
    });
    $('volverLegajo').addEventListener('click', function () { empleadoActual = null; mostrarPaso('legajo'); });
    $('volverLegajo2').addEventListener('click', function () { empleadoActual = null; mostrarPaso('legajo'); });
    $('pinInput').addEventListener('input', function () { $('loginError').textContent = ''; });
    $('legajoInput').addEventListener('input', function () {
        $('loginError').textContent = '';
        $('legajoInput').value = $('legajoInput').value.replace(/[^0-9A-Za-z]/g, '');
    });
    ['pinNuevo', 'pinNuevo2'].forEach(function (id) {
        const el = $(id);
        el.addEventListener('input', function () {
            $('loginError').textContent = '';
            el.value = el.value.replace(/[^0-9]/g, '');
        });
    });

    function alternarVisibilidad(input, boton) {
        const visible = input.type === 'text';
        input.type = visible ? 'password' : 'text';
        boton.innerHTML = visible ? '<i class="fas fa-eye"></i>' : '<i class="fas fa-eye-slash"></i>';
        boton.setAttribute('aria-label', visible ? 'Mostrar PIN' : 'Ocultar PIN');
        input.focus();
    }
    $('pinToggle').addEventListener('click', function () { alternarVisibilidad($('pinInput'), this); });
    $('pinNuevoToggle').addEventListener('click', function () { alternarVisibilidad($('pinNuevo'), this); });

    $('cambiarUsuarioBtn').addEventListener('click', function () {
        if (confirm('¿Cerrar la sesión actual y identificarse con otro legajo?')) cerrarSesion('');
    });
    $('deviceChip').addEventListener('click', function () {
        renderDetalleDispositivo();
        $('deviceModal').style.display = 'flex';
    });
    $('closeDeviceBtn').addEventListener('click', function () { $('deviceModal').style.display = 'none'; });
    $('closeDeviceBtn2').addEventListener('click', function () { $('deviceModal').style.display = 'none'; });

    // Administración de PIN
    $('adminPinBtn').addEventListener('click', abrirAdmin);
    $('closeAdminBtn').addEventListener('click', function () { $('adminModal').style.display = 'none'; });
    $('closeAdminBtn2').addEventListener('click', function () { $('adminModal').style.display = 'none'; });
    $('adminBuscar').addEventListener('input', function (e) { renderAdminTabla(e.target.value); });
    $('adminRefreshBtn').addEventListener('click', async function () { cargaEmpleados = cargarEmpleadosDesdeRegistro(); await cargaEmpleados; renderAdminTabla($('adminBuscar').value); });
    $('resetPinBtn').addEventListener('click', function () { restablecerPin($('adminLegajoInput').value); });
    $('adminLegajoInput').addEventListener('input', function (e) {
        e.target.value = e.target.value.replace(/[^0-9A-Za-z]/g, '');
    });

    // Formulario
    $('addItemBtn').addEventListener('click', function () {
        if (!sesion) { abrirLogin('Identifícate con tu legajo para operar.'); return; }
        if (CONFIG.MAX_ITEMS > 0 && itemsContainer.children.length >= CONFIG.MAX_ITEMS) { showToast('Máximo ' + CONFIG.MAX_ITEMS + ' materiales por pedido.', true); return; }
        crearFilaItem();
        updateRemoveButtons();
        const filas = itemsContainer.querySelectorAll('.material-input');
        if (filas.length) filas[filas.length - 1].focus();
    });
    $('enviarPedidoBtn').addEventListener('click', procesarPedido);
    $('resetBtn').addEventListener('click', function () {
        if (!confirm('¿Seguro que desea limpiar el formulario?')) return;
        limpiarFormulario();
        $('fecha').value = fechaHoyLocal();
        itemsContainer.innerHTML = '';
        itemCount = 0;
        crearFilaItem();
        updateRemoveButtons();
    });

    codigoObra.addEventListener('input', function () { evaluarObra(); actualizarImputacion(); });
    codigoObra.addEventListener('blur', function () { evaluarObra(); actualizarImputacion(); });
    $('centroCosto').addEventListener('input', function (e) {
        e.target.value = e.target.value.replace(/[^0-9A-Za-z]/g, '').toUpperCase();
        actualizarImputacion();
    });
    $('cuenta').addEventListener('change', actualizarImputacion);
    $('usoCodigo').addEventListener('change', actualizarImputacion);
    $('centroCosto').addEventListener('input', actualizarImputacion);
    $('observacionesPedido').addEventListener('input', function () {
        const t = $('observacionesPedido').value.trim();
        const hint = $('observacionesHint');
        hint.className = 'obra-hint' + (t.length >= 3 ? ' ok' : (t ? ' error' : ''));
        hint.innerHTML = t.length >= 3
            ? '<i class="fas fa-circle-check"></i> Observaciones cargadas.'
            : '<i class="fas fa-circle-info"></i> Campo obligatorio (mínimo 3 caracteres).';
    });

    $('buscadorRecargar').addEventListener('click', function () {
        this.style.display = 'none';
        recargarMaestroDesdeRed().then(function () { renderEstadoBuscador(); });
    });

    // Mis pedidos
    $('verMisPedidosBtn').addEventListener('click', mostrarMisPedidos);
    $('closeMisPedidosBtn').addEventListener('click', function () { $('misPedidosModal').style.display = 'none'; });
    $('closeMisPedidosBtn2').addEventListener('click', function () { $('misPedidosModal').style.display = 'none'; });
    $('refreshMisPedidosBtn').addEventListener('click', mostrarMisPedidos);
    // Buscar es SÓLO volver a dibujar con el filtro: nunca hay que recalcular
    // ni recortar la lista acá. Antes se filtraba por sesion.legajo y se
    // perdían los pedidos de los demás: al administrador que veía los 6
    // pedidos, escribir una letra lo dejaba en 0, y al borrar la búsqueda la
    // lista ya no volvía. La lista que corresponde la fija mostrarMisPedidos().
    $('misPedidosBuscar').addEventListener('input', function (e) {
        misPedidosFiltro = e.target.value;
        const limpiar = $('misPedidosLimpiarBtn');
        if (limpiar) limpiar.hidden = !misPedidosFiltro;
        renderMisPedidos(misPedidosLista, pedidosVisiblesParaTodos());
    });
    // Escape con foco en el campo: borra la búsqueda sin cerrar la ventana.
    $('misPedidosBuscar').addEventListener('keydown', function (e) {
        if (e.key !== 'Escape' || !$('misPedidosBuscar').value) return;
        e.stopPropagation();
        limpiarBusquedaMisPedidos();
    });
    $('misPedidosLimpiarBtn').addEventListener('click', limpiarBusquedaMisPedidos);

    // Despacho (encargado de suministro + administradores)
    $('verDespachoBtn').addEventListener('click', mostrarDespacho);
    $('closeDespachoBtn').addEventListener('click', function () { $('despachoModal').style.display = 'none'; despachoActual = null; });
    $('closeDespachoBtn2').addEventListener('click', function () { $('despachoModal').style.display = 'none'; despachoActual = null; });
    $('refreshDespachoBtn').addEventListener('click', mostrarDespacho);
    $('despachoBuscar').addEventListener('input', function () { if (despachoActual) return; renderDespacho(); });
    $('despachoFiltro').addEventListener('change', function () { despachoActual = null; renderDespacho(); });

    // Remito
    $('closeRemitoBtn').addEventListener('click', function () { $('remitoModal').style.display = 'none'; });
    $('closeRemitoBtn2').addEventListener('click', function () { $('remitoModal').style.display = 'none'; });

    // Pedidos del almacén
    $('verPedidosBtn').addEventListener('click', mostrarPedidosAlmacen);
    $('closePedidosBtn').addEventListener('click', function () { $('pedidosModal').style.display = 'none'; });
    $('closePedidosBtn2').addEventListener('click', function () { $('pedidosModal').style.display = 'none'; });
    $('refreshPedidosBtn').addEventListener('click', mostrarPedidosAlmacen);
    $('pedidosBuscar').addEventListener('input', renderPedidosAlmacen);
    $('pedidosEstado').addEventListener('change', renderPedidosAlmacen);
    $('pedidosFecha').addEventListener('change', renderPedidosAlmacen);

    // Proyectos (PDF / Excel)
    if ($('verProyectosBtn')) $('verProyectosBtn').addEventListener('click', function () { abrirProyectos('buscar', false); });
    if ($('abrirProyectosBannerBtn')) $('abrirProyectosBannerBtn').addEventListener('click', function () { abrirProyectos('buscar', false); });
    if ($('cargarProyectoBannerBtn')) $('cargarProyectoBannerBtn').addEventListener('click', function () { proyectoCargaEstado = null; abrirProyectos('cargar', false); });
    if ($('closeProyectosBtn')) $('closeProyectosBtn').addEventListener('click', function () { $('proyectosModal').style.display = 'none'; });
    if ($('closeProyectosBtn2')) $('closeProyectosBtn2').addEventListener('click', function () { $('proyectosModal').style.display = 'none'; });
    if ($('refreshProyectosBtn')) $('refreshProyectosBtn').addEventListener('click', function () { abrirProyectos(proyectosTabActual, true); });
    if ($('proyectosTabs')) {
        $('proyectosTabs').querySelectorAll('[data-proy-tab]').forEach(function (btn) {
            btn.addEventListener('click', function () {
                const t = btn.dataset.proyTab;
                if (t === 'detalle' && !proyectoActivoId) return;
                if (t === 'cargar' && !(sesion && puedeCargarProyectos(sesion.legajo))) return;
                proyectosTabActual = t;
                renderVistaProyectosActual();
            });
        });
    }

    // Ayuda
    $('ayudaBtn').addEventListener('click', function () {
        $('ayudaModal').style.display = 'flex';
        iniciarConfiguradorBackend();
    });

    // Cierre de modales con Escape
    document.addEventListener('keydown', function (e) {
        if (e.key !== 'Escape') return;
        ['deviceModal', 'adminModal', 'misPedidosModal', 'pedidosModal', 'proyectosModal', 'receiptModal', 'ayudaModal', 'remitoModal', 'despachoModal'].forEach(function (id) {
            const el = $(id);
            if (el && el.style.display === 'flex') el.style.display = 'none';
        });
    });

    // =========================================================================
    // ARRANQUE
    // =========================================================================
    // 20. VERSIÓN DE LA PÁGINA: actualizarse solo cuando el sitio cambió
    // -------------------------------------------------------------------------
    // GitHub Pages sirve el index.html con "cache-control: max-age=600": el
    // navegador puede quedarse hasta diez minutos con la copia vieja, y mucho
    // más si la página quedó abierta en una pestaña.
    //
    // Acá se guarda con qué versión se cargó esta pestaña y cada dos minutos
    // (y al volver a la pestaña, y al enfocar la ventana) se pregunta si el
    // servidor tiene otra. Si tiene otra, la página SE RECARGA SOLA: lo que el
    // usuario ve es siempre lo último que se publicó, sin tener que acordarse
    // de Ctrl+F5.
    //
    // Para no bajar los 580 KB cada vez se pide sólo el principio del archivo
    // (Range), que es donde va el <meta app-version>. El servidor soporta 206.
    // Una marca en sessionStorage impide que una recarga se repita en bucle.
    // =========================================================================

    /** Versión de la copia que está en esta pestaña. '' = no se puede comparar. */
    let versionPropia = '';

    /** Si ya se avisó en esta pestaña, no se repite en cada revisión. */
    let avisoVersionMostrado = false;

    /** Copias anteriores a este mecanismo (sin la franja): se actualizan igual. */
    let rescateDeVersionHecho = false;

    /** La recarga automática por versión nueva se hace una sola vez por carga. */
    let recargaPorVersionHecha = false;

    function esVersionReal(v) {
        return typeof v === 'string' && v.length > 0 && v !== 'dev';
    }

    /** Saca la versión del HTML compilado (el <meta app-version> del <head>). */
    function extraerVersionDeHTML(texto) {
        if (typeof texto !== 'string') return '';
        const m = texto.match(/<meta\s+name="app-version"\s+content="([^"]+)"/i);
        return m ? m[1] : '';
    }

    /**
     * Versión que tiene el servidor ahora mismo.
     * Pide sólo los primeros 8 KB (HTTP Range), que es donde está el meta. Si
     * el servidor ignorara el rango y mandara el archivo entero, también anda.
     */
    async function descargarVersionPublicada() {
        const url = './index.html?ver=' + Date.now() + '-' + Math.random().toString(16).slice(2);
        const ctrl = new AbortController();
        const timer = setTimeout(function () { ctrl.abort(); }, 12000);
        try {
            const res = await fetch(url, {
                cache: 'no-cache',
                headers: { 'Range': 'bytes=0-8191' },
                signal: ctrl.signal
            });
            if (!res.ok) throw new Error('HTTP ' + res.status);
            const texto = await res.text();
            // Si el recorte dejó el meta a mitad, no sirve: se descarta el
            // último trozo en lugar de inventar una versión.
            const completo = res.status === 206 ? texto.slice(0, texto.lastIndexOf('>') + 1) : texto;
            return extraerVersionDeHTML(completo);
        } finally {
            clearTimeout(timer);
        }
    }

    function mostrarAvisoVersion() {
        const aviso = $('avisoVersion');
        if (!aviso) return;
        aviso.hidden = false;
        aviso.setAttribute('aria-hidden', 'false');
    }

    function ocultarAvisoVersion() {
        const aviso = $('avisoVersion');
        if (!aviso) return;
        aviso.hidden = true;
        aviso.setAttribute('aria-hidden', 'true');
    }

    async function revisarVersion() {
        if (!CONFIG.REVISAR_VERSION || avisoVersionMostrado || document.hidden) return;

        let enServidor = '';
        try {
            enServidor = await descargarVersionPublicada();
        } catch (e) {
            return; // sin red o el servidor no responde: se reintenta más adelante
        }
        if (!esVersionReal(enServidor)) return;

        // Si el servidor tiene la misma versión que esta pestaña, no hay nada
        // que avisar ni que rescatar. (La copia que no sabe su versión también
        // llega acá: se compara contra la que quedó grabada en el documento.)
        const propia = esVersionReal(versionPropia) ? versionPropia : versionDelDocumento();
        if (esVersionReal(propia) && enServidor === propia) return;

        // Hay versión nueva en el servidor: se recarga sola. Las copias
        // anteriores a este mecanismo (sin cartel) hacen lo mismo, pero con el
        // tope de una recarga por pestaña que evita cualquier bucle.
        if (!tieneCartelDeVersion()) {
            rescatarVersionVieja();
            return;
        }

        recargarPorVersionNueva();
    }

    /**
     * Recarga automática cuando el servidor tiene una versión más nueva.
     * Primero se muestra la franja («Actualizando la página…») para que el
     * usuario entienda qué pasa, y la recarga va en el siguiente turno para
     * que alcance a pintarse.
     */
    function recargarPorVersionNueva() {
        if (recargaPorVersionHecha) return;
        if (yaRecargoHacePoco()) return;
        recargaPorVersionHecha = true;
        marcarRecarga();
        pidiendoRecarga();
        mostrarAvisoVersion();
        setTimeout(function () {
            try {
                location.reload();
            } catch (e) {
                avisoVersionMostrado = false; // si no pudo, que quede el cartel
            }
        }, 900);
    }

    /** Deja la franja avisando que la página se está actualizando. */
    function pidiendoRecarga() {
        const texto = document.querySelector('#avisoVersion .aviso-version-texto');
        if (texto) {
            texto.innerHTML = '<strong>Actualizando la página…</strong> Hay una versión nueva, esperá un momento.';
        }
        const boton = $('avisoVersionBoton');
        if (boton) boton.hidden = true;
        const cerrar = $('avisoVersionCerrar');
        if (cerrar) cerrar.hidden = true;
    }

    /** El cartel existe en esta copia del HTML. */
    function tieneCartelDeVersion() {
        return !!$('avisoVersion');
    }

    /** La versión que quedó grabada en el documento que está en esta pestaña. */
    function versionDelDocumento() {
        const meta = document.querySelector('meta[name="app-version"]');
        return meta ? String(meta.getAttribute('content') || '') : '';
    }

    /**
     * La página que está abierta es anterior a este mecanismo: no tiene cartel,
     * así que no hay a quién avisarle. Se recarga una vez para que el usuario
     * quede en la versión nueva; si hay un pedido a medio llenar, no se toca.
     */
    function rescatarVersionVieja() {
        if (rescateDeVersionHecho) return;
        if (yaRecargoHacePoco()) return; // ya se recargó hace poco: no insiste
        rescateDeVersionHecho = true;
        marcarRecarga();
        location.reload();
    }

    /**
     * Marca de "ya me recargué por una versión nueva", por pestaña
     * (sessionStorage; en localStorage valdría para siempre).
     *
     * Es la red que impide un bucle si por algún motivo el servidor sigue
     * sirviendo la versión vieja después de recargar (un caché de más arriba en
     * el camino, por ejemplo). Después de dos minutos se vuelve a permitir, así
     * una página abierta todo el día se sigue actualizando.
     */
    function yaRecargoHacePoco() {
        try {
            const cuando = parseInt(sessionStorage.getItem(CONFIG.CLAVE_RESCATE_VERSION) || '0', 10);
            if (!cuando) return false;
            return (Date.now() - cuando) < 120000;
        } catch (e) { return false; }
    }

    function marcarRecarga() {
        try { sessionStorage.setItem(CONFIG.CLAVE_RESCATE_VERSION, String(Date.now())); } catch (e) { /* nada */ }
    }

    function prepararRevisionDeVersion() {
        if (!CONFIG.REVISAR_VERSION) return;

        // Con qué versión se cargó esta pestaña. Si el archivo no se compiló
        // (el build no lo reemplazó), o la página no es /index.html (por
        // ejemplo abierta desde el disco), no hay contra qué comparar.
        versionPropia = versionDelDocumento();

        const boton = $('avisoVersionBoton');
        if (boton) boton.addEventListener('click', function () { location.reload(); });

        const cerrar = $('avisoVersionCerrar');
        if (cerrar) cerrar.addEventListener('click', ocultarAvisoVersion);

        revisarVersion();
        setInterval(revisarVersion, CONFIG.MS_REVISION_VERSION);
        document.addEventListener('visibilitychange', function () {
            if (!document.hidden) revisarVersion();
        });
        window.addEventListener('focus', revisarVersion);
    }

    // =========================================================================
    $('fecha').value = fechaHoyLocal();
    $('loginDeviceId').textContent = DISPOSITIVO.id;
    $('loginDeviceFp').textContent = DISPOSITIVO.huellaCorta;
    $('deviceChipText').textContent = DISPOSITIVO.id + ' · ' + DISPOSITIVO.huellaCorta;
    crearFilaItem();
    updateRemoveButtons();
    evaluarObra();
    iniciarCombos();

    sesion = recuperarSesion();
    if (sesion) {
        aplicarSesionUI();
        $('loginModal').style.display = 'none';
    } else {
        aplicarBloqueoUI();
        abrirLogin('');
    }

    // Catálogos de cuentas y usos: se pueden ampliar desde cuentas_usos.xlsx del repo
    // (hojas "Cuentas" y "Usos"); si el archivo no existe, quedan los del código.
    cargarCatalogosDesdeRepo();

    // Maestro de materiales: índice instantáneo + actualización en segundo plano.
    inicializarIndice().then(function () { renderEstadoBuscador(); });

    // Aviso de versión nueva: GitHub Pages deja el HTML en caché hasta 10
    // minutos, así que la página misma controla si el sitio cambió.
    prepararRevisionDeVersion();

    // Legajos y PIN administrados desde la hoja "Empleados" del registro
    cargaEmpleados = cargarEmpleadosDesdeRegistro();
    cargaEmpleados.then(function () { if (sesion) aplicarSesionUI(); });
});
