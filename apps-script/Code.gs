/**
 * Pedido de Materiales · Almacén María Grande
 * Google Apps Script — BACKEND
 * ===========================================================================
 * Reemplazá el contenido de tu proyecto de Apps Script por este archivo y
 * volvé a implementar (Implementar → Administrar implementaciones → ✏️ →
 * Nueva versión). La URL /exec no cambia.
 *
 * Qué hace
 *   1) Recibe el POST de la aplicación (index.html).
 *   2) Acción "pedido" → manda mail a las 7 casillas fijas MÁS al empleado que
 *      cargó el pedido, y dispara la GitHub Action que lo escribe en
 *      Pedidos_Maria_Grande.xlsx (estado PENDIENTE).
 *   3) Acción "pedido_entregar" (encargado de suministro Leg. 11123 o
 *      administradores) → recibe el detalle entregado por línea con la causa
 *      de cada faltante. Manda el mail de entrega y dispara la Action, que
 *      actualiza el Excel y numera el remito.
 *   4) Acción "pedido_anular" → el creador (su propio pedido pendiente),
 *      los administradores y el encargado de suministro.
 *   5) Acción "pin_establecer" / "pin_resetear" → la Action escribe Empleados.
 *      El PIN nunca viaja en claro: se envía SAL + HASH SHA-256.
 *   6) Acción "login" (opcional) → valida legajo + PIN contra la hoja Empleados
 *      de la planilla de Google (SPREADSHEET_ID).
 *
 * CONFIGURACIÓN — completá las constantes y volvé a implementar.
 * ===========================================================================
 */

const GH_OWNER = 'LEAVERA77';
const GH_REPO = 'PedidosdematerialesMariaGrande';
const GH_TOKEN = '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';   // ← pegar acá el fine-grained PAT con "Contents: Read and write"
const SPREADSHEET_ID = '';   // opcional (respaldo + planes + login del lado del servidor)

const ADMIN_LEGAJOS = ['12684', '16088', '10246']; // mismos administradores que la app
const ENCARGADO_LEGAJOS = ['11123'];               // ECKERT, ENZO EMANUEL · encargado de suministro (prevalece y unifica)
const CARGA_PROYECTOS_SOLO_NUEVOS_LEGAJOS = ['10246']; // VERA, LEANDRO FEDERICO · solo agrega obras nuevas (por código)

/**
 * SUPERVISORES (solo consulta)
 * ---------------------------------------------------------------------------
 * Ven todos los pedidos y su estado, de cualquier usuario, pero NO despachan,
 * NO entregan, NO anulan y NO borran: puedenVerTodos_ los deja mirar, y las
 * acciones siguen pasando por puedeDespachar_ (que no los incluye).
 */
const SUPERVISOR_LEGAJOS = ['10486', '13871', '13870']; // GRIMALDI · ESTEBENET · GIMENEZ
const NOMBRE_ALMACEN = 'Almacén María Grande';

/**
 * MAILS POR LEGAJO
 * ---------------------------------------------------------------------------
 * A quién se le avisa cada movimiento:
 *   · PEDIDO NUEVO          → SOLO al almacenista (CASILLAS_ALMACEN).
 *   · ENTREGA / ANULACIÓN   → al solicitante del pedido y al almacenista
 *                             (+ los administradores, para la trazabilidad).
 * El solicitante no recibe copia de su propio pedido: el aviso va del
 * solicitante al almacén, en una sola dirección.
 *
 * Por privacidad, las casillas reales NO se guardan en el repositorio público:
 * se cargan en Propiedades del script (Script Properties) de Apps Script:
 *   · MAILS_POR_LEGAJO_JSON → '{"10246":"correo@ejemplo.com",...}'
 *   · CASILLAS_ALMACEN      → 'almacen@ejemplo.com'
 *   · CASILLAS_ADMIN        → 'admin1@ejemplo.com,admin2@ejemplo.com'
 * Si una propiedad no está definida, se usa como respaldo lo cargado abajo.
 */
const MAILS_POR_LEGAJO = {
  '10246': '',                        // VERA, LEANDRO FEDERICO      (admin)
  '10486': '',                        // GRIMALDI, GABRIEL
  '11123': '',                        // ECKERT, ENZO EMANUEL        (encargado de suministro)
  '11166': '',                        // OLGIATTI, DUILIO JOAQUIN
  '11188': '',                        // CIARROCA, ENZO SIMON
  '11339': '',                        // CESARIO, LEANDRO IVAN
  '11422': '',                        // CIARROCCA, MANUEL SANTIAGO
  '11440': '',                        // GRILLE, EMILIANO GABRIEL
  '12065': '',                        // NARVAEZ, RAUL JORGE
  '12318': '',                        // VALLE, ROBERTO OMAR
  '12320': '',                        // GOMEZ, ALEJANDRO DAVID
  '12322': '',                        // ALTAMIRANO, RODOLFO HERNAN
  '12323': '',                        // GOMEZ, GERARDO ISIDORO
  '12324': '',                        // RETAMAR, CARLOS HERNAN
  '12325': '',                        // NUÑEZ, HECTOR EDUARDO
  '12663': '',                        // MONZÓN, HUGO CESAR
  '12684': '',                        // MAIER, FERNANDO             (admin)
  '13810': '',                        // ISAAC, LEANDRO
  '13870': '',                        // GIMENEZ, ROSENDO EMANUEL
  '13871': '',                        // ESTEBENET, JONATHAN
  '16088': '',                        // MATEO, LUCAS JUAN MARCOS    (admin)
  '17902': '',                        // ALBARENQUE, FERNANDO
  '18286': '',                        // MIGNOLA, LUIS GABRIEL
  '18287': '',                        // FERNANDEZ, ARIEL ROBERTO FABIAN
  '18288': '',                        // BATTISTI, ELIAS IMANOL
  '18289': '',                        // VARELA, LUIS ALBERTO
  '18406': ''                         // LARA, DIEGO VALENTIN
};

/** A quién se le avisa SIEMPRE cada movimiento (administradores y encargado). */
/**
 * A QUIÉN LE LLEGA EL PEDIDO
 * ---------------------------------------------------------------------------
 * Solo al almacenista. El pedido va del solicitante al almacén: NO se copia a
 * los administradores ni al resto de la lista, para no llenar de correos a
 * gente que no tiene que despachar nada.
 */
/**
 * Nombre de cada legajo, para los mails cuando sólo llega el número.
 * Se arma con la misma lista de MAILS_POR_LEGAJO.
 */
const NOMBRES_POR_LEGAJO = {
  '10246': 'VERA, LEANDRO FEDERICO',
  '10486': 'GRIMALDI, GABRIEL',
  '11123': 'ECKERT, ENZO EMANUEL',
  '11166': 'OLGIATTI, DUILIO JOAQUIN',
  '11188': 'CIARROCA, ENZO SIMON',
  '11339': 'CESARIO, LEANDRO IVAN',
  '11422': 'CIARROCCA, MANUEL SANTIAGO',
  '11440': 'GRILLE, EMILIANO GABRIEL',
  '12065': 'NARVAEZ, RAUL JORGE',
  '12318': 'VALLE, ROBERTO OMAR',
  '12320': 'GOMEZ, ALEJANDRO DAVID',
  '12322': 'ALTAMIRANO, RODOLFO HERNAN',
  '12323': 'GOMEZ, GERARDO ISIDORO',
  '12324': 'RETAMAR, CARLOS HERNAN',
  '12325': 'NUÑEZ, HECTOR EDUARDO',
  '12663': 'MONZÓN, HUGO CESAR',
  '12684': 'MAIER, FERNANDO',
  '13810': 'ISAAC, LEANDRO',
  '13870': 'GIMENEZ, ROSENDO EMANUEL',
  '13871': 'ESTEBENET, JONATHAN',
  '16088': 'MATEO, LUCAS JUAN MARCOS',
  '17902': 'ALBARENQUE, FERNANDO',
  '18286': 'MIGNOLA, LUIS GABRIEL',
  '18287': 'FERNANDEZ, ARIEL ROBERTO FABIAN',
  '18288': 'BATTISTI, ELIAS IMANOL',
  '18289': 'VARELA, LUIS ALBERTO',
  '18406': 'LARA, DIEGO VALENTIN'
};

const CASILLAS_ALMACEN = [];

/** Se mantiene el nombre viejo apuntando al nuevo, por compatibilidad. */
const CASILLAS_FIJAS = CASILLAS_ALMACEN;

/** Solo los administradores (para los avisos de permiso). */
const CASILLAS_ADMIN = [];

var CACHE_CONFIG_MAILS_ = null;

/**
 * Lee las casillas reales desde Script Properties (si existen) y cae en
 * los arreglos/mapas locales vacíos para que nunca figuren en GitHub.
 */
function obtenerConfigMails_() {
  if (CACHE_CONFIG_MAILS_) return CACHE_CONFIG_MAILS_;
  var mapa = {};
  Object.keys(MAILS_POR_LEGAJO).forEach(function (k) {
    var v = String(MAILS_POR_LEGAJO[k] || '').trim().toUpperCase();
    if (v) mapa[norm_(k)] = v;
  });
  var almacen = CASILLAS_ALMACEN.map(function (m) { return String(m || '').trim().toUpperCase(); }).filter(Boolean);
  var admin = CASILLAS_ADMIN.map(function (m) { return String(m || '').trim().toUpperCase(); }).filter(Boolean);
  try {
    if (typeof PropertiesService !== 'undefined' && PropertiesService && PropertiesService.getScriptProperties) {
      var sp = PropertiesService.getScriptProperties();
      var rawMapa = sp.getProperty('MAILS_POR_LEGAJO_JSON');
      if (rawMapa) {
        var parsed = JSON.parse(rawMapa);
        if (parsed && typeof parsed === 'object') {
          Object.keys(parsed).forEach(function (k) {
            var v = String(parsed[k] || '').trim().toUpperCase();
            if (v) mapa[norm_(k)] = v;
          });
        }
      }
      var rawAlm = sp.getProperty('CASILLAS_ALMACEN');
      if (rawAlm) {
        almacen = String(rawAlm).split(/[;,\n]+/).map(function (m) { return m.trim().toUpperCase(); }).filter(Boolean);
      }
      var rawAdm = sp.getProperty('CASILLAS_ADMIN');
      if (rawAdm) {
        admin = String(rawAdm).split(/[;,\n]+/).map(function (m) { return m.trim().toUpperCase(); }).filter(Boolean);
      }
    }
  } catch (err) {
    Logger.log('Aviso leyendo Script Properties de mails: ' + err);
  }
  CACHE_CONFIG_MAILS_ = { mapa: mapa, almacen: almacen, admin: admin };
  return CACHE_CONFIG_MAILS_;
}

/**
 * PLANES OFICIALES DE IMPUTACIÓN
 * ---------------------------------------------------------------------------
 * La validación "dura" la hacen la app (planes embebidos) y la GitHub Action
 * (scripts/procesar_pedido.py, que lee los cuatro Excel del repositorio).
 * Acá sólo se controla el formato para no rechazar un pedido válido por tener
 * un plan desactualizado: si querés validar contra el plan completo, pegá los
 * códigos abajo o dejá que lo haga la Action.
 */
const CUENTAS = null;   // null = aceptar cualquier cuenta de 7 dígitos
const USOS = null;      // null = aceptar cualquier uso del plan (4-5 dígitos)

/**
 * POST de la aplicación.
 */
function doPost(e) {
  try {
    var datos = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var accion = String(datos.accion || '').toLowerCase();

    // --- 1. Validación de identidad (opcional, del lado del servidor) ---
    if (accion === 'login') {
      return json_(validarLogin_(datos.legajo, datos.pin));
    }

    // --- 2. Alta / restablecimiento de PIN ---
    if (accion === 'pin_establecer' || accion === 'pin_resetear') {
      if (!datos.legajo) return json_({ ok: false, motivo: 'falta_legajo' });
      if (accion === 'pin_resetear' && !esAdmin_(datos.admin_legajo)) {
        return json_({ ok: false, motivo: 'no_autorizado' });
      }
      var okPin = dispararGitHub_(datos);
      return json_({ ok: okPin, accion: accion, legajo: norm_(datos.legajo) });
    }

    // --- 2b. Carga / baja de proyectos (PDF / Excel) en el repositorio ---
    if (accion === 'proyecto_cargar') {
      return json_(cargarProyectoGitHub_(datos));
    }
    if (accion === 'proyecto_eliminar') {
      return json_(eliminarProyectoGitHub_(datos));
    }
    if (accion === 'proyecto_restaurar') {
      return json_(restaurarProyectoGitHub_(datos));
    }

    // --- 3. Entrega / anulación ---
    if (accion === 'pedido_entregar' || accion === 'pedido_anular') {
      var operador = norm_(datos.legajo || datos.admin_legajo);
      var legajoPedido = norm_(datos.legajo_pedido);
      // El CREADOR puede anular su propio pedido mientras esté pendiente.
      // Entregar sigue siendo solo del encargado y los administradores.
      var esCreador = (accion === 'pedido_anular') && !!legajoPedido && operador === legajoPedido;
      if (!esCreador && !puedeDespachar_(operador)) {
        return json_({ ok: false, motivo: 'no_autorizado' });
      }
      if (accion === 'pedido_anular' && !esCreador && !esAdmin_(operador)) {
        return json_({ ok: false, motivo: 'no_autorizado' });
      }
      // Solo el dueño puede anular un pedido ajeno si es administrador:
      // si no lo es y el pedido es de otro, se rechaza.
      if (accion === 'pedido_anular' && legajoPedido && !esCreador && !esAdmin_(operador)) {
        return json_({ ok: false, motivo: 'pedido_de_otro' });
      }
      if (!datos.nro_pedido) return json_({ ok: false, motivo: 'falta_numero_pedido' });

      var control = validarEntrega_(datos, accion);
      if (!control.ok) return json_(control);

      var okEstado = dispararGitHub_(datos);
      var estadoMailEstado = { enviado: false, para: [], error: '' };
      if (okEstado) {
        datos = completarDatosEntrega_(datos);
        try {
          estadoMailEstado = (accion === 'pedido_entregar')
            ? enviarMailEntrega_(datos)
            : enviarMailAnulacion_(datos);
        } catch (errMail) {
          estadoMailEstado = { enviado: false, para: [], error: String(errMail) };
          Logger.log('El pedido se registró pero el mail falló: ' + errMail);
        }
      }
      return json_({
        ok: okEstado,
        accion: accion,
        nro_pedido: datos.nro_pedido,
        remito: numeroRemito_(datos.nro_pedido),
        // Para que la pantalla pueda mostrar —y uno pueda verificar— a quién
        // le llegó el aviso de la aprobación.
        mail: estadoMailEstado,
        solicitante: {
          legajo: norm_(datos.legajo_pedido || datos.solicitante_legajo || ''),
          casilla: mailDeLegajo_(datos.legajo_pedido || datos.solicitante_legajo || ''),
          avisado: !!mailDeLegajo_(datos.legajo_pedido || datos.solicitante_legajo || '')
        }
      });
    }

    // --- 4. Pedido nuevo ---
    if (datos.imputacion_en_entrega && datos.proyecto_id && !datos.obra) {
      datos.obra = '00000000';
    }
    if (!datos.items || !datos.items.length || !datos.obra) {
      return json_({ ok: false, motivo: 'payload_invalido' });
    }
    var controlPedido = validarPedido_(datos);
    if (!controlPedido.ok) return json_(controlPedido);

    guardarRespaldo_(datos);          // copia de respaldo en la planilla (si está configurada)
    // Deja anotado quién pidió: es lo que permite avisarle cuando se apruebe,
    // aunque la pantalla de despacho no mande el legajo.
    registrarIndicePedido_(datos.nro_pedido, datos.legajo, datos.usuario);
    registrarMetaPedido_(datos);
    var okPedido = dispararGitHub_(datos);

    var estadoMail = { enviado: false, para: [], error: '' };
    if (okPedido) {
      try {
        estadoMail = enviarMailPedido_(datos);
      } catch (errMail2) {
        estadoMail = { enviado: false, para: [], error: String(errMail2) };
        Logger.log('El pedido se registró pero el mail falló: ' + errMail2);
      }
    }
    return json_({
      ok: okPedido,
      registrado: okPedido,
      nro_pedido: datos.nro_pedido || '',
      mail: estadoMail
    });
  } catch (err) {
    return json_({ ok: false, motivo: 'error', detalle: String(err) });
  }
}

/**
 * GET con ?planes=1 → devuelve los cuatro planes oficiales (cuentas, centros,
 * usos y ubicaciones) leídos de la planilla de Google, para poder cargarlos en
 * la app sin regenerar el build. Las hojas se llaman igual que los planes:
 *   "Cuentas", "Centros de costo", "Usos", "Ubicaciones"
 * Si no están, devuelve {ok:false, motivo:'sin_planes'}.
 */
function doGetConPlanes_() {
  if (!SPREADSHEET_ID) {
    return { ok: false, motivo: 'sin_planilla' };
  }
  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var hojas = { cuentas: 'Cuentas', centros: 'Centros de costo', usos: 'Usos', ubicaciones: 'Ubicaciones' };
  var salida = { ok: true };
  Object.keys(hojas).forEach(function (clave) {
    var hoja = ss.getSheetByName(hojas[clave]);
    if (!hoja) { salida[clave] = []; return; }
    var filas = hoja.getDataRange().getValues();
    var lista = [];
    for (var i = 1; i < filas.length; i++) {
      var codigo = norm_(filas[i][0]);
      var nombre = String(filas[i][1] || '').trim();
      if (codigo && nombre) lista.push({ codigo: codigo, nombre: nombre });
    }
    salida[clave] = lista;
  });
  return salida;
}

/**
 * GET: permite usar el Web App como "ping" y muestra si está configurado.
 */
function doGet(e) {
  if (e && e.parameter && String(e.parameter.planes) === '1') {
    return json_(doGetConPlanes_());
  }
  if (e && e.parameter && String(e.parameter.proyectos) === '1') {
    return json_(leerIndiceProyectosGitHub_());
  }
  /* Diagnóstico de mails:  .../exec?mailtest=10486
     Manda un mail de prueba y devuelve el resultado exacto de MailApp.
     Se abre en el navegador: así se ve si Gmail está bloqueando el envío. */
  if (e && e.parameter && e.parameter.mailtest) {
    var legajoPrueba = norm_(e.parameter.mailtest);
    // El diagnóstico muestra exactamente lo mismo que un pedido real:
    // una sola casilla, la del almacenista.
    var paraPrueba = destinatarios_([legajoPrueba], 'pedido');
    var resultado = enviarMail_(
      'PRUEBA DE ENVÍO · Pedido de Materiales',
      'Mail de prueba del Almacén María Grande.' + '\n\n' +
      'Legajo de prueba: ' + legajoPrueba + '\n' +
      'Mail de ese legajo: ' + (mailDeLegajo_(legajoPrueba) || '(sin casilla configurada)') + '\n' +
      'Destinatarios: ' + paraPrueba.join(', ') + '\n\n' +
      'Si recibís este mail, el envío en general funciona.\n' +
      'Si este llegó pero los otros no, el problema es del filtro del destinatario.',
      paraPrueba);
    // Simulación de una ENTREGA (la aprobación del almacenista): acá SÍ tiene
    // que estar el solicitante. Sirve para confirmar, sin despachar nada, que
    // Fernando Maier recibiría el aviso de su propio pedido aprobado.
    var simulado = { nro_pedido: String((e.parameter && e.parameter.pedido) || ''), legajo: '11123',
                     legajo_pedido: legajoPrueba, solicitante_legajo: legajoPrueba };
    var paraEntrega = destinatarios_(legajosDelPedido_(simulado), 'entrega');
    return json_({
      ok: resultado.enviado,
      legajo: legajoPrueba,
      mail_del_legajo: mailDeLegajo_(legajoPrueba) || '(sin casilla configurada)',
      destinatarios: paraPrueba,
      destinatarios_entrega: paraEntrega,
      el_solicitante_recibe_entrega: paraEntrega.indexOf(mailDeLegajo_(legajoPrueba)) >= 0 ||
                                     !mailDeLegajo_(legajoPrueba),
      error: resultado.error,
      ejecuta_como: (function () {
        try { return Session.getEffectiveUser().getEmail() || '(anonimo)'; }
        catch (x) { return 'no se pudo leer'; }
      })(),
      cuota_restante: (function () {
        try { return MailApp.getRemainingDailyQuota(); } catch (x) { return 'no disponible'; }
      })()
    });
  }
  var cfgMails = obtenerConfigMails_();
  return json_({
    ok: true,
    servicio: 'Pedido de Materiales - Almacén María Grande',
    version: '2.11',
    configurado: !!GH_TOKEN,
    encargado_suministro: ENCARGADO_LEGAJOS.join(','),
    cargadores_proyectos: ENCARGADO_LEGAJOS.concat(CARGA_PROYECTOS_SOLO_NUEVOS_LEGAJOS).join(','),
    supervisores: SUPERVISOR_LEGAJOS.join(','),
    mails_configurados: Object.keys(cfgMails.mapa).length,
    destinatarios_pedido_cantidad: cfgMails.almacen.length,
    destinatarios_admin_cantidad: cfgMails.admin.length,
    cuota_mails_restante: (function () {
      try { return MailApp.getRemainingDailyQuota(); } catch (x) { return 'no disponible'; }
    })(),
    repo: GH_OWNER + '/' + GH_REPO
  });
}

/* =========================================================================
 * VALIDACIONES DEL SERVIDOR
 * ========================================================================= */

function esAdmin_(legajo) {
  return ADMIN_LEGAJOS.indexOf(norm_(legajo)) >= 0;
}

/** Consulta: ve todo, no opera nada. */
function esSupervisor_(legajo) {
  return SUPERVISOR_LEGAJOS.indexOf(norm_(legajo)) >= 0;
}

/** Quién puede ver los pedidos de cualquier usuario (operadores + supervisores). */
function puedeVerTodos_(legajo) {
  return puedeDespachar_(legajo) || esSupervisor_(legajo);
}

function esEncargado_(legajo) {
  return ENCARGADO_LEGAJOS.indexOf(norm_(legajo)) >= 0;
}

function esCargaSoloNuevos_(legajo) {
  var l = norm_(legajo);
  return CARGA_PROYECTOS_SOLO_NUEVOS_LEGAJOS.indexOf(l) >= 0 && !esEncargado_(l);
}

/** Solo Enzo Eckert (11123, prevalece y unifica) y Leandro Vera (10246, solo agrega nuevos) pueden cargar PDFs/Excel. */
function puedeCargarProyectos_(legajo) {
  return esEncargado_(legajo) || esCargaSoloNuevos_(legajo);
}

function esProyectoDeEncargado_(p) {
  if (!p || typeof p !== 'object') return false;
  return !!(p.cargado_por_encargado || esEncargado_(p.subido_legajo));
}

function puedeDespachar_(legajo) {
  var l = norm_(legajo);
  return ADMIN_LEGAJOS.indexOf(l) >= 0 || ENCARGADO_LEGAJOS.indexOf(l) >= 0;
}

/**
 * Imputación de 5 bloques:
 *   1-E-(cuenta)-(centro de costo)-(localización)-(uso)-(código)
 * Ej.: 1-E-1555111-0642-3320-3401-26P01M01
 */
function imputacion_(cuenta, centro, ubicacion, uso, obra) {
  var c = String(cuenta || '').replace(/[^0-9]/g, '');
  var cc = String(centro || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
  var ub = String(ubicacion || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
  var u = String(uso || '').replace(/[^0-9]/g, '');
  var o = norm_(obra).slice(0, 8);
  if (!c || !cc || !ub || !u || !o) return '';
  return '1-E-' + c + '-' + cc + '-' + ub + '-' + u + '-' + o;
}

function imputacionVisible_(datos) {
  if (!datos) return '';
  var completa = imputacion_(datos.cuenta, datos.centro_costo || datos.centroCosto,
                             datos.ubicacion || datos.localizacion, datos.uso || datos.uso_codigo, datos.obra);
  if (completa) return completa;
  if (datos.imputacion) return String(datos.imputacion);
  var c = String(datos.cuenta || '').replace(/[^0-9]/g, '');
  var cc = String(datos.centro_costo || datos.centroCosto || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
  var ub = String(datos.ubicacion || datos.localizacion || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
  var u = String(datos.uso || datos.uso_codigo || '').replace(/[^0-9]/g, '');
  var o = norm_(datos.obra).slice(0, 8);
  if (datos.imputacion_en_entrega) {
    return '1-E-' + (c || 'PENDIENTE') + '-' + (cc || 'PENDIENTE') + '-' + (ub || 'PENDIENTE') + '-' + (u || 'PENDIENTE') + '-' + (o || '00000000');
  }
  if (datos.uso_en_entrega && c && cc && ub && o) {
    return '1-E-' + c + '-' + cc + '-' + ub + '-PENDIENTE-' + o;
  }
  return '';
}

function validarPedido_(datos) {
  var impEnEntrega = !!(datos.imputacion_en_entrega && datos.proyecto_id);
  var usoEnEntrega = impEnEntrega || !!(datos.uso_en_entrega && datos.proyecto_id);

  var obra = norm_(datos.obra).slice(0, 8);
  if (!obra && impEnEntrega) obra = '00000000';
  if (!/^[0-9A-Z]{8}$/.test(obra)) {
    return { ok: false, motivo: 'codigo_obra_invalido' };
  }
  var cuenta = String(datos.cuenta || '').replace(/[^0-9]/g, '');
  if (cuenta) {
    if (!/^[0-9]{7}$/.test(cuenta)) return { ok: false, motivo: 'cuenta_invalida' };
    if (CUENTAS && !CUENTAS[cuenta]) return { ok: false, motivo: 'cuenta_invalida' };
  } else if (!impEnEntrega) {
    return { ok: false, motivo: 'cuenta_invalida' };
  }

  var centro = String(datos.centro_costo || datos.centroCosto || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
  if (centro) {
    if (!/^[0-9A-Z]{4}$/.test(centro)) return { ok: false, motivo: 'centro_costo_invalido' };
  } else if (!impEnEntrega) {
    return { ok: false, motivo: 'centro_costo_invalido' };
  }

  var ubicacion = String(datos.ubicacion || datos.localizacion || '')
    .replace(/[^0-9A-Za-z]/g, '').toUpperCase();
  if (ubicacion) {
    if (!/^[0-9A-Z]{4}$/.test(ubicacion)) return { ok: false, motivo: 'ubicacion_invalida' };
  } else if (!impEnEntrega) {
    return { ok: false, motivo: 'ubicacion_invalida' };
  }

  var uso = String(datos.uso || datos.uso_codigo || '').replace(/[^0-9]/g, '');
  if (uso) {
    if (!/^[0-9]{4,5}$/.test(uso)) return { ok: false, motivo: 'uso_invalido' };
    if (USOS && !USOS[uso]) return { ok: false, motivo: 'uso_invalido' };
  } else if (!usoEnEntrega) {
    return { ok: false, motivo: 'uso_invalido' };
  }

  var obs = String(datos.observaciones || '').replace(/\s+/g, ' ').trim();
  if (obs.length < 3) return { ok: false, motivo: 'observaciones_invalidas' };
  return { ok: true };
}

function validarEntrega_(datos, accion) {
  var obs = String(datos.observaciones || '').replace(/\s+/g, ' ').trim();
  // Al anular, el motivo es opcional: el creador puede borrar su pedido sin
  // escribir nada. Si escribe, queda guardado en las observaciones.
  if (accion === 'pedido_anular') return { ok: true };
  if (obs.length < 3) return { ok: false, motivo: 'observaciones_invalidas' };

  var meta = datos.nro_pedido ? leerMetaPedido_(datos.nro_pedido) : {};
  var cuenta = String(datos.cuenta || '').replace(/[^0-9]/g, '');
  var centro = String(datos.centro_costo || datos.centroCosto || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
  var ubicacion = String(datos.ubicacion || datos.localizacion || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
  var obra = norm_(datos.obra).slice(0, 8);
  var uso = String(datos.uso || datos.uso_codigo || '').replace(/[^0-9]/g, '');

  var requiereImp = !!datos.imputacion_en_entrega || !!(meta && meta.imputacion_en_entrega && (!meta.cuenta || !meta.centro_costo || !meta.ubicacion));
  var requiereUso = requiereImp || !!datos.uso_en_entrega || !!(meta && meta.uso_en_entrega && !meta.uso);

  if (requiereImp) {
    if (!cuenta) return { ok: false, motivo: 'cuenta_obligatoria' };
    if (!centro) return { ok: false, motivo: 'centro_costo_obligatorio' };
    if (!ubicacion) return { ok: false, motivo: 'ubicacion_obligatoria' };
  }
  if (cuenta && (!/^[0-9]{7}$/.test(cuenta) || (CUENTAS && !CUENTAS[cuenta]))) {
    return { ok: false, motivo: 'cuenta_invalida' };
  }
  if (centro && !/^[0-9A-Z]{4}$/.test(centro)) {
    return { ok: false, motivo: 'centro_costo_invalido' };
  }
  if (ubicacion && !/^[0-9A-Z]{4}$/.test(ubicacion)) {
    return { ok: false, motivo: 'ubicacion_invalida' };
  }
  if (obra && !/^[0-9A-Z]{8}$/.test(obra)) {
    return { ok: false, motivo: 'codigo_obra_invalido' };
  }
  if (uso) {
    if (!/^[0-9]{4,5}$/.test(uso)) return { ok: false, motivo: 'uso_invalido' };
    if (USOS && !USOS[uso]) return { ok: false, motivo: 'uso_invalido' };
  }

  var items = datos.items || [];
  if (!items.length) return { ok: false, motivo: 'sin_items' };
  var alguno = false;
  var todosConUso = true;
  for (var i = 0; i < items.length; i++) {
    var it = items[i] || {};
    var cant = Number(String(it.cantidad === undefined ? '' : it.cantidad).replace(',', '.'));
    if (!(cant >= 0)) return { ok: false, motivo: 'cantidad_invalida' };
    if (cant > 0) {
      alguno = true;
      var uIt = String(it.uso || it.uso_codigo || '').replace(/[^0-9]/g, '');
      if (uIt) {
        if (!/^[0-9]{4,5}$/.test(uIt) || (USOS && !USOS[uIt])) {
          return { ok: false, motivo: 'uso_invalido' };
        }
      } else {
        todosConUso = false;
      }
    }
    var causa = String(it.causa || '').replace(/\s+/g, ' ').trim();
    if (cant > 0 && it.completo === false && causa.length < 3) {
      return { ok: false, motivo: 'causa_obligatoria' };
    }
  }
  if (!alguno) return { ok: false, motivo: 'entrega_vacia' };
  if (requiereUso && !uso && !todosConUso) {
    return { ok: false, motivo: 'uso_obligatorio' };
  }
  return { ok: true };
}

/* =========================================================================
 * MAILS
 * ========================================================================= */

/**
 * "MAIER, FERNANDO · Leg. 12684": el nombre del solicitante a partir de lo que
 * haya en el payload. Si sólo vino el legajo, se busca el nombre en LEGAJOS.
 */
function nombreSolicitante_(datos) {
  var legajo = norm_(datos.legajo_pedido || datos.solicitante_legajo || '');
  var crudo = String(datos.usuario_pedido === undefined || datos.usuario_pedido === null ? '' : datos.usuario_pedido).trim();
  if (crudo && crudo.toLowerCase() !== 'undefined') {
    // ya viene con nombre: se le agrega el legajo si le falta
    var texto = crudo;
    if (legajo && texto.indexOf(legajo) < 0) return texto + ' · Leg. ' + legajo;
    return texto;
  }
  if (!legajo) return '(sin identificar)';
  var nombre = NOMBRES_POR_LEGAJO[legajo] || '';
  return (nombre ? nombre + ' · Leg. ' + legajo : 'Leg. ' + legajo);
}

/**
 * Completa el payload de una entrega/anulación con los datos del pedido que
 * la pantalla no envía. No pisa nada de lo que ya venga.
 */
function completarDatosEntrega_(datos) {
  if (!datos) return datos;
  var p = (datos.nro_pedido ? datosDelPedido_(datos.nro_pedido) : {}) || {};
  var meta = (datos.nro_pedido ? leerMetaPedido_(datos.nro_pedido) : {}) || {};
  if (!datos.legajo_pedido && !datos.solicitante_legajo) {
    var delIndice = buscarSolicitante_(datos.nro_pedido);
    if (delIndice) datos.legajo_pedido = delIndice;
  }
  if (!datos.legajo_pedido && !datos.solicitante_legajo && p.legajo) {
    datos.legajo_pedido = p.legajo;
  }
  if (!datos.usuario_pedido && p.empleado) {
    datos.usuario_pedido = p.empleado + (p.legajo ? ' · Leg. ' + p.legajo : '');
  }
  if (!datos.obra) datos.obra = p.obra || meta.obra || '';
  if (!datos.cuenta) datos.cuenta = p.cuenta || meta.cuenta || '';
  if (!datos.centro_costo) datos.centro_costo = p.centro_costo || meta.centro_costo || '';
  if (!datos.ubicacion) datos.ubicacion = p.ubicacion || meta.ubicacion || '';
  if (!datos.uso) datos.uso = p.uso || meta.uso || '';
  if (!datos.proyecto_id) datos.proyecto_id = meta.proyecto_id || p.proyecto_id || '';
  if (!datos.proyecto_codigo && meta.proyecto_codigo) datos.proyecto_codigo = meta.proyecto_codigo;
  if (!datos.proyecto_requerimiento && meta.proyecto_requerimiento) datos.proyecto_requerimiento = meta.proyecto_requerimiento;
  if (!datos.proyecto_referencia) datos.proyecto_referencia = meta.proyecto_referencia || p.proyecto_referencia || '';
  if (!datos.observaciones_pedido) datos.observaciones_pedido = p.observaciones || meta.observaciones || '';
  var impNueva = imputacion_(datos.cuenta, datos.centro_costo, datos.ubicacion, datos.uso, datos.obra);
  if (impNueva) datos.imputacion = impNueva;
  else if (!datos.imputacion) datos.imputacion = p.imputacion || '';
  if (meta && meta.proyecto_id && datos.nro_pedido) {
    var ctaM = String(datos.cuenta || '').replace(/[^0-9]/g, '');
    var ccM = String(datos.centro_costo || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
    var ubM = String(datos.ubicacion || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
    var obM = norm_(datos.obra).slice(0, 8);
    var usoM = String(datos.uso || '').replace(/[^0-9]/g, '');
    if (ctaM !== (meta.cuenta || '') || ccM !== (meta.centro_costo || '') || ubM !== (meta.ubicacion || '') || obM !== (meta.obra || '') || usoM !== (meta.uso || '')) {
      try {
        if (ctaM) meta.cuenta = ctaM;
        if (ccM) meta.centro_costo = ccM;
        if (ubM) meta.ubicacion = ubM;
        if (obM) meta.obra = obM;
        if (usoM) meta.uso = usoM;
        PropertiesService.getScriptProperties()
          .setProperty('pedido_meta_' + String(datos.nro_pedido).trim().toUpperCase(), JSON.stringify(meta));
      } catch (e) {}
    }
  }
  return datos;
}

/**
 * Datos del pedido (obra, imputación, solicitante) leídos de la planilla.
 * La pantalla de despacho manda items + observaciones, pero NO la obra ni la
 * imputación: sin esto el mail de entrega salía con "Obra:" e "Imputación:"
 * vacías. Devuelve {} si no hay planilla o si el pedido no aparece.
 */
function datosDelPedido_(nroPedido) {
  var vacio = {};
  try {
    var hoja = hojaDePedidos_();
    if (!hoja || !nroPedido) return vacio;
    var datos = hoja.getDataRange().getValues();
    if (datos.length < 2) return vacio;
    var cab = datos[0].map(function (c) { return String(c).toUpperCase().trim(); });
    var col = function (nombre) {
      for (var i = 0; i < cab.length; i++) {
        if (cab[i] === nombre) return i;
      }
      return -1;
    };
    var cNro = -1;
    for (var j = 0; j < cab.length; j++) {
      if (cNro < 0 && cab[j].indexOf('PEDIDO') >= 0) cNro = j;
    }
    if (cNro < 0) return vacio;
    var cLeg = col('LEGAJO'), cEmp = col('EMPLEADO'), cObra = col('CÓDIGO DE OBRA'),
        cImp = col('IMPUTACIÓN'), cObs = col('OBSERVACIONES'),
        cCta = col('CUENTA'), cCc = col('CENTRO DE COSTO'),
        cLoc = col('LOCALIZACIÓN'), cUso = col('USO'),
        cPid = col('PROYECTO_ID'), cPref = col('REFERENCIA_PROYECTO');
    var buscado = String(nroPedido).trim().toUpperCase();
    for (var f = datos.length - 1; f >= 1; f--) {
      if (String(datos[f][cNro]).trim().toUpperCase() !== buscado) continue;
      var v = function (i) { return i >= 0 ? String(datos[f][i] === null || datos[f][i] === undefined ? '' : datos[f][i]).trim() : ''; };
      return {
        legajo: norm_(v(cLeg)),
        empleado: v(cEmp),
        obra: v(cObra),
        imputacion: v(cImp),
        observaciones: v(cObs),
        cuenta: v(cCta),
        centro_costo: v(cCc),
        ubicacion: v(cLoc),
        uso: v(cUso),
        proyecto_id: v(cPid),
        proyecto_referencia: v(cPref)
      };
    }
  } catch (e) {
    Logger.log('No se pudieron leer los datos del pedido: ' + e);
  }
  return vacio;
}

/** Hoja "Pedidos" de la planilla de respaldo, o null si no está configurada. */
function hojaDePedidos_() {
  if (!SPREADSHEET_ID) return null;
  var libro = SpreadsheetApp.openById(SPREADSHEET_ID);
  if (!libro) return null;
  var hoja = libro.getSheetByName('Pedidos');
  return hoja || libro.getSheets()[0];
}

function nombreCuenta_(codigo) {
  return (CUENTAS && CUENTAS[String(codigo || '').replace(/[^0-9]/g, '')]) || '';
}

function nombreUso_(codigo) {
  return (USOS && USOS[String(codigo || '').replace(/[^0-9]/g, '')]) || '';
}

/**
 * A qué casillas se manda cada aviso: SIEMPRE a las fijas y además al mail del
 * empleado que corresponde (por legajo). Sin repetidos.
 */
/**
 * Destinatarios según el tipo de aviso.
 *
 *   'pedido'    → solo el almacenista (el pedido va del solicitante al almacén)
 *   'entrega'   → el solicitante del pedido + el almacenista
 *   'anulacion' → el solicitante + el almacenista + los administradores
 *
 * El solicitante NUNCA recibe copia de su propio pedido.
 */
function destinatarios_(legajos, tipo) {
  var cfg = obtenerConfigMails_();
  var clase = String(tipo || 'pedido');
  var lista = [];

  if (clase === 'pedido') {
    lista = cfg.almacen.slice();
  } else {
    // el solicitante primero: es a quien le interesa saber que se despachó
    (legajos || []).forEach(function (legajo) {
      var mail = mailDeLegajo_(legajo);
      if (mail) lista.push(mail);
    });
    lista = lista.concat(cfg.almacen);
    if (clase === 'anulacion') lista = lista.concat(cfg.admin);
  }

  var vistos = {};
  return lista.filter(function (m) {
    var clave = String(m).toUpperCase().trim();
    if (!clave || vistos[clave]) return false;
    vistos[clave] = true;
    return true;
  });
}

/** Compatibilidad: lista combinada (solicitante + almacenista + admin). */
function destinatariosTodos_(legajos) {
  return destinatarios_(legajos, 'anulacion');
}

function mailDeLegajo_(legajo) {
  var l = norm_(legajo);
  var mapa = obtenerConfigMails_().mapa;
  return l && mapa[l] ? String(mapa[l]).toUpperCase().trim() : '';
}

/**
 * Junta los legajos de un pedido y de su despacho para saber a quién avisar.
 *
 * El SOLICITANTE va primero: si el navegador no manda legajo_pedido, se usa
 * solicitante_legajo; y si tampoco viene, se busca el legajo en la planilla
 * por número de pedido (buscarSolicitante_). Antes, cuando faltaban los dos,
 * la entrega salía sólo al almacenista y el solicitante NUNCA recibía aviso.
 */
function legajosDelPedido_(datos) {
  var lista = [datos.legajo_pedido, datos.solicitante_legajo]
    .map(norm_)
    .filter(function (l) { return !!l; });
  if (!lista.length && datos.nro_pedido) {
    var enPlanilla = buscarSolicitante_(datos.nro_pedido);
    if (enPlanilla) lista.push(enPlanilla);
  }
  // el que ejecuta la operación (almacenista/admin) va al final
  lista.push(norm_(datos.legajo));
  var vistos = {};
  return lista.filter(function (l) {
    if (!l || vistos[l]) return false;
    vistos[l] = true;
    return true;
  });
}

/**
 * Legajo del solicitante.
 *
 * Primero busca en el ÍNDICE del script (PropertiesService): al crear cada
 * pedido se anota "quién lo pidió". Es el único almacén que funciona siempre,
 * porque la planilla de respaldo (SPREADSHEET_ID) es opcional y con el sistema
 * andando en GitHub Actions puede estar vacía.
 *
 * Devuelve '' si no lo encuentra por ningún lado.
 */
function buscarSolicitante_(nroPedido) {
  var nro = String(nroPedido || '').trim().toUpperCase();
  if (!nro) return '';
  try {
    var guardado = PropertiesService.getScriptProperties().getProperty('pedido_' + nro);
    if (guardado) {
      var partes = String(guardado).split('|');
      if (partes[0]) return norm_(partes[0]);
    }
  } catch (e) {
    Logger.log('No se pudo leer el índice de pedidos: ' + e);
  }
  return buscarSolicitanteEnPlanilla_(nro);
}

/** Anota en el índice quién pidió cada pedido. Se llama al crear el pedido. */
function registrarIndicePedido_(nroPedido, legajo, empleado) {
  var nro = String(nroPedido || '').trim().toUpperCase();
  var leg = norm_(legajo);
  if (!nro || !leg) return;
  try {
    PropertiesService.getScriptProperties()
      .setProperty('pedido_' + nro, leg + '|' + String(empleado || ''));
  } catch (e) {
    Logger.log('No se pudo anotar el pedido en el índice: ' + e);
  }
}

/** Guarda en clave aparte obra, observaciones y metadata de proyecto/imputación del pedido.
 *  Permite reconstruir siempre el asunto y los datos del pedido al entregar o anular. */
function registrarMetaPedido_(datos) {
  if (!datos || !datos.nro_pedido) return;
  var nro = String(datos.nro_pedido).trim().toUpperCase();
  try {
    var meta = {
      obra: norm_(datos.obra).slice(0, 8),
      cuenta: String(datos.cuenta || '').replace(/[^0-9]/g, ''),
      centro_costo: String(datos.centro_costo || datos.centroCosto || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase(),
      ubicacion: String(datos.ubicacion || datos.localizacion || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase(),
      uso: String(datos.uso || datos.uso_codigo || '').replace(/[^0-9]/g, ''),
      proyecto_id: String(datos.proyecto_id || '').slice(0, 120),
      proyecto_codigo: norm_(datos.proyecto_codigo || '').slice(0, 16),
      proyecto_requerimiento: String(datos.proyecto_requerimiento || '').trim().slice(0, 60),
      proyecto_referencia: String(datos.proyecto_referencia || '').slice(0, 200),
      observaciones: limpiarTextoAsunto_(datos.observaciones, 200),
      uso_en_entrega: !!datos.uso_en_entrega,
      imputacion_en_entrega: !!datos.imputacion_en_entrega
    };
    PropertiesService.getScriptProperties()
      .setProperty('pedido_meta_' + nro, JSON.stringify(meta));
  } catch (e) {
    Logger.log('No se pudo guardar la metadata del proyecto: ' + e);
  }
}

function leerMetaPedido_(nroPedido) {
  var nro = String(nroPedido || '').trim().toUpperCase();
  if (!nro) return {};
  try {
    var crudo = PropertiesService.getScriptProperties().getProperty('pedido_meta_' + nro);
    return crudo ? JSON.parse(crudo) : {};
  } catch (e) {
    return {};
  }
}

/** Igual que antes: lee el legajo de la planilla de respaldo, si existe. */
function buscarSolicitanteEnPlanilla_(nroPedido) {
  try {
    var hoja = hojaDePedidos_();
    if (!hoja) return '';
    var datos = hoja.getDataRange().getValues();
    if (!datos.length) return '';
    var cab = datos[0].map(function (c) { return String(c).toUpperCase().trim(); });
    var colNro = -1, colLeg = -1;
    for (var i = 0; i < cab.length; i++) {
      if (colNro < 0 && cab[i].indexOf('PEDIDO') >= 0) colNro = i;
      if (colLeg < 0 && (cab[i] === 'LEGAJO' || cab[i].indexOf('LEGAJO') === 0)) colLeg = i;
    }
    if (colNro < 0 || colLeg < 0) return '';
    var buscado = String(nroPedido).trim().toUpperCase();
    for (var f = datos.length - 1; f >= 1; f--) {
      if (String(datos[f][colNro]).trim().toUpperCase() === buscado) {
        return norm_(datos[f][colLeg]);
      }
    }
  } catch (e) {
    Logger.log('No se pudo leer el solicitante de la planilla: ' + e);
  }
  return '';
}

/**
 * EJECUTAR UNA VEZ A MANO desde el editor de Apps Script.
 *
 *   1. Arriba, en el desplegable de funciones, elegir "autorizarMails"
 *   2. Tocar el triangulito ▶ Ejecutar
 *   3. Google muestra "Se necesita autorización" -> Revisar permisos
 *      -> elegir la cuenta -> "Configuracion avanzada" -> "Ir a (no seguro)"
 *      -> Permitir
 *
 * Eso da de alta el permiso script.send_mail, que es el que falta cuando
 * aparece: "No tienes permiso para llamar a MailApp.sendEmail".
 *
 * DESPUES hay que publicar una NUEVA VERSION para que la web /exec tambien
 * quede con el permiso.
 */
function autorizarMails() {
  var destino = obtenerConfigMails_().almacen[0];
  if (!destino) throw new Error('Configurá CASILLAS_ALMACEN en Script Properties primero.');
  MailApp.sendEmail(destino, 'Almacen Maria Grande - permiso de envio habilitado',
      'Si recibis este mail, el script ya tiene permiso para enviar correos.' +
      '\n\nCuota diaria disponible: ' + MailApp.getRemainingDailyQuota() + ' mails.');
  var quedan = MailApp.getRemainingDailyQuota();
  Logger.log('Permiso de envio OK. Cuota restante: ' + quedan);
  return 'Permiso de envio habilitado. Mail de prueba a ' + destino +
         '. Cuota restante: ' + quedan;
}


/* =========================================================================
   TABLA HTML PARA LOS MAILS
   -------------------------------------------------------------------------
   La tabla va incrustada en el cuerpo del mail con estilos en línea (los
   clientes de correo ignoran las hojas de estilo). En la primera columna va
   la matrícula sola, así el almacenista puede seleccionar la columna entera
   y copiarla a Excel.
   ========================================================================= */

/** Escapa los caracteres que romperían el HTML del mail. */
function html_(v) {
  return String(v === undefined || v === null ? '' : v)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Arma la tabla de materiales.
 * columnas: [{titulo, clave, tipo: 'texto'|'mono'|'num', ancho}]
 * filas:    lista de objetos con los datos de cada ítem
 */
function tablaHtml_(columnas, filas, totales) {
  var borde = 'border:1px solid #b9cbc4;';
  var celdaBase = 'padding:5px 7px;' + borde + 'font-family:Arial,Helvetica,sans-serif;font-size:12px;color:#1b2b28;vertical-align:middle;';
  var cab = columnas.map(function (c) {
    return '<th style="' + celdaBase +
      'background:#14453d;color:#ffffff;font-size:11px;font-weight:bold;text-align:left;' +
      'text-transform:uppercase;letter-spacing:0.03em;' +
      (c.ancho ? 'width:' + c.ancho + ';' : '') + '">' + html_(c.titulo) + '</th>';
  }).join('');

  var cuerpo = filas.map(function (fila, i) {
    var celdas = columnas.map(function (c) {
      var valor = fila[c.clave];
      var estilo = celdaBase;
      if (i % 2) estilo += 'background:#f4f8f6;';
      if (c.tipo === 'mono') {
        estilo += 'font-family:Consolas,\'Courier New\',monospace;font-weight:bold;color:#14453d;white-space:nowrap;';
      } else if (c.tipo === 'num') {
        estilo += 'text-align:right;white-space:nowrap;';
      }
      return '<td style="' + estilo + '">' + html_(valor === undefined ? '' : valor) + '</td>';
    }).join('');
    return '<tr>' + celdas + '</tr>';
  }).join('');

  var pie = '';
  if (totales) {
    pie = '<tr>' + columnas.map(function (c, j) {
      var estilo = celdaBase + 'background:#e2eae6;font-weight:bold;';
      if (c.tipo === 'num') estilo += 'text-align:right;';
      return '<td style="' + estilo + '">' + html_(j === 0 ? totales[0] || '' : (totales[j] || '')) + '</td>';
    }).join('') + '</tr>';
  }

  return '<table cellspacing="0" cellpadding="0" border="0" style="border-collapse:collapse;width:100%;' +
         'max-width:880px;margin:6px 0 14px 0;">' +
         '<thead><tr>' + cab + '</tr></thead><tbody>' + cuerpo + pie + '</tbody></table>';
}

/** Envoltorio del mail: encabezado petróleo + contenido + pie. */
function mailHtml_(titulo, subtitulo, bloqueDatos, tabla, pieTexto) {
  return '<div style="margin:0;padding:0;background:#eef2f0;">' +
    '<div style="max-width:900px;margin:0 auto;padding:18px 16px;background:#ffffff;">' +
      '<div style="border-bottom:3px solid #14453d;padding-bottom:10px;margin-bottom:14px;">' +
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:10px;letter-spacing:0.12em;' +
          'text-transform:uppercase;color:#b8621b;font-weight:bold;">Almacén María Grande</div>' +
        '<h1 style="font-family:Arial,Helvetica,sans-serif;font-size:19px;color:#14453d;margin:4px 0 2px 0;">' +
          html_(titulo) + '</h1>' +
        '<div style="font-family:Arial,Helvetica,sans-serif;font-size:12px;color:#5f7370;">' +
          html_(subtitulo) + '</div>' +
      '</div>' +
      bloqueDatos +
      tabla +
      '<div style="font-family:Arial,Helvetica,sans-serif;font-size:11px;color:#5f7370;' +
        'border-top:1px solid #d3ded9;padding-top:8px;margin-top:6px;">' + pieTexto + '</div>' +
    '</div></div>';
}

/** Filas "Rótulo | Valor" para el encabezado del mail. */
function datosHtml_(pares) {
  var filas = pares.map(function (p) {
    return '<tr>' +
      '<td style="padding:2px 10px 2px 0;font-family:Arial,Helvetica,sans-serif;font-size:12px;' +
        'color:#5f7370;white-space:nowrap;vertical-align:top;">' + html_(p[0]) + '</td>' +
      '<td style="padding:2px 0;font-family:Arial,Helvetica,sans-serif;font-size:12px;' +
        'color:#1b2b28;font-weight:bold;vertical-align:top;">' + html_(p[1]) + '</td>' +
    '</tr>';
  }).join('');
  return '<table cellspacing="0" cellpadding="0" border="0" style="margin:0 0 12px 0;">' +
         '<tbody>' + filas + '</tbody></table>';
}

/* =========================================================================
   MATERIALES DEL PEDIDO
   ========================================================================= */

/**
 * Manda el mail y DEVUELVE el resultado (nunca lo esconde):
 *   { enviado: true|false, para: [...], error: '...' }
 * If falla, el error queda también en el registro de ejecución de Apps Script.
 */
/** Normaliza un texto para incluirlo en el asunto de un mail (una línea, sin exceder largo). */
function limpiarTextoAsunto_(texto, maxLen) {
  var lim = maxLen || 90;
  var limpio = String(texto === undefined || texto === null ? '' : texto).replace(/[\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (!limpio) return '';
  return limpio.length > lim ? limpio.slice(0, lim - 1).trim() + '…' : limpio;
}

/** Quita el sufijo '| Anulación: ...' si viene pegado desde el registro. */
function obsBasePedido_(texto) {
  var s = String(texto === undefined || texto === null ? '' : texto).trim();
  if (!s) return '';
  var sinAnul = s.replace(/\s*\|\s*Anulaci[oó]n\s*:.*$/i, '').trim();
  return sinAnul || s;
}

/** Devuelve { etiqueta, codigo, esReq } para identificar obra o requerimiento del pedido. */
function etiquetaProyectoAsunto_(datos) {
  var d = datos || {};
  var obra = norm_(d.obra).slice(0, 8);
  var proyId = String(d.proyecto_id || '').trim();
  var sep = proyId.indexOf('__');
  var codId = sep > 0 ? proyId.slice(0, sep).trim().toUpperCase() : '';
  var reqId = sep > 0 ? proyId.slice(sep + 2).trim() : '';
  var proyCod = norm_(d.proyecto_codigo || '').slice(0, 16);
  if (!proyCod && codId && codId !== 'SIN-COD' && codId !== 'NULL') proyCod = norm_(codId).slice(0, 16);
  if (proyCod === 'SINCOD' || proyCod === 'NULL') proyCod = '';
  var proyReq = String(d.proyecto_requerimiento || reqId || '').trim();
  if (obra && obra !== '00000000') return { etiqueta: 'Obra ' + obra, codigo: obra, esReq: false };
  if (proyCod && proyCod !== '00000000') return { etiqueta: 'Obra ' + proyCod, codigo: proyCod, esReq: false };
  if (proyReq && (proyId || obra === '00000000')) return { etiqueta: 'Req. ' + proyReq, codigo: proyReq, esReq: true };
  if (obra) return { etiqueta: 'Obra ' + obra, codigo: obra, esReq: false };
  return { etiqueta: '', codigo: '', esReq: false };
}

/** Devuelve ' · Obra <codigo> · <observaciones>' (o 'Req. <nro>' en proyectos sin código). */
function sufijoAsuntoObraObs_(datos, usarObsPedido) {
  var d = datos || {};
  var idProy = etiquetaProyectoAsunto_(d);
  var obsPed = obsBasePedido_(d.observaciones_pedido);
  var obsRef = limpiarTextoAsunto_(d.proyecto_referencia, 200);
  var obsAct = obsBasePedido_(d.observaciones);
  var obsCruda = usarObsPedido
    ? (obsPed || obsRef || obsAct)
    : (obsAct || obsPed || obsRef);
  obsCruda = String(obsCruda || '').replace(/[\r\n\t]+/g, ' ').replace(/\s+/g, ' ').trim();
  if (obsCruda && idProy.codigo && !idProy.esReq) {
    var esc = idProy.codigo.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    var rxCod = new RegExp('^(?:Proyecto\\s+)?' + esc + '\\s*[—–\\-:]\\s*', 'i');
    var dep = obsCruda;
    while (rxCod.test(dep)) {
      var sig = dep.replace(rxCod, '').trim();
      if (!sig) break;
      dep = sig;
    }
    obsCruda = dep;
  } else if (obsCruda && idProy.esReq) {
    var sinSc = obsCruda.replace(/^Proyecto\s*\(sin\s+c[oó]digo\)\s*[—–\-:]\s*/i, '').trim();
    if (sinSc) obsCruda = sinSc;
  }
  var obs = limpiarTextoAsunto_(obsCruda, 90);
  var partes = [];
  if (idProy.etiqueta) partes.push(idProy.etiqueta);
  if (obs) partes.push(obs);
  return partes.length ? ' · ' + partes.join(' · ') : '';
}

function enviarMail_(asunto, cuerpo, destinatarios, respuestaA, htmlBody) {
  var para = destinatarios || obtenerConfigMails_().almacen.slice();
  if (!para.length) return { enviado: false, para: [], error: 'sin_destinatarios' };
  var opciones = { name: NOMBRE_ALMACEN };
  if (respuestaA) opciones.replyTo = respuestaA;
  // Si viene HTML se manda multipart: el cliente de correo muestra la tabla y
  // el texto plano queda como respaldo.
  if (htmlBody) opciones.htmlBody = htmlBody;
  try {
    MailApp.sendEmail(para.join(','), asunto, cuerpo, opciones);
    return { enviado: true, para: para, error: '' };
  } catch (err) {
    Logger.log('MailApp falló: ' + err + ' | para: ' + para.join(','));
    return { enviado: false, para: para, error: String(err) };
  }
}

function enviarMailPedido_(datos) {
  var items = (datos.items || []).filter(function (it) {
    return it && (Number(String(it.cantidad || 0).replace(',', '.')) || 0) > 0;
  });
  var total = 0;
  var filas = items.map(function (it, i) {
    total += Number(it.cantidad) || 0;
    return {
      n: i + 1,
      matricula: it.matricula,
      descripcion: it.descripcion || '',
      um: it.um || '',
      cantidad: cantidadTexto_(it.cantidad)
    };
  });

  var imputacion = imputacionVisible_(datos);
  var impPend = !!datos.imputacion_en_entrega;
  var txtPend = 'A DEFINIR POR EL ENCARGADO DEL ALMACÉN AL ENTREGAR';
  var htmlPend = 'A definir por el encargado del almacén al entregar';
  var cuentaTexto = datos.cuenta
    ? (datos.cuenta + (nombreCuenta_(datos.cuenta) ? ' - ' + nombreCuenta_(datos.cuenta) : ''))
    : (impPend ? txtPend : '');
  var cuentaHtml = datos.cuenta
    ? (datos.cuenta + (nombreCuenta_(datos.cuenta) ? ' — ' + nombreCuenta_(datos.cuenta) : ''))
    : (impPend ? htmlPend : '');
  var ccTexto = datos.centro_costo || (impPend ? txtPend : '');
  var ccHtml = datos.centro_costo || (impPend ? htmlPend : '');
  var ubTexto = datos.ubicacion || (impPend ? txtPend : '');
  var ubHtml = datos.ubicacion || (impPend ? htmlPend : '');
  var usoTexto = datos.uso
    ? (datos.uso + (nombreUso_(datos.uso) ? ' - ' + nombreUso_(datos.uso) : ''))
    : ((datos.uso_en_entrega || impPend) ? txtPend : '');
  var usoHtml = datos.uso
    ? (datos.uso + (nombreUso_(datos.uso) ? ' — ' + nombreUso_(datos.uso) : ''))
    : ((datos.uso_en_entrega || impPend) ? htmlPend : '');
  var lineaProyTexto = '';
  if (datos.proyecto_codigo || datos.proyecto_requerimiento) {
    lineaProyTexto += 'Proyecto PDF : ' + (datos.proyecto_codigo || '(sin proyecto — no es obra)') +
      (datos.proyecto_requerimiento ? ' · Req. ' + datos.proyecto_requerimiento : '') + '\n';
  }
  if (datos.proyecto_referencia) {
    lineaProyTexto += 'Referencia   : ' + datos.proyecto_referencia + '\n';
  }

  /* ---- Texto plano (respaldo para clientes que no muestran HTML) ---- */
  var lineasTexto = items.map(function (it, i) {
    return prefijo_(i + 1) + it.matricula + '\t' + (it.descripcion || '') + '\t' + (it.um || '') +
           '\t' + cantidadTexto_(it.cantidad);
  }).join('\n');
  var cuerpoTexto =
    'PEDIDO DE MATERIALES ' + (datos.nro_pedido || '') + '\n' +
    NOMBRE_ALMACEN + '\n' + repetir_('-', 62) + '\n' +
    'Solicitante  : ' + (datos.usuario || '') + ' (Leg. ' + norm_(datos.legajo) + ')\n' +
    'Fecha        : ' + (datos.fecha || new Date().toString()) + '\n' +
    lineaProyTexto +
    'Obra         : ' + norm_(datos.obra).slice(0, 8) + '\n' +
    'Cuenta       : ' + cuentaTexto + '\n' +
    'Centro costo : ' + ccTexto + (ubTexto ? ' · Ubicación: ' + ubTexto : '') + '\n' +
    'Uso          : ' + usoTexto + '\n' +
    'Imputación   : ' + imputacion + '\n' +
    'Observaciones: ' + (datos.observaciones || '') + '\n' +
    repetir_('-', 62) + '\n' +
    'N°\tMATRÍCULA\tDESCRIPCIÓN\tUM\tCANTIDAD\n' + lineasTexto + '\n' + repetir_('-', 62) + '\n' +
    'Total: ' + items.length + ' ítem(s) · ' + cantidadTexto_(total) + '\n' +
    'Pendiente de despacho por el encargado de suministro.\n';

  /* ---- Versión HTML: tabla tipo planilla, matrícula en columna propia ---- */
  var columnas = [
    { titulo: 'N°', clave: 'n', tipo: 'num', ancho: '34px' },
    { titulo: 'Matrícula', clave: 'matricula', tipo: 'mono', ancho: '118px' },
    { titulo: 'Descripción', clave: 'descripcion' },
    { titulo: 'UM', clave: 'um', ancho: '76px' },
    { titulo: 'Cantidad', clave: 'cantidad', tipo: 'num', ancho: '76px' }
  ];
  var paresCab = [
    ['Pedido', datos.nro_pedido || ''],
    ['Solicitante', (datos.usuario || '') + ' · Leg. ' + norm_(datos.legajo)],
    ['Fecha', datos.fecha || new Date().toLocaleString('es-AR')]
  ];
  if (datos.proyecto_codigo || datos.proyecto_requerimiento) {
    paresCab.push(['Proyecto PDF', (datos.proyecto_codigo || '(sin proyecto — no es obra)') +
      (datos.proyecto_requerimiento ? ' · Req. ' + datos.proyecto_requerimiento : '')]);
  }
  if (datos.proyecto_referencia) {
    paresCab.push(['Referencia', datos.proyecto_referencia]);
  }
  paresCab.push(
    ['Obra', norm_(datos.obra).slice(0, 8)],
    ['Cuenta', cuentaHtml],
    ['Centro de costo', ccHtml],
    ['Localización', ubHtml],
    ['Uso', usoHtml],
    ['Imputación', imputacion],
    ['Observaciones', datos.observaciones || '—']
  );
  var datosCab = datosHtml_(paresCab);
  var tabla = tablaHtml_(columnas, filas,
    ['Total', '', items.length + ' ítem(s)', '', cantidadTexto_(total)]);
  var pie = 'Pedido pendiente de despacho por el encargado de suministro (Leg. 11123).<br>' +
            'Las matrículas están en columna propia: se pueden seleccionar y copiar a Excel.';
  var html = mailHtml_('Nuevo pedido de materiales',
    (datos.usuario || '') + ' · ' + (datos.nro_pedido || ''), datosCab, tabla, pie);

  var asuntoPedido = 'NUEVO PEDIDO ' + (datos.nro_pedido || '') +
    sufijoAsuntoObraObs_(datos, false) +
    (datos.usuario ? ' · ' + datos.usuario : '');
  return enviarMail_(asuntoPedido, cuerpoTexto, destinatarios_(legajosDelPedido_(datos), 'pedido'), '', html);
}

function enviarMailEntrega_(datos) {
  // Al solicitante se le informan únicamente los materiales entregados (> 0).
  var items = (datos.items || []).filter(function (it) {
    return it && (Number(String(it.cantidad || 0).replace(',', '.')) || 0) > 0;
  });
  var entregado = 0;
  var pedido = 0;
  var pendiente = 0;
  var usoCab = String(datos.uso || datos.uso_codigo || '').replace(/[^0-9]/g, '');
  var usosDistintos = [];
  var filas = items.map(function (it, i) {
    var cant = Number(String(it.cantidad || 0).replace(',', '.')) || 0;
    var ped = Number(String(it.pedido || cant).replace(',', '.')) || cant;
    var pend = Math.max(0, ped - cant);
    var uIt = String(it.uso || it.uso_codigo || usoCab || '').replace(/[^0-9]/g, '');
    if (uIt && usosDistintos.indexOf(uIt) < 0) usosDistintos.push(uIt);
    entregado += cant;
    pedido += ped;
    pendiente += pend;
    return {
      n: i + 1,
      matricula: it.matricula,
      descripcion: it.descripcion || '',
      um: it.um || '',
      pedido: cantidadTexto_(ped),
      entregado: cantidadTexto_(cant),
      pendiente: cantidadTexto_(pend),
      uso: uIt,
      causa: (pend > 0 ? (it.causa || '') : '')
    };
  });
  var tieneUsoPorLinea = usosDistintos.length > 1 || (usosDistintos.length === 1 && usoCab && usosDistintos[0] !== usoCab);
  if (!usoCab && usosDistintos.length) usoCab = usosDistintos[0];

  var lineasTexto = items.map(function (it, i) {
    var cant = Number(String(it.cantidad || 0).replace(',', '.')) || 0;
    var ped = Number(String(it.pedido || cant).replace(',', '.')) || cant;
    var pend = Math.max(0, ped - cant);
    var uIt = String(it.uso || it.uso_codigo || usoCab || '').replace(/[^0-9]/g, '');
    var fila = prefijo_(i + 1) + it.matricula + '\t' + (it.descripcion || '') + '\t' + (it.um || '') +
               '\t' + cantidadTexto_(ped) + '\t' + cantidadTexto_(cant) + '\t' + cantidadTexto_(pend) +
               (tieneUsoPorLinea ? '\t' + (uIt || '-') : '');
    if (pend > 0 && it.causa) fila += '\t' + it.causa;
    return fila;
  }).join('\n');

  var impEntrega = imputacion_(datos.cuenta, datos.centro_costo, datos.ubicacion, usoCab, datos.obra) || datos.imputacion || '';
  var usoEntregaTxt = tieneUsoPorLinea
    ? ('Varios por línea (' + usosDistintos.join(', ') + ')')
    : (usoCab ? (usoCab + (nombreUso_(usoCab) ? ' - ' + nombreUso_(usoCab) : '')) : '');
  var cuerpoTexto =
    'ENTREGA DE MATERIALES · PEDIDO ' + (datos.nro_pedido || '') + ' · REMITO ' + numeroRemito_(datos.nro_pedido) + '\n' +
    NOMBRE_ALMACEN + '\n' + repetir_('-', 62) + '\n' +
    'Solicitante  : ' + nombreSolicitante_(datos) + '\n' +
    'Obra         : ' + norm_(datos.obra || '').slice(0, 8) + '\n' +
    (datos.proyecto_referencia ? 'Referencia   : ' + datos.proyecto_referencia + '\n' : '') +
    (usoEntregaTxt ? 'Uso          : ' + usoEntregaTxt + '\n' : '') +
    'Imputación   : ' + impEntrega + '\n' +
    'Despachó     : ' + (datos.encargado || datos.usuario || '') + ' · Leg. ' + norm_(datos.legajo) + '\n' +
    'Fecha        : ' + (datos.fecha || new Date().toString()) + '\n' +
    'Observaciones del despacho: ' + (datos.observaciones || '') + '\n' +
    repetir_('-', 62) + '\n' +
    'N°\tMATRÍCULA\tDESCRIPCIÓN\tUM\tPEDIDO\tENTREGADO\tPENDIENTE' + (tieneUsoPorLinea ? '\tUSO' : '') + '\tCAUSA\n' + lineasTexto + '\n' + repetir_('-', 62) + '\n' +
    'Entregado ' + cantidadTexto_(entregado) + ' · Pedido ' + cantidadTexto_(pedido) +
    ' · Pendiente ' + cantidadTexto_(pendiente) + '\n';

  var columnas = [
    { titulo: 'N°', clave: 'n', tipo: 'num', ancho: '32px' },
    { titulo: 'Matrícula', clave: 'matricula', tipo: 'mono', ancho: '112px' },
    { titulo: 'Descripción', clave: 'descripcion' },
    { titulo: 'UM', clave: 'um', ancho: '66px' },
    { titulo: 'Pedido', clave: 'pedido', tipo: 'num', ancho: '60px' },
    { titulo: 'Entregado', clave: 'entregado', tipo: 'num', ancho: '68px' },
    { titulo: 'Pendiente', clave: 'pendiente', tipo: 'num', ancho: '68px' }
  ];
  if (tieneUsoPorLinea) columnas.push({ titulo: 'Uso', clave: 'uso', tipo: 'mono', ancho: '60px' });
  columnas.push({ titulo: 'Causa', clave: 'causa' });
  var paresEnt = [
    ['Remito', numeroRemito_(datos.nro_pedido)],
    ['Pedido', datos.nro_pedido || ''],
    ['Solicitante', nombreSolicitante_(datos)],
    ['Despachó', (datos.encargado || datos.usuario || '') + ' · Leg. ' + norm_(datos.legajo)],
    ['Fecha', datos.fecha || new Date().toLocaleString('es-AR')],
    ['Obra', norm_(datos.obra || '').slice(0, 8)]
  ];
  if (datos.proyecto_referencia) paresEnt.push(['Referencia', datos.proyecto_referencia]);
  if (datos.cuenta) paresEnt.push(['Cuenta', datos.cuenta + (nombreCuenta_(datos.cuenta) ? ' — ' + nombreCuenta_(datos.cuenta) : '')]);
  if (datos.centro_costo) paresEnt.push(['Centro de costo', datos.centro_costo]);
  if (datos.ubicacion) paresEnt.push(['Localización', datos.ubicacion]);
  if (tieneUsoPorLinea) {
    paresEnt.push(['Uso', 'Varios por línea (' + usosDistintos.join(', ') + ')']);
  } else if (usoCab) {
    paresEnt.push(['Uso', usoCab + (nombreUso_(usoCab) ? ' — ' + nombreUso_(usoCab) : '')]);
  }
  paresEnt.push(
    ['Imputación', impEntrega],
    ['Observaciones', datos.observaciones || '—']
  );
  var datosCab = datosHtml_(paresEnt);
  var pieTabla = ['Total', '', items.length + ' ítem(s)', '', cantidadTexto_(pedido), cantidadTexto_(entregado), cantidadTexto_(pendiente)];
  if (tieneUsoPorLinea) pieTabla.push('');
  pieTabla.push('');
  var tabla = tablaHtml_(columnas, filas, pieTabla);
  var pie = 'Entregado ' + cantidadTexto_(entregado) + ' · Pedido ' + cantidadTexto_(pedido) +
            ' · Pendiente ' + cantidadTexto_(pendiente) + '.<br>' +
            'Las matrículas están en columna propia: se pueden seleccionar y copiar a Excel.';
  var html = mailHtml_('Entrega de materiales', 'Remito ' + numeroRemito_(datos.nro_pedido) +
    ' · Pedido ' + (datos.nro_pedido || ''), datosCab, tabla, pie);

  var asuntoEntrega = 'ENTREGA PEDIDO ' + (datos.nro_pedido || '') +
    sufijoAsuntoObraObs_(datos, true) +
    ' · Remito ' + numeroRemito_(datos.nro_pedido);
  return enviarMail_(asuntoEntrega, cuerpoTexto, destinatarios_(legajosDelPedido_(datos), 'entrega'), '', html);
}

function enviarMailAnulacion_(datos) {
  var items = datos.items || [];
  var idProy = etiquetaProyectoAsunto_(datos);
  var obsPed = obsBasePedido_(datos.observaciones_pedido) || limpiarTextoAsunto_(datos.proyecto_referencia, 200);
  var cuerpoTexto =
    'PEDIDO ANULADO ' + (datos.nro_pedido || '') + '\n' + NOMBRE_ALMACEN + '\n' +
    repetir_('-', 62) + '\n' +
    (idProy.etiqueta ? 'Obra / Proy. : ' + idProy.etiqueta + '\n' : '') +
    (obsPed ? 'Obs. pedido  : ' + obsPed + '\n' : '') +
    'Anulado por  : Leg. ' + norm_(datos.legajo) + '\n' +
    'Fecha        : ' + (datos.fecha || new Date().toString()) + '\n' +
    'Observaciones: ' + (datos.observaciones || '') + '\n';
  if (items.length) {
    cuerpoTexto += repetir_('-', 62) + '\n' +
      'N°\tMATRÍCULA\tDESCRIPCIÓN\tUM\tCANTIDAD\n' +
      items.map(function (it, i) {
        return prefijo_(i + 1) + it.matricula + '\t' + (it.descripcion || '') + '\t' +
               (it.um || '') + '\t' + cantidadTexto_(it.cantidad);
      }).join('\n') + '\n';
  }

  var html = '';
  if (items.length) {
    var filas = items.map(function (it, i) {
      return {
        n: i + 1,
        matricula: it.matricula,
        descripcion: it.descripcion || '',
        um: it.um || '',
        cantidad: cantidadTexto_(it.cantidad)
      };
    });
    var columnas = [
      { titulo: 'N°', clave: 'n', tipo: 'num', ancho: '34px' },
      { titulo: 'Matrícula', clave: 'matricula', tipo: 'mono', ancho: '118px' },
      { titulo: 'Descripción', clave: 'descripcion' },
      { titulo: 'UM', clave: 'um', ancho: '76px' },
      { titulo: 'Cantidad', clave: 'cantidad', tipo: 'num', ancho: '76px' }
    ];
    var paresAnul = [['Pedido', datos.nro_pedido || '']];
    if (idProy.etiqueta) paresAnul.push(['Obra / Proyecto', idProy.etiqueta]);
    if (obsPed) paresAnul.push(['Obs. del pedido', obsPed]);
    paresAnul.push(
      ['Anulado por', 'Leg. ' + norm_(datos.legajo)],
      ['Fecha', datos.fecha || new Date().toLocaleString('es-AR')],
      ['Observaciones', datos.observaciones || '—']
    );
    var datosCab = datosHtml_(paresAnul);
    html = mailHtml_('Pedido anulado', datos.nro_pedido || '', datosCab,
      tablaHtml_(columnas, filas), 'El pedido quedó sin efecto en el almacén.');
  }

  var asuntoAnul = 'PEDIDO ANULADO ' + (datos.nro_pedido || '') +
    sufijoAsuntoObraObs_(datos, true);
  return enviarMail_(asuntoAnul, cuerpoTexto,
              destinatarios_(legajosDelPedido_(datos), 'anulacion'), '', html);
}

function numeroRemito_(nro) {
  return 'R-' + String(nro || '').toUpperCase().replace(/^P-/, '');
}

function prefijo_(i) {
  return (i < 10 ? '  ' : ' ') + i + '. ';
}

function repetir_(texto, veces) {
  var salida = '';
  for (var i = 0; i < veces; i++) salida += texto;
  return salida;
}

/** Formatea la cantidad sin decimales innecesarios (80, 2.5, ...). */
function cantidadTexto_(n) {
  var num = Number(String(n === undefined ? 0 : n).replace(',', '.'));
  if (!isFinite(num)) return '0';
  return (Math.round(num * 100) / 100).toString().replace('.', ',');
}

/* =========================================================================
 * LOGIN Y PIN
 * ========================================================================= */

/** Normaliza un legajo: solo letras y números, en mayúscula. */
function norm_(v) {
  return String(v === undefined || v === null ? '' : v).replace(/[^0-9A-Za-z]/g, '').toUpperCase();
}

/**
 * Valida LEGAJO + PIN contra la hoja "Empleados" de la planilla de Google.
 * Columnas: A legajo · B nombre · C pin (SAL$HASH | hash | texto) · D activo.
 * Devuelve {ok:true, nombre} o {ok:false, motivo}.
 */
function validarLogin_(legajo, pin) {
  if (!SPREADSHEET_ID) {
    return { ok: false, motivo: 'metodo_no_soportado' };
  }
  var legajoNorm = norm_(legajo);
  var pinNorm = String(pin || '').trim();
  if (!legajoNorm || !pinNorm) return { ok: false, motivo: 'credenciales' };

  var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  var hoja = ss.getSheetByName('Empleados');
  if (!hoja) return { ok: false, motivo: 'metodo_no_soportado' };

  var filas = hoja.getDataRange().getValues();
  for (var i = 1; i < filas.length; i++) {
    var f = filas[i];
    if (norm_(f[0]) !== legajoNorm) continue;

    var activo = String(f[3] === undefined || f[3] === '' ? 'SI' : f[3]).trim().toUpperCase();
    if (activo === 'NO' || activo === 'FALSE' || activo === '0') {
      return { ok: false, motivo: 'inactivo' };
    }

    var guardado = String(f[2] === undefined || f[2] === null ? '' : f[2]).trim();
    var valido = false;
    if (guardado.indexOf('$') > 0) {
      var partes = guardado.split('$');
      valido = (hashSha256_(partes[0] + '|' + legajoNorm + '|' + pinNorm) === String(partes[1]).toLowerCase());
    } else if (/^[a-f0-9]{64}$/i.test(guardado)) {
      valido = (hashSha256_(pinNorm) === guardado.toLowerCase());
    } else if (guardado) {
      valido = (guardado === pinNorm) || (Number(guardado) === Number(pinNorm));
    }
    return valido ? { ok: true, nombre: String(f[1] || '').trim() } : { ok: false, motivo: 'credenciales' };
  }
  return { ok: false, motivo: 'credenciales' };
}

function hashSha256_(texto) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, texto, Utilities.Charset.UTF_8);
  return bytes.map(function (b) {
    return ('0' + (b & 0xFF).toString(16)).slice(-2);
  }).join('');
}

/* =========================================================================
 * RESPALDO EN GOOGLE SHEETS (opcional)
 * ========================================================================= */

/**
 * Respaldo del pedido en la planilla de Google (no afecta el Excel del repo).
 * Hojas: Pedidos + Detalle (mismas columnas que el Excel, versión 2).
 */
function guardarRespaldo_(datos) {
  if (!SPREADSHEET_ID) return;
  try {
    var ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    var hp = ss.getSheetByName('Pedidos') || ss.insertSheet('Pedidos');
    if (hp.getLastRow() === 0) {
      hp.appendRow(['N° PEDIDO', 'FECHA', 'LEGAJO', 'EMPLEADO', 'CÓDIGO DE OBRA', 'CUENTA',
                    'CENTRO DE COSTO', 'USO', 'IMPUTACIÓN', 'OBSERVACIONES', 'ESTADO',
                    'ÍTEMS', 'CANTIDAD PEDIDA', 'CANTIDAD ENTREGADA', 'FECHA ENTREGA',
                    'ENTREGADO POR', 'DISPOSITIVO', 'HUELLA']);
    }
    var d = datos.dispositivo || {};
    var total = 0;
    (datos.items || []).forEach(function (it) { total += Number(it.cantidad) || 0; });
    hp.appendRow([
      datos.nro_pedido || '', datos.fecha || new Date().toString(), norm_(datos.legajo),
      datos.usuario || '', norm_(datos.obra).slice(0, 8),
      String(datos.cuenta || '').replace(/[^0-9]/g, ''),
      String(datos.centro_costo || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase(),
      String(datos.uso || '').replace(/[^0-9]/g, ''),
      datos.imputacion || imputacion_(datos.cuenta, datos.centro_costo, datos.ubicacion, datos.uso, datos.obra),
      datos.observaciones || '', 'PENDIENTE', (datos.items || []).length, total, 0, '', '',
      d.id || datos.dispositivo_id || '', d.huella || datos.dispositivo_huella || ''
    ]);

    var hd = ss.getSheetByName('Detalle') || ss.insertSheet('Detalle');
    if (hd.getLastRow() === 0) {
      hd.appendRow(['N° PEDIDO', 'FECHA', 'LEGAJO', 'CÓDIGO DE OBRA', 'MATRÍCULA',
                    'DESCRIPCIÓN', 'UM', 'CANTIDAD', 'CANTIDAD ENTREGADA', 'PENDIENTE',
                    'CAUSA', 'ESTADO', 'IMPUTACIÓN']);
    }
    (datos.items || []).forEach(function (it) {
      var cant = Number(it.cantidad) || 0;
      hd.appendRow([
        datos.nro_pedido || '', datos.fecha || new Date().toString(), norm_(datos.legajo),
        norm_(datos.obra).slice(0, 8), it.matricula || '', it.descripcion || '',
        it.um || '', cant, 0, cant, '', 'PENDIENTE',
        datos.imputacion || imputacion_(datos.cuenta, datos.centro_costo, datos.ubicacion, datos.uso, datos.obra)
      ]);
    });
  } catch (err) {
    Logger.log('No se pudo guardar el respaldo: ' + err);
  }
}

/* =========================================================================
 * GITHUB
 * ========================================================================= */

/**
 * Dispara la GitHub Action "Actualizar Pedidos".
 * IMPORTANTE: repository_dispatch acepta como máximo 10 propiedades en
 * client_payload; si agregás campos, no pases de 10 claves de primer nivel.
 */
function dispararGitHub_(datos) {
  var url = 'https://api.github.com/repos/' + GH_OWNER + '/' + GH_REPO + '/dispatches';

  var dispositivo = (function () {
    var d = datos.dispositivo || {};
    return {
      id: d.id || datos.dispositivo_id || '',
      huella: d.huella || datos.dispositivo_huella || '',
      resumen: d.resumen || datos.dispositivo_resumen || '',
      ua: d.ua || datos.dispositivo_ua || '',
      pantalla: d.pantalla || '',
      zona: d.zona || datos.zona_horaria || '',
      timestamp: d.timestamp || datos.timestamp_cliente || ''
    };
  })();

  var payload;

  if (datos.accion === 'pin_establecer' || datos.accion === 'pin_resetear') {
    payload = {
      event_type: 'actualizar_pedidos',
      client_payload: {
        accion: datos.accion,                          // 1
        legajo: norm_(datos.legajo),                   // 2
        sal: datos.sal || '',                          // 3
        pin_hash: datos.pin_hash || '',                // 4
        admin_legajo: norm_(datos.admin_legajo || ''), // 5
        usuario: datos.usuario || '',                  // 6
        fecha: datos.fecha || new Date().toString(),   // 7
        nro_pedido: '',                                // 8
        dispositivo: dispositivo                       // 9
      }
    };
  } else if (datos.accion === 'pedido_entregar' || datos.accion === 'pedido_anular') {
    /* Entrega / anulación: se agrupan los campos extra en "entrega" para
       respetar el límite de 10 claves de primer nivel de repository_dispatch. */
    var bloqueEntrega = {
      admin_legajo: norm_(datos.admin_legajo || datos.legajo),
      observaciones: datos.observaciones || '',
      encargado: datos.encargado || datos.usuario || ''
    };
    var ctaEnt = String(datos.cuenta || '').replace(/[^0-9]/g, '');
    var ccEnt = String(datos.centro_costo || datos.centroCosto || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
    var ubEnt = String(datos.ubicacion || datos.localizacion || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase();
    var obraEnt = norm_(datos.obra).slice(0, 8);
    var usoEnt = String(datos.uso || datos.uso_codigo || '').replace(/[^0-9]/g, '');
    if (!usoEnt && Array.isArray(datos.items)) {
      for (var ui = 0; ui < datos.items.length; ui++) {
        var itU = datos.items[ui];
        var cU = Number(String(itU && itU.cantidad !== undefined ? itU.cantidad : 0).replace(',', '.')) || 0;
        var codU = String((itU && (itU.uso || itU.uso_codigo)) || '').replace(/[^0-9]/g, '');
        if (cU > 0 && codU) { usoEnt = codU; break; }
      }
    }
    if (ctaEnt) bloqueEntrega.cuenta = ctaEnt;
    if (ccEnt) bloqueEntrega.centro_costo = ccEnt;
    if (ubEnt) bloqueEntrega.ubicacion = ubEnt;
    if (obraEnt) bloqueEntrega.obra = obraEnt;
    if (usoEnt) bloqueEntrega.uso = usoEnt;
    if (datos.uso_por_linea) bloqueEntrega.uso_por_linea = true;
    if (datos.uso_en_entrega) bloqueEntrega.uso_en_entrega = true;
    if (datos.imputacion_en_entrega) bloqueEntrega.imputacion_en_entrega = true;
    if (datos.proyecto_id) bloqueEntrega.proyecto_id = String(datos.proyecto_id).slice(0, 120);
    payload = {
      event_type: 'actualizar_pedidos',
      client_payload: {
        accion: datos.accion,                          // 1
        nro_pedido: datos.nro_pedido || '',            // 2
        legajo: norm_(datos.legajo),                   // 3
        fecha: datos.fecha || new Date().toString(),   // 4
        items: datos.items || [],                      // 5
        entrega: bloqueEntrega,                        // 6
        dispositivo: dispositivo,                      // 7
        legajo_pedido: norm_(datos.legajo_pedido || datos.solicitante_legajo || '') // 8
      }
    };
  } else {
    /* Pedido nuevo. repository_dispatch admite 10 claves de primer nivel, así
       que obra/cuenta/centro de costo/uso/observaciones viajan agrupadas en
       "pedido" y el script de la Action las aplana. */
    var bloquePedido = {
      obra: norm_(datos.obra).slice(0, 8),
      cuenta: String(datos.cuenta || '').replace(/[^0-9]/g, ''),
      centro_costo: String(datos.centro_costo || datos.centroCosto || '').replace(/[^0-9A-Za-z]/g, '').toUpperCase(),
      uso: String(datos.uso || datos.uso_codigo || '').replace(/[^0-9]/g, ''),
      ubicacion: norm_(datos.ubicacion || ''),
      observaciones: datos.observaciones || ''
    };
    if (datos.proyecto_id) {
      bloquePedido.proyecto_id = String(datos.proyecto_id).slice(0, 120);
      bloquePedido.proyecto_codigo = norm_(datos.proyecto_codigo || datos.obra || '').slice(0, 16);
      bloquePedido.proyecto_requerimiento = String(datos.proyecto_requerimiento || '').slice(0, 60);
      bloquePedido.proyecto_referencia = String(datos.proyecto_referencia || '').slice(0, 200);
      bloquePedido.uso_en_entrega = !!datos.uso_en_entrega;
      bloquePedido.imputacion_en_entrega = !!datos.imputacion_en_entrega;
      bloquePedido.pdf_version = Number(datos.pdf_version) || 1;
    }
    payload = {
      event_type: 'actualizar_pedidos',
      client_payload: {
        accion: 'pedido',                              // 1
        nro_pedido: datos.nro_pedido || '',            // 2
        fecha: datos.fecha || new Date().toString(),   // 3
        legajo: norm_(datos.legajo),                   // 4
        usuario: datos.usuario || '',                  // 5
        pedido: bloquePedido,                          // 6
        items: datos.items || [],                      // 7
        dispositivo: dispositivo,                      // 8
        origen: datos.origen || ''                     // 9
      }
    };
  }

  var res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + GH_TOKEN,
      Accept: 'application/vnd.github+json'
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  var code = res.getResponseCode();
  if (code !== 204 && code !== 200) {
    Logger.log('GitHub respondió ' + code + ': ' + res.getContentText());
    return false;
  }
  return true;
}

/* =========================================================================
 * PROYECTOS (PDF / EXCEL) — almacenamiento directo en GitHub (Contents API)
 * ========================================================================= */

const PROYECTOS_INDICE_RUTA = 'proyectos/indice.json';
const PROYECTOS_PDF_DIR = 'proyectos/pdfs';
const MAX_PDF_BASE64_LEN = 32 * 1024 * 1024; // ~24 MB binarios

function ghUrlContenido_(rutaRel) {
  var limpia = String(rutaRel || '').split('/').filter(Boolean).map(encodeURIComponent).join('/');
  return 'https://api.github.com/repos/' + GH_OWNER + '/' + GH_REPO + '/contents/' + limpia;
}

function ghDecodificarUtf8_(b64) {
  var limpio = String(b64 || '').replace(/\s/g, '');
  var bytes = Utilities.base64Decode(limpio);
  return Utilities.newBlob(bytes).getDataAsString('UTF-8');
}

function ghCodificarUtf8_(texto) {
  var bytes = Utilities.newBlob(String(texto || ''), 'application/json', 'data.json').getBytes();
  return Utilities.base64Encode(bytes);
}

function ghLeerArchivo_(rutaRel) {
  var res = UrlFetchApp.fetch(ghUrlContenido_(rutaRel), {
    method: 'get',
    headers: {
      Authorization: 'Bearer ' + GH_TOKEN,
      Accept: 'application/vnd.github+json'
    },
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (code === 404) return { ok: true, existe: false, sha: '', texto: '' };
  if (code < 200 || code >= 300) {
    return { ok: false, existe: false, code: code, detalle: String(res.getContentText() || '').slice(0, 300) };
  }
  var data = JSON.parse(res.getContentText() || '{}');
  return {
    ok: true,
    existe: true,
    sha: data.sha || '',
    texto: data.content ? ghDecodificarUtf8_(data.content) : ''
  };
}

function ghEscribirArchivo_(rutaRel, contenidoBase64, mensaje, sha) {
  var body = {
    message: mensaje,
    content: String(contenidoBase64 || '').replace(/\s/g, '')
  };
  if (sha) body.sha = sha;
  var res = UrlFetchApp.fetch(ghUrlContenido_(rutaRel), {
    method: 'put',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + GH_TOKEN,
      Accept: 'application/vnd.github+json'
    },
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  if (code >= 200 && code < 300) {
    var out = {};
    try { out = JSON.parse(res.getContentText() || '{}'); } catch (e) {}
    return { ok: true, code: code, sha: (out.content && out.content.sha) || '' };
  }
  return { ok: false, code: code, detalle: String(res.getContentText() || '').slice(0, 300) };
}

function ghBorrarArchivo_(rutaRel, mensaje, sha) {
  if (!sha) return { ok: true };
  var res = UrlFetchApp.fetch(ghUrlContenido_(rutaRel), {
    method: 'delete',
    contentType: 'application/json',
    headers: {
      Authorization: 'Bearer ' + GH_TOKEN,
      Accept: 'application/vnd.github+json'
    },
    payload: JSON.stringify({ message: mensaje, sha: sha }),
    muteHttpExceptions: true
  });
  var code = res.getResponseCode();
  return { ok: code >= 200 && code < 300, code: code };
}

function sanitizarNombreArchivo_(nombre) {
  var base = String(nombre || '').split(/[/\\]/).pop() || '';
  base = base.replace(/[\x00-\x1f<>:"/\\|?*]+/g, ' ').replace(/\.\.+/g, '.').replace(/\s+/g, ' ').trim();
  if (!/\.(pdf|xlsx|xls)$/i.test(base)) return '';
  if (base.length > 140) {
    var m = base.match(/(\.[^.]+)$/);
    var ext = m ? m[1] : '.pdf';
    base = base.slice(0, 140 - ext.length).trim() + ext;
  }
  return base;
}

function ahoraTextoAr_() {
  try {
    return Utilities.formatDate(new Date(), 'America/Argentina/Buenos_Aires', 'yyyy-MM-dd HH:mm:ss');
  } catch (e) {
    return new Date().toISOString().replace('T', ' ').slice(0, 19);
  }
}

function normalizarLineaProyecto_(valor) {
  if (valor === undefined || valor === null || valor === '') return null;
  if (typeof valor === 'number') {
    if (!isFinite(valor) || valor < 1 || Math.abs(valor - Math.round(valor)) > 1e-6) return null;
    return Math.round(valor);
  }
  var s = String(valor).replace(/\s+/g, ' ').trim();
  var m = s.match(/^0*([1-9]\d*)(?:[.,]0+)?$/);
  return m ? parseInt(m[1], 10) : null;
}

function esFechaTokenProyecto_(valor) {
  var raw = String(valor || '').replace(/\s+/g, ' ').trim();
  if (!raw) return false;
  var s = norm_(raw).slice(0, 16);
  return /^\d{1,2}[-/]\d{1,2}[-/]\d{2,4}$/.test(raw) ||
    /^\d{1,2}[-/][a-zA-Z]{3}[-/]\d{2,4}$/.test(raw) ||
    /^\d{1,2}(?:ENE|FEB|MAR|ABR|MAY|JUN|JUL|AGO|SEP|SET|OCT|NOV|DIC|JAN|APR|AUG|DEC)\d{2,4}$/.test(s);
}

function normalizarCodigoProyecto_(valor) {
  var raw = String(valor || '').replace(/\s+/g, ' ').trim();
  var s = norm_(raw).slice(0, 16);
  var vacios = { '': 1, NULL: 1, NONE: 1, NA: 1, ND: 1, SIN: 1, SINCODIGO: 1, NINGUNO: 1, NINGUNA: 1 };
  if (vacios[s] || /^0+$/.test(s) || esFechaTokenProyecto_(raw)) return '';
  return s;
}

function esEntradaFechaCorrupta_(p) {
  if (!p || typeof p !== 'object') return false;
  var codRaw = String(p.codigo || '').replace(/\s+/g, ' ').trim();
  if (codRaw && esFechaTokenProyecto_(codRaw)) return true;
  var idRaw = String(p.id || '').trim();
  var sep = idRaw.indexOf('__');
  if (sep > 0 && esFechaTokenProyecto_(idRaw.slice(0, sep))) return true;
  return false;
}

function codigoEfectivoProyecto_(p) {
  if (!p || typeof p !== 'object') return '';
  var cod = normalizarCodigoProyecto_(p.codigo);
  if (cod && p.tiene_codigo !== false) return cod;
  if (esEntradaFechaCorrupta_(p)) {
    var reqRaw = String(p.requerimiento || '').replace(/\s+/g, ' ').trim().toUpperCase();
    var base = reqRaw.replace(/(?:_[0-9]+)+$/, '').trim();
    var cand = normalizarCodigoProyecto_(base);
    if (cand && cand.length >= 6 && cand.length <= 14 && /[A-Z]/.test(cand) && /[0-9]/.test(cand)) {
      return cand;
    }
  }
  return '';
}

function proyectoContieneId_(p, pid) {
  if (!p || typeof p !== 'object') return false;
  var obj = String(pid || '').trim().toUpperCase();
  if (!obj) return false;
  if (String(p.id || '').trim().toUpperCase() === obj) return true;
  if (Array.isArray(p.ids_anteriores)) {
    for (var i = 0; i < p.ids_anteriores.length; i++) {
      if (String(p.ids_anteriores[i] || '').trim().toUpperCase() === obj) return true;
    }
  }
  return false;
}

function agregarIdsAnteriores_(destino, ids) {
  if (!destino || !Array.isArray(ids) || !ids.length) return false;
  var actualU = String(destino.id || '').trim().toUpperCase();
  var lista = Array.isArray(destino.ids_anteriores) ? destino.ids_anteriores.slice() : [];
  var vistos = {};
  if (actualU) vistos[actualU] = true;
  for (var i = 0; i < lista.length; i++) {
    var u0 = String(lista[i] || '').trim().toUpperCase();
    if (u0) vistos[u0] = true;
  }
  var agrego = false;
  for (var j = 0; j < ids.length; j++) {
    var s = String(ids[j] || '').trim();
    var u = s.toUpperCase();
    if (s && !vistos[u]) {
      vistos[u] = true;
      lista.push(s);
      agrego = true;
    }
  }
  if (lista.length) destino.ids_anteriores = lista.slice(-30);
  else delete destino.ids_anteriores;
  return agrego;
}

function fusionarHistorialPdfs_(destino, origen) {
  if (!destino || !origen) return;
  var hist = Array.isArray(destino.historial_pdfs) ? destino.historial_pdfs.slice() : [];
  var vistos = {};
  for (var i = 0; i < hist.length; i++) {
    var h0 = hist[i];
    if (h0 && h0.archivo_pdf) vistos[h0.archivo_pdf + '|' + (h0.pdf_version || '') + '|' + (h0.subido_en || '')] = true;
  }
  function pushH(h) {
    if (!h || !h.archivo_pdf) return;
    var k = h.archivo_pdf + '|' + (h.pdf_version || '') + '|' + (h.subido_en || '');
    if (vistos[k]) return;
    vistos[k] = true;
    hist.push(h);
  }
  if (Array.isArray(origen.historial_pdfs)) {
    for (var j = 0; j < origen.historial_pdfs.length; j++) pushH(origen.historial_pdfs[j]);
  }
  if (origen.archivo_pdf && origen.archivo_pdf !== destino.archivo_pdf) {
    pushH({
      archivo_pdf: origen.archivo_pdf,
      pdf_version: Number(origen.pdf_version) || 1,
      subido_en: origen.erp_actualizado_en || origen.subido_en || '',
      subido_por: origen.subido_por || ''
    });
  }
  if (hist.length) destino.historial_pdfs = hist.slice(-20);
}

function claveRequerimientoProyecto_(p) {
  if (!p || typeof p !== 'object') return '';
  var req = String(p.requerimiento || '').replace(/\s+/g, ' ').trim().toUpperCase().replace(/[^0-9A-Za-z_-]+/g, '');
  if (req) return req;
  return String(p.id || '').trim().toUpperCase();
}

function normalizarProyectoEntrada_(p, archivoPdf, legajo, usuario, ahora) {
  if (!p || typeof p !== 'object') return null;
  var codigo = normalizarCodigoProyecto_(p.codigo);
  var tieneCodigo = !!codigo && p.tiene_codigo !== false;
  var req = String(p.requerimiento || '').replace(/\s+/g, ' ').trim().toUpperCase().slice(0, 60);
  var reqId = req.replace(/[^0-9A-Za-z_-]+/g, '');
  var id = String(p.id || '').replace(/[^0-9A-Za-z_.-]/g, '').slice(0, 120);
  if (tieneCodigo) {
    if (!id) id = reqId ? (codigo + '__' + reqId) : codigo;
  } else {
    if (reqId) id = 'SIN-COD__' + reqId;
    else if (!id) return null;
  }
  if (!id) return null;
  var itemsRaw = Array.isArray(p.items) ? p.items : [];
  var items = [];
  for (var i = 0; i < itemsRaw.length; i++) {
    var it = itemsRaw[i] || {};
    var mat = norm_(it.matricula).slice(0, 24);
    if (!mat) continue;
    var tot = Math.max(0, Number(String(it.cantidad_total === undefined ? 0 : it.cantidad_total).replace(',', '.')) || 0);
    var ent = Math.max(0, Number(String(it.cantidad_entregada_pdf === undefined ? 0 : it.cantidad_entregada_pdf).replace(',', '.')) || 0);
    var pendRaw = it.cantidad_pendiente_pdf;
    var pend = (pendRaw === undefined || pendRaw === null)
      ? Math.max(0, tot - ent)
      : Math.max(0, Number(String(pendRaw).replace(',', '.')) || 0);
    var lineaNorm = normalizarLineaProyecto_(it.linea);
    var origen = [];
    if (Array.isArray(it.lineas_origen)) {
      for (var oi = 0; oi < it.lineas_origen.length; oi++) {
        var on = normalizarLineaProyecto_(it.lineas_origen[oi]);
        if (on !== null && origen.indexOf(on) < 0) origen.push(on);
      }
      origen.sort(function (a, b) { return a - b; });
    }
    var itemNorm = {
      linea: lineaNorm,
      matricula: mat,
      descripcion: String(it.descripcion || '').replace(/\s+/g, ' ').trim().slice(0, 200),
      um: String(it.um || 'Pieza').replace(/\s+/g, ' ').trim().slice(0, 24) || 'Pieza',
      en_maestro: it.en_maestro !== false,
      cantidad_total: Math.round(tot * 1000) / 1000,
      cantidad_entregada_pdf: Math.round(ent * 1000) / 1000,
      cantidad_pendiente_pdf: Math.round(pend * 1000) / 1000
    };
    if (origen.length > 1) itemNorm.lineas_origen = origen;
    items.push(itemNorm);
  }
  var lineasUsadas = {};
  for (var lu = 0; lu < items.length; lu++) {
    if (items[lu].linea !== null) lineasUsadas[items[lu].linea] = true;
  }
  for (var li = 0; li < items.length; li++) {
    if (items[li].linea === null) {
      var sig = li + 1;
      while (lineasUsadas[sig]) sig++;
      lineasUsadas[sig] = true;
      items[li].linea = sig;
    }
  }
  if (!items.length) return null;
  return {
    id: id,
    codigo: tieneCodigo ? codigo : '',
    requerimiento: req,
    fecha_requisicion: String(p.fecha_requisicion || '').replace(/\s+/g, ' ').trim().slice(0, 32),
    referencia: String(p.referencia || '').replace(/\s+/g, ' ').trim().slice(0, 200),
    tiene_codigo: tieneCodigo,
    cuenta: tieneCodigo ? '1555111' : '',
    centro_costo: tieneCodigo ? '0642' : '',
    ubicacion: tieneCodigo ? '1551' : '',
    uso_en_entrega: true,
    imputacion_en_entrega: !tieneCodigo,
    archivo_pdf: archivoPdf,
    pdf_version: 1,
    corte_en: '',
    subido_por: String(usuario || NOMBRES_POR_LEGAJO[legajo] || legajo).slice(0, 80),
    subido_legajo: legajo,
    subido_en: ahora,
    cargado_por_encargado: esEncargado_(legajo),
    items: items
  };
}

function leerIndiceProyectosGitHub_() {
  if (!GH_TOKEN) return { ok: false, motivo: 'sin_token_github' };
  var lect = ghLeerArchivo_(PROYECTOS_INDICE_RUTA);
  if (!lect.ok) return { ok: false, motivo: 'error_github', detalle: lect.detalle || '' };
  if (!lect.existe || !lect.texto) {
    return { ok: true, version: 1, app_version: '2.11', actualizado_en: '', proyectos: [], eliminados: [] };
  }
  try {
    var data = JSON.parse(lect.texto);
    return {
      ok: true,
      version: Number(data.version) || 1,
      app_version: '2.11',
      actualizado_en: String(data.actualizado_en || ''),
      proyectos: Array.isArray(data.proyectos) ? data.proyectos : [],
      eliminados: Array.isArray(data.eliminados) ? data.eliminados : []
    };
  } catch (e) {
    return { ok: false, motivo: 'indice_corrupto', detalle: String(e) };
  }
}

function clavesProyectoSet_(lista) {
  var set = {};
  for (var i = 0; i < (lista || []).length; i++) {
    var p = lista[i];
    if (!p) continue;
    var idU = String(p.id || '').trim().toUpperCase();
    var cr = claveRequerimientoProyecto_(p);
    if (idU) set[idU] = true;
    if (cr) set[cr] = true;
    if (Array.isArray(p.ids_anteriores)) {
      for (var ai = 0; ai < p.ids_anteriores.length; ai++) {
        var au = String(p.ids_anteriores[ai] || '').trim().toUpperCase();
        if (au) set[au] = true;
      }
    }
  }
  return set;
}

function cargarProyectoGitHub_(datos) {
  if (!GH_TOKEN) return { ok: false, motivo: 'sin_token_github' };
  var legajo = norm_(datos.legajo);
  if (!legajo) return { ok: false, motivo: 'falta_legajo' };
  if (!puedeCargarProyectos_(legajo)) {
    return {
      ok: false,
      motivo: 'no_autorizado',
      detalle: 'Solo Enzo Eckert (leg. 11123) y Leandro Vera (leg. 10246) pueden cargar listados de proyectos.'
    };
  }
  var usuario = String(datos.usuario || NOMBRES_POR_LEGAJO[legajo] || '').trim();
  var nombreArchivo = sanitizarNombreArchivo_(datos.nombre_archivo);
  if (!nombreArchivo) return { ok: false, motivo: 'nombre_archivo_invalido' };
  var b64 = String(datos.archivo_base64 || '').replace(/^data:[^;]+;base64,/, '').replace(/\s/g, '');
  if (!b64) return { ok: false, motivo: 'falta_archivo' };
  if (b64.length > MAX_PDF_BASE64_LEN) return { ok: false, motivo: 'archivo_muy_grande' };

  var esCargaEncargado = esEncargado_(legajo);
  var esSoloNuevos = esCargaSoloNuevos_(legajo);
  // Solo el encargado de almacén (Eckert) puede dar de baja obras ausentes del PDF.
  var sincronizarCompleto = esCargaEncargado && !!datos.sincronizar_completo;
  var clavesRaw = Array.isArray(datos.claves_presentes) ? datos.claves_presentes : [];
  var clavesPresentes = [];
  var presentesSet = {};
  for (var ck = 0; ck < clavesRaw.length; ck++) {
    var vck = String(clavesRaw[ck] || '').trim().toUpperCase();
    if (vck && !presentesSet[vck]) {
      presentesSet[vck] = true;
      clavesPresentes.push(vck);
    }
  }

  var listaRaw = Array.isArray(datos.proyectos) ? datos.proyectos : [];
  if (!listaRaw.length && !(sincronizarCompleto && clavesPresentes.length)) {
    return { ok: false, motivo: 'sin_proyectos' };
  }

  var nombreOperador = String(usuario || NOMBRES_POR_LEGAJO[legajo] || legajo).slice(0, 80);
  var rutaPdf = PROYECTOS_PDF_DIR + '/' + nombreArchivo;
  var ahora = ahoraTextoAr_();
  var loteId = 'sync-' + Date.now();
  var nuevos = [];
  for (var i = 0; i < listaRaw.length; i++) {
    var normP = normalizarProyectoEntrada_(listaRaw[i], rutaPdf, legajo, usuario, ahora);
    if (normP) {
      nuevos.push(normP);
      var nidU = String(normP.id || '').trim().toUpperCase();
      var ncr = claveRequerimientoProyecto_(normP);
      if (nidU && !presentesSet[nidU]) { presentesSet[nidU] = true; clavesPresentes.push(nidU); }
      if (ncr && !presentesSet[ncr]) { presentesSet[ncr] = true; clavesPresentes.push(ncr); }
    }
  }
  if (!nuevos.length && !(sincronizarCompleto && clavesPresentes.length)) {
    return { ok: false, motivo: 'sin_items_proyecto' };
  }

  var lock = null;
  try {
    if (typeof LockService !== 'undefined' && LockService.getScriptLock) {
      lock = LockService.getScriptLock();
      lock.waitLock(25000);
    }
  } catch (e) {
    return { ok: false, motivo: 'ocupado', detalle: 'Otro usuario está subiendo un proyecto. Intentá en unos segundos.' };
  }

  function construirMapasExistentes_(lista) {
    var porId = {};
    var porReqLista = {};
    var porCodigoLista = {};
    for (var j = 0; j < lista.length; j++) {
      var item = lista[j];
      if (!item) continue;
      if (item.id) porId[String(item.id).trim().toUpperCase()] = j;
      var cr = claveRequerimientoProyecto_(item);
      if (cr) {
        if (!porReqLista[cr]) porReqLista[cr] = [];
        porReqLista[cr].push(j);
      }
      var cod = codigoEfectivoProyecto_(item);
      if (cod) {
        if (!porCodigoLista[cod]) porCodigoLista[cod] = [];
        porCodigoLista[cod].push(j);
      }
    }
    // Registrar ids_anteriores sin pisar ids canónicos actuales
    for (var j2 = 0; j2 < lista.length; j2++) {
      var it2 = lista[j2];
      if (!it2 || !Array.isArray(it2.ids_anteriores)) continue;
      for (var ai = 0; ai < it2.ids_anteriores.length; ai++) {
        var au = String(it2.ids_anteriores[ai] || '').trim().toUpperCase();
        if (au && porId[au] === undefined) porId[au] = j2;
      }
    }
    return { porId: porId, porReqLista: porReqLista, porCodigoLista: porCodigoLista };
  }

  function fusionarErpProyecto_(prev, nuevo, rutaPdfNuevo, ahoraTs, opts) {
    opts = opts || {};
    var sobrescribirEncargado = !!opts.sobrescribirEncargado;
    var verPrev = Number(prev && prev.pdf_version) || 1;
    var nuevaVer = verPrev + 1;
    var copia = JSON.parse(JSON.stringify(prev));
    var itemsPrev = Array.isArray(copia.items) ? copia.items : [];
    var porMat = {};
    var usadas = {};
    var maxLinea = 0;
    for (var i = 0; i < itemsPrev.length; i++) {
      var pit0 = itemsPrev[i];
      if (!pit0) continue;
      var m0 = norm_(pit0.matricula);
      if (m0) porMat[m0] = i;
      var ln0 = Number(pit0.linea);
      if (ln0 >= 1 && Math.floor(ln0) === ln0) {
        usadas[ln0] = true;
        if (ln0 > maxLinea) maxLinea = ln0;
      }
    }
    var actualizados = 0;
    var agregados = 0;
    var eliminadosItems = 0;
    var cambioMeta = false;
    var tomaTitularidad = sobrescribirEncargado && !esProyectoDeEncargado_(prev);
    var entrantes = Array.isArray(nuevo && nuevo.items) ? nuevo.items : [];
    var matsEntrantes = {};
    for (var j = 0; j < entrantes.length; j++) {
      var nit = entrantes[j];
      if (!nit) continue;
      var mat = norm_(nit.matricula);
      if (!mat) continue;
      matsEntrantes[mat] = true;
      var totN = Math.round((Number(nit.cantidad_total) || 0) * 1000) / 1000;
      var entN = Math.round((Number(nit.cantidad_entregada_pdf) || 0) * 1000) / 1000;
      var pendN = (nit.cantidad_pendiente_pdf !== undefined && nit.cantidad_pendiente_pdf !== null)
        ? Math.round((Number(nit.cantidad_pendiente_pdf) || 0) * 1000) / 1000
        : Math.max(0, Math.round((totN - entN) * 1000) / 1000);
      if (porMat[mat] !== undefined) {
        var pit = itemsPrev[porMat[mat]];
        var totP = Number(pit.cantidad_total) || 0;
        var entP = Number(pit.cantidad_entregada_pdf) || 0;
        var pendP = (pit.cantidad_pendiente_pdf !== undefined && pit.cantidad_pendiente_pdf !== null)
          ? Number(pit.cantidad_pendiente_pdf)
          : Math.max(0, Math.round((totP - entP) * 1000) / 1000);
        var cambioEnt = Math.abs(entN - entP) > 1e-6;
        var cambioPend = Math.abs(pendN - pendP) > 1e-6;
        var cambioTot = Math.abs(totN - totP) > 1e-6;
        if (cambioEnt || cambioPend || cambioTot) {
          pit.cantidad_total = totN;
          pit.cantidad_entregada_pdf = entN;
          pit.cantidad_pendiente_pdf = pendN;
          // Solo avanzar corte_version cuando ERP realmente registró/cambió entregas.
          // Si solo cambió el total sin entregas ERP, se conserva lo solicitado en la app.
          if (cambioEnt || (pendN <= 0 && entN > 0 && pendP > 0)) {
            pit.corte_version = nuevaVer;
            pit.erp_actualizado_en = ahoraTs;
            var cortes = Array.isArray(pit.erp_cortes) ? pit.erp_cortes.slice() : [];
            var deltaEnt = Math.round((entN - entP) * 1000) / 1000;
            cortes.push({ ver: nuevaVer, ent_antes: entP, ent_despues: entN, delta: deltaEnt, en: ahoraTs });
            pit.erp_cortes = cortes.slice(-20);
          }
          actualizados++;
        }
        if (sobrescribirEncargado) {
          var descN = String(nit.descripcion || '').replace(/\s+/g, ' ').trim().slice(0, 200);
          if (descN && descN !== String(pit.descripcion || '').trim()) { pit.descripcion = descN; cambioMeta = true; }
          var umN = String(nit.um || '').replace(/\s+/g, ' ').trim().slice(0, 24);
          if (umN && umN !== String(pit.um || '').trim()) { pit.um = umN; cambioMeta = true; }
          if (nit.en_maestro !== undefined && !!nit.en_maestro !== (pit.en_maestro !== false)) {
            pit.en_maestro = !!nit.en_maestro; cambioMeta = true;
          }
          var lnN = normalizarLineaProyecto_(nit.linea);
          if (lnN !== null && lnN !== pit.linea) { pit.linea = lnN; cambioMeta = true; }
          if (Array.isArray(nit.lineas_origen) && nit.lineas_origen.length > 1) {
            pit.lineas_origen = nit.lineas_origen.slice();
          } else {
            delete pit.lineas_origen;
          }
        }
      } else {
        var nuevoIt = JSON.parse(JSON.stringify(nit));
        var ln = normalizarLineaProyecto_(nuevoIt.linea);
        if (ln === null || (!sobrescribirEncargado && usadas[ln])) {
          ln = maxLinea + 1;
        }
        usadas[ln] = true;
        if (ln > maxLinea) maxLinea = ln;
        nuevoIt.linea = ln;
        nuevoIt.matricula = mat;
        nuevoIt.cantidad_total = totN;
        nuevoIt.cantidad_entregada_pdf = entN;
        nuevoIt.cantidad_pendiente_pdf = pendN;
        if (entN > 0) {
          nuevoIt.corte_version = nuevaVer;
          nuevoIt.erp_actualizado_en = ahoraTs;
        }
        porMat[mat] = itemsPrev.length;
        itemsPrev.push(nuevoIt);
        agregados++;
      }
    }
    if (sobrescribirEncargado) {
      var filtrados = [];
      for (var fi = 0; fi < itemsPrev.length; fi++) {
        var mf = norm_(itemsPrev[fi] && itemsPrev[fi].matricula);
        if (mf && matsEntrantes[mf]) filtrados.push(itemsPrev[fi]);
        else eliminadosItems++;
      }
      filtrados.sort(function (a, b) { return (Number(a.linea) || 999999) - (Number(b.linea) || 999999); });
      itemsPrev = filtrados;
      if (esEntradaFechaCorrupta_(prev) && nuevo && nuevo.id && !esEntradaFechaCorrupta_(nuevo)) {
        var idAnteriorCorrupto = prev.id;
        copia.id = String(nuevo.id).trim();
        agregarIdsAnteriores_(copia, [idAnteriorCorrupto]);
        cambioMeta = true;
      }
      var codNuevo = normalizarCodigoProyecto_(nuevo.codigo);
      if (codNuevo && nuevo.tiene_codigo !== false && (codNuevo !== normalizarCodigoProyecto_(copia.codigo) || esEntradaFechaCorrupta_(copia))) {
        copia.codigo = codNuevo;
        copia.tiene_codigo = true;
        copia.cuenta = '1555111';
        copia.centro_costo = '0642';
        copia.ubicacion = '1551';
        copia.imputacion_en_entrega = false;
        cambioMeta = true;
      }
      var reqNuevo = String(nuevo.requerimiento || '').replace(/\s+/g, ' ').trim().toUpperCase().slice(0, 60);
      if (reqNuevo && reqNuevo !== String(copia.requerimiento || '').trim().toUpperCase()) { copia.requerimiento = reqNuevo; cambioMeta = true; }
      var fecNuevo = String(nuevo.fecha_requisicion || '').replace(/\s+/g, ' ').trim().slice(0, 32);
      if (fecNuevo && fecNuevo !== String(copia.fecha_requisicion || '').trim()) { copia.fecha_requisicion = fecNuevo; cambioMeta = true; }
      var refNuevo = String(nuevo.referencia || '').replace(/\s+/g, ' ').trim().slice(0, 200);
      if (refNuevo && refNuevo !== String(copia.referencia || '').trim()) { copia.referencia = refNuevo; cambioMeta = true; }
    }
    var hayCambioItems = actualizados > 0 || agregados > 0 || eliminadosItems > 0;
    if (!hayCambioItems && !cambioMeta && !tomaTitularidad) {
      return { cambio: false, proyecto: prev, items_actualizados: 0, items_agregados: 0, items_eliminados: 0, sobrescrito_encargado: false };
    }
    copia.items = itemsPrev;
    copia.pdf_version = hayCambioItems ? nuevaVer : verPrev;
    copia.erp_actualizado_en = ahoraTs;
    if (sobrescribirEncargado) {
      copia.subido_por = String(opts.usuario || copia.subido_por || '').slice(0, 80);
      copia.subido_legajo = norm_(opts.legajo || copia.subido_legajo);
      copia.cargado_por_encargado = true;
    }
    if (rutaPdfNuevo && (rutaPdfNuevo !== prev.archivo_pdf || tomaTitularidad)) {
      var hist = Array.isArray(prev.historial_pdfs) ? prev.historial_pdfs.slice() : [];
      if (prev.archivo_pdf) {
        hist.push({
          archivo_pdf: prev.archivo_pdf,
          pdf_version: verPrev,
          subido_en: prev.erp_actualizado_en || prev.subido_en || '',
          subido_por: prev.subido_por || ''
        });
      }
      copia.historial_pdfs = hist.slice(-20);
      copia.archivo_pdf = rutaPdfNuevo;
    }
    return {
      cambio: true, proyecto: copia, items_actualizados: actualizados, items_agregados: agregados,
      items_eliminados: eliminadosItems, sobrescrito_encargado: sobrescribirEncargado
    };
  }

  function clasificarLote_(listaCand, listaExist, rutaPdfNuevo) {
    var mapas = construirMapasExistentes_(listaExist);
    var agregar = [];
    var actualizar = [];
    var omitidos = [];
    var protegidos = [];
    var unificados = [];
    var absorberIdx = {};
    var vistos = {};
    var idxUsados = {};
    var itemsActualizados = 0;
    var itemsAgregados = 0;
    var itemsEliminados = 0;
    var sobrescritosEncargado = 0;

    // Deduplicar lote entrante y contar cuántas entradas tiene cada código de obra
    var loteUnico = [];
    var cantNuevosPorCodigo = {};
    for (var nc = 0; nc < listaCand.length; nc++) {
      var cand0 = listaCand[nc];
      if (!cand0) continue;
      var id0 = String(cand0.id || '').trim().toUpperCase();
      var cr0 = claveRequerimientoProyecto_(cand0);
      var cl0 = cr0 || id0;
      if (cl0 && vistos[cl0]) continue;
      if (cl0) vistos[cl0] = true;
      loteUnico.push(cand0);
      var cod0 = (cand0.tiene_codigo !== false) ? normalizarCodigoProyecto_(cand0.codigo) : '';
      if (cod0) cantNuevosPorCodigo[cod0] = (cantNuevosPorCodigo[cod0] || 0) + 1;
    }

    // MODO SOLO NUEVOS (Vera, 10246): nunca sobrescribe ni elimina; discrimina por código de obra (o req/id si es NULL).
    if (esSoloNuevos) {
      for (var sv = 0; sv < loteUnico.length; sv++) {
        var npv = loteUnico[sv];
        var idV = String(npv.id || '').trim().toUpperCase();
        var crV = claveRequerimientoProyecto_(npv);
        var codV = (npv.tiene_codigo !== false) ? normalizarCodigoProyecto_(npv.codigo) : '';
        var coincidencias = [];
        if (codV && mapas.porCodigoLista[codV]) coincidencias = coincidencias.concat(mapas.porCodigoLista[codV]);
        if (crV && mapas.porReqLista[crV]) coincidencias = coincidencias.concat(mapas.porReqLista[crV]);
        if (idV && mapas.porId[idV] !== undefined) coincidencias.push(mapas.porId[idV]);
        if (coincidencias.length) {
          var etiqV = npv.requerimiento || codV || npv.id;
          var tieneEnc = false;
          for (var ci = 0; ci < coincidencias.length; ci++) {
            if (esProyectoDeEncargado_(listaExist[coincidencias[ci]])) { tieneEnc = true; break; }
          }
          if (tieneEnc) protegidos.push(etiqV);
          omitidos.push(etiqV);
          continue;
        }
        var copiaV = JSON.parse(JSON.stringify(npv));
        copiaV.archivo_pdf = rutaPdfNuevo;
        copiaV.cargado_por_encargado = false;
        agregar.push(copiaV);
      }
      return {
        agregar: agregar, actualizar: [], eliminar: [], unificados: [], absorberIdx: {},
        omitidos: omitidos, protegidos_encargado: protegidos,
        items_actualizados: 0, items_agregados: 0, items_eliminados: 0, sobrescritos_encargado: 0
      };
    }

    // MODO ENCARGADO DE ALMACÉN (Eckert, 11123): prevalece siempre y unifica obras duplicadas.
    function elegirMejorIndice_(idxs, np) {
      if (!idxs || !idxs.length) return -1;
      var crN = claveRequerimientoProyecto_(np);
      var idN = String(np.id || '').trim().toUpperCase();
      var mejor = -1;
      var mejorPunt = -1;
      for (var k = 0; k < idxs.length; k++) {
        var ix = idxs[k];
        if (idxUsados[ix] || !listaExist[ix]) continue;
        var ep = listaExist[ix];
        var punt = 0;
        if (!esEntradaFechaCorrupta_(ep)) punt += 100;
        if (crN && claveRequerimientoProyecto_(ep) === crN) punt += 40;
        if (idN && String(ep.id || '').trim().toUpperCase() === idN) punt += 20;
        else if (idN && proyectoContieneId_(ep, idN)) punt += 10;
        if (esProyectoDeEncargado_(ep)) punt += 5;
        if (punt > mejorPunt) { mejorPunt = punt; mejor = ix; }
      }
      return mejor;
    }

    var targetsPorCodigo = {};
    var targetsPorReq = {};
    function registrarTarget_(t, np) {
      var codT = (np.tiene_codigo !== false) ? normalizarCodigoProyecto_(np.codigo) : '';
      var crT = claveRequerimientoProyecto_(np);
      if (codT) {
        if (!targetsPorCodigo[codT]) targetsPorCodigo[codT] = [];
        targetsPorCodigo[codT].push(t);
      }
      if (crT && !targetsPorReq[crT]) targetsPorReq[crT] = t;
    }

    // Pasada 1: emparejamiento primario de cada requerimiento cargado por Eckert
    for (var n = 0; n < loteUnico.length; n++) {
      var np = loteUnico[n];
      var idU = String(np.id || '').trim().toUpperCase();
      var cr = claveRequerimientoProyecto_(np);
      var codCand = (np.tiene_codigo !== false) ? normalizarCodigoProyecto_(np.codigo) : '';
      var idxPrev = cr ? elegirMejorIndice_(mapas.porReqLista[cr], np) : -1;
      if (idxPrev < 0 && idU && mapas.porId[idU] !== undefined && !idxUsados[mapas.porId[idU]]) {
        idxPrev = mapas.porId[idU];
      }
      if (idxPrev < 0 && codCand && cantNuevosPorCodigo[codCand] === 1 && mapas.porCodigoLista[codCand]) {
        // Solo emparejar por código único con entradas no-encargado, corruptas o sin req distinto
        var poolCod = [];
        var listaC = mapas.porCodigoLista[codCand];
        for (var pc = 0; pc < listaC.length; pc++) {
          var epc = listaExist[listaC[pc]];
          if (!epc || idxUsados[listaC[pc]]) continue;
          var eReqC = claveRequerimientoProyecto_(epc);
          var esBare = !String(epc.requerimiento || '').trim() || eReqC === codCand;
          if (!esProyectoDeEncargado_(epc) || esEntradaFechaCorrupta_(epc) || esBare || (cr && eReqC === cr)) {
            poolCod.push(listaC[pc]);
          }
        }
        idxPrev = elegirMejorIndice_(poolCod, np);
      }
      if (idxPrev >= 0) {
        idxUsados[idxPrev] = true;
        var prevP = listaExist[idxPrev];
        var res = fusionarErpProyecto_(prevP, np, rutaPdfNuevo, ahora, {
          sobrescribirEncargado: true,
          usuario: nombreOperador,
          legajo: legajo
        });
        if (res.cambio) {
          var updObj = {
            idx: idxPrev, proyecto: res.proyecto,
            items_actualizados: res.items_actualizados, items_agregados: res.items_agregados,
            items_eliminados: res.items_eliminados || 0
          };
          actualizar.push(updObj);
          itemsActualizados += res.items_actualizados;
          itemsAgregados += res.items_agregados;
          itemsEliminados += (res.items_eliminados || 0);
          if (res.sobrescrito_encargado) sobrescritosEncargado++;
          registrarTarget_({ tipo: 'upd', idx: idxPrev, updObj: updObj, ref: res.proyecto, cambiado: true, etiq: np.requerimiento || np.codigo || np.id }, np);
        } else {
          var etiqOm = np.requerimiento || np.codigo || np.id;
          omitidos.push(etiqOm);
          registrarTarget_({ tipo: 'upd', idx: idxPrev, updObj: null, ref: prevP, cambiado: false, etiq: etiqOm }, np);
        }
        continue;
      }
      var copiaNuevo = JSON.parse(JSON.stringify(np));
      copiaNuevo.archivo_pdf = rutaPdfNuevo;
      copiaNuevo.cargado_por_encargado = true;
      agregar.push(copiaNuevo);
      registrarTarget_({ tipo: 'add', idx: -1, updObj: null, ref: copiaNuevo, cambiado: true, etiq: np.requerimiento || np.codigo || np.id }, np);
    }

    // Pasada 2: unificar/absorber duplicados remanentes (fechas corruptas, req vacío/bare, mismo req, o entradas de otros usuarios para el mismo código)
    for (var ux = 0; ux < listaExist.length; ux++) {
      if (idxUsados[ux]) continue;
      var epu = listaExist[ux];
      if (!epu) continue;
      var uId = String(epu.id || '').trim().toUpperCase();
      var uReq = claveRequerimientoProyecto_(epu);
      var uCod = codigoEfectivoProyecto_(epu);
      var uCorrupta = esEntradaFechaCorrupta_(epu);
      var uBare = !String(epu.requerimiento || '').trim() || (uCod && uReq === uCod);
      var target = null;
      if (uCod && targetsPorCodigo[uCod] && targetsPorCodigo[uCod].length) {
        var candsT = targetsPorCodigo[uCod];
        var debeAbsorber = uCorrupta || uBare || (uReq && !!targetsPorReq[uReq]) || !esProyectoDeEncargado_(epu);
        if (debeAbsorber && !(uId && presentesSet[uId] && !uCorrupta && esProyectoDeEncargado_(epu))) {
          if (uReq && targetsPorReq[uReq]) {
            target = targetsPorReq[uReq];
          } else {
            var uFec = String(epu.fecha_requisicion || '').trim().toUpperCase();
            target = candsT[0];
            for (var ti = 0; ti < candsT.length; ti++) {
              var tFec = String((candsT[ti].ref && candsT[ti].ref.fecha_requisicion) || '').trim().toUpperCase();
              if (uFec && tFec && uFec === tFec) { target = candsT[ti]; break; }
            }
          }
        }
      } else if (!uCod && uReq && uReq !== 'NULL' && targetsPorReq[uReq]) {
        target = targetsPorReq[uReq];
      }
      if (!target) continue;
      if (target.tipo === 'upd' && !target.cambiado) {
        target.ref = JSON.parse(JSON.stringify(listaExist[target.idx]));
        target.ref.cargado_por_encargado = true;
        target.updObj = { idx: target.idx, proyecto: target.ref, items_actualizados: 0, items_agregados: 0, items_eliminados: 0 };
        actualizar.push(target.updObj);
        target.cambiado = true;
        var posOm = omitidos.indexOf(target.etiq);
        if (posOm >= 0) omitidos.splice(posOm, 1);
      }
      var idsAbs = [];
      if (epu.id) idsAbs.push(epu.id);
      if (Array.isArray(epu.ids_anteriores)) idsAbs = idsAbs.concat(epu.ids_anteriores);
      agregarIdsAnteriores_(target.ref, idsAbs);
      fusionarHistorialPdfs_(target.ref, epu);
      target.ref.unificado_en = ahora;
      absorberIdx[ux] = true;
      unificados.push({ id: epu.id || '', codigo: epu.codigo || '', requerimiento: epu.requerimiento || '', en_id: target.ref.id || '' });
    }

    // Pasada 3: sincronizar_completo (solo Eckert) mueve obras ausentes a papelera
    var eliminar = [];
    if (sincronizarCompleto && clavesPresentes.length) {
      for (var ex = 0; ex < listaExist.length; ex++) {
        var ep = listaExist[ex];
        if (!ep || idxUsados[ex] || absorberIdx[ex]) continue;
        var eidU = String(ep.id || '').trim().toUpperCase();
        var ecr = claveRequerimientoProyecto_(ep);
        var estaEnPresentes = (eidU && presentesSet[eidU]) || (ecr && presentesSet[ecr]);
        if (!estaEnPresentes && Array.isArray(ep.ids_anteriores)) {
          for (var eai = 0; eai < ep.ids_anteriores.length; eai++) {
            var eau = String(ep.ids_anteriores[eai] || '').trim().toUpperCase();
            if (eau && presentesSet[eau]) { estaEnPresentes = true; break; }
          }
        }
        if (estaEnPresentes) continue;
        eliminar.push({ idx: ex, proyecto: ep });
      }
    }
    return {
      agregar: agregar, actualizar: actualizar, eliminar: eliminar,
      unificados: unificados, absorberIdx: absorberIdx,
      omitidos: omitidos, protegidos_encargado: protegidos,
      items_actualizados: itemsActualizados, items_agregados: itemsAgregados,
      items_eliminados: itemsEliminados, sobrescritos_encargado: sobrescritosEncargado
    };
  }

  try {
    // 1) Leer índice: agregar requerimientos nuevos, sobrescribir lo entregado en ERP
    //    (con corte_version por ítem modificado) y, si es PDF completo de obras aprobadas,
    //    mover las ausentes a la papelera (indice.eliminados) para poder deshacer.
    var lectIdx = ghLeerArchivo_(PROYECTOS_INDICE_RUTA);
    if (!lectIdx.ok) return { ok: false, motivo: 'error_github', detalle: lectIdx.detalle || '' };
    var indice = { version: 1, actualizado_en: '', proyectos: [], eliminados: [] };
    if (lectIdx.existe && lectIdx.texto) {
      try { indice = JSON.parse(lectIdx.texto); } catch (e) {}
      if (!Array.isArray(indice.proyectos)) indice.proyectos = [];
      if (!Array.isArray(indice.eliminados)) indice.eliminados = [];
    }

    var inicial = clasificarLote_(nuevos, indice.proyectos, rutaPdf);
    if (!inicial.agregar.length && !inicial.actualizar.length && !inicial.eliminar.length && !(inicial.unificados && inicial.unificados.length)) {
      return {
        ok: true,
        accion: 'proyecto_cargar',
        sin_cambios: true,
        guardados: [],
        actualizados: [],
        eliminados: [],
        unificados: [],
        omitidos: inicial.omitidos,
        protegidos_encargado: inicial.protegidos_encargado || [],
        items_actualizados: 0,
        items_agregados: 0,
        items_eliminados: 0,
        sobrescritos_encargado: 0,
        indice: indice
      };
    }

    // 2) Subir el PDF / Excel original a proyectos/pdfs/ (sin pisar archivos previos)
    var lectPdf = ghLeerArchivo_(rutaPdf);
    if (!lectPdf.ok) return { ok: false, motivo: 'error_github', detalle: lectPdf.detalle || '' };
    if (lectPdf.existe) {
      var mExt = nombreArchivo.match(/(\.[^.]+)$/);
      var ext = mExt ? mExt[1] : '.pdf';
      nombreArchivo = nombreArchivo.slice(0, nombreArchivo.length - ext.length) + '-' + Date.now() + ext;
      rutaPdf = PROYECTOS_PDF_DIR + '/' + nombreArchivo;
      inicial = clasificarLote_(nuevos, indice.proyectos, rutaPdf);
    }
    var todosTocados = inicial.agregar
      .concat(inicial.actualizar.map(function (a) { return a.proyecto; }))
      .concat(inicial.eliminar.map(function (e) { return e.proyecto; }));
    var etiquetas = todosTocados.map(function (np) { return np.requerimiento || np.codigo || np.id; }).slice(0, 3).join(', ');
    var resPdf = ghEscribirArchivo_(
      rutaPdf, b64,
      'Proyecto PDF: ' + etiquetas + (todosTocados.length > 3 ? ' (+' + (todosTocados.length - 3) + ')' : '') + ' · Legajo ' + legajo,
      ''
    );
    if (!resPdf.ok) {
      return { ok: false, motivo: 'error_subir_pdf', detalle: resPdf.detalle || ('HTTP ' + resPdf.code) };
    }

    // 3) Persistir nuevos, actualizaciones ERP y bajas en proyectos/indice.json (reintento ante 409)
    var intentos = 0;
    while (intentos < 3) {
      intentos++;
      if (intentos > 1) {
        lectIdx = ghLeerArchivo_(PROYECTOS_INDICE_RUTA);
        if (!lectIdx.ok) return { ok: false, motivo: 'error_github', detalle: lectIdx.detalle || '' };
        indice = (lectIdx.existe && lectIdx.texto) ? JSON.parse(lectIdx.texto) : { version: 1, proyectos: [], eliminados: [] };
        if (!Array.isArray(indice.proyectos)) indice.proyectos = [];
        if (!Array.isArray(indice.eliminados)) indice.eliminados = [];
        inicial = clasificarLote_(nuevos, indice.proyectos, rutaPdf);
        if (!inicial.agregar.length && !inicial.actualizar.length && !inicial.eliminar.length && !(inicial.unificados && inicial.unificados.length)) {
          return {
            ok: true,
            accion: 'proyecto_cargar',
            sin_cambios: true,
            guardados: [],
            actualizados: [],
            eliminados: [],
            unificados: [],
            omitidos: inicial.omitidos,
            protegidos_encargado: inicial.protegidos_encargado || [],
            items_actualizados: 0,
            items_agregados: 0,
            items_eliminados: 0,
            sobrescritos_encargado: 0,
            indice: indice
          };
        }
      }
      var guardados = [];
      var actualizados = [];
      var bajas = [];
      var papelera = Array.isArray(indice.eliminados) ? indice.eliminados.slice() : [];
      for (var u = 0; u < inicial.actualizar.length; u++) {
        var upd = inicial.actualizar[u];
        indice.proyectos[upd.idx] = upd.proyecto;
        actualizados.push(upd.proyecto);
      }
      var absMap = inicial.absorberIdx || {};
      var tieneAbs = Object.keys(absMap).length > 0;
      if (inicial.eliminar.length || tieneAbs) {
        var quitarIdx = {};
        for (var d = 0; d < inicial.eliminar.length; d++) quitarIdx[inicial.eliminar[d].idx] = true;
        var restantes = [];
        for (var r = 0; r < indice.proyectos.length; r++) {
          if (absMap[r]) continue; // absorbido al unificar: su id queda en ids_anteriores
          if (quitarIdx[r]) {
            var baja = JSON.parse(JSON.stringify(indice.proyectos[r]));
            baja.eliminado_en = ahora;
            baja.eliminado_por = usuario;
            baja.eliminado_legajo = legajo;
            baja.motivo_eliminacion = 'ausente_en_pdf_erp';
            baja.lote_eliminacion = loteId;
            papelera = papelera.filter(function (x) { return x && x.id !== baja.id; });
            papelera.push(baja);
            bajas.push(baja);
          } else {
            restantes.push(indice.proyectos[r]);
          }
        }
        indice.proyectos = restantes;
      }
      for (var n = 0; n < inicial.agregar.length; n++) {
        var npAdd = JSON.parse(JSON.stringify(inicial.agregar[n]));
        npAdd.archivo_pdf = rutaPdf;
        indice.proyectos.push(npAdd);
        guardados.push(npAdd);
      }
      // Si una obra presente/agregada estaba en la papelera, retirarla de eliminados
      var activosSet = clavesProyectoSet_(indice.proyectos);
      for (var kp in presentesSet) { if (presentesSet.hasOwnProperty(kp)) activosSet[kp] = true; }
      papelera = papelera.filter(function (x) {
        if (!x) return false;
        var xid = String(x.id || '').trim().toUpperCase();
        var xcr = claveRequerimientoProyecto_(x);
        return !(xid && activosSet[xid]) && !(xcr && activosSet[xcr]);
      });
      if (papelera.length) indice.eliminados = papelera.slice(-40);
      else delete indice.eliminados;
      indice.version = 1;
      indice.actualizado_en = ahora;
      indice.proyectos.sort(function (a, b) {
        return String((b && (b.erp_actualizado_en || b.subido_en)) || '').localeCompare(String((a && (a.erp_actualizado_en || a.subido_en)) || ''));
      });
      var unifLista = Array.isArray(inicial.unificados) ? inicial.unificados : [];
      var partesMsg = [];
      if (guardados.length) partesMsg.push('+' + guardados.length + ' nuevos');
      if (actualizados.length) partesMsg.push('~' + actualizados.length + (esCargaEncargado ? ' act. almacén' : ' act. ERP'));
      if (unifLista.length) partesMsg.push(unifLista.length + ' unif.');
      if (bajas.length) partesMsg.push('-' + bajas.length + ' bajas ERP');
      var jsonTexto = JSON.stringify(indice, null, 2) + '\n';
      var resIdx = ghEscribirArchivo_(
        PROYECTOS_INDICE_RUTA, ghCodificarUtf8_(jsonTexto),
        'Índice proyectos (' + partesMsg.join(', ') + '): ' + etiquetas + ' · Legajo ' + legajo,
        lectIdx.existe ? lectIdx.sha : ''
      );
      if (resIdx.ok) {
        return {
          ok: true,
          accion: 'proyecto_cargar',
          archivo_pdf: rutaPdf,
          guardados: guardados,
          actualizados: actualizados,
          eliminados: bajas,
          unificados: unifLista,
          lote_eliminacion: bajas.length ? loteId : '',
          omitidos: inicial.omitidos,
          protegidos_encargado: inicial.protegidos_encargado || [],
          items_actualizados: inicial.items_actualizados,
          items_agregados: inicial.items_agregados,
          items_eliminados: inicial.items_eliminados || 0,
          sobrescritos_encargado: inicial.sobrescritos_encargado || 0,
          indice: indice
        };
      }
      if (resIdx.code !== 409) {
        return { ok: false, motivo: 'error_guardar_indice', detalle: resIdx.detalle || ('HTTP ' + resIdx.code) };
      }
    }
    return { ok: false, motivo: 'conflicto_indice' };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

function eliminarProyectoGitHub_(datos) {
  if (!GH_TOKEN) return { ok: false, motivo: 'sin_token_github' };
  var operador = norm_(datos.legajo || datos.admin_legajo);
  if (!puedeDespachar_(operador)) return { ok: false, motivo: 'no_autorizado' };
  var pid = String(datos.proyecto_id || datos.id || '').trim();
  if (!pid) return { ok: false, motivo: 'falta_proyecto_id' };
  var definitivo = !!datos.definitivo;
  var nombreOp = String(datos.usuario || NOMBRES_POR_LEGAJO[operador] || operador).slice(0, 80);

  var lock = null;
  try {
    if (typeof LockService !== 'undefined' && LockService.getScriptLock) {
      lock = LockService.getScriptLock();
      lock.waitLock(25000);
    }
  } catch (e) {
    return { ok: false, motivo: 'ocupado' };
  }

  function recolectarPdfsUsados_(arr) {
    var mapa = {};
    for (var ui = 0; ui < (arr || []).length; ui++) {
      var xp = arr[ui];
      if (!xp) continue;
      if (xp.archivo_pdf) mapa[xp.archivo_pdf] = true;
      if (Array.isArray(xp.historial_pdfs)) {
        for (var uhi = 0; uhi < xp.historial_pdfs.length; uhi++) {
          var uhp = xp.historial_pdfs[uhi] && xp.historial_pdfs[uhi].archivo_pdf;
          if (uhp) mapa[uhp] = true;
        }
      }
    }
    return mapa;
  }

  try {
    var lectIdx = ghLeerArchivo_(PROYECTOS_INDICE_RUTA);
    if (!lectIdx.ok || !lectIdx.existe) return { ok: false, motivo: 'proyecto_inexistente' };
    var indice = JSON.parse(lectIdx.texto || '{"proyectos":[]}');
    var lista = Array.isArray(indice.proyectos) ? indice.proyectos : [];
    var papelera = Array.isArray(indice.eliminados) ? indice.eliminados : [];
    var idx = -1;
    for (var i = 0; i < lista.length; i++) {
      if (lista[i] && lista[i].id === pid) { idx = i; break; }
    }
    var idxPap = -1;
    if (idx < 0 && definitivo) {
      for (var k = 0; k < papelera.length; k++) {
        if (papelera[k] && papelera[k].id === pid) { idxPap = k; break; }
      }
    }
    if (idx < 0 && idxPap < 0) return { ok: false, motivo: 'proyecto_inexistente' };

    var eliminado = idx >= 0 ? lista.splice(idx, 1)[0] : papelera.splice(idxPap, 1)[0];
    var ahora = ahoraTextoAr_();
    var loteId = 'del-' + Date.now();
    var entradaElim = null;
    if (!definitivo) {
      entradaElim = JSON.parse(JSON.stringify(eliminado));
      entradaElim.eliminado_en = ahora;
      entradaElim.eliminado_por = nombreOp;
      entradaElim.eliminado_legajo = operador;
      entradaElim.motivo_eliminacion = 'manual';
      entradaElim.lote_eliminacion = loteId;
      papelera = papelera.filter(function (x) { return x && x.id !== pid; });
      papelera.push(entradaElim);
    }
    indice.version = 1;
    indice.actualizado_en = ahora;
    indice.proyectos = lista;
    if (papelera.length) indice.eliminados = papelera.slice(-40);
    else delete indice.eliminados;
    var msgCommit = (definitivo ? 'Proyecto eliminado definitivo: ' : 'Proyecto enviado a papelera: ') +
      (eliminado.codigo || eliminado.requerimiento || pid) + ' · Legajo ' + operador;
    var resIdx = ghEscribirArchivo_(
      PROYECTOS_INDICE_RUTA, ghCodificarUtf8_(JSON.stringify(indice, null, 2) + '\n'),
      msgCommit,
      lectIdx.sha
    );
    if (!resIdx.ok) return { ok: false, motivo: 'error_guardar_indice', detalle: resIdx.detalle || '' };

    // Solo borramos PDFs huérfanos en eliminación definitiva para permitir "Deshacer"
    if (definitivo && datos.borrar_archivo !== false) {
      var candidatosPdf = [];
      if (eliminado.archivo_pdf) candidatosPdf.push(eliminado.archivo_pdf);
      if (Array.isArray(eliminado.historial_pdfs)) {
        for (var hi = 0; hi < eliminado.historial_pdfs.length; hi++) {
          var hp = eliminado.historial_pdfs[hi] && eliminado.historial_pdfs[hi].archivo_pdf;
          if (hp && candidatosPdf.indexOf(hp) < 0) candidatosPdf.push(hp);
        }
      }
      var pdfsEnUso = recolectarPdfsUsados_(lista.concat(indice.eliminados || []));
      for (var ci = 0; ci < candidatosPdf.length; ci++) {
        var rutaCand = candidatosPdf[ci];
        if (!pdfsEnUso[rutaCand]) {
          var lp = ghLeerArchivo_(rutaCand);
          if (lp.ok && lp.existe && lp.sha) {
            ghBorrarArchivo_(rutaCand, 'Borra PDF sin uso: ' + rutaCand + ' · Legajo ' + operador, lp.sha);
          }
        }
      }
    }
    return {
      ok: true,
      accion: 'proyecto_eliminar',
      proyecto_id: pid,
      definitivo: definitivo,
      eliminado: entradaElim || eliminado,
      indice: indice
    };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

function restaurarProyectoGitHub_(datos) {
  if (!GH_TOKEN) return { ok: false, motivo: 'sin_token_github' };
  var operador = norm_(datos.legajo || datos.admin_legajo);
  if (!operador) return { ok: false, motivo: 'falta_legajo' };
  var ids = [];
  if (Array.isArray(datos.proyecto_ids)) {
    for (var i = 0; i < datos.proyecto_ids.length; i++) {
      var v = String(datos.proyecto_ids[i] || '').trim();
      if (v && ids.indexOf(v) < 0) ids.push(v);
    }
  }
  var unico = String(datos.proyecto_id || datos.id || '').trim();
  if (unico && ids.indexOf(unico) < 0) ids.push(unico);
  var lote = String(datos.lote_eliminacion || '').trim();
  if (!ids.length && !lote) return { ok: false, motivo: 'falta_proyecto_id' };

  var lock = null;
  try {
    if (typeof LockService !== 'undefined' && LockService.getScriptLock) {
      lock = LockService.getScriptLock();
      lock.waitLock(25000);
    }
  } catch (e) {
    return { ok: false, motivo: 'ocupado' };
  }

  try {
    var intentos = 0;
    while (intentos < 3) {
      intentos++;
      var lectIdx = ghLeerArchivo_(PROYECTOS_INDICE_RUTA);
      if (!lectIdx.ok || !lectIdx.existe) return { ok: false, motivo: 'proyecto_inexistente' };
      var indice = JSON.parse(lectIdx.texto || '{"proyectos":[]}');
      var lista = Array.isArray(indice.proyectos) ? indice.proyectos : [];
      var papelera = Array.isArray(indice.eliminados) ? indice.eliminados : [];
      var objetivos = [];
      var restantePap = [];
      for (var p = 0; p < papelera.length; p++) {
        var entry = papelera[p];
        if (!entry) continue;
        var coincide = (ids.length && ids.indexOf(String(entry.id || '').trim()) >= 0)
          || (lote && String(entry.lote_eliminacion || '').trim() === lote);
        if (coincide) objetivos.push(entry);
        else restantePap.push(entry);
      }
      if (!objetivos.length) return { ok: false, motivo: 'proyecto_no_en_papelera', indice: indice };
      var esGestor = puedeDespachar_(operador);
      if (!esGestor) {
        var todosPropios = objetivos.every(function (o) { return norm_(o.eliminado_legajo) === operador; });
        if (!todosPropios) return { ok: false, motivo: 'no_autorizado' };
      }
      var activosSet = clavesProyectoSet_(lista);
      var restaurados = [];
      var omitidos = [];
      for (var r = 0; r < objetivos.length; r++) {
        var limpio = JSON.parse(JSON.stringify(objetivos[r]));
        delete limpio.eliminado_en;
        delete limpio.eliminado_por;
        delete limpio.eliminado_legajo;
        delete limpio.motivo_eliminacion;
        delete limpio.lote_eliminacion;
        var idU = String(limpio.id || '').trim().toUpperCase();
        var cr = claveRequerimientoProyecto_(limpio);
        if ((idU && activosSet[idU]) || (cr && activosSet[cr])) {
          omitidos.push(limpio.requerimiento || limpio.codigo || limpio.id);
          continue;
        }
        if (idU) activosSet[idU] = true;
        if (cr) activosSet[cr] = true;
        lista.push(limpio);
        restaurados.push(limpio);
      }
      lista.sort(function (a, b) {
        return String((b && (b.erp_actualizado_en || b.subido_en)) || '').localeCompare(String((a && (a.erp_actualizado_en || a.subido_en)) || ''));
      });
      indice.version = 1;
      indice.actualizado_en = ahoraTextoAr_();
      indice.proyectos = lista;
      if (restantePap.length) indice.eliminados = restantePap;
      else delete indice.eliminados;
      var etiq = restaurados.map(function (x) { return x.codigo || x.requerimiento || x.id; }).slice(0, 3).join(', ') || 'papelera';
      var resIdx = ghEscribirArchivo_(
        PROYECTOS_INDICE_RUTA, ghCodificarUtf8_(JSON.stringify(indice, null, 2) + '\n'),
        'Proyecto(s) restaurado(s): ' + etiq + (restaurados.length > 3 ? ' (+' + (restaurados.length - 3) + ')' : '') + ' · Legajo ' + operador,
        lectIdx.sha
      );
      if (resIdx.ok) {
        return {
          ok: true,
          accion: 'proyecto_restaurar',
          restaurados: restaurados,
          omitidos: omitidos,
          indice: indice
        };
      }
      if (resIdx.code !== 409) {
        return { ok: false, motivo: 'error_guardar_indice', detalle: resIdx.detalle || ('HTTP ' + resIdx.code) };
      }
    }
    return { ok: false, motivo: 'conflicto_indice' };
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}

function json_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
