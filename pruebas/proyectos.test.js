#!/usr/bin/env node
'use strict';

const fs = require('fs');
const path = require('path');
const vm = require('vm');

const RAIZ = path.resolve(__dirname, '..');
const Nucleo = require(path.join(RAIZ, 'src', 'nucleo.js'));
const CODE_GS = fs.readFileSync(path.join(RAIZ, 'apps-script', 'Code.gs'), 'utf8');
const CODE_TXT = fs.readFileSync(path.join(RAIZ, 'Code.gs.txt'), 'utf8');
const APP_JS = fs.readFileSync(path.join(RAIZ, 'src', 'app.js'), 'utf8');
const INDEX_HTML = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');
const INDICE_REAL = JSON.parse(fs.readFileSync(path.join(RAIZ, 'proyectos', 'indice.json'), 'utf8'));

let pasan = 0;
let fallan = 0;
function ok(cond, msg) {
  if (cond) {
    pasan++;
    console.log('  ✓ ' + msg);
  } else {
    fallan++;
    console.error('  ✗ ' + msg);
  }
}

console.log('\n• Índice generado desde los PDFs (26P03M12 + diciembre 2026)');
{
  ok(INDICE_REAL.version === 1, 'versión 1 del índice');
  ok(Array.isArray(INDICE_REAL.proyectos) && INDICE_REAL.proyectos.length === 35, '35 proyectos/requerimientos cargados');
  ok(INDICE_REAL.proyectos.every(x => x.cargado_por_encargado === true && x.subido_legajo === '11123' && !Nucleo.esEntradaFechaCorruptaProyecto(x)), 'los 35 proyectos pertenecen a Eckert (11123) y no tienen códigos con forma de fecha');
  ok(!(INDICE_REAL.eliminados && INDICE_REAL.eliminados.length), 'índice regenerado sin duplicados en papelera');
  const p = INDICE_REAL.proyectos.find(x => x.id === '26P03M12__26P03M12_1');
  ok(!!p && p.id === '26P03M12__26P03M12_1', 'id = 26P03M12__26P03M12_1 presente e intacto');
  ok(p.codigo === '26P03M12' && p.tiene_codigo === true, 'código 26P03M12 con tiene_codigo=true');
  ok(/VALDEZ VALERIA/i.test(p.referencia), 'referencia contiene VALDEZ VALERIA');
  ok(p.cuenta === '1555111' && p.centro_costo === '0642' && p.ubicacion === '1551', 'imputación fija 1555111/0642/1551');
  ok(p.uso_en_entrega === true, 'uso diferido a la entrega');
  ok(p.items.length === 12, '12 materiales extraídos');
  ok(p.items.every(i => i.en_maestro === true), 'los 12 materiales existen en el Maestro');
  const cable = p.items.find(i => i.matricula === '03102013525');
  ok(cable && cable.cantidad_total === 74 && cable.cantidad_pendiente_pdf === 74 && /metro/i.test(cable.um),
     'matrícula 03102013525 = 74 Metro');
  ok(fs.existsSync(path.join(RAIZ, p.archivo_pdf)), 'PDF original almacenado en el repositorio');

  const pNull = INDICE_REAL.proyectos.find(x => x.id === 'SIN-COD__2563914');
  ok(!!pNull && pNull.codigo === '' && pNull.tiene_codigo === false && pNull.requerimiento === '2563914',
     'requerimiento NULL 2563914 queda SIN-COD__2563914 (no es obra)');
  ok(pNull.imputacion_en_entrega === true && pNull.uso_en_entrega === true && pNull.cuenta === '',
     'requerimiento NULL difiere toda la imputación a la entrega');
  ok(pNull.items.length === 1 && pNull.items[0].matricula === '01710003501' && pNull.items[0].cantidad_total === 4,
     'requerimiento 2563914 fusiona líneas 1+2 en 4 unidades');
  ok(INDICE_REAL.proyectos.every(x => fs.existsSync(path.join(RAIZ, x.archivo_pdf))),
     'todos los PDFs referenciados en indice.json existen en el repositorio');
  const totalItems = INDICE_REAL.proyectos.reduce((a, x) => a + x.items.length, 0);
  ok(totalItems === 1027, '1027 materiales únicos en total entre los 35 requerimientos');
  ok(['26P42M03__26P42M03_1','26P04M08__26P04M08_1','26P14M01__26P14M01_1','26P04M09__26P04M09_1','26P14M03__26P14M03_1'].every(id => INDICE_REAL.proyectos.some(x => x.id === id)), 'los 5 proyectos con pedidos PENDIENTE reales están presentes');
}

console.log('\n• Núcleo: parseo tabular, duplicados, sin código e imputación');
{
  ok(Nucleo.armarImputacionVisible('1555111', '0642', '1551', '', '26P03M12', true) === '1-E-1555111-0642-1551-PENDIENTE-26P03M12',
     'imputación preliminar muestra PENDIENTE en el Uso');
  ok(Nucleo.armarImputacionVisible('1555111', '0642', '1551', '3401', '26P03M12', false) === '1-E-1555111-0642-1551-3401-26P03M12',
     'imputación completa con Uso 3401');
  ok(Nucleo.parsearNumeroLocal('1.250,5') === 1250.5, 'parsea 1.250,5');
  ok(Nucleo.parsearNumeroLocal('74') === 74, 'parsea entero 74');
  ok(Nucleo.sanitizarNombrePdf('../raro:a*b.pdf') === 'raro a b.pdf', 'sanitiza nombre de archivo');

  const aoa = [
    ['Requerimiento', 'Proyecto', 'Fecha', 'Línea', 'Matrícula', 'Descripción', 'Cantidad Total', 'Cantidad entregada', 'Cantidad pendiente', 'Referencia'],
    ['26P99M01_1', '26P99M01', '01-nov-26', '1', '03102013525', 'Cable preensamblado', '50', '10', '40', 'OBRA PRUEBA'],
    ['26P99M01_1', '26P99M01', '01-nov-26', '2', '03102013525', 'Cable preensamblado', '20', '0', '20', 'OBRA PRUEBA'],
    ['REQ_SIN_1', '', '01-nov-26', '1', '99999999999', 'Material fuera de maestro', '5', '0', '5', 'SIN CODIGO REF']
  ];
  const maestro = [{ matricula: '03102013525', descripcion: 'Cable preensamblado', um: 'Metro' }];
  const res = Nucleo.parsearTablaProyecto(aoa, { nombreArchivo: 'lote.xlsx', maestro });
  ok(res.length === 2, 'agrupa en 2 proyectos');
  const conCod = res.find(p => p.tiene_codigo);
  const sinCod = res.find(p => !p.tiene_codigo);
  ok(conCod && conCod.items.length === 1 && conCod.items[0].cantidad_pendiente_pdf === 60 && conCod.items[0].cantidad_total === 70,
     'fusiona matrículas repetidas dentro del mismo requerimiento');
  ok(sinCod && sinCod.id === 'SIN-COD__REQ_SIN_1' && sinCod.cuenta === '' && sinCod.uso_en_entrega === true && sinCod.imputacion_en_entrega === true,
     'proyecto sin col. B queda SIN-COD__REQ_SIN_1 con imputación diferida');
  ok(sinCod.items[0].en_maestro === false, 'marca en_maestro=false cuando no existe en el Maestro');
  ok(['', 'NULL', 'null', 'NONE', 'N/A', '00000000', null, undefined].every(v => Nucleo.normalizarCodigoProyecto(v) === ''),
     'normalizarCodigoProyecto descarta NULL y centinelas');
  ok(Nucleo.armarImputacionVisible('', '', '', '', '00000000', true, true) === '1-E-PENDIENTE-PENDIENTE-PENDIENTE-PENDIENTE-00000000',
     'armarImputacionVisible con imputación diferida completa');
}

console.log('\n• Núcleo: cálculo de saldos, antiduplicados y corte ERP');
{
  const proy = {
    id: '26P03M12__26P03M12_1',
    codigo: '26P03M12',
    tiene_codigo: true,
    pdf_version: 1,
    corte_en: '',
    items: [
      { linea: '1', matricula: '03102013525', descripcion: 'Cable', um: 'Metro', cantidad_total: 74, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 74 },
      { linea: '2', matricula: '03001080024', descripcion: 'Poste', um: 'Pieza', cantidad_total: 2, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 2 }
    ]
  };
  const pedidos = [
    { nro: 'P-1', proyectoId: proy.id, estado: 'PENDIENTE', fecha: '2026-12-15', empleado: 'VERA', legajo: '10246', pdfVersion: 1,
      detalle: [{ matricula: '03102013525', cantidad: 20, cantidadEntregada: 0 }] },
    { nro: 'P-2', proyectoId: proy.id, estado: 'PARCIAL', fecha: '2026-12-16', empleado: 'MAIER', legajo: '12684', pdfVersion: 1,
      detalle: [{ matricula: '03102013525', cantidad: 30, cantidadEntregada: 10 }] },
    { nro: 'P-3', proyectoId: proy.id, estado: 'ANULADO', fecha: '2026-12-16', empleado: 'MATEO', legajo: '16088', pdfVersion: 1,
      detalle: [{ matricula: '03001080024', cantidad: 2, cantidadEntregada: 0 }] },
    { nro: 'P-MAN', proyectoId: '', obra: '26P03M12', estado: 'ENTREGADO', fecha: '2026-12-10', empleado: 'OTRO', legajo: '11188',
      detalle: [{ matricula: '03001080024', cantidad: 1, cantidadEntregada: 1 }] }
  ];
  const recientes = [
    { nro: 'P-1', proyectoId: proy.id, detalle: [{ matricula: '03102013525', cantidad: 20 }] }, // ya en Excel: deduplica
    { nro: 'P-4', proyectoId: proy.id, empleado: 'VERA', detalle: [{ matricula: '03102013525', cantidad: 14 }] } // local nuevo
  ];
  const est = Nucleo.calcularEstadoProyecto(proy, pedidos, recientes);
  const cable = est.items[0];
  const poste = est.items[1];
  ok(cable.entregada_app === 10, 'cable entregada_app = 10');
  ok(cable.en_curso_app === 54, 'cable en_curso_app = 20 (P-1) + 20 (P-2 pend) + 14 (P-4 local) = 54');
  ok(cable.disponible === 10, 'cable disponible = 74 - 10 - 54 = 10');
  ok(poste.disponible === 2, 'pedido ANULADO no descuenta saldo del poste');
  ok(est.pedidos_manuales_obra.length === 1 && est.pedidos_manuales_obra[0].nro === 'P-MAN',
     'detecta pedido manual previo con mismo código de obra como aviso');
  ok(est.resumen.sincronizando_count === 1, 'cuenta 1 pedido sincronizando (deduplicado P-1)');

  // Nuevo corte ERP (pdf_version = 2)
  const proyV2 = Object.assign({}, proy, {
    pdf_version: 2,
    corte_en: '2026-12-17 09:00:00',
    items: [{ linea: '1', matricula: '03102013525', descripcion: 'Cable', um: 'Metro', cantidad_total: 74, cantidad_entregada_pdf: 10, cantidad_pendiente_pdf: 64 }]
  });
  const pedidosV2 = [
    { nro: 'P-OLD', proyectoId: proy.id, estado: 'ENTREGADO', pdfVersion: 1, detalle: [{ matricula: '03102013525', cantidad: 10, cantidadEntregada: 10 }] },
    { nro: 'P-NEW', proyectoId: proy.id, estado: 'PENDIENTE', pdfVersion: 2, detalle: [{ matricula: '03102013525', cantidad: 5, cantidadEntregada: 0 }] }
  ];
  const estV2 = Nucleo.calcularEstadoProyecto(proyV2, pedidosV2, []);
  ok(estV2.items[0].disponible === 59 && estV2.items[0].entregada_app === 0,
     'corte ERP (v2) no resta dos veces las entregas de v1');

  // Corte ERP por ítem (corte_version): solo el ítem modificado ignora v1; el ítem sin cambios conserva su entrega v1
  const proyParcial = Object.assign({}, proy, {
    pdf_version: 2,
    corte_en: '',
    items: [
      { linea: 1, matricula: '03102013525', descripcion: 'Cable', um: 'Metro', cantidad_total: 74, cantidad_entregada_pdf: 10, cantidad_pendiente_pdf: 64, corte_version: 2 },
      { linea: 2, matricula: '03001080024', descripcion: 'Poste', um: 'Pieza', cantidad_total: 20, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 20 }
    ]
  });
  const pedidosParcial = [
    { nro: 'P-V1', proyectoId: proy.id, estado: 'ENTREGADO', pdfVersion: 1, detalle: [
      { matricula: '03102013525', cantidad: 10, cantidadEntregada: 10 },
      { matricula: '03001080024', cantidad: 5, cantidadEntregada: 5 }
    ] },
    { nro: 'P-V2', proyectoId: proy.id, estado: 'ENTREGADO', pdfVersion: 2, detalle: [
      { matricula: '03102013525', cantidad: 3, cantidadEntregada: 3 }
    ] }
  ];
  const estParc = Nucleo.calcularEstadoProyecto(proyParcial, pedidosParcial, []);
  ok(estParc.items[0].entregada_app === 3 && estParc.items[0].disponible === 61 && estParc.items[0].movimientos[0].anteriorCorte === true,
     'corte_version por ítem ignora v1 en ítem actualizado ERP y cuenta v2');
  ok(estParc.items[1].entregada_app === 5 && estParc.items[1].disponible === 15 && estParc.items[1].movimientos[0].anteriorCorte === false,
     'ítem sin cambios en ERP conserva entregas v1 hechas en la app');

  // resumirCambioErpProyecto
  const diffIgual = Nucleo.resumirCambioErpProyecto(proyParcial, proyParcial);
  ok(diffIgual.cambio === false && diffIgual.modificados.length === 0 && diffIgual.agregados.length === 0,
     'resumirCambioErpProyecto devuelve sin cambios cuando es idéntico');
  const diffCamb = Nucleo.resumirCambioErpProyecto(proyParcial, {
    items: [
      { matricula: '03102013525', descripcion: 'Cable', cantidad_total: 74, cantidad_entregada_pdf: 15, cantidad_pendiente_pdf: 59 },
      { matricula: '03999999999', descripcion: 'Extra', cantidad_total: 2, cantidad_entregada_pdf: 1, cantidad_pendiente_pdf: 1 }
    ]
  });
  ok(diffCamb.cambio === true && diffCamb.modificados.length === 1 && diffCamb.modificados[0].entregada_despues === 15
     && diffCamb.agregados.length === 1 && diffCamb.agregados[0].matricula === '03999999999',
     'resumirCambioErpProyecto detecta entregados modificados e ítems nuevos');
  // Prevalencia ERP sobre pedidos PENDIENTE/PARCIAL de la app (erp_cortes FIFO)
  {
    const baseErp = {
      id: '26P99M01__26P99M01_1', codigo: '26P99M01', requerimiento: '26P99M01_1',
      tiene_codigo: true, pdf_version: 2, corte_en: '',
      items: [
        // A: pedido 10 en v1, ERP entregó los 10 (pend=0) -> sobrescrito como Entregado por ERP
        { linea: 1, matricula: '00000000001', descripcion: 'Item A', um: 'Pieza', cantidad_total: 10, cantidad_entregada_pdf: 10, cantidad_pendiente_pdf: 0, corte_version: 2, erp_cortes: [{ ver: 2, ent_antes: 0, ent_despues: 10, delta: 10 }] },
        // B: pedido 10 en v1, ERP NO entregó nada -> sigue vigente como Solicitado
        { linea: 2, matricula: '00000000002', descripcion: 'Item B', um: 'Pieza', cantidad_total: 10, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 10 },
        // C: pedido 10 en v1 (total 24), ERP entregó 6 -> 6 ERP + 4 siguen Solicitado + 14 disponibles
        { linea: 3, matricula: '00000000003', descripcion: 'Item C', um: 'Pieza', cantidad_total: 24, cantidad_entregada_pdf: 6, cantidad_pendiente_pdf: 18, corte_version: 2, erp_cortes: [{ ver: 2, ent_antes: 0, ent_despues: 6, delta: 6 }] },
        // D: PARCIAL en v1 (ped=10, ent=6, pend=4), ERP registró esos 6 -> 6 ERP sin duplicar + 4 siguen Solicitado + 14 disp
        { linea: 4, matricula: '00000000004', descripcion: 'Item D', um: 'Pieza', cantidad_total: 24, cantidad_entregada_pdf: 6, cantidad_pendiente_pdf: 18, corte_version: 2, erp_cortes: [{ ver: 2, ent_antes: 0, ent_despues: 6, delta: 6 }] },
        // E: ENTREGADO en v1 (ped=10, ent=10), ERP corrigió a 6 -> prevalece ERP = 6, disp = 18
        { linea: 5, matricula: '00000000005', descripcion: 'Item E', um: 'Pieza', cantidad_total: 24, cantidad_entregada_pdf: 6, cantidad_pendiente_pdf: 18, corte_version: 2, erp_cortes: [{ ver: 2, ent_antes: 0, ent_despues: 6, delta: 6 }] },
        // F: legacy corte_version=2 sin erp_cortes, pedido 10 en v1, ERP entregó 10 -> no duplica (curA=0)
        { linea: 6, matricula: '00000000006', descripcion: 'Item F', um: 'Pieza', cantidad_total: 24, cantidad_entregada_pdf: 10, cantidad_pendiente_pdf: 14, corte_version: 2 }
      ]
    };
    const pedsErp = [
      { nro: 'P-E1', proyectoId: baseErp.id, estado: 'PENDIENTE', fecha: '2026-12-17 08:00', pdfVersion: 1, detalle: [
        { matricula: '00000000001', cantidad: 10, cantidadEntregada: 0 },
        { matricula: '00000000002', cantidad: 10, cantidadEntregada: 0 },
        { matricula: '00000000003', cantidad: 10, cantidadEntregada: 0 },
        { matricula: '00000000006', cantidad: 10, cantidadEntregada: 0 }
      ] },
      { nro: 'P-E2', proyectoId: baseErp.id, estado: 'PARCIAL', fecha: '2026-12-17 08:05', pdfVersion: 1, detalle: [
        { matricula: '00000000004', cantidad: 10, cantidadEntregada: 6 }
      ] },
      { nro: 'P-E3', proyectoId: baseErp.id, estado: 'ENTREGADO', fecha: '2026-12-17 08:10', pdfVersion: 1, detalle: [
        { matricula: '00000000005', cantidad: 10, cantidadEntregada: 10 }
      ] }
    ];
    const rE = Nucleo.calcularEstadoProyecto(baseErp, pedsErp, []);
    const byM = m => rE.items.find(x => x.matricula === m);
    ok(byM('00000000001').estado_item === 'completo_erp' && byM('00000000001').en_curso_app === 0 && byM('00000000001').disponible === 0 && byM('00000000001').movimientos[0].anteriorCorte === true && byM('00000000001').movimientos[0].cubiertoErp === 10,
       'ERP entrega total: sobrescribe pedido pendiente v1 como completo_erp (en_curso=0)');
    ok(byM('00000000002').estado_item === 'solicitado' && byM('00000000002').en_curso_app === 10 && byM('00000000002').disponible === 0 && byM('00000000002').movimientos[0].anteriorCorte === false,
       'ERP sin entrega: mantiene vigente en memoria lo solicitado por la app');
    ok(byM('00000000003').entregada_total === 6 && byM('00000000003').en_curso_app === 4 && byM('00000000003').disponible === 14 && byM('00000000003').movimientos[0].cubiertoErp === 6 && byM('00000000003').movimientos[0].pendienteVigente === 4,
       'ERP entrega parcial (6 de 10): 6 entregados por ERP y 4 siguen vigentes como solicitados');
    ok(byM('00000000004').entregada_app === 0 && byM('00000000004').entregada_total === 6 && byM('00000000004').en_curso_app === 4 && byM('00000000004').disponible === 14,
       'pedido PARCIAL app (6 ent / 4 pend) + ERP registra 6: no duplica los 6 y mantiene los 4 solicitados');
    ok(byM('00000000005').entregada_app === 0 && byM('00000000005').entregada_total === 6 && byM('00000000005').en_curso_app === 0 && byM('00000000005').disponible === 18,
       'ERP corrige entrega previa de la app (10 -> 6): siempre prevalece ERP');
    ok(byM('00000000006').en_curso_app === 0 && byM('00000000006').disponible === 14,
       'corte_version legado sin erp_cortes descarta pendiente v1 sin duplicar');

    // Multi-versión v1 -> v2 -> v3 FIFO
    const multi = {
      id: 'M1', codigo: '26P99M02', tiene_codigo: true, pdf_version: 3, corte_en: '',
      items: [{ linea: 1, matricula: '00000000010', cantidad_total: 24, cantidad_entregada_pdf: 10, cantidad_pendiente_pdf: 14, corte_version: 3,
        erp_cortes: [{ ver: 2, ent_antes: 0, ent_despues: 6, delta: 6 }, { ver: 3, ent_antes: 6, ent_despues: 10, delta: 4 }] }]
    };
    const rM = Nucleo.calcularEstadoProyecto(multi, [
      { nro: 'P-1', proyectoId: 'M1', estado: 'PENDIENTE', fecha: '2026-12-17 08:00', pdfVersion: 1, detalle: [{ matricula: '00000000010', cantidad: 10, cantidadEntregada: 0 }] },
      { nro: 'P-2', proyectoId: 'M1', estado: 'PENDIENTE', fecha: '2026-12-17 09:00', pdfVersion: 2, detalle: [{ matricula: '00000000010', cantidad: 8, cantidadEntregada: 0 }] }
    ], []);
    ok(rM.items[0].en_curso_app === 8 && rM.items[0].disponible === 6 && rM.items[0].movimientos[0].pendienteVigente === 0 && rM.items[0].movimientos[1].pendienteVigente === 8,
       'FIFO multiversión v1->v2->v3 absorbe P-1 (10) y mantiene P-2 (8) vigente');
  }

  // Cambio solo de total en ERP (ent_pdf=0 sin cambios) no debe crear corte_version
  ok(diffCamb.modificados[0].entregada_cambio === true, 'resumirCambioErpProyecto marca entregada_cambio=true');
  const diffSoloTot = Nucleo.resumirCambioErpProyecto(proyParcial, {
    items: [{ matricula: '03001080024', cantidad_total: 25, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 25 }]
  });
  ok(diffSoloTot.modificados.length === 1 && diffSoloTot.modificados[0].entregada_cambio === false,
     'resumirCambioErpProyecto marca entregada_cambio=false cuando solo cambia el total');


  // Búsqueda
  const pValdez = INDICE_REAL.proyectos.find(x => x.id === '26P03M12__26P03M12_1');
  const lista = [{ proyecto: pValdez, estado: Nucleo.calcularEstadoProyecto(pValdez, [], []) }];
  ok(Nucleo.buscarProyectos(lista, '26p03m12', 'TODOS').length === 1, 'busca por código sin distinguir mayúsculas');
  ok(Nucleo.buscarProyectos(lista, 'valdez uspallata', 'PENDIENTES').length === 1, 'busca por referencia multipalabra');
  ok(Nucleo.buscarProyectos(lista, 'valdez', 'COMPLETOS').length === 0, 'filtro COMPLETOS excluye pendiente');
  ok(Nucleo.buscarProyectos(lista, '', 'SIN_CODIGO').length === 0, 'filtro SIN_CODIGO excluye proyecto con código');
}

console.log('\n• Apps Script (Code.gs v2.11) en sandbox VM');
const PROPS_MAIL_MOCK = {
  MAILS_POR_LEGAJO_JSON: JSON.stringify({
    '10246': 'LVERA@EJEMPLO.LOCAL',
    '10486': 'GGRIMALDI@EJEMPLO.LOCAL',
    '11123': 'EECKERT@EJEMPLO.LOCAL',
    '12684': 'FMAIER@EJEMPLO.LOCAL',
    '13870': 'RGIMENEZ@EJEMPLO.LOCAL',
    '13871': 'JESTEBEN@EJEMPLO.LOCAL',
    '16088': 'LMATEO@EJEMPLO.LOCAL'
  }),
  CASILLAS_ALMACEN: 'EECKERT@EJEMPLO.LOCAL',
  CASILLAS_ADMIN: 'LVERA@EJEMPLO.LOCAL,FMAIER@EJEMPLO.LOCAL,LMATEO@EJEMPLO.LOCAL'
};
function crearSandboxGas(ghHandler) {
  const props = Object.assign({}, PROPS_MAIL_MOCK);
  const mails = [];
  const fetches = [];
  const sandbox = {
    Logger: { log() {} },
    PropertiesService: {
      getScriptProperties() {
        return {
          getProperty: k => (k in props ? props[k] : null),
          setProperty: (k, v) => { props[k] = String(v); },
          deleteProperty: k => { delete props[k]; }
        };
      }
    },
    LockService: {
      getScriptLock: () => ({ waitLock() {}, releaseLock() {} })
    },
    ContentService: {
      MimeType: { JSON: 'application/json' },
      createTextOutput: s => ({ _s: s, setMimeType() { return { getContent: () => s }; } })
    },
    Utilities: {
      base64Decode: b => Buffer.from(String(b), 'base64'),
      base64Encode: bytes => Buffer.from(bytes).toString('base64'),
      newBlob: (data) => ({
        getDataAsString: () => Buffer.isBuffer(data) ? data.toString('utf8') : String(data),
        getBytes: () => Buffer.from(String(data), 'utf8')
      }),
      formatDate: () => '2026-12-17 10:00:00'
    },
    MailApp: {
      sendEmail: (to, subject, body, opts) => {
        if (typeof to === 'object') mails.push(to);
        else mails.push({ to, subject, body, htmlBody: opts && opts.htmlBody });
      }
    },
    UrlFetchApp: {
      fetch: (url, opts) => {
        fetches.push({ url, opts });
        if (ghHandler) return ghHandler(url, opts, fetches.length);
        return { getResponseCode: () => 204, getContentText: () => '' };
      }
    },
    console
  };
  vm.createContext(sandbox);
  vm.runInContext(CODE_GS, sandbox);
  return { sandbox, props, mails, fetches };
}

{
  // Code.gs.txt sincronizado salvo GH_TOKEN
  const limpio = CODE_GS.replace(/const GH_TOKEN = '[^']*';/, "const GH_TOKEN = '';");
  ok(limpio === CODE_TXT, 'Code.gs.txt coincide exactamente con Code.gs (salvo GH_TOKEN vacío)');

  // doGet version 2.1
  const { sandbox } = crearSandboxGas();
  const ping = JSON.parse(sandbox.doGet({ parameter: {} }).getContent());
  ok(ping.version === '2.11' && ping.cargadores_proyectos === '11123,10246', 'doGet reporta versión 2.11 y cargadores 11123,10246');

  // Validar pedido diferido
  const basePedido = { obra: '26P03M12', cuenta: '1555111', centro_costo: '0642', ubicacion: '1551', uso: '', observaciones: 'Pedido proyecto' };
  ok(sandbox.validarPedido_(basePedido).ok === false, 'rechaza pedido normal sin Uso');
  ok(sandbox.validarPedido_(Object.assign({}, basePedido, { uso_en_entrega: true })).ok === false,
     'rechaza uso_en_entrega sin proyecto_id');
  ok(sandbox.validarPedido_(Object.assign({}, basePedido, { uso_en_entrega: true, proyecto_id: '26P03M12__26P03M12_1' })).ok === true,
     'acepta pedido de proyecto sin Uso cuando uso_en_entrega=true');

  // Alta y entrega diferida con meta y mail
  const { sandbox: s2, props, mails, fetches } = crearSandboxGas();
  const rPed = JSON.parse(s2.doPost({
    postData: {
      contents: JSON.stringify({
        accion: 'pedido', nro_pedido: 'P-20261217-100000-1111', fecha: '2026-12-17 10:00',
        legajo: '10246', usuario: 'VERA, LEANDRO FEDERICO',
        obra: '26P03M12', cuenta: '1555111', centro_costo: '0642', ubicacion: '1551', uso: '',
        uso_en_entrega: true, proyecto_id: '26P03M12__26P03M12_1', proyecto_codigo: '26P03M12',
        proyecto_requerimiento: '26P03M12_1', proyecto_referencia: 'VALDEZ VALERIA',
        observaciones: 'Proyecto 26P03M12 — VALDEZ VALERIA',
        items: [{ matricula: '03102013525', descripcion: 'Cable', um: 'Metro', cantidad: 10 }]
      })
    }
  }).getContent());
  ok(rPed.ok === true, 'doPost registra pedido de proyecto sin Uso');
  ok(props['pedido_P-20261217-100000-1111'] === '10246|VERA, LEANDRO FEDERICO',
     'clave pedido_<nro> mantiene formato original');
  ok(!!props['pedido_meta_P-20261217-100000-1111'], 'guarda metadata en pedido_meta_<nro> aparte');
  const cpPed = JSON.parse(fetches[0].opts.payload).client_payload;
  ok(Object.keys(cpPed).length <= 10 && cpPed.pedido.proyecto_id === '26P03M12__26P03M12_1' && cpPed.pedido.uso_en_entrega === true,
     'client_payload de pedido proyecto <= 10 claves con campos anidados');
  ok(mails.length === 1 && mails[0].to === 'EECKERT@EJEMPLO.LOCAL' && /VALDEZ VALERIA/.test(mails[0].body) && /A DEFINIR/i.test(mails[0].body),
     'mail de pedido proyecto va solo al almacenista e incluye Referencia y aviso de Uso');

  // Entrega sin Uso -> rechazada
  const rEntFail = JSON.parse(s2.doPost({
    postData: {
      contents: JSON.stringify({
        accion: 'pedido_entregar', nro_pedido: 'P-20261217-100000-1111',
        legajo: '11123', legajo_pedido: '10246', observaciones: 'Entrega sin uso',
        items: [{ matricula: '03102013525', cantidad: 5, causa: 'Parcial' }]
      })
    }
  }).getContent());
  ok(rEntFail.ok === false && rEntFail.motivo === 'uso_obligatorio',
     'entrega sin Uso se rechaza incluso si el cliente omitió uso_en_entrega (vía pedido_meta_)');

  // Entrega CON Uso 3401 -> OK
  const rEntOk = JSON.parse(s2.doPost({
    postData: {
      contents: JSON.stringify({
        accion: 'pedido_entregar', nro_pedido: 'P-20261217-100000-1111',
        legajo: '11123', legajo_pedido: '10246', uso: '3401', uso_en_entrega: true,
        proyecto_id: '26P03M12__26P03M12_1', observaciones: 'Entrega parcial',
        items: [{ matricula: '03102013525', cantidad: 5, causa: 'Falta stock' }]
      })
    }
  }).getContent());
  ok(rEntOk.ok === true, 'entrega con Uso 3401 aceptada');
  const cpEnt = JSON.parse(fetches[1].opts.payload).client_payload;
  ok(Object.keys(cpEnt).length <= 10 && cpEnt.legajo_pedido === '10246' && cpEnt.entrega.uso === '3401',
     'client_payload de entrega <= 10 claves con entrega.uso=3401 y legajo_pedido en raíz');
  ok(mails.length === 2 && /1-E-1555111-0642-1551-3401-26P03M12/.test(mails[1].body) && /VALDEZ VALERIA/.test(mails[1].body),
     'mail de entrega recalcula imputación final e incluye Referencia');

  // proyecto_cargar + reintento 409 + proyecto_eliminar + UTF-8
  const repoFiles = {};
  let putIdxCount = 0;
  const { sandbox: s3, fetches: fetches3, mails: mails3 } = crearSandboxGas((url, opts) => {
    if (/\/dispatches/.test(url)) return { getResponseCode: () => 204, getContentText: () => '' };
    const m = url.match(/\/contents\/(.+)$/);
    const ruta = decodeURIComponent(m[1]);
    const method = (opts.method || 'get').toLowerCase();
    if (method === 'get') {
      if (!repoFiles[ruta]) return { getResponseCode: () => 404, getContentText: () => '' };
      return { getResponseCode: () => 200, getContentText: () => JSON.stringify(repoFiles[ruta]) };
    }
    if (method === 'put') {
      const body = JSON.parse(opts.payload);
      if (ruta === 'proyectos/indice.json') {
        putIdxCount++;
        if (putIdxCount === 2) return { getResponseCode: () => 409, getContentText: () => '{"message":"conflict"}' };
      }
      repoFiles[ruta] = { sha: 'sha-' + putIdxCount + '-' + Math.random().toString(16).slice(2), content: body.content };
      return { getResponseCode: () => 201, getContentText: () => JSON.stringify({ content: { sha: repoFiles[ruta].sha } }) };
    }
    if (method === 'delete') {
      delete repoFiles[ruta];
      return { getResponseCode: () => 200, getContentText: () => '{}' };
    }
    return { getResponseCode: () => 204, getContentText: () => '' };
  });

  const payloadCarga = {
    accion: 'proyecto_cargar', legajo: '10246', usuario: 'VERA, LEANDRO',
    nombre_archivo: '26P50M01-ÑANDÚ.pdf',
    archivo_base64: Buffer.from('%PDF-1.4').toString('base64'),
    proyectos: [{
      id: '26P50M01__26P50M01_1', codigo: '26P50M01', requerimiento: '26P50M01_1',
      referencia: 'ESTACIÓN MARÍA GRANDE — ÑANDÚ',
      items: [
        { linea: '1', matricula: '03102013525', descripcion: 'Cable', um: 'Metro', cantidad_total: 10, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 10 },
        { linea: '2', matricula: '03001080024', descripcion: 'Poste', um: 'Pieza', cantidad_total: 4, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 4 }
      ]
    }]
  };
  const rC1 = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify(payloadCarga) } }).getContent());
  ok(rC1.ok === true && !!repoFiles['proyectos/pdfs/26P50M01-ÑANDÚ.pdf'], 'proyecto_cargar guarda PDF e índice');
  const rGet = JSON.parse(s3.doGet({ parameter: { proyectos: '1' } }).getContent());
  ok(rGet.ok === true && rGet.proyectos[0].referencia === 'ESTACIÓN MARÍA GRANDE — ÑANDÚ',
     'doGet?proyectos=1 preserva UTF-8 (acentos y ñ)');

  const rDup = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify(payloadCarga) } }).getContent());
  ok(rDup.ok === true && rDup.sin_cambios === true && rDup.guardados.length === 0 && rDup.actualizados.length === 0 && rDup.omitidos.includes('26P50M01_1') && putIdxCount === 1,
     'resubida de requerimiento existente sin cambios ERP se omite sin commitear');

  const rDupForce = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify(Object.assign({}, payloadCarga, { sobrescribir: true, reiniciar_corte: true })) } }).getContent());
  ok(rDupForce.ok === true && rDupForce.sin_cambios === true && rDupForce.guardados.length === 0 && rDupForce.actualizados.length === 0 && putIdxCount === 1,
     'aun enviando sobrescribir=true, sin cambios ERP no commitea ni duplica PDF');

  // Usuarios no autorizados (incluidos admins 12684 y 16088) NO pueden cargar proyectos
  for (const legNo of ['12684', '16088', '11188', '10486']) {
    const rNo = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify(Object.assign({}, payloadCarga, { legajo: legNo })) } }).getContent());
    ok(rNo.ok === false && rNo.motivo === 'no_autorizado', `proyecto_cargar bloquea al legajo ${legNo} (solo 11123 y 10246)`);
  }

  // Vera (10246) es solo-nuevos: intenta pisar su propia obra 26P50M01 (con cambio ERP y otro req 26P50M01_2) -> omitido; agrega nuevo NULL SIN-COD__2563914 y nuevo código 26P51M01
  const rVeraSolo = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '10246', usuario: 'VERA, LEANDRO',
    nombre_archivo: 'vera-solo-nuevos.pdf',
    archivo_base64: Buffer.from('%PDF-1.4-VERA-SN').toString('base64'),
    proyectos: [
      { id: '26P50M01__26P50M01_1', codigo: '26P50M01', requerimiento: '26P50M01_1', referencia: 'INTENTO PISAR PROPIO',
        items: [{ linea: '1', matricula: '03102013525', cantidad_total: 10, cantidad_entregada_pdf: 9, cantidad_pendiente_pdf: 1 }] },
      { id: '26P50M01__26P50M01_2', codigo: '26P50M01', requerimiento: '26P50M01_2', referencia: 'OTRO REQ MISMO CODIGO',
        items: [{ linea: '1', matricula: '03102013525', cantidad_total: 2, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 2 }] }
    ]
  }) } }).getContent());
  ok(rVeraSolo.ok === true && rVeraSolo.sin_cambios === true && rVeraSolo.guardados.length === 0
     && rVeraSolo.actualizados.length === 0 && rVeraSolo.omitidos.includes('26P50M01_1') && rVeraSolo.omitidos.includes('26P50M01_2')
     && putIdxCount === 1,
     'Vera (10246) NO sobrescribe obras existentes ni agrega otro req con el mismo código de obra');

  // Lote mixto de Eckert (11123): 1 existente con cambio ERP en Cable (0->4) y Poste intacto + 1 nuevo NULL -> actualiza ERP, agrega nuevo y reintenta 409
  const payloadMixto = {
    accion: 'proyecto_cargar', legajo: '11123', usuario: 'ECKERT, ENZO EMANUEL',
    nombre_archivo: '26P50M01-ÑANDÚ.pdf', // mismo nombre -> no debe pisar el PDF previo
    archivo_base64: Buffer.from('%PDF-1.4-MIX').toString('base64'),
    proyectos: [
      { id: 'OTRO__26P50M01_1', codigo: 'OTRO', requerimiento: '26P50M01_1', referencia: 'INTENTO PISAR',
        items: [
          { linea: '9', matricula: '03102013525', cantidad_total: 10, cantidad_entregada_pdf: 4, cantidad_pendiente_pdf: 6 },
          { linea: '2', matricula: '03001080024', cantidad_total: 4, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 4 }
        ] },
      { id: 'NULL__2563914', codigo: 'NULL', requerimiento: '2563914', referencia: 'LLAVES ANKER',
        items: [{ linea: '1', matricula: '01710003501', cantidad_total: 4, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 4 }] }
    ]
  };
  const rMix = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify(payloadMixto) } }).getContent());
  ok(rMix.ok === true && rMix.guardados.length === 1 && rMix.guardados[0].id === 'SIN-COD__2563914'
     && rMix.guardados[0].imputacion_en_entrega === true
     && rMix.actualizados.length === 1 && rMix.actualizados[0].id === '26P50M01__26P50M01_1'
     && rMix.items_actualizados === 1 && putIdxCount === 3,
     'lote mixto agrega el nuevo (NULL -> SIN-COD__2563914), actualiza ERP del existente y reintenta ante 409');
  ok(rMix.archivo_pdf !== 'proyectos/pdfs/26P50M01-ÑANDÚ.pdf' && !!repoFiles['proyectos/pdfs/26P50M01-ÑANDÚ.pdf'],
     'PDF con nombre repetido recibe sufijo y no pisa el archivo previo');
  const prevUpd = rMix.indice.proyectos.find(x => x.requerimiento === '26P50M01_1');
  const itCableMix = prevUpd && prevUpd.items.find(i => i.matricula === '03102013525');
  const itPosteMix = prevUpd && prevUpd.items.find(i => i.matricula === '03001080024');
  ok(prevUpd && prevUpd.id === '26P50M01__26P50M01_1' && prevUpd.cargado_por_encargado === true
     && prevUpd.pdf_version === 2 && !!prevUpd.erp_actualizado_en && !prevUpd.corte_en
     && Array.isArray(prevUpd.historial_pdfs) && prevUpd.historial_pdfs.length === 1
     && itCableMix && itCableMix.cantidad_entregada_pdf === 4 && itCableMix.cantidad_pendiente_pdf === 6
     && itCableMix.corte_version === 2
     && itPosteMix && itPosteMix.cantidad_entregada_pdf === 0 && !itPosteMix.corte_version
     && Array.isArray(itCableMix.erp_cortes) && itCableMix.erp_cortes.length === 1
     && itCableMix.erp_cortes[0].delta === 4 && itCableMix.erp_cortes[0].ver === 2,
     'sobrescribe solo el entregado ERP del ítem cambiado (corte_version=2 + erp_cortes delta=4), conserva metadatos, línea e ítem sin cambios');

  // Validar pedido NULL (imputación diferida completa) y entrega con <= 10 claves en dispatch
  const payloadNull = {
    accion: 'pedido', nro_pedido: 'P-20261217-120000-9999', legajo: '10486', usuario: 'GRIMALDI',
    obra: '00000000', cuenta: '', centro_costo: '', ubicacion: '', uso: '',
    imputacion_en_entrega: true, uso_en_entrega: true,
    proyecto_id: 'SIN-COD__2563914', proyecto_requerimiento: '2563914', proyecto_referencia: 'LLAVES ANKER',
    observaciones: '[PRUEBA] Pedido NULL', items: [{ matricula: '01710003501', descripcion: 'Llave', um: 'Pieza', cantidad: 2 }]
  };
  const rNullPed = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify(payloadNull) } }).getContent());
  ok(rNullPed.ok === true, 'Code.gs acepta pedido NULL sin cuenta/centro/ubicacion/uso');
  const rNullEntSin = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'pedido_entregar', nro_pedido: 'P-20261217-120000-9999', legajo: '11123', legajo_pedido: '10486',
    observaciones: 'Falta imp', items: [{ matricula: '01710003501', cantidad: 2, causa: '' }]
  }) } }).getContent());
  ok(rNullEntSin.ok === false && rNullEntSin.motivo === 'cuenta_obligatoria',
     'Code.gs rechaza entrega NULL sin cuenta');
  const rNullEntOk = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'pedido_entregar', nro_pedido: 'P-20261217-120000-9999', legajo: '11123', legajo_pedido: '10486',
    cuenta: '5120100', centro_costo: '0253', ubicacion: '1551', uso: '3401', obra: '00000000',
    observaciones: 'Entrega NULL OK', items: [{ matricula: '01710003501', cantidad: 2, causa: '' }]
  }) } }).getContent());
  ok(rNullEntOk.ok === true, 'Code.gs acepta entrega NULL con imputación completa');
  const dispatches3 = fetches3.filter(f => /\/dispatches/.test(f.url)).map(f => JSON.parse(f.opts.payload).client_payload);
  ok(dispatches3.length === 2 && dispatches3.every(cp => Object.keys(cp).length <= 10),
     'client_payload de pedido y entrega NULL mantiene <= 10 claves en raíz');
  ok(mails3.length === 2 && /A DEFINIR POR EL ENCARGADO/i.test(mails3[0].body) && /1-E-5120100-0253-1551-3401-00000000/.test(mails3[1].body),
     'mails de pedido y entrega NULL reflejan imputación pendiente y luego completa');

  // Mail de pedido y entrega: solo materiales con cantidad > 0 (dispararGitHub_ conserva los 0 con causa)
  const { sandbox: s4, fetches: fetches4, mails: mails4 } = crearSandboxGas(() => ({ getResponseCode: () => 204, getContentText: () => '' }));
  const rPedFilt = JSON.parse(s4.doPost({ postData: { contents: JSON.stringify({
    accion: 'pedido', nro_pedido: 'P-20261217-120500-8888', legajo: '10486', usuario: 'GRIMALDI',
    obra: '26P03M12', cuenta: '1555111', centro_costo: '0642', ubicacion: '1551', uso: '',
    uso_en_entrega: true, proyecto_id: '26P03M12__26P03M12_1', observaciones: 'Filtro pedido',
    items: [
      { matricula: '03102013525', descripcion: 'Cable marcado', um: 'Metro', cantidad: 5 },
      { matricula: '03001080024', descripcion: 'Poste en cero', um: 'Pieza', cantidad: 0 }
    ]
  }) } }).getContent());
  ok(rPedFilt.ok === true && mails4.length === 1 && mails4[0].body.includes('03102013525') && !mails4[0].body.includes('03001080024') && !mails4[0].htmlBody.includes('03001080024'),
     'enviarMailPedido_ excluye ítems con cantidad 0 (solo marcados)');
  const rEntFilt = JSON.parse(s4.doPost({ postData: { contents: JSON.stringify({
    accion: 'pedido_entregar', nro_pedido: 'P-20261217-120500-8888', legajo: '11123', legajo_pedido: '10486',
    uso: '3401', observaciones: 'Entrega parcial filtrada',
    items: [
      { matricula: '03102013525', descripcion: 'Cable', um: 'Metro', pedido: 5, cantidad: 3, causa: 'Solo 3' },
      { matricula: '03001080024', descripcion: 'Poste no entregado', um: 'Pieza', pedido: 2, cantidad: 0, causa: 'Sin stock' }
    ]
  }) } }).getContent());
  const dispEnt4 = JSON.parse(fetches4[1].opts.payload).client_payload;
  ok(rEntFilt.ok === true && dispEnt4.items.length === 2,
     'dispararGitHub_ sigue enviando ítems en 0 con causa para registrar en Detalle');
  ok(mails4.length === 2 && mails4[1].body.includes('03102013525') && !mails4[1].body.includes('03001080024') && !mails4[1].htmlBody.includes('03001080024'),
     'enviarMailEntrega_ solo incluye materiales entregados (> 0)');

  // Borrar el nuevo SIN-COD__2563914 primero para probar borrado limpio del original
  // Entrega con uso distinto por línea (sin uso en cabecera) -> válida, 8 claves en dispatch, mail con columna Uso
  const rUsoLin = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'pedido_entregar', nro_pedido: 'P-20261217-120000-9999', legajo: '11123', legajo_pedido: '10486',
    obra: '00000000', cuenta: '5120100', centro_costo: '0253', ubicacion: '1551',
    uso: '', uso_en_entrega: true, uso_por_linea: true, imputacion_en_entrega: true,
    observaciones: 'Entrega con dos usos',
    items: [
      { matricula: '01710003501', descripcion: 'Llave A', um: 'Pieza', pedido: 2, cantidad: 1, uso: '3401', causa: 'falta stock' },
      { matricula: '03102013525', descripcion: 'Cable B', um: 'Metro', pedido: 5, cantidad: 5, uso: '3403', causa: '' }
    ]
  }) } }).getContent());
  ok(rUsoLin.ok === true, 'Code.gs acepta entrega con uso distinto por línea (sin uso en cabecera)');
  const ultimoDisp = fetches3.slice().reverse().find(f => /\/dispatches/.test(f.url));
  const payloadDisp = ultimoDisp ? JSON.parse(ultimoDisp.opts.payload).client_payload : null;
  ok(payloadDisp && Object.keys(payloadDisp).length <= 10 && payloadDisp.entrega && payloadDisp.entrega.uso === '3401' && payloadDisp.entrega.uso_por_linea === true,
     'dispatch con uso por línea mantiene <= 10 claves de primer nivel y completa uso fallback');
  const ultimoMail = mails3[mails3.length - 1];
  ok(ultimoMail && /Varios por línea \(3401, 3403\)/.test(ultimoMail.body) && />Uso</.test(ultimoMail.htmlBody),
     'mail de entrega con usos distintos agrega columna Uso y resumen de usos');

  // Vera (10246) NO puede ejecutar sincronizar_completo para borrar obras ausentes
  const rSyncVera = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '10246', usuario: 'VERA, LEANDRO',
    nombre_archivo: 'aprobadas-vera.pdf',
    archivo_base64: Buffer.from('%PDF-1.4-SYNC-V').toString('base64'),
    proyectos: [],
    sincronizar_completo: true,
    claves_presentes: ['26P50M01_1']
  }) } }).getContent());
  ok(rSyncVera.ok === false && rSyncVera.motivo === 'sin_proyectos',
     'Vera (10246) tiene deshabilitado sincronizar_completo (no puede dar de baja obras ausentes)');

  // Sincronización completa de PDF (Eckert 11123): quitar obras ausentes incluso si proyectos=[] (sin altas ni cambios)
  const rSync = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '11123', usuario: 'ECKERT, ENZO EMANUEL',
    nombre_archivo: 'aprobadas-enero.pdf',
    archivo_base64: Buffer.from('%PDF-1.4-SYNC').toString('base64'),
    proyectos: [],
    sincronizar_completo: true,
    claves_presentes: ['26P50M01_1']
  }) } }).getContent());
  ok(rSync.ok === true && Array.isArray(rSync.eliminados) && rSync.eliminados.length === 1
     && rSync.eliminados[0].id === 'SIN-COD__2563914' && rSync.indice.proyectos.length === 1
     && Array.isArray(rSync.indice.eliminados) && rSync.indice.eliminados.length === 1,
     'sincronizar_completo=true quita obras ausentes del PDF y las manda a papelera (aun con proyectos=[])');

  // Restaurar por lote_eliminacion (deshacer sincronización)
  const rRestSyncDeny = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_restaurar', legajo: '11188', lote_eliminacion: rSync.lote_eliminacion
  }) } }).getContent());
  ok(rRestSyncDeny.ok === false && rRestSyncDeny.motivo === 'no_autorizado',
     'proyecto_restaurar bloquea a un tercero no autorizado');
  const rRestSync = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_restaurar', legajo: '10246', lote_eliminacion: rSync.lote_eliminacion
  }) } }).getContent());
  ok(rRestSync.ok === true && rRestSync.restaurados.length === 1 && rRestSync.indice.proyectos.length === 2
     && !rRestSync.restaurados[0].eliminado_en && !(rRestSync.indice.eliminados || []).length,
     'proyecto_restaurar deshace la baja por lote y limpia metadatos de papelera');

  // Borrado normal (soft delete) -> mueve a papelera y conserva PDFs para deshacer
  const rDelSoft = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({ accion: 'proyecto_eliminar', legajo: '10246', proyecto_id: '26P50M01__26P50M01_1' }) } }).getContent());
  ok(rDelSoft.ok === true && rDelSoft.definitivo === false && !!repoFiles['proyectos/pdfs/26P50M01-ÑANDÚ.pdf']
     && (rDelSoft.indice.eliminados || []).length === 1 && rDelSoft.indice.proyectos.length === 1,
     'proyecto_eliminar (normal) envía a papelera y conserva PDF para permitir deshacer');
  const rRestManual = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({ accion: 'proyecto_restaurar', legajo: '10246', proyecto_id: '26P50M01__26P50M01_1' }) } }).getContent());
  ok(rRestManual.ok === true && rRestManual.restaurados.length === 1 && rRestManual.indice.proyectos.length === 2,
     'proyecto_restaurar devuelve al listado el proyecto borrado manualmente');

  const rDelNull = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({ accion: 'proyecto_eliminar', legajo: '10246', proyecto_id: 'SIN-COD__2563914', definitivo: true }) } }).getContent());
  ok(rDelNull.ok === true, 'proyecto_eliminar definitivo borra SIN-COD__2563914');

  const rDelDeny = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({ accion: 'proyecto_eliminar', legajo: '11188', proyecto_id: '26P50M01__26P50M01_1' }) } }).getContent());
  ok(rDelDeny.ok === false && rDelDeny.motivo === 'no_autorizado', 'proyecto_eliminar bloquea legajo no autorizado');

  const rDelOk = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({ accion: 'proyecto_eliminar', legajo: '10246', proyecto_id: '26P50M01__26P50M01_1', definitivo: true }) } }).getContent());
  ok(rDelOk.ok === true && !repoFiles['proyectos/pdfs/26P50M01-ÑANDÚ.pdf'] && !repoFiles[rMix.archivo_pdf] && rDelOk.indice.proyectos.length === 0,
     'proyecto_eliminar definitivo borra proyecto y PDFs huérfanos (actual e historial)');

  // Prevalencia del encargado de almacén (Enzo Eckert, legajo 11123)
  const rAdm1 = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '10246', usuario: 'VERA, LEANDRO',
    nombre_archivo: 'admin-26P99M01.pdf',
    archivo_base64: Buffer.from('%PDF-ADM1').toString('base64'),
    proyectos: [{
      id: '26P99M01__26P99M01_1', codigo: '26P99M01', requerimiento: '26P99M01_1',
      referencia: 'Ref preliminar admin', tiene_codigo: true,
      items: [
        { linea: 1, matricula: '03001080024', descripcion: 'Poste 8m', um: 'Pieza', cantidad_total: 10, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 10 },
        { linea: 2, matricula: '03999999999', descripcion: 'Ítem sobrante', um: 'Pieza', cantidad_total: 5, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 5 }
      ]
    }, {
      id: '26P88M01', codigo: '26P88M01', requerimiento: '',
      referencia: 'Sin req previa', tiene_codigo: true,
      items: [{ linea: 1, matricula: '03001080024', descripcion: 'Poste 8m', um: 'Pieza', cantidad_total: 4, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 4 }]
    }, {
      id: '26P77M01__26P77M01_1', codigo: '26P77M01', requerimiento: '26P77M01_1',
      referencia: 'Otra obra admin', tiene_codigo: true,
      items: [{ linea: 1, matricula: '03001080024', descripcion: 'Poste 8m', um: 'Pieza', cantidad_total: 2, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 2 }]
    }]
  }) } }).getContent());
  ok(rAdm1.ok === true && rAdm1.guardados.length === 3 && rAdm1.guardados[0].cargado_por_encargado === false,
     'carga de admin (no encargado) guarda obras con cargado_por_encargado=false');

  // Eckert (11123) sobrescribe 26P99M01_1 (sin entrega ERP, quita ítem sobrante, cambia ref) y 26P88M01 (por código único)
  const rEck1 = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '11123', usuario: 'ECKERT, ENZO EMANUEL',
    nombre_archivo: 'eckert-18-12.pdf',
    archivo_base64: Buffer.from('%PDF-ECK1').toString('base64'),
    proyectos: [{
      id: '26P99M01__26P99M01_1', codigo: '26P99M01', requerimiento: '26P99M01_1',
      referencia: 'Ref oficial almacén', tiene_codigo: true,
      items: [{ linea: 1, matricula: '03001080024', descripcion: 'Poste eucalipto 8m', um: 'Pieza', cantidad_total: 10, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 10 }]
    }, {
      id: '26P88M01__26P88M01_1', codigo: '26P88M01', requerimiento: '26P88M01_1',
      referencia: 'Con req oficial', tiene_codigo: true,
      items: [{ linea: 1, matricula: '03001080024', descripcion: 'Poste 8m', um: 'Pieza', cantidad_total: 4, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 4 }]
    }]
  }) } }).getContent());
  const p99 = rEck1.indice.proyectos.find(x => x.id === '26P99M01__26P99M01_1');
  const p88 = rEck1.indice.proyectos.find(x => x.id === '26P88M01');
  ok(rEck1.ok === true && rEck1.actualizados.length === 2 && rEck1.items_eliminados === 1
     && p99 && p99.cargado_por_encargado === true && p99.subido_legajo === '11123'
     && p99.referencia === 'Ref oficial almacén' && p99.items.length === 1
     && !p99.items[0].corte_version && !(p99.items[0].erp_cortes || []).length
     && p88 && p88.requerimiento === '26P88M01_1' && p88.cargado_por_encargado === true,
     'Eckert (11123) sobrescribe obra existente (quita sobrantes, toma titularidad, conserva id y NO corta ítems sin entrega ERP)');

  // Verificar que el pedido pendiente previo de otro usuario (5 un.) sigue intacto
  const pedPrevio = [{ nro: 'P-PREV-1', fecha: '2026-12-18 07:00', empleado: 'GIMENEZ', legajo: '13870', estado: 'PENDIENTE', proyectoId: '26P99M01__26P99M01_1', pdfVersion: 1, detalle: [{ matricula: '03001080024', cantidad: 5, cantidadEntregada: 0 }] }];
  const estAntesEnt = Nucleo.calcularEstadoProyecto(p99, pedPrevio, []);
  ok(estAntesEnt.items[0].en_curso_app === 5 && estAntesEnt.items[0].disponible === 5,
     'tras sobrescritura de Eckert sin entrega ERP, pedido pendiente de otro usuario (5) sigue vigente y disp=5');

  // Eckert informa entrega parcial ERP (3 de 10): 3 cubiertos por ERP, 2 siguen solicitados, disp = 5
  const rEck2 = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '11123', usuario: 'ECKERT, ENZO EMANUEL',
    nombre_archivo: 'eckert-19-12.pdf',
    archivo_base64: Buffer.from('%PDF-ECK2').toString('base64'),
    proyectos: [{
      id: '26P99M01__26P99M01_1', codigo: '26P99M01', requerimiento: '26P99M01_1',
      referencia: 'Ref oficial almacén', tiene_codigo: true,
      items: [{ linea: 1, matricula: '03001080024', descripcion: 'Poste eucalipto 8m', um: 'Pieza', cantidad_total: 10, cantidad_entregada_pdf: 3, cantidad_pendiente_pdf: 7 }]
    }]
  }) } }).getContent());
  const p99v2 = rEck2.indice.proyectos.find(x => x.id === '26P99M01__26P99M01_1');
  const estParcial = Nucleo.calcularEstadoProyecto(p99v2, pedPrevio, []);
  ok(estParcial.items[0].en_curso_app === 2 && estParcial.items[0].entregada_total === 3 && estParcial.items[0].disponible === 5,
     'tras entrega parcial ERP de Eckert (3), quedan 2 vigentes del pedido previo y disp=5');

  // Admin (10246) intenta sobrescribir 26P99M01_1 de Eckert y hacer sincronizar_completo omitiéndolo -> PROTEGIDO
  const putsAntesProt = putIdxCount;
  const rAdmProt = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '10246', usuario: 'VERA, LEANDRO',
    nombre_archivo: 'admin-viejo.pdf',
    archivo_base64: Buffer.from('%PDF-ADM2').toString('base64'),
    proyectos: [{
      id: '26P99M01__26P99M01_1', codigo: '26P99M01', requerimiento: '26P99M01_1',
      referencia: 'Intento pisar', tiene_codigo: true,
      items: [{ linea: 1, matricula: '03001080024', descripcion: 'Poste', um: 'Pieza', cantidad_total: 10, cantidad_entregada_pdf: 9, cantidad_pendiente_pdf: 1 }]
    }],
    sincronizar_completo: true,
    claves_presentes: ['26P99M01_1', '26P77M01_1']
  }) } }).getContent());
  const p99Desp = rAdmProt.indice.proyectos.find(x => x.id === '26P99M01__26P99M01_1');
  ok(rAdmProt.ok === true && rAdmProt.sin_cambios === true && putIdxCount === putsAntesProt
     && (rAdmProt.protegidos_encargado || []).includes('26P99M01_1')
     && !(rAdmProt.eliminados && rAdmProt.eliminados.length)
     && p99Desp.items[0].cantidad_entregada_pdf === 3 && p99Desp.referencia === 'Ref oficial almacén'
     && rAdmProt.indice.proyectos.some(x => x.id === '26P88M01'),
     'Vera (10246) NO puede sobrescribir ni quitar con sincronizar_completo obras cargadas por Eckert');

  // Unificación de duplicados por Eckert (11123): inyectar corrupto con fecha + duplicado no-encargado + corrupto solo + multi-req
  const idxActualU = JSON.parse(Buffer.from(repoFiles['proyectos/indice.json'].content, 'base64').toString('utf8'));
  idxActualU.proyectos.push(
    { id: '26P04M07__26P04M07_1', codigo: '26P04M07', requerimiento: '26P04M07_1', tiene_codigo: true, referencia: 'Vera', subido_legajo: '10246', pdf_version: 1, items: [{ linea: 1, matricula: '03001080024', cantidad_total: 2, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 2 }] },
    { id: '20OCT26__26P04M07', codigo: '20OCT26', requerimiento: '26P04M07', tiene_codigo: true, referencia: 'Corrupto fecha', subido_legajo: '11123', cargado_por_encargado: true, pdf_version: 1, items: [{ linea: 1, matricula: '03001080024', cantidad_total: 2, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 2 }] },
    { id: '26P04M07__ALT', codigo: '26P04M07', requerimiento: '26P04M07_ALT', tiene_codigo: true, referencia: 'Otra carga Vera', subido_legajo: '10246', pdf_version: 1, items: [{ linea: 1, matricula: '03001080024', cantidad_total: 5, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 5 }] },
    { id: '15NOV26__26P05M01', codigo: '15NOV26', requerimiento: '26P05M01', tiene_codigo: true, referencia: 'Solo corrupto', subido_legajo: '11123', cargado_por_encargado: true, pdf_version: 1, items: [{ linea: 1, matricula: '03001080024', cantidad_total: 1, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 1 }] }
  );
  repoFiles['proyectos/indice.json'].content = Buffer.from(JSON.stringify(idxActualU), 'utf8').toString('base64');
  const rUnif = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '11123', usuario: 'ECKERT, ENZO EMANUEL',
    nombre_archivo: 'eckert-unif.pdf',
    archivo_base64: Buffer.from('%PDF-UNIF').toString('base64'),
    proyectos: [
      { id: '26P04M07__26P04M07_1', codigo: '26P04M07', requerimiento: '26P04M07_1', tiene_codigo: true, referencia: 'NARVAEZ OFICIAL', items: [{ linea: 1, matricula: '03001080024', cantidad_total: 2, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 2 }] },
      { id: '26P05M01__26P05M01_1', codigo: '26P05M01', requerimiento: '26P05M01_1', tiene_codigo: true, referencia: 'REPARADO', items: [{ linea: 1, matricula: '03001080024', cantidad_total: 1, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 1 }] },
      { id: '26P01M01__26P01M01_49', codigo: '26P01M01', requerimiento: '26P01M01_49', tiene_codigo: true, referencia: 'DIAZ', items: [{ linea: 1, matricula: '03001080024', cantidad_total: 3, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 3 }] },
      { id: '26P01M01__26P01M01_50', codigo: '26P01M01', requerimiento: '26P01M01_50', tiene_codigo: true, referencia: 'INSTITUTO', items: [{ linea: 1, matricula: '03001080024', cantidad_total: 4, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 4 }] }
    ]
  }) } }).getContent());
  const p04 = rUnif.indice.proyectos.filter(x => Nucleo.codigoEfectivoProyecto(x) === '26P04M07');
  const p05 = rUnif.indice.proyectos.find(x => x.id === '26P05M01__26P05M01_1');
  const p01 = rUnif.indice.proyectos.filter(x => x.codigo === '26P01M01');
  ok(rUnif.ok === true && p04.length === 1 && p04[0].id === '26P04M07__26P04M07_1' && p04[0].referencia === 'NARVAEZ OFICIAL'
     && Array.isArray(p04[0].ids_anteriores) && p04[0].ids_anteriores.includes('20OCT26__26P04M07') && p04[0].ids_anteriores.includes('26P04M07__ALT')
     && Array.isArray(rUnif.unificados) && rUnif.unificados.length === 2,
     'Eckert unifica duplicados (fecha corrupta + carga de Vera) en 1 obra canónica conservando ids_anteriores');
  ok(!!p05 && Array.isArray(p05.ids_anteriores) && p05.ids_anteriores.includes('15NOV26__26P05M01')
     && !rUnif.indice.proyectos.some(x => x.id === '15NOV26__26P05M01'),
     'Eckert repara entrada corrupta sola promoviendo el id canónico y guardando el anterior en ids_anteriores');
  ok(p01.length === 2, 'multi-requerimientos distintos del mismo PDF de Eckert (26P01M01_49 y _50) NO se colapsan');

  // Carga parcial de Eckert (solo _50) no borra ni absorbe _49 (propio de Eckert)
  const rParc = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '11123', usuario: 'ECKERT, ENZO EMANUEL',
    nombre_archivo: 'eckert-parc.pdf',
    archivo_base64: Buffer.from('%PDF-PARC').toString('base64'),
    proyectos: [
      { id: '26P01M01__26P01M01_50', codigo: '26P01M01', requerimiento: '26P01M01_50', tiene_codigo: true, referencia: 'INSTITUTO ACT', items: [{ linea: 1, matricula: '03001080024', cantidad_total: 4, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 4 }] }
    ]
  }) } }).getContent());
  ok(rParc.ok === true && rParc.indice.proyectos.filter(x => x.codigo === '26P01M01').length === 2,
     'carga parcial de Eckert (26P01M01_50) preserva su otro requerimiento distinto (26P01M01_49)');

  // Pedido pendiente vinculado a un id absorbido (ids_anteriores) sigue descontando del disponible y figura en pedidos_en_curso
  const estAlias = Nucleo.calcularEstadoProyecto(p04[0], [
    { nro: 'P-20261218-090000-4321', fecha: '2026-12-18 09:00', empleado: 'GIMENEZ, ROSENDO', legajo: '13870', estado: 'PENDIENTE', proyectoId: '20OCT26__26P04M07', pdfVersion: 1, detalle: [{ matricula: '03001080024', cantidad: 1, cantidadEntregada: 0 }] }
  ], []);
  ok(estAlias.resumen.en_curso_app === 1 && estAlias.resumen.disponible === 1
     && estAlias.pedidos_en_curso.length === 1 && estAlias.pedidos_en_curso[0].nro === 'P-20261218-090000-4321',
     'pedido vinculado a un id en ids_anteriores sigue unido al proyecto unificado y figura en pedidos_en_curso');

  // Re-cargar 26P99M01_1 no debe contar los puts anteriores; guardar nueva marca

  // Re-carga idéntica de Eckert no escribe un commit nuevo
  const rEckDup = JSON.parse(s3.doPost({ postData: { contents: JSON.stringify({
    accion: 'proyecto_cargar', legajo: '11123', usuario: 'ECKERT, ENZO EMANUEL',
    nombre_archivo: 'eckert-19-12-dup.pdf',
    archivo_base64: Buffer.from('%PDF-ECK3').toString('base64'),
    proyectos: [{
      id: '26P99M01__26P99M01_1', codigo: '26P99M01', requerimiento: '26P99M01_1',
      referencia: 'Ref oficial almacén', tiene_codigo: true,
      items: [{ linea: 1, matricula: '03001080024', descripcion: 'Poste eucalipto 8m', um: 'Pieza', cantidad_total: 10, cantidad_entregada_pdf: 3, cantidad_pendiente_pdf: 7 }]
    }]
  }) } }).getContent());
  ok(rEckDup.ok === true && rEckDup.sin_cambios === true,
     're-carga idéntica del encargado se omite sin escribir cambios');

  // Parser PDF: encabezado "Cantidad SUMCantidad entregada SUM" + req vacío en línea 2 + req/proy pegados + fechas rechazadas
  const parsedPdf = Nucleo.parsearFilasPdfProyecto([[
    { str: 'Numero de requerimiento', x: 55.8, y: 539, w: 63 },
    { str: 'Proyecto', x: 90.5, y: 539, w: 22 },
    { str: 'Fecha requisición', x: 125.2, y: 539, w: 43 },
    { str: 'Número línea Matricula', x: 159.8, y: 539, w: 57 },
    { str: 'Descripción', x: 231, y: 539, w: 29 },
    { str: 'Cantidad SUMCantidad entregada SUM', x: 429.7, y: 539, w: 97.7 },
    { str: 'Cantidad Pendiente', x: 499.1, y: 539, w: 49 },
    { str: 'Referencia', x: 533.8, y: 539, w: 27 },
    { str: '26P01M01_4926P01M01', x: 55.8, y: 532, w: 60 },
    { str: '7-nov-26', x: 133, y: 532, w: 24 },
    { str: '1', x: 188.8, y: 532, w: 3 },
    { str: '03001080024', x: 194.5, y: 532, w: 34 },
    { str: 'Poste 8m', x: 231, y: 532, w: 40 },
    { str: '4', x: 458.8, y: 532, w: 3 },
    { str: '4', x: 493.5, y: 532, w: 3 },
    { str: '0', x: 528.1, y: 532, w: 3 },
    { str: 'DIAZ MARCIA', x: 533.9, y: 532, w: 50 },
    { str: '26P01M01', x: 90.5, y: 525, w: 26 },
    { str: '7-nov-26', x: 133, y: 525, w: 24 },
    { str: '2', x: 188.8, y: 525, w: 3 },
    { str: '03300103129', x: 194.5, y: 525, w: 34 },
    { str: 'Arandela MN 31', x: 231, y: 525, w: 50 },
    { str: '2', x: 458.8, y: 525, w: 3 },
    { str: '0', x: 493.5, y: 525, w: 3 },
    { str: '2', x: 528.1, y: 525, w: 3 },
    { str: 'DIAZ MARCIA', x: 533.9, y: 525, w: 50 },
    { str: 'PROY 24924BNULL', x: 55.8, y: 518, w: 55 },
    { str: '24-feb-26', x: 133, y: 518, w: 24 },
    { str: '1', x: 188.8, y: 518, w: 3 },
    { str: '03320300222', x: 194.5, y: 518, w: 34 },
    { str: 'Aislador MN3', x: 231, y: 518, w: 45 },
    { str: '10', x: 455, y: 518, w: 6 },
    { str: '10', x: 490, y: 518, w: 6 },
    { str: '0', x: 528, y: 518, w: 3 },
    { str: 'NULL', x: 533.9, y: 518, w: 14 },
  ]], { nombreArchivo: 'print-pdf.pdf' });
  ok(parsedPdf.length === 2 && parsedPdf[0].id === '26P01M01__26P01M01_49' && parsedPdf[0].items.length === 2
     && parsedPdf[0].items[1].cantidad_total === 2 && parsedPdf[0].items[1].cantidad_pendiente_pdf === 2
     && parsedPdf[1].id === 'SIN-COD__PROY24924B' && parsedPdf[1].tiene_codigo === false && parsedPdf[1].referencia === ''
     && Nucleo.normalizarCodigoProyecto('20-jul-26') === '' && Nucleo.normalizarCodigoProyecto('20JUL26') === '',
     'parsearFilasPdfProyecto soporta Cantidad SUM pegado, req vacío en línea 2, req/proy pegados y rechaza fechas como código');
}

console.log('\n• Invariantes del build (index.html y src/app.js)');
{
  const radios = (INDEX_HTML.match(/<input type="radio" name="tipoPedido"/g) || []).length;
  ok(radios === 4, 'TIPOS_PEDIDO conserva exactamente 4 radios en index.html');
  ok(/pdf\.js\/3\.11\.174\/pdf\.min\.js/.test(INDEX_HTML), 'index.html incluye pdf.js 3.11.174');
  ok(/id="proyectosModal"/.test(INDEX_HTML), 'index.html incluye proyectosModal');
  ok(/raw\.githubusercontent\.com\/'\s*\+\s*CONFIG\.GH_USUARIO\s*\+\s*'\/'\s*\+\s*CONFIG\.GH_REPO\s*\+\s*'\/'\s*\+\s*CONFIG\.GH_RAMA\s*\+\s*'\/'\s*\+\s*relativa/.test(APP_JS),
     'armarFuentes usa relativa (no codifica / como %2F)');
  ok(/json\.encoding === 'base64'/.test(APP_JS), 'descargarArchivoRepo no decodifica JSON reales con atob');
  ok(/p\.estado === 'PARCIAL'/.test(APP_JS) && /e === 'PARCIAL' \? 'parcial'/.test(APP_JS),
     'PARCIAL soportado en despacho y chipEstado');
}

console.log('\n• Smoke test DOM (jsdom) del flujo de Proyectos y Despacho');
async function correrDom() {
  const { JSDOM } = require('jsdom');
  const html = fs.readFileSync(path.join(RAIZ, 'index.html'), 'utf8');
  // Quitar scripts CDN externos y setInterval para ejecución determinística
  const htmlLocal = html.replace(/<script[^>]+src="https?:\/\/[^"]+"[^>]*><\/script>/g, '');
  const posts = [];
  const XLSX = {
    read: () => ({ SheetNames: ['Pedidos', 'Detalle', 'Empleados'], Sheets: { Pedidos: {}, Detalle: {}, Empleados: {} } }),
    utils: {
      sheet_to_json: () => [['N° PEDIDO']]
    }
  };
  const dom = new JSDOM(htmlLocal, {
    url: 'https://leavera77.github.io/PedidosdematerialesMariaGrande/',
    runScripts: 'dangerously',
    beforeParse(win) {
      win.setInterval = () => 0;
      win.XLSX = XLSX;
      win.confirm = () => true;
      win.alert = () => {};
      win.prompt = () => '';
      win.scrollTo = () => {};
      win.HTMLElement.prototype.scrollIntoView = () => {};
      // Sesión activa como 10246 (VERA)
      win.sessionStorage.setItem('pedidos_mg_sesion_v1', JSON.stringify({
        legajo: '10246', nombre: 'VERA, LEANDRO FEDERICO', vence: Date.now() + 3600000 * 10
      }));
      win.fetch = async (url, opts) => {
        const u = String(url);
        if (opts && opts.method === 'POST') {
          const body = JSON.parse(opts.body);
          posts.push(body);
          return { ok: true, status: 200, text: async () => JSON.stringify({ ok: true, nro_pedido: body.nro_pedido, remito: 'R-TEST', mail: { enviado: true, para: ['EECKERT@EJEMPLO.LOCAL'] } }) };
        }
        if (u.indexOf('proyectos=1') >= 0) {
          return { ok: true, status: 200, json: async () => Object.assign({ ok: true, app_version: '2.5', eliminados: [] }, INDICE_REAL) };
        }
        if (u.indexOf('Pedidos_Maria_Grande.xlsx') >= 0) {
          const buf = new ArrayBuffer(8);
          return { ok: true, status: 200, arrayBuffer: async () => buf };
        }
        return { ok: false, status: 404, text: async () => '' };
      };
    }
  });
  const doc = dom.window.document;
  await new Promise(r => setTimeout(r, 150));

  ok(doc.getElementById('verProyectosBtn').style.display === 'inline-flex', 'botón Proyectos (PDF) visible con sesión');
  ok(doc.getElementById('proyectosBanner').style.display === 'flex', 'banner rápido visible con sesión');

  // Abrir modal de proyectos
  doc.getElementById('abrirProyectosBannerBtn').click();
  await new Promise(r => setTimeout(r, 150));
  ok(doc.getElementById('proyectosModal').style.display === 'flex', 'proyectosModal se abre');
  ok(/VALDEZ VALERIA/.test(doc.getElementById('proyectosBody').textContent), 'muestra proyecto 26P03M12');

  // Filtrar por referencia
  const inpBusq = doc.getElementById('proyBuscarInput');
  inpBusq.value = 'valdez';
  inpBusq.dispatchEvent(new dom.window.Event('input'));
  ok(doc.querySelectorAll('.proy-card').length === 1, 'búsqueda por "valdez" mantiene 1 tarjeta');

  // Abrir detalle
  doc.querySelector('.proy-card').click();
  ok(!!doc.getElementById('proyImpPreview'), 'abre vista de detalle del proyecto');
  ok(doc.getElementById('proyImpPreview').textContent.includes('1-E-1555111-0642-1551-PENDIENTE-26P03M12'),
     'muestra imputación preliminar 1-E-1555111-0642-1551-PENDIENTE-26P03M12');

  // Tildar cable 03102013525 (74 disponibles)
  const chk = doc.querySelector('[data-proy-chk="03102013525"]');
  chk.checked = true;
  chk.dispatchEvent(new dom.window.Event('change'));
  const inpCant = doc.querySelector('[data-proy-cant="03102013525"]');
  ok(inpCant.value === '74', 'al tildar completa automáticamente el disponible (74)');

  // Probar exceso
  inpCant.value = '99';
  inpCant.dispatchEvent(new dom.window.Event('input'));
  ok(doc.getElementById('proyEnviarPedidoBtn').disabled === true, 'deshabilita envío si supera disponible');

  // Pedir 10
  inpCant.value = '10';
  inpCant.dispatchEvent(new dom.window.Event('input'));
  ok(doc.getElementById('proyEnviarPedidoBtn').disabled === false, 'habilita envío con cantidad válida (10)');
  doc.getElementById('proyEnviarPedidoBtn').click();
  await new Promise(r => setTimeout(r, 150));

  ok(posts.length === 1 && posts[0].uso === '' && posts[0].uso_en_entrega === true && posts[0].proyecto_id === '26P03M12__26P03M12_1' && posts[0].items[0].cantidad === 10,
     'envía pedido de proyecto con uso vacío, uso_en_entrega=true y 10 unidades');
  ok(doc.querySelector('[data-proy-cant="03102013525"]').dataset.max === '64',
     'bloqueo optimista local baja disponible de 74 a 64 al instante');

  // Cerrar comprobante y abrir Despacho con un pedido sin Uso simulado
  doc.getElementById('receiptModal').style.display = 'none';
  doc.getElementById('proyectosModal').style.display = 'none';
  XLSX.utils.sheet_to_json = (sh) => {
    if (sh === 'P') {
      return [
        ['N° PEDIDO', 'FECHA', 'LEGAJO', 'EMPLEADO', 'CÓDIGO DE OBRA', 'CUENTA', 'CENTRO DE COSTO', 'LOCALIZACIÓN', 'USO', 'IMPUTACIÓN', 'OBSERVACIONES', 'ESTADO', 'ÍTEMS', 'CANTIDAD PEDIDA', 'CANTIDAD ENTREGADA', 'FECHA ENTREGA', 'ENTREGADO POR', 'DISPOSITIVO', 'PROYECTO_ID', 'REFERENCIA_PROYECTO', 'PDF_VERSION'],
        ['P-20261217-101010-2222', '2026-12-17 10:10', '10486', 'GRIMALDI, GABRIEL', '26P03M12', '1555111', '0642', '1551', '', '1-E-1555111-0642-1551-PENDIENTE-26P03M12', 'Proyecto 26P03M12', 'PENDIENTE', 1, 10, 0, '', '', '', '26P03M12__26P03M12_1', 'VALDEZ VALERIA', 1]
      ];
    }
    if (sh === 'D') {
      return [
        ['N° PEDIDO', 'FECHA', 'LEGAJO', 'CÓDIGO DE OBRA', 'MATRÍCULA', 'DESCRIPCIÓN', 'UM', 'CANTIDAD', 'CANTIDAD ENTREGADA', 'PENDIENTE', 'CAUSA', 'ESTADO'],
        ['P-20261217-101010-2222', '2026-12-17 10:10', '10486', '26P03M12', '03102013525', 'Cable', 'Metro', 10, 0, 10, '', 'PENDIENTE']
      ];
    }
    return [['LEGAJO']];
  };
  XLSX.read = () => ({ SheetNames: ['Pedidos', 'Detalle', 'Empleados'], Sheets: { Pedidos: 'P', Detalle: 'D', Empleados: 'E' } });

  doc.getElementById('verDespachoBtn').click();
  await new Promise(r => setTimeout(r, 150));
  ok(/USO PENDIENTE/.test(doc.getElementById('despachoBody').textContent), 'Despacho muestra chip USO PENDIENTE');
  doc.querySelector('[data-despachar="P-20261217-101010-2222"]').click();
  ok(!!doc.getElementById('despachoUso'), 'formulario de despacho muestra combo de Uso obligatorio');
  doc.getElementById('despachoCompletarTodoBtn').click();
  ok(doc.getElementById('despachoGuardarBtn').disabled === true, 'sigue deshabilitado hasta elegir el Uso');

  const inpUso = doc.getElementById('despachoUso');
  inpUso.value = '3401';
  inpUso.dispatchEvent(new dom.window.Event('input'));
  ok(doc.getElementById('despachoImpPreview').textContent === '1-E-1555111-0642-1551-3401-26P03M12',
     'vista previa de imputación en despacho se actualiza a 3401');
  ok(doc.getElementById('despachoGuardarBtn').disabled === false, 'habilita Registrar entrega al cargar el Uso');
  doc.getElementById('despachoGuardarBtn').click();
  await new Promise(r => setTimeout(r, 150));
  ok(posts.length === 2 && posts[1].accion === 'pedido_entregar' && posts[1].uso === '3401' && posts[1].uso_en_entrega === true,
     'Despacho envía uso=3401 y uso_en_entrega=true');

  // Flujo DOM de proyecto NULL / no es obra (SIN-COD__2563914): sin campos de imputación al pedir,
  // y con imputación completa (4 combos + obra) en Despacho.
  doc.getElementById('despachoModal').style.display = 'none';
  doc.getElementById('verProyectosBtn').click();
  await new Promise(r => setTimeout(r, 100));
  if (doc.getElementById('proyVolverBtn')) doc.getElementById('proyVolverBtn').click();
  const busqN = doc.getElementById('proyBuscarInput');
  busqN.value = 'anker';
  busqN.dispatchEvent(new dom.window.Event('input'));
  ok(doc.querySelectorAll('.proy-card').length === 1 && /NO ES OBRA \(NULL\)/.test(doc.getElementById('proyectosBody').textContent),
     'búsqueda por "anker" muestra requerimiento NULL 2563914 como NO ES OBRA (NULL)');
  doc.querySelector('.proy-card').click();
  ok(!doc.getElementById('proyCuenta') && !doc.getElementById('proyCentro') && !doc.getElementById('proyUso') && !doc.getElementById('proyObra'),
     'solicitante NO ve campos de imputación en proyecto NULL');
  const chkN = doc.querySelector('[data-proy-chk="01710003501"]');
  chkN.checked = true;
  chkN.dispatchEvent(new dom.window.Event('change'));
  ok(doc.getElementById('proyEnviarPedidoBtn').disabled === false, 'proyecto NULL permite enviar sin imputación');
  doc.getElementById('proyEnviarPedidoBtn').click();
  await new Promise(r => setTimeout(r, 150));
  ok(posts.length === 3 && posts[2].imputacion_en_entrega === true && posts[2].cuenta === '' && posts[2].centro_costo === '' && posts[2].uso === '' && posts[2].obra === '00000000',
     'pedido NULL envía imputación vacía con imputacion_en_entrega=true y obra=00000000');

  XLSX.utils.sheet_to_json = (sh) => {
    if (sh === 'P') {
      return [
        ['N° PEDIDO', 'FECHA', 'LEGAJO', 'EMPLEADO', 'CÓDIGO DE OBRA', 'CUENTA', 'CENTRO DE COSTO', 'LOCALIZACIÓN', 'USO', 'IMPUTACIÓN', 'OBSERVACIONES', 'ESTADO', 'ÍTEMS', 'CANTIDAD PEDIDA', 'CANTIDAD ENTREGADA', 'FECHA ENTREGA', 'ENTREGADO POR', 'DISPOSITIVO', 'PROYECTO_ID', 'REFERENCIA_PROYECTO', 'PDF_VERSION'],
        ['P-20261217-102020-3333', '2026-12-17 10:20', '10486', 'GRIMALDI, GABRIEL', '00000000', '', '', '', '', '1-E-PENDIENTE-PENDIENTE-PENDIENTE-PENDIENTE-00000000', 'Llaves', 'PENDIENTE', 1, 4, 0, '', '', '', 'SIN-COD__2563914', 'LLAVES ANKER', 1]
      ];
    }
    if (sh === 'D') {
      return [
        ['N° PEDIDO', 'FECHA', 'LEGAJO', 'CÓDIGO DE OBRA', 'MATRÍCULA', 'DESCRIPCIÓN', 'UM', 'CANTIDAD', 'CANTIDAD ENTREGADA', 'PENDIENTE', 'CAUSA', 'ESTADO'],
        ['P-20261217-102020-3333', '2026-12-17 10:20', '10486', '00000000', '01710003501', 'LLave sistema ANKER', 'Pieza', 4, 0, 4, '', 'PENDIENTE']
      ];
    }
    return [['LEGAJO']];
  };
  doc.getElementById('proyectosModal').style.display = 'none';
  doc.getElementById('verDespachoBtn').click();
  await new Promise(r => setTimeout(r, 150));
  ok(/IMPUTACIÓN PENDIENTE/.test(doc.getElementById('despachoBody').textContent),
     'Despacho muestra chip IMPUTACIÓN PENDIENTE para pedido NULL');
  doc.querySelector('[data-despachar="P-20261217-102020-3333"]').click();
  ok(!!doc.getElementById('despachoCuenta') && !!doc.getElementById('despachoCentro') && !!doc.getElementById('despachoUbicacion') && !!doc.getElementById('despachoUso') && !!doc.getElementById('despachoObra'),
     'Despacho muestra los 4 combos de imputación + obra para pedido NULL');
  doc.getElementById('despachoCompletarTodoBtn').click();
  ok(doc.getElementById('despachoGuardarBtn').disabled === true, 'Despacho bloqueado hasta completar toda la imputación');
  for (const [id, val] of [['despachoCuenta', '5120100'], ['despachoCentro', '0253'], ['despachoUbicacion', '1551'], ['despachoUso', '3401']]) {
    const el = doc.getElementById(id);
    el.value = val;
    el.dispatchEvent(new dom.window.Event('input'));
  }
  ok(doc.getElementById('despachoImpPreview').textContent === '1-E-5120100-0253-1551-3401-00000000',
     'vista previa de imputación completa en Despacho');
  ok(doc.getElementById('despachoGuardarBtn').disabled === false, 'habilita Registrar entrega tras completar imputación');
  doc.getElementById('despachoGuardarBtn').click();
  await new Promise(r => setTimeout(r, 150));
  ok(posts.length === 4 && posts[3].cuenta === '5120100' && posts[3].centro_costo === '0253' && posts[3].ubicacion === '1551' && posts[3].uso === '3401' && posts[3].imputacion_en_entrega === true,
     'Despacho envía imputación completa en pedido_entregar');

  // Verificar que imprimirRemitoModal genera una sola copia (sin duplicado ni salto de hoja)
  dom.window.print = () => {};
  doc.getElementById('remitoContent').innerHTML = '<h3>ALMACÉN</h3><div class="receipt-nro">REMITO TEST</div>';
  dom.window.imprimirRemitoModal();
  const pa1 = doc.getElementById('printArea');
  ok(!!pa1 && pa1.querySelectorAll('.copia-remito').length === 1 && pa1.querySelectorAll('.salto-hoja').length === 0 && !/DUPLICADO/.test(pa1.innerHTML),
     'imprimirRemitoModal genera exactamente 1 copia sin DUPLICADO ni salto-hoja');
  // Llamar dos veces seguidas no duplica #printArea
  dom.window.imprimirRemitoModal();
  ok(doc.querySelectorAll('#printArea').length === 1, 'llamar imprimir dos veces no deja dos #printArea');
  if (doc.getElementById('printArea')) doc.getElementById('printArea').remove();

  // Verificar que desmarcar un ítem limpia su input y no queda en la selección
  const pCard = doc.getElementById('proyEnviarPedidoBtn');
  if (doc.getElementById('proyVolverBtn')) doc.getElementById('proyVolverBtn').click();
  doc.getElementById('verProyectosBtn').click();
  await new Promise(r => setTimeout(r, 80));
  if (doc.getElementById('proyBuscarInput')) {
    doc.getElementById('proyBuscarInput').value = 'valdez';
    doc.getElementById('proyBuscarInput').dispatchEvent(new dom.window.Event('input'));
    const c0 = doc.querySelector('.proy-card');
    if (c0) {
      c0.click();
      const ch = doc.querySelector('[data-proy-chk="03001080024"]');
      const ic = doc.querySelector('[data-proy-cant="03001080024"]');
      if (ch && ic) {
        ch.checked = true; ch.dispatchEvent(new dom.window.Event('change'));
        ok(ic.value !== '', 'marcar un ítem completa la cantidad');
        ch.checked = false; ch.dispatchEvent(new dom.window.Event('change'));
        ok(ic.value === '' && doc.getElementById('proyEnviarPedidoBtn').disabled === true,
           'desmarcar un ítem limpia el campo de cantidad y deshabilita envío si no quedan marcados');
      }
    }
  }

  dom.window.close();
}

// ── Números de línea siempre enteros (Nucleo + Code.gs) ──────────────────────
{
  const casosOk = [[1, 1], ['1', 1], ['01', 1], ['007', 7], ['1.0', 1], ['12.00', 12], ['3,0', 3], [' 4,00 ', 4], [5.0, 5]];
  for (const [ent, esp] of casosOk) {
    ok(Nucleo.normalizarLineaProyecto(ent) === esp, `normalizarLineaProyecto(${JSON.stringify(ent)}) === ${esp}`);
  }
  const casosMal = [0, '0', '00', -1, '-3', 1.5, '1.5', '1,2', '1, 2', 'abc', '', null, undefined, '1.'];
  for (const ent of casosMal) {
    ok(Nucleo.normalizarLineaProyecto(ent) === null, `normalizarLineaProyecto(${JSON.stringify(ent)}) === null`);
  }

  // Agrupación de matrícula repetida mantiene entero único y guarda lineas_origen
  const dup = Nucleo.agruparProyectosDesdeFilas([
    { requerimiento: 'REQ1', proyecto: '26P03M99', linea: '05.0', matricula: '03102013525', descripcion: 'Cable', cantidad_total: 10, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 10 },
    { requerimiento: 'REQ1', proyecto: '26P03M99', linea: '2,0', matricula: '03102013525', descripcion: 'Cable', cantidad_total: 5, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 5 },
    { requerimiento: 'REQ1', proyecto: '26P03M99', linea: '1.5', matricula: '03001080024', descripcion: 'Poste', cantidad_total: 1, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 1 },
    { requerimiento: 'REQ1', proyecto: '26P03M99', linea: '', matricula: '03001099999', descripcion: 'Otro', cantidad_total: 1, cantidad_entregada_pdf: 0, cantidad_pendiente_pdf: 1 }
  ], 'dup.pdf', []);
  const its = dup[0].items;
  ok(Number.isInteger(its[0].linea) && its[0].linea === 2, 'duplicado conserva menor línea entera (2)');
  ok(JSON.stringify(its[0].lineas_origen) === JSON.stringify([2, 5]), 'duplicado registra lineas_origen [2, 5]');
  ok(its[0].cantidad_total === 15, 'duplicado suma cantidades');
  ok(Number.isInteger(its[1].linea) && its[1].linea >= 1 && its[1].linea !== 2, 'línea decimal inválida recibe entero libre (1.5 -> ' + its[1].linea + ')');
  ok(Number.isInteger(its[2].linea) && its[2].linea >= 1 && its[2].linea !== 2 && its[2].linea !== its[1].linea, 'línea vacía recibe entero único sin colisión');
  ok(!('lineas_origen' in its[1]), 'ítem sin duplicado no agrega lineas_origen');

  // Code.gs normalizarProyectoEntrada_ fuerza enteros y limpia lineas_origen
  const gsSrc = fs.readFileSync(path.join(RAIZ, 'apps-script/Code.gs'), 'utf8');
  const sb = {};
  vm.createContext(sb);
  vm.runInContext(gsSrc, sb);
  const norm = JSON.parse(vm.runInContext(`JSON.stringify(normalizarProyectoEntrada_({
    id: '26P03M99__REQ1',
    codigo: '26P03M99',
    requerimiento: 'REQ1',
    items: [
      { linea: '03.0', matricula: '03102013525', cantidad_total: 4, lineas_origen: ['03', '7.0', 'abc', 1.5] },
      { linea: '1,2', matricula: '03001080024', cantidad_total: 2 },
      { linea: '0', matricula: '03001099999', cantidad_total: 1 }
    ]
  }, 'proyectos/pdfs/x.pdf', '10246', 'VERA', '2026-12-17'))`, sb));
  ok(norm.items[0].linea === 3 && Number.isInteger(norm.items[0].linea), 'Code.gs normaliza "03.0" -> 3');
  ok(JSON.stringify(norm.items[0].lineas_origen) === JSON.stringify([3, 7]), 'Code.gs filtra lineas_origen a enteros válidos');
  ok(Number.isInteger(norm.items[1].linea) && norm.items[1].linea === 2, 'Code.gs reemplaza "1,2" por entero libre 2');
  ok(Number.isInteger(norm.items[2].linea) && norm.items[2].linea === 4, 'Code.gs reemplaza "0" por entero libre 4 (evita colisión con 3)');
}

correrDom().then(() => {
  console.log('\n──────────────────────────────────────────');
  console.log('Pruebas de proyectos: ' + pasan + ' correctas, ' + fallan + ' fallidas');
  process.exit(fallan ? 1 : 0);
}).catch(err => {
  console.error('ERROR DOM:', err);
  process.exit(1);
});
