import test from 'node:test';
import assert from 'node:assert/strict';
import ExcelJS from 'exceljs';
import {
  buildCsvSemicolonWithBom,
  buildNisiraCompraRows,
  buildNisiraRqRows,
  buildTsv,
  classifyProductFamily,
  cleanAreasImport,
  computeDashboardMetrics,
  computeStockReconciliation,
  detectCropFromSedeOrSheet,
  ensureOcProductsInCatalog,
  formatCampaignLabel,
  formatDatePe,
  formatNisiraDate,
  formatPen,
  formatUnitPricePen,
  formatUsd,
  getCampaignFromMonth,
  getCampaignMonths,
  mergeCatalogProducts,
  NISIRA_COMPRA_HEADERS_LITERAL,
  NISIRA_RQ_HEADERS_LITERAL,
  normalizeCodeString,
  normalizeConsumerCode,
  normalizeSedeForCrop,
  normalizeUnitPricePen,
  parseBulkProductsText,
  parseNumericValue,
  pickBestActivePeriodo,
  recalculatePricesFromOcs,
  renormalizeOcLines,
  resolveOcPrice,
  resolveSedeConsumer,
} from './calculations';
import {
  OFFICIAL_AREAS_ARANDANOS,
  OFFICIAL_AREAS_UVA,
  SEED_AREAS_ARANDANOS,
  SEED_AREAS_UVA,
  SEED_BUDGETS_ARANDANOS,
  SEED_BUDGETS_UVA,
  SEED_CATALOG,
  SEED_EQUIVALENCES_ARANDANOS,
  SEED_EQUIVALENCES_UVA,
  SEED_REQUESTS_UVA,
} from './seedData';
import {
  AreaBudget,
  CatalogProduct,
  NisiraEquivalence,
  OFFICIAL_GERENCIAS,
  PurchaseOrderLine,
  RealStockEntry,
  RequestLine,
} from './types';
import {
  generateMasterBudgetTemplateWorkbook,
  generateMasterCatalogTemplateWorkbook,
  generateMasterEquivalencesTemplateWorkbook,
  generateOfficialTemplateWorkbook,
} from '../services/templateGenerator';
import {
  parseOcBufferWithMapping,
  parseRealStockBufferWithMapping,
  parseUserRequestBuffers,
} from '../services/fileParsers';

test('12-digit and 16-digit codes remain exact strings without scientific notation', () => {
  assert.equal(normalizeCodeString('252404100056'), '252404100056');
  assert.equal(normalizeCodeString(252404100056), '252404100056');
  assert.equal(normalizeCodeString('2026270000000097'), '2026270000000097');
  assert.equal(normalizeCodeString('  252404300082.0 '), '252404300082');
});

test('Product prefix classification routes 2524041, 2524043, and others accurately', () => {
  assert.equal(classifyProductFamily('252404100056'), 'UTILES_OFICINA');
  assert.equal(classifyProductFamily('252404300082'), 'LIMPIEZA_COMPUTO');
  assert.equal(classifyProductFamily('252601200015'), 'OTROS');
});

test('OC price update example: pencil S/ 0.50 -> OC S/ 0.60 updates applied price, area budget, and +20% variance', () => {
  const catalog: CatalogProduct[] = [
    {
      idProducto: '252404100056',
      dscProducto: 'LAPICERO AZUL',
      idMedida: 'UND',
      precioMex: 0.13,
      precioMexCurrency: 'USD',
      precioPresupuestadoPen: 0.50,
      familia: 'UTILES_OFICINA',
      activo: true,
    },
  ];
  const requests: RequestLine[] = [
    {
      id: 'r1',
      lotePeriodo: '2026-12',
      loteEtiqueta: '2026-12',
      fechaSolicitud: '2026-12-01',
      archivoOrigen: 'test.xlsx',
      codigo: '252404100056',
      producto: 'LAPICERO AZUL',
      um: 'UND',
      cantidad: 100,
      responsable: 'ANA',
      gerencia: 'GOMC',
      area: 'EMPAQUE Y PACKING',
      sede: 'PACKING',
      color: 'AZUL',
      familia: 'UTILES_OFICINA',
      estado: 'PENDIENTE_COMPRA',
      destino: 'COMPRA_MASIVA',
      precioPresupuestadoPen: 0.50,
      createdAt: '2026-12-01T00:00:00Z',
    },
  ];
  const budgets: AreaBudget[] = [
    {
      id: 'b1',
      periodo: '2026-12',
      tipoPeriodo: 'MENSUAL',
      sede: 'PACKING',
      gerencia: 'GOMC',
      area: 'EMPAQUE Y PACKING',
      presupuestoPen: 100,
    },
  ];
  const ocLines: PurchaseOrderLine[] = [
    {
      id: 'oc1',
      fileId: 'f1',
      archivoOrigen: 'OC1.xlsx',
      nroOc: 'OC-001',
      fechaOc: '2026-12-10',
      proveedor: 'TAILOY',
      codigoProducto: '252404100056',
      descripcion: 'LAPICERO AZUL',
      um: 'UND',
      cantidad: 100,
      precioUnitarioOriginal: 0.60,
      moneda: 'PEN',
      igvIncluido: false,
      precioUnitarioPen: 0.60,
      tipoCambioUsado: 3.75,
      periodo: '2026-12',
    },
  ];

  const recalc = recalculatePricesFromOcs({
    requests,
    catalog,
    ocLines,
    equivalences: [],
    rule: 'LAST_OC',
  });

  assert.equal(recalc.updatedRequests[0].precioRealOcPen, 0.60);
  assert.equal(recalc.updatedRequests[0].estado, 'OC_EMITIDA');
  assert.equal(recalc.impacts[0].variacionUnitariaPen, 0.10);
  assert.equal(recalc.impacts[0].variacionPct, 20);
  assert.equal(recalc.totalImpactoPen, 10);

  const dash = computeDashboardMetrics({
    requests: recalc.updatedRequests,
    budgets,
    ocLines,
    realStock: [],
    catalog: recalc.updatedCatalog,
    filters: { periodo: '2026-12', sede: 'ALL', gerencia: 'ALL', area: 'ALL', familia: 'ALL', estado: 'ALL' },
  });

  // Area had S/ 100 budget; 100 units * S/ 0.60 = S/ 60 real consumed -> S/ 40 remaining
  assert.equal(dash.consumidoRealPen, 60);
  assert.equal(dash.comprometidoPen, 0);
  assert.equal(dash.saldoContableRealPen, 40);
  assert.equal(dash.saldoProyectadoPen, 40);
  assert.equal(dash.impactoVariacionPen, 10);
  assert.equal(dash.impactoVariacionPct, 20);
  assert.equal(dash.semaforo, 'VERDE');
});

test('USD to PEN conversion and IGV normalization work accurately', () => {
  const penNoIgv = normalizeUnitPricePen({
    unitPrice: 10,
    currency: 'USD',
    exchangeRate: 3.75,
    igvIncluded: false,
    targetWithIgv: false,
    igvPct: 18,
  });
  assert.equal(penNoIgv, 37.5);

  const strippedIgv = normalizeUnitPricePen({
    unitPrice: 118,
    currency: 'PEN',
    exchangeRate: 3.75,
    igvIncluded: true,
    targetWithIgv: false,
    igvPct: 18,
  });
  assert.equal(strippedIgv, 100);
});

test('Stock reconciliation strictly computes Σ OC - Real and statuses', () => {
  const ocLines: PurchaseOrderLine[] = [
    {
      id: 'oc1', fileId: 'f1', archivoOrigen: 'a.xlsx', nroOc: 'OC-1', fechaOc: '2026-12-10',
      proveedor: 'P1', codigoProducto: '252404100200', descripcion: 'PAPEL A4', um: 'PQT',
      cantidad: 50, precioUnitarioOriginal: 10, moneda: 'PEN', igvIncluido: false,
      precioUnitarioPen: 10, tipoCambioUsado: 3.75, periodo: '2026-12',
    },
    {
      id: 'oc2', fileId: 'f1', archivoOrigen: 'a.xlsx', nroOc: 'OC-2', fechaOc: '2026-12-11',
      proveedor: 'P1', codigoProducto: '252404100010', descripcion: 'CALC', um: 'UND',
      cantidad: 5, precioUnitarioOriginal: 20, moneda: 'PEN', igvIncluido: false,
      precioUnitarioPen: 20, tipoCambioUsado: 3.75, periodo: '2026-12',
    },
  ];
  const realStock: RealStockEntry[] = [
    { id: 'rs1', codigoProducto: '252404100200', descripcion: 'PAPEL A4', cantidadReal: 35, fecha: '2026-12-15', archivoOrigen: 'r.csv', importedAt: '' },
    { id: 'rs2', codigoProducto: '252404100010', descripcion: 'CALC', cantidadReal: 6, fecha: '2026-12-15', archivoOrigen: 'r.csv', importedAt: '' },
  ];

  const rows = computeStockReconciliation({ requests: [], ocLines, realStock, catalog: [] });
  const papel = rows.find((r) => r.codigo === '252404100200')!;
  const calc = rows.find((r) => r.codigo === '252404100010')!;

  assert.equal(papel.pendienteOcMenosReal, 15);
  assert.equal(papel.estado, 'PENDIENTE');
  assert.equal(calc.pendienteOcMenosReal, -1);
  assert.equal(calc.estado, 'SOBRE_RECIBIDO');
});

test('NISIRA RQ & Compra TSV builders preserve 12 exact columns, empty tabs, and 16-digit partida string', () => {
  const eqs: NisiraEquivalence[] = [
    {
      id: 'e1', sede: 'PACKING', area: 'EMPAQUE Y PACKING',
      codConsumidorRq: 'ADMIN_CP_LC', actividadRq: '502',
      codConsumidorCompra: 'ADMI_ADM_UVA', partidaPresupuestal: '2026270000000097',
      codActividadCompra: '502', codLabor: '', codProyecto: '', observacionesCompra: 'NO',
    },
  ];
  const reqs: RequestLine[] = [
    {
      id: 'rq1', lotePeriodo: '2026-12', loteEtiqueta: 'L1', fechaSolicitud: '2026-12-01',
      archivoOrigen: 'a.xlsx', codigo: '252404100056', producto: 'LAPICERO', um: 'UND',
      cantidad: 10, responsable: 'A', gerencia: 'GOMC', area: 'EMPAQUE Y PACKING',
      sede: 'PACKING', color: 'AZUL', familia: 'UTILES_OFICINA', estado: 'APROBADO_RQ',
      destino: 'RQ_ALMACEN', precioPresupuestadoPen: 0.5, createdAt: '',
    },
    {
      id: 'cp1', lotePeriodo: '2026-12', loteEtiqueta: 'L1', fechaSolicitud: '2026-12-01',
      archivoOrigen: 'a.xlsx', codigo: '252404100200', producto: 'PAPEL', um: 'PQT',
      cantidad: 20, responsable: 'A', gerencia: 'GOMC', area: 'EMPAQUE Y PACKING',
      sede: 'PACKING', color: 'NO APLICA', familia: 'UTILES_OFICINA', estado: 'PENDIENTE_COMPRA',
      destino: 'COMPRA_MASIVA', precioPresupuestadoPen: 10.43, createdAt: '',
    },
  ];

  const rqRows = buildNisiraRqRows({
    requests: reqs, equivalences: eqs, paraFechaIso: '2026-12-29',
    dateFormat: 'YYYY-MM-DD', groupByProductAndConsumer: true, autoFillObservaciones: false,
  });
  assert.equal(rqRows.length, 1);
  const rqTsv = buildTsv(
    rqRows.map((r) => [
      r.item, r.codProducto, r.codUnidMedida, r.cantidad, r.codConsumidor,
      r.paraFecha, r.loteProduccion, r.serie, r.campDm, r.codClienteProveedor,
      r.observaciones, r.actividad,
    ]),
    NISIRA_RQ_HEADERS_LITERAL
  );
  const rqLines = rqTsv.split('\r\n');
  assert.equal(rqLines[0].split('\t').length, 12);
  assert.equal(rqLines[0].split('\t')[0], ' Item ');
  assert.equal(rqLines[1].split('\t').length, 12);
  assert.equal(rqLines[1].split('\t')[11], '502');

  const compraRows = buildNisiraCompraRows({
    requests: reqs, equivalences: eqs, catalog: [], paraFechaIso: '2026-12-29',
    dateFormat: 'MM-DD-YY', priceMode: 'ZERO', groupByProductConsumerPartida: true,
  });
  assert.equal(compraRows[0].partidaPresupuestal, '2026270000000097');
  assert.equal(compraRows[0].paraFecha, '12-29-26');
  assert.equal(compraRows[0].precio, 0);
  const compraTsv = buildTsv(
    compraRows.map((r) => [
      r.codProducto, r.codUnidMedida, r.cantidad, r.precio, r.codConsumidor,
      r.codClienteProveedor, r.partidaPresupuestal, r.paraFecha, r.codActividad,
      r.codLabor, r.observaciones, r.codProyecto,
    ]),
    NISIRA_COMPRA_HEADERS_LITERAL
  );
  assert.equal(compraTsv.split('\r\n')[1].split('\t')[6], '2026270000000097');
});

test('CSV semicolon export includes UTF-8 BOM and properly escapes quotes/semicolons', () => {
  const csv = buildCsvSemicolonWithBom(['CÓDIGO', 'DESCRIPCIÓN'], [['252404100056', 'PAÑO; "MICROFIBRA"']]);
  assert.ok(csv.startsWith('\uFEFF'));
  assert.ok(csv.includes('CÓDIGO;DESCRIPCIÓN'));
  assert.ok(csv.includes('252404100056;"PAÑO; ""MICROFIBRA"""'));
});

test('Area import cleaning detects typos, missing gerencias, and multi-gerencia conflicts', () => {
  const cleaned = cleanAreasImport([
    { area: ' FRIO ', gerencia: 'GOMC' },
    { area: 'FRIO', gerencia: 'GOI' },
    { area: 'APROVIONAMIENTO ESTRATEGICO', gerencia: 'GAF' },
    { area: 'TRANSPORTE', gerencia: '' },
  ]);
  const frio = cleaned.find((a) => a.area === 'FRIO')!;
  const aprov = cleaned.find((a) => a.area === 'APROVIONAMIENTO ESTRATEGICO')!;
  const transp = cleaned.find((a) => a.area === 'TRANSPORTE')!;

  assert.deepEqual(frio.conflictoGerencias, ['GOMC', 'GOI']);
  assert.equal(frio.resuelto, false);
  assert.ok(aprov.revisionFlag?.includes('APROVISIONAMIENTO'));
  assert.equal(transp.sinGerencia, true);
});

test('Date formatting outputs DD/MM/YYYY and NISIRA formats correctly', () => {
  assert.equal(formatDatePe('2026-12-29'), '29/12/2026');
  assert.equal(formatNisiraDate('2026-12-29', 'DD/MM/YYYY'), '29/12/2026');
  assert.equal(formatNisiraDate('2026-12-29', 'MM-DD-YY'), '12-29-26');
  assert.equal(formatNisiraDate('2026-12-29', 'YYYY-MM-DD'), '2026-12-29');
});

test('Currency formatting places negative sign before symbol (-S/ 7.55)', () => {
  assert.equal(formatPen(-7.55), '-S/ 7.55');
  assert.equal(formatPen(120.5), 'S/ 120.50');
  assert.equal(formatUsd(-15.8), '-$ 15.80');
});

test('Synthetic portfolio demo seed contains zero real company figures and clean non-duplicate areas per crop', () => {
  assert.equal(OFFICIAL_AREAS_UVA.length, 10);
  assert.equal(OFFICIAL_AREAS_ARANDANOS.length, 8);
  assert.equal(new Set(OFFICIAL_AREAS_UVA.map((a) => a.trim())).size, 10);
  assert.equal(new Set(OFFICIAL_AREAS_ARANDANOS.map((a) => a.trim())).size, 8);
  assert.ok(OFFICIAL_AREAS_UVA.includes('Servicios Compartidos'));
  assert.ok(OFFICIAL_AREAS_UVA.includes('Seguridad en el Trabajo'));
  assert.ok(OFFICIAL_AREAS_ARANDANOS.includes('Cosecha Campo'));
  assert.ok(OFFICIAL_AREAS_ARANDANOS.includes('Empaque Pisco'));

  // Budgets are synthetic round USD amounts matching 1-to-1 with areas
  assert.equal(SEED_BUDGETS_UVA.length, 10);
  assert.equal(SEED_BUDGETS_ARANDANOS.length, 8);
  const uvaSumUsd = SEED_BUDGETS_UVA.reduce((acc, b) => acc + (b.presupuestoUsd ?? 0), 0);
  const araSumUsd = SEED_BUDGETS_ARANDANOS.reduce((acc, b) => acc + (b.presupuestoUsd ?? 0), 0);
  assert.equal(uvaSumUsd, 25800);
  assert.equal(araSumUsd, 14000);
});

test('Bulk catalog paste parser handles TSV/CSV, skips header, preserves 12-digit codes, trims UM, and flags duplicates/errors', () => {
  const rawTsv = [
    'IDPRODUCTO\tDSC_PRODUCTO\tIDMEDIDA\tPRECIOMEX\tMONEDA',
    '252404100901\tFOLDER MANILA A4\tUND   \t0.20\tUSD',
    '252404300902\tALCOHOL EN GEL 1L\tFRA\t12.50\tPEN',
    '252404100901\tDUPLICADO EN BLOQUE\tUND\t0.30\tUSD',
    '252404100903\t\tUND\t1.00\tPEN',
  ].join('\n');

  const candidates = parseBulkProductsText({
    rawText: rawTsv,
    defaultCurrency: 'USD',
    exchangeRate: 3.75,
  });

  assert.equal(candidates.length, 4);
  assert.equal(candidates[0].idProducto, '252404100901');
  assert.equal(candidates[0].idMedida, 'UND');
  assert.equal(candidates[0].precioPresupuestadoPen, 0.75);
  assert.equal(candidates[0].familia, 'UTILES_OFICINA');
  assert.equal(candidates[0].error, undefined);

  assert.equal(candidates[1].idProducto, '252404300902');
  assert.equal(candidates[1].precioMexCurrency, 'PEN');
  assert.equal(candidates[1].precioPresupuestadoPen, 12.5);
  assert.equal(candidates[1].familia, 'LIMPIEZA_COMPUTO');

  assert.ok(candidates[2].error?.includes('duplicado'));
  assert.ok(candidates[3].error?.includes('descripción'));

  // Semicolon CSV support
  const csvCandidates = parseBulkProductsText({
    rawText: '252404100950;GRAPAS 26/6;CAJ;4.50;PEN',
    defaultCurrency: 'USD',
    exchangeRate: 3.75,
  });
  assert.equal(csvCandidates.length, 1);
  assert.equal(csvCandidates[0].dscProducto, 'GRAPAS 26/6');
  assert.equal(csvCandidates[0].precioPresupuestadoPen, 4.5);
});

test('mergeCatalogProducts supports both updateExisting=true and updateExisting=false', () => {
  const existing: CatalogProduct[] = [
    {
      idProducto: '252404100056',
      dscProducto: 'LAPICERO AZUL VIEJO',
      idMedida: 'UND',
      precioMex: 0.09,
      precioMexCurrency: 'USD',
      precioPresupuestadoPen: 0.34,
      familia: 'UTILES_OFICINA',
      activo: true,
    },
  ];
  const candidates = parseBulkProductsText({
    rawText: [
      '252404100056\tLAPICERO AZUL NUEVO\tUND\t0.12\tUSD',
      '252404100999\tPOST-IT AMARILLO\tPQT\t3.50\tPEN',
    ].join('\n'),
    defaultCurrency: 'USD',
    exchangeRate: 3.75,
  });

  const updatedRes = mergeCatalogProducts({ existing, candidates, updateExisting: true });
  assert.equal(updatedRes.addedCount, 1);
  assert.equal(updatedRes.updatedCount, 1);
  assert.equal(updatedRes.skippedCount, 0);
  assert.equal(updatedRes.merged.length, 2);
  assert.equal(
    updatedRes.merged.find((p) => p.idProducto === '252404100056')?.dscProducto,
    'LAPICERO AZUL NUEVO'
  );

  const skippedRes = mergeCatalogProducts({ existing, candidates, updateExisting: false });
  assert.equal(skippedRes.addedCount, 1);
  assert.equal(skippedRes.updatedCount, 0);
  assert.equal(skippedRes.skippedCount, 1);
  assert.equal(
    skippedRes.merged.find((p) => p.idProducto === '252404100056')?.dscProducto,
    'LAPICERO AZUL VIEJO'
  );
});

test('Agricultural campaign runs strictly April to March (26_27 = Abr 2026 - Mar 2027)', () => {
  assert.equal(getCampaignFromMonth('2026-03'), '25_26');
  assert.equal(getCampaignFromMonth('2026-04'), '26_27');
  assert.equal(getCampaignFromMonth('2026-12'), '26_27');
  assert.equal(getCampaignFromMonth('2027-01'), '26_27');
  assert.equal(getCampaignFromMonth('2027-03'), '26_27');
  assert.equal(getCampaignFromMonth('2027-04'), '27_28');

  const months = getCampaignMonths('26_27');
  assert.equal(months.length, 12);
  assert.equal(months[0], '2026-04');
  assert.equal(months[8], '2026-12');
  assert.equal(months[9], '2027-01');
  assert.equal(months[11], '2027-03');
  assert.equal(formatCampaignLabel('26_27'), 'Campaña 26_27 (Abr 2026 – Mar 2027)');
});

test('Dashboard metrics discount BOTH Regular orders and 05_EXCEPCIONES_EXTRAS (including unlinked emergency OCs) from campaign budget', () => {
  const budgets: AreaBudget[] = [
    {
      id: 'b-emp',
      periodo: '26_27',
      tipoPeriodo: 'ANUAL',
      sede: '*',
      gerencia: 'GOMC',
      area: 'Empaque',
      presupuestoUsd: 1000,
      presupuestoPen: 3750,
    },
  ];
  const requests: RequestLine[] = [
    {
      id: 'r-reg',
      lotePeriodo: '2026-04',
      loteEtiqueta: '01_PEDIDO_1',
      pedidoCarpeta: '01_PEDIDO_1',
      tipoPedido: 'REGULAR',
      fechaSolicitud: '2026-04-05',
      archivoOrigen: '01_PEDIDO_1/01_SOLICITUDES/sol.xlsx',
      codigo: '252404100056',
      producto: 'LAPICERO',
      um: 'UND',
      cantidad: 100,
      responsable: 'DEMO',
      gerencia: 'GOMC',
      area: 'Empaque',
      sede: 'PACKING',
      color: 'AZUL',
      familia: 'UTILES_OFICINA',
      estado: 'OC_EMITIDA',
      destino: 'COMPRA_MASIVA',
      precioPresupuestadoPen: 1.0,
      precioRealOcPen: 1.2,
      ocVinculada: 'OC-REG-01',
      createdAt: '',
    },
    {
      id: 'r-exc',
      lotePeriodo: '2026-06',
      loteEtiqueta: '05_EXCEPCIONES_EXTRAS',
      pedidoCarpeta: '05_EXCEPCIONES_EXTRAS',
      tipoPedido: 'EXCEPCION',
      fechaSolicitud: '2026-06-10',
      archivoOrigen: '05_EXCEPCIONES_EXTRAS/01_SOLICITUDES/extra.xlsx',
      codigo: '252404100200',
      producto: 'PAPEL A4',
      um: 'PQT',
      cantidad: 20,
      responsable: 'DEMO',
      gerencia: 'GOMC',
      area: 'Empaque',
      sede: 'PACKING',
      color: 'NO APLICA',
      familia: 'UTILES_OFICINA',
      estado: 'OC_EMITIDA',
      destino: 'COMPRA_MASIVA',
      precioPresupuestadoPen: 15.0,
      precioRealOcPen: 15.0,
      ocVinculada: 'OC-EXC-01',
      createdAt: '',
    },
  ];
  // Direct emergency OC in 05_EXCEPCIONES_EXTRAS without a linked request row
  const ocLines: PurchaseOrderLine[] = [
    {
      id: 'oc-direct-exc',
      fileId: 'f-exc',
      archivoOrigen: '05_EXCEPCIONES_EXTRAS/03_ORDENES_DE_COMPRA/OC_Emerg.xlsx',
      pedidoCarpeta: '05_EXCEPCIONES_EXTRAS',
      tipoPedido: 'EXCEPCION',
      nroOc: 'OC-EXC-99',
      fechaOc: '2026-06-15',
      proveedor: 'PROVEEDOR DEMO',
      codigoProducto: '252404300082',
      descripcion: 'ALCOHOL EMERGENCIA',
      um: 'UND',
      cantidad: 10,
      precioUnitarioOriginal: 20,
      moneda: 'PEN',
      igvIncluido: false,
      precioUnitarioPen: 20,
      tipoCambioUsado: 3.75,
      periodo: '2026-06',
    },
  ];

  const dash = computeDashboardMetrics({
    requests,
    budgets,
    ocLines,
    realStock: [],
    catalog: [],
    filters: { periodo: '26_27', sede: 'ALL', gerencia: 'ALL', area: 'ALL', familia: 'ALL', estado: 'ALL' },
    exchangeRate: 3.75,
  });

  // Regular OC = 100 * 1.20 = 120
  // Excepción OC = (20 * 15.00 = 300) + direct OC (10 * 20.00 = 200) = 500
  assert.equal(dash.consumidoRegularesPen, 120);
  assert.equal(dash.consumidoExcepcionesPen, 500);
  assert.equal(dash.consumidoRealPen, 620);
  assert.equal(dash.saldoContableRealPen, 3750 - 620);
  assert.equal(dash.byPedidoCarpeta.length, 2);
  const excFolder = dash.byPedidoCarpeta.find((f) => f.pedidoCarpeta === '05_EXCEPCIONES_EXTRAS')!;
  assert.equal(excFolder.tipoPedido, 'EXCEPCION');
  assert.equal(excFolder.consumidoRealPen, 500);
});

test('Official per-fundo NISIRA consumers resolve dynamically by sede AND ADM + Servicios Compartidos overrides to ADMIN_ADM_UVA', () => {
  assert.equal(resolveSedeConsumer('CASUARINAS', 'UVA'), 'ADMIN_CP_LC');
  assert.equal(resolveSedeConsumer('CHALLAPAMPA', 'UVA'), 'ADMIN_CP_CH');
  assert.equal(resolveSedeConsumer('EL ARENAL', 'UVA'), 'ADMIN_CP_EA');
  assert.equal(resolveSedeConsumer('LA ESPERANZA 1', 'UVA'), 'ADMIN_CP_LE');
  assert.equal(resolveSedeConsumer('LA ESPERANZA 2', 'UVA'), 'ADMIN_CP_LE2');
  assert.equal(resolveSedeConsumer('LA ESPERANZA 3', 'UVA'), 'ADMIN_CP_LE3');
  assert.equal(resolveSedeConsumer('LOS LAURELES', 'UVA'), 'ADMIN_CP_LL');
  assert.equal(resolveSedeConsumer('MILAGRITOS', 'UVA'), 'ADMIN_CP_ML');
  assert.equal(resolveSedeConsumer('PACKING', 'UVA'), 'ADMIN_PL');
  assert.equal(resolveSedeConsumer('ADM', 'UVA'), 'ADMIN_ADM');

  // Verify Arándanos Piscu/Pisco Campo vs Packing consumers
  assert.equal(resolveSedeConsumer('PISCU CAMPO', 'ARANDANOS'), 'ADMIN_CP');
  assert.equal(resolveSedeConsumer('PISCU PACKING', 'ARANDANOS'), 'ADMIN_PL');
  assert.equal(resolveSedeConsumer('PISCO CAMPO', 'ARANDANOS'), 'ADMIN_CP');
  assert.equal(resolveSedeConsumer('PISCO PACKING', 'ARANDANOS'), 'ADMIN_PL');

  // Reclassification scenario: Servicios Compartidos in CASUARINAS -> ADMIN_CP_LC, PACKING -> ADMIN_PL, ADM -> ADMIN_ADM_UVA
  const scRequests: RequestLine[] = [
    {
      id: 'sc-1', lotePeriodo: '2026-04', loteEtiqueta: 'L1', fechaSolicitud: '2026-04-05',
      archivoOrigen: 'u.xlsx', codigo: '252404100056', producto: 'LAPICERO', um: 'UND',
      cantidad: 10, responsable: 'ANA', gerencia: 'GAF', area: 'Servicios Compartidos',
      sede: 'CASUARINAS', color: 'AZUL', familia: 'UTILES_OFICINA', estado: 'APROBADO_RQ',
      destino: 'RQ_ALMACEN', precioPresupuestadoPen: 1.0, createdAt: '',
    },
    {
      id: 'sc-2', lotePeriodo: '2026-04', loteEtiqueta: 'L1', fechaSolicitud: '2026-04-05',
      archivoOrigen: 'u.xlsx', codigo: '252404100056', producto: 'LAPICERO', um: 'UND',
      cantidad: 15, responsable: 'ANA', gerencia: 'GAF', area: 'Servicios Compartidos',
      sede: 'PACKING', color: 'AZUL', familia: 'UTILES_OFICINA', estado: 'APROBADO_RQ',
      destino: 'RQ_ALMACEN', precioPresupuestadoPen: 1.0, createdAt: '',
    },
    {
      id: 'sc-3', lotePeriodo: '2026-04', loteEtiqueta: 'L1', fechaSolicitud: '2026-04-05',
      archivoOrigen: 'u.xlsx', codigo: '252404100056', producto: 'LAPICERO', um: 'UND',
      cantidad: 8, responsable: 'ANA', gerencia: 'GAF', area: 'Servicios Compartidos',
      sede: 'ADM', color: 'AZUL', familia: 'UTILES_OFICINA', estado: 'APROBADO_RQ',
      destino: 'RQ_ALMACEN', precioPresupuestadoPen: 1.0, createdAt: '',
    },
  ];
  const rqUva = buildNisiraRqRows({
    requests: scRequests,
    equivalences: SEED_EQUIVALENCES_UVA,
    paraFechaIso: '2026-04-10',
    dateFormat: 'YYYY-MM-DD',
    groupByProductAndConsumer: false,
    autoFillObservaciones: false,
  });
  assert.equal(rqUva[0].codConsumidor, 'ADMIN_CP_LC');
  assert.equal(rqUva[1].codConsumidor, 'ADMIN_PL');
  assert.equal(rqUva[2].codConsumidor, 'ADMIN_ADM_UVA');

  // Arándanos Piscu Campo vs Packing in Compra Masiva
  const piscuReqs: RequestLine[] = [
    {
      id: 'p-1', lotePeriodo: '2026-04', loteEtiqueta: 'L1', fechaSolicitud: '2026-04-05',
      archivoOrigen: 'u.xlsx', codigo: '252404100200', producto: 'PAPEL', um: 'PQT',
      cantidad: 5, responsable: 'LUIS', gerencia: 'GOA', area: 'Cosecha',
      sede: 'PISCU CAMPO', color: 'NO APLICA', familia: 'UTILES_OFICINA', estado: 'PENDIENTE_COMPRA',
      destino: 'COMPRA_MASIVA', precioPresupuestadoPen: 15.0, createdAt: '',
    },
    {
      id: 'p-2', lotePeriodo: '2026-04', loteEtiqueta: 'L1', fechaSolicitud: '2026-04-05',
      archivoOrigen: 'u.xlsx', codigo: '252404100200', producto: 'PAPEL', um: 'PQT',
      cantidad: 12, responsable: 'ELENA', gerencia: 'GOMC', area: 'Empaque',
      sede: 'PISCU PACKING', color: 'NO APLICA', familia: 'UTILES_OFICINA', estado: 'PENDIENTE_COMPRA',
      destino: 'COMPRA_MASIVA', precioPresupuestadoPen: 15.0, createdAt: '',
    },
  ];
  const compraAra = buildNisiraCompraRows({
    requests: piscuReqs,
    equivalences: SEED_EQUIVALENCES_ARANDANOS,
    catalog: SEED_CATALOG,
    paraFechaIso: '2026-04-10',
    dateFormat: 'YYYY-MM-DD',
    priceMode: 'ZERO',
    groupByProductConsumerPartida: false,
  });
  assert.equal(compraAra[0].codConsumidor, 'ADMIN_CP');
  assert.equal(compraAra[1].codConsumidor, 'ADMIN_PL');
});

test('Crop detection & sede normalization route only Piscu/Pisco to Arándanos and flag ambiguous La Esperanza / Piscu', () => {
  assert.equal(detectCropFromSedeOrSheet('PISCU CAMPO'), 'ARANDANOS');
  assert.equal(detectCropFromSedeOrSheet('PISCU PACKING'), 'ARANDANOS');
  assert.equal(detectCropFromSedeOrSheet('PISCO'), 'ARANDANOS');
  assert.equal(detectCropFromSedeOrSheet('CASUARINAS'), 'UVA');
  assert.equal(detectCropFromSedeOrSheet('LA ESPERANZA 3'), 'UVA');
  assert.equal(detectCropFromSedeOrSheet('ADM'), 'UVA');

  const ambigLe = normalizeSedeForCrop('LA ESPERANZA', 'LA ESPERANZA');
  assert.equal(ambigLe.crop, 'UVA');
  assert.equal(ambigLe.sede, 'LA ESPERANZA 1');
  assert.ok(ambigLe.warning?.includes('1, 2 o 3'));

  const ambigPiscu = normalizeSedeForCrop('PISCU', 'PISCU');
  assert.equal(ambigPiscu.crop, 'ARANDANOS');
  assert.equal(ambigPiscu.sede, 'PISCU CAMPO');
  assert.ok(ambigPiscu.warning?.includes('PISCU PACKING'));
});

test('Unified 1-file Excel template omits ADM tab, has 7 Uva tabs (1 LA ESPERANZA with 1/2/3 dropdown) + 1 PISCU tab, and round-trip import splits crops accurately', async () => {
  const buf = await generateOfficialTemplateWorkbook({
    onlyUtilesAndLimpieza: true,
    protectFormulaCells: false,
    campanaMes: '2026-04',
    gerencias: [...OFFICIAL_GERENCIAS],
    areasUva: SEED_AREAS_UVA,
    areasArandanos: SEED_AREAS_ARANDANOS,
    catalog: SEED_CATALOG,
  });

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf);

  const names = wb.worksheets.map((w) => w.name);
  assert.ok(!names.includes('ADM'), 'ADM sheet must NOT be in the user Excel template');
  assert.ok(names.includes('LA ESPERANZA'));
  assert.ok(!names.includes('LA ESPERANZA 1'));
  assert.ok(names.includes('PISCU'));
  assert.ok(names.includes('CASUARINAS'));
  assert.ok(names.includes('PACKING'));

  const wsLe = wb.getWorksheet('LA ESPERANZA')!;
  assert.equal(wsLe.getCell('I11').dataValidation?.formulae?.[0], 'MAESTROS!$D$2:$D$4');

  const wsPiscu = wb.getWorksheet('PISCU')!;
  assert.equal(wsPiscu.getCell('I11').dataValidation?.formulae?.[0], 'MAESTROS!$F$2:$F$3');

  // Populate 2 Uva rows and 2 Arándanos rows using valid SEED_CATALOG demo codes
  const wsCas = wb.getWorksheet('CASUARINAS')!;
  wsCas.getCell('C6').value = 'OPERADOR DEMO 1';
  wsCas.getCell('C7').value = 'EGS';
  wsCas.getCell('C8').value = 'Seguridad en el Trabajo';
  wsCas.getCell('B11').value = '252404100001';
  wsCas.getCell('C11').value = 'BOLIGRAFO TINTA SECA PUNTA FINA AZUL (DEMO)';
  wsCas.getCell('E11').value = 20;

  wsLe.getCell('C6').value = 'OPERADOR DEMO 2';
  wsLe.getCell('C7').value = 'GOA';
  wsLe.getCell('C8').value = 'Producción Campo';
  wsLe.getCell('B11').value = '252404100010';
  wsLe.getCell('C11').value = 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)';
  wsLe.getCell('E11').value = 5;
  wsLe.getCell('I11').value = 'LA ESPERANZA 2';

  wsPiscu.getCell('C6').value = 'OPERADOR PISCU';
  wsPiscu.getCell('C7').value = 'GOA';
  wsPiscu.getCell('C8').value = 'Cosecha Campo';
  wsPiscu.getCell('B11').value = '252404100001';
  wsPiscu.getCell('C11').value = 'BOLIGRAFO TINTA SECA PUNTA FINA AZUL (DEMO)';
  wsPiscu.getCell('E11').value = 50;
  wsPiscu.getCell('I11').value = 'PISCU CAMPO';

  wsPiscu.getCell('B12').value = '252404100010';
  wsPiscu.getCell('C12').value = 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)';
  wsPiscu.getCell('E12').value = 10;
  wsPiscu.getCell('I12').value = 'PISCU PACKING';

  const filledBuf = await wb.xlsx.writeBuffer();
  const parsed = parseUserRequestBuffers({
    buffers: [{ buffer: filledBuf as ArrayBuffer, fileName: 'Formato_Unificado_Abr2026.xlsx' }],
    catalog: SEED_CATALOG,
    existingRequests: [],
    lotePeriodo: '2026-04',
  });

  assert.equal(parsed.errorCount, 0);
  assert.equal(parsed.uvaCount, 2);
  assert.equal(parsed.arandanosCount, 2);

  assert.equal(parsed.rows.find((r) => r.sede === 'CASUARINAS')?.consumidorPreview, 'ADMIN_CP_LC');
  assert.equal(parsed.rows.find((r) => r.sede === 'LA ESPERANZA 2')?.consumidorPreview, 'ADMIN_CP_LE2');
  assert.equal(parsed.rows.find((r) => r.sede === 'PISCU CAMPO')?.consumidorPreview, 'ADMIN_CP');
  assert.equal(parsed.rows.find((r) => r.sede === 'PISCU PACKING')?.consumidorPreview, 'ADMIN_PL');
});

test('UTILES_OFICINA_2026 root folder scanner parses 00_MAESTROS, 01_PEDIDO_1, and 05_EXCEPCIONES_EXTRAS and deduplicates on re-scan', async () => {
  const { classifyRootFilePath, scanRootFolderBuffers } = await import('../services/rootFolderScanner');
  const { getDefaultSettingsForCrop } = await import('./seedData');

  // Verify folder path classifier
  const c1 = classifyRootFilePath('00_MAESTROS/Presupuesto_Campana_26_27.xlsx');
  assert.equal(c1.category, 'MAESTROS');
  const c2 = classifyRootFilePath('01_PEDIDO_1/01_SOLICITUDES/Formato_Abril.xlsx');
  assert.equal(c2.category, 'SOLICITUDES');
  assert.equal(c2.tipoPedido, 'REGULAR');
  const c3 = classifyRootFilePath('05_EXCEPCIONES_EXTRAS/03_ORDENES_DE_COMPRA/OC_Emergencia.xlsx');
  assert.equal(c3.category, 'ORDENES_DE_COMPRA');
  assert.equal(c3.tipoPedido, 'EXCEPCION');

  // Build synthetic budget workbook (00_MAESTROS)
  const wbBudget = new ExcelJS.Workbook();
  const wsB = wbBudget.addWorksheet('PRESUPUESTO');
  wsB.addRow(['CULTIVO', 'AREA', 'GERENCIA', 'PRESUPUESTO_USD', 'CAMPANA']);
  wsB.addRow(['UVA', 'Empaque y Packing', 'GOMC', 2500, '26_27']);
  wsB.addRow(['ARANDANOS', 'Cosecha Campo', 'GOA', 1800, '26_27']);
  const budgetBuf = (await wbBudget.xlsx.writeBuffer()) as ArrayBuffer;

  // Build synthetic OC workbook (05_EXCEPCIONES_EXTRAS)
  const wbOc = new ExcelJS.Workbook();
  const wsOc = wbOc.addWorksheet('OC');
  wsOc.addRow(['NRO_OC', 'FECHA', 'PROVEEDOR', 'CODIGO', 'DESCRIPCION', 'UM', 'CANTIDAD', 'PRECIO_UNIT', 'MONEDA', 'CONSUMIDOR']);
  wsOc.addRow(['OC-EXC-500', '2026-06-18', 'PROVEEDOR DEMO', '252404100001', 'BOLIGRAFO AZUL DEMO', 'UND', 40, 1.5, 'PEN', 'ADMIN_PL']);
  const ocBuf = (await wbOc.xlsx.writeBuffer()) as ArrayBuffer;

  const entries = [
    {
      relativePath: '00_MAESTROS/Presupuesto_Campana_26_27.xlsx',
      fileName: 'Presupuesto_Campana_26_27.xlsx',
      fileSize: 1024,
      lastModified: 1700000001,
      buffer: budgetBuf,
    },
    {
      relativePath: '05_EXCEPCIONES_EXTRAS/03_ORDENES_DE_COMPRA/OC_Emergencia.xlsx',
      fileName: 'OC_Emergencia.xlsx',
      fileSize: 2048,
      lastModified: 1700000002,
      buffer: ocBuf,
    },
  ];

  // First scan
  const scan1 = scanRootFolderBuffers({
    rootFolderName: 'UTILES_OFICINA_2026',
    entries,
    existingCatalog: SEED_CATALOG,
    existingRequests: [],
    existingRootSignatures: new Set<string>(),
    existingOcSignatures: new Set<string>(),
    settings: getDefaultSettingsForCrop('UVA'),
  });

  assert.equal(scan1.newProcessedFiles.length, 2);
  assert.equal(scan1.skippedDuplicatesCount, 0);
  assert.equal(scan1.budgetsUva.length, 1);
  assert.equal(scan1.budgetsArandanos.length, 1);
  assert.equal(scan1.ocLinesUva.length, 1);
  assert.equal(scan1.ocLinesUva[0].tipoPedido, 'EXCEPCION');
  assert.equal(scan1.ocLinesUva[0].pedidoCarpeta, '05_EXCEPCIONES_EXTRAS');

  // Re-scan identical files -> must skip all as duplicates with 0 duplicate lines
  const existingSigs = new Set(scan1.newProcessedFiles.map((f) => f.signature));
  const scan2 = scanRootFolderBuffers({
    rootFolderName: 'UTILES_OFICINA_2026',
    entries,
    existingCatalog: SEED_CATALOG,
    existingRequests: [],
    existingRootSignatures: existingSigs,
    existingOcSignatures: new Set<string>(),
    settings: getDefaultSettingsForCrop('UVA'),
  });

  assert.equal(scan2.newProcessedFiles.length, 0);
  assert.equal(scan2.skippedDuplicatesCount, 2);
  assert.equal(scan2.ocLinesUva.length, 0);
  assert.equal(scan2.budgetsUva.length, 0);
});

test('Root folder scan parses 00_MAESTROS-only folder (budget with title rows & campaign 27_28, catalog, equivalences) with 0 requests', async () => {
  const { scanRootFolderBuffers } = await import('../services/rootFolderScanner');
  const { getDefaultSettingsForCrop } = await import('./seedData');

  // Budget with 2 title rows above real headers and campaign inferred from filename
  const wbBudget = new ExcelJS.Workbook();
  const wsBudget = wbBudget.addWorksheet('UVA');
  wsBudget.addRow(['PRESUPUESTO ANUAL DE UTILES — OPERACION AGRICOLA']);
  wsBudget.addRow(['Campaña Abril 2027 - Marzo 2028']);
  wsBudget.addRow(['AREA', 'GERENCIA', 'SUMA DE US$']);
  wsBudget.addRow(['Calidad Campo', 'GOA', 2761.75]);
  wsBudget.addRow(['Contabilidad', 'GAF', 1448.8]);
  wsBudget.addRow(['Total general', '', 4210.55]);
  const budgetBuf = (await wbBudget.xlsx.writeBuffer()) as ArrayBuffer;

  // Catalog with title row above headers
  const wbCat = new ExcelJS.Workbook();
  const wsCat = wbCat.addWorksheet('CATALOGO');
  wsCat.addRow(['CATALOGO MAESTRO NISIRA']);
  wsCat.addRow(['IDPRODUCTO', 'DSC_PRODUCTO', 'IDMEDIDA', 'PRECIOMEX', 'MONEDA']);
  wsCat.addRow(['252404100999', 'PAPEL BOND A4 75G REAL', 'PAQ', 16.5, 'PEN']);
  const catBuf = (await wbCat.xlsx.writeBuffer()) as ArrayBuffer;

  // Equivalences
  const wbEq = new ExcelJS.Workbook();
  const wsEq = wbEq.addWorksheet('EQ');
  wsEq.addRow(['SEDE', 'AREA', 'COD_CONSUMIDOR_RQ', 'COD_CONSUMIDOR_COMPRA', 'PARTIDA_PRESUPUESTAL']);
  wsEq.addRow(['ADM', 'Servicios Compartidos', 'ADMIN_ADM_UVA', 'ADMIN_ADM_UVA', '2026270000000097']);
  const eqBuf = (await wbEq.xlsx.writeBuffer()) as ArrayBuffer;

  const scan = scanRootFolderBuffers({
    rootFolderName: 'UTILES_REAL_2027',
    entries: [
      {
        relativePath: '00_MAESTROS/Presupuesto_Campana_27_28.xlsx',
        fileName: 'Presupuesto_Campana_27_28.xlsx',
        fileSize: 900,
        lastModified: 1800000001,
        buffer: budgetBuf,
      },
      {
        relativePath: '00_MAESTROS/Catalogo_Utiles_NISIRA.xlsx',
        fileName: 'Catalogo_Utiles_NISIRA.xlsx',
        fileSize: 901,
        lastModified: 1800000002,
        buffer: catBuf,
      },
      {
        relativePath: '00_MAESTROS/Equivalencias_Consumidores.xlsx',
        fileName: 'Equivalencias_Consumidores.xlsx',
        fileSize: 902,
        lastModified: 1800000003,
        buffer: eqBuf,
      },
    ],
    existingCatalog: [],
    existingRequests: [],
    existingRootSignatures: new Set<string>(),
    existingOcSignatures: new Set<string>(),
    settings: getDefaultSettingsForCrop('UVA'),
  });

  assert.equal(scan.budgetsUva.length, 2);
  assert.equal(scan.budgetsUva[0].periodo, '27_28');
  assert.equal(scan.budgetsUva[0].presupuestoUsd, 2761.75);
  assert.equal(scan.catalogItems.length, 1);
  assert.equal(scan.catalogItems[0].idProducto, '252404100999');
  assert.equal(scan.equivalencesUva.length, 1);
  assert.equal(scan.equivalencesUva[0].codConsumidorRq, 'ADMIN_ADM_UVA');
  assert.equal(scan.requestsUva.length, 0);
  assert.equal(scan.ocLinesUva.length, 0);

  // pickBestActivePeriodo must automatically switch from default 26_27 to 27_28
  const bestPeriodo = pickBestActivePeriodo(scan.budgetsUva, [], '26_27', '26_27');
  assert.equal(bestPeriodo, '27_28');
});

test('normalizeConsumerCode unifies spaces, underscores, and hyphens (ADMIN CP CH / ADMIN CP_CH -> ADMIN_CP_CH)', () => {
  assert.equal(normalizeConsumerCode('ADMIN CP CH'), 'ADMIN_CP_CH');
  assert.equal(normalizeConsumerCode('ADMIN CP_CH'), 'ADMIN_CP_CH');
  assert.equal(normalizeConsumerCode('  admin   cp-ch  '), 'ADMIN_CP_CH');
  assert.equal(normalizeConsumerCode('ADMIN__CP / CH'), 'ADMIN_CP_CH');
  assert.equal(normalizeConsumerCode(''), '');
});

test('parseNumericValue fixes ambiguous thousands separators (1.207.83 -> 1207.83) and preserves up to 4 decimals', () => {
  assert.equal(parseNumericValue('1.207.83'), 1207.83);
  assert.equal(parseNumericValue('1.207.8355'), 1207.8355);
  assert.equal(parseNumericValue('0.1234'), 0.1234);
  assert.equal(parseNumericValue('1,207.83'), 1207.83);
  assert.equal(parseNumericValue('1.207,83'), 1207.83);
  assert.equal(parseNumericValue('1.200.500'), 1200500);
  assert.equal(parseNumericValue('S/ 1.207.8345'), 1207.8345);

  assert.equal(formatUnitPricePen(0.1234), 'S/ 0.1234');
  assert.equal(formatUnitPricePen(1207.83), 'S/ 1,207.83');
  assert.equal(formatUnitPricePen(1425.2394), 'S/ 1,425.2394');
});

test('OC absorption preserves 4-decimal P.UNITARIO, fixes 1.207.83, normalizes CONSUMIDOR, and toggles IGV 18% accurately', async () => {
  const { getDefaultSettingsForCrop } = await import('./seedData');
  const csv = [
    'NRO_OC;FECHA_OC;PROVEEDOR;CODIGO_PRODUCTO;DESCRIPCION;UM;CANTIDAD;P.UNITARIO;MONEDA;IGV_INCLUIDO;CONSUMIDOR',
    'OC-9001;2026-05-10;PROV DEMO;252404100001;BOLIGRAFO DEMO;UND;100;0.1234;PEN;NO;ADMIN CP CH',
    'OC-9002;2026-05-11;PROV DEMO;252404199999;TONER NUEVO;UND;2;1.207.83;PEN;NO;ADMIN CP_CH',
    'OC-9003;2026-05-12;PROV DEMO;252404100010;PAPEL CON IGV;PQT;10;11.8000;PEN;SI;ADMIN CP CH',
  ].join('\n');
  const buf = new TextEncoder().encode(csv).buffer;

  const settingsNoIgv = { ...getDefaultSettingsForCrop('UVA'), normalizarConIgv: false, igvPct: 18 };
  const lines = parseOcBufferWithMapping({
    buffer: buf,
    fileName: 'OC_Prueba.csv',
    fileId: 'f-test-oc',
    mapping: {
      nroOc: 'NRO_OC',
      fechaOc: 'FECHA_OC',
      proveedor: 'PROVEEDOR',
      codigoProducto: 'CODIGO_PRODUCTO',
      descripcion: 'DESCRIPCION',
      um: 'UM',
      cantidad: 'CANTIDAD',
      precioUnitario: 'P.UNITARIO',
      moneda: 'MONEDA',
      igvIncluido: 'IGV_INCLUIDO',
      codConsumidor: 'CONSUMIDOR',
      area: 'AREA',
    },
    settings: settingsNoIgv,
  });

  assert.equal(lines.length, 3);
  assert.equal(lines[0].codConsumidor, 'ADMIN_CP_CH');
  assert.equal(lines[0].precioUnitarioOriginal, 0.1234);
  assert.equal(lines[0].precioUnitarioPen, 0.1234);
  assert.equal(lines[1].codConsumidor, 'ADMIN_CP_CH');
  assert.equal(lines[1].precioUnitarioOriginal, 1207.83);
  assert.equal(lines[1].precioUnitarioPen, 1207.83);
  // Line 3 came WITH IGV (11.80) and target is WITHOUT IGV -> stripped to 10.00
  assert.equal(lines[2].precioUnitarioPen, 10);

  // Now toggle settings to normalizarConIgv: true (+18% for sin-IGV lines, unchanged for con-IGV line)
  const settingsWithIgv = { ...settingsNoIgv, normalizarConIgv: true };
  const renorm = renormalizeOcLines({ ocLines: lines, settings: settingsWithIgv });
  assert.equal(renorm[0].precioUnitarioPen, 0.1456); // 0.1234 * 1.18 = 0.145612 -> 0.1456
  assert.equal(renorm[1].precioUnitarioPen, 1425.2394); // 1207.83 * 1.18 = 1425.2394
  assert.equal(renorm[2].precioUnitarioPen, 11.8); // already had IGV -> stays 11.8
});

test('Unknown OC CODIGO is auto-created as Pendiente de revisar en catálogo instead of discarded, and resolveOcPrice preserves 4 decimals', () => {
  const existingCatalog: CatalogProduct[] = [
    {
      idProducto: '252404100001',
      dscProducto: 'BOLIGRAFO DEMO',
      idMedida: 'UND',
      precioMex: 0.12,
      precioMexCurrency: 'PEN',
      precioPresupuestadoPen: 0.12,
      familia: 'UTILES_OFICINA',
      activo: true,
    },
  ];
  const ocLines: PurchaseOrderLine[] = [
    {
      id: 'oc-new-1',
      fileId: 'f1',
      archivoOrigen: 'OC.xlsx',
      nroOc: 'OC-9002',
      fechaOc: '2026-05-11',
      proveedor: 'PROV DEMO',
      codigoProducto: '252404199999',
      descripcion: 'TONER NUEVO SIN CATALOGO',
      um: 'UND',
      cantidad: 2,
      precioUnitarioOriginal: 1207.8345,
      moneda: 'PEN',
      igvIncluido: false,
      precioUnitarioPen: 1207.8345,
      tipoCambioUsado: 3.75,
      periodo: '2026-05',
      codConsumidor: 'ADMIN_CP_CH',
    },
  ];

  const ensured = ensureOcProductsInCatalog({ catalog: existingCatalog, ocLines });
  assert.equal(ensured.createdProducts.length, 1);
  assert.equal(ensured.createdProducts[0].idProducto, '252404199999');
  assert.equal(ensured.createdProducts[0].pendienteRevisionCatalogo, true);
  assert.equal(ensured.createdProducts[0].origenCatalogo, 'OC_AUTO');
  assert.equal(ensured.createdProducts[0].precioPresupuestadoPen, 1207.8345);

  const resolved = resolveOcPrice({
    codigoProducto: '252404199999',
    ocLines,
    rule: 'LAST_OC',
    codConsumidor: 'ADMIN CP CH',
  });
  assert.ok(resolved);
  assert.equal(resolved.precioRealOcPen, 1207.8345);

  const recalc = recalculatePricesFromOcs({
    requests: [],
    catalog: existingCatalog,
    ocLines,
    equivalences: [],
    rule: 'LAST_OC',
  });
  assert.equal(recalc.autoCreatedCatalogProducts.length, 1);
  assert.equal(recalc.updatedCatalog.length, 2);

  // Confirming the product via official catalog merge clears pendienteRevisionCatalogo
  const candidates = parseBulkProductsText({
    rawText: '252404199999\tTONER OFICIAL\tUND\t1207.8345\tPEN',
    defaultCurrency: 'PEN',
    exchangeRate: 3.75,
  });
  const merged = mergeCatalogProducts({
    existing: recalc.updatedCatalog,
    candidates,
    updateExisting: true,
  });
  const confirmed = merged.merged.find((p) => p.idProducto === '252404199999')!;
  assert.equal(confirmed.pendienteRevisionCatalogo, false);
  assert.equal(confirmed.origenCatalogo, 'MAESTRO');
  assert.equal(confirmed.dscProducto, 'TONER OFICIAL');
});

test('RQ files are absorbed strictly as quantity movements (retiro/consumo) ignoring prices, while OC files supply prices and purchases', async () => {
  const { scanRootFolderBuffers } = await import('../services/rootFolderScanner');
  const { getDefaultSettingsForCrop } = await import('./seedData');

  // Build RQ workbook with a bogus price column that MUST be ignored
  const wbRq = new ExcelJS.Workbook();
  const wsRq = wbRq.addWorksheet('REQUERIMIENTOS');
  wsRq.addRow(['REPORTE DE REQUERIMIENTOS NISIRA']);
  wsRq.addRow(['NRO_RQ', 'FECHA', 'CODIGO', 'DESCRIPCION', 'CANTIDAD', 'CONSUMIDOR', 'P.UNITARIO']);
  wsRq.addRow(['RQ-7001', '2026-05-12', '252404100001', 'BOLIGRAFO DEMO', 40, 'ADMIN CP_CH', 999.99]);
  const rqBuf = (await wbRq.xlsx.writeBuffer()) as ArrayBuffer;

  // Also test direct parseRealStockBufferWithMapping
  const directRq = parseRealStockBufferWithMapping({
    buffer: rqBuf,
    fileName: 'RQ_Mayo.xlsx',
    mapping: {
      codigoProducto: 'CODIGO',
      descripcion: 'DESCRIPCION',
      cantidadReal: 'CANTIDAD',
      fecha: 'FECHA',
      sede: 'SEDE',
      codConsumidor: 'CONSUMIDOR',
      nroRq: 'NRO_RQ',
    },
  });
  assert.equal(directRq.length, 1);
  assert.equal(directRq[0].codigoProducto, '252404100001');
  assert.equal(directRq[0].cantidadReal, 40);
  assert.equal(directRq[0].codConsumidor, 'ADMIN_CP_CH');
  assert.equal(directRq[0].nroRq, 'RQ-7001');
  assert.equal(directRq[0].tipoMovimiento, 'RQ_RETIRO');

  // Build OC workbook with real 4-decimal price and ambiguous thousands separator
  const wbOc = new ExcelJS.Workbook();
  const wsOc = wbOc.addWorksheet('OC');
  wsOc.addRow(['NRO_OC', 'FECHA', 'PROVEEDOR', 'CODIGO', 'DESCRIPCION', 'UM', 'CANTIDAD', 'P.UNITARIO', 'MONEDA', 'IGV_INCLUIDO', 'CONSUMIDOR']);
  wsOc.addRow(['OC-8001', '2026-05-13', 'PROV REAL', '252404100001', 'BOLIGRAFO DEMO', 'UND', 100, '0.1234', 'PEN', 'NO', 'ADMIN CP CH']);
  wsOc.addRow(['OC-8002', '2026-05-13', 'PROV REAL', '252404188888', 'ITEM EXTRA OC', 'UND', 1, '1.207.83', 'PEN', 'NO', 'ADMIN CP_CH']);
  const ocBuf = (await wbOc.xlsx.writeBuffer()) as ArrayBuffer;

  const scan = scanRootFolderBuffers({
    rootFolderName: 'UTILES_OFICINA_2026',
    entries: [
      {
        relativePath: '01_PEDIDO_1/02_REQUERIMIENTOS_RQ/RQ_Mayo.xlsx',
        fileName: 'RQ_Mayo.xlsx',
        fileSize: 1000,
        lastModified: 1700000201,
        buffer: rqBuf,
      },
      {
        relativePath: '01_PEDIDO_1/03_ORDENES_DE_COMPRA/OC_Mayo.xlsx',
        fileName: 'OC_Mayo.xlsx',
        fileSize: 1200,
        lastModified: 1700000202,
        buffer: ocBuf,
      },
    ],
    existingCatalog: SEED_CATALOG,
    existingRequests: [],
    existingRootSignatures: new Set<string>(),
    existingOcSignatures: new Set<string>(),
    settings: getDefaultSettingsForCrop('UVA'),
  });

  // RQ went strictly into realStockUva as RQ_RETIRO, NOT ocLinesUva
  assert.equal(scan.realStockUva.length, 1);
  assert.equal(scan.realStockUva[0].cantidadReal, 40);
  assert.equal(scan.realStockUva[0].codConsumidor, 'ADMIN_CP_CH');
  assert.equal(scan.realStockUva[0].tipoMovimiento, 'RQ_RETIRO');

  // OC went into ocLinesUva with 4-decimal & fixed thousands prices and normalized consumer
  assert.equal(scan.ocLinesUva.length, 2);
  assert.equal(scan.ocLinesUva[0].precioUnitarioPen, 0.1234);
  assert.equal(scan.ocLinesUva[0].codConsumidor, 'ADMIN_CP_CH');
  assert.equal(scan.ocLinesUva[1].precioUnitarioPen, 1207.83);
  assert.equal(scan.ocLinesUva[1].codConsumidor, 'ADMIN_CP_CH');
});

test('3-Excel 00_MAESTROS templates (Catalogo, Equivalencias, Presupuesto) generate valid workbooks and round-trip cleanly via scanRootFolderBuffers', async () => {
  const { scanRootFolderBuffers } = await import('../services/rootFolderScanner');
  const { getDefaultSettingsForCrop } = await import('./seedData');

  // 1. EMPTY_WITH_EXAMPLES mode round-trip
  const catBuf = await generateMasterCatalogTemplateWorkbook({ mode: 'EMPTY_WITH_EXAMPLES' });
  const eqBuf = await generateMasterEquivalencesTemplateWorkbook({ mode: 'EMPTY_WITH_EXAMPLES' });
  const budBuf = await generateMasterBudgetTemplateWorkbook({
    mode: 'EMPTY_WITH_EXAMPLES',
    campana: '27_28',
    gerencias: [...OFFICIAL_GERENCIAS],
  });

  // Verify INSTRUCCIONES tab exists in all 3 and will NOT pollute parsed data
  const wbCat = new ExcelJS.Workbook();
  await wbCat.xlsx.load(catBuf);
  assert.ok(wbCat.worksheets.some((w) => w.name === 'CATALOGO'));
  assert.ok(wbCat.worksheets.some((w) => w.name === 'INSTRUCCIONES'));

  const scanExamples = scanRootFolderBuffers({
    rootFolderName: 'UTILES_OFICINA_2027',
    entries: [
      {
        relativePath: '00_MAESTROS/Catalogo_Utiles_NISIRA.xlsx',
        fileName: 'Catalogo_Utiles_NISIRA.xlsx',
        fileSize: catBuf.byteLength,
        lastModified: 1800001001,
        buffer: catBuf,
      },
      {
        relativePath: '00_MAESTROS/Equivalencias_Consumidores.xlsx',
        fileName: 'Equivalencias_Consumidores.xlsx',
        fileSize: eqBuf.byteLength,
        lastModified: 1800001002,
        buffer: eqBuf,
      },
      {
        relativePath: '00_MAESTROS/Presupuesto_Campana_27_28.xlsx',
        fileName: 'Presupuesto_Campana_27_28.xlsx',
        fileSize: budBuf.byteLength,
        lastModified: 1800001003,
        buffer: budBuf,
      },
    ],
    existingCatalog: [],
    existingRequests: [],
    existingRootSignatures: new Set<string>(),
    existingOcSignatures: new Set<string>(),
    settings: getDefaultSettingsForCrop('UVA'),
  });

  assert.equal(scanExamples.newProcessedFiles.length, 3);
  assert.equal(scanExamples.catalogItems.length, 3);
  assert.equal(scanExamples.catalogItems[0].idProducto, '252404100001');
  assert.equal(scanExamples.catalogItems[0].precioMex, 0.125);
  assert.ok(scanExamples.equivalencesUva.length >= 10);
  assert.ok(scanExamples.equivalencesArandanos.length >= 2);
  assert.equal(
    scanExamples.equivalencesUva.find((e) => e.sede === 'ADM' && e.area === 'Servicios Compartidos')
      ?.codConsumidorRq,
    'ADMIN_ADM_UVA'
  );
  assert.equal(scanExamples.equivalencesUva[0].partidaPresupuestal, '2026270000000097');
  assert.equal(scanExamples.budgetsUva.length, 2);
  assert.equal(scanExamples.budgetsArandanos.length, 2);
  assert.equal(scanExamples.budgetsUva[0].periodo, '27_28');
  assert.equal(scanExamples.budgetsUva[0].presupuestoUsd, 3500);
  assert.equal(scanExamples.budgetsArandanos[0].periodo, '27_28');

  // 2. PREFILL_CURRENT mode round-trip with PEN-only & USD budgets
  const prefillBudBuf = await generateMasterBudgetTemplateWorkbook({
    mode: 'PREFILL_CURRENT',
    campana: '26_27',
    budgetsUva: [
      ...SEED_BUDGETS_UVA,
      {
        id: 'pen-only-1',
        periodo: '26_27',
        tipoPeriodo: 'ANUAL',
        sede: '*',
        gerencia: 'GAF',
        area: 'Área Soles',
        presupuestoPen: 1500,
      },
    ],
    budgetsArandanos: SEED_BUDGETS_ARANDANOS,
  });

  const scanPrefill = scanRootFolderBuffers({
    rootFolderName: 'UTILES_OFICINA_2026',
    entries: [
      {
        relativePath: '00_MAESTROS/Presupuesto_Campana_26_27.xlsx',
        fileName: 'Presupuesto_Campana_26_27.xlsx',
        fileSize: prefillBudBuf.byteLength,
        lastModified: 1800001009,
        buffer: prefillBudBuf,
      },
    ],
    existingCatalog: [],
    existingRequests: [],
    existingRootSignatures: new Set<string>(),
    existingOcSignatures: new Set<string>(),
    settings: getDefaultSettingsForCrop('UVA'),
  });

  assert.equal(scanPrefill.budgetsUva.length, SEED_BUDGETS_UVA.length + 1);
  assert.equal(scanPrefill.budgetsArandanos.length, SEED_BUDGETS_ARANDANOS.length);
  const penOnly = scanPrefill.budgetsUva.find((b) => b.area === 'Área Soles')!;
  assert.equal(penOnly.presupuestoPen, 1500);
  assert.equal(penOnly.presupuestoUsd, undefined);
});

test('Dashboard area filter matches budgets regardless of uppercase, accents, or spacing (cleanAreasImport vs Excel budgets)', () => {
  const budgets: AreaBudget[] = [
    {
      id: 'b1',
      periodo: '27_28',
      tipoPeriodo: 'CAMPANA',
      sede: '*',
      gerencia: 'GAF',
      area: 'Administración y Finanzas',
      presupuestoUsd: 2400,
      presupuestoPen: 9000,
    },
    {
      id: 'b2',
      periodo: '27_28',
      tipoPeriodo: 'CAMPANA',
      sede: '*',
      gerencia: 'GOMC',
      area: 'Empaque y Packing',
      presupuestoUsd: 3500,
      presupuestoPen: 13125,
    },
  ];
  const cleanedAreas = cleanAreasImport(budgets.map((b) => ({ area: b.area, gerencia: b.gerencia })));
  const adminUpper = cleanedAreas.find((a) => a.area.includes('ADMIN'))!.area;
  const packingUpper = cleanedAreas.find((a) => a.area.includes('PACKING'))!.area;

  // Selecting UPPERCASE area from cleanAreasImport OR accent-stripped variant must match mixed-case budget
  const dashAdmin = computeDashboardMetrics({
    requests: [],
    budgets,
    ocLines: [],
    realStock: [],
    catalog: [],
    filters: { periodo: '27_28', sede: 'ALL', gerencia: 'ALL', area: adminUpper, familia: 'ALL', estado: 'ALL' },
    exchangeRate: 3.75,
  });
  assert.equal(dashAdmin.presupuestoTotalUsd, 2400);
  assert.equal(dashAdmin.presupuestoTotalPen, 9000);
  assert.equal(dashAdmin.byArea.length, 1);

  const dashAdminNoAccent = computeDashboardMetrics({
    requests: [],
    budgets,
    ocLines: [],
    realStock: [],
    catalog: [],
    filters: {
      periodo: '27_28',
      sede: 'ALL',
      gerencia: 'ALL',
      area: 'ADMINISTRACION Y FINANZAS',
      familia: 'ALL',
      estado: 'ALL',
    },
    exchangeRate: 3.75,
  });
  assert.equal(dashAdminNoAccent.presupuestoTotalUsd, 2400);
  assert.equal(dashAdminNoAccent.byArea.length, 1);

  const dashPacking = computeDashboardMetrics({
    requests: [],
    budgets,
    ocLines: [],
    realStock: [],
    catalog: [],
    filters: { periodo: '27_28', sede: 'ALL', gerencia: 'ALL', area: packingUpper, familia: 'ALL', estado: 'ALL' },
    exchangeRate: 3.75,
  });
  assert.equal(dashPacking.presupuestoTotalUsd, 3500);
  assert.equal(dashPacking.byArea.length, 1);
});

test('parseNisiraOcPdfPages parses multi-item NISIRA OC PDF with wrapped description, 4-decimal price, USD, PISCO routing, and IGV 18% toggle', async () => {
  const { parseNisiraOcPdfPages } = await import('../services/pdfOcParser');
  const { scanRootFolderBuffers } = await import('../services/rootFolderScanner');
  const { getDefaultSettingsForCrop } = await import('./seedData');

  const syntheticPage = [
    { str: 'ORDEN DE COMPRA', x: 419, y: 738 },
    { str: '0002/0098765', x: 456, y: 722 },
    { str: 'PROVEEDOR', x: 18, y: 695 },
    { str: 'PROVEEDOR INDUSTRIAL DEMO S.A.C.', x: 96, y: 695 },
    { str: 'FECHA', x: 351, y: 695 },
    { str: '15/06/2026', x: 430, y: 695 },
    { str: 'SUCURSAL', x: 351, y: 682 },
    { str: 'PISCO', x: 430, y: 682 },
    { str: 'ALMACEN', x: 351, y: 669 },
    { str: 'ALMACEN PISCO', x: 430, y: 669 },
    { str: 'AREA', x: 351, y: 656 },
    { str: 'OPERACIONES', x: 430, y: 656 },
    { str: 'MONEDA', x: 351, y: 643 },
    { str: 'Dolares', x: 430, y: 643 },
    // Table header
    { str: '#', x: 21, y: 611 },
    { str: 'CODIGO', x: 51, y: 611 },
    { str: 'DESCRIPCION', x: 159, y: 611 },
    { str: 'U.M.', x: 365, y: 611 },
    { str: 'CANTIDAD', x: 389, y: 611 },
    { str: 'P.UNITARIO', x: 443, y: 611 },
    { str: 'TOTAL', x: 521, y: 611 },
    // Row 1 (wrapped description across 2 lines)
    { str: '001', x: 20, y: 601 },
    { str: '252404100083', x: 46, y: 601 },
    { str: 'PLUMON PARA PIZARRA', x: 108, y: 601 },
    { str: 'UND', x: 360, y: 601 },
    { str: '10.000', x: 407, y: 601 },
    { str: '1.2550', x: 472, y: 601 },
    { str: '12.55', x: 534, y: 601 },
    { str: 'PUNTA GRUESA AZUL', x: 108, y: 590 },
    // Row 2
    { str: '002', x: 20, y: 576 },
    { str: '252404199901', x: 46, y: 576 },
    { str: 'TONER LASER NEGRO', x: 108, y: 576 },
    { str: 'UND', x: 360, y: 576 },
    { str: '2.000', x: 407, y: 576 },
    { str: '100.0000', x: 472, y: 576 },
    { str: '200.00', x: 534, y: 576 },
    // Footer
    { str: 'VALOR VENTA', x: 402, y: 550 },
    { str: 'US$', x: 475, y: 550 },
    { str: '212.55', x: 534, y: 550 },
    { str: 'I.G.V.', x: 402, y: 536 },
    { str: '18.00%', x: 446, y: 536 },
    { str: '38.26', x: 534, y: 536 },
    { str: 'TOTAL', x: 402, y: 522 },
    { str: '250.81', x: 534, y: 522 },
  ];

  const baseSettings = {
    ...getDefaultSettingsForCrop('ARANDANOS'),
    tipoCambioUsdPen: 3.75,
    normalizarConIgv: false,
    igvPct: 18,
  };

  const parsedNoIgv = parseNisiraOcPdfPages({
    pages: [syntheticPage],
    fileName: 'OCO_98765.pdf',
    relativePath: '01_PEDIDO_1/03_ORDENES_DE_COMPRA/OCO_98765.pdf',
    fileId: 'pdf-synth-1',
    pedidoCarpeta: '01_PEDIDO_1',
    tipoPedido: 'REGULAR',
    settings: baseSettings,
  });

  assert.equal(parsedNoIgv.nroOc, '0002/0098765');
  assert.equal(parsedNoIgv.fechaOc, '2026-06-15');
  assert.equal(parsedNoIgv.moneda, 'USD');
  assert.equal(parsedNoIgv.igvIncluido, false);
  assert.equal(parsedNoIgv.uvaLines.length, 0);
  assert.equal(parsedNoIgv.arandanosLines.length, 2);
  assert.equal(parsedNoIgv.arandanosLines[0].descripcion, 'PLUMON PARA PIZARRA PUNTA GRUESA AZUL');
  assert.equal(parsedNoIgv.arandanosLines[0].cantidad, 10);
  assert.equal(parsedNoIgv.arandanosLines[0].precioUnitarioOriginal, 1.255);
  assert.equal(parsedNoIgv.arandanosLines[0].precioUnitarioPen, Number((1.255 * 3.75).toFixed(4)));

  // Scan via scanRootFolderBuffers: PDF in 03_ORDENES_DE_COMPRA is absorbed; PDF in 00_MAESTROS is ignored cleanly
  const scan = scanRootFolderBuffers({
    rootFolderName: 'UTILES_OFICINA_2026',
    entries: [
      {
        relativePath: '00_MAESTROS/Manual_No_Leer.pdf',
        fileName: 'Manual_No_Leer.pdf',
        fileSize: 500,
        lastModified: 1700000500,
        buffer: new ArrayBuffer(0),
      },
      {
        relativePath: '01_PEDIDO_1/03_ORDENES_DE_COMPRA/OCO_98765.pdf',
        fileName: 'OCO_98765.pdf',
        fileSize: 4096,
        lastModified: 1700000501,
        buffer: new ArrayBuffer(0),
        pdfPages: [syntheticPage],
      },
    ],
    existingCatalog: [],
    existingRequests: [],
    existingRootSignatures: new Set<string>(),
    existingOcSignatures: new Set<string>(),
    settings: { ...baseSettings, normalizarConIgv: true },
  });

  assert.equal(scan.ignoredFilesCount, 1);
  assert.equal(scan.ocLinesArandanos.length, 2);
  assert.equal(scan.ocFilesArandanos.length, 1);
  // With normalizarConIgv: true -> 100 USD * 3.75 * 1.18 = 442.50 PEN
  assert.equal(scan.ocLinesArandanos[1].precioUnitarioPen, 442.5);
});

test('parseNisiraOcPdfBuffer extracts real NISIRA PDF fixture end-to-end when present', async () => {
  const fs = await import('node:fs');
  const path = await import('node:path');
  const pdfPath = path.resolve(process.cwd(), 'public/assets/aistudio/OCO_27615_0de23887.pdf');
  if (!fs.existsSync(pdfPath)) return;

  const { parseNisiraOcPdfBuffer } = await import('../services/pdfOcParser');
  const { getDefaultSettingsForCrop } = await import('./seedData');

  const raw = fs.readFileSync(pdfPath);
  const ab = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength);

  const settingsNoIgv = { ...getDefaultSettingsForCrop('UVA'), normalizarConIgv: false, igvPct: 18 };
  const resNoIgv = await parseNisiraOcPdfBuffer({
    buffer: ab,
    fileName: 'OCO 27615.pdf',
    relativePath: '01_PEDIDO_1/03_ORDENES_DE_COMPRA/OCO 27615.pdf',
    fileId: 'real-pdf-1',
    pedidoCarpeta: '01_PEDIDO_1',
    tipoPedido: 'REGULAR',
    settings: settingsNoIgv,
  });

  assert.equal(resNoIgv.nroOc, '0001/0027615');
  assert.equal(resNoIgv.fechaOc, '2026-10-20');
  assert.equal(resNoIgv.moneda, 'PEN');
  assert.equal(resNoIgv.igvIncluido, false);
  assert.equal(resNoIgv.uvaLines.length, 1);
  assert.equal(resNoIgv.uvaLines[0].codigoProducto, '252404100083');
  assert.equal(resNoIgv.uvaLines[0].um, 'UND');
  assert.equal(resNoIgv.uvaLines[0].cantidad, 41);
  assert.equal(resNoIgv.uvaLines[0].precioUnitarioOriginal, 2.9);
  assert.equal(resNoIgv.uvaLines[0].precioUnitarioPen, 2.9);

  // Toggle IGV (+18%) -> 2.9000 * 1.18 = 3.422
  const settingsWithIgv = { ...settingsNoIgv, normalizarConIgv: true };
  const resWithIgv = await parseNisiraOcPdfBuffer({
    buffer: ab,
    fileName: 'OCO 27615.pdf',
    fileId: 'real-pdf-2',
    settings: settingsWithIgv,
  });
  assert.equal(resWithIgv.uvaLines[0].precioUnitarioPen, 3.422);
});








