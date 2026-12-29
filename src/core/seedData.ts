import {
  AppSettings,
  AreaBudget,
  AreaMaster,
  CatalogProduct,
  CropId,
  NisiraEquivalence,
  OFFICIAL_CONSUMERS_ARANDANOS,
  OFFICIAL_CONSUMERS_UVA,
  OFFICIAL_GERENCIAS,
  OFFICIAL_SEDES_ARANDANOS,
  OFFICIAL_SEDES_UVA,
  ProcessedOcFile,
  PurchaseOrderLine,
  RealStockEntry,
  RequestLine,
} from './types';

export const DEFAULT_TC = 3.75;
export const ACTIVE_DEFAULT_CAMPAIGN = '26_27';

export const DEFAULT_SETTINGS: AppSettings = {
  id: 'default',
  tipoCambioUsdPen: DEFAULT_TC,
  igvPct: 18,
  normalizarConIgv: false,
  precioMexDefaultCurrency: 'USD',
  ocPriceRule: 'LAST_OC',
  nisiraDateFormat: 'YYYY-MM-DD',
  realStockInterpretation: 'RECEPCIONES',
  ocMapping: {
    nroOc: 'NRO_OC',
    fechaOc: 'FECHA_OC',
    proveedor: 'PROVEEDOR',
    codigoProducto: 'CODIGO_PRODUCTO',
    descripcion: 'DESCRIPCION',
    um: 'UM',
    cantidad: 'CANTIDAD',
    precioUnitario: 'PRECIO_UNITARIO',
    moneda: 'MONEDA',
    igvIncluido: 'IGV_INCLUIDO',
    codConsumidor: 'COD_CONSUMIDOR',
    area: 'AREA',
  },
  realStockMapping: {
    codigoProducto: 'CODIGO_PRODUCTO',
    descripcion: 'DESCRIPCION',
    cantidadReal: 'CANTIDAD_REAL',
    fecha: 'FECHA',
    sede: 'SEDE',
  },
  sedesCustom: [...OFFICIAL_SEDES_UVA],
  gerenciasCustom: [...OFFICIAL_GERENCIAS],
};

export function getDefaultSettingsForCrop(crop: CropId): AppSettings {
  return {
    ...DEFAULT_SETTINGS,
    sedesCustom: crop === 'ARANDANOS' ? [...OFFICIAL_SEDES_ARANDANOS] : [...OFFICIAL_SEDES_UVA],
    gerenciasCustom: [...OFFICIAL_GERENCIAS],
  };
}

function makeDemoProduct(
  idProducto: string,
  dscProducto: string,
  idMedida: string,
  precioPenDemo: number,
  tc = DEFAULT_TC
): CatalogProduct {
  const familia = idProducto.startsWith('2524041')
    ? 'UTILES_OFICINA'
    : idProducto.startsWith('2524043')
      ? 'LIMPIEZA_COMPUTO'
      : 'OTROS';
  return {
    idProducto,
    dscProducto: dscProducto.trim(),
    idMedida: idMedida.trim(),
    precioMex: Number((precioPenDemo / tc).toFixed(2)),
    precioMexCurrency: 'USD',
    precioPresupuestadoPen: Number(precioPenDemo.toFixed(2)),
    familia,
    activo: true,
  };
}

/**
 * 100% FICTITIOUS / SYNTHETIC PORTFOLIO DEMO CATALOG.
 * Zero real company prices, zero confidential data.
 */
export const SEED_CATALOG: CatalogProduct[] = [
  makeDemoProduct('252404100001', 'BOLIGRAFO TINTA SECA PUNTA FINA AZUL (DEMO)', 'UND', 0.50),
  makeDemoProduct('252404100002', 'BOLIGRAFO TINTA SECA PUNTA FINA NEGRO (DEMO)', 'UND', 0.50),
  makeDemoProduct('252404100010', 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)', 'PQT', 12.00),
  makeDemoProduct('252404100015', 'PLUMON PARA PIZARRA ACRILICA PUNTA GRUESA (DEMO)', 'UND', 3.00),
  makeDemoProduct('252404100020', 'BLOCK NOTAS ADHESIVAS 3X3 PULGADAS (DEMO)', 'BLK', 5.00),
  makeDemoProduct('252404100025', 'CINTA DE EMBALAJE TRANSPARENTE 2" X 110 YDS (DEMO)', 'UND', 4.50),
  makeDemoProduct('252404100030', 'ARCHIVADOR DE PALANCA LOMO ANCHO OFICIO (DEMO)', 'UND', 8.00),
  makeDemoProduct('252404100035', 'CALCULADORA DE ESCRITORIO 12 DIGITOS (DEMO)', 'UND', 22.00),
  makeDemoProduct('252404100040', 'FOLDER MANILA A4 PAQUETE X 25 UND (DEMO)', 'PQT', 6.50),
  makeDemoProduct('252404100045', 'PIZARRA ACRILICA 1.20 X 0.80 M MARCO ALUMINIO (DEMO)', 'UND', 60.00),
  makeDemoProduct('252404300010', 'LIMPIADOR ESPUMA PARA PANTALLA + MICROFIBRA (DEMO)', 'UND', 14.00),
  makeDemoProduct('252404300020', 'PAPEL TOALLA INTERFOLIADO PAQUETE X 200 HOJAS (DEMO)', 'PQT', 5.50),
  makeDemoProduct('252404300030', 'JABON LIQUIDO ANTIBACTERIAL GALONERA 3.8 LT (DEMO)', 'GAL', 18.00),
  makeDemoProduct('252601200005', 'CANDADO DE SEGURIDAD BRONCE 50MM (OTROS DEMO)', 'UND', 25.00),
];

/**
 * 100% FICTITIOUS / SYNTHETIC PORTFOLIO DEMO AREAS.
 * Real areas are imported offline by the user from local 00_MAESTROS/ files.
 */
export const DEMO_AREAS_UVA_SPEC: ReadonlyArray<readonly [string, string, number]> = [
  ['Producción Campo', 'GOA', 4200],
  ['Empaque y Packing', 'GOMC', 3600],
  ['Administración de Personal', 'GTH', 3200],
  ['Seguridad en el Trabajo', 'EGS', 2800],
  ['Almacén e Inventarios', 'GAF', 2500],
  ['Servicios Compartidos', 'GAF', 2400],
  ['Calidad Operaciones', 'GOMC', 2100],
  ['Riego y Fertirriego', 'GOA', 1900],
  ['Mantenimiento e Infraestructura', 'GOI', 1600],
  ['Contabilidad y Finanzas', 'GAF', 1500],
];

export const DEMO_AREAS_ARANDANOS_SPEC: ReadonlyArray<readonly [string, string, number]> = [
  ['Cosecha Campo', 'GOA', 2800],
  ['Empaque Pisco', 'GOMC', 2400],
  ['Seguridad en el Trabajo', 'EGS', 1900],
  ['Administración de Personal', 'GTH', 1700],
  ['Almacén e Inventarios', 'GAF', 1500],
  ['Riego y Nutrición', 'GOA', 1400],
  ['Calidad Packing', 'GOMC', 1200],
  ['Servicios Compartidos', 'GAF', 1100],
];

export const OFFICIAL_AREAS_UVA: readonly string[] = DEMO_AREAS_UVA_SPEC.map(([a]) => a);
export const OFFICIAL_AREAS_ARANDANOS: readonly string[] = DEMO_AREAS_ARANDANOS_SPEC.map(([a]) => a);

function buildDemoAreas(
  crop: CropId,
  spec: ReadonlyArray<readonly [string, string, number]>
): AreaMaster[] {
  return spec.map(([area, gerencia], idx) => ({
    id: `demo-${crop.toLowerCase()}-area-${idx + 1}`,
    area,
    gerencia,
    resuelto: true,
  }));
}

export const SEED_AREAS_UVA: AreaMaster[] = buildDemoAreas('UVA', DEMO_AREAS_UVA_SPEC);
export const SEED_AREAS_ARANDANOS: AreaMaster[] = buildDemoAreas('ARANDANOS', DEMO_AREAS_ARANDANOS_SPEC);
export const SEED_AREAS: AreaMaster[] = SEED_AREAS_UVA;

function buildSedeEquivalences(
  crop: CropId,
  consumerMap: Record<string, string>
): NisiraEquivalence[] {
  const base = Object.entries(consumerMap).map(([sede, consumer], idx) => ({
    id: `eq-${crop.toLowerCase()}-sede-${idx + 1}`,
    sede,
    area: '*',
    codConsumidorRq: consumer,
    actividadRq: '502',
    codConsumidorCompra: consumer,
    partidaPresupuestal: '2026270000000097',
    codActividadCompra: '502',
    codLabor: '',
    codProyecto: '',
    observacionesCompra: 'NO',
  }));

  if (crop === 'UVA') {
    // Example area-specific override illustrating ADM reclassification (e.g. Servicios Compartidos -> ADMIN_ADM_UVA)
    base.push({
      id: 'eq-uva-override-adm-sc',
      sede: 'ADM',
      area: 'Servicios Compartidos',
      codConsumidorRq: 'ADMIN_ADM_UVA',
      actividadRq: '502',
      codConsumidorCompra: 'ADMIN_ADM_UVA',
      partidaPresupuestal: '2026270000000097',
      codActividadCompra: '502',
      codLabor: '',
      codProyecto: '',
      observacionesCompra: 'NO',
    });
  }
  return base;
}

/** Preloaded & editable NISIRA consumers for UVA (10 sedes + example ADM override) */
export const SEED_EQUIVALENCES_UVA: NisiraEquivalence[] = buildSedeEquivalences(
  'UVA',
  OFFICIAL_CONSUMERS_UVA
);

/** Preloaded & editable NISIRA consumers for ARÁNDANOS (PISCU CAMPO -> ADMIN_CP, PISCU PACKING -> ADMIN_PL) */
export const SEED_EQUIVALENCES_ARANDANOS: NisiraEquivalence[] = buildSedeEquivalences(
  'ARANDANOS',
  OFFICIAL_CONSUMERS_ARANDANOS
);

function buildDemoCampaignBudgets(
  crop: CropId,
  spec: ReadonlyArray<readonly [string, string, number]>,
  tc = DEFAULT_TC
): AreaBudget[] {
  return spec.map(([area, gerencia, usd], idx) => ({
    id: `demo-bud-${crop.toLowerCase()}-${ACTIVE_DEFAULT_CAMPAIGN}-${idx + 1}`,
    periodo: ACTIVE_DEFAULT_CAMPAIGN,
    tipoPeriodo: 'CAMPANA',
    sede: '*',
    gerencia,
    area,
    presupuestoUsd: usd,
    presupuestoPen: Number((usd * tc).toFixed(2)),
  }));
}

export const SEED_BUDGETS_UVA: AreaBudget[] = buildDemoCampaignBudgets('UVA', DEMO_AREAS_UVA_SPEC);
export const SEED_BUDGETS_ARANDANOS: AreaBudget[] = buildDemoCampaignBudgets(
  'ARANDANOS',
  DEMO_AREAS_ARANDANOS_SPEC
);

/** Synthetic Demo Requests for UVA covering 01_PEDIDO_1, 02_PEDIDO_2, and 05_EXCEPCIONES_EXTRAS */
export const SEED_REQUESTS_UVA: RequestLine[] = [
  {
    id: 'demo-req-uva-1',
    lotePeriodo: '2026-04',
    loteEtiqueta: '01_PEDIDO_1 (Demo)',
    fechaSolicitud: '2026-04-04',
    archivoOrigen: '01_PEDIDO_1/01_SOLICITUDES/Solicitud_Unificada_Demo.xlsx',
    codigo: '252404100010',
    producto: 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)',
    um: 'PQT',
    cantidad: 80,
    responsable: 'SOLICITANTE DEMO 1',
    gerencia: 'GOMC',
    area: 'Empaque y Packing',
    sede: 'PACKING',
    color: 'NO APLICA',
    familia: 'UTILES_OFICINA',
    estado: 'OC_EMITIDA',
    destino: 'COMPRA_MASIVA',
    precioPresupuestadoPen: 12.00,
    precioRealOcPen: 13.50,
    ocVinculada: 'OC-DEMO-2026-001',
    fechaOcVinculada: '2026-04-12',
    pedidoCarpeta: '01_PEDIDO_1',
    tipoPedido: 'REGULAR',
    createdAt: '2026-04-04T09:00:00.000Z',
  },
  {
    id: 'demo-req-uva-2',
    lotePeriodo: '2026-04',
    loteEtiqueta: '01_PEDIDO_1 (Demo)',
    fechaSolicitud: '2026-04-04',
    archivoOrigen: '01_PEDIDO_1/01_SOLICITUDES/Solicitud_Unificada_Demo.xlsx',
    codigo: '252404100001',
    producto: 'BOLIGRAFO TINTA SECA PUNTA FINA AZUL (DEMO)',
    um: 'UND',
    cantidad: 200,
    responsable: 'SOLICITANTE DEMO 2',
    gerencia: 'GOA',
    area: 'Producción Campo',
    sede: 'CASUARINAS',
    color: 'AZUL',
    familia: 'UTILES_OFICINA',
    estado: 'OC_EMITIDA',
    destino: 'COMPRA_MASIVA',
    precioPresupuestadoPen: 0.50,
    precioRealOcPen: 0.60,
    ocVinculada: 'OC-DEMO-2026-001',
    fechaOcVinculada: '2026-04-12',
    pedidoCarpeta: '01_PEDIDO_1',
    tipoPedido: 'REGULAR',
    createdAt: '2026-04-04T09:05:00.000Z',
  },
  {
    id: 'demo-req-uva-3',
    lotePeriodo: '2026-04',
    loteEtiqueta: '01_PEDIDO_1 (Demo)',
    fechaSolicitud: '2026-04-05',
    archivoOrigen: '01_PEDIDO_1/01_SOLICITUDES/Solicitud_Unificada_Demo.xlsx',
    codigo: '252404100025',
    producto: 'CINTA DE EMBALAJE TRANSPARENTE 2" X 110 YDS (DEMO)',
    um: 'UND',
    cantidad: 60,
    responsable: 'SOLICITANTE DEMO 3',
    gerencia: 'EGS',
    area: 'Seguridad en el Trabajo',
    sede: 'LA ESPERANZA 1',
    color: 'NO APLICA',
    familia: 'UTILES_OFICINA',
    estado: 'APROBADO_RQ',
    destino: 'RQ_ALMACEN',
    precioPresupuestadoPen: 4.50,
    pedidoCarpeta: '01_PEDIDO_1',
    tipoPedido: 'REGULAR',
    createdAt: '2026-04-05T10:15:00.000Z',
  },
  {
    id: 'demo-req-uva-4',
    lotePeriodo: '2026-05',
    loteEtiqueta: '02_PEDIDO_2 (Demo)',
    fechaSolicitud: '2026-05-06',
    archivoOrigen: '02_PEDIDO_2/01_SOLICITUDES/Solicitud_Unificada_May_Demo.xlsx',
    codigo: '252404100015',
    producto: 'PLUMON PARA PIZARRA ACRILICA PUNTA GRUESA (DEMO)',
    um: 'UND',
    cantidad: 90,
    responsable: 'SOLICITANTE DEMO 4',
    gerencia: 'GAF',
    area: 'Servicios Compartidos',
    sede: 'ADM',
    color: 'NEGRO',
    familia: 'UTILES_OFICINA',
    estado: 'PENDIENTE_COMPRA',
    destino: 'COMPRA_MASIVA',
    precioPresupuestadoPen: 3.00,
    pedidoCarpeta: '02_PEDIDO_2',
    tipoPedido: 'REGULAR',
    createdAt: '2026-05-06T08:30:00.000Z',
  },
  {
    id: 'demo-req-uva-5',
    lotePeriodo: '2026-05',
    loteEtiqueta: '02_PEDIDO_2 (Demo)',
    fechaSolicitud: '2026-05-07',
    archivoOrigen: '02_PEDIDO_2/01_SOLICITUDES/Solicitud_Unificada_May_Demo.xlsx',
    codigo: '252404100020',
    producto: 'BLOCK NOTAS ADHESIVAS 3X3 PULGADAS (DEMO)',
    um: 'BLK',
    cantidad: 40,
    responsable: 'SOLICITANTE DEMO 5',
    gerencia: 'GTH',
    area: 'Administración de Personal',
    sede: 'CHALLAPAMPA',
    color: 'AMARILLO',
    familia: 'UTILES_OFICINA',
    estado: 'APROBADO_RQ',
    destino: 'RQ_ALMACEN',
    precioPresupuestadoPen: 5.00,
    pedidoCarpeta: '02_PEDIDO_2',
    tipoPedido: 'REGULAR',
    createdAt: '2026-05-07T09:15:00.000Z',
  },
  {
    id: 'demo-req-uva-6',
    lotePeriodo: '2026-05',
    loteEtiqueta: '05_EXCEPCIONES_EXTRAS (Demo)',
    fechaSolicitud: '2026-05-14',
    archivoOrigen: '05_EXCEPCIONES_EXTRAS/01_SOLICITUDES/Excepcion_Urgente_Demo.xlsx',
    codigo: '252404100045',
    producto: 'PIZARRA ACRILICA 1.20 X 0.80 M MARCO ALUMINIO (DEMO)',
    um: 'UND',
    cantidad: 8,
    responsable: 'SOLICITANTE DEMO 6',
    gerencia: 'GOMC',
    area: 'Calidad Operaciones',
    sede: 'PACKING',
    color: 'NO APLICA',
    familia: 'UTILES_OFICINA',
    estado: 'OC_EMITIDA',
    destino: 'COMPRA_MASIVA',
    precioPresupuestadoPen: 60.00,
    precioRealOcPen: 65.00,
    ocVinculada: 'OC-DEMO-2026-EXC01',
    fechaOcVinculada: '2026-05-16',
    pedidoCarpeta: '05_EXCEPCIONES_EXTRAS',
    tipoPedido: 'EXCEPCION',
    createdAt: '2026-05-14T11:20:00.000Z',
  },
  {
    id: 'demo-req-uva-7',
    lotePeriodo: '2026-06',
    loteEtiqueta: '05_EXCEPCIONES_EXTRAS (Demo)',
    fechaSolicitud: '2026-06-03',
    archivoOrigen: '05_EXCEPCIONES_EXTRAS/01_SOLICITUDES/Excepcion_Aseo_Demo.xlsx',
    codigo: '252404300010',
    producto: 'LIMPIADOR ESPUMA PARA PANTALLA + MICROFIBRA (DEMO)',
    um: 'UND',
    cantidad: 25,
    responsable: 'SOLICITANTE DEMO 7',
    gerencia: 'GAF',
    area: 'Almacén e Inventarios',
    sede: 'LOS LAURELES',
    color: 'NO APLICA',
    familia: 'LIMPIEZA_COMPUTO',
    estado: 'SOLICITADO',
    destino: 'SIN_ASIGNAR',
    precioPresupuestadoPen: 14.00,
    pedidoCarpeta: '05_EXCEPCIONES_EXTRAS',
    tipoPedido: 'EXCEPCION',
    createdAt: '2026-06-03T14:00:00.000Z',
  },
];

/** Synthetic Demo Requests for ARÁNDANOS (PISCU CAMPO & PISCU PACKING) */
export const SEED_REQUESTS_ARANDANOS: RequestLine[] = [
  {
    id: 'demo-req-ara-1',
    lotePeriodo: '2026-04',
    loteEtiqueta: '01_PEDIDO_1 (Demo Pisco)',
    fechaSolicitud: '2026-04-04',
    archivoOrigen: '01_PEDIDO_1/01_SOLICITUDES/Solicitud_Unificada_Demo.xlsx',
    codigo: '252404100010',
    producto: 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)',
    um: 'PQT',
    cantidad: 45,
    responsable: 'SOLICITANTE PISCU 1',
    gerencia: 'GOMC',
    area: 'Empaque Pisco',
    sede: 'PISCU PACKING',
    color: 'NO APLICA',
    familia: 'UTILES_OFICINA',
    estado: 'OC_EMITIDA',
    destino: 'COMPRA_MASIVA',
    precioPresupuestadoPen: 12.00,
    precioRealOcPen: 13.50,
    ocVinculada: 'OC-DEMO-ARA-001',
    fechaOcVinculada: '2026-04-12',
    pedidoCarpeta: '01_PEDIDO_1',
    tipoPedido: 'REGULAR',
    createdAt: '2026-04-04T09:10:00.000Z',
  },
  {
    id: 'demo-req-ara-2',
    lotePeriodo: '2026-04',
    loteEtiqueta: '01_PEDIDO_1 (Demo Pisco)',
    fechaSolicitud: '2026-04-05',
    archivoOrigen: '01_PEDIDO_1/01_SOLICITUDES/Solicitud_Unificada_Demo.xlsx',
    codigo: '252404100001',
    producto: 'BOLIGRAFO TINTA SECA PUNTA FINA AZUL (DEMO)',
    um: 'UND',
    cantidad: 150,
    responsable: 'SOLICITANTE PISCU 2',
    gerencia: 'GOA',
    area: 'Cosecha Campo',
    sede: 'PISCU CAMPO',
    color: 'AZUL',
    familia: 'UTILES_OFICINA',
    estado: 'APROBADO_RQ',
    destino: 'RQ_ALMACEN',
    precioPresupuestadoPen: 0.50,
    pedidoCarpeta: '01_PEDIDO_1',
    tipoPedido: 'REGULAR',
    createdAt: '2026-04-05T10:00:00.000Z',
  },
  {
    id: 'demo-req-ara-3',
    lotePeriodo: '2026-05',
    loteEtiqueta: '02_PEDIDO_2 (Demo Pisco)',
    fechaSolicitud: '2026-05-06',
    archivoOrigen: '02_PEDIDO_2/01_SOLICITUDES/Solicitud_Unificada_May_Demo.xlsx',
    codigo: '252404100015',
    producto: 'PLUMON PARA PIZARRA ACRILICA PUNTA GRUESA (DEMO)',
    um: 'UND',
    cantidad: 40,
    responsable: 'SOLICITANTE PISCU 3',
    gerencia: 'GOMC',
    area: 'Calidad Packing',
    sede: 'PISCU PACKING',
    color: 'AZUL',
    familia: 'UTILES_OFICINA',
    estado: 'APROBADO_RQ',
    destino: 'RQ_ALMACEN',
    precioPresupuestadoPen: 3.00,
    pedidoCarpeta: '02_PEDIDO_2',
    tipoPedido: 'REGULAR',
    createdAt: '2026-05-06T09:30:00.000Z',
  },
  {
    id: 'demo-req-ara-4',
    lotePeriodo: '2026-05',
    loteEtiqueta: '05_EXCEPCIONES_EXTRAS (Demo Pisco)',
    fechaSolicitud: '2026-05-15',
    archivoOrigen: '05_EXCEPCIONES_EXTRAS/01_SOLICITUDES/Excepcion_Piscu_Demo.xlsx',
    codigo: '252404100035',
    producto: 'CALCULADORA DE ESCRITORIO 12 DIGITOS (DEMO)',
    um: 'UND',
    cantidad: 10,
    responsable: 'SOLICITANTE PISCU 4',
    gerencia: 'EGS',
    area: 'Seguridad en el Trabajo',
    sede: 'PISCU CAMPO',
    color: 'NEGRO',
    familia: 'UTILES_OFICINA',
    estado: 'OC_EMITIDA',
    destino: 'COMPRA_MASIVA',
    precioPresupuestadoPen: 22.00,
    precioRealOcPen: 24.00,
    ocVinculada: 'OC-DEMO-ARA-EXC01',
    fechaOcVinculada: '2026-05-17',
    pedidoCarpeta: '05_EXCEPCIONES_EXTRAS',
    tipoPedido: 'EXCEPCION',
    createdAt: '2026-05-15T11:45:00.000Z',
  },
];

export const SEED_EQUIVALENCES = SEED_EQUIVALENCES_UVA;
export const SEED_BUDGETS = SEED_BUDGETS_UVA;
export const SEED_REQUESTS = SEED_REQUESTS_UVA;

/** Synthetic Demo OC lines (Regular + 05_EXCEPCIONES_EXTRAS) */
export function buildSampleOcLines(tc: number, crop: CropId = 'UVA'): PurchaseOrderLine[] {
  if (crop === 'ARANDANOS') {
    return [
      {
        id: 'demo-oc-ara-1',
        fileId: 'demo-oc-file-ara-1',
        archivoOrigen: '01_PEDIDO_1/03_ORDENES_DE_COMPRA/OC_DEMO_ARA_001.xlsx',
        nroOc: 'OC-DEMO-ARA-001',
        fechaOc: '2026-04-12',
        proveedor: 'PROVEEDOR DEMO OFICINA S.A.C.',
        codigoProducto: '252404100010',
        descripcion: 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)',
        um: 'PQT',
        cantidad: 45,
        precioUnitarioOriginal: 13.50,
        moneda: 'PEN',
        igvIncluido: false,
        precioUnitarioPen: 13.50,
        tipoCambioUsado: tc,
        codConsumidor: 'ADMIN_PL',
        area: 'Empaque Pisco',
        periodo: '2026-04',
        pedidoCarpeta: '01_PEDIDO_1',
        tipoPedido: 'REGULAR',
      },
      {
        id: 'demo-oc-ara-2',
        fileId: 'demo-oc-file-ara-exc',
        archivoOrigen: '05_EXCEPCIONES_EXTRAS/03_ORDENES_DE_COMPRA/OC_DEMO_ARA_EXC01.xlsx',
        nroOc: 'OC-DEMO-ARA-EXC01',
        fechaOc: '2026-05-17',
        proveedor: 'DISTRIBUIDORA DEMO NORTE S.A.',
        codigoProducto: '252404100035',
        descripcion: 'CALCULADORA DE ESCRITORIO 12 DIGITOS (DEMO)',
        um: 'UND',
        cantidad: 10,
        precioUnitarioOriginal: 24.00,
        moneda: 'PEN',
        igvIncluido: false,
        precioUnitarioPen: 24.00,
        tipoCambioUsado: tc,
        codConsumidor: 'ADMIN_CP',
        area: 'Seguridad en el Trabajo',
        periodo: '2026-05',
        pedidoCarpeta: '05_EXCEPCIONES_EXTRAS',
        tipoPedido: 'EXCEPCION',
      },
    ];
  }

  return [
    {
      id: 'demo-oc-uva-1',
      fileId: 'demo-oc-file-uva-1',
      archivoOrigen: '01_PEDIDO_1/03_ORDENES_DE_COMPRA/OC_DEMO_UVA_001.xlsx',
      nroOc: 'OC-DEMO-2026-001',
      fechaOc: '2026-04-12',
      proveedor: 'PROVEEDOR DEMO OFICINA S.A.C.',
      codigoProducto: '252404100010',
      descripcion: 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)',
      um: 'PQT',
      cantidad: 80,
      precioUnitarioOriginal: 13.50,
      moneda: 'PEN',
      igvIncluido: false,
      precioUnitarioPen: 13.50,
      tipoCambioUsado: tc,
      codConsumidor: 'ADMIN_PL',
      area: 'Empaque y Packing',
      periodo: '2026-04',
      pedidoCarpeta: '01_PEDIDO_1',
      tipoPedido: 'REGULAR',
    },
    {
      id: 'demo-oc-uva-2',
      fileId: 'demo-oc-file-uva-1',
      archivoOrigen: '01_PEDIDO_1/03_ORDENES_DE_COMPRA/OC_DEMO_UVA_001.xlsx',
      nroOc: 'OC-DEMO-2026-001',
      fechaOc: '2026-04-12',
      proveedor: 'PROVEEDOR DEMO OFICINA S.A.C.',
      codigoProducto: '252404100001',
      descripcion: 'BOLIGRAFO TINTA SECA PUNTA FINA AZUL (DEMO)',
      um: 'UND',
      cantidad: 200,
      precioUnitarioOriginal: 0.60,
      moneda: 'PEN',
      igvIncluido: false,
      precioUnitarioPen: 0.60,
      tipoCambioUsado: tc,
      codConsumidor: 'ADMIN_CP_LC',
      area: 'Producción Campo',
      periodo: '2026-04',
      pedidoCarpeta: '01_PEDIDO_1',
      tipoPedido: 'REGULAR',
    },
    {
      id: 'demo-oc-uva-3',
      fileId: 'demo-oc-file-uva-exc',
      archivoOrigen: '05_EXCEPCIONES_EXTRAS/03_ORDENES_DE_COMPRA/OC_DEMO_UVA_EXC01.xlsx',
      nroOc: 'OC-DEMO-2026-EXC01',
      fechaOc: '2026-05-16',
      proveedor: 'SUMINISTROS DEMO SUR E.I.R.L.',
      codigoProducto: '252404100045',
      descripcion: 'PIZARRA ACRILICA 1.20 X 0.80 M MARCO ALUMINIO (DEMO)',
      um: 'UND',
      cantidad: 8,
      precioUnitarioOriginal: 65.00,
      moneda: 'PEN',
      igvIncluido: false,
      precioUnitarioPen: 65.00,
      tipoCambioUsado: tc,
      codConsumidor: 'ADMIN_PL',
      area: 'Calidad Operaciones',
      periodo: '2026-05',
      pedidoCarpeta: '05_EXCEPCIONES_EXTRAS',
      tipoPedido: 'EXCEPCION',
    },
  ];
}

export function buildSampleOcFiles(crop: CropId = 'UVA'): ProcessedOcFile[] {
  const now = new Date().toISOString();
  if (crop === 'ARANDANOS') {
    return [
      {
        id: 'demo-oc-file-ara-1',
        fileName: 'OC_DEMO_ARA_001.xlsx',
        fileSize: 0,
        lastModified: 0,
        signature: 'demo-oc-file-ara-1',
        importedAt: now,
        lineCount: 1,
        source: 'SAMPLE',
      },
      {
        id: 'demo-oc-file-ara-exc',
        fileName: 'OC_DEMO_ARA_EXC01.xlsx',
        fileSize: 0,
        lastModified: 0,
        signature: 'demo-oc-file-ara-exc',
        importedAt: now,
        lineCount: 1,
        source: 'SAMPLE',
      },
    ];
  }
  return [
    {
      id: 'demo-oc-file-uva-1',
      fileName: 'OC_DEMO_UVA_001.xlsx',
      fileSize: 0,
      lastModified: 0,
      signature: 'demo-oc-file-uva-1',
      importedAt: now,
      lineCount: 2,
      source: 'SAMPLE',
    },
    {
      id: 'demo-oc-file-uva-exc',
      fileName: 'OC_DEMO_UVA_EXC01.xlsx',
      fileSize: 0,
      lastModified: 0,
      signature: 'demo-oc-file-uva-exc',
      importedAt: now,
      lineCount: 1,
      source: 'SAMPLE',
    },
  ];
}

/** Synthetic Demo Real Almacén entries for Stock Pendiente (Σ OC - Real) */
export function buildSampleRealStock(crop: CropId = 'UVA'): RealStockEntry[] {
  const now = new Date().toISOString();
  if (crop === 'ARANDANOS') {
    return [
      {
        id: 'demo-real-ara-1',
        codigoProducto: '252404100010',
        descripcion: 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)',
        cantidadReal: 30,
        fecha: '2026-04-20',
        sede: 'PISCU PACKING',
        archivoOrigen: 'Demo_Ingresos_Almacen_Piscu.csv',
        importedAt: now,
      },
      {
        id: 'demo-real-ara-2',
        codigoProducto: '252404100035',
        descripcion: 'CALCULADORA DE ESCRITORIO 12 DIGITOS (DEMO)',
        cantidadReal: 10,
        fecha: '2026-05-21',
        sede: 'PISCU CAMPO',
        archivoOrigen: 'Demo_Ingresos_Almacen_Piscu.csv',
        importedAt: now,
      },
    ];
  }
  return [
    {
      id: 'demo-real-uva-1',
      codigoProducto: '252404100010',
      descripcion: 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (DEMO)',
      cantidadReal: 55,
      fecha: '2026-04-20',
      sede: 'PACKING',
      archivoOrigen: 'Demo_Ingresos_Almacen_Uva.csv',
      importedAt: now,
    },
    {
      id: 'demo-real-uva-2',
      codigoProducto: '252404100001',
      descripcion: 'BOLIGRAFO TINTA SECA PUNTA FINA AZUL (DEMO)',
      cantidadReal: 200,
      fecha: '2026-04-20',
      sede: 'CASUARINAS',
      archivoOrigen: 'Demo_Ingresos_Almacen_Uva.csv',
      importedAt: now,
    },
    {
      id: 'demo-real-uva-3',
      codigoProducto: '252404100045',
      descripcion: 'PIZARRA ACRILICA 1.20 X 0.80 M MARCO ALUMINIO (DEMO)',
      cantidadReal: 5,
      fecha: '2026-05-20',
      sede: 'PACKING',
      archivoOrigen: 'Demo_Ingresos_Almacen_Uva.csv',
      importedAt: now,
    },
  ];
}

export function getSeedDataForCrop(crop: CropId) {
  const ocLines = buildSampleOcLines(DEFAULT_TC, crop);
  const ocFiles = buildSampleOcFiles(crop);
  const realStock = buildSampleRealStock(crop);
  if (crop === 'ARANDANOS') {
    return {
      catalog: SEED_CATALOG,
      areas: SEED_AREAS_ARANDANOS,
      equivalences: SEED_EQUIVALENCES_ARANDANOS,
      budgets: SEED_BUDGETS_ARANDANOS,
      requests: SEED_REQUESTS_ARANDANOS,
      ocFiles,
      ocLines,
      realStock,
    };
  }
  return {
    catalog: SEED_CATALOG,
    areas: SEED_AREAS_UVA,
    equivalences: SEED_EQUIVALENCES_UVA,
    budgets: SEED_BUDGETS_UVA,
    requests: SEED_REQUESTS_UVA,
    ocFiles,
    ocLines,
    realStock,
  };
}

/**
 * Clean empty workspace for real company usage ("Limpiar demo / Iniciar vacío").
 * Preserves only the preloaded editable NISIRA sede consumers so the user can immediately
 * connect their private local folder (UTILES_OFICINA_2026) without re-typing fundo consumers.
 */
export function getEmptyWorkspaceForCrop(crop: CropId) {
  return {
    catalog: [] as CatalogProduct[],
    areas: [] as AreaMaster[],
    equivalences:
      crop === 'ARANDANOS' ? SEED_EQUIVALENCES_ARANDANOS : SEED_EQUIVALENCES_UVA,
    budgets: [] as AreaBudget[],
    requests: [] as RequestLine[],
    ocFiles: [] as ProcessedOcFile[],
    ocLines: [] as PurchaseOrderLine[],
    realStock: [] as RealStockEntry[],
  };
}
