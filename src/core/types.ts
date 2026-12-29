export type CropId = 'UVA' | 'ARANDANOS';

export const CROP_LABELS: Record<CropId, string> = {
  UVA: 'Uva',
  ARANDANOS: 'Arándanos',
};

export const OFFICIAL_SEDES_UVA = [
  'PACKING',
  'ADM',
  'CASUARINAS',
  'CHALLAPAMPA',
  'EL ARENAL',
  'LA ESPERANZA 1',
  'LA ESPERANZA 2',
  'LA ESPERANZA 3',
  'LOS LAURELES',
  'MILAGRITOS',
] as const;

export const OFFICIAL_SEDES_ARANDANOS = [
  'PISCU CAMPO',
  'PISCU PACKING',
] as const;

export const OFFICIAL_SEDES = [
  ...OFFICIAL_SEDES_UVA,
  ...OFFICIAL_SEDES_ARANDANOS,
] as const;

export const LA_ESPERANZA_SUBSEDES = [
  'LA ESPERANZA 1',
  'LA ESPERANZA 2',
  'LA ESPERANZA 3',
] as const;

export const PISCO_SUBSEDES = [
  'PISCU CAMPO',
  'PISCU PACKING',
] as const;

/** Unified workbook sheet tabs: 7 Uva operational fundos (ADM omitted by design — logistics reclassifies ADM lines manually) + 1 PISCU tab for Arándanos */
export const UNIFIED_TEMPLATE_SHEETS_UVA = [
  'PACKING',
  'CASUARINAS',
  'CHALLAPAMPA',
  'EL ARENAL',
  'LOS LAURELES',
  'MILAGRITOS',
  'LA ESPERANZA',
] as const;

export const UNIFIED_TEMPLATE_SHEETS_ARANDANOS = ['PISCU'] as const;

export const OFFICIAL_CONSUMERS_UVA: Record<string, string> = {
  CASUARINAS: 'ADMIN_CP_LC',
  CHALLAPAMPA: 'ADMIN_CP_CH',
  'EL ARENAL': 'ADMIN_CP_EA',
  'LA ESPERANZA 1': 'ADMIN_CP_LE',
  'LA ESPERANZA 2': 'ADMIN_CP_LE2',
  'LA ESPERANZA 3': 'ADMIN_CP_LE3',
  'LOS LAURELES': 'ADMIN_CP_LL',
  MILAGRITOS: 'ADMIN_CP_ML',
  PACKING: 'ADMIN_PL',
  ADM: 'ADMIN_ADM',
};

export const OFFICIAL_CONSUMERS_ARANDANOS: Record<string, string> = {
  'PISCU CAMPO': 'ADMIN_CP',
  'PISCU PACKING': 'ADMIN_PL',
};

export type OrderType = 'REGULAR' | 'EXCEPCION';

export type SedeName = (typeof OFFICIAL_SEDES)[number] | string;

export const OFFICIAL_GERENCIAS = [
  'EGS',
  'GTH',
  'GOMC',
  'GOI',
  'GAF',
  'GG',
  'GOA',
] as const;

export const USER_FORMAT_HEADERS = [
  'CODIGO',
  'PRODUCTO',
  'U.M.',
  'CANTIDAD',
  'RESPONSABLE',
  'GERENCIA / SUB GERENCIA',
  'ÁREA',
  'SEDE',
  'COLOR',
] as const;

export const SUGGESTED_COLORS = [
  'NO APLICA',
  'AZUL',
  'NEGRO',
  'ROJO',
  'VERDE',
  'AMARILLO',
  'ANARANJADO',
  'ROSADO',
  'CELESTE',
  'MORADO',
  'VARIOS',
] as const;

export type ProductFamily = 'UTILES_OFICINA' | 'LIMPIEZA_COMPUTO' | 'OTROS';

export const PRODUCT_FAMILY_LABELS: Record<ProductFamily, string> = {
  UTILES_OFICINA: 'Útiles de Oficina (2524041)',
  LIMPIEZA_COMPUTO: 'Limpieza, Aseo y Cómputo (2524043)',
  OTROS: 'Otros Insumos / Repuestos / Activos',
};

export type CurrencyCode = 'PEN' | 'USD';

export interface CatalogProduct {
  /** Strictly string 12-digit code (IDPRODUCTO) */
  idProducto: string;
  dscProducto: string;
  idMedida: string;
  /** Reference price from Excel PRECIOMEX */
  precioMex: number;
  precioMexCurrency: CurrencyCode;
  /** Budgeted unit price in PEN (S/) */
  precioPresupuestadoPen: number;
  /** Last reconciled real unit price from OC in PEN (S/), if any */
  precioRealOcPen?: number;
  lastOcNumber?: string;
  lastOcDate?: string;
  familia: ProductFamily;
  activo: boolean;
  /** True when code was discovered in an OC and does not yet exist in official CATALOGO_PRODUCTOS */
  pendienteRevisionCatalogo?: boolean;
  /** Tracks whether product came from official master catalog or auto-created from an OC */
  origenCatalogo?: 'MAESTRO' | 'OC_AUTO';
}

export interface AreaMaster {
  id: string;
  area: string;
  gerencia: string;
  /** Potential spelling anomaly or review flag detected during import */
  revisionFlag?: string;
  /** Conflicting gerencias detected during import (e.g. FRIO, SALUD OCUPACIONAL) */
  conflictoGerencias?: string[];
  sinGerencia?: boolean;
  resuelto?: boolean;
}

export interface NisiraEquivalence {
  id: string;
  sede: string;
  area: string;
  /** RQ Almacén fields */
  codConsumidorRq: string;
  actividadRq: string;
  /** Pedido Compra Masiva fields */
  codConsumidorCompra: string;
  partidaPresupuestal: string; // Strictly string (16 digits)
  codActividadCompra: string;
  codLabor: string;
  codProyecto: string;
  observacionesCompra: string;
}

export interface AreaBudget {
  id: string;
  /** Agricultural campaign code '27_28' (Abr 2027 - Mar 2028), monthly 'YYYY-MM', or 'YYYY' */
  periodo: string;
  tipoPeriodo: 'CAMPANA' | 'MENSUAL' | 'ANUAL';
  sede: string; // '*' for consolidated area across all sedes, or specific sede
  gerencia: string;
  area: string;
  /** Native USD amount when budgeted in dollars (e.g. Campaña 27_28) */
  presupuestoUsd?: number;
  /** Equivalent PEN (S/) amount calculated at current TC or entered directly */
  presupuestoPen: number;
}

export type RequestLineStatus =
  | 'SOLICITADO'
  | 'APROBADO_RQ'
  | 'PENDIENTE_COMPRA'
  | 'OC_EMITIDA'
  | 'RECIBIDO'
  | 'OBSERVADO'
  | 'EXCLUIDO';

export const REQUEST_STATUS_LABELS: Record<RequestLineStatus, string> = {
  SOLICITADO: 'Solicitado',
  APROBADO_RQ: 'Aprobado RQ',
  PENDIENTE_COMPRA: 'Pendiente Compra',
  OC_EMITIDA: 'OC Emitida',
  RECIBIDO: 'Recibido',
  OBSERVADO: 'Observado',
  EXCLUIDO: 'Excluido',
};

export type RoutingDestination = 'SIN_ASIGNAR' | 'RQ_ALMACEN' | 'COMPRA_MASIVA';

export interface RequestLine {
  id: string;
  lotePeriodo: string; // e.g. '2026-12'
  loteEtiqueta: string; // e.g. '2026-12 Pedido Mensual'
  fechaSolicitud: string; // YYYY-MM-DD
  archivoOrigen: string;
  /** Strictly string 12-digit IDPRODUCTO */
  codigo: string;
  producto: string;
  um: string;
  cantidad: number;
  responsable: string;
  gerencia: string;
  area: string;
  sede: string;
  color: string;
  familia: ProductFamily;
  estado: RequestLineStatus;
  destino: RoutingDestination;
  /** Budgeted unit price in PEN (S/) at request time or overridden */
  precioPresupuestadoPen: number;
  /** Applied real unit price in PEN (S/) once reconciled with an OC */
  precioRealOcPen?: number;
  ocVinculada?: string;
  fechaOcVinculada?: string;
  nisiraBatchId?: string;
  observacionInterna?: string;
  /** Folder name inside root directory (e.g. '01_PEDIDO_1', '05_EXCEPCIONES_EXTRAS') */
  pedidoCarpeta?: string;
  /** Regular campaign order vs Extra/Exception order */
  tipoPedido?: OrderType;
  createdAt: string;
}

export interface NisiraUploadBatch {
  id: string;
  tipo: 'RQ_ALMACEN' | 'COMPRA_MASIVA';
  fechaSubida: string; // ISO
  paraFecha: string;
  totalFilas: number;
  totalUnidades: number;
  montoEstimadoPen: number;
  requestLineIds: string[];
  notas?: string;
}

export interface OcColumnMapping {
  nroOc: string;
  fechaOc: string;
  proveedor: string;
  codigoProducto: string;
  descripcion: string;
  um: string;
  cantidad: string;
  precioUnitario: string;
  moneda: string;
  igvIncluido: string;
  codConsumidor: string;
  area: string;
}

export interface RealStockColumnMapping {
  codigoProducto: string;
  descripcion: string;
  cantidadReal: string;
  fecha: string;
  sede: string;
  codConsumidor?: string;
  nroRq?: string;
}

export interface ProcessedOcFile {
  id: string;
  fileName: string;
  fileSize: number;
  lastModified: number;
  signature: string;
  importedAt: string;
  lineCount: number;
  source: 'DIRECTORY' | 'UPLOAD' | 'SAMPLE';
}

export interface PurchaseOrderLine {
  id: string;
  fileId: string;
  archivoOrigen: string;
  nroOc: string;
  fechaOc: string; // YYYY-MM-DD
  proveedor: string;
  /** Strictly string 12-digit code */
  codigoProducto: string;
  descripcion: string;
  um: string;
  cantidad: number;
  precioUnitarioOriginal: number;
  moneda: CurrencyCode;
  igvIncluido: boolean;
  /** Normalized unit price in PEN (S/) based on TC and IGV setting */
  precioUnitarioPen: number;
  tipoCambioUsado: number;
  codConsumidor?: string;
  area?: string;
  periodo: string; // YYYY-MM
  pedidoCarpeta?: string;
  tipoPedido?: OrderType;
}

export type RootFolderCategory =
  | 'MAESTROS'
  | 'SOLICITUDES'
  | 'REQUERIMIENTOS_RQ'
  | 'ORDENES_DE_COMPRA'
  | 'IGNORED';

export interface ProcessedRootFile {
  id: string;
  relativePath: string;
  fileName: string;
  category: RootFolderCategory;
  pedidoCarpeta?: string;
  tipoPedido?: OrderType;
  fileSize: number;
  lastModified: number;
  signature: string;
  importedAt: string;
  summary: string;
}

export interface PriceHistoryEntry {
  id: string;
  codigoProducto: string;
  producto: string;
  precioReferenciaCatalogoPen: number;
  precioPresupuestadoAnteriorPen: number;
  precioRealOcPen: number;
  variacionPen: number;
  variacionPct: number;
  nroOc: string;
  proveedor: string;
  fechaOc: string;
  archivoOrigen: string;
  recordedAt: string;
}

export interface RealStockEntry {
  id: string;
  codigoProducto: string;
  descripcion: string;
  cantidadReal: number;
  fecha: string; // YYYY-MM-DD
  sede?: string;
  /** Normalized NISIRA consumer code (e.g. ADMIN_CP_CH) */
  codConsumidor?: string;
  /** Requerimiento number when absorbed from 02_REQUERIMIENTOS_RQ or RQ report */
  nroRq?: string;
  /** Distinguishes RQ withdrawal/consumption movements from general warehouse real stock */
  tipoMovimiento?: 'RQ_RETIRO' | 'REAL_ALMACEN';
  pedidoCarpeta?: string;
  archivoOrigen: string;
  importedAt: string;
}

export interface AuditEntry {
  id: string;
  timestamp: string;
  modulo: string;
  accion: string;
  detalle: string;
}

export type OcPriceRule = 'LAST_OC' | 'WEIGHTED_AVG' | 'CONSUMER_PERIOD';
export type NisiraDateFormat = 'YYYY-MM-DD' | 'DD/MM/YYYY' | 'MM-DD-YY';
export type RealStockInterpretation = 'RECEPCIONES' | 'CONSUMO_STOCK';

export interface AppSettings {
  id: 'default';
  tipoCambioUsdPen: number;
  igvPct: number; // default 18
  normalizarConIgv: boolean; // if true, prices normalized WITH IGV; if false, WITHOUT IGV (valor venta)
  precioMexDefaultCurrency: CurrencyCode;
  ocPriceRule: OcPriceRule;
  nisiraDateFormat: NisiraDateFormat;
  realStockInterpretation: RealStockInterpretation;
  ocFolderName?: string;
  rootFolderName?: string;
  backupFolderName?: string;
  ocMapping: OcColumnMapping;
  realStockMapping: RealStockColumnMapping;
  sedesCustom: string[];
  gerenciasCustom: string[];
}

export interface FullBackupPayload {
  version: number;
  exportedAt: string;
  app: 'ControlUtiles NISIRA';
  crop?: CropId;
  catalog: CatalogProduct[];
  areas: AreaMaster[];
  budgets: AreaBudget[];
  equivalences: NisiraEquivalence[];
  requests: RequestLine[];
  nisiraBatches: NisiraUploadBatch[];
  ocFiles: ProcessedOcFile[];
  ocLines: PurchaseOrderLine[];
  priceHistory: PriceHistoryEntry[];
  realStock: RealStockEntry[];
  auditLogs: AuditEntry[];
  settings: AppSettings;
}

export type ModuleId =
  | 'dashboard'
  | 'plantilla'
  | 'importar'
  | 'conglomerador'
  | 'nisira'
  | 'ordenes_compra'
  | 'conciliacion'
  | 'maestros';

export type WorkspaceMode = 'DEMO' | 'REAL';

export interface RealWorkspaceMeta {
  linked: boolean;
  rootFolderName: string | null;
  linkedAt: string | null;
  lastScanAt: string | null;
  mode: 'FOLDER' | 'MANUAL_ZERO';
}

export interface RealWorkspaceSummary {
  isLinked: boolean;
  rootFolderName: string | null;
  lastScanAt: string | null;
  hasSavedDirHandle: boolean;
  totalCatalog: number;
  totalBudgets: number;
  totalAreas: number;
  totalRequests: number;
  totalOcLines: number;
  totalEquivalences: number;
}
