import * as XLSX from 'xlsx';
import {
  AppSettings,
  AreaBudget,
  AreaMaster,
  CatalogProduct,
  CropId,
  CurrencyCode,
  NisiraEquivalence,
  OrderType,
  ProcessedOcFile,
  ProcessedRootFile,
  PurchaseOrderLine,
  RealStockEntry,
  RequestLine,
  RootFolderCategory,
} from '../core/types';
import {
  classifyOrderTypeFromFolder,
  classifyProductFamily,
  cleanAreasImport,
  detectCropFromSedeOrSheet,
  detectPeriodoTipo,
  normalizeCampaignCode,
  normalizeCodeString,
  normalizeConsumerCode,
  normalizeToIsoDate,
  normalizeUnitPricePen,
  parseNumericValue,
} from '../core/calculations';
import { ACTIVE_DEFAULT_CAMPAIGN } from '../core/seedData';
import { parseUserRequestBuffers, readWorkbookFromBuffer } from './fileParsers';
import { ScannedLocalFile } from './fileSystemAccess';
import { extractPdfTextPages, parseNisiraOcPdfPages, PdfTextItem } from './pdfOcParser';

export interface RootFilePathClassification {
  category: RootFolderCategory;
  pedidoCarpeta?: string;
  tipoPedido?: OrderType;
}

function normAscii(val: string): string {
  return val
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

function normHeader(h: unknown): string {
  return normAscii(String(h ?? '')).replace(/[^A-Z0-9]+/g, ' ').trim();
}

/**
 * Classifies a file's relative path inside the local root directory (e.g. UTILES_OFICINA_2026):
 * - 00_MAESTROS/... -> MAESTROS
 * - XX_.../01_SOLICITUDES/... -> SOLICITUDES (with pedidoCarpeta & REGULAR/EXCEPCION)
 * - XX_.../02_REQUERIMIENTOS_RQ/... -> REQUERIMIENTOS_RQ
 * - XX_.../03_ORDENES_DE_COMPRA/... -> ORDENES_DE_COMPRA
 */
export function classifyRootFilePath(relativePath: string): RootFilePathClassification {
  const parts = relativePath
    .replace(/\\/g, '/')
    .split('/')
    .map((p) => p.trim())
    .filter(Boolean);

  if (parts.length === 0) return { category: 'IGNORED' };
  const fileName = parts[parts.length - 1];
  if (fileName.startsWith('~$') || fileName.startsWith('.')) {
    return { category: 'IGNORED' };
  }

  // Strip optional leading root folder name (e.g. from webkitdirectory: "UTILES_OFICINA_2026/00_MAESTROS/...")
  const normParts = parts.map(normAscii);
  const mastersIdx = normParts.findIndex((p) => p.startsWith('00_MAESTRO') || p === 'MAESTROS');
  if (mastersIdx >= 0 && mastersIdx < parts.length - 1) {
    return { category: 'MAESTROS' };
  }

  // Detect any numbered order folder XX_* (01_PEDIDO_1, 02_PEDIDO_2, 05_EXCEPCIONES_EXTRAS, 06_*, etc.)
  const orderIdx = normParts.findIndex((p) => /^\d{2}_/.test(p) && !p.startsWith('00_'));
  if (orderIdx >= 0 && orderIdx < parts.length - 1) {
    const pedidoCarpeta = parts[orderIdx];
    const tipoPedido = classifyOrderTypeFromFolder(pedidoCarpeta);
    const subParts = normParts.slice(orderIdx + 1, -1);

    if (subParts.some((s) => s.includes('SOLICITUD'))) {
      return { category: 'SOLICITUDES', pedidoCarpeta, tipoPedido };
    }
    if (subParts.some((s) => s.includes('REQUERIMIENTO') || s.includes('_RQ') || s === 'RQ')) {
      return { category: 'REQUERIMIENTOS_RQ', pedidoCarpeta, tipoPedido };
    }
    if (subParts.some((s) => s.includes('ORDEN') || s.includes('_OC') || s === 'OC')) {
      return { category: 'ORDENES_DE_COMPRA', pedidoCarpeta, tipoPedido };
    }
  }

  // Fallback: if user directly picked 00_MAESTROS/ (depth 1), recognize master spreadsheets by filename
  if (parts.length === 1) {
    const fNorm = normAscii(fileName);
    if (
      fNorm.includes('PRESUPUESTO') ||
      fNorm.includes('PPTO') ||
      fNorm.includes('CATALOGO') ||
      fNorm.includes('MAESTRO') ||
      fNorm.includes('BD FORMATO') ||
      fNorm.includes('BD_FORMATO') ||
      fNorm.includes('EQUIVALENCIA') ||
      fNorm.includes('CONSUMIDOR') ||
      fNorm.includes('AREA')
    ) {
      return { category: 'MAESTROS' };
    }
  }

  return { category: 'IGNORED' };
}

export function buildRootFileSignature(
  relativePath: string,
  fileSize: number,
  lastModified: number
): string {
  const normalized = relativePath.replace(/\\/g, '/').replace(/^\/+/, '').toLowerCase();
  return `${normalized}::${fileSize}::${lastModified}`;
}

function inferCropFromContext(rawCultivo: unknown, fileName: string, sheetName: string, sedeOrConsumer = ''): CropId {
  const c = normAscii(String(rawCultivo ?? ''));
  if (c.includes('ARAND') || c.includes('BLUE') || c.includes('PISC')) return 'ARANDANOS';
  if (c.includes('UVA') || c.includes('GRAPE')) return 'UVA';

  const sc = normAscii(sedeOrConsumer);
  if (sc === 'ADMIN_CP' || sc.includes('PISC')) return 'ARANDANOS';

  const combined = normAscii(`${fileName} ${sheetName}`);
  if (combined.includes('ARAND') || combined.includes('PISC')) return 'ARANDANOS';
  return detectCropFromSedeOrSheet(sedeOrConsumer, sheetName);
}

function extractCampaignHint(...texts: string[]): string | null {
  for (const t of texts) {
    if (!t) continue;
    const match4 = t.match(/(?:^|[^0-9])20(2\d)[_\-/]20(2\d)(?:[^0-9]|$)/);
    if (match4) return `${match4[1]}_${match4[2]}`;
    const match2 = t.match(/(?:^|[^0-9])(2\d)[_\-/](2\d)(?:[^0-9]|$)/);
    if (match2) return `${match2[1]}_${match2[2]}`;
  }
  return null;
}

function extractSheetRowsWithSmartHeader(ws: XLSX.WorkSheet): {
  headerKeys: string[];
  rows: Array<Record<string, unknown>>;
} {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '', raw: true });
  if (matrix.length === 0) return { headerKeys: [], rows: [] };

  const knownTokens = [
    'IDPRODUCTO',
    'COD PRODUCTO',
    'CODIGO PRODUCTO',
    'CODIGO',
    'DSC PRODUCTO',
    'DESCRIPCION',
    'PRODUCTO',
    'AREA',
    'ETIQUETAS DE FILA',
    'PRESUPUESTO',
    'PPTO',
    'SUMA DE US',
    'SEDE',
    'FUNDO',
    'CONSUMIDOR',
    'COD CONSUMIDOR',
    'GERENCIA',
    'CANTIDAD',
    'P UNITARIO',
    'PRECIO UNITARIO',
    'PRECIO',
    'NRO OC',
    'ORDEN DE COMPRA',
    'PROVEEDOR',
    'MONEDA',
    'NRO RQ',
    'REQUERIMIENTO',
  ];

  let bestRowIdx = 0;
  let bestScore = -1;
  const maxScan = Math.min(matrix.length, 15);
  for (let i = 0; i < maxScan; i++) {
    const row = matrix[i];
    if (!Array.isArray(row)) continue;
    const normCells = row.map(normHeader).filter(Boolean);
    if (normCells.length < 2) continue;
    let score = 0;
    for (const cell of normCells) {
      if (knownTokens.some((tok) => cell === tok || cell.includes(tok))) {
        score += 2;
      }
    }
    if (score > bestScore) {
      bestScore = score;
      bestRowIdx = i;
    }
  }

  const headerRow = (matrix[bestRowIdx] ?? []).map((cell, idx) => {
    const h = normHeader(cell);
    return h || `COL_${idx}`;
  });
  const headerKeys = headerRow.filter((h) => !h.startsWith('COL_'));

  const rows: Array<Record<string, unknown>> = [];
  for (let r = bestRowIdx + 1; r < matrix.length; r++) {
    const rawRow = matrix[r];
    if (!Array.isArray(rawRow)) continue;
    const hasValue = rawRow.some((cell) => String(cell ?? '').trim() !== '');
    if (!hasValue) continue;
    const obj: Record<string, unknown> = {};
    for (let c = 0; c < headerRow.length; c++) {
      obj[headerRow[c]] = rawRow[c] ?? '';
    }
    rows.push(obj);
  }

  return { headerKeys, rows };
}

function findMatchingKey(keys: string[], exacts: string[], partials: string[]): string | undefined {
  for (const ex of exacts) {
    if (keys.includes(ex)) return ex;
  }
  for (const part of partials) {
    const hit = keys.find((k) => k.includes(part));
    if (hit) return hit;
  }
  return undefined;
}

export interface RootBufferEntry {
  relativePath: string;
  fileName: string;
  fileSize: number;
  lastModified: number;
  buffer: ArrayBuffer;
  pdfPages?: PdfTextItem[][];
  pdfError?: string;
}

export interface RootFolderScanResult {
  rootFolderName: string;
  detectedOrderFolders: Array<{
    pedidoCarpeta: string;
    tipoPedido: OrderType;
    solicitudesFiles: number;
    rqFiles: number;
    ocFiles: number;
  }>;
  newProcessedFiles: ProcessedRootFile[];
  skippedDuplicatesCount: number;
  ignoredFilesCount: number;
  // Discovered masters
  catalogItems: CatalogProduct[];
  areasUva: AreaMaster[];
  areasArandanos: AreaMaster[];
  budgetsUva: AreaBudget[];
  budgetsArandanos: AreaBudget[];
  equivalencesUva: NisiraEquivalence[];
  equivalencesArandanos: NisiraEquivalence[];
  // Discovered requests
  requestsUva: RequestLine[];
  requestsArandanos: RequestLine[];
  // Discovered RQ quantity movements (retiro / consumo — never alters prices)
  realStockUva: RealStockEntry[];
  realStockArandanos: RealStockEntry[];
  // Discovered OC files & lines
  ocFilesUva: ProcessedOcFile[];
  ocLinesUva: PurchaseOrderLine[];
  ocFilesArandanos: ProcessedOcFile[];
  ocLinesArandanos: PurchaseOrderLine[];
  warnings: string[];
}

function parseMasterBuffer(params: {
  entry: RootBufferEntry;
  settings: AppSettings;
}): {
  catalog: CatalogProduct[];
  areasUva: AreaMaster[];
  areasArandanos: AreaMaster[];
  budgetsUva: AreaBudget[];
  budgetsArandanos: AreaBudget[];
  equivalencesUva: NisiraEquivalence[];
  equivalencesArandanos: NisiraEquivalence[];
  summaryParts: string[];
} {
  const { entry, settings } = params;
  const wb = readWorkbookFromBuffer(entry.buffer, entry.fileName);
  const tc = settings.tipoCambioUsdPen > 0 ? settings.tipoCambioUsdPen : 3.75;

  const catalogMap = new Map<string, CatalogProduct>();
  const rawAreasUva: Array<{ area: string; gerencia: string }> = [];
  const rawAreasAra: Array<{ area: string; gerencia: string }> = [];
  const budgetsUva: AreaBudget[] = [];
  const budgetsArandanos: AreaBudget[] = [];
  const equivalencesUva: NisiraEquivalence[] = [];
  const equivalencesArandanos: NisiraEquivalence[] = [];
  const summaryParts: string[] = [];

  for (const sheetName of wb.SheetNames) {
    const normSheet = normAscii(sheetName);
    if (
      normSheet === 'INSTRUCCIONES' ||
      normSheet === 'GUIA' ||
      normSheet === 'LEEME' ||
      normSheet === 'LISTAS' ||
      normSheet === 'MAESTROS_LISTAS'
    ) {
      continue;
    }
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const { headerKeys, rows } = extractSheetRowsWithSmartHeader(ws);
    if (rows.length === 0 || headerKeys.length === 0) continue;

    const hasAny = (...cands: string[]) => headerKeys.some((h) => cands.some((c) => h === c || h.includes(c)));

    const isCatalog =
      hasAny('IDPRODUCTO', 'CODIGO', 'COD PRODUCTO', 'CODIGO PRODUCTO', 'ID PRODUCTO') &&
      hasAny('DSC PRODUCTO', 'PRODUCTO', 'DESCRIPCION', 'ARTICULO') &&
      !hasAny('NRO OC', 'CANTIDAD', 'CANT');

    const isBudget =
      hasAny('AREA', 'ETIQUETAS DE FILA') &&
      hasAny(
        'PRESUPUESTO',
        'PPTO',
        'SUMA DE US',
        'MONTO USD',
        'PRESUPUESTO USD',
        'PRESUPUESTO PEN',
        'USD',
        'PEN',
        'SOLES',
        'DOLARES',
        'IMPORTE'
      );

    const isEquivalence =
      hasAny('SEDE', 'FUNDO') &&
      hasAny('CONSUMIDOR', 'COD CONSUMIDOR', 'COD CONSUMIDOR RQ', 'CONSUMIDOR RQ');

    const isAreas =
      !isBudget &&
      !isCatalog &&
      !isEquivalence &&
      hasAny('AREA', 'AREAS') &&
      hasAny('GERENCIA', 'GERENCIAS');

    if (isCatalog) {
      const codeKey = findMatchingKey(
        headerKeys,
        ['IDPRODUCTO', 'CODIGO', 'COD PRODUCTO', 'CODIGO PRODUCTO', 'ID PRODUCTO'],
        ['IDPRODUCTO', 'COD PRODUCTO', 'CODIGO']
      );
      const descKey = findMatchingKey(
        headerKeys,
        ['DSC PRODUCTO', 'PRODUCTO', 'DESCRIPCION', 'ARTICULO'],
        ['DSC PRODUCTO', 'DESCRIPCION', 'PRODUCTO']
      );
      const umKey = findMatchingKey(headerKeys, ['IDMEDIDA', 'U M', 'UM', 'UNIDAD', 'UND'], ['MEDIDA', 'UNIDAD']);
      const priceKey = findMatchingKey(
        headerKeys,
        ['PRECIOMEX', 'PRECIO', 'PRECIO UNITARIO', 'PRECIO PRESUPUESTADO', 'COSTO UNITARIO', 'COSTO'],
        ['PRECIOMEX', 'PRECIO', 'COSTO']
      );
      const curKey = findMatchingKey(headerKeys, ['MONEDA', 'MONEDA MEX', 'DIVISA'], ['MONEDA']);

      for (const obj of rows) {
        const idProducto = normalizeCodeString(codeKey ? obj[codeKey] : '');
        const dscProducto = String(descKey ? obj[descKey] ?? '' : '')
          .trim()
          .replace(/\s+/g, ' ');
        if (!idProducto || !dscProducto) continue;

        const idMedida = String(umKey ? obj[umKey] ?? 'UND' : 'UND').trim().toUpperCase() || 'UND';
        const precioMex = Number(parseNumericValue(priceKey ? obj[priceKey] : 0).toFixed(4));
        const rawCur = normAscii(String(curKey ? obj[curKey] ?? '' : ''));
        const precioMexCurrency: CurrencyCode =
          rawCur === 'PEN' || rawCur.includes('SOL')
            ? 'PEN'
            : rawCur === 'USD' || rawCur.includes('DOL')
              ? 'USD'
              : settings.precioMexDefaultCurrency;
        const precioPresupuestadoPen =
          precioMexCurrency === 'USD' ? Number((precioMex * tc).toFixed(4)) : Number(precioMex.toFixed(4));

        catalogMap.set(idProducto, {
          idProducto,
          dscProducto,
          idMedida,
          precioMex,
          precioMexCurrency,
          precioPresupuestadoPen,
          familia: classifyProductFamily(idProducto),
          activo: true,
          pendienteRevisionCatalogo: false,
          origenCatalogo: 'MAESTRO',
        });
      }
      if (catalogMap.size > 0) summaryParts.push(`${catalogMap.size} prod. catálogo`);
      continue;
    }

    if (isBudget) {
      const areaKey = findMatchingKey(headerKeys, ['AREA', 'ETIQUETAS DE FILA', 'AREAS'], ['AREA', 'ETIQUETAS']);
      const usdKey = findMatchingKey(
        headerKeys,
        ['PRESUPUESTO USD', 'PPTO USD', 'SUMA DE US', 'MONTO USD', 'USD', 'TOTAL USD'],
        ['USD', 'SUMA DE US', 'DOLAR']
      );
      const penKey = findMatchingKey(
        headerKeys,
        ['PRESUPUESTO PEN', 'PPTO PEN', 'PRESUPUESTO S', 'PEN', 'SOLES', 'PRESUPUESTO', 'PPTO', 'MONTO', 'IMPORTE'],
        ['PRESUPUESTO', 'PPTO', 'PEN', 'SOLES', 'MONTO', 'IMPORTE']
      );
      const curKey = findMatchingKey(headerKeys, ['MONEDA', 'DIVISA'], ['MONEDA']);
      const cultivoKey = findMatchingKey(headerKeys, ['CULTIVO', 'NEGOCIO'], ['CULTIVO']);
      const periodoKey = findMatchingKey(headerKeys, ['PERIODO', 'CAMPANA'], ['PERIODO', 'CAMPANA']);
      const gerenciaKey = findMatchingKey(headerKeys, ['GERENCIA', 'GERENCIAS'], ['GERENCIA']);
      const sedeKey = findMatchingKey(headerKeys, ['SEDE', 'FUNDO'], ['SEDE', 'FUNDO']);

      const inferredCampaignFromMeta =
        extractCampaignHint(usdKey ?? '', penKey ?? '', sheetName, entry.fileName) ?? ACTIVE_DEFAULT_CAMPAIGN;

      let bCount = 0;
      rows.forEach((obj, idx) => {
        const area = String(areaKey ? obj[areaKey] ?? '' : '').trim();
        if (!area || area.toLowerCase().startsWith('total general') || area.toLowerCase() === 'total') return;

        const rawUsd = usdKey ? obj[usdKey] : undefined;
        const rawPen = penKey ? obj[penKey] : undefined;
        const rawMoneda = normAscii(String(curKey ? obj[curKey] ?? '' : ''));
        const hasUsd =
          (rawUsd !== undefined && String(rawUsd).trim() !== '') ||
          rawMoneda === 'USD' ||
          rawMoneda.includes('DOL');
        const usdVal = hasUsd ? parseNumericValue(rawUsd !== undefined && String(rawUsd).trim() !== '' ? rawUsd : rawPen ?? 0) : 0;
        const penVal = hasUsd ? Number((usdVal * tc).toFixed(2)) : parseNumericValue(rawPen ?? 0);
        if (penVal < 0) return;

        const crop = inferCropFromContext(
          cultivoKey ? obj[cultivoKey] : '',
          entry.fileName,
          sheetName,
          String(sedeKey ? obj[sedeKey] ?? '' : '')
        );
        const rawPeriodoCell = String(periodoKey ? obj[periodoKey] ?? '' : '').trim();
        const rawPeriodo = rawPeriodoCell || inferredCampaignFromMeta;
        const periodo = normalizeCampaignCode(rawPeriodo);
        const gerencia = String(gerenciaKey ? obj[gerenciaKey] ?? '' : '').trim().toUpperCase();
        const sede = String(sedeKey ? obj[sedeKey] ?? '*' : '*').trim().toUpperCase() || '*';

        const budgetItem: AreaBudget = {
          id: `bud-root-${crop.toLowerCase()}-${Date.now()}-${idx}`,
          periodo,
          tipoPeriodo: detectPeriodoTipo(periodo),
          sede,
          gerencia,
          area,
          presupuestoUsd: hasUsd ? Number(usdVal.toFixed(2)) : undefined,
          presupuestoPen: Number(penVal.toFixed(2)),
        };

        if (crop === 'ARANDANOS') {
          budgetsArandanos.push(budgetItem);
          rawAreasAra.push({ area, gerencia });
        } else {
          budgetsUva.push(budgetItem);
          rawAreasUva.push({ area, gerencia });
        }
        bCount++;
      });
      if (bCount > 0) summaryParts.push(`${bCount} presupuestos`);
      continue;
    }

    if (isEquivalence) {
      const sedeKey = findMatchingKey(headerKeys, ['SEDE', 'FUNDO'], ['SEDE', 'FUNDO']);
      const consRqKey = findMatchingKey(
        headerKeys,
        ['COD CONSUMIDOR RQ', 'CONSUMIDOR RQ', 'COD CONSUMIDOR', 'CONSUMIDOR'],
        ['CONSUMIDOR RQ', 'COD CONSUMIDOR', 'CONSUMIDOR']
      );
      const consCompraKey = findMatchingKey(
        headerKeys,
        ['COD CONSUMIDOR COMPRA', 'CONSUMIDOR COMPRA'],
        ['CONSUMIDOR COMPRA']
      );
      const areaKey = findMatchingKey(headerKeys, ['AREA', 'AREAS'], ['AREA']);
      const cultivoKey = findMatchingKey(headerKeys, ['CULTIVO'], ['CULTIVO']);
      const actRqKey = findMatchingKey(headerKeys, ['ACTIVIDAD RQ', 'ACTIVIDAD'], ['ACTIVIDAD']);
      const partidaKey = findMatchingKey(headerKeys, ['PARTIDA PRESUPUESTAL', 'PARTIDA'], ['PARTIDA']);
      const actCompraKey = findMatchingKey(headerKeys, ['COD ACTIVIDAD', 'ACTIVIDAD COMPRA'], ['COD ACTIVIDAD']);
      const laborKey = findMatchingKey(headerKeys, ['COD LABOR', 'LABOR'], ['LABOR']);
      const proyKey = findMatchingKey(headerKeys, ['COD PROYECTO', 'PROYECTO'], ['PROYECTO']);
      const obsKey = findMatchingKey(headerKeys, ['OBSERVACIONES', 'OBS'], ['OBSERVACION']);

      let eqCount = 0;
      rows.forEach((obj, idx) => {
        const sede = String(sedeKey ? obj[sedeKey] ?? '' : '').trim().toUpperCase();
        const consRq = normalizeConsumerCode(consRqKey ? obj[consRqKey] ?? '' : '');
        if (!sede || !consRq) return;
        const consCompra = normalizeConsumerCode(consCompraKey ? obj[consCompraKey] || consRq : consRq) || consRq;
        const area = String(areaKey ? obj[areaKey] || '*' : '*').trim() || '*';
        const crop = inferCropFromContext(
          cultivoKey ? obj[cultivoKey] : '',
          entry.fileName,
          sheetName,
          `${sede} ${consRq}`
        );
        const eq: NisiraEquivalence = {
          id: `eq-root-${crop.toLowerCase()}-${Date.now()}-${idx}`,
          sede,
          area,
          codConsumidorRq: consRq,
          actividadRq: String(actRqKey ? obj[actRqKey] || '502' : '502').trim() || '502',
          codConsumidorCompra: consCompra,
          partidaPresupuestal: normalizeCodeString(partidaKey ? obj[partidaKey] || '2026270000000097' : '2026270000000097') || '2026270000000097',
          codActividadCompra: String(actCompraKey ? obj[actCompraKey] || '502' : '502').trim() || '502',
          codLabor: String(laborKey ? obj[laborKey] ?? '' : '').trim(),
          codProyecto: String(proyKey ? obj[proyKey] ?? '' : '').trim(),
          observacionesCompra: String(obsKey ? obj[obsKey] || 'NO' : 'NO').trim() || 'NO',
        };
        if (crop === 'ARANDANOS') equivalencesArandanos.push(eq);
        else equivalencesUva.push(eq);
        eqCount++;
      });
      if (eqCount > 0) summaryParts.push(`${eqCount} equivalencias NISIRA`);
      continue;
    }

    if (isAreas) {
      const areaKey = findMatchingKey(headerKeys, ['AREA', 'AREAS'], ['AREA']);
      const gerenciaKey = findMatchingKey(headerKeys, ['GERENCIA', 'GERENCIAS'], ['GERENCIA']);
      const cultivoKey = findMatchingKey(headerKeys, ['CULTIVO'], ['CULTIVO']);
      let aCount = 0;
      for (const obj of rows) {
        const area = String(areaKey ? obj[areaKey] ?? '' : '').trim();
        const gerencia = String(gerenciaKey ? obj[gerenciaKey] ?? '' : '').trim().toUpperCase();
        if (!area) continue;
        const crop = inferCropFromContext(cultivoKey ? obj[cultivoKey] : '', entry.fileName, sheetName);
        if (crop === 'ARANDANOS') rawAreasAra.push({ area, gerencia });
        else rawAreasUva.push({ area, gerencia });
        aCount++;
      }
      if (aCount > 0) summaryParts.push(`${aCount} áreas`);
    }
  }

  return {
    catalog: Array.from(catalogMap.values()),
    areasUva: cleanAreasImport(rawAreasUva),
    areasArandanos: cleanAreasImport(rawAreasAra),
    budgetsUva,
    budgetsArandanos,
    equivalencesUva,
    equivalencesArandanos,
    summaryParts,
  };
}

function parseOcBufferSmart(params: {
  entry: RootBufferEntry;
  fileId: string;
  pedidoCarpeta: string;
  tipoPedido: OrderType;
  settings: AppSettings;
}): { uvaLines: PurchaseOrderLine[]; arandanosLines: PurchaseOrderLine[] } {
  const { entry, fileId, pedidoCarpeta, tipoPedido, settings } = params;
  const wb = readWorkbookFromBuffer(entry.buffer, entry.fileName);
  const uvaLines: PurchaseOrderLine[] = [];
  const arandanosLines: PurchaseOrderLine[] = [];
  let idx = 1;

  const pickVal = (obj: Record<string, unknown>, mappedKey: string, fallbacks: string[]): unknown => {
    const normMapped = normHeader(mappedKey);
    if (normMapped && obj[normMapped] !== undefined && String(obj[normMapped]).trim() !== '') return obj[normMapped];
    for (const fb of fallbacks) {
      const k = normHeader(fb);
      if (obj[k] !== undefined && String(obj[k]).trim() !== '') return obj[k];
    }
    return '';
  };

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const { rows } = extractSheetRowsWithSmartHeader(ws);
    for (const obj of rows) {
      const codigoProducto = normalizeCodeString(
        pickVal(obj, settings.ocMapping.codigoProducto, ['CODIGO PRODUCTO', 'IDPRODUCTO', 'COD PRODUCTO', 'CODIGO'])
      );
      const cantidad = parseNumericValue(
        pickVal(obj, settings.ocMapping.cantidad, ['CANTIDAD', 'CANT', 'QTY'])
      );
      const precioOrig = Number(
        parseNumericValue(
          pickVal(obj, settings.ocMapping.precioUnitario, [
            'PRECIO UNITARIO',
            'P UNITARIO',
            'PRECIO UNIT',
            'P UNIT',
            'PRECIO',
            'COSTO UNITARIO',
          ])
        ).toFixed(4)
      );
      if (!codigoProducto || (cantidad <= 0 && precioOrig <= 0)) continue;

      const nroOc = String(
        pickVal(obj, settings.ocMapping.nroOc, ['NRO OC', 'OC', 'ORDEN DE COMPRA', 'NUMERO OC', 'DOCUMENTO']) ||
          entry.fileName.replace(/\.[^.]+$/, '')
      ).trim();
      const fechaOc = normalizeToIsoDate(
        pickVal(obj, settings.ocMapping.fechaOc, ['FECHA OC', 'FECHA', 'FECHA EMISION'])
      );
      const proveedor = String(
        pickVal(obj, settings.ocMapping.proveedor, ['PROVEEDOR', 'RAZON SOCIAL', 'PROV']) || 'PROVEEDOR SIN ESPECIFICAR'
      ).trim();
      const descripcion = String(
        pickVal(obj, settings.ocMapping.descripcion, ['DESCRIPCION', 'DSC PRODUCTO', 'PRODUCTO', 'ARTICULO']) || ''
      ).trim();
      const um = String(
        pickVal(obj, settings.ocMapping.um, ['UM', 'U M', 'IDMEDIDA', 'UNIDAD']) || 'UND'
      )
        .trim()
        .toUpperCase() || 'UND';
      const rawMoneda = normAscii(
        String(pickVal(obj, settings.ocMapping.moneda, ['MONEDA', 'DIVISA', 'MON']) || 'PEN')
      );
      const moneda: CurrencyCode =
        rawMoneda.includes('USD') || rawMoneda.includes('DOL') || rawMoneda === '$' || rawMoneda === 'US$' ? 'USD' : 'PEN';
      const rawIgv = normAscii(
        String(pickVal(obj, settings.ocMapping.igvIncluido, ['IGV INCLUIDO', 'CON IGV', 'INCLUYE IGV', 'IGV']) || 'NO')
      );
      const igvIncluido = rawIgv === 'SI' || rawIgv === 'TRUE' || rawIgv === '1' || rawIgv === 'YES' || rawIgv === 'CON IGV';

      const precioUnitarioPen = normalizeUnitPricePen({
        unitPrice: precioOrig,
        currency: moneda,
        exchangeRate: settings.tipoCambioUsdPen,
        igvIncluded: igvIncluido,
        targetWithIgv: settings.normalizarConIgv,
        igvPct: settings.igvPct,
      });

      const codConsumidor = normalizeConsumerCode(
        pickVal(obj, settings.ocMapping.codConsumidor, ['COD CONSUMIDOR', 'CONSUMIDOR', 'CENTRO COSTO'])
      );
      const area = String(
        pickVal(obj, settings.ocMapping.area, ['AREA', 'DEPARTAMENTO']) || ''
      ).trim();
      const sedeRaw = String(obj['SEDE'] ?? obj['FUNDO'] ?? '').trim();

      const crop = inferCropFromContext(
        obj['CULTIVO'],
        entry.fileName,
        sheetName,
        `${sedeRaw} ${codConsumidor}`
      );

      const line: PurchaseOrderLine = {
        id: `${fileId}-line-${idx++}`,
        fileId,
        archivoOrigen: entry.relativePath,
        nroOc,
        fechaOc,
        proveedor,
        codigoProducto,
        descripcion,
        um,
        cantidad,
        precioUnitarioOriginal: precioOrig,
        moneda,
        igvIncluido,
        precioUnitarioPen,
        tipoCambioUsado: settings.tipoCambioUsdPen,
        codConsumidor: codConsumidor || undefined,
        area: area || undefined,
        periodo: fechaOc.slice(0, 7),
        pedidoCarpeta,
        tipoPedido,
      };

      if (crop === 'ARANDANOS') arandanosLines.push(line);
      else uvaLines.push(line);
    }
  }

  return { uvaLines, arandanosLines };
}

/**
 * Parses XX_*\/02_REQUERIMIENTOS_RQ/ strictly as quantity withdrawal/consumption movements (RealStockEntry).
 * Never extracts or updates product prices (prices come exclusively from OC).
 */
function parseRqBufferSmart(params: {
  entry: RootBufferEntry;
  pedidoCarpeta: string;
  settings: AppSettings;
}): { uvaMovements: RealStockEntry[]; arandanosMovements: RealStockEntry[] } {
  const { entry, pedidoCarpeta, settings } = params;
  const wb = readWorkbookFromBuffer(entry.buffer, entry.fileName);
  const uvaMovements: RealStockEntry[] = [];
  const arandanosMovements: RealStockEntry[] = [];
  const now = new Date().toISOString();
  let idx = 1;

  const pickVal = (obj: Record<string, unknown>, mappedKey: string | undefined, fallbacks: string[]): unknown => {
    if (mappedKey) {
      const normMapped = normHeader(mappedKey);
      if (normMapped && obj[normMapped] !== undefined && String(obj[normMapped]).trim() !== '') return obj[normMapped];
    }
    for (const fb of fallbacks) {
      const k = normHeader(fb);
      if (obj[k] !== undefined && String(obj[k]).trim() !== '') return obj[k];
    }
    return '';
  };

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const { rows } = extractSheetRowsWithSmartHeader(ws);
    for (const obj of rows) {
      const codigoProducto = normalizeCodeString(
        pickVal(obj, settings.realStockMapping.codigoProducto, ['CODIGO PRODUCTO', 'IDPRODUCTO', 'COD PRODUCTO', 'CODIGO'])
      );
      const cantidadReal = parseNumericValue(
        pickVal(obj, settings.realStockMapping.cantidadReal, ['CANTIDAD REAL', 'CANTIDAD', 'CANT', 'RETIRO', 'CONSUMO', 'SALIDA', 'QTY'])
      );
      if (!codigoProducto || cantidadReal <= 0) continue;

      const descripcion = String(
        pickVal(obj, settings.realStockMapping.descripcion, ['DESCRIPCION', 'DSC PRODUCTO', 'PRODUCTO', 'ARTICULO']) || ''
      ).trim();
      const fecha = normalizeToIsoDate(
        pickVal(obj, settings.realStockMapping.fecha, ['FECHA', 'FECHA RQ', 'PARA FECHA', 'FECHA EMISION'])
      );
      const codConsumidor = normalizeConsumerCode(
        pickVal(obj, settings.realStockMapping.codConsumidor, ['COD CONSUMIDOR', 'CONSUMIDOR', 'CENTRO COSTO'])
      );
      const sedeRaw = String(
        pickVal(obj, settings.realStockMapping.sede, ['SEDE', 'ALMACEN', 'FUNDO']) || ''
      )
        .trim()
        .toUpperCase();
      const nroRq = String(
        pickVal(obj, settings.realStockMapping.nroRq, ['NRO RQ', 'RQ', 'REQUERIMIENTO', 'DOCUMENTO']) ||
          entry.fileName.replace(/\.[^.]+$/, '')
      ).trim();

      const crop = inferCropFromContext(
        obj['CULTIVO'],
        entry.fileName,
        sheetName,
        `${sedeRaw} ${codConsumidor}`
      );

      const movement: RealStockEntry = {
        id: `rq-root-${Date.now()}-${idx++}`,
        codigoProducto,
        descripcion,
        cantidadReal,
        fecha,
        sede: sedeRaw || undefined,
        codConsumidor: codConsumidor || undefined,
        nroRq: nroRq || undefined,
        tipoMovimiento: 'RQ_RETIRO',
        pedidoCarpeta,
        archivoOrigen: entry.relativePath,
        importedAt: now,
      };

      if (crop === 'ARANDANOS') arandanosMovements.push(movement);
      else uvaMovements.push(movement);
    }
  }

  return { uvaMovements, arandanosMovements };
}

/**
 * Pure, unit-testable root folder scanner for UTILES_OFICINA_2026 structure.
 * Scans 00_MAESTROS/ first so newly discovered products are immediately available
 * when parsing XX_*\/01_SOLICITUDES/ and XX_*\/03_ORDENES_DE_COMPRA/ in the same pass.
 */
export function scanRootFolderBuffers(params: {
  rootFolderName: string;
  entries: RootBufferEntry[];
  existingCatalog: CatalogProduct[];
  existingRequests: RequestLine[];
  existingRootSignatures: Set<string>;
  existingOcSignatures: Set<string>;
  settings: AppSettings;
}): RootFolderScanResult {
  const {
    rootFolderName,
    entries,
    existingCatalog,
    existingRequests,
    existingRootSignatures,
    existingOcSignatures,
    settings,
  } = params;

  const now = new Date().toISOString();
  const orderFolderTracker = new Map<
    string,
    {
      pedidoCarpeta: string;
      tipoPedido: OrderType;
      solicitudesFiles: number;
      rqFiles: number;
      ocFiles: number;
    }
  >();

  const ensureOrderFolder = (pedidoCarpeta: string, tipoPedido: OrderType) => {
    let rec = orderFolderTracker.get(pedidoCarpeta);
    if (!rec) {
      rec = { pedidoCarpeta, tipoPedido, solicitudesFiles: 0, rqFiles: 0, ocFiles: 0 };
      orderFolderTracker.set(pedidoCarpeta, rec);
    }
    return rec;
  };

  // Bucket entries by category so 00_MAESTROS runs first
  const mastersEntries: RootBufferEntry[] = [];
  const solicitudEntries: Array<{ entry: RootBufferEntry; pedidoCarpeta: string; tipoPedido: OrderType }> = [];
  const rqEntries: Array<{ entry: RootBufferEntry; pedidoCarpeta: string; tipoPedido: OrderType }> = [];
  const ocEntries: Array<{ entry: RootBufferEntry; pedidoCarpeta: string; tipoPedido: OrderType }> = [];

  let skippedDuplicatesCount = 0;
  let ignoredFilesCount = 0;

  for (const entry of entries) {
    const cls = classifyRootFilePath(entry.relativePath);
    if (cls.category === 'IGNORED') {
      ignoredFilesCount++;
      continue;
    }

    const isPdf = entry.fileName.toLowerCase().endsWith('.pdf');
    // PDFs are only parsed inside 03_ORDENES_DE_COMPRA/; ignore PDFs in spreadsheet-only folders
    if (isPdf && cls.category !== 'ORDENES_DE_COMPRA') {
      ignoredFilesCount++;
      continue;
    }

    if (cls.pedidoCarpeta && cls.tipoPedido) {
      const tracker = ensureOrderFolder(cls.pedidoCarpeta, cls.tipoPedido);
      if (cls.category === 'SOLICITUDES') tracker.solicitudesFiles++;
      else if (cls.category === 'REQUERIMIENTOS_RQ') tracker.rqFiles++;
      else if (cls.category === 'ORDENES_DE_COMPRA') tracker.ocFiles++;
    }

    const sig = buildRootFileSignature(entry.relativePath, entry.fileSize, entry.lastModified);
    if (existingRootSignatures.has(sig) || (cls.category === 'ORDENES_DE_COMPRA' && existingOcSignatures.has(sig))) {
      skippedDuplicatesCount++;
      continue;
    }

    if (cls.category === 'MAESTROS') mastersEntries.push(entry);
    else if (cls.category === 'SOLICITUDES' && cls.pedidoCarpeta && cls.tipoPedido) {
      solicitudEntries.push({ entry, pedidoCarpeta: cls.pedidoCarpeta, tipoPedido: cls.tipoPedido });
    } else if (cls.category === 'REQUERIMIENTOS_RQ' && cls.pedidoCarpeta && cls.tipoPedido) {
      rqEntries.push({ entry, pedidoCarpeta: cls.pedidoCarpeta, tipoPedido: cls.tipoPedido });
    } else if (cls.category === 'ORDENES_DE_COMPRA' && cls.pedidoCarpeta && cls.tipoPedido) {
      ocEntries.push({ entry, pedidoCarpeta: cls.pedidoCarpeta, tipoPedido: cls.tipoPedido });
    }
  }

  const newProcessedFiles: ProcessedRootFile[] = [];
  const warnings: string[] = [];

  // 1. Parse 00_MAESTROS/
  const catalogMap = new Map<string, CatalogProduct>(existingCatalog.map((c) => [c.idProducto, c]));
  const discoveredCatalogMap = new Map<string, CatalogProduct>();
  const areasUva: AreaMaster[] = [];
  const areasArandanos: AreaMaster[] = [];
  const budgetsUva: AreaBudget[] = [];
  const budgetsArandanos: AreaBudget[] = [];
  const equivalencesUva: NisiraEquivalence[] = [];
  const equivalencesArandanos: NisiraEquivalence[] = [];

  for (const entry of mastersEntries) {
    const sig = buildRootFileSignature(entry.relativePath, entry.fileSize, entry.lastModified);
    try {
      const m = parseMasterBuffer({ entry, settings });
      m.catalog.forEach((p) => {
        catalogMap.set(p.idProducto, p);
        discoveredCatalogMap.set(p.idProducto, p);
      });
      areasUva.push(...m.areasUva);
      areasArandanos.push(...m.areasArandanos);
      budgetsUva.push(...m.budgetsUva);
      budgetsArandanos.push(...m.budgetsArandanos);
      equivalencesUva.push(...m.equivalencesUva);
      equivalencesArandanos.push(...m.equivalencesArandanos);
      newProcessedFiles.push({
        id: `root-m-${Date.now()}-${newProcessedFiles.length}`,
        relativePath: entry.relativePath,
        fileName: entry.fileName,
        category: 'MAESTROS',
        fileSize: entry.fileSize,
        lastModified: entry.lastModified,
        signature: sig,
        importedAt: now,
        summary: m.summaryParts.length > 0 ? m.summaryParts.join(' · ') : 'Archivo leído sin tablas maestras detectadas',
      });
    } catch (err) {
      warnings.push(`Error en ${entry.relativePath}: ${err instanceof Error ? err.message : 'Formato inválido'}`);
    }
  }

  const combinedCatalog = Array.from(catalogMap.values());

  // 2. Parse XX_*/01_SOLICITUDES/
  const requestsUva: RequestLine[] = [];
  const requestsArandanos: RequestLine[] = [];
  const runningExistingRequests = [...existingRequests];

  for (const item of solicitudEntries) {
    const sig = buildRootFileSignature(item.entry.relativePath, item.entry.fileSize, item.entry.lastModified);
    try {
      const parsed = parseUserRequestBuffers({
        buffers: [{ buffer: item.entry.buffer, fileName: item.entry.relativePath }],
        catalog: combinedCatalog,
        existingRequests: runningExistingRequests,
        lotePeriodo: now.slice(0, 7),
        sedes: settings.sedesCustom,
      });

      const validRows = parsed.rows.filter((r) => r.errors.length === 0 && !r.isDuplicate);
      let uvaAdded = 0;
      let araAdded = 0;

      validRows.forEach((r, idx) => {
        const line: RequestLine = {
          id: `req-root-${Date.now()}-${requestsUva.length + requestsArandanos.length + idx}`,
          lotePeriodo: r.fechaSolicitud.slice(0, 7) || now.slice(0, 7),
          loteEtiqueta: item.pedidoCarpeta,
          fechaSolicitud: r.fechaSolicitud,
          archivoOrigen: item.entry.relativePath,
          codigo: normalizeCodeString(r.codigo),
          producto: r.producto,
          um: r.um,
          cantidad: r.cantidad,
          responsable: r.responsable,
          gerencia: r.gerencia,
          area: r.area,
          sede: r.sede,
          color: r.color,
          familia: classifyProductFamily(r.codigo),
          estado: 'SOLICITADO',
          destino: 'SIN_ASIGNAR',
          precioPresupuestadoPen: r.precioPresupuestadoPen,
          pedidoCarpeta: item.pedidoCarpeta,
          tipoPedido: item.tipoPedido,
          createdAt: now,
        };
        runningExistingRequests.push(line);
        if (r.targetCrop === 'ARANDANOS') {
          requestsArandanos.push(line);
          araAdded++;
        } else {
          requestsUva.push(line);
          uvaAdded++;
        }
      });

      newProcessedFiles.push({
        id: `root-s-${Date.now()}-${newProcessedFiles.length}`,
        relativePath: item.entry.relativePath,
        fileName: item.entry.fileName,
        category: 'SOLICITUDES',
        pedidoCarpeta: item.pedidoCarpeta,
        tipoPedido: item.tipoPedido,
        fileSize: item.entry.fileSize,
        lastModified: item.entry.lastModified,
        signature: sig,
        importedAt: now,
        summary: `${uvaAdded} Uva · ${araAdded} Arándanos (${parsed.duplicateCount} dup., ${parsed.errorCount} err.)`,
      });
    } catch (err) {
      warnings.push(`Error en ${item.entry.relativePath}: ${err instanceof Error ? err.message : 'Formato inválido'}`);
    }
  }

  // 3. Parse XX_*/02_REQUERIMIENTOS_RQ/ strictly as quantity movements (retiro / consumo, never alters prices)
  const realStockUva: RealStockEntry[] = [];
  const realStockArandanos: RealStockEntry[] = [];
  for (const item of rqEntries) {
    const sig = buildRootFileSignature(item.entry.relativePath, item.entry.fileSize, item.entry.lastModified);
    try {
      const parsedRq = parseRqBufferSmart({
        entry: item.entry,
        pedidoCarpeta: item.pedidoCarpeta,
        settings,
      });
      realStockUva.push(...parsedRq.uvaMovements);
      realStockArandanos.push(...parsedRq.arandanosMovements);
      newProcessedFiles.push({
        id: `root-rq-${Date.now()}-${newProcessedFiles.length}`,
        relativePath: item.entry.relativePath,
        fileName: item.entry.fileName,
        category: 'REQUERIMIENTOS_RQ',
        pedidoCarpeta: item.pedidoCarpeta,
        tipoPedido: item.tipoPedido,
        fileSize: item.entry.fileSize,
        lastModified: item.entry.lastModified,
        signature: sig,
        importedAt: now,
        summary:
          parsedRq.uvaMovements.length + parsedRq.arandanosMovements.length > 0
            ? `${parsedRq.uvaMovements.length} mov. RQ Uva · ${parsedRq.arandanosMovements.length} mov. RQ Arándanos (retiro/consumo)`
            : `RQ indexado en ${item.pedidoCarpeta}`,
      });
    } catch (err) {
      warnings.push(`Error en RQ ${item.entry.relativePath}: ${err instanceof Error ? err.message : 'Formato inválido'}`);
    }
  }

  // 4. Parse XX_*/03_ORDENES_DE_COMPRA/
  const ocFilesUva: ProcessedOcFile[] = [];
  const ocLinesUva: PurchaseOrderLine[] = [];
  const ocFilesArandanos: ProcessedOcFile[] = [];
  const ocLinesArandanos: PurchaseOrderLine[] = [];

  for (const item of ocEntries) {
    const sig = buildRootFileSignature(item.entry.relativePath, item.entry.fileSize, item.entry.lastModified);
    const fileId = `oc-root-${Date.now()}-${newProcessedFiles.length}`;
    const isPdf = item.entry.fileName.toLowerCase().endsWith('.pdf');
    try {
      if (isPdf && item.entry.pdfError) {
        warnings.push(`Error leyendo PDF ${item.entry.relativePath}: ${item.entry.pdfError}`);
        continue;
      }

      const parsed = isPdf
        ? parseNisiraOcPdfPages({
            pages: item.entry.pdfPages ?? [],
            fileName: item.entry.fileName,
            relativePath: item.entry.relativePath,
            fileId,
            pedidoCarpeta: item.pedidoCarpeta,
            tipoPedido: item.tipoPedido,
            settings,
          })
        : parseOcBufferSmart({
            entry: item.entry,
            fileId,
            pedidoCarpeta: item.pedidoCarpeta,
            tipoPedido: item.tipoPedido,
            settings,
          });

      if (isPdf && parsed.uvaLines.length === 0 && parsed.arandanosLines.length === 0) {
        warnings.push(
          `El PDF ${item.entry.relativePath} no contiene líneas de OC NISIRA legibles (si es escaneado como imagen, expórtalo directo desde NISIRA).`
        );
        continue;
      }

      if (parsed.uvaLines.length > 0) {
        ocFilesUva.push({
          id: `${fileId}-uva`,
          fileName: item.entry.relativePath,
          fileSize: item.entry.fileSize,
          lastModified: item.entry.lastModified,
          signature: sig,
          importedAt: now,
          lineCount: parsed.uvaLines.length,
          source: 'DIRECTORY',
        });
        ocLinesUva.push(...parsed.uvaLines);
      }
      if (parsed.arandanosLines.length > 0) {
        ocFilesArandanos.push({
          id: `${fileId}-ara`,
          fileName: item.entry.relativePath,
          fileSize: item.entry.fileSize,
          lastModified: item.entry.lastModified,
          signature: sig,
          importedAt: now,
          lineCount: parsed.arandanosLines.length,
          source: 'DIRECTORY',
        });
        ocLinesArandanos.push(...parsed.arandanosLines);
      }

      newProcessedFiles.push({
        id: `root-oc-${Date.now()}-${newProcessedFiles.length}`,
        relativePath: item.entry.relativePath,
        fileName: item.entry.fileName,
        category: 'ORDENES_DE_COMPRA',
        pedidoCarpeta: item.pedidoCarpeta,
        tipoPedido: item.tipoPedido,
        fileSize: item.entry.fileSize,
        lastModified: item.entry.lastModified,
        signature: sig,
        importedAt: now,
        summary: `${parsed.uvaLines.length} líneas OC Uva · ${parsed.arandanosLines.length} líneas OC Arándanos${isPdf ? ' (PDF NISIRA)' : ''}`,
      });
    } catch (err) {
      warnings.push(`Error en OC ${item.entry.relativePath}: ${err instanceof Error ? err.message : 'Formato inválido'}`);
    }
  }

  return {
    rootFolderName,
    detectedOrderFolders: Array.from(orderFolderTracker.values()).sort((a, b) =>
      a.pedidoCarpeta.localeCompare(b.pedidoCarpeta)
    ),
    newProcessedFiles,
    skippedDuplicatesCount,
    ignoredFilesCount,
    catalogItems: Array.from(discoveredCatalogMap.values()),
    areasUva,
    areasArandanos,
    budgetsUva,
    budgetsArandanos,
    equivalencesUva,
    equivalencesArandanos,
    requestsUva,
    requestsArandanos,
    realStockUva,
    realStockArandanos,
    ocFilesUva,
    ocLinesUva,
    ocFilesArandanos,
    ocLinesArandanos,
    warnings,
  };
}

/**
 * Browser-level wrapper converting ScannedLocalFile[] (from showDirectoryPicker or <input webkitdirectory>)
 * into buffers and invoking scanRootFolderBuffers.
 */
export async function scanRootFolderFiles(params: {
  rootFolderName: string;
  files: ScannedLocalFile[];
  existingCatalog: CatalogProduct[];
  existingRequests: RequestLine[];
  existingRootSignatures: Set<string>;
  existingOcSignatures: Set<string>;
  settings: AppSettings;
}): Promise<RootFolderScanResult> {
  const entries: RootBufferEntry[] = [];
  for (const item of params.files) {
    const cls = classifyRootFilePath(item.relativePath);
    const isPdf = item.file.name.toLowerCase().endsWith('.pdf');
    if (isPdf && cls.category !== 'ORDENES_DE_COMPRA') {
      continue;
    }

    const buffer = await item.file.arrayBuffer();
    let pdfPages: PdfTextItem[][] | undefined;
    let pdfError: string | undefined;

    if (isPdf) {
      const sig = buildRootFileSignature(item.relativePath, item.file.size, item.file.lastModified);
      const alreadyProcessed =
        params.existingRootSignatures.has(sig) || params.existingOcSignatures.has(sig);
      if (!alreadyProcessed) {
        try {
          pdfPages = await extractPdfTextPages(buffer);
        } catch (err) {
          pdfError = err instanceof Error ? err.message : 'No se pudo leer el PDF';
        }
      }
    }

    entries.push({
      relativePath: item.relativePath,
      fileName: item.file.name,
      fileSize: item.file.size,
      lastModified: item.file.lastModified,
      buffer,
      pdfPages,
      pdfError,
    });
  }
  return scanRootFolderBuffers({
    rootFolderName: params.rootFolderName,
    entries,
    existingCatalog: params.existingCatalog,
    existingRequests: params.existingRequests,
    existingRootSignatures: params.existingRootSignatures,
    existingOcSignatures: params.existingOcSignatures,
    settings: params.settings,
  });
}
