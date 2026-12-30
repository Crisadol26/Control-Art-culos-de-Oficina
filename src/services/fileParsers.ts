import * as XLSX from 'xlsx';
import {
  AppSettings,
  AreaBudget,
  AreaMaster,
  CatalogProduct,
  CropId,
  CurrencyCode,
  OcColumnMapping,
  OFFICIAL_SEDES,
  PurchaseOrderLine,
  RealStockColumnMapping,
  RealStockEntry,
  RequestLine,
  UNIFIED_TEMPLATE_SHEETS_ARANDANOS,
  UNIFIED_TEMPLATE_SHEETS_UVA,
} from '../core/types';
import {
  classifyProductFamily,
  cleanAreasImport,
  detectPeriodoTipo,
  normalizeCampaignCode,
  normalizeCodeString,
  normalizeConsumerCode,
  normalizeSedeForCrop,
  normalizeToIsoDate,
  normalizeUnitPricePen,
  parseNumericValue,
  resolveSedeConsumer,
} from '../core/calculations';
import { parseNisiraOcPdfBuffer } from './pdfOcParser';

/**
 * Decodes ArrayBuffer CSV bytes automatically detecting UTF-8 vs Windows-1252 (Latin1)
 * and semicolon (;) vs comma (,) separator.
 */
export function decodeCsvTextSmart(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  // Check UTF-8 BOM
  if (bytes.length >= 3 && bytes[0] === 0xef && bytes[1] === 0xbb && bytes[2] === 0xbf) {
    return new TextDecoder('utf-8').decode(bytes.subarray(3));
  }
  // Try strict UTF-8 first
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder('windows-1252').decode(bytes);
  }
}

export function detectCsvDelimiter(text: string): ';' | ',' | '\t' {
  const sampleLines = text.split(/\r?\n/).slice(0, 5).join('\n');
  const semis = (sampleLines.match(/;/g) || []).length;
  const commas = (sampleLines.match(/,/g) || []).length;
  const tabs = (sampleLines.match(/\t/g) || []).length;
  if (tabs > semis && tabs > commas) return '\t';
  return semis >= commas ? ';' : ',';
}

export function readWorkbookFromBuffer(buffer: ArrayBuffer, fileName: string): XLSX.WorkBook {
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.csv') || lower.endsWith('.txt')) {
    const text = decodeCsvTextSmart(buffer);
    const delimiter = detectCsvDelimiter(text);
    return XLSX.read(text, {
      type: 'string',
      FS: delimiter,
      raw: true,
    });
  }
  return XLSX.read(buffer, {
    type: 'array',
    cellDates: true,
    raw: true,
  });
}

function normHeader(h: unknown): string {
  return String(h ?? '')
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^A-Z0-9]+/g, ' ')
    .trim();
}

export interface ParsedRequestPreviewRow {
  tempId: string;
  archivoOrigen: string;
  hojaOrigen: string;
  filaOrigen: number;
  targetCrop: CropId;
  consumidorPreview: string;
  needsSedeDisambiguation?: 'LA_ESPERANZA' | 'PISCO';
  codigo: string;
  producto: string;
  um: string;
  cantidad: number;
  responsable: string;
  gerencia: string;
  area: string;
  sede: string;
  color: string;
  fechaSolicitud: string;
  precioPresupuestadoPen: number;
  errors: string[];
  warnings: string[];
  isDuplicate: boolean;
}

export interface MultiFileRequestParseResult {
  rows: ParsedRequestPreviewRow[];
  filesProcessed: number;
  validCount: number;
  errorCount: number;
  duplicateCount: number;
  uvaCount: number;
  arandanosCount: number;
}

const KNOWN_TEMPLATE_SHEET_NAMES = new Set<string>([
  ...UNIFIED_TEMPLATE_SHEETS_UVA,
  ...UNIFIED_TEMPLATE_SHEETS_ARANDANOS,
  ...OFFICIAL_SEDES,
  'PISCO',
  'PISCU',
  'LA ESPERANZA',
]);

export function parseUserRequestBuffers(params: {
  buffers: Array<{ buffer: ArrayBuffer; fileName: string }>;
  catalog: CatalogProduct[];
  existingRequests: RequestLine[];
  lotePeriodo: string;
  sedes?: string[];
}): MultiFileRequestParseResult {
  const { buffers, catalog, existingRequests, lotePeriodo, sedes = [] } = params;
  const catByCode = new Map(catalog.map((c) => [normalizeCodeString(c.idProducto), c]));
  const catByName = new Map(catalog.map((c) => [c.dscProducto.trim().toUpperCase(), c]));
  const officialSedeSet = new Set([
    ...Array.from(KNOWN_TEMPLATE_SHEET_NAMES),
    ...sedes.map((s) => s.trim().toUpperCase()),
  ]);

  const existingSignatures = new Set(
    existingRequests.map((r) =>
      [
        r.archivoOrigen.toUpperCase(),
        r.sede.toUpperCase(),
        r.area.toUpperCase(),
        normalizeCodeString(r.codigo),
        r.responsable.toUpperCase(),
        r.lotePeriodo,
      ].join('||')
    )
  );
  const seenInBatch = new Set<string>();

  const rows: ParsedRequestPreviewRow[] = [];
  let rowSeq = 1;

  for (const item of buffers) {
    const wb = readWorkbookFromBuffer(item.buffer, item.fileName);
    const sheetNames = wb.SheetNames;

    // Detect if workbook follows unified multi-fundo template format (Uva + Pisco Arándanos)
    const sedeSheets = sheetNames.filter((name) => officialSedeSet.has(name.trim().toUpperCase()));
    const isMultiSedeTemplate = sedeSheets.length > 0;
    const sheetsToRead = isMultiSedeTemplate
      ? sedeSheets
      : sheetNames.filter((n) => !['INSTRUCCIONES', 'CATALOGO', 'MAESTROS'].includes(n.trim().toUpperCase()));

    for (const sheetName of sheetsToRead) {
      const ws = wb.Sheets[sheetName];
      if (!ws) continue;

      const range = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
      const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, {
        header: 1,
        defval: '',
        raw: true,
      });
      if (matrix.length === 0) continue;

      // Extract template header block C6:C8 and G6 directly by exact A1 cell reference
      // (immune to SheetJS !ref starting at B2 when Row 1 and Column A are empty spacers)
      let metaSolicitante = '';
      let metaGerencia = '';
      let metaArea = '';
      let metaFecha = `${lotePeriodo}-01`;

      if (isMultiSedeTemplate) {
        const readCellVal = (addr: string) => {
          const cell = ws[addr];
          return cell && cell.v !== undefined && cell.v !== null ? cell.v : '';
        };
        metaSolicitante = String(readCellVal('C6')).trim();
        metaGerencia = String(readCellVal('C7')).trim().toUpperCase();
        metaArea = String(readCellVal('C8')).trim();
        const rawG6 = readCellVal('G6');
        if (rawG6 !== '') {
          metaFecha = normalizeToIsoDate(rawG6, metaFecha);
        }
      }

      // Find header row (row 10 index 9 in official template, or scan first 20 rows)
      let headerRowIdx = -1;
      for (let r = 0; r < Math.min(matrix.length, 20); r++) {
        const line = (matrix[r] ?? []).map(normHeader);
        if (line.includes('PRODUCTO') && (line.includes('CANTIDAD') || line.includes('CODIGO'))) {
          headerRowIdx = r;
          break;
        }
      }
      if (headerRowIdx === -1) continue;

      const headers = (matrix[headerRowIdx] ?? []).map(normHeader);
      const colOf = (...candidates: string[]) =>
        headers.findIndex((h) => candidates.some((c) => h === c || h.includes(c)));

      const idxCod = colOf('CODIGO', 'IDPRODUCTO', 'COD PRODUCTO');
      const idxProd = colOf('PRODUCTO', 'DSC PRODUCTO', 'DESCRIPCION');
      const idxUm = colOf('U M', 'UM', 'UNIDAD', 'IDMEDIDA');
      const idxCant = colOf('CANTIDAD', 'CANT', 'QTY');
      const idxResp = colOf('RESPONSABLE', 'SOLICITANTE');
      const idxGer = colOf('GERENCIA');
      const idxArea = colOf('AREA');
      const idxSede = colOf('SEDE', 'FUNDO');
      const idxColor = colOf('COLOR');
      const idxFecha = colOf('FECHA');

      for (let r = headerRowIdx + 1; r < matrix.length; r++) {
        const line = matrix[r] ?? [];
        const rawCod = idxCod >= 0 ? normalizeCodeString(line[idxCod]) : '';
        const rawProd = idxProd >= 0 ? String(line[idxProd] ?? '').trim() : '';
        const rawCant = idxCant >= 0 ? line[idxCant] : '';

        // Skip completely empty rows
        if (!rawCod && !rawProd && (rawCant === '' || rawCant === null || rawCant === undefined)) {
          continue;
        }

        const catMatch =
          (rawCod ? catByCode.get(rawCod) : undefined) ??
          (rawProd ? catByName.get(rawProd.toUpperCase()) : undefined);

        const codigo = rawCod || catMatch?.idProducto || '';
        const producto = rawProd || catMatch?.dscProducto || '';
        const um = (idxUm >= 0 ? String(line[idxUm] ?? '').trim() : '') || catMatch?.idMedida || 'UND';
        const cantidad = parseNumericValue(rawCant);
        const responsable =
          (idxResp >= 0 ? String(line[idxResp] ?? '').trim() : '') || metaSolicitante || 'SIN ESPECIFICAR';
        const gerencia =
          (idxGer >= 0 ? String(line[idxGer] ?? '').trim().toUpperCase() : '') || metaGerencia;
        const area = (idxArea >= 0 ? String(line[idxArea] ?? '').trim() : '') || metaArea;
        const rawSedeCell = idxSede >= 0 ? String(line[idxSede] ?? '').trim() : '';
        const fallbackSede = isMultiSedeTemplate ? sheetName.trim() : 'PACKING';
        const normalizedSede = normalizeSedeForCrop(rawSedeCell || fallbackSede, isMultiSedeTemplate ? sheetName : '');

        const color = (idxColor >= 0 ? String(line[idxColor] ?? '').trim().toUpperCase() : '') || 'NO APLICA';
        const fechaSolicitud =
          idxFecha >= 0 && line[idxFecha]
            ? normalizeToIsoDate(line[idxFecha], metaFecha)
            : metaFecha;

        const errors: string[] = [];
        const warnings: string[] = [];

        if (!catMatch) {
          errors.push('Producto no encontrado en el catálogo maestro');
        }
        if (!cantidad || cantidad <= 0) {
          errors.push('Cantidad vacía o <= 0');
        }
        if (!gerencia) {
          warnings.push('Falta Gerencia');
        }
        if (!area) {
          errors.push('Falta Área');
        }
        if (normalizedSede.warning) {
          warnings.push(normalizedSede.warning);
        }

        let needsSedeDisambiguation: 'LA_ESPERANZA' | 'PISCO' | undefined;
        if (normalizedSede.warning) {
          needsSedeDisambiguation = normalizedSede.crop === 'ARANDANOS' ? 'PISCO' : 'LA_ESPERANZA';
        }

        const sig = [
          item.fileName.toUpperCase(),
          normalizedSede.sede.toUpperCase(),
          area.toUpperCase(),
          codigo,
          responsable.toUpperCase(),
          lotePeriodo,
        ].join('||');
        const isDuplicate = existingSignatures.has(sig) || seenInBatch.has(sig);
        if (isDuplicate) {
          warnings.push('Posible duplicado exacto detectado');
        }
        seenInBatch.add(sig);

        rows.push({
          tempId: `imp-${rowSeq++}`,
          archivoOrigen: item.fileName,
          hojaOrigen: sheetName,
          filaOrigen: range.s.r + r + 1,
          targetCrop: normalizedSede.crop,
          consumidorPreview: resolveSedeConsumer(normalizedSede.sede, normalizedSede.crop),
          needsSedeDisambiguation,
          codigo,
          producto,
          um,
          cantidad,
          responsable,
          gerencia,
          area,
          sede: normalizedSede.sede,
          color,
          fechaSolicitud,
          precioPresupuestadoPen: catMatch?.precioPresupuestadoPen ?? 0,
          errors,
          warnings,
          isDuplicate,
        });
      }
    }
  }

  return {
    rows,
    filesProcessed: buffers.length,
    validCount: rows.filter((r) => r.errors.length === 0).length,
    errorCount: rows.filter((r) => r.errors.length > 0).length,
    duplicateCount: rows.filter((r) => r.isDuplicate).length,
    uvaCount: rows.filter((r) => r.targetCrop === 'UVA').length,
    arandanosCount: rows.filter((r) => r.targetCrop === 'ARANDANOS').length,
  };
}

export async function parseUserRequestFiles(params: {
  files: File[];
  catalog: CatalogProduct[];
  existingRequests: RequestLine[];
  lotePeriodo: string;
  sedes: string[];
}): Promise<MultiFileRequestParseResult> {
  const buffers = await Promise.all(
    params.files.map(async (f) => ({ buffer: await f.arrayBuffer(), fileName: f.name }))
  );
  return parseUserRequestBuffers({
    buffers,
    catalog: params.catalog,
    existingRequests: params.existingRequests,
    lotePeriodo: params.lotePeriodo,
    sedes: params.sedes,
  });
}

export interface BdFormatoImportResult {
  catalog: CatalogProduct[];
  areas: AreaMaster[];
  gerencias: string[];
  catalogSheetFound: string | null;
  areasSheetFound: string | null;
  duplicatesRemoved: number;
}

/**
 * Absorbs BD FORMATO PARA SOLICITAR UTILES DE OFICIN.xlsx:
 * - Reads `Salidas de Almacen  rpt_salid` (IDPRODUCTO, DSC_PRODUCTO, IDMEDIDA, PRECIOMEX)
 *   applying TRIM() to IDMEDIDA & DSC_PRODUCTO, deduplicating by IDPRODUCTO, classifying prefix.
 * - Reads `AREAS` (GERENCIAS, AREAS), trimming, deduplicating, flagging typos/conflicts.
 */
export async function parseBdFormatoMasterFile(
  file: File,
  settings: AppSettings
): Promise<BdFormatoImportResult> {
  const buffer = await file.arrayBuffer();
  const wb = readWorkbookFromBuffer(buffer, file.name);

  // Locate catalog sheet
  const catalogSheetName =
    wb.SheetNames.find((n) => n.toLowerCase().includes('salidas') || n.toLowerCase().includes('rpt_salid')) ??
    wb.SheetNames.find((n) => n.toUpperCase() === 'CATALOGO') ??
    null;

  const areasSheetName =
    wb.SheetNames.find((n) => n.trim().toUpperCase() === 'AREAS') ??
    wb.SheetNames.find((n) => n.toUpperCase().includes('AREA')) ??
    null;

  const catalogMap = new Map<string, CatalogProduct>();
  let duplicatesRemoved = 0;

  if (catalogSheetName) {
    const ws = wb.Sheets[catalogSheetName];
    const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '', raw: true });
    for (const raw of rows) {
      const normalizedObj: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(raw)) {
        normalizedObj[normHeader(k)] = v;
      }
      const idProducto = normalizeCodeString(
        normalizedObj['IDPRODUCTO'] ?? normalizedObj['CODIGO'] ?? normalizedObj['COD PRODUCTO']
      );
      const dscProducto = String(
        normalizedObj['DSC PRODUCTO'] ?? normalizedObj['PRODUCTO'] ?? normalizedObj['DESCRIPCION'] ?? ''
      )
        .trim()
        .replace(/\s+/g, ' ');
      const idMedida = String(
        normalizedObj['IDMEDIDA'] ?? normalizedObj['U M'] ?? normalizedObj['UM'] ?? 'UND'
      ).trim();
      const precioMex = Number(
        parseNumericValue(
          normalizedObj['PRECIOMEX'] ?? normalizedObj['PRECIO'] ?? normalizedObj['PRECIO MEX'] ?? 0
        ).toFixed(4)
      );

      if (!idProducto || !dscProducto) continue;
      if (catalogMap.has(idProducto)) {
        duplicatesRemoved++;
        continue;
      }
      const currency = settings.precioMexDefaultCurrency;
      const precioPen =
        currency === 'USD'
          ? Number((precioMex * settings.tipoCambioUsdPen).toFixed(4))
          : Number(precioMex.toFixed(4));

      catalogMap.set(idProducto, {
        idProducto,
        dscProducto,
        idMedida: idMedida || 'UND',
        precioMex,
        precioMexCurrency: currency,
        precioPresupuestadoPen: precioPen,
        familia: classifyProductFamily(idProducto),
        activo: true,
        pendienteRevisionCatalogo: false,
        origenCatalogo: 'MAESTRO',
      });
    }
  }

  let areas: AreaMaster[] = [];
  const gerenciasSet = new Set<string>();
  if (areasSheetName) {
    const ws = wb.Sheets[areasSheetName];
    const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '', raw: true });
    const rawAreas: Array<{ area: string; gerencia: string }> = [];
    for (const raw of rows) {
      const normalizedObj: Record<string, unknown> = {};
      for (const [k, v] of Object.entries(raw)) {
        normalizedObj[normHeader(k)] = v;
      }
      const ger = String(normalizedObj['GERENCIAS'] ?? normalizedObj['GERENCIA'] ?? '').trim().toUpperCase();
      const ar = String(normalizedObj['AREAS'] ?? normalizedObj['AREA'] ?? '').trim();
      if (ger) gerenciasSet.add(ger);
      if (ar) rawAreas.push({ area: ar, gerencia: ger });
    }
    areas = cleanAreasImport(rawAreas);
  }

  return {
    catalog: Array.from(catalogMap.values()),
    areas,
    gerencias: Array.from(gerenciasSet).sort(),
    catalogSheetFound: catalogSheetName,
    areasSheetFound: areasSheetName,
    duplicatesRemoved,
  };
}

function extractRowsSmartForReport(ws: XLSX.WorkSheet): Record<string, unknown>[] {
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '', raw: true });
  if (matrix.length === 0) return [];

  const tokens = [
    'CODIGO',
    'IDPRODUCTO',
    'COD PRODUCTO',
    'CODIGO PRODUCTO',
    'PRODUCTO',
    'DESCRIPCION',
    'CANTIDAD',
    'CANT',
    'PRECIO',
    'P UNITARIO',
    'P UNIT',
    'CONSUMIDOR',
    'COD CONSUMIDOR',
    'NRO OC',
    'ORDEN',
    'PROVEEDOR',
    'NRO RQ',
    'REQUERIMIENTO',
    'FECHA',
  ];

  let bestIdx = 0;
  let bestScore = -1;
  for (let i = 0; i < Math.min(matrix.length, 15); i++) {
    const row = matrix[i];
    if (!Array.isArray(row)) continue;
    const normCells = row.map(normHeader).filter(Boolean);
    if (normCells.length < 2) continue;
    let score = 0;
    for (const c of normCells) {
      if (tokens.some((t) => c === t || c.includes(t))) score += 2;
    }
    if (score > bestScore) {
      bestScore = score;
      bestIdx = i;
    }
  }

  const rawHeaders = (matrix[bestIdx] ?? []).map((cell, idx) => {
    const clean = String(cell ?? '').trim();
    return clean || `COL_${idx}`;
  });
  const rows: Record<string, unknown>[] = [];
  for (let r = bestIdx + 1; r < matrix.length; r++) {
    const line = matrix[r];
    if (!Array.isArray(line)) continue;
    if (!line.some((v) => String(v ?? '').trim() !== '')) continue;
    const obj: Record<string, unknown> = {};
    for (let c = 0; c < rawHeaders.length; c++) {
      obj[rawHeaders[c]] = line[c] ?? '';
    }
    rows.push(obj);
  }
  return rows;
}

/**
 * Inspects headers from an uploaded OC or Real Stock file to assist the column mapping wizard.
 */
export async function extractSheetHeadersAndSample(
  file: File
): Promise<{ headers: string[]; sampleRows: Record<string, unknown>[]; sheetName: string }> {
  const buffer = await file.arrayBuffer();
  const wb = readWorkbookFromBuffer(buffer, file.name);
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = extractRowsSmartForReport(ws);
  const headers = rows.length > 0 ? Object.keys(rows[0]).filter((h) => !h.startsWith('COL_')) : [];
  return { headers, sampleRows: rows.slice(0, 5), sheetName };
}

function getMappedCell(row: Record<string, unknown>, targetColumnName: string, fallbacks: string[] = []): unknown {
  const tryLookup = (name: string): { found: boolean; val: unknown } => {
    if (!name) return { found: false, val: '' };
    if (name in row && String(row[name] ?? '').trim() !== '') return { found: true, val: row[name] };
    const targetNorm = normHeader(name);
    for (const [k, v] of Object.entries(row)) {
      if (normHeader(k) === targetNorm && String(v ?? '').trim() !== '') return { found: true, val: v };
    }
    return { found: false, val: '' };
  };

  const primary = tryLookup(targetColumnName);
  if (primary.found) return primary.val;
  for (const fb of fallbacks) {
    const hit = tryLookup(fb);
    if (hit.found) return hit.val;
  }
  return '';
}

export function parseOcBufferWithMapping(params: {
  buffer: ArrayBuffer;
  fileName: string;
  fileId: string;
  mapping: OcColumnMapping;
  settings: AppSettings;
}): PurchaseOrderLine[] {
  const { buffer, fileName, fileId, mapping, settings } = params;
  const wb = readWorkbookFromBuffer(buffer, fileName);
  const lines: PurchaseOrderLine[] = [];
  let idx = 1;

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const rows = extractRowsSmartForReport(ws);
    for (const row of rows) {
      const codigoProducto = normalizeCodeString(
        getMappedCell(row, mapping.codigoProducto, ['CODIGO_PRODUCTO', 'IDPRODUCTO', 'COD.PRODUCTO', 'COD PRODUCTO', 'CODIGO'])
      );
      const cantidad = parseNumericValue(
        getMappedCell(row, mapping.cantidad, ['CANTIDAD', 'CANT', 'QTY'])
      );
      const precioOrig = Number(
        parseNumericValue(
          getMappedCell(row, mapping.precioUnitario, [
            'PRECIO_UNITARIO',
            'P.UNITARIO',
            'P UNITARIO',
            'PRECIO UNITARIO',
            'P.UNIT',
            'P UNIT',
            'PRECIO_UNIT',
            'PRECIO',
            'COSTO UNITARIO',
          ])
        ).toFixed(4)
      );
      if (!codigoProducto || (cantidad <= 0 && precioOrig <= 0)) continue;

      const nroOc = String(
        getMappedCell(row, mapping.nroOc, ['NRO_OC', 'NRO OC', 'OC', 'ORDEN DE COMPRA', 'NUMERO OC', 'DOCUMENTO']) ||
          fileName.replace(/\.[^.]+$/, '')
      ).trim();
      const fechaOc = normalizeToIsoDate(
        getMappedCell(row, mapping.fechaOc, ['FECHA_OC', 'FECHA OC', 'FECHA', 'FECHA EMISION'])
      );
      const proveedor = String(
        getMappedCell(row, mapping.proveedor, ['PROVEEDOR', 'RAZON SOCIAL', 'PROV']) || 'PROVEEDOR SIN ESPECIFICAR'
      ).trim();
      const descripcion = String(
        getMappedCell(row, mapping.descripcion, ['DESCRIPCION', 'DSC_PRODUCTO', 'DSC PRODUCTO', 'PRODUCTO', 'ARTICULO']) || ''
      ).trim();
      const um = String(
        getMappedCell(row, mapping.um, ['UM', 'U.M.', 'U M', 'IDMEDIDA', 'UNIDAD']) || 'UND'
      )
        .trim()
        .toUpperCase() || 'UND';

      const rawMoneda = String(
        getMappedCell(row, mapping.moneda, ['MONEDA', 'DIVISA', 'MON']) || 'PEN'
      )
        .trim()
        .toUpperCase();
      const moneda: CurrencyCode =
        rawMoneda.includes('USD') || rawMoneda.includes('DOL') || rawMoneda === '$' || rawMoneda === 'US$' ? 'USD' : 'PEN';

      const rawIgv = String(
        getMappedCell(row, mapping.igvIncluido, ['IGV_INCLUIDO', 'IGV INCLUIDO', 'CON IGV', 'INCLUYE IGV', 'IGV']) || 'NO'
      )
        .trim()
        .toUpperCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');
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
        getMappedCell(row, mapping.codConsumidor, ['COD_CONSUMIDOR', 'COD.CONSUMIDOR', 'COD CONSUMIDOR', 'CONSUMIDOR', 'CENTRO COSTO'])
      );
      const area = String(
        getMappedCell(row, mapping.area, ['AREA', 'DEPARTAMENTO']) || ''
      )
        .trim()
        .toUpperCase();

      lines.push({
        id: `${fileId}-line-${idx++}`,
        fileId,
        archivoOrigen: fileName,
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
      });
    }
  }
  return lines;
}

export async function parseOcFileWithMapping(params: {
  file: File;
  fileId: string;
  mapping: OcColumnMapping;
  settings: AppSettings;
}): Promise<PurchaseOrderLine[]> {
  const buffer = await params.file.arrayBuffer();
  if (params.file.name.toLowerCase().endsWith('.pdf')) {
    const parsedPdf = await parseNisiraOcPdfBuffer({
      buffer,
      fileName: params.file.name,
      relativePath: params.file.name,
      fileId: params.fileId,
      settings: params.settings,
    });
    return [...parsedPdf.uvaLines, ...parsedPdf.arandanosLines];
  }
  return parseOcBufferWithMapping({
    buffer,
    fileName: params.file.name,
    fileId: params.fileId,
    mapping: params.mapping,
    settings: params.settings,
  });
}

/**
 * Parses an RQ (Requerimiento) or Real Warehouse Stock spreadsheet strictly as quantity movements
 * (retiro / consumo / recepción). Any price columns in RQ files are intentionally ignored —
 * prices come exclusively from OC.
 */
export function parseRealStockBufferWithMapping(params: {
  buffer: ArrayBuffer;
  fileName: string;
  mapping: RealStockColumnMapping;
  tipoMovimiento?: 'RQ_RETIRO' | 'REAL_ALMACEN';
}): RealStockEntry[] {
  const { buffer, fileName, mapping, tipoMovimiento } = params;
  const wb = readWorkbookFromBuffer(buffer, fileName);
  const entries: RealStockEntry[] = [];
  const now = new Date().toISOString();
  const isRqFilename = /(?:^|[^a-z])rq(?:[^a-z]|$)|requerimiento/i.test(fileName);
  let idx = 1;

  for (const sheetName of wb.SheetNames) {
    const ws = wb.Sheets[sheetName];
    if (!ws) continue;
    const rows = extractRowsSmartForReport(ws);
    for (const row of rows) {
      const codigoProducto = normalizeCodeString(
        getMappedCell(row, mapping.codigoProducto, ['CODIGO_PRODUCTO', 'IDPRODUCTO', 'COD.PRODUCTO', 'COD PRODUCTO', 'CODIGO'])
      );
      const cantidadReal = parseNumericValue(
        getMappedCell(row, mapping.cantidadReal, ['CANTIDAD_REAL', 'CANTIDAD', 'CANT', 'RETIRO', 'CONSUMO', 'SALIDA', 'QTY'])
      );
      if (!codigoProducto || cantidadReal <= 0) continue;
      const descripcion = String(
        getMappedCell(row, mapping.descripcion, ['DESCRIPCION', 'DSC_PRODUCTO', 'DSC PRODUCTO', 'PRODUCTO']) || ''
      ).trim();
      const fecha = normalizeToIsoDate(
        getMappedCell(row, mapping.fecha, ['FECHA', 'FECHA_RQ', 'FECHA RQ', 'PARA FECHA', 'FECHA EMISION'])
      );
      const sede = String(
        getMappedCell(row, mapping.sede, ['SEDE', 'ALMACEN', 'FUNDO']) || ''
      )
        .trim()
        .toUpperCase();
      const codConsumidor = normalizeConsumerCode(
        getMappedCell(row, mapping.codConsumidor ?? '', ['COD_CONSUMIDOR', 'COD.CONSUMIDOR', 'COD CONSUMIDOR', 'CONSUMIDOR', 'CENTRO COSTO'])
      );
      const nroRq = String(
        getMappedCell(row, mapping.nroRq ?? '', ['NRO_RQ', 'NRO RQ', 'RQ', 'REQUERIMIENTO', 'DOCUMENTO']) || ''
      ).trim();

      entries.push({
        id: `real-${Date.now()}-${idx++}`,
        codigoProducto,
        descripcion,
        cantidadReal,
        fecha,
        sede: sede || undefined,
        codConsumidor: codConsumidor || undefined,
        nroRq: nroRq || undefined,
        tipoMovimiento: tipoMovimiento ?? (nroRq || isRqFilename ? 'RQ_RETIRO' : 'REAL_ALMACEN'),
        archivoOrigen: fileName,
        importedAt: now,
      });
    }
  }
  return entries;
}

export async function parseRealStockFileWithMapping(params: {
  file: File;
  mapping: RealStockColumnMapping;
  tipoMovimiento?: 'RQ_RETIRO' | 'REAL_ALMACEN';
}): Promise<RealStockEntry[]> {
  const buffer = await params.file.arrayBuffer();
  return parseRealStockBufferWithMapping({
    buffer,
    fileName: params.file.name,
    mapping: params.mapping,
    tipoMovimiento: params.tipoMovimiento,
  });
}

export async function parseBudgetsFile(
  file: File,
  defaultPeriodo: string,
  exchangeRate = 3.75
): Promise<AreaBudget[]> {
  const buffer = await file.arrayBuffer();
  const wb = readWorkbookFromBuffer(buffer, file.name);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '', raw: true });
  const budgets: AreaBudget[] = [];
  const tc = exchangeRate > 0 ? exchangeRate : 3.75;
  let idx = 1;

  for (const raw of rows) {
    const obj: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(raw)) {
      obj[normHeader(k)] = v;
    }
    const area = String(obj['AREA'] ?? obj['ETIQUETAS DE FILA'] ?? '').trim();
    if (!area || area.toLowerCase() === 'total general') continue;

    const rawUsd =
      obj['SUMA DE US'] ?? obj['PRESUPUESTO USD'] ?? obj['USD'] ?? obj['MONTO USD'] ?? obj['DOLARES'];
    const rawPen =
      obj['PRESUPUESTO PEN'] ?? obj['PRESUPUESTO S'] ?? obj['PEN'] ?? obj['SOLES'] ?? obj['PRESUPUESTO'] ?? obj['MONTO'];

    const hasUsd = rawUsd !== undefined && String(rawUsd).trim() !== '';
    const usdVal = hasUsd ? parseNumericValue(rawUsd) : 0;
    const penVal = hasUsd ? Number((usdVal * tc).toFixed(2)) : parseNumericValue(rawPen ?? 0);

    if (penVal < 0) continue;

    const sede = String(obj['SEDE'] ?? '*').trim().toUpperCase() || '*';
    const gerencia = String(obj['GERENCIA'] ?? '').trim().toUpperCase();
    const rawPeriodo = String(obj['PERIODO'] ?? obj['CAMPANA'] ?? defaultPeriodo).trim() || defaultPeriodo;
    const periodo = normalizeCampaignCode(rawPeriodo);
    const tipoPeriodo = detectPeriodoTipo(periodo);

    budgets.push({
      id: `bud-imp-${Date.now()}-${idx++}`,
      periodo,
      tipoPeriodo,
      sede,
      gerencia,
      area,
      presupuestoUsd: hasUsd ? Number(usdVal.toFixed(2)) : undefined,
      presupuestoPen: Number(penVal.toFixed(2)),
    });
  }
  return budgets;
}

/**
 * Parses an Excel or CSV file containing a product list into BulkProductCandidate rows
 * for previewing and bulk-importing into the Catalog Master.
 */
export async function parseBulkCatalogFile(
  file: File,
  defaultCurrency: CurrencyCode,
  exchangeRate: number
): Promise<Array<{
  rowNum: number;
  idProducto: string;
  dscProducto: string;
  idMedida: string;
  precioMex: number;
  precioMexCurrency: CurrencyCode;
  precioPresupuestadoPen: number;
  familia: ReturnType<typeof classifyProductFamily>;
  error?: string;
}>> {
  const buffer = await file.arrayBuffer();
  const wb = readWorkbookFromBuffer(buffer, file.name);
  const sheetName =
    wb.SheetNames.find((n) => n.toLowerCase().includes('salidas') || n.toLowerCase().includes('rpt_salid')) ??
    wb.SheetNames.find((n) => n.toUpperCase().includes('CATALOG')) ??
    wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: '', raw: true });
  const tc = exchangeRate > 0 ? exchangeRate : 3.75;
  const seen = new Set<string>();

  return rows.map((raw, idx) => {
    const obj: Record<string, unknown> = {};
    for (const [k, v] of Object.entries(raw)) {
      obj[normHeader(k)] = v;
    }
    const idProducto = normalizeCodeString(
      obj['IDPRODUCTO'] ?? obj['CODIGO'] ?? obj['COD PRODUCTO'] ?? obj['CODIGO PRODUCTO'] ?? ''
    );
    const dscProducto = String(
      obj['DSC PRODUCTO'] ?? obj['PRODUCTO'] ?? obj['DESCRIPCION'] ?? obj['NOMBRE'] ?? ''
    )
      .trim()
      .replace(/\s+/g, ' ');
    const idMedida = String(obj['IDMEDIDA'] ?? obj['U M'] ?? obj['UM'] ?? obj['UNIDAD'] ?? 'UND')
      .trim()
      .toUpperCase() || 'UND';
    const precioMex = Number(
      parseNumericValue(
        obj['PRECIOMEX'] ?? obj['PRECIO'] ?? obj['PRECIO UNITARIO'] ?? obj['PRECIO PRESUPUESTADO PEN'] ?? 0
      ).toFixed(4)
    );
    const rawCur = String(obj['MONEDA'] ?? obj['MONEDA MEX'] ?? '').trim().toUpperCase();
    const precioMexCurrency: CurrencyCode =
      rawCur === 'PEN' || rawCur === 'S/' ? 'PEN' : rawCur === 'USD' || rawCur === '$' ? 'USD' : defaultCurrency;
    const precioPresupuestadoPen =
      precioMexCurrency === 'USD' ? Number((precioMex * tc).toFixed(4)) : Number(precioMex.toFixed(4));

    let error: string | undefined;
    if (!idProducto) error = 'Falta código de producto';
    else if (!dscProducto) error = 'Falta descripción';
    else if (seen.has(idProducto)) error = 'Código duplicado dentro del archivo';
    if (idProducto) seen.add(idProducto);

    return {
      rowNum: idx + 2,
      idProducto,
      dscProducto,
      idMedida,
      precioMex,
      precioMexCurrency,
      precioPresupuestadoPen,
      familia: classifyProductFamily(idProducto),
      error,
    };
  });
}
