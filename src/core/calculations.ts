import {
  AppSettings,
  AreaBudget,
  AreaMaster,
  CatalogProduct,
  CropId,
  CurrencyCode,
  NisiraDateFormat,
  NisiraEquivalence,
  OcPriceRule,
  OFFICIAL_CONSUMERS_ARANDANOS,
  OFFICIAL_CONSUMERS_UVA,
  OrderType,
  ProductFamily,
  PurchaseOrderLine,
  RealStockEntry,
  RequestLine,
  RequestLineStatus,
} from './types';

export function classifyOrderTypeFromFolder(folderOrLabel?: string): OrderType {
  if (!folderOrLabel) return 'REGULAR';
  const norm = cleanUpperAscii(folderOrLabel);
  if (norm.includes('EXCEPCI') || norm.includes('EXTRA')) {
    return 'EXCEPCION';
  }
  return 'REGULAR';
}

function cleanUpperAscii(value: string): string {
  return value
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ');
}

/**
 * Determines which crop a row belongs to based on its sede and/or Excel sheet name.
 * Pisco (Pisco Campo / Pisco Packing / Piscu) is the ONLY fundo belonging to Arándanos.
 * All other fundos belong to Uva.
 */
export function detectCropFromSedeOrSheet(sede: string, sheetName = ''): CropId {
  const s = cleanUpperAscii(sede);
  const sh = cleanUpperAscii(sheetName);
  if (s.startsWith('PISCO') || s.startsWith('PISCU') || sh.startsWith('PISCO') || sh.startsWith('PISCU')) {
    return 'ARANDANOS';
  }
  return 'UVA';
}

/**
 * Normalizes a raw sede value (and optional source sheet) to an official operational sede name,
 * routing Pisco -> ARANDANOS (differentiating PISCO CAMPO vs PISCO PACKING) and all others -> UVA
 * (differentiating LA ESPERANZA 1, 2, 3, PACKING, ADM, etc.).
 */
export function normalizeSedeForCrop(
  rawSede: string,
  sheetName = ''
): { sede: string; crop: CropId; warning?: string } {
  const s = cleanUpperAscii(rawSede);
  const sh = cleanUpperAscii(sheetName);
  const crop = detectCropFromSedeOrSheet(s, sh);

  if (crop === 'ARANDANOS') {
    if (s.includes('PACKING') || s.includes('PLANTA') || s === 'ADMIN_PL') {
      return { sede: 'PISCU PACKING', crop: 'ARANDANOS' };
    }
    if (s.includes('CAMPO') || s === 'ADMIN_CP') {
      return { sede: 'PISCU CAMPO', crop: 'ARANDANOS' };
    }
    return {
      sede: 'PISCU CAMPO',
      crop: 'ARANDANOS',
      warning: 'Sede Piscu/Pisco sin distinguir Campo/Packing (asignado PISCU CAMPO; cambie a PISCU PACKING si corresponde)',
    };
  }

  // UVA normalization
  const base = s || sh;
  if (base === 'LA ESPERANZA 1' || base === 'LA ESPERANZA1' || base === 'ESPERANZA 1') {
    return { sede: 'LA ESPERANZA 1', crop: 'UVA' };
  }
  if (base === 'LA ESPERANZA 2' || base === 'LA ESPERANZA2' || base === 'ESPERANZA 2') {
    return { sede: 'LA ESPERANZA 2', crop: 'UVA' };
  }
  if (base === 'LA ESPERANZA 3' || base === 'LA ESPERANZA3' || base === 'ESPERANZA 3') {
    return { sede: 'LA ESPERANZA 3', crop: 'UVA' };
  }
  if (base === 'LA ESPERANZA' || base === 'ESPERANZA') {
    return {
      sede: 'LA ESPERANZA 1',
      crop: 'UVA',
      warning: 'Falta especificar LA ESPERANZA 1, 2 o 3 en columna SEDE (asignado LA ESPERANZA 1 por defecto)',
    };
  }
  if (base === 'ADM' || base === 'ADMINISTRACION' || base === 'OFICINA ADM' || base === 'ADMIN') {
    return { sede: 'ADM', crop: 'UVA' };
  }
  if (base === 'PACKING' || base === 'PLANTA') {
    return { sede: 'PACKING', crop: 'UVA' };
  }
  if (base === 'CASUARINAS' || base === 'LAS CASUARINAS') {
    return { sede: 'CASUARINAS', crop: 'UVA' };
  }
  if (base === 'CHALLAPAMPA') return { sede: 'CHALLAPAMPA', crop: 'UVA' };
  if (base === 'EL ARENAL' || base === 'ARENAL') return { sede: 'EL ARENAL', crop: 'UVA' };
  if (base === 'LOS LAURELES' || base === 'LAURELES') return { sede: 'LOS LAURELES', crop: 'UVA' };
  if (base === 'MILAGRITOS') return { sede: 'MILAGRITOS', crop: 'UVA' };

  return { sede: base || 'PACKING', crop: 'UVA' };
}

/**
 * Resolves the official NISIRA Cod.Consumidor for a given sede & crop.
 * Every fundo has its own consumer code regardless of which Area places the order there.
 */
export function resolveSedeConsumer(sede: string, crop?: CropId): string {
  const norm = normalizeSedeForCrop(sede);
  const resolvedCrop = crop ?? norm.crop;
  if (resolvedCrop === 'ARANDANOS') {
    return OFFICIAL_CONSUMERS_ARANDANOS[norm.sede] ?? '';
  }
  return OFFICIAL_CONSUMERS_UVA[norm.sede] ?? '';
}

export function resolveEquivalenceForRequest(
  equivalences: NisiraEquivalence[],
  sede: string,
  area: string
): NisiraEquivalence | undefined {
  const normSede = cleanUpperAscii(sede);
  const normArea = cleanUpperAscii(area);
  // 1. Exact SEDE + AREA override
  const exact = equivalences.find(
    (e) => cleanUpperAscii(e.sede) === normSede && cleanUpperAscii(e.area) === normArea
  );
  if (exact) return exact;
  // 2. Wildcard SEDE + '*' rule (applies to every area placed in that fundo)
  const bySedeWildcard = equivalences.find(
    (e) => cleanUpperAscii(e.sede) === normSede && (e.area.trim() === '*' || cleanUpperAscii(e.area) === 'TODAS')
  );
  if (bySedeWildcard) return bySedeWildcard;
  // 3. Official built-in sede consumer fallback
  const fallbackConsumer = resolveSedeConsumer(sede);
  if (fallbackConsumer) {
    return {
      id: `fallback-${normSede}`,
      sede: normSede,
      area: '*',
      codConsumidorRq: fallbackConsumer,
      actividadRq: '502',
      codConsumidorCompra: fallbackConsumer,
      partidaPresupuestal: '2026270000000097',
      codActividadCompra: '502',
      codLabor: '',
      codProyecto: '',
      observacionesCompra: 'NO',
    };
  }
  return undefined;
}

/**
 * Normalizes 12-digit IDPRODUCTO or 16-digit Partida Presupuestal strictly as string.
 * Prevents scientific notation or trailing '.0' from Excel numeric cells.
 */
export function normalizeCodeString(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  if (typeof raw === 'number') {
    if (!Number.isFinite(raw)) return '';
    return Math.trunc(raw).toLocaleString('fullwide', { useGrouping: false });
  }
  const str = String(raw).trim();
  if (!str) return '';
  // Handle Excel scientific notation like "2.52404E+11" if passed as text
  if (/^[+-]?\d+(\.\d+)?[eE][+-]?\d+$/.test(str)) {
    const num = Number(str);
    if (Number.isFinite(num)) {
      return Math.trunc(num).toLocaleString('fullwide', { useGrouping: false });
    }
  }
  // Remove accidental trailing ".0" or ".00" on integer codes
  return str.replace(/\.0+$/, '').replace(/\s+/g, '');
}

export function classifyProductFamily(idProducto: string): ProductFamily {
  const clean = normalizeCodeString(idProducto);
  if (clean.startsWith('2524041')) return 'UTILES_OFICINA';
  if (clean.startsWith('2524043')) return 'LIMPIEZA_COMPUTO';
  return 'OTROS';
}

/**
 * Normalizes a NISIRA consumer code by trimming, removing diacritics, uppercasing,
 * and unifying whitespace / separators (spaces, hyphens, slashes, multiple underscores) into single `_`.
 * Example: "ADMIN CP CH" / "ADMIN CP_CH" / " admin  cp-ch " -> "ADMIN_CP_CH"
 */
export function normalizeConsumerCode(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  return String(raw)
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[\s\-/.]+/g, '_')
    .replace(/_+/g, '_')
    .replace(/^_+|_+$/g, '');
}

/**
 * Parses numeric values from Excel/CSV/ERP strings, preserving up to full floating precision (4+ decimals)
 * and resolving ambiguous thousands separators such as "1.207.83" -> 1207.83, "1.207.8355" -> 1207.8355,
 * "1,207.83" -> 1207.83, "1.207,83" -> 1207.83.
 */
export function parseNumericValue(raw: unknown): number {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
  if (raw === null || raw === undefined) return 0;
  let str = String(raw).trim();
  if (!str) return 0;
  // Strip currency prefixes/symbols and internal spaces
  str = str
    .replace(/US\$/gi, '')
    .replace(/S\/\.?/gi, '')
    .replace(/\b(PEN|USD)\b/gi, '')
    .replace(/\$/g, '')
    .replace(/\s+/g, '');
  if (!str) return 0;

  // Handle accounting parentheses like (120.50)
  let negative = false;
  if (str.startsWith('(') && str.endsWith(')')) {
    negative = true;
    str = str.slice(1, -1);
  } else if (str.startsWith('-')) {
    negative = true;
    str = str.slice(1);
  } else if (str.startsWith('+')) {
    str = str.slice(1);
  }

  const hasComma = str.includes(',');
  const hasDot = str.includes('.');

  if (hasComma && hasDot) {
    // Whichever appears last is the decimal separator
    if (str.lastIndexOf(',') > str.lastIndexOf('.')) {
      str = str.replace(/\./g, '').replace(/,/g, '.');
    } else {
      str = str.replace(/,/g, '');
    }
  } else if (hasDot) {
    const parts = str.split('.');
    if (parts.length > 2) {
      // Multiple dots: e.g. "1.207.83" -> 1207.83, "1.207.8355" -> 1207.8355, "1.200.500" -> 1200500
      const last = parts[parts.length - 1];
      const allMidThree = parts.slice(1, -1).every((p) => p.length === 3);
      if (allMidThree && last.length === 3) {
        str = parts.join('');
      } else {
        str = `${parts.slice(0, -1).join('')}.${last}`;
      }
    }
  } else if (hasComma) {
    const parts = str.split(',');
    if (parts.length > 2) {
      const last = parts[parts.length - 1];
      const allMidThree = parts.slice(1, -1).every((p) => p.length === 3);
      if (allMidThree && last.length === 3) {
        str = parts.join('');
      } else {
        str = `${parts.slice(0, -1).join('')}.${last}`;
      }
    } else {
      str = str.replace(',', '.');
    }
  }

  const parsed = Number(str);
  if (!Number.isFinite(parsed)) return 0;
  return negative ? -parsed : parsed;
}

export function formatPen(value: number): string {
  const safe = Number.isFinite(value) ? value : 0;
  const sign = safe < 0 ? '-' : '';
  const absFormatted = Math.abs(safe).toLocaleString('es-PE', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
  return `${sign}S/ ${absFormatted}`;
}

export function formatUsd(value: number): string {
  const safe = Number.isFinite(value) ? value : 0;
  const sign = safe < 0 ? '-' : '';
  const absFormatted = Math.abs(safe).toLocaleString('es-PE', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });
  return `${sign}$ ${absFormatted}`;
}

/**
 * Formats a unit price in PEN preserving 2 to 4 decimal places (e.g. S/ 0.1234, S/ 1,207.83).
 */
export function formatUnitPricePen(value: number): string {
  const safe = Number.isFinite(value) ? value : 0;
  const sign = safe < 0 ? '-' : '';
  const absFormatted = Math.abs(safe).toLocaleString('es-PE', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 4,
  });
  return `${sign}S/ ${absFormatted}`;
}

/**
 * Formats a unit price in USD preserving 2 to 4 decimal places (e.g. $ 0.1234, $ 1,207.83).
 */
export function formatUnitPriceUsd(value: number): string {
  const safe = Number.isFinite(value) ? value : 0;
  const sign = safe < 0 ? '-' : '';
  const absFormatted = Math.abs(safe).toLocaleString('es-PE', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 4,
  });
  return `${sign}$ ${absFormatted}`;
}

export function formatNumber(value: number, decimals = 0): string {
  const safe = Number.isFinite(value) ? value : 0;
  return safe.toLocaleString('es-PE', {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
}

/**
 * Formats an ISO YYYY-MM-DD date string to DD/MM/YYYY for Peruvian screen display.
 */
export function formatDatePe(isoDate: string | undefined | null): string {
  if (!isoDate) return '—';
  const clean = isoDate.slice(0, 10);
  const parts = clean.split('-');
  if (parts.length !== 3) return isoDate;
  return `${parts[2]}/${parts[1]}/${parts[0]}`;
}

/**
 * Formats YYYY-MM-DD for NISIRA upload sheets.
 */
export function formatNisiraDate(isoDate: string, format: NisiraDateFormat): string {
  const clean = isoDate.slice(0, 10);
  const parts = clean.split('-');
  if (parts.length !== 3) return clean;
  const [yyyy, mm, dd] = parts;
  if (format === 'DD/MM/YYYY') return `${dd}/${mm}/${yyyy}`;
  if (format === 'MM-DD-YY') return `${mm}-${dd}-${yyyy.slice(-2)}`;
  return `${yyyy}-${mm}-${dd}`;
}

/**
 * Attempts to normalize various Excel/CSV date representations into YYYY-MM-DD.
 */
export function normalizeToIsoDate(raw: unknown, fallbackIso?: string): string {
  const fallback = fallbackIso ?? new Date().toISOString().slice(0, 10);
  if (raw === null || raw === undefined || raw === '') return fallback;

  if (raw instanceof Date && !Number.isNaN(raw.getTime())) {
    const y = raw.getFullYear();
    const m = String(raw.getMonth() + 1).padStart(2, '0');
    const d = String(raw.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  // Excel serial date number
  if (typeof raw === 'number' && raw > 20000 && raw < 90000) {
    const utcDays = Math.floor(raw - 25569);
    const date = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(date.getTime())) {
      return date.toISOString().slice(0, 10);
    }
  }

  const str = String(raw).trim();
  // YYYY-MM-DD
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
    return str.slice(0, 10);
  }
  // DD/MM/YYYY or DD-MM-YYYY
  const dmy = str.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
  if (dmy) {
    const dd = dmy[1].padStart(2, '0');
    const mm = dmy[2].padStart(2, '0');
    const yy = dmy[3].length === 2 ? `20${dmy[3]}` : dmy[3];
    return `${yy}-${mm}-${dd}`;
  }

  return fallback;
}

/**
 * Converts a unit price from USD or PEN into normalized PEN according to IGV policy.
 */
export function normalizeUnitPricePen(params: {
  unitPrice: number;
  currency: CurrencyCode;
  exchangeRate: number;
  igvIncluded: boolean;
  targetWithIgv: boolean;
  igvPct: number;
}): number {
  const { unitPrice, currency, exchangeRate, igvIncluded, targetWithIgv, igvPct } = params;
  if (!Number.isFinite(unitPrice) || unitPrice < 0) return 0;
  const tc = exchangeRate > 0 ? exchangeRate : 3.75;
  const igvFactor = 1 + (igvPct > 0 ? igvPct : 18) / 100;

  let pricePen = currency === 'USD' ? unitPrice * tc : unitPrice;
  if (igvIncluded && !targetWithIgv) {
    pricePen = pricePen / igvFactor;
  } else if (!igvIncluded && targetWithIgv) {
    pricePen = pricePen * igvFactor;
  }
  return Number(pricePen.toFixed(4));
}

/**
 * Re-normalizes all OC lines in PEN according to current TC and IGV 18% settings,
 * preserving up to 4 decimal places on unit prices.
 */
export function renormalizeOcLines(params: {
  ocLines: PurchaseOrderLine[];
  settings: Pick<AppSettings, 'tipoCambioUsdPen' | 'normalizarConIgv' | 'igvPct'>;
}): PurchaseOrderLine[] {
  const { ocLines, settings } = params;
  return ocLines.map((line) => ({
    ...line,
    codConsumidor: line.codConsumidor ? normalizeConsumerCode(line.codConsumidor) || undefined : undefined,
    precioUnitarioOriginal: Number(line.precioUnitarioOriginal.toFixed(4)),
    precioUnitarioPen: normalizeUnitPricePen({
      unitPrice: line.precioUnitarioOriginal,
      currency: line.moneda,
      exchangeRate: settings.tipoCambioUsdPen,
      igvIncluded: line.igvIncluido,
      targetWithIgv: settings.normalizarConIgv,
      igvPct: settings.igvPct,
    }),
    tipoCambioUsado: settings.tipoCambioUsdPen,
  }));
}

/**
 * Ensures every product code present in absorbed OC lines exists in the Catalog.
 * Unknown codes are NEVER discarded — they are automatically created with
 * `pendienteRevisionCatalogo: true` and `origenCatalogo: 'OC_AUTO'` so the user
 * can review and approve them in Maestros -> Catálogo.
 */
export function ensureOcProductsInCatalog(params: {
  catalog: CatalogProduct[];
  ocLines: PurchaseOrderLine[];
}): { updatedCatalog: CatalogProduct[]; createdProducts: CatalogProduct[] } {
  const { catalog, ocLines } = params;
  const existingCodes = new Set(catalog.map((c) => normalizeCodeString(c.idProducto)));
  const latestByUnknownCode = new Map<string, PurchaseOrderLine>();

  for (const line of ocLines) {
    const code = normalizeCodeString(line.codigoProducto);
    if (!code || existingCodes.has(code)) continue;
    const prev = latestByUnknownCode.get(code);
    if (!prev) {
      latestByUnknownCode.set(code, line);
    } else {
      const cmp = line.fechaOc.localeCompare(prev.fechaOc);
      if (cmp > 0 || (cmp === 0 && line.nroOc.localeCompare(prev.nroOc) > 0)) {
        latestByUnknownCode.set(code, line);
      }
    }
  }

  const createdProducts: CatalogProduct[] = [];
  for (const [code, line] of latestByUnknownCode.entries()) {
    const unitPen = Number(line.precioUnitarioPen.toFixed(4));
    const unitOrig = Number(line.precioUnitarioOriginal.toFixed(4));
    createdProducts.push({
      idProducto: code,
      dscProducto: (line.descripcion || `PRODUCTO OC ${code}`).trim().replace(/\s+/g, ' '),
      idMedida: (line.um || 'UND').trim().toUpperCase() || 'UND',
      precioMex: unitOrig,
      precioMexCurrency: line.moneda,
      precioPresupuestadoPen: unitPen,
      precioRealOcPen: unitPen,
      lastOcNumber: line.nroOc,
      lastOcDate: line.fechaOc,
      familia: classifyProductFamily(code),
      activo: true,
      pendienteRevisionCatalogo: true,
      origenCatalogo: 'OC_AUTO',
    });
  }

  return {
    updatedCatalog: createdProducts.length > 0 ? [...createdProducts, ...catalog] : catalog,
    createdProducts,
  };
}

export interface ResolvedOcPrice {
  precioRealOcPen: number;
  nroOc: string;
  fechaOc: string;
  proveedor: string;
  archivoOrigen: string;
}

/**
 * Resolves the applicable real OC price in PEN for a product according to the configured rule,
 * preserving up to 4 decimal places.
 */
export function resolveOcPrice(params: {
  codigoProducto: string;
  ocLines: PurchaseOrderLine[];
  rule: OcPriceRule;
  codConsumidor?: string;
  area?: string;
  periodo?: string;
}): ResolvedOcPrice | null {
  const code = normalizeCodeString(params.codigoProducto);
  const matching = params.ocLines.filter((l) => normalizeCodeString(l.codigoProducto) === code && l.precioUnitarioPen > 0);
  if (matching.length === 0) return null;

  const sortByDateDesc = (list: PurchaseOrderLine[]) =>
    [...list].sort((a, b) => {
      const cmp = b.fechaOc.localeCompare(a.fechaOc);
      return cmp !== 0 ? cmp : b.nroOc.localeCompare(a.nroOc);
    });

  if (params.rule === 'CONSUMER_PERIOD') {
    const targetConsumer = normalizeConsumerCode(params.codConsumidor);
    const narrow = matching.filter((l) => {
      const lineConsumer = normalizeConsumerCode(l.codConsumidor);
      const consumerOk = !targetConsumer || !lineConsumer || lineConsumer === targetConsumer;
      const areaOk = !params.area || !l.area || l.area.toUpperCase() === params.area.toUpperCase();
      const periodOk = !params.periodo || !l.periodo || l.periodo === params.periodo;
      return (consumerOk || areaOk) && periodOk;
    });
    const source = narrow.length > 0 ? narrow : matching;
    const latest = sortByDateDesc(source)[0];
    return {
      precioRealOcPen: Number(latest.precioUnitarioPen.toFixed(4)),
      nroOc: latest.nroOc,
      fechaOc: latest.fechaOc,
      proveedor: latest.proveedor,
      archivoOrigen: latest.archivoOrigen,
    };
  }

  if (params.rule === 'WEIGHTED_AVG') {
    let sumQty = 0;
    let sumVal = 0;
    for (const l of matching) {
      const q = l.cantidad > 0 ? l.cantidad : 1;
      sumQty += q;
      sumVal += q * l.precioUnitarioPen;
    }
    const latest = sortByDateDesc(matching)[0];
    return {
      precioRealOcPen: Number((sumQty > 0 ? sumVal / sumQty : latest.precioUnitarioPen).toFixed(4)),
      nroOc: latest.nroOc,
      fechaOc: latest.fechaOc,
      proveedor: latest.proveedor,
      archivoOrigen: latest.archivoOrigen,
    };
  }

  // Default: LAST_OC
  const latest = sortByDateDesc(matching)[0];
  return {
    precioRealOcPen: Number(latest.precioUnitarioPen.toFixed(4)),
    nroOc: latest.nroOc,
    fechaOc: latest.fechaOc,
    proveedor: latest.proveedor,
    archivoOrigen: latest.archivoOrigen,
  };
}

export interface PriceRecalcImpactItem {
  codigoProducto: string;
  producto: string;
  precioAntesPen: number;
  precioDespuesPen: number;
  variacionUnitariaPen: number;
  variacionPct: number;
  unidadesAfectadas: number;
  impactoTotalPen: number;
  nroOc: string;
  areasAfectadas: string[];
}

export interface PriceRecalcResult {
  updatedRequests: RequestLine[];
  updatedCatalog: CatalogProduct[];
  autoCreatedCatalogProducts: CatalogProduct[];
  impacts: PriceRecalcImpactItem[];
  totalImpactoPen: number;
  areaImpacts: Array<{ area: string; sede: string; impactoPen: number }>;
}

/**
 * Applies resolved OC real prices onto RequestLines and Catalog, calculating exact budget impact
 * per product and per area.
 * Example: pencil budgeted S/ 0.50 -> OC S/ 0.60 => updates applied price to S/ 0.60,
 * deducts qty * 0.60 from requesting area budget, surfaces +S/ 0.10 (+20%) variance.
 */
export function recalculatePricesFromOcs(params: {
  requests: RequestLine[];
  catalog: CatalogProduct[];
  ocLines: PurchaseOrderLine[];
  equivalences: NisiraEquivalence[];
  rule: OcPriceRule;
}): PriceRecalcResult {
  const { requests, catalog, ocLines, equivalences, rule } = params;
  const impactByProduct = new Map<string, PriceRecalcImpactItem>();
  const areaImpactMap = new Map<string, { area: string; sede: string; impactoPen: number }>();

  const updatedRequests = requests.map((req) => {
    if (req.estado === 'EXCLUIDO') return req;
    const eq = resolveEquivalenceForRequest(equivalences, req.sede, req.area);
    const resolved = resolveOcPrice({
      codigoProducto: req.codigo,
      ocLines,
      rule,
      codConsumidor: eq?.codConsumidorCompra ?? eq?.codConsumidorRq,
      area: req.area,
      periodo: req.lotePeriodo,
    });

    if (!resolved) return req;

    const prevApplied = req.precioRealOcPen ?? req.precioPresupuestadoPen;
    const nextPrice = resolved.precioRealOcPen;
    const deltaUnit = Number((nextPrice - req.precioPresupuestadoPen).toFixed(4));
    const deltaFromPrev = Number((nextPrice - prevApplied).toFixed(4));
    const impactTotalFromBudget = Number((deltaUnit * req.cantidad).toFixed(2));
    const nextStatus: RequestLineStatus =
      req.estado === 'PENDIENTE_COMPRA' || req.estado === 'SOLICITADO'
        ? 'OC_EMITIDA'
        : req.estado;

    if (Math.abs(deltaUnit) > 0.0001 || Math.abs(deltaFromPrev) > 0.0001 || !req.precioRealOcPen) {
      const existing = impactByProduct.get(req.codigo);
      if (existing) {
        existing.unidadesAfectadas += req.cantidad;
        existing.impactoTotalPen = Number((existing.impactoTotalPen + impactTotalFromBudget).toFixed(2));
        if (!existing.areasAfectadas.includes(req.area)) {
          existing.areasAfectadas.push(req.area);
        }
      } else {
        const varPct =
          req.precioPresupuestadoPen > 0
            ? Number((((nextPrice - req.precioPresupuestadoPen) / req.precioPresupuestadoPen) * 100).toFixed(1))
            : 0;
        impactByProduct.set(req.codigo, {
          codigoProducto: req.codigo,
          producto: req.producto,
          precioAntesPen: req.precioPresupuestadoPen,
          precioDespuesPen: nextPrice,
          variacionUnitariaPen: Number(deltaUnit.toFixed(4)),
          variacionPct: varPct,
          unidadesAfectadas: req.cantidad,
          impactoTotalPen: impactTotalFromBudget,
          nroOc: resolved.nroOc,
          areasAfectadas: [req.area],
        });
      }

      const areaKey = `${req.sede}||${req.area}`;
      const prevArea = areaImpactMap.get(areaKey);
      if (prevArea) {
        prevArea.impactoPen = Number((prevArea.impactoPen + impactTotalFromBudget).toFixed(2));
      } else {
        areaImpactMap.set(areaKey, {
          area: req.area,
          sede: req.sede,
          impactoPen: impactTotalFromBudget,
        });
      }
    }

    return {
      ...req,
      precioRealOcPen: nextPrice,
      ocVinculada: resolved.nroOc,
      fechaOcVinculada: resolved.fechaOc,
      estado: nextStatus,
    };
  });

  // First ensure unknown OC codes are created as "Pendiente de revisar en catálogo" (never discarded)
  const ensured = ensureOcProductsInCatalog({ catalog, ocLines });

  const updatedCatalog = ensured.updatedCatalog.map((prod) => {
    const resolved = resolveOcPrice({
      codigoProducto: prod.idProducto,
      ocLines,
      rule,
    });
    if (!resolved) return prod;
    return {
      ...prod,
      precioRealOcPen: resolved.precioRealOcPen,
      lastOcNumber: resolved.nroOc,
      lastOcDate: resolved.fechaOc,
    };
  });

  const impacts = Array.from(impactByProduct.values()).sort(
    (a, b) => Math.abs(b.impactoTotalPen) - Math.abs(a.impactoTotalPen)
  );
  const totalImpactoPen = Number(impacts.reduce((acc, i) => acc + i.impactoTotalPen, 0).toFixed(2));
  const areaImpacts = Array.from(areaImpactMap.values()).sort(
    (a, b) => Math.abs(b.impactoPen) - Math.abs(a.impactoPen)
  );

  return {
    updatedRequests,
    updatedCatalog,
    autoCreatedCatalogProducts: ensured.createdProducts,
    impacts,
    totalImpactoPen,
    areaImpacts,
  };
}

export interface DashboardFilters {
  periodo: string; // 'ALL' or 'YYYY-MM' or 'YYYY'
  sede: string;
  gerencia: string;
  area: string;
  familia: ProductFamily | 'ALL';
  estado: RequestLineStatus | 'ALL';
}

export type SemaphoreStatus = 'VERDE' | 'AMBAR' | 'ROJO';

export function getExecutionSemaphore(pct: number): SemaphoreStatus {
  if (pct > 95) return 'ROJO';
  if (pct >= 80) return 'AMBAR';
  return 'VERDE';
}

const MONTH_ABBR_ES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];

/** Returns true if periodo is an agricultural campaign code like '27_28' (Abr 2027 - Mar 2028) */
export function isCampaignCode(periodo: string): boolean {
  return /^\d{2}_\d{2}$/.test(periodo.trim());
}

/** Normalizes inputs like '27_28', '2027_2028', '27-28' to canonical '27_28' */
export function normalizeCampaignCode(raw: string): string {
  const clean = raw.trim().replace(/campa[ñn]a/i, '').trim();
  const shortMatch = clean.match(/^(\d{2})[_/-](\d{2})$/);
  if (shortMatch) return `${shortMatch[1]}_${shortMatch[2]}`;
  const fullMatch = clean.match(/^20(\d{2})[_/-]20(\d{2})$/);
  if (fullMatch) return `${fullMatch[1]}_${fullMatch[2]}`;
  return clean;
}

/**
 * Agricultural campaign runs from April (04) to March (03) of the next year.
 * e.g. '2027-04' .. '2027-12' -> '27_28'; '2028-01' .. '2028-03' -> '27_28'.
 */
export function getCampaignFromMonth(ymOrDate: string): string {
  const trimmed = ymOrDate.trim();
  if (isCampaignCode(trimmed)) return trimmed;
  const m = trimmed.match(/^(\d{4})-(\d{2})/);
  if (!m) return '';
  const year = Number(m[1]);
  const month = Number(m[2]);
  if (!Number.isFinite(year) || !Number.isFinite(month) || month < 1 || month > 12) return '';
  const startYear = month >= 4 ? year : year - 1;
  const endYear = startYear + 1;
  return `${String(startYear).slice(-2)}_${String(endYear).slice(-2)}`;
}

/** Returns the 12 ordered YYYY-MM periods of a campaign from April to March */
export function getCampaignMonths(campaignCode: string): string[] {
  const norm = normalizeCampaignCode(campaignCode);
  const m = norm.match(/^(\d{2})_(\d{2})$/);
  if (!m) return [];
  const startYear = 2000 + Number(m[1]);
  const endYear = 2000 + Number(m[2]);
  return [
    `${startYear}-04`,
    `${startYear}-05`,
    `${startYear}-06`,
    `${startYear}-07`,
    `${startYear}-08`,
    `${startYear}-09`,
    `${startYear}-10`,
    `${startYear}-11`,
    `${startYear}-12`,
    `${endYear}-01`,
    `${endYear}-02`,
    `${endYear}-03`,
  ];
}

export function formatCampaignLabel(campaignCode: string): string {
  const norm = normalizeCampaignCode(campaignCode);
  const m = norm.match(/^(\d{2})_(\d{2})$/);
  if (!m) return campaignCode;
  return `Campaña ${norm} (Abr 20${m[1]} – Mar 20${m[2]})`;
}

export function formatMonthShortEs(ym: string): string {
  if (isCampaignCode(ym)) return `Camp. ${ym}`;
  const m = ym.match(/^(\d{4})-(\d{2})$/);
  if (!m) return ym;
  const monthIdx = Number(m[2]) - 1;
  const abbr = MONTH_ABBR_ES[monthIdx] ?? m[2];
  return `${abbr} ${m[1].slice(-2)}`;
}

export function detectPeriodoTipo(periodo: string): 'CAMPANA' | 'MENSUAL' | 'ANUAL' {
  const clean = normalizeCampaignCode(periodo);
  if (isCampaignCode(clean)) return 'CAMPANA';
  if (/^\d{4}$/.test(clean)) return 'ANUAL';
  return 'MENSUAL';
}

export interface AreaBudgetRow {
  key: string;
  sede: string;
  gerencia: string;
  area: string;
  presupuestoUsd: number;
  presupuestoPen: number;
  consumidoRealPen: number;
  comprometidoPen: number;
  totalProyectadoPen: number;
  saldoContableRealPen: number;
  saldoProyectadoPen: number;
  variacionPrecioPen: number;
  ejecucionPct: number;
  semaforo: SemaphoreStatus;
}

export interface PedidoCarpetaSummary {
  pedidoCarpeta: string;
  tipoPedido: OrderType;
  consumidoRealPen: number;
  comprometidoPen: number;
  totalPen: number;
  lineas: number;
}

export interface DashboardMetrics {
  presupuestoTotalUsd: number;
  presupuestoTotalPen: number;
  consumidoRealPen: number;
  consumidoRegularesPen: number;
  consumidoExcepcionesPen: number;
  comprometidoPen: number;
  comprometidoRegularesPen: number;
  comprometidoExcepcionesPen: number;
  totalProyectadoPen: number;
  saldoContableRealPen: number;
  saldoProyectadoPen: number;
  ejecucionPct: number;
  semaforo: SemaphoreStatus;
  impactoVariacionPen: number;
  impactoVariacionPct: number;
  stockPendienteTotalUnidades: number;
  hasOcData: boolean;
  hasRealStockData: boolean;
  byPedidoCarpeta: PedidoCarpetaSummary[];
  byArea: AreaBudgetRow[];
  bySede: Array<{
    sede: string;
    presupuestoPen: number;
    consumidoRealPen: number;
    comprometidoPen: number;
    saldoProyectadoPen: number;
  }>;
  byMonth: Array<{
    periodo: string;
    label: string;
    presupuestoPen: number;
    consumidoRealPen: number;
    proyectadoPen: number;
  }>;
  topProductosGasto: Array<{
    codigo: string;
    producto: string;
    montoTotalPen: number;
    unidades: number;
  }>;
  topProductosVariacion: Array<{
    codigo: string;
    producto: string;
    precioPresupuestadoPen: number;
    precioRealOcPen: number;
    variacionUnitPen: number;
    variacionPct: number;
    impactoTotalPen: number;
  }>;
}

export function normalizeFilterKey(raw: unknown): string {
  return String(raw ?? '')
    .trim()
    .replace(/\s+/g, ' ')
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

export function computeDashboardMetrics(params: {
  requests: RequestLine[];
  budgets: AreaBudget[];
  ocLines: PurchaseOrderLine[];
  realStock: RealStockEntry[];
  catalog: CatalogProduct[];
  filters: DashboardFilters;
  exchangeRate?: number;
}): DashboardMetrics {
  const { requests, budgets, ocLines, realStock, catalog, filters, exchangeRate = 3.75 } = params;
  const tc = exchangeRate > 0 ? exchangeRate : 3.75;

  const filterSedeKey = filters.sede !== 'ALL' ? normalizeFilterKey(filters.sede) : 'ALL';
  const filterGerenciaKey = filters.gerencia !== 'ALL' ? normalizeFilterKey(filters.gerencia) : 'ALL';
  const filterAreaKey = filters.area !== 'ALL' ? normalizeFilterKey(filters.area) : 'ALL';

  const matchPeriodo = (p: string) => {
    if (filters.periodo === 'ALL') return true;
    if (isCampaignCode(filters.periodo)) {
      if (p === filters.periodo) return true;
      return getCampaignFromMonth(p) === filters.periodo;
    }
    if (filters.periodo.length === 4) return p.startsWith(filters.periodo);
    return p === filters.periodo;
  };

  const filteredRequests = requests.filter((r) => {
    if (r.estado === 'EXCLUIDO') return false;
    if (!matchPeriodo(r.lotePeriodo)) return false;
    if (filterSedeKey !== 'ALL' && normalizeFilterKey(r.sede) !== filterSedeKey) return false;
    if (filterGerenciaKey !== 'ALL' && normalizeFilterKey(r.gerencia) !== filterGerenciaKey) return false;
    if (filterAreaKey !== 'ALL' && normalizeFilterKey(r.area) !== filterAreaKey) return false;
    if (filters.familia !== 'ALL' && r.familia !== filters.familia) return false;
    if (filters.estado !== 'ALL' && r.estado !== filters.estado) return false;
    return true;
  });

  const filteredBudgets = budgets.filter((b) => {
    if (!matchPeriodo(b.periodo)) return false;
    if (filterSedeKey !== 'ALL' && b.sede !== '*' && normalizeFilterKey(b.sede) !== filterSedeKey) return false;
    if (filterGerenciaKey !== 'ALL' && normalizeFilterKey(b.gerencia) !== filterGerenciaKey) return false;
    if (filterAreaKey !== 'ALL' && normalizeFilterKey(b.area) !== filterAreaKey) return false;
    return true;
  });

  let presupuestoTotalUsd = 0;
  let presupuestoTotalPen = 0;
  let consumidoRealPen = 0;
  let consumidoRegularesPen = 0;
  let consumidoExcepcionesPen = 0;
  let comprometidoPen = 0;
  let comprometidoRegularesPen = 0;
  let comprometidoExcepcionesPen = 0;
  let basePresupuestadoDeLineasConOc = 0;
  let impactoVariacionPen = 0;

  const pedidoCarpetaMap = new Map<string, PedidoCarpetaSummary>();
  const ensurePedidoCarpeta = (carpeta: string, tipo: OrderType): PedidoCarpetaSummary => {
    const key = `${carpeta}||${tipo}`;
    let entry = pedidoCarpetaMap.get(key);
    if (!entry) {
      entry = {
        pedidoCarpeta: carpeta,
        tipoPedido: tipo,
        consumidoRealPen: 0,
        comprometidoPen: 0,
        totalPen: 0,
        lineas: 0,
      };
      pedidoCarpetaMap.set(key, entry);
    }
    return entry;
  };

  const areaMap = new Map<string, AreaBudgetRow>();
  const sedeMap = new Map<
    string,
    { sede: string; presupuestoPen: number; consumidoRealPen: number; comprometidoPen: number; saldoProyectadoPen: number }
  >();
  const monthMap = new Map<
    string,
    { periodo: string; label: string; presupuestoPen: number; consumidoRealPen: number; proyectadoPen: number }
  >();

  const ensureArea = (sede: string, gerencia: string, area: string): AreaBudgetRow => {
    const key = `${normalizeFilterKey(sede)}||${normalizeFilterKey(area)}`;
    let row = areaMap.get(key);
    if (!row) {
      row = {
        key,
        sede,
        gerencia,
        area,
        presupuestoUsd: 0,
        presupuestoPen: 0,
        consumidoRealPen: 0,
        comprometidoPen: 0,
        totalProyectadoPen: 0,
        saldoContableRealPen: 0,
        saldoProyectadoPen: 0,
        variacionPrecioPen: 0,
        ejecucionPct: 0,
        semaforo: 'VERDE',
      };
      areaMap.set(key, row);
    }
    return row;
  };

  const ensureSede = (sede: string) => {
    let s = sedeMap.get(sede);
    if (!s) {
      s = { sede, presupuestoPen: 0, consumidoRealPen: 0, comprometidoPen: 0, saldoProyectadoPen: 0 };
      sedeMap.set(sede, s);
    }
    return s;
  };

  const ensureMonth = (periodo: string) => {
    let m = monthMap.get(periodo);
    if (!m) {
      m = { periodo, label: formatMonthShortEs(periodo), presupuestoPen: 0, consumidoRealPen: 0, proyectadoPen: 0 };
      monthMap.set(periodo, m);
    }
    return m;
  };

  // If filtering by an agricultural campaign (e.g. '27_28'), pre-populate all 12 months in April -> March order
  const activeCampaignCode = isCampaignCode(filters.periodo) ? filters.periodo : null;
  if (activeCampaignCode) {
    for (const ym of getCampaignMonths(activeCampaignCode)) {
      ensureMonth(ym);
    }
  }

  const consolidatedAreaSet = new Set<string>();
  const specificSedeAreaSet = new Set<string>();

  for (const b of filteredBudgets) {
    const budgetUsd = typeof b.presupuestoUsd === 'number' ? b.presupuestoUsd : b.presupuestoPen / tc;
    const budgetPen =
      typeof b.presupuestoUsd === 'number' ? Number((b.presupuestoUsd * tc).toFixed(2)) : b.presupuestoPen;

    presupuestoTotalUsd += budgetUsd;
    presupuestoTotalPen += budgetPen;

    const normArea = normalizeFilterKey(b.area);
    if (b.sede === '*') consolidatedAreaSet.add(normArea);
    else specificSedeAreaSet.add(`${normalizeFilterKey(b.sede)}||${normArea}`);

    const areaRow = ensureArea(b.sede === '*' ? 'TODAS' : b.sede, b.gerencia, b.area);
    areaRow.presupuestoUsd += budgetUsd;
    areaRow.presupuestoPen += budgetPen;

    const sedeRow = ensureSede(b.sede === '*' ? 'CONSOLIDADO' : b.sede);
    sedeRow.presupuestoPen += budgetPen;

    if (b.tipoPeriodo === 'CAMPANA' && isCampaignCode(b.periodo)) {
      // Spread campaign budget evenly across its 12 months (Abr -> Mar) as monthly pacing reference
      const months = getCampaignMonths(b.periodo);
      const monthlyRef = budgetPen / 12;
      for (const ym of months) {
        if (!activeCampaignCode || activeCampaignCode === b.periodo) {
          ensureMonth(ym).presupuestoPen += monthlyRef;
        }
      }
    } else {
      ensureMonth(b.periodo).presupuestoPen += budgetPen;
    }
  }

  const productSpendMap = new Map<string, { codigo: string; producto: string; montoTotalPen: number; unidades: number }>();
  const productVarMap = new Map<
    string,
    {
      codigo: string;
      producto: string;
      precioPresupuestadoPen: number;
      precioRealOcPen: number;
      variacionUnitPen: number;
      variacionPct: number;
      impactoTotalPen: number;
    }
  >();

  const linkedOcKeys = new Set<string>();

  for (const r of filteredRequests) {
    const hasRealOc = typeof r.precioRealOcPen === 'number' && r.precioRealOcPen > 0;
    const montoPresup = r.cantidad * r.precioPresupuestadoPen;
    const montoReal = hasRealOc ? r.cantidad * (r.precioRealOcPen as number) : 0;
    const tipoPedido: OrderType =
      r.tipoPedido ?? classifyOrderTypeFromFolder(r.pedidoCarpeta || r.loteEtiqueta || r.archivoOrigen);
    const carpetaLabel =
      r.pedidoCarpeta || (tipoPedido === 'EXCEPCION' ? '05_EXCEPCIONES_EXTRAS' : r.loteEtiqueta || 'PEDIDO_REGULAR');
    const pedRow = ensurePedidoCarpeta(carpetaLabel, tipoPedido);
    pedRow.lineas += 1;

    const normArea = normalizeFilterKey(r.area);
    const targetAreaSede =
      !specificSedeAreaSet.has(`${normalizeFilterKey(r.sede)}||${normArea}`) && consolidatedAreaSet.has(normArea)
        ? 'TODAS'
        : r.sede;
    const areaRow = ensureArea(targetAreaSede, r.gerencia, r.area);
    const sedeRow = ensureSede(r.sede);
    const monthRow = ensureMonth(r.lotePeriodo);

    if (hasRealOc) {
      if (r.ocVinculada) {
        linkedOcKeys.add(`${r.ocVinculada.trim().toUpperCase()}||${normalizeCodeString(r.codigo)}`);
      }
      consumidoRealPen += montoReal;
      if (tipoPedido === 'EXCEPCION') consumidoExcepcionesPen += montoReal;
      else consumidoRegularesPen += montoReal;
      pedRow.consumidoRealPen += montoReal;
      pedRow.totalPen += montoReal;

      basePresupuestadoDeLineasConOc += montoPresup;
      const diff = montoReal - montoPresup;
      impactoVariacionPen += diff;

      areaRow.consumidoRealPen += montoReal;
      areaRow.variacionPrecioPen += diff;
      sedeRow.consumidoRealPen += montoReal;
      monthRow.consumidoRealPen += montoReal;
      monthRow.proyectadoPen += montoReal;

      const existingVar = productVarMap.get(r.codigo);
      if (existingVar) {
        existingVar.impactoTotalPen = Number((existingVar.impactoTotalPen + diff).toFixed(2));
      } else {
        const realUnit = r.precioRealOcPen as number;
        const unitDiff = Number((realUnit - r.precioPresupuestadoPen).toFixed(2));
        const pct =
          r.precioPresupuestadoPen > 0
            ? Number(((unitDiff / r.precioPresupuestadoPen) * 100).toFixed(1))
            : 0;
        productVarMap.set(r.codigo, {
          codigo: r.codigo,
          producto: r.producto,
          precioPresupuestadoPen: r.precioPresupuestadoPen,
          precioRealOcPen: realUnit,
          variacionUnitPen: unitDiff,
          variacionPct: pct,
          impactoTotalPen: Number(diff.toFixed(2)),
        });
      }
    } else {
      comprometidoPen += montoPresup;
      if (tipoPedido === 'EXCEPCION') comprometidoExcepcionesPen += montoPresup;
      else comprometidoRegularesPen += montoPresup;
      pedRow.comprometidoPen += montoPresup;
      pedRow.totalPen += montoPresup;

      areaRow.comprometidoPen += montoPresup;
      sedeRow.comprometidoPen += montoPresup;
      monthRow.proyectadoPen += montoPresup;
    }

    const effectiveSpend = hasRealOc ? montoReal : montoPresup;
    const pSpend = productSpendMap.get(r.codigo);
    if (pSpend) {
      pSpend.montoTotalPen += effectiveSpend;
      pSpend.unidades += r.cantidad;
    } else {
      productSpendMap.set(r.codigo, {
        codigo: r.codigo,
        producto: r.producto,
        montoTotalPen: effectiveSpend,
        unidades: r.cantidad,
      });
    }
  }

  // Also account for direct/unlinked OC lines (e.g., emergency OCs dropped straight into 05_EXCEPCIONES_EXTRAS/03_ORDENES_DE_COMPRA without a prior user request)
  if (filters.estado === 'ALL' || filters.estado === 'OC_EMITIDA') {
    for (const oc of ocLines) {
      const ocCode = normalizeCodeString(oc.codigoProducto);
      const ocSig = `${oc.nroOc.trim().toUpperCase()}||${ocCode}`;
      if (linkedOcKeys.has(ocSig)) continue;
      if (!matchPeriodo(oc.periodo)) continue;
      if (filterAreaKey !== 'ALL' && normalizeFilterKey(oc.area) !== filterAreaKey) {
        continue;
      }
      if (filters.familia !== 'ALL' && classifyProductFamily(ocCode) !== filters.familia) continue;
      if (filters.sede !== 'ALL' || filters.gerencia !== 'ALL') continue;

      const montoDirecto = oc.cantidad * oc.precioUnitarioPen;
      if (montoDirecto <= 0) continue;

      const tipoPedido: OrderType =
        oc.tipoPedido ?? classifyOrderTypeFromFolder(oc.pedidoCarpeta || oc.archivoOrigen);
      const carpetaLabel =
        oc.pedidoCarpeta || (tipoPedido === 'EXCEPCION' ? '05_EXCEPCIONES_EXTRAS' : 'OC_DIRECTA');
      const pedRow = ensurePedidoCarpeta(carpetaLabel, tipoPedido);
      pedRow.lineas += 1;
      pedRow.consumidoRealPen += montoDirecto;
      pedRow.totalPen += montoDirecto;

      consumidoRealPen += montoDirecto;
      if (tipoPedido === 'EXCEPCION') consumidoExcepcionesPen += montoDirecto;
      else consumidoRegularesPen += montoDirecto;

      const ocArea = (oc.area || 'SIN ÁREA OC').trim();
      const normOcArea = normalizeFilterKey(ocArea);
      const targetSede = consolidatedAreaSet.has(normOcArea) ? 'TODAS' : 'OC DIRECTA';
      const areaRow = ensureArea(targetSede, '', ocArea);
      areaRow.consumidoRealPen += montoDirecto;

      const monthRow = ensureMonth(oc.periodo);
      monthRow.consumidoRealPen += montoDirecto;
      monthRow.proyectadoPen += montoDirecto;

      const pSpend = productSpendMap.get(ocCode);
      if (pSpend) {
        pSpend.montoTotalPen += montoDirecto;
        pSpend.unidades += oc.cantidad;
      } else {
        productSpendMap.set(ocCode, {
          codigo: ocCode,
          producto: oc.descripcion,
          montoTotalPen: montoDirecto,
          unidades: oc.cantidad,
        });
      }
    }
  }

  const totalProyectadoPen = consumidoRealPen + comprometidoPen;
  const saldoContableRealPen = presupuestoTotalPen - consumidoRealPen;
  const saldoProyectadoPen = presupuestoTotalPen - totalProyectadoPen;
  const ejecucionPct =
    presupuestoTotalPen > 0 ? Number(((totalProyectadoPen / presupuestoTotalPen) * 100).toFixed(1)) : 0;

  const byArea = Array.from(areaMap.values())
    .map((row) => {
      const totalProy = row.consumidoRealPen + row.comprometidoPen;
      const pct = row.presupuestoPen > 0 ? Number(((totalProy / row.presupuestoPen) * 100).toFixed(1)) : totalProy > 0 ? 100 : 0;
      return {
        ...row,
        presupuestoUsd: Number(row.presupuestoUsd.toFixed(2)),
        presupuestoPen: Number(row.presupuestoPen.toFixed(2)),
        consumidoRealPen: Number(row.consumidoRealPen.toFixed(2)),
        comprometidoPen: Number(row.comprometidoPen.toFixed(2)),
        totalProyectadoPen: Number(totalProy.toFixed(2)),
        saldoContableRealPen: Number((row.presupuestoPen - row.consumidoRealPen).toFixed(2)),
        saldoProyectadoPen: Number((row.presupuestoPen - totalProy).toFixed(2)),
        variacionPrecioPen: Number(row.variacionPrecioPen.toFixed(2)),
        ejecucionPct: pct,
        semaforo: getExecutionSemaphore(pct),
      };
    })
    .sort((a, b) => b.presupuestoPen - a.presupuestoPen || b.totalProyectadoPen - a.totalProyectadoPen);

  const bySede = Array.from(sedeMap.values())
    .map((s) => ({
      ...s,
      presupuestoPen: Number(s.presupuestoPen.toFixed(2)),
      consumidoRealPen: Number(s.consumidoRealPen.toFixed(2)),
      comprometidoPen: Number(s.comprometidoPen.toFixed(2)),
      saldoProyectadoPen: Number((s.presupuestoPen - (s.consumidoRealPen + s.comprometidoPen)).toFixed(2)),
    }))
    .sort((a, b) => b.presupuestoPen - a.presupuestoPen);

  const byMonth = Array.from(monthMap.values())
    .map((m) => ({
      ...m,
      presupuestoPen: Number(m.presupuestoPen.toFixed(2)),
      consumidoRealPen: Number(m.consumidoRealPen.toFixed(2)),
      proyectadoPen: Number(m.proyectadoPen.toFixed(2)),
    }))
    .sort((a, b) => a.periodo.localeCompare(b.periodo));

  const topProductosGasto = Array.from(productSpendMap.values())
    .map((p) => ({ ...p, montoTotalPen: Number(p.montoTotalPen.toFixed(2)) }))
    .sort((a, b) => b.montoTotalPen - a.montoTotalPen)
    .slice(0, 10);

  const topProductosVariacion = Array.from(productVarMap.values())
    .sort((a, b) => Math.abs(b.impactoTotalPen) - Math.abs(a.impactoTotalPen))
    .slice(0, 10);

  // Stock Pendiente Total = Σ Órdenes (OC) - Real
  const stockRec = computeStockReconciliation({ requests, ocLines, realStock, catalog });
  const stockPendienteTotalUnidades = stockRec.reduce((acc, row) => acc + row.pendienteOcMenosReal, 0);

  const impactoVariacionPct =
    basePresupuestadoDeLineasConOc > 0
      ? Number(((impactoVariacionPen / basePresupuestadoDeLineasConOc) * 100).toFixed(1))
      : 0;

  const byPedidoCarpeta = Array.from(pedidoCarpetaMap.values())
    .map((p) => ({
      ...p,
      consumidoRealPen: Number(p.consumidoRealPen.toFixed(2)),
      comprometidoPen: Number(p.comprometidoPen.toFixed(2)),
      totalPen: Number(p.totalPen.toFixed(2)),
    }))
    .sort((a, b) => a.pedidoCarpeta.localeCompare(b.pedidoCarpeta));

  return {
    presupuestoTotalUsd: Number(presupuestoTotalUsd.toFixed(2)),
    presupuestoTotalPen: Number(presupuestoTotalPen.toFixed(2)),
    consumidoRealPen: Number(consumidoRealPen.toFixed(2)),
    consumidoRegularesPen: Number(consumidoRegularesPen.toFixed(2)),
    consumidoExcepcionesPen: Number(consumidoExcepcionesPen.toFixed(2)),
    comprometidoPen: Number(comprometidoPen.toFixed(2)),
    comprometidoRegularesPen: Number(comprometidoRegularesPen.toFixed(2)),
    comprometidoExcepcionesPen: Number(comprometidoExcepcionesPen.toFixed(2)),
    totalProyectadoPen: Number(totalProyectadoPen.toFixed(2)),
    saldoContableRealPen: Number(saldoContableRealPen.toFixed(2)),
    saldoProyectadoPen: Number(saldoProyectadoPen.toFixed(2)),
    ejecucionPct,
    semaforo: getExecutionSemaphore(ejecucionPct),
    impactoVariacionPen: Number(impactoVariacionPen.toFixed(2)),
    impactoVariacionPct,
    stockPendienteTotalUnidades: Number(stockPendienteTotalUnidades.toFixed(2)),
    hasOcData: ocLines.length > 0,
    hasRealStockData: realStock.length > 0,
    byPedidoCarpeta,
    byArea,
    bySede,
    byMonth,
    topProductosGasto,
    topProductosVariacion,
  };
}

export type StockReconciliationStatus = 'COMPLETO' | 'PENDIENTE' | 'SOBRE_RECIBIDO';

export interface StockReconciliationRow {
  codigo: string;
  producto: string;
  um: string;
  totalSolicitado: number;
  totalRqAlmacen: number;
  totalOrdenadoOc: number;
  realCargado: number;
  /** Exact formula: Σ OC - Real */
  pendienteOcMenosReal: number;
  estado: StockReconciliationStatus;
}

/**
 * Implements explicit business rule:
 * Stock Pendiente = Σ Órdenes de Compra (OC) - Real
 */
export function computeStockReconciliation(params: {
  requests: RequestLine[];
  ocLines: PurchaseOrderLine[];
  realStock: RealStockEntry[];
  catalog: CatalogProduct[];
}): StockReconciliationRow[] {
  const { requests, ocLines, realStock, catalog } = params;
  const catalogMap = new Map(catalog.map((c) => [normalizeCodeString(c.idProducto), c]));
  const rowsMap = new Map<string, StockReconciliationRow>();

  const ensureRow = (rawCode: string, fallbackDesc: string, fallbackUm = 'UND'): StockReconciliationRow => {
    const codigo = normalizeCodeString(rawCode);
    let row = rowsMap.get(codigo);
    if (!row) {
      const cat = catalogMap.get(codigo);
      row = {
        codigo,
        producto: cat?.dscProducto ?? fallbackDesc,
        um: cat?.idMedida ?? fallbackUm,
        totalSolicitado: 0,
        totalRqAlmacen: 0,
        totalOrdenadoOc: 0,
        realCargado: 0,
        pendienteOcMenosReal: 0,
        estado: 'COMPLETO',
      };
      rowsMap.set(codigo, row);
    }
    return row;
  };

  for (const r of requests) {
    if (r.estado === 'EXCLUIDO') continue;
    const row = ensureRow(r.codigo, r.producto, r.um);
    row.totalSolicitado += r.cantidad;
    if (r.destino === 'RQ_ALMACEN') {
      row.totalRqAlmacen += r.cantidad;
    }
  }

  for (const oc of ocLines) {
    const row = ensureRow(oc.codigoProducto, oc.descripcion, oc.um);
    row.totalOrdenadoOc += oc.cantidad;
  }

  for (const real of realStock) {
    const row = ensureRow(real.codigoProducto, real.descripcion);
    row.realCargado += real.cantidadReal;
  }

  return Array.from(rowsMap.values())
    .map((row) => {
      const pendiente = Number((row.totalOrdenadoOc - row.realCargado).toFixed(2));
      const estado: StockReconciliationStatus =
        pendiente === 0 ? 'COMPLETO' : pendiente > 0 ? 'PENDIENTE' : 'SOBRE_RECIBIDO';
      return {
        ...row,
        pendienteOcMenosReal: pendiente,
        estado,
      };
    })
    .sort((a, b) => Math.abs(b.pendienteOcMenosReal) - Math.abs(a.pendienteOcMenosReal));
}

// ---------- NISIRA MASSIVE LOAD BUILDERS ----------

export const NISIRA_RQ_HEADERS_LITERAL = [
  ' Item ',
  ' Cod.Producto ',
  'Cod.Unid.Medida',
  ' Cantidad ',
  ' Cod.Consumidor ',
  'Para Fecha',
  'Lote Producción',
  'Serie',
  'Camp./DM',
  'Cod.Cliente/Proveedor',
  ' Observaciones  ',
  'Actividad',
] as const;

export const NISIRA_RQ_HEADERS_CLEAN = NISIRA_RQ_HEADERS_LITERAL.map((h) => h.trim());

export const NISIRA_COMPRA_HEADERS_LITERAL = [
  ' Cod.Producto ',
  'Cod.Unid.Medida',
  ' Cantidad ',
  ' Precio ',
  ' Cod.Consumidor ',
  'Cod.Cliente/Proveedor',
  'Partida Presupuestal',
  'Para Fecha',
  'Cod.Actividad',
  'Cod.Labor',
  'Observaciones',
  'Cod.Proyecto',
] as const;

export const NISIRA_COMPRA_HEADERS_CLEAN = NISIRA_COMPRA_HEADERS_LITERAL.map((h) => h.trim());

export interface NisiraRqRow {
  rowKey: string;
  requestLineIds: string[];
  item: number;
  codProducto: string;
  codUnidMedida: string;
  cantidad: number;
  codConsumidor: string;
  paraFecha: string;
  loteProduccion: string;
  serie: string;
  campDm: string;
  codClienteProveedor: string;
  observaciones: string;
  actividad: string;
  sedeRef: string;
  areaRef: string;
  missingRequired: boolean;
}

export interface NisiraCompraRow {
  rowKey: string;
  requestLineIds: string[];
  codProducto: string;
  codUnidMedida: string;
  cantidad: number;
  precio: number;
  codConsumidor: string;
  codClienteProveedor: string;
  partidaPresupuestal: string;
  paraFecha: string;
  codActividad: string;
  codLabor: string;
  observaciones: string;
  codProyecto: string;
  sedeRef: string;
  areaRef: string;
  missingRequired: boolean;
}

export function buildNisiraRqRows(params: {
  requests: RequestLine[];
  equivalences: NisiraEquivalence[];
  paraFechaIso: string;
  dateFormat: NisiraDateFormat;
  groupByProductAndConsumer: boolean;
  autoFillObservaciones: boolean;
  overrides?: Record<string, Partial<NisiraRqRow>>;
}): NisiraRqRow[] {
  const {
    requests,
    equivalences,
    paraFechaIso,
    dateFormat,
    groupByProductAndConsumer,
    autoFillObservaciones,
    overrides = {},
  } = params;

  const formattedDate = formatNisiraDate(paraFechaIso, dateFormat);
  const rqRequests = requests.filter((r) => r.destino === 'RQ_ALMACEN' && r.estado !== 'EXCLUIDO');

  const rawRows: Omit<NisiraRqRow, 'item' | 'missingRequired'>[] = rqRequests.map((r) => {
    const eq = resolveEquivalenceForRequest(equivalences, r.sede, r.area);
    const codConsumidor = eq?.codConsumidorRq ?? '';
    const actividad = eq?.actividadRq ?? '';
    const obsDefault = autoFillObservaciones
      ? `${r.sede} - ${r.area}${r.color && r.color !== 'NO APLICA' ? ` - ${r.color}` : ''}`
      : '';
    return {
      rowKey: groupByProductAndConsumer ? `${r.codigo}||${codConsumidor || r.area}` : r.id,
      requestLineIds: [r.id],
      codProducto: normalizeCodeString(r.codigo),
      codUnidMedida: r.um.trim(),
      cantidad: r.cantidad,
      codConsumidor,
      paraFecha: formattedDate,
      loteProduccion: '',
      serie: '',
      campDm: '',
      codClienteProveedor: '',
      observaciones: obsDefault,
      actividad,
      sedeRef: r.sede,
      areaRef: r.area,
    };
  });

  let merged = rawRows;
  if (groupByProductAndConsumer) {
    const grouped = new Map<string, Omit<NisiraRqRow, 'item' | 'missingRequired'>>();
    for (const row of rawRows) {
      const existing = grouped.get(row.rowKey);
      if (existing) {
        existing.cantidad = Number((existing.cantidad + row.cantidad).toFixed(2));
        existing.requestLineIds.push(...row.requestLineIds);
        if (autoFillObservaciones && row.observaciones && !existing.observaciones.includes(row.observaciones)) {
          existing.observaciones = `${existing.observaciones} | ${row.observaciones}`.slice(0, 120);
        }
      } else {
        grouped.set(row.rowKey, { ...row, requestLineIds: [...row.requestLineIds] });
      }
    }
    merged = Array.from(grouped.values());
  }

  return merged.map((row, idx) => {
    const ov = overrides[row.rowKey] ?? {};
    const finalRow = {
      ...row,
      ...ov,
      item: idx + 1,
      codProducto: normalizeCodeString(ov.codProducto ?? row.codProducto),
    };
    const missingRequired = !finalRow.codProducto || !finalRow.codConsumidor.trim() || !finalRow.actividad.trim();
    return { ...finalRow, missingRequired };
  });
}

export type CompraPriceMode = 'ZERO' | 'PRESUPUESTADO' | 'ULTIMO_OC';

export function buildNisiraCompraRows(params: {
  requests: RequestLine[];
  equivalences: NisiraEquivalence[];
  catalog: CatalogProduct[];
  paraFechaIso: string;
  dateFormat: NisiraDateFormat;
  priceMode: CompraPriceMode;
  groupByProductConsumerPartida: boolean;
  defaultObs?: string;
  overrides?: Record<string, Partial<NisiraCompraRow>>;
}): NisiraCompraRow[] {
  const {
    requests,
    equivalences,
    catalog,
    paraFechaIso,
    dateFormat,
    priceMode,
    groupByProductConsumerPartida,
    defaultObs = 'NO',
    overrides = {},
  } = params;

  const catMap = new Map(catalog.map((c) => [normalizeCodeString(c.idProducto), c]));
  const formattedDate = formatNisiraDate(paraFechaIso, dateFormat);
  const compraRequests = requests.filter((r) => r.destino === 'COMPRA_MASIVA' && r.estado !== 'EXCLUIDO');

  const rawRows: Omit<NisiraCompraRow, 'missingRequired'>[] = compraRequests.map((r) => {
    const eq = resolveEquivalenceForRequest(equivalences, r.sede, r.area);
    const cat = catMap.get(normalizeCodeString(r.codigo));
    const codConsumidor = eq?.codConsumidorCompra ?? '';
    const partidaPresupuestal = normalizeCodeString(eq?.partidaPresupuestal ?? '');
    let precio = 0;
    if (priceMode === 'PRESUPUESTADO') precio = r.precioPresupuestadoPen;
    else if (priceMode === 'ULTIMO_OC') precio = r.precioRealOcPen ?? cat?.precioRealOcPen ?? r.precioPresupuestadoPen;

    return {
      rowKey: groupByProductConsumerPartida
        ? `${r.codigo}||${codConsumidor || r.area}||${partidaPresupuestal}`
        : r.id,
      requestLineIds: [r.id],
      codProducto: normalizeCodeString(r.codigo),
      codUnidMedida: r.um.trim(),
      cantidad: r.cantidad,
      precio: Number(precio.toFixed(2)),
      codConsumidor,
      codClienteProveedor: '',
      partidaPresupuestal,
      paraFecha: formattedDate,
      codActividad: eq?.codActividadCompra ?? '',
      codLabor: eq?.codLabor ?? '',
      observaciones: eq?.observacionesCompra ?? defaultObs,
      codProyecto: eq?.codProyecto ?? '',
      sedeRef: r.sede,
      areaRef: r.area,
    };
  });

  let merged = rawRows;
  if (groupByProductConsumerPartida) {
    const grouped = new Map<string, Omit<NisiraCompraRow, 'missingRequired'>>();
    for (const row of rawRows) {
      const existing = grouped.get(row.rowKey);
      if (existing) {
        existing.cantidad = Number((existing.cantidad + row.cantidad).toFixed(2));
        existing.requestLineIds.push(...row.requestLineIds);
      } else {
        grouped.set(row.rowKey, { ...row, requestLineIds: [...row.requestLineIds] });
      }
    }
    merged = Array.from(grouped.values());
  }

  return merged.map((row) => {
    const ov = overrides[row.rowKey] ?? {};
    const finalRow = {
      ...row,
      ...ov,
      codProducto: normalizeCodeString(ov.codProducto ?? row.codProducto),
      partidaPresupuestal: normalizeCodeString(ov.partidaPresupuestal ?? row.partidaPresupuestal),
    };
    const missingRequired =
      !finalRow.codProducto || !finalRow.codConsumidor.trim() || !finalRow.partidaPresupuestal.trim();
    return { ...finalRow, missingRequired };
  });
}

/**
 * Serializes 2D table data as clean TSV (Tab-Separated Values) ready for Ctrl+V into Excel / NISIRA.
 * Preserves empty columns strictly with \t and sanitizes internal tabs/newlines.
 */
export function buildTsv(rows: Array<Array<string | number>>, headers?: readonly string[]): string {
  const sanitize = (v: string | number) => String(v ?? '').replace(/[\t\r\n]+/g, ' ');
  const lines: string[] = [];
  if (headers && headers.length > 0) {
    lines.push(headers.map((h) => String(h)).join('\t'));
  }
  for (const row of rows) {
    lines.push(row.map(sanitize).join('\t'));
  }
  return lines.join('\r\n');
}

/**
 * Generates semicolon-delimited CSV with UTF-8 BOM (\uFEFF) for Spanish Excel compatibility.
 */
export function buildCsvSemicolonWithBom(headers: readonly string[], rows: Array<Array<string | number>>): string {
  const escapeCell = (val: string | number): string => {
    const str = String(val ?? '');
    if (str.includes(';') || str.includes('"') || str.includes('\n') || str.includes('\r')) {
      return `"${str.replace(/"/g, '""')}"`;
    }
    return str;
  };
  const headerLine = headers.map(escapeCell).join(';');
  const bodyLines = rows.map((r) => r.map(escapeCell).join(';'));
  return '\uFEFF' + [headerLine, ...bodyLines].join('\r\n');
}

/**
 * Cleans imported AREAS master rows: applies TRIM, deduplicates, detects spelling anomalies
 * (e.g. APROVIONAMIENTO ESTRATEGICO), missing gerencias, and conflicting gerencias (FRIO, SALUD OCUPACIONAL, etc.).
 */
export function cleanAreasImport(rawRows: Array<{ area: string; gerencia: string }>): AreaMaster[] {
  const byArea = new Map<string, Set<string>>();
  for (const r of rawRows) {
    const area = (r.area ?? '').trim().replace(/\s+/g, ' ');
    const gerencia = (r.gerencia ?? '').trim().toUpperCase();
    if (!area) continue;
    let set = byArea.get(area.toUpperCase());
    if (!set) {
      set = new Set<string>();
      byArea.set(area.toUpperCase(), set);
    }
    if (gerencia) set.add(gerencia);
  }

  const typoHints: Record<string, string> = {
    'APROVIONAMIENTO ESTRATEGICO': 'Posible error ortográfico: "APROVISIONAMIENTO ESTRATEGICO"',
    'ADMINSTRACION': 'Posible error ortográfico: "ADMINISTRACION"',
    'MANTENMIENTO': 'Posible error ortográfico: "MANTENIMIENTO"',
  };

  let idx = 1;
  const result: AreaMaster[] = [];
  for (const [areaUpper, gerenciasSet] of Array.from(byArea.entries()).sort((a, b) => a[0].localeCompare(b[0]))) {
    const gerencias = Array.from(gerenciasSet);
    const hasConflict = gerencias.length > 1;
    const sinGerencia = gerencias.length === 0;
    const typo = Object.entries(typoHints).find(([k]) => areaUpper.includes(k))?.[1];

    const flags: string[] = [];
    if (typo) flags.push(typo);
    if (hasConflict) flags.push(`Conflicto de gerencia (${gerencias.join(' / ')})`);
    if (sinGerencia) flags.push('Sin gerencia asignada');

    result.push({
      id: `area-imp-${idx++}`,
      area: areaUpper,
      gerencia: gerencias[0] ?? '',
      conflictoGerencias: hasConflict ? gerencias : undefined,
      sinGerencia: sinGerencia || undefined,
      revisionFlag: flags.length > 0 ? flags.join(' · ') : undefined,
      resuelto: flags.length === 0,
    });
  }
  return result;
}

/**
 * Formats an executive summary text ready to paste into an email for Management.
 */
export function buildExecutiveEmailSummary(metrics: DashboardMetrics, periodoLabel: string): string {
  const lines = [
    `RESUMEN EJECUTIVO DE PRESUPUESTO Y ÚTILES — ${periodoLabel}`,
    `==========================================================`,
    `• Presupuesto Total Asignado:     ${formatPen(metrics.presupuestoTotalPen)}`,
    `• Consumido Real (OC Total):      ${formatPen(metrics.consumidoRealPen)}`,
    `   ├─ Pedidos Regulares (OC):     ${formatPen(metrics.consumidoRegularesPen)}`,
    `   └─ Excepciones / Extras (OC):  ${formatPen(metrics.consumidoExcepcionesPen)}`,
    `• Comprometido (Pendiente OC):    ${formatPen(metrics.comprometidoPen)} (Reg: ${formatPen(metrics.comprometidoRegularesPen)} | Exc: ${formatPen(metrics.comprometidoExcepcionesPen)})`,
    `• Total Proyectado:               ${formatPen(metrics.totalProyectadoPen)} (${metrics.ejecucionPct.toFixed(1)}%)`,
    `• Saldo Contable Real:            ${formatPen(metrics.saldoContableRealPen)}`,
    `• Saldo Proyectado ("Cuánto sobra"): ${formatPen(metrics.saldoProyectadoPen)}`,
    `• Impacto Variación de Precios:   ${metrics.impactoVariacionPen >= 0 ? '+' : ''}${formatPen(metrics.impactoVariacionPen)} (${metrics.impactoVariacionPct >= 0 ? '+' : ''}${metrics.impactoVariacionPct.toFixed(1)}%)`,
    `• Stock Pendiente (Σ OC - Real):  ${formatNumber(metrics.stockPendienteTotalUnidades)} unid.`,
    ``,
    `DETALLE POR SEDE / ÁREA:`,
    `SEDE | ÁREA | PRESUPUESTO | REAL OC | COMPROMETIDO | SALDO PROY. | % EJEC.`,
    ...metrics.byArea.map(
      (a) =>
        `${a.sede} | ${a.area} | ${formatPen(a.presupuestoPen)} | ${formatPen(a.consumidoRealPen)} | ${formatPen(a.comprometidoPen)} | ${formatPen(a.saldoProyectadoPen)} | ${a.ejecucionPct.toFixed(1)}%`
    ),
  ];
  return lines.join('\n');
}

export function getSettingsDefaultCurrencyPrice(
  product: CatalogProduct,
  settings: AppSettings
): number {
  const tc = settings.tipoCambioUsdPen > 0 ? settings.tipoCambioUsdPen : 3.75;
  const price = product.precioMexCurrency === 'USD' ? product.precioMex * tc : product.precioMex;
  return Number(price.toFixed(4));
}

export interface BulkProductCandidate {
  rowNum: number;
  idProducto: string;
  dscProducto: string;
  idMedida: string;
  precioMex: number;
  precioMexCurrency: CurrencyCode;
  precioPresupuestadoPen: number;
  familia: ProductFamily;
  error?: string;
}

/**
 * Parses pasted Excel/TSV or CSV text into catalog product candidates.
 * Expected column order: IDPRODUCTO | DSC_PRODUCTO | IDMEDIDA (opt, default UND) | PRECIOMEX (opt, default 0) | MONEDA (opt)
 * Auto-detects tab, semicolon, or comma delimiter and automatically skips header rows.
 */
export function parseBulkProductsText(params: {
  rawText: string;
  defaultCurrency: CurrencyCode;
  exchangeRate: number;
}): BulkProductCandidate[] {
  const { rawText, defaultCurrency, exchangeRate } = params;
  const tc = exchangeRate > 0 ? exchangeRate : 3.75;
  const lines = rawText
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean);
  if (lines.length === 0) return [];

  // Detect delimiter from first 5 non-empty lines
  const sample = lines.slice(0, 5).join('\n');
  const tabs = (sample.match(/\t/g) || []).length;
  const semis = (sample.match(/;/g) || []).length;
  const commas = (sample.match(/,/g) || []).length;
  const sep = tabs > 0 ? '\t' : semis >= commas ? ';' : ',';

  const splitLine = (line: string): string[] => {
    if (sep === '\t') return line.split('\t').map((c) => c.trim());
    // Basic CSV quote-aware split
    const out: string[] = [];
    let current = '';
    let inQuotes = false;
    for (let i = 0; i < line.length; i++) {
      const ch = line[i];
      if (ch === '"') {
        if (inQuotes && line[i + 1] === '"') {
          current += '"';
          i++;
        } else {
          inQuotes = !inQuotes;
        }
      } else if (ch === sep && !inQuotes) {
        out.push(current.trim());
        current = '';
      } else {
        current += ch;
      }
    }
    out.push(current.trim());
    return out;
  };

  const results: BulkProductCandidate[] = [];
  const seenCodes = new Set<string>();

  lines.forEach((line, idx) => {
    const cols = splitLine(line);
    const col0Upper = (cols[0] ?? '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    const col1Upper = (cols[1] ?? '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    // Skip header row automatically
    if (
      idx === 0 &&
      (col0Upper.includes('IDPRODUCTO') ||
        col0Upper === 'CODIGO' ||
        col0Upper === 'CODPRODUCTO' ||
        col1Upper.includes('DSCPRODUCTO') ||
        col1Upper === 'PRODUCTO' ||
        col1Upper === 'DESCRIPCION')
    ) {
      return;
    }

    const idProducto = normalizeCodeString(cols[0] ?? '');
    const dscProducto = (cols[1] ?? '').trim().replace(/\s+/g, ' ');
    const idMedida = (cols[2] ?? '').trim().toUpperCase() || 'UND';
    const precioMex = cols[3] !== undefined && cols[3] !== '' ? Number(parseNumericValue(cols[3]).toFixed(4)) : 0;
    const rawCur = (cols[4] ?? '').trim().toUpperCase();
    const precioMexCurrency: CurrencyCode =
      rawCur === 'PEN' || rawCur === 'S/' || rawCur === 'SOLES'
        ? 'PEN'
        : rawCur === 'USD' || rawCur === '$'
          ? 'USD'
          : defaultCurrency;

    const precioPresupuestadoPen =
      precioMexCurrency === 'USD'
        ? Number((precioMex * tc).toFixed(4))
        : Number(precioMex.toFixed(4));

    let error: string | undefined;
    if (!idProducto) {
      error = 'Falta código de producto';
    } else if (!dscProducto) {
      error = 'Falta descripción del producto';
    } else if (seenCodes.has(idProducto)) {
      error = 'Código duplicado dentro del bloque pegado';
    }
    if (idProducto) seenCodes.add(idProducto);

    results.push({
      rowNum: idx + 1,
      idProducto,
      dscProducto,
      idMedida,
      precioMex,
      precioMexCurrency,
      precioPresupuestadoPen,
      familia: classifyProductFamily(idProducto),
      error,
    });
  });

  return results;
}

export function mergeCatalogProducts(params: {
  existing: CatalogProduct[];
  candidates: BulkProductCandidate[];
  updateExisting: boolean;
}): { merged: CatalogProduct[]; addedCount: number; updatedCount: number; skippedCount: number } {
  const { existing, candidates, updateExisting } = params;
  const map = new Map(existing.map((c) => [normalizeCodeString(c.idProducto), c]));
  let addedCount = 0;
  let updatedCount = 0;
  let skippedCount = 0;

  for (const cand of candidates) {
    if (cand.error) continue;
    const key = normalizeCodeString(cand.idProducto);
    const prev = map.get(key);
    if (prev) {
      if (updateExisting) {
        map.set(key, {
          ...prev,
          dscProducto: cand.dscProducto,
          idMedida: cand.idMedida,
          precioMex: cand.precioMex > 0 ? cand.precioMex : prev.precioMex,
          precioMexCurrency: cand.precioMexCurrency,
          precioPresupuestadoPen:
            cand.precioMex > 0 ? cand.precioPresupuestadoPen : prev.precioPresupuestadoPen,
          familia: cand.familia,
          activo: true,
          pendienteRevisionCatalogo: false,
          origenCatalogo: 'MAESTRO',
        });
        updatedCount++;
      } else {
        skippedCount++;
      }
    } else {
      map.set(key, {
        idProducto: key,
        dscProducto: cand.dscProducto,
        idMedida: cand.idMedida,
        precioMex: cand.precioMex,
        precioMexCurrency: cand.precioMexCurrency,
        precioPresupuestadoPen: cand.precioPresupuestadoPen,
        familia: cand.familia,
        activo: true,
        pendienteRevisionCatalogo: false,
        origenCatalogo: 'MAESTRO',
      });
      addedCount++;
    }
  }

  return {
    merged: Array.from(map.values()),
    addedCount,
    updatedCount,
    skippedCount,
  };
}

/**
 * Picks the best active dashboard period (campaign code like '27_28' or '26_27') based on loaded
 * budgets and requests. Keeps currentPeriodo if it already has data; otherwise selects the most
 * recent campaign found in budgets or requests.
 */
export function pickBestActivePeriodo(
  budgets: AreaBudget[],
  requests: RequestLine[],
  currentPeriodo: string,
  fallbackPeriodo: string
): string {
  const hasMatchIn = (target: string): boolean => {
    if (budgets.some((b) => b.periodo === target || getCampaignFromMonth(b.periodo) === target)) {
      return true;
    }
    if (requests.some((r) => r.lotePeriodo === target || getCampaignFromMonth(r.lotePeriodo) === target)) {
      return true;
    }
    return false;
  };

  if (currentPeriodo && currentPeriodo !== 'ALL' && hasMatchIn(currentPeriodo)) {
    return currentPeriodo;
  }

  const campaignSet = new Set<string>();
  for (const b of budgets) {
    if (isCampaignCode(b.periodo)) campaignSet.add(b.periodo);
    else {
      const c = getCampaignFromMonth(b.periodo);
      if (c) campaignSet.add(c);
    }
  }
  for (const r of requests) {
    const c = getCampaignFromMonth(r.lotePeriodo);
    if (c) campaignSet.add(c);
  }

  if (campaignSet.size > 0) {
    return Array.from(campaignSet).sort().reverse()[0];
  }

  return currentPeriodo || fallbackPeriodo;
}


