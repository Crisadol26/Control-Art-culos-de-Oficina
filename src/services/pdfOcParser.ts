import {
  AppSettings,
  CropId,
  CurrencyCode,
  OrderType,
  PurchaseOrderLine,
} from '../core/types';
import {
  detectCropFromSedeOrSheet,
  normalizeCodeString,
  normalizeConsumerCode,
  normalizeToIsoDate,
  normalizeUnitPricePen,
  parseNumericValue,
} from '../core/calculations';

export interface PdfTextItem {
  str: string;
  x: number;
  y: number;
  width?: number;
}

interface VisualLine {
  y: number;
  items: PdfTextItem[];
  text: string;
}

function normAscii(val: string): string {
  return val
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');
}

/**
 * Extracts positioned text items per page from a PDF ArrayBuffer, 100% offline.
 * - Browser (Vite): bundles `pdf.worker.min.mjs` locally via `new URL(..., import.meta.url)`.
 * - Node (`tsx --test`): uses `pdfjs-dist/legacy/build/pdf.mjs` without network fetches.
 */
export async function extractPdfTextPages(buffer: ArrayBuffer): Promise<PdfTextItem[][]> {
  // Clone buffer so pdfjs worker transfer never detaches the caller's ArrayBuffer
  const bytes = new Uint8Array(buffer.slice(0));
  let pdfDoc: {
    numPages: number;
    getPage: (n: number) => Promise<{
      getTextContent: () => Promise<{ items: Array<Record<string, unknown>> }>;
    }>;
    destroy?: () => Promise<void>;
  };

  if (typeof window !== 'undefined') {
    const pdfjs = await import('pdfjs-dist');
    if (!pdfjs.GlobalWorkerOptions.workerSrc) {
      pdfjs.GlobalWorkerOptions.workerSrc = new URL(
        'pdfjs-dist/build/pdf.worker.min.mjs',
        import.meta.url
      ).toString();
    }
    const task = pdfjs.getDocument({ data: bytes });
    pdfDoc = (await task.promise) as unknown as typeof pdfDoc;
  } else {
    const pdfjs = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const task = pdfjs.getDocument({
      data: bytes,
      useWorkerFetch: false,
    });
    pdfDoc = (await task.promise) as unknown as typeof pdfDoc;
  }

  try {
    const pages: PdfTextItem[][] = [];
    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const page = await pdfDoc.getPage(p);
      const textContent = await page.getTextContent();
      const items: PdfTextItem[] = [];
      for (const raw of textContent.items) {
        if (typeof raw.str !== 'string') continue;
        const clean = raw.str.trim();
        if (!clean) continue;
        const transform = Array.isArray(raw.transform) ? raw.transform : [1, 0, 0, 1, 0, 0];
        const x = Number(Number(transform[4] ?? 0).toFixed(2));
        const y = Number(Number(transform[5] ?? 0).toFixed(2));
        const width = typeof raw.width === 'number' ? Number(raw.width.toFixed(2)) : undefined;
        items.push({ str: clean, x, y, width });
      }
      pages.push(items);
    }
    return pages;
  } finally {
    if (pdfDoc?.destroy) {
      try {
        await pdfDoc.destroy();
      } catch {
        // ignore cleanup errors
      }
    }
  }
}

function groupIntoVisualLines(items: PdfTextItem[], yTolerance = 4): VisualLine[] {
  const sorted = [...items].sort((a, b) => b.y - a.y || a.x - b.x);
  const lines: Array<{ y: number; items: PdfTextItem[] }> = [];

  for (const item of sorted) {
    const existing = lines.find((line) => Math.abs(line.y - item.y) <= yTolerance);
    if (existing) {
      existing.items.push(item);
    } else {
      lines.push({ y: item.y, items: [item] });
    }
  }

  return lines.map((line) => {
    const ordered = line.items.sort((a, b) => a.x - b.x);
    return {
      y: line.y,
      items: ordered,
      text: ordered.map((i) => i.str).join(' ').replace(/\s+/g, ' ').trim(),
    };
  });
}

const KNOWN_META_LABELS = [
  'PROVEEDOR',
  'R.U.C.',
  'R.U.C',
  'RUC',
  'DIRECCION',
  'CONTACTO',
  'TELEFONO/FAX',
  'TELEFONO',
  'PEDIDOS VINCULADOS',
  'FECHA',
  'SUCURSAL',
  'ALMACEN',
  'AREA',
  'MONEDA',
  'CONSUMIDOR',
  'COD.CONSUMIDOR',
  'COD CONSUMIDOR',
  'CENTRO DE COSTO',
  'CENTRO COSTO',
];

function isKnownMetaLabel(rawText: string): boolean {
  const clean = normAscii(rawText).replace(/[:]+$/, '').trim();
  return KNOWN_META_LABELS.includes(clean);
}

function extractInlineOrAdjacentField(
  lines: VisualLine[],
  labelRegex: RegExp,
  options?: { minX?: number; maxX?: number }
): string {
  for (const line of lines) {
    for (let idx = 0; idx < line.items.length; idx++) {
      const item = line.items[idx];
      if (options?.minX !== undefined && item.x < options.minX) continue;
      if (options?.maxX !== undefined && item.x > options.maxX) continue;

      const normStr = normAscii(item.str);
      const match = normStr.match(labelRegex);
      if (!match) continue;

      // Case 1: Value is embedded inside the same PDF text chunk (e.g., "FECHA: 20/10/2026")
      const remainder = item.str
        .slice(match[0].length)
        .replace(/^[\s:.-]+/, '')
        .trim();

      const valueParts: string[] = [];
      if (remainder) valueParts.push(remainder);

      for (let j = idx + 1; j < line.items.length; j++) {
        const next = line.items[j];
        if (options?.maxX !== undefined && next.x >= options.maxX) break;
        if (isKnownMetaLabel(next.str)) break;
        // Stop if another right-column label starts inside a left-column lookup
        const nextNorm = normAscii(next.str);
        if (
          /^(FECHA|SUCURSAL|ALMACEN|AREA|MONEDA|R\.?U\.?C\.?)\b/.test(nextNorm) &&
          next.x - item.x > 160
        ) {
          break;
        }
        valueParts.push(next.str);
      }

      const joined = valueParts.join(' ').replace(/^[:\s]+/, '').replace(/\s+/g, ' ').trim();
      if (joined) return joined;
    }
  }
  return '';
}

function detectOcNumber(lines: VisualLine[], fileName: string): string {
  const ocNumRegex = /^\d{3,5}[/-]\d{4,10}$/;

  for (let i = 0; i < Math.min(lines.length, 20); i++) {
    const normLine = normAscii(lines[i].text);
    if (normLine.includes('ORDEN DE COMPRA')) {
      for (let offset = 0; offset <= 3 && i + offset < lines.length; offset++) {
        const candidateLine = lines[i + offset];
        const hit = candidateLine.items.find(
          (it) => ocNumRegex.test(it.str.trim()) && it.x >= 300
        );
        if (hit) return hit.str.trim();
        const anyHit = candidateLine.items.find((it) => ocNumRegex.test(it.str.trim()));
        if (anyHit) return anyHit.str.trim();
      }
    }
  }

  for (let i = 0; i < Math.min(lines.length, 15); i++) {
    const hit = lines[i].items.find((it) => /^\d{3,5}\/\d{5,10}$/.test(it.str.trim()));
    if (hit) return hit.str.trim();
  }

  return fileName.replace(/\.[^.]+$/, '').trim();
}

function inferCropFromOcContext(params: {
  sucursal: string;
  almacen: string;
  codConsumidor: string;
  fileName: string;
  relativePath: string;
}): CropId {
  const combined = normAscii(
    `${params.sucursal} ${params.almacen} ${params.codConsumidor} ${params.fileName} ${params.relativePath}`
  );
  if (combined.includes('PISC') || combined.includes('ARAND') || combined.includes('ADMIN_CP')) {
    return 'ARANDANOS';
  }
  return detectCropFromSedeOrSheet(params.sucursal || params.almacen, params.fileName);
}

const FOOTER_LINE_REGEX =
  /\bVALOR\s+VENTA\b|\bSUB\s*TOTAL\b|\bSUBTOTAL\b|\bI\.?\s*G\.?\s*V\.?\b|\bOBSERVACIONES\b|\bCONDICIONES\s+DE\s+COMPRA\b|\/100\s+(SOLES|DOLARES|NUEVOS\s+SOLES)/i;

const PRODUCT_CODE_TOKEN_REGEX = /^\d{8,16}$/;
const NUMERIC_TOKEN_REGEX = /^-?\d{1,3}(?:[.,]\d{3})*(?:[.,]\d+)?$|^-?\d+(?:[.,]\d+)?$/;

function looksLikeNumericToken(s: string): boolean {
  const clean = s.replace(/^(?:S\/\.?|US\$|\$)\s*/i, '').trim();
  return NUMERIC_TOKEN_REGEX.test(clean);
}

interface ParsedPdfItemRow {
  codigoProducto: string;
  descripcion: string;
  um: string;
  cantidad: number;
  precioUnitarioOriginal: number;
  totalLinea: number;
}

function parseTableHeaderColumns(line: VisualLine): {
  codeX: number;
  descX: number;
  umX: number;
  qtyX: number;
  priceX: number;
  totalX: number;
} | null {
  const normText = normAscii(line.text);
  const hasCodigo = /\bCODIGO\b|\bIDPRODUCTO\b/.test(normText);
  const hasValueCol =
    /\bCANTIDAD\b|\bCANT\b/.test(normText) ||
    /\bP\.?\s*UNITARIO\b|\bPRECIO\b/.test(normText) ||
    /\bDESCRIPCION\b/.test(normText);
  if (!hasCodigo || !hasValueCol) return null;

  const findX = (re: RegExp, fallback: number): number => {
    const hit = line.items.find((it) => re.test(normAscii(it.str)));
    return hit ? hit.x : fallback;
  };

  const codeX = findX(/\bCODIGO\b|\bIDPRODUCTO\b/, 50);
  const descX = findX(/\bDESCRIPCION\b|\bPRODUCTO\b/, codeX + 95);
  const umX = findX(/^U\.?\s*M\.?$|\bUNIDAD\b|\bMEDIDA\b/, 360);
  const qtyX = findX(/\bCANTIDAD\b|\bCANT\b/, 390);
  const priceX = findX(/\bP\.?\s*UNIT|\bPRECIO\b/, 445);
  const totalX = findX(/\bTOTAL\b|\bIMPORTE\b/, 515);

  return { codeX, descX, umX, qtyX, priceX, totalX };
}

function parseItemRowFromLine(
  line: VisualLine,
  cols: { codeX: number; descX: number; umX: number; qtyX: number; priceX: number; totalX: number }
): ParsedPdfItemRow | null {
  // Locate the product code item (preferring near codeX)
  let codeItemIdx = -1;
  for (let i = 0; i < line.items.length; i++) {
    const it = line.items[i];
    const token = it.str.trim();
    if (PRODUCT_CODE_TOKEN_REGEX.test(token) && it.x < cols.umX - 20) {
      codeItemIdx = i;
      break;
    }
  }

  // Fallback: code might be inside a multi-token text chunk (e.g., "001 252404100083 PLUMON ... UND 41.000 2.9000 118.90")
  if (codeItemIdx === -1) {
    const tokens = line.text.split(/\s+/).filter(Boolean);
    const tokIdx = tokens.findIndex((t) => PRODUCT_CODE_TOKEN_REGEX.test(t));
    if (tokIdx === -1) return null;
    const codigoProducto = normalizeCodeString(tokens[tokIdx]);
    const rest = tokens.slice(tokIdx + 1);
    const numericTail: number[] = [];
    let tailEnd = rest.length;
    while (tailEnd > 0 && looksLikeNumericToken(rest[tailEnd - 1]) && numericTail.length < 3) {
      numericTail.unshift(parseNumericValue(rest[tailEnd - 1]));
      tailEnd--;
    }
    if (numericTail.length < 2) return null;
    const umCandidate =
      tailEnd > 0 && /^[A-Z0-9./]{1,8}$/i.test(rest[tailEnd - 1]) ? rest[tailEnd - 1].toUpperCase() : 'UND';
    const descEnd = umCandidate === rest[tailEnd - 1]?.toUpperCase() ? tailEnd - 1 : tailEnd;
    const descripcion = rest.slice(0, Math.max(0, descEnd)).join(' ').trim();
    const cantidad = numericTail.length >= 3 ? numericTail[0] : numericTail[0];
    const precioUnitarioOriginal = Number((numericTail.length >= 3 ? numericTail[1] : numericTail[1]).toFixed(4));
    const totalLinea = numericTail.length >= 3 ? numericTail[2] : Number((cantidad * precioUnitarioOriginal).toFixed(2));
    if (!codigoProducto || (cantidad <= 0 && precioUnitarioOriginal <= 0)) return null;
    return {
      codigoProducto,
      descripcion,
      um: umCandidate || 'UND',
      cantidad,
      precioUnitarioOriginal,
      totalLinea,
    };
  }

  const codeItem = line.items[codeItemIdx];
  const codigoProducto = normalizeCodeString(codeItem.str);

  // Split remaining items to the right of codeItem using column boundaries
  const rightItems = line.items.slice(codeItemIdx + 1);
  const umBoundLeft = cols.umX - 18;
  const qtyBoundLeft = Math.min(cols.qtyX - 14, (cols.umX + cols.qtyX) / 2);
  const priceBoundLeft = Math.min(cols.priceX - 10, (cols.qtyX + cols.priceX) / 2 + 8);
  const totalBoundLeft = Math.min(cols.totalX - 20, (cols.priceX + cols.totalX) / 2 + 5);

  const descParts: string[] = [];
  const umParts: string[] = [];
  const qtyParts: string[] = [];
  const priceParts: string[] = [];
  const totalParts: string[] = [];

  for (const it of rightItems) {
    if (it.x < umBoundLeft) {
      descParts.push(it.str);
    } else if (it.x < qtyBoundLeft && !looksLikeNumericToken(it.str)) {
      umParts.push(it.str);
    } else if (it.x < priceBoundLeft) {
      if (!looksLikeNumericToken(it.str) && umParts.length === 0) {
        umParts.push(it.str);
      } else {
        qtyParts.push(it.str);
      }
    } else if (it.x < totalBoundLeft) {
      priceParts.push(it.str);
    } else {
      totalParts.push(it.str);
    }
  }

  // Fallback if numeric items are right-aligned slightly outside estimated column windows
  let cantidad = qtyParts.length > 0 ? parseNumericValue(qtyParts.join('')) : 0;
  let precioUnitarioOriginal =
    priceParts.length > 0 ? Number(parseNumericValue(priceParts.join('')).toFixed(4)) : 0;
  let totalLinea = totalParts.length > 0 ? parseNumericValue(totalParts.join('')) : 0;

  if (cantidad <= 0 || precioUnitarioOriginal <= 0) {
    const rightNums = rightItems
      .filter((it) => it.x >= umBoundLeft && looksLikeNumericToken(it.str))
      .map((it) => parseNumericValue(it.str));
    if (rightNums.length >= 3) {
      cantidad = rightNums[0];
      precioUnitarioOriginal = Number(rightNums[1].toFixed(4));
      totalLinea = rightNums[2];
    } else if (rightNums.length === 2) {
      cantidad = rightNums[0];
      precioUnitarioOriginal = Number(rightNums[1].toFixed(4));
      totalLinea = Number((cantidad * precioUnitarioOriginal).toFixed(2));
    }
  }

  if (!codigoProducto || (cantidad <= 0 && precioUnitarioOriginal <= 0)) {
    return null;
  }

  return {
    codigoProducto,
    descripcion: descParts.join(' ').replace(/\s+/g, ' ').trim(),
    um: (umParts.join(' ').trim().toUpperCase() || 'UND').slice(0, 12),
    cantidad,
    precioUnitarioOriginal,
    totalLinea: totalLinea || Number((cantidad * precioUnitarioOriginal).toFixed(2)),
  };
}

function extractFooterTotals(allLines: VisualLine[]): {
  hasValorVenta: boolean;
  hasIgvLine: boolean;
  valorVenta: number;
  igvAmount: number;
  totalAmount: number;
} {
  let hasValorVenta = false;
  let hasIgvLine = false;
  let valorVenta = 0;
  let igvAmount = 0;
  let totalAmount = 0;

  const lastNumericOnLine = (line: VisualLine): number => {
    for (let i = line.items.length - 1; i >= 0; i--) {
      const s = line.items[i].str;
      if (s.includes('%')) continue;
      if (looksLikeNumericToken(s)) {
        return parseNumericValue(s);
      }
    }
    return 0;
  };

  for (const line of allLines) {
    const norm = normAscii(line.text);
    if (/\bVALOR\s+VENTA\b|\bSUB\s*TOTAL\b|\bSUBTOTAL\b/.test(norm)) {
      hasValorVenta = true;
      const val = lastNumericOnLine(line);
      if (val > 0) valorVenta = val;
    } else if (/\bI\.?\s*G\.?\s*V\.?\b/.test(norm)) {
      hasIgvLine = true;
      const val = lastNumericOnLine(line);
      if (val > 0) igvAmount = val;
    } else if (/\bTOTAL\b/.test(norm) && !/\bSUB\s*TOTAL\b/.test(norm) && !/\bCANTIDAD\b/.test(norm)) {
      const hasRightTotal = line.items.some((it) => normAscii(it.str) === 'TOTAL' && it.x >= 350);
      if (hasRightTotal) {
        const val = lastNumericOnLine(line);
        if (val > 0) totalAmount = val;
      }
    }
  }

  return { hasValorVenta, hasIgvLine, valorVenta, igvAmount, totalAmount };
}

export interface ParsedNisiraOcPdfResult {
  nroOc: string;
  fechaOc: string;
  proveedor: string;
  sucursal: string;
  almacen: string;
  area: string;
  moneda: CurrencyCode;
  igvIncluido: boolean;
  uvaLines: PurchaseOrderLine[];
  arandanosLines: PurchaseOrderLine[];
}

/**
 * Pure, synchronous parser for NISIRA Orden de Compra PDF pages (pre-extracted positioned text items).
 * Supports multi-page OCs, wrapped descriptions, PEN/USD currency, 4-decimal P.UNITARIO,
 * and automatic IGV detection (NISIRA OCs list Valor Venta sin IGV in table rows).
 */
export function parseNisiraOcPdfPages(params: {
  pages: PdfTextItem[][];
  fileName: string;
  relativePath?: string;
  fileId: string;
  pedidoCarpeta?: string;
  tipoPedido?: OrderType;
  settings: AppSettings;
}): ParsedNisiraOcPdfResult {
  const { pages, fileName, relativePath, fileId, pedidoCarpeta, tipoPedido, settings } = params;
  const pageVisualLines = pages.map((items) => groupIntoVisualLines(items));
  const firstPageLines = pageVisualLines[0] ?? [];
  const allLines = pageVisualLines.flat();

  const nroOc = detectOcNumber(firstPageLines.length > 0 ? firstPageLines : allLines, fileName);
  const proveedor =
    extractInlineOrAdjacentField(firstPageLines, /^PROVEEDOR\b/, { maxX: 340 }) ||
    'PROVEEDOR SIN ESPECIFICAR';
  const rawFecha = extractInlineOrAdjacentField(firstPageLines, /^FECHA\b/, { minX: 300 });
  const fechaOc = normalizeToIsoDate(rawFecha);
  const sucursal = extractInlineOrAdjacentField(firstPageLines, /^SUCURSAL\b/, { minX: 300 });
  const almacen = extractInlineOrAdjacentField(firstPageLines, /^ALMACEN\b/, { minX: 300 });
  const area = extractInlineOrAdjacentField(firstPageLines, /^AREA\b/, { minX: 300 });
  const rawMoneda = normAscii(extractInlineOrAdjacentField(firstPageLines, /^MONEDA\b/, { minX: 300 }));
  const moneda: CurrencyCode =
    rawMoneda.includes('DOL') || rawMoneda.includes('USD') || rawMoneda.includes('$') ? 'USD' : 'PEN';
  const codConsumidor = normalizeConsumerCode(
    extractInlineOrAdjacentField(allLines, /^(?:COD\.?\s*)?CONSUMIDOR\b|^CENTRO\s+(?:DE\s+)?COSTO\b/)
  );

  // Extract table rows across all pages
  const rawItems: ParsedPdfItemRow[] = [];
  for (const lines of pageVisualLines) {
    let activeCols: ReturnType<typeof parseTableHeaderColumns> = null;
    for (const line of lines) {
      if (!activeCols) {
        const detected = parseTableHeaderColumns(line);
        if (detected) activeCols = detected;
        continue;
      }

      const normLine = normAscii(line.text);
      if (FOOTER_LINE_REGEX.test(normLine)) {
        break;
      }
      if (line.items.some((it) => normAscii(it.str) === 'TOTAL' && it.x >= 350)) {
        break;
      }

      const parsedRow = parseItemRowFromLine(line, activeCols);
      if (parsedRow) {
        rawItems.push(parsedRow);
      } else if (rawItems.length > 0) {
        // Wrapped multi-line description continuation inside description column
        const descContinuation = line.items
          .filter((it) => it.x >= activeCols!.codeX && it.x < activeCols!.umX - 10)
          .map((it) => it.str)
          .join(' ')
          .trim();
        const hasRightNumbers = line.items.some(
          (it) => it.x >= activeCols!.umX - 10 && looksLikeNumericToken(it.str)
        );
        if (descContinuation && !hasRightNumbers && !/^(NOTA|FORMA DE PAGO|PLAZO|LUGAR)/i.test(normLine)) {
          const prev = rawItems[rawItems.length - 1];
          prev.descripcion = `${prev.descripcion} ${descContinuation}`.replace(/\s+/g, ' ').trim();
        }
      }
    }
  }

  // Determine whether unit prices in table include IGV
  const footer = extractFooterTotals(allLines);
  const sumItems = rawItems.reduce((acc, it) => acc + it.cantidad * it.precioUnitarioOriginal, 0);
  let igvIncluido = false;
  if (footer.hasValorVenta && footer.hasIgvLine && footer.valorVenta > 0) {
    const diffValorVenta = Math.abs(sumItems - footer.valorVenta);
    const diffTotal = footer.totalAmount > 0 ? Math.abs(sumItems - footer.totalAmount) : Number.POSITIVE_INFINITY;
    igvIncluido = diffTotal < diffValorVenta && diffTotal <= Math.max(0.5, footer.totalAmount * 0.02);
  }

  const crop = inferCropFromOcContext({
    sucursal,
    almacen,
    codConsumidor,
    fileName,
    relativePath: relativePath ?? fileName,
  });

  const uvaLines: PurchaseOrderLine[] = [];
  const arandanosLines: PurchaseOrderLine[] = [];

  rawItems.forEach((item, idx) => {
    const precioUnitarioPen = normalizeUnitPricePen({
      unitPrice: item.precioUnitarioOriginal,
      currency: moneda,
      exchangeRate: settings.tipoCambioUsdPen,
      igvIncluded: igvIncluido,
      targetWithIgv: settings.normalizarConIgv,
      igvPct: settings.igvPct,
    });

    const line: PurchaseOrderLine = {
      id: `${fileId}-pdf-${idx + 1}`,
      fileId,
      archivoOrigen: relativePath ?? fileName,
      nroOc,
      fechaOc,
      proveedor,
      codigoProducto: item.codigoProducto,
      descripcion: item.descripcion,
      um: item.um,
      cantidad: item.cantidad,
      precioUnitarioOriginal: item.precioUnitarioOriginal,
      moneda,
      igvIncluido,
      precioUnitarioPen,
      tipoCambioUsado: settings.tipoCambioUsdPen,
      codConsumidor: codConsumidor || undefined,
      area: area ? area.toUpperCase() : undefined,
      periodo: fechaOc.slice(0, 7),
      pedidoCarpeta,
      tipoPedido,
    };

    if (crop === 'ARANDANOS') arandanosLines.push(line);
    else uvaLines.push(line);
  });

  return {
    nroOc,
    fechaOc,
    proveedor,
    sucursal,
    almacen,
    area,
    moneda,
    igvIncluido,
    uvaLines,
    arandanosLines,
  };
}

/**
 * Async convenience helper that extracts positioned text from a NISIRA OC PDF ArrayBuffer
 * and parses it into normalized PurchaseOrderLine records.
 */
export async function parseNisiraOcPdfBuffer(params: {
  buffer: ArrayBuffer;
  fileName: string;
  relativePath?: string;
  fileId: string;
  pedidoCarpeta?: string;
  tipoPedido?: OrderType;
  settings: AppSettings;
}): Promise<ParsedNisiraOcPdfResult> {
  const pages = await extractPdfTextPages(params.buffer);
  return parseNisiraOcPdfPages({
    pages,
    fileName: params.fileName,
    relativePath: params.relativePath,
    fileId: params.fileId,
    pedidoCarpeta: params.pedidoCarpeta,
    tipoPedido: params.tipoPedido,
    settings: params.settings,
  });
}
