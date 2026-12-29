import ExcelJS from 'exceljs';
import {
  AreaMaster,
  CatalogProduct,
  LA_ESPERANZA_SUBSEDES,
  OFFICIAL_CONSUMERS_ARANDANOS,
  OFFICIAL_CONSUMERS_UVA,
  PISCO_SUBSEDES,
  RequestLine,
  SUGGESTED_COLORS,
  UNIFIED_TEMPLATE_SHEETS_ARANDANOS,
  UNIFIED_TEMPLATE_SHEETS_UVA,
  USER_FORMAT_HEADERS,
} from '../core/types';
import { formatDatePe, normalizeCodeString } from '../core/calculations';

export interface TemplateGenerationOptions {
  onlyUtilesAndLimpieza: boolean;
  protectFormulaCells: boolean;
  campanaMes: string;
  gerencias: string[];
  areasUva: AreaMaster[];
  areasArandanos: AreaMaster[];
  catalog: CatalogProduct[];
}

const NAVY_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FF0F2942' } };
const EMERALD_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FF0F766E' } };
const BLUEBERRY_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FF1E3A5F' } };
const LIGHT_SLATE_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FFF1F5F9' } };
const INPUT_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FFFFFFFF' } };
const INPUT_HIGHLIGHT_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FFFEFCE8' } };
const HEADER_SUB_FILL = { type: 'pattern' as const, pattern: 'solid' as const, fgColor: { argb: 'FFE2E8F0' } };

const THIN_BORDER = {
  top: { style: 'thin' as const, color: { argb: 'FFCBD5E1' } },
  left: { style: 'thin' as const, color: { argb: 'FFCBD5E1' } },
  bottom: { style: 'thin' as const, color: { argb: 'FFCBD5E1' } },
  right: { style: 'thin' as const, color: { argb: 'FFCBD5E1' } },
};

/**
 * Generates ONE SINGLE UNIFIED .xlsx workbook containing:
 * - 8 Uva sheets: PACKING, ADM, CASUARINAS, CHALLAPAMPA, EL ARENAL, LOS LAURELES, MILAGRITOS, LA ESPERANZA
 *   (LA ESPERANZA is a single sheet where column SEDE has dropdown LA ESPERANZA 1 / 2 / 3)
 * - 1 Arándanos sheet: PISCO (the only fundo of Arándanos, with Arándanos' 46 areas and
 *   column SEDE dropdown PISCO CAMPO / PISCO PACKING)
 * - Hidden CATALOGO and MAESTROS sheets with classic INDEX/MATCH formulas (Excel 2010+ compatible).
 */
export async function generateOfficialTemplateWorkbook(
  options: TemplateGenerationOptions
): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'ControlÚtiles NISIRA';
  wb.created = new Date();

  // Deduplicate and filter catalog
  const dedupCatMap = new Map<string, CatalogProduct>();
  for (const p of options.catalog) {
    if (!p.activo) continue;
    if (
      options.onlyUtilesAndLimpieza &&
      p.familia !== 'UTILES_OFICINA' &&
      p.familia !== 'LIMPIEZA_COMPUTO'
    ) {
      continue;
    }
    const code = normalizeCodeString(p.idProducto);
    if (code && !dedupCatMap.has(code)) {
      dedupCatMap.set(code, p);
    }
  }
  const filteredCatalog = Array.from(dedupCatMap.values()).sort((a, b) =>
    a.dscProducto.localeCompare(b.dscProducto)
  );

  const safeCatalog: CatalogProduct[] =
    filteredCatalog.length > 0
      ? filteredCatalog
      : [
          {
            idProducto: '252404100056',
            dscProducto: 'SIN PRODUCTOS EN FILTRO',
            idMedida: 'UND',
            precioMex: 0,
            precioMexCurrency: 'USD',
            precioPresupuestadoPen: 0,
            familia: 'UTILES_OFICINA',
            activo: true,
          },
        ];

  const uniqueAreasUva = Array.from(
    new Set(options.areasUva.map((a) => a.area.trim()).filter(Boolean))
  ).sort((a, b) => a.localeCompare(b));

  const uniqueAreasAra = Array.from(
    new Set(options.areasArandanos.map((a) => a.area.trim()).filter(Boolean))
  ).sort((a, b) => a.localeCompare(b));

  const safeGerencias = options.gerencias.length > 0 ? options.gerencias : ['GAF'];
  const safeAreasUva = uniqueAreasUva.length > 0 ? uniqueAreasUva : ['Administración'];
  const safeAreasAra = uniqueAreasAra.length > 0 ? uniqueAreasAra : ['Administracion de Personal'];

  // 1. INSTRUCCIONES tab
  const wsInst = wb.addWorksheet('INSTRUCCIONES', {
    views: [{ showGridLines: true }],
  });
  wsInst.columns = [
    { width: 4 },
    { width: 32 },
    { width: 82 },
  ];

  wsInst.mergeCells('B2:C2');
  const titleCell = wsInst.getCell('B2');
  titleCell.value = 'FORMATO UNIFICADO DE SOLICITUD DE ÚTILES Y LIMPIEZA (UVA + ARÁNDANOS) — NISIRA';
  titleCell.font = { name: 'Calibri', size: 14, bold: true, color: { argb: 'FFFFFFFF' } };
  titleCell.fill = NAVY_FILL;
  titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  wsInst.getRow(2).height = 32;

  wsInst.mergeCells('B3:C3');
  const subCell = wsInst.getCell('B3');
  subCell.value = `Campaña / Periodo: ${options.campanaMes}   |   Catálogo: ${safeCatalog.length} productos   |   Áreas Uva: ${safeAreasUva.length}   |   Áreas Arándanos (Pisco): ${safeAreasAra.length}`;
  subCell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF0F2942' } };
  subCell.fill = HEADER_SUB_FILL;
  subCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  wsInst.getRow(3).height = 22;

  const steps = [
    [
      'PASO 1 — Un solo archivo para Uva y Arándanos',
      'Este archivo reúne los 7 fundos operativos de Uva (PACKING, CASUARINAS, CHALLAPAMPA, EL ARENAL, LOS LAURELES, MILAGRITOS y LA ESPERANZA) y el fundo PISCU (único fundo de Arándanos). No incluye pestaña ADM: las solicitudes de oficina/ADM se reclasifican internamente por Logística según área.',
    ],
    [
      'PASO 2 — La Esperanza (1, 2 o 3) y Piscu (Campo o Packing)',
      'En la hoja LA ESPERANZA (Uva), elija en la columna SEDE (celdas I11:I60) si corresponde a LA ESPERANZA 1, LA ESPERANZA 2 o LA ESPERANZA 3. En la hoja PISCU (Arándanos), elija obligatoriamente en la columna SEDE entre PISCU CAMPO (consumidor ADMIN_CP) o PISCU PACKING (consumidor ADMIN_PL).',
    ],
    [
      'PASO 3 — Complete cabecera, elija productos del desplegable y envíe',
      'Complete SOLICITANTE (C6), GERENCIA (C7) y ÁREA (C8). En PRODUCTO (C11:C60), elija únicamente de la lista desplegable para que CODIGO (12 dígitos) y U.M. se calculen automáticamente con INDEX/MATCH. Ingrese CANTIDAD (> 0) y COLOR solo cuando aplique.',
    ],
  ];

  steps.forEach(([stepTitle, desc], idx) => {
    const r = 5 + idx * 2;
    const cTitle = wsInst.getCell(`B${r}`);
    cTitle.value = stepTitle;
    cTitle.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cTitle.fill = EMERALD_FILL;
    cTitle.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true, indent: 1 };
    cTitle.border = THIN_BORDER;

    const cDesc = wsInst.getCell(`C${r}`);
    cDesc.value = desc;
    cDesc.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
    cDesc.fill = LIGHT_SLATE_FILL;
    cDesc.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    cDesc.border = THIN_BORDER;
    wsInst.getRow(r).height = 52;
  });

  // Consumer reference table inside INSTRUCCIONES
  wsInst.getCell('B12').value = 'CULTIVO / SEDE';
  wsInst.getCell('C12').value = 'CONSUMIDOR NISIRA ASIGNADO POR FUNDO';
  wsInst.getCell('B12').font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
  wsInst.getCell('C12').font = { bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
  wsInst.getCell('B12').fill = NAVY_FILL;
  wsInst.getCell('C12').fill = NAVY_FILL;
  wsInst.getRow(12).height = 22;

  const consumerRows: Array<[string, string]> = [
    ...Object.entries(OFFICIAL_CONSUMERS_UVA).map(([s, c]): [string, string] => [`UVA · ${s}`, c]),
    ...Object.entries(OFFICIAL_CONSUMERS_ARANDANOS).map(([s, c]): [string, string] => [`ARÁNDANOS · ${s}`, c]),
  ];
  consumerRows.forEach(([label, cons], idx) => {
    const r = 13 + idx;
    const c1 = wsInst.getCell(`B${r}`);
    const c2 = wsInst.getCell(`C${r}`);
    c1.value = label;
    c2.value = cons;
    c1.font = { size: 9, bold: true, color: { argb: 'FF0F2942' } };
    c2.font = { name: 'Consolas', size: 9, color: { argb: 'FF0F766E' } };
    c1.border = THIN_BORDER;
    c2.border = THIN_BORDER;
    wsInst.getRow(r).height = 18;
  });

  // 2. Hidden CATALOGO sheet
  const wsCat = wb.addWorksheet('CATALOGO', { state: 'hidden' });
  wsCat.columns = [
    { header: 'IDPRODUCTO', key: 'idProducto', width: 16 },
    { header: 'DSC_PRODUCTO', key: 'dscProducto', width: 58 },
    { header: 'IDMEDIDA', key: 'idMedida', width: 10 },
    { header: 'FAMILIA', key: 'familia', width: 20 },
    { header: 'PRECIO_PEN', key: 'precioPen', width: 14 },
  ];
  safeCatalog.forEach((p) => {
    const row = wsCat.addRow({
      idProducto: normalizeCodeString(p.idProducto),
      dscProducto: p.dscProducto.trim(),
      idMedida: p.idMedida.trim(),
      familia: p.familia,
      precioPen: p.precioPresupuestadoPen,
    });
    row.getCell(1).numFmt = '0';
  });
  const catEndRow = safeCatalog.length + 1;

  // 3. Hidden MAESTROS sheet
  // Col A: GERENCIAS
  // Col B: AREAS_UVA (56)
  // Col C: COLORES
  // Col D: SEDES_LA_ESPERANZA (LA ESPERANZA 1, 2, 3)
  // Col E: AREAS_ARANDANOS (46)
  // Col F: SEDES_PISCO (PISCO CAMPO, PISCO PACKING)
  const wsMaestros = wb.addWorksheet('MAESTROS', { state: 'hidden' });
  wsMaestros.getCell('A1').value = 'GERENCIAS';
  wsMaestros.getCell('B1').value = 'AREAS_UVA';
  wsMaestros.getCell('C1').value = 'COLORES';
  wsMaestros.getCell('D1').value = 'SEDES_LA_ESPERANZA';
  wsMaestros.getCell('E1').value = 'AREAS_ARANDANOS';
  wsMaestros.getCell('F1').value = 'SEDES_PISCO';

  const maxMasterRows = Math.max(
    safeGerencias.length,
    safeAreasUva.length,
    SUGGESTED_COLORS.length,
    LA_ESPERANZA_SUBSEDES.length,
    safeAreasAra.length,
    PISCO_SUBSEDES.length
  );
  for (let i = 0; i < maxMasterRows; i++) {
    if (safeGerencias[i]) wsMaestros.getCell(`A${i + 2}`).value = safeGerencias[i];
    if (safeAreasUva[i]) wsMaestros.getCell(`B${i + 2}`).value = safeAreasUva[i];
    if (SUGGESTED_COLORS[i]) wsMaestros.getCell(`C${i + 2}`).value = SUGGESTED_COLORS[i];
    if (LA_ESPERANZA_SUBSEDES[i]) wsMaestros.getCell(`D${i + 2}`).value = LA_ESPERANZA_SUBSEDES[i];
    if (safeAreasAra[i]) wsMaestros.getCell(`E${i + 2}`).value = safeAreasAra[i];
    if (PISCO_SUBSEDES[i]) wsMaestros.getCell(`F${i + 2}`).value = PISCO_SUBSEDES[i];
  }
  const gerEndRow = safeGerencias.length + 1;
  const areaUvaEndRow = safeAreasUva.length + 1;
  const colorEndRow = SUGGESTED_COLORS.length + 1;
  const esperanzaEndRow = LA_ESPERANZA_SUBSEDES.length + 1;
  const areaAraEndRow = safeAreasAra.length + 1;
  const piscoEndRow = PISCO_SUBSEDES.length + 1;

  interface SheetSpec {
    sheetName: string;
    crop: 'UVA' | 'ARANDANOS';
    sedeDropdownFormula?: string;
    sedeHint?: string;
  }

  const allSheetSpecs: SheetSpec[] = [
    ...UNIFIED_TEMPLATE_SHEETS_UVA.map((sheetName): SheetSpec => {
      if (sheetName === 'LA ESPERANZA') {
        return {
          sheetName,
          crop: 'UVA',
          sedeDropdownFormula: `MAESTROS!$D$2:$D$${esperanzaEndRow}`,
          sedeHint: 'En la columna SEDE (I11:I60) seleccione LA ESPERANZA 1, LA ESPERANZA 2 o LA ESPERANZA 3.',
        };
      }
      return { sheetName, crop: 'UVA' };
    }),
    ...UNIFIED_TEMPLATE_SHEETS_ARANDANOS.map((sheetName): SheetSpec => ({
      sheetName,
      crop: 'ARANDANOS',
      sedeDropdownFormula: `MAESTROS!$F$2:$F$${piscoEndRow}`,
      sedeHint:
        'Cultivo ARÁNDANOS · En la columna SEDE (I11:I60) elija PISCU CAMPO (ADMIN_CP) o PISCU PACKING (ADMIN_PL).',
    })),
  ];

  // 4. Create all 8 operational sheets (7 Uva + 1 Piscu Arándanos; ADM omitted by design)
  for (const spec of allSheetSpecs) {
    const ws = wb.addWorksheet(spec.sheetName.slice(0, 31), {
      views: [{ state: 'frozen', xSplit: 1, ySplit: 10, activeCell: 'C6' }],
    });

    const isArandanos = spec.crop === 'ARANDANOS';
    const areaRangeFormula = isArandanos
      ? `MAESTROS!$E$2:$E$${areaAraEndRow}`
      : `MAESTROS!$B$2:$B$${areaUvaEndRow}`;

    ws.columns = [
      { width: 3 },  // A spacer
      { width: 16 }, // B CODIGO
      { width: 48 }, // C PRODUCTO
      { width: 9 },  // D U.M.
      { width: 12 }, // E CANTIDAD
      { width: 24 }, // F RESPONSABLE
      { width: 22 }, // G GERENCIA / SUB GERENCIA
      { width: 30 }, // H ÁREA
      { width: 19 }, // I SEDE
      { width: 15 }, // J COLOR
    ];

    // Title Banner
    ws.mergeCells('B2:J2');
    const banner = ws.getCell('B2');
    banner.value = isArandanos
      ? `SOLICITUD DE ÚTILES E INSUMOS (ARÁNDANOS) — FUNDO ${spec.sheetName} (CAMPO / PACKING)`
      : `SOLICITUD DE ÚTILES E INSUMOS (UVA) — SEDE ${spec.sheetName}`;
    banner.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
    banner.fill = isArandanos ? BLUEBERRY_FILL : NAVY_FILL;
    banner.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    ws.getRow(2).height = 28;

    ws.mergeCells('B3:J3');
    const note = ws.getCell('B3');
    note.value =
      spec.sedeHint ??
      'Complete celdas blancas (Solicitante, Gerencia, Área, Producto, Cantidad y Color). Las celdas sombreadas se calculan automáticamente.';
    note.font = { name: 'Calibri', size: 9, italic: true, color: { argb: 'FF334155' } };
    note.fill = HEADER_SUB_FILL;
    note.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
    ws.getRow(3).height = 19;

    // Header block (Rows 6-8)
    const headerMeta: Array<[string, string, string, string, boolean]> = [
      ['B6', 'SOLICITANTE', 'C6', '', false],
      ['B7', 'GERENCIA / SUB GERENCIA', 'C7', '', false],
      ['B8', isArandanos ? 'ÁREA (ARÁNDANOS)' : 'ÁREA (UVA)', 'C8', '', false],
      ['F6', 'FECHA SOLICITUD', 'G6', formatDatePe(new Date().toISOString().slice(0, 10)), false],
      ['F7', 'CAMPAÑA / MES', 'G7', options.campanaMes, false],
      ['F8', 'ÍTEMS INGRESADOS', 'G8', '', true],
    ];

    for (const [labelRef, labelText, valRef, initVal, isFormula] of headerMeta) {
      const lc = ws.getCell(labelRef);
      lc.value = labelText;
      lc.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      lc.fill = EMERALD_FILL;
      lc.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
      lc.border = THIN_BORDER;

      const vc = ws.getCell(valRef);
      if (isFormula) {
        vc.value = { formula: 'COUNTA(C11:C60)' };
        vc.fill = LIGHT_SLATE_FILL;
        vc.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F2942' } };
        vc.protection = { locked: true };
      } else {
        vc.value = initVal;
        vc.fill = INPUT_FILL;
        vc.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
        vc.protection = { locked: false };
      }
      vc.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
      vc.border = THIN_BORDER;
    }

    ws.mergeCells('C6:E6');
    ws.mergeCells('C7:E7');
    ws.mergeCells('C8:E8');
    ws.mergeCells('G6:H6');
    ws.mergeCells('G7:H7');
    ws.mergeCells('G8:H8');
    ws.getRow(6).height = 22;
    ws.getRow(7).height = 22;
    ws.getRow(8).height = 22;

    // Dropdowns on C7 (7 Gerencias) and C8 (Crop-specific Areas)
    ws.getCell('C7').dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: [`MAESTROS!$A$2:$A$${gerEndRow}`],
      showErrorMessage: true,
      errorTitle: 'Gerencia inválida',
      error: 'Seleccione una Gerencia oficial de la lista desplegable.',
    };
    ws.getCell('C8').dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: [areaRangeFormula],
      showErrorMessage: true,
      errorTitle: 'Área inválida',
      error: `Seleccione un Área oficial de ${isArandanos ? 'Arándanos' : 'Uva'} de la lista desplegable.`,
    };

    // Row 10: 9 Exact mandatory headers in order (B10:J10)
    ws.getRow(10).height = 26;
    USER_FORMAT_HEADERS.forEach((h, i) => {
      const cell = ws.getCell(10, i + 2);
      cell.value = h;
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = isArandanos ? BLUEBERRY_FILL : NAVY_FILL;
      cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
      cell.border = THIN_BORDER;
      cell.protection = { locked: true };
    });

    // Rows 11 to 60 (50 rows per sheet)
    const escapedSede = spec.sheetName.replace(/"/g, '""');
    for (let r = 11; r <= 60; r++) {
      ws.getRow(r).height = 20;

      // B: CODIGO (Formula INDEX/MATCH, 12-digit format '0')
      const cCod = ws.getCell(`B${r}`);
      cCod.value = {
        formula: `IF(C${r}="","",IFERROR(INDEX(CATALOGO!$A$2:$A$${catEndRow},MATCH(C${r},CATALOGO!$B$2:$B$${catEndRow},0)),""))`,
      };
      cCod.numFmt = '0';
      cCod.fill = LIGHT_SLATE_FILL;
      cCod.font = { name: 'Consolas', size: 9, color: { argb: 'FF0F2942' } };
      cCod.alignment = { vertical: 'middle', horizontal: 'center' };
      cCod.border = THIN_BORDER;
      cCod.protection = { locked: true };

      // C: PRODUCTO (Dropdown from CATALOGO)
      const cProd = ws.getCell(`C${r}`);
      cProd.fill = INPUT_FILL;
      cProd.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cProd.alignment = { vertical: 'middle', horizontal: 'left' };
      cProd.border = THIN_BORDER;
      cProd.protection = { locked: false };
      cProd.dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: [`CATALOGO!$B$2:$B$${catEndRow}`],
        showErrorMessage: true,
        errorStyle: 'stop',
        errorTitle: 'Producto fuera de catálogo',
        error: 'Seleccione un producto válido del catálogo desplegable.',
      };

      // D: U.M. (Formula INDEX/MATCH)
      const cUm = ws.getCell(`D${r}`);
      cUm.value = {
        formula: `IF(C${r}="","",IFERROR(INDEX(CATALOGO!$C$2:$C$${catEndRow},MATCH(C${r},CATALOGO!$B$2:$B$${catEndRow},0)),""))`,
      };
      cUm.fill = LIGHT_SLATE_FILL;
      cUm.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FF334155' } };
      cUm.alignment = { vertical: 'middle', horizontal: 'center' };
      cUm.border = THIN_BORDER;
      cUm.protection = { locked: true };

      // E: CANTIDAD (Whole integer > 0)
      const cCant = ws.getCell(`E${r}`);
      cCant.numFmt = '#,##0';
      cCant.fill = INPUT_FILL;
      cCant.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cCant.alignment = { vertical: 'middle', horizontal: 'right' };
      cCant.border = THIN_BORDER;
      cCant.protection = { locked: false };
      cCant.dataValidation = {
        type: 'whole',
        operator: 'greaterThan',
        allowBlank: true,
        formulae: [0],
        showErrorMessage: true,
        errorStyle: 'stop',
        errorTitle: 'Cantidad inválida',
        error: 'Ingrese un número entero mayor a 0.',
      };

      // F: RESPONSABLE
      const cResp = ws.getCell(`F${r}`);
      cResp.value = { formula: `IF(C${r}="","",$C$6)` };
      cResp.fill = LIGHT_SLATE_FILL;
      cResp.font = { name: 'Calibri', size: 9, color: { argb: 'FF475569' } };
      cResp.alignment = { vertical: 'middle', horizontal: 'left' };
      cResp.border = THIN_BORDER;
      cResp.protection = { locked: true };

      // G: GERENCIA / SUB GERENCIA
      const cGer = ws.getCell(`G${r}`);
      cGer.value = { formula: `IF(C${r}="","",$C$7)` };
      cGer.fill = LIGHT_SLATE_FILL;
      cGer.font = { name: 'Calibri', size: 9, color: { argb: 'FF475569' } };
      cGer.alignment = { vertical: 'middle', horizontal: 'center' };
      cGer.border = THIN_BORDER;
      cGer.protection = { locked: true };

      // H: ÁREA
      const cArea = ws.getCell(`H${r}`);
      cArea.value = { formula: `IF(C${r}="","",$C$8)` };
      cArea.fill = LIGHT_SLATE_FILL;
      cArea.font = { name: 'Calibri', size: 9, color: { argb: 'FF475569' } };
      cArea.alignment = { vertical: 'middle', horizontal: 'left' };
      cArea.border = THIN_BORDER;
      cArea.protection = { locked: true };

      // I: SEDE
      const cSede = ws.getCell(`I${r}`);
      if (spec.sedeDropdownFormula) {
        // Selectable dropdown cell for LA ESPERANZA (1/2/3) and PISCO (CAMPO/PACKING)
        cSede.fill = INPUT_HIGHLIGHT_FILL;
        cSede.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F2942' } };
        cSede.alignment = { vertical: 'middle', horizontal: 'center' };
        cSede.border = THIN_BORDER;
        cSede.protection = { locked: false };
        cSede.dataValidation = {
          type: 'list',
          allowBlank: true,
          formulae: [spec.sedeDropdownFormula],
          showErrorMessage: true,
          errorStyle: 'stop',
          errorTitle: 'Seleccione sub-sede válida',
          error: isArandanos
            ? 'Elija PISCO CAMPO o PISCO PACKING de la lista desplegable.'
            : 'Elija LA ESPERANZA 1, LA ESPERANZA 2 o LA ESPERANZA 3 de la lista desplegable.',
        };
      } else {
        cSede.value = { formula: `IF(C${r}="","","${escapedSede}")` };
        cSede.fill = LIGHT_SLATE_FILL;
        cSede.font = { name: 'Calibri', size: 9, color: { argb: 'FF475569' } };
        cSede.alignment = { vertical: 'middle', horizontal: 'center' };
        cSede.border = THIN_BORDER;
        cSede.protection = { locked: true };
      }

      // J: COLOR (Non-blocking suggested list)
      const cColor = ws.getCell(`J${r}`);
      cColor.fill = INPUT_FILL;
      cColor.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cColor.alignment = { vertical: 'middle', horizontal: 'center' };
      cColor.border = THIN_BORDER;
      cColor.protection = { locked: false };
      cColor.dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: [`MAESTROS!$C$2:$C$${colorEndRow}`],
        showErrorMessage: true,
        errorStyle: 'information',
        errorTitle: 'Color sugerido',
        error: 'Puede usar un color de la lista o ingresar uno personalizado si aplica.',
      };
    }

    if (options.protectFormulaCells) {
      await ws.protect('', {
        selectLockedCells: true,
        selectUnlockedCells: true,
        formatCells: false,
        insertRows: false,
        deleteRows: false,
      });
    }
  }

  return wb.xlsx.writeBuffer();
}

export async function generateConsolidadoWorkbook(requests: RequestLine[]): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'ControlÚtiles NISIRA';
  const ws = wb.addWorksheet('CONSOLIDADO', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  const headers = [
    'PERIODO',
    'LOTE',
    'FECHA',
    'CODIGO',
    'PRODUCTO',
    'U.M.',
    'CANTIDAD',
    'RESPONSABLE',
    'GERENCIA',
    'ÁREA',
    'SEDE',
    'COLOR',
    'DESTINO',
    'ESTADO',
    'PRECIO PRESUP. (S/)',
    'PRECIO REAL OC (S/)',
    'MONTO APLICADO (S/)',
    'NRO OC',
    'ARCHIVO ORIGEN',
  ];

  ws.columns = headers.map((h) => ({ header: h, width: h === 'PRODUCTO' ? 44 : 18 }));
  ws.getRow(1).eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = NAVY_FILL;
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
  });

  for (const r of requests) {
    const appliedPrice = r.precioRealOcPen ?? r.precioPresupuestadoPen;
    const row = ws.addRow([
      r.lotePeriodo,
      r.loteEtiqueta,
      formatDatePe(r.fechaSolicitud),
      normalizeCodeString(r.codigo),
      r.producto,
      r.um,
      r.cantidad,
      r.responsable,
      r.gerencia,
      r.area,
      r.sede,
      r.color,
      r.destino,
      r.estado,
      r.precioPresupuestadoPen,
      r.precioRealOcPen ?? '',
      Number((r.cantidad * appliedPrice).toFixed(2)),
      r.ocVinculada ?? '',
      r.archivoOrigen,
    ]);
    row.getCell(4).numFmt = '0';
    row.getCell(15).numFmt = '#,##0.00';
    row.getCell(16).numFmt = '#,##0.00';
    row.getCell(17).numFmt = '#,##0.00';
  }

  return wb.xlsx.writeBuffer();
}
