import ExcelJS from 'exceljs';
import {
  AreaBudget,
  AreaMaster,
  CatalogProduct,
  LA_ESPERANZA_SUBSEDES,
  NisiraEquivalence,
  OFFICIAL_CONSUMERS_ARANDANOS,
  OFFICIAL_CONSUMERS_UVA,
  OFFICIAL_GERENCIAS,
  PISCO_SUBSEDES,
  RequestLine,
  SUGGESTED_COLORS,
  UNIFIED_TEMPLATE_SHEETS_ARANDANOS,
  UNIFIED_TEMPLATE_SHEETS_UVA,
  USER_FORMAT_HEADERS,
} from '../core/types';
import {
  formatDatePe,
  normalizeCampaignCode,
  normalizeCodeString,
  normalizeConsumerCode,
} from '../core/calculations';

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

export type MasterTemplateFillMode = 'EMPTY_WITH_EXAMPLES' | 'PREFILL_CURRENT';

export interface MasterCatalogTemplateOptions {
  mode: MasterTemplateFillMode;
  catalog?: CatalogProduct[];
}

export interface MasterEquivalencesTemplateOptions {
  mode: MasterTemplateFillMode;
  equivalencesUva?: NisiraEquivalence[];
  equivalencesArandanos?: NisiraEquivalence[];
}

export interface MasterBudgetTemplateOptions {
  mode: MasterTemplateFillMode;
  campana: string;
  gerencias?: string[];
  budgetsUva?: AreaBudget[];
  budgetsArandanos?: AreaBudget[];
}

function addMasterInstructionsSheet(
  wb: ExcelJS.Workbook,
  title: string,
  subtitle: string,
  rows: Array<[string, string]>
) {
  const ws = wb.addWorksheet('INSTRUCCIONES', {
    views: [{ showGridLines: true }],
  });
  ws.columns = [
    { width: 4 },
    { width: 32 },
    { width: 84 },
  ];

  ws.mergeCells('B2:C2');
  const tCell = ws.getCell('B2');
  tCell.value = title;
  tCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  tCell.fill = NAVY_FILL;
  tCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(2).height = 30;

  ws.mergeCells('B3:C3');
  const sCell = ws.getCell('B3');
  sCell.value = subtitle;
  sCell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF0F2942' } };
  sCell.fill = HEADER_SUB_FILL;
  sCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(3).height = 22;

  rows.forEach(([label, detail], i) => {
    const r = 5 + i;
    const c1 = ws.getCell(`B${r}`);
    const c2 = ws.getCell(`C${r}`);
    c1.value = label;
    c2.value = detail;
    c1.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    c1.fill = EMERALD_FILL;
    c1.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true, indent: 1 };
    c1.border = THIN_BORDER;

    c2.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
    c2.fill = LIGHT_SLATE_FILL;
    c2.alignment = { vertical: 'middle', horizontal: 'left', wrapText: true };
    c2.border = THIN_BORDER;
    ws.getRow(r).height = 36;
  });
}

/**
 * Generates Master Excel #1 for 00_MAESTROS/Catalogo_Utiles_NISIRA.xlsx
 * Columns match rootFolderScanner.ts parseMasterBuffer 1-to-1.
 */
export async function generateMasterCatalogTemplateWorkbook(
  options: MasterCatalogTemplateOptions
): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'ControlÚtiles NISIRA';
  wb.created = new Date();

  const ws = wb.addWorksheet('CATALOGO', {
    views: [{ state: 'frozen', ySplit: 4, activeCell: 'A5' }],
  });

  ws.columns = [
    { width: 20 }, // A: IDPRODUCTO
    { width: 54 }, // B: DSC_PRODUCTO
    { width: 12 }, // C: IDMEDIDA
    { width: 16 }, // D: PRECIOMEX
    { width: 12 }, // E: MONEDA
  ];

  ws.mergeCells('A1:E1');
  const title = ws.getCell('A1');
  title.value = 'CATÁLOGO MAESTRO DE PRODUCTOS — 00_MAESTROS / ControlÚtiles NISIRA';
  title.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  title.fill = NAVY_FILL;
  title.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 28;

  ws.mergeCells('A2:E2');
  const note = ws.getCell('A2');
  note.value =
    'Guarda este archivo dentro de 00_MAESTROS/Catalogo_Utiles_NISIRA.xlsx. Conserva IDPRODUCTO como texto de 12 dígitos y PRECIOMEX con hasta 4 decimales.';
  note.font = { name: 'Calibri', size: 9, italic: true, color: { argb: 'FF334155' } };
  note.fill = HEADER_SUB_FILL;
  note.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(2).height = 20;

  ws.getRow(3).height = 8;

  const headers = ['IDPRODUCTO', 'DSC_PRODUCTO', 'IDMEDIDA', 'PRECIOMEX', 'MONEDA'];
  ws.getRow(4).height = 24;
  headers.forEach((h, idx) => {
    const cell = ws.getCell(4, idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = EMERALD_FILL;
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = THIN_BORDER;
  });

  const dataRows: Array<[string, string, string, number, 'USD' | 'PEN']> =
    options.mode === 'PREFILL_CURRENT' && options.catalog && options.catalog.length > 0
      ? options.catalog.map((p) => [
          normalizeCodeString(p.idProducto),
          p.dscProducto.trim(),
          p.idMedida.trim().toUpperCase() || 'UND',
          Number(p.precioMex.toFixed(4)),
          p.precioMexCurrency,
        ])
      : [
          ['252404100001', 'BOLIGRAFO TINTA SECA PUNTA FINA AZUL (EJEMPLO)', 'UND', 0.125, 'USD'],
          ['252404100010', 'PAPEL BOND A4 75GR PAQUETE X 500 HOJAS (EJEMPLO)', 'PQT', 12.5, 'PEN'],
          ['252404300010', 'ALCOHOL ETILICO 70% FRASCO X 1 LITRO (EJEMPLO)', 'FRA', 8.45, 'PEN'],
        ];

  const totalEditableRows = Math.max(dataRows.length + 150, 200);
  for (let i = 0; i < totalEditableRows; i++) {
    const r = 5 + i;
    const row = ws.getRow(r);
    row.height = 20;
    const rec = dataRows[i];

    const c1 = row.getCell(1);
    const c2 = row.getCell(2);
    const c3 = row.getCell(3);
    const c4 = row.getCell(4);
    const c5 = row.getCell(5);

    c1.numFmt = '@';
    c4.numFmt = '#,##0.0000';

    if (rec) {
      c1.value = rec[0];
      c2.value = rec[1];
      c3.value = rec[2];
      c4.value = rec[3];
      c5.value = rec[4];
    }

    c1.font = { name: 'Consolas', size: 10, color: { argb: 'FF0F2942' } };
    c2.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
    c3.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF334155' } };
    c4.font = { name: 'Consolas', size: 10, color: { argb: 'FF0F172A' } };
    c5.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F766E' } };

    c1.alignment = { vertical: 'middle', horizontal: 'center' };
    c2.alignment = { vertical: 'middle', horizontal: 'left' };
    c3.alignment = { vertical: 'middle', horizontal: 'center' };
    c4.alignment = { vertical: 'middle', horizontal: 'right' };
    c5.alignment = { vertical: 'middle', horizontal: 'center' };

    [c1, c2, c3, c4, c5].forEach((c) => {
      c.border = THIN_BORDER;
      c.fill = rec && options.mode === 'EMPTY_WITH_EXAMPLES' ? INPUT_HIGHLIGHT_FILL : INPUT_FILL;
    });

    c5.dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"USD,PEN"'],
      showErrorMessage: true,
      errorStyle: 'stop',
      errorTitle: 'Moneda inválida',
      error: 'Seleccione USD o PEN.',
    };
  }

  addMasterInstructionsSheet(
    wb,
    'INSTRUCCIONES — PLANTILLA DE CATÁLOGO DE PRODUCTOS (00_MAESTROS)',
    'Cómo llenar y guardar Catalogo_Utiles_NISIRA.xlsx para lectura automática en ControlÚtiles NISIRA',
    [
      ['Ubicación exacta', 'Guarda este archivo dentro de tu carpeta local: UTILES_OFICINA_2026/00_MAESTROS/Catalogo_Utiles_NISIRA.xlsx'],
      ['IDPRODUCTO (12 dígitos)', 'Ingresa el código NISIRA completo como texto (ej. 252404100001). Los prefijos 2524041 se clasifican como Útiles de Oficina y 2524043 como Limpieza y Cómputo.'],
      ['DSC_PRODUCTO e IDMEDIDA', 'Descripción clara del artículo y unidad de medida estándar (UND, PQT, CAJ, FRA, BLK, RLL, etc.). Los espacios sobrantes se limpian automáticamente.'],
      ['PRECIOMEX y MONEDA', 'Precio unitario referencial con hasta 4 decimales (ej. 0.1250). Indica USD o PEN en la columna MONEDA; si es USD, la app lo convierte a PEN usando tu Tipo de Cambio configurado.'],
      ['Filas de ejemplo', 'Si descargaste la plantilla limpia, sobrescribe o elimina las 3 filas amarillas de ejemplo con tus productos reales antes de vincular la carpeta.'],
    ]
  );

  return wb.xlsx.writeBuffer();
}

/**
 * Generates Master Excel #2 for 00_MAESTROS/Equivalencias_Consumidores.xlsx
 * Columns match rootFolderScanner.ts parseMasterBuffer 1-to-1.
 */
export async function generateMasterEquivalencesTemplateWorkbook(
  options: MasterEquivalencesTemplateOptions
): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'ControlÚtiles NISIRA';
  wb.created = new Date();

  const ws = wb.addWorksheet('EQUIVALENCIAS', {
    views: [{ state: 'frozen', ySplit: 4, activeCell: 'A5' }],
  });

  ws.columns = [
    { width: 14 }, // A: CULTIVO
    { width: 19 }, // B: SEDE
    { width: 24 }, // C: AREA
    { width: 22 }, // D: COD_CONSUMIDOR_RQ
    { width: 14 }, // E: ACTIVIDAD_RQ
    { width: 24 }, // F: COD_CONSUMIDOR_COMPRA
    { width: 22 }, // G: PARTIDA_PRESUPUESTAL
    { width: 15 }, // H: COD_ACTIVIDAD
    { width: 13 }, // I: COD_LABOR
    { width: 15 }, // J: COD_PROYECTO
    { width: 18 }, // K: OBSERVACIONES
  ];

  ws.mergeCells('A1:K1');
  const title = ws.getCell('A1');
  title.value = 'EQUIVALENCIAS DE CONSUMIDORES Y PARTIDAS NISIRA — 00_MAESTROS';
  title.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  title.fill = NAVY_FILL;
  title.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 28;

  ws.mergeCells('A2:K2');
  const note = ws.getCell('A2');
  note.value =
    'Guarda este archivo en 00_MAESTROS/Equivalencias_Consumidores.xlsx. Usa AREA = * para aplicar a toda la sede, o un nombre de área exacto para excepciones (ej. ADM + Servicios Compartidos → ADMIN_ADM_UVA).';
  note.font = { name: 'Calibri', size: 9, italic: true, color: { argb: 'FF334155' } };
  note.fill = HEADER_SUB_FILL;
  note.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(2).height = 20;

  ws.getRow(3).height = 8;

  const headers = [
    'CULTIVO',
    'SEDE',
    'AREA',
    'COD_CONSUMIDOR_RQ',
    'ACTIVIDAD_RQ',
    'COD_CONSUMIDOR_COMPRA',
    'PARTIDA_PRESUPUESTAL',
    'COD_ACTIVIDAD',
    'COD_LABOR',
    'COD_PROYECTO',
    'OBSERVACIONES',
  ];
  ws.getRow(4).height = 26;
  headers.forEach((h, idx) => {
    const cell = ws.getCell(4, idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 9, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = EMERALD_FILL;
    cell.alignment = { vertical: 'middle', horizontal: 'center', wrapText: true };
    cell.border = THIN_BORDER;
  });

  type EqRow = [string, string, string, string, string, string, string, string, string, string, string];
  const prefillRows: EqRow[] = [];
  if (options.mode === 'PREFILL_CURRENT') {
    for (const eq of options.equivalencesUva ?? []) {
      prefillRows.push([
        'UVA',
        eq.sede,
        eq.area || '*',
        normalizeConsumerCode(eq.codConsumidorRq),
        eq.actividadRq || '502',
        normalizeConsumerCode(eq.codConsumidorCompra || eq.codConsumidorRq),
        normalizeCodeString(eq.partidaPresupuestal || '2026270000000097'),
        eq.codActividadCompra || '502',
        eq.codLabor || '',
        eq.codProyecto || '',
        eq.observacionesCompra || 'NO',
      ]);
    }
    for (const eq of options.equivalencesArandanos ?? []) {
      prefillRows.push([
        'ARANDANOS',
        eq.sede,
        eq.area || '*',
        normalizeConsumerCode(eq.codConsumidorRq),
        eq.actividadRq || '502',
        normalizeConsumerCode(eq.codConsumidorCompra || eq.codConsumidorRq),
        normalizeCodeString(eq.partidaPresupuestal || '2026270000000097'),
        eq.codActividadCompra || '502',
        eq.codLabor || '',
        eq.codProyecto || '',
        eq.observacionesCompra || 'NO',
      ]);
    }
  }

  const defaultBaseRows: EqRow[] = [
    ...Object.entries(OFFICIAL_CONSUMERS_UVA).map(([sede, cons]): EqRow => [
      'UVA',
      sede,
      '*',
      cons,
      '502',
      cons,
      '2026270000000097',
      '502',
      '',
      '',
      'NO',
    ]),
    ['UVA', 'ADM', 'Servicios Compartidos', 'ADMIN_ADM_UVA', '502', 'ADMIN_ADM_UVA', '2026270000000097', '502', '', '', 'NO'],
    ...Object.entries(OFFICIAL_CONSUMERS_ARANDANOS).map(([sede, cons]): EqRow => [
      'ARANDANOS',
      sede,
      '*',
      cons,
      '502',
      cons,
      '2026270000000097',
      '502',
      '',
      '',
      'NO',
    ]),
  ];

  const dataRows = prefillRows.length > 0 ? prefillRows : defaultBaseRows;
  const totalEditableRows = Math.max(dataRows.length + 80, 100);

  for (let i = 0; i < totalEditableRows; i++) {
    const r = 5 + i;
    const row = ws.getRow(r);
    row.height = 20;
    const rec = dataRows[i];

    for (let c = 1; c <= 11; c++) {
      const cell = row.getCell(c);
      if (c === 5 || c === 7 || c === 8) cell.numFmt = '@';
      if (rec) cell.value = rec[c - 1];
      cell.border = THIN_BORDER;
      cell.fill = rec && options.mode === 'EMPTY_WITH_EXAMPLES' ? INPUT_HIGHLIGHT_FILL : INPUT_FILL;
      cell.font =
        c === 4 || c === 6 || c === 7
          ? { name: 'Consolas', size: 9, color: { argb: 'FF0F2942' } }
          : { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      cell.alignment = {
        vertical: 'middle',
        horizontal: c === 2 || c === 3 ? 'left' : 'center',
      };
    }

    row.getCell(1).dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"UVA,ARANDANOS"'],
      showErrorMessage: true,
      errorStyle: 'stop',
      errorTitle: 'Cultivo inválido',
      error: 'Seleccione UVA o ARANDANOS.',
    };
  }

  addMasterInstructionsSheet(
    wb,
    'INSTRUCCIONES — PLANTILLA DE EQUIVALENCIAS NISIRA (00_MAESTROS)',
    'Mapeo oficial de Cultivo + Sede + Área hacia Consumidores, Actividad y Partida Presupuestal NISIRA',
    [
      ['Ubicación exacta', 'Guarda este archivo dentro de tu carpeta local: UTILES_OFICINA_2026/00_MAESTROS/Equivalencias_Consumidores.xlsx'],
      ['CULTIVO (UVA / ARANDANOS)', 'Define en qué cultivo se cargará cada regla de equivalencia. Permite mantener un solo archivo maestro para toda la operación.'],
      ['SEDE y AREA (*)', 'Usa "*" en AREA para indicar que la regla aplica a toda la sede. Si un área específica usa otro consumidor (ej. ADM + Servicios Compartidos → ADMIN_ADM_UVA), agrega una fila con el nombre exacto del área.'],
      ['Consumidores RQ y Compra', 'Los códigos de consumidor se normalizan automáticamente quitando espacios sobrantes y unificando separadores (ej. ADMIN_CP_CH).'],
      ['PARTIDA_PRESUPUESTAL', 'Se guarda como texto de 16 dígitos (ej. 2026270000000097) para evitar que Excel redondee los últimos dígitos al exportar los TSV de Carga Masiva.'],
    ]
  );

  return wb.xlsx.writeBuffer();
}

/**
 * Generates Master Excel #3 for 00_MAESTROS/Presupuesto_Campana_<CAMPANA>.xlsx
 * Columns match rootFolderScanner.ts parseMasterBuffer 1-to-1 for both Uva & Arándanos.
 */
export async function generateMasterBudgetTemplateWorkbook(
  options: MasterBudgetTemplateOptions
): Promise<ArrayBuffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'ControlÚtiles NISIRA';
  wb.created = new Date();

  const campana = normalizeCampaignCode(options.campana || '27_28');
  const safeGerencias =
    options.gerencias && options.gerencias.length > 0 ? options.gerencias : [...OFFICIAL_GERENCIAS];

  // Hidden LISTAS sheet for clean Excel dropdowns
  const wsListas = wb.addWorksheet('LISTAS', { state: 'hidden' });
  wsListas.getCell('A1').value = 'CULTIVOS';
  wsListas.getCell('A2').value = 'UVA';
  wsListas.getCell('A3').value = 'ARANDANOS';
  wsListas.getCell('B1').value = 'GERENCIAS';
  safeGerencias.forEach((g, idx) => {
    wsListas.getCell(`B${idx + 2}`).value = g;
  });
  const gerEndRow = safeGerencias.length + 1;

  const ws = wb.addWorksheet('PRESUPUESTO', {
    views: [{ state: 'frozen', ySplit: 4, activeCell: 'A5' }],
  });

  ws.columns = [
    { width: 15 }, // A: CULTIVO
    { width: 14 }, // B: CAMPANA
    { width: 15 }, // C: GERENCIA
    { width: 32 }, // D: AREA
    { width: 18 }, // E: SEDE
    { width: 19 }, // F: PRESUPUESTO_USD
    { width: 19 }, // G: PRESUPUESTO_PEN
  ];

  ws.mergeCells('A1:G1');
  const title = ws.getCell('A1');
  title.value = `PRESUPUESTO ANUAL DE CAMPAÑA (${campana} · ABR → MAR) POR ÁREA Y CULTIVO — 00_MAESTROS`;
  title.font = { name: 'Calibri', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
  title.fill = NAVY_FILL;
  title.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(1).height = 28;

  ws.mergeCells('A2:G2');
  const note = ws.getCell('A2');
  note.value = `Guarda este archivo en 00_MAESTROS/Presupuesto_Campana_${campana}.xlsx. Llena PRESUPUESTO_USD (o deja USD vacío y llena PRESUPUESTO_PEN si presupuestaste en soles).`;
  note.font = { name: 'Calibri', size: 9, italic: true, color: { argb: 'FF334155' } };
  note.fill = HEADER_SUB_FILL;
  note.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 };
  ws.getRow(2).height = 20;

  ws.getRow(3).height = 8;

  const headers = [
    'CULTIVO',
    'CAMPANA',
    'GERENCIA',
    'AREA',
    'SEDE',
    'PRESUPUESTO_USD',
    'PRESUPUESTO_PEN',
  ];
  ws.getRow(4).height = 24;
  headers.forEach((h, idx) => {
    const cell = ws.getCell(4, idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = EMERALD_FILL;
    cell.alignment = { vertical: 'middle', horizontal: 'center' };
    cell.border = THIN_BORDER;
  });

  type BudRow = [string, string, string, string, string, number | '', number | ''];
  const prefillRows: BudRow[] = [];
  if (options.mode === 'PREFILL_CURRENT') {
    for (const b of options.budgetsUva ?? []) {
      const hasUsd = b.presupuestoUsd !== undefined && b.presupuestoUsd > 0;
      prefillRows.push([
        'UVA',
        b.periodo || campana,
        b.gerencia || '',
        b.area,
        b.sede || '*',
        hasUsd ? Number(b.presupuestoUsd!.toFixed(2)) : '',
        hasUsd ? '' : Number(b.presupuestoPen.toFixed(2)),
      ]);
    }
    for (const b of options.budgetsArandanos ?? []) {
      const hasUsd = b.presupuestoUsd !== undefined && b.presupuestoUsd > 0;
      prefillRows.push([
        'ARANDANOS',
        b.periodo || campana,
        b.gerencia || '',
        b.area,
        b.sede || '*',
        hasUsd ? Number(b.presupuestoUsd!.toFixed(2)) : '',
        hasUsd ? '' : Number(b.presupuestoPen.toFixed(2)),
      ]);
    }
  }

  const exampleRows: BudRow[] = [
    ['UVA', campana, 'GOMC', 'Empaque y Packing', '*', 3500, ''],
    ['UVA', campana, 'GAF', 'Servicios Compartidos', '*', 2200, ''],
    ['ARANDANOS', campana, 'GOA', 'Cosecha Campo', '*', 1800, ''],
    ['ARANDANOS', campana, 'GOMC', 'Empaque Pisco', '*', 2400, ''],
  ];

  const dataRows = prefillRows.length > 0 ? prefillRows : exampleRows;
  const totalEditableRows = Math.max(dataRows.length + 120, 150);

  for (let i = 0; i < totalEditableRows; i++) {
    const r = 5 + i;
    const row = ws.getRow(r);
    row.height = 20;
    const rec = dataRows[i];

    const c1 = row.getCell(1);
    const c2 = row.getCell(2);
    const c3 = row.getCell(3);
    const c4 = row.getCell(4);
    const c5 = row.getCell(5);
    const c6 = row.getCell(6);
    const c7 = row.getCell(7);

    c2.numFmt = '@';
    c6.numFmt = '#,##0.00';
    c7.numFmt = '#,##0.00';

    if (rec) {
      c1.value = rec[0];
      c2.value = rec[1];
      c3.value = rec[2];
      c4.value = rec[3];
      c5.value = rec[4];
      if (rec[5] !== '') c6.value = rec[5];
      if (rec[6] !== '') c7.value = rec[6];
    }

    c1.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F2942' } };
    c2.font = { name: 'Consolas', size: 10, color: { argb: 'FF334155' } };
    c3.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF334155' } };
    c4.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
    c5.font = { name: 'Calibri', size: 10, color: { argb: 'FF475569' } };
    c6.font = { name: 'Consolas', size: 10, bold: true, color: { argb: 'FF0F766E' } };
    c7.font = { name: 'Consolas', size: 10, color: { argb: 'FF0F172A' } };

    c1.alignment = { vertical: 'middle', horizontal: 'center' };
    c2.alignment = { vertical: 'middle', horizontal: 'center' };
    c3.alignment = { vertical: 'middle', horizontal: 'center' };
    c4.alignment = { vertical: 'middle', horizontal: 'left' };
    c5.alignment = { vertical: 'middle', horizontal: 'center' };
    c6.alignment = { vertical: 'middle', horizontal: 'right' };
    c7.alignment = { vertical: 'middle', horizontal: 'right' };

    [c1, c2, c3, c4, c5, c6, c7].forEach((c) => {
      c.border = THIN_BORDER;
      c.fill = rec && options.mode === 'EMPTY_WITH_EXAMPLES' ? INPUT_HIGHLIGHT_FILL : INPUT_FILL;
    });

    c1.dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['LISTAS!$A$2:$A$3'],
      showErrorMessage: true,
      errorStyle: 'stop',
      errorTitle: 'Cultivo inválido',
      error: 'Seleccione UVA o ARANDANOS.',
    };
    c3.dataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: [`LISTAS!$B$2:$B$${gerEndRow}`],
      showErrorMessage: true,
      errorStyle: 'information',
      errorTitle: 'Gerencia sugerida',
      error: 'Puede elegir una gerencia oficial o escribir otra personalizada.',
    };
  }

  addMasterInstructionsSheet(
    wb,
    `INSTRUCCIONES — PLANTILLA DE PRESUPUESTO DE CAMPAÑA (${campana})`,
    'Cómo estructurar tu presupuesto anual (Abril → Marzo) por Área y Cultivo para ControlÚtiles NISIRA',
    [
      ['Ubicación exacta', `Guarda este archivo dentro de tu carpeta local: UTILES_OFICINA_2026/00_MAESTROS/Presupuesto_Campana_${campana}.xlsx`],
      ['CULTIVO (UVA / ARANDANOS)', 'Un solo archivo concentra el presupuesto de Uva y Arándanos. La app los separa automáticamente en sus respectivos tableros al escanear 00_MAESTROS/.'],
      ['CAMPANA (Abr → Mar)', `Usa formato YY_YY (ej. ${campana} para Abril 20${campana.slice(0, 2)} a Marzo 20${campana.slice(3, 5)}). También soporta periodos mensuales YYYY-MM si deseas controlar un mes puntual.`],
      ['GERENCIA, AREA y SEDE', 'Cada fila registra también el Área en tu maestro de áreas del cultivo correspondiente. Usa "*" en SEDE para presupuesto consolidado de toda el área.'],
      ['PRESUPUESTO_USD vs PEN', 'Si presupuestaste en dólares, llena PRESUPUESTO_USD (deja PEN vacío y la app lo convertirá con tu Tipo de Cambio). Si presupuestaste en soles, deja USD vacío y llena PRESUPUESTO_PEN.'],
    ]
  );

  return wb.xlsx.writeBuffer();
}

