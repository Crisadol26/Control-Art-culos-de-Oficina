import React, { useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Database,
  Download,
  FileSpreadsheet,
  FolderOpen,
  FolderSync,
  HardDriveDownload,
  RefreshCw,
  Trash2,
  Upload,
  XCircle,
} from 'lucide-react';
import { useAppStore } from '../context/AppStore';
import {
  buildCsvSemicolonWithBom,
  classifyProductFamily,
  formatDatePe,
  formatPen,
  normalizeCampaignCode,
  normalizeCodeString,
  resolveSedeConsumer,
} from '../core/calculations';
import {
  CROP_LABELS,
  FullBackupPayload,
  LA_ESPERANZA_SUBSEDES,
  OrderType,
  PISCO_SUBSEDES,
  RequestLine,
} from '../core/types';
import {
  MultiFileRequestParseResult,
  parseBdFormatoMasterFile,
  parseUserRequestFiles,
} from '../services/fileParsers';
import {
  downloadArrayBuffer,
  downloadTextFile,
  FileSystemDirectoryHandleLike,
  isFileSystemAccessSupported,
  pickLocalDirectory,
  walkDirectorySpreadsheetFiles,
  writeTextFileToDirectory,
} from '../services/fileSystemAccess';
import { RootFolderScanResult, scanRootFolderFiles } from '../services/rootFolderScanner';
import {
  generateConsolidadoWorkbook,
  generateMasterBudgetTemplateWorkbook,
  generateMasterCatalogTemplateWorkbook,
  generateMasterEquivalencesTemplateWorkbook,
  MasterTemplateFillMode,
} from '../services/templateGenerator';
import { ConfirmModal, SectionHeader } from './ui/CommonUi';

export const ImportExportModule: React.FC = () => {
  const {
    workspaceMode,
    realWorkspace,
    catalog,
    areas,
    requests,
    rootFiles,
    settings,
    setCatalog,
    setAreas,
    importUnifiedRequests,
    loadUnifiedMasters,
    applyRootFolderScan,
    unlinkAndResetRealWorkspace,
    updateSettings,
    exportFullBackupObject,
    importFullBackupObject,
    rootDirHandle,
    setRootDirHandle,
    backupDirHandle,
    setBackupDirHandle,
    setActiveModule,
    notify,
  } = useAppStore();

  const [lotePeriodo, setLotePeriodo] = useState('2026-04');
  const [loteEtiqueta, setLoteEtiqueta] = useState('01_PEDIDO_1');
  const [tipoPedidoManual, setTipoPedidoManual] = useState<OrderType>('REGULAR');
  const [isDragging, setIsDragging] = useState(false);
  const [preview, setPreview] = useState<MultiFileRequestParseResult | null>(null);
  const [skipDuplicates, setSkipDuplicates] = useState(true);
  const [importingBd, setImportingBd] = useState(false);
  const [scanningRoot, setScanningRoot] = useState(false);
  const [lastRootScan, setLastRootScan] = useState<RootFolderScanResult | null>(null);
  const [pendingBackupRestore, setPendingBackupRestore] = useState<FullBackupPayload | null>(null);
  const [confirmUnlink, setConfirmUnlink] = useState(false);
  const [masterTplCampana, setMasterTplCampana] = useState('27_28');
  const [masterTplMode, setMasterTplMode] = useState<MasterTemplateFillMode>('EMPTY_WITH_EXAMPLES');
  const [generatingMasterTpl, setGeneratingMasterTpl] = useState<
    null | 'CATALOG' | 'EQUIVALENCES' | 'BUDGET' | 'ALL'
  >(null);

  const multiFileRef = useRef<HTMLInputElement>(null);
  const rootFallbackFolderRef = useRef<HTMLInputElement>(null);
  const bdFileRef = useRef<HTMLInputElement>(null);
  const jsonBackupRef = useRef<HTMLInputElement>(null);

  const safeMasterCampana = normalizeCampaignCode(masterTplCampana.trim() || '27_28');

  const handleDownloadMasterTemplate = async (kind: 'CATALOG' | 'EQUIVALENCES' | 'BUDGET' | 'ALL') => {
    setGeneratingMasterTpl(kind);
    try {
      const unified = masterTplMode === 'PREFILL_CURRENT' ? await loadUnifiedMasters() : null;

      const triggerCatalog = async () => {
        const buf = await generateMasterCatalogTemplateWorkbook({
          mode: masterTplMode,
          catalog: unified?.catalog,
        });
        downloadArrayBuffer(buf, 'Catalogo_Utiles_NISIRA.xlsx');
      };

      const triggerEquivalences = async () => {
        const buf = await generateMasterEquivalencesTemplateWorkbook({
          mode: masterTplMode,
          equivalencesUva: unified?.equivalencesUva,
          equivalencesArandanos: unified?.equivalencesArandanos,
        });
        downloadArrayBuffer(buf, 'Equivalencias_Consumidores.xlsx');
      };

      const triggerBudget = async () => {
        const buf = await generateMasterBudgetTemplateWorkbook({
          mode: masterTplMode,
          campana: safeMasterCampana,
          gerencias: settings.gerenciasCustom,
          budgetsUva: unified?.budgetsUva,
          budgetsArandanos: unified?.budgetsArandanos,
        });
        downloadArrayBuffer(buf, `Presupuesto_Campana_${safeMasterCampana}.xlsx`);
      };

      if (kind === 'CATALOG') {
        await triggerCatalog();
        notify('Plantilla Catalogo_Utiles_NISIRA.xlsx descargada. Guárdala en 00_MAESTROS/.', 'success');
      } else if (kind === 'EQUIVALENCES') {
        await triggerEquivalences();
        notify('Plantilla Equivalencias_Consumidores.xlsx descargada. Guárdala en 00_MAESTROS/.', 'success');
      } else if (kind === 'BUDGET') {
        await triggerBudget();
        notify(
          `Plantilla Presupuesto_Campana_${safeMasterCampana}.xlsx descargada. Guárdala en 00_MAESTROS/.`,
          'success'
        );
      } else {
        await triggerCatalog();
        await new Promise((resolve) => setTimeout(resolve, 240));
        await triggerEquivalences();
        await new Promise((resolve) => setTimeout(resolve, 240));
        await triggerBudget();
        notify(
          `3 plantillas Excel para 00_MAESTROS/ descargadas (Catálogo, Equivalencias NISIRA y Presupuesto ${safeMasterCampana}).`,
          'success'
        );
      }
    } catch (err) {
      notify(
        `No se pudo generar la plantilla maestra: ${err instanceof Error ? err.message : 'Error inesperado'}`,
        'error'
      );
    } finally {
      setGeneratingMasterTpl(null);
    }
  };

  const executeRootScan = async (
    entries: Array<{ file: File; relativePath: string }>,
    folderName: string,
    options?: { forceReplaceFromZero?: boolean; dirHandle?: FileSystemDirectoryHandleLike | null }
  ) => {
    if (entries.length === 0) {
      notify('No se encontraron archivos .xlsx, .xls, .csv o .pdf dentro de la carpeta seleccionada.', 'warning');
      return;
    }
    setScanningRoot(true);
    try {
      const isDifferentFolder = Boolean(
        realWorkspace.rootFolderName &&
          realWorkspace.rootFolderName.trim().toLowerCase() !== folderName.trim().toLowerCase()
      );
      const replaceFromZero = Boolean(
        options?.forceReplaceFromZero ||
          workspaceMode === 'DEMO' ||
          !realWorkspace.isLinked ||
          isDifferentFolder
      );

      const unified = await loadUnifiedMasters({ forFreshRootLink: replaceFromZero });
      const scanRes = await scanRootFolderFiles({
        rootFolderName: folderName,
        files: entries,
        existingCatalog: unified.catalog,
        existingRequests: unified.allRequests,
        existingRootSignatures: unified.allRootSignatures,
        existingOcSignatures: unified.allOcSignatures,
        settings,
      });
      const applied = await applyRootFolderScan(scanRes, {
        replaceFromZero,
        dirHandle: options?.dirHandle,
      });
      setLastRootScan(scanRes);

      const totalReqs = applied.uvaReqAdded + applied.araReqAdded;
      const totalOcs = applied.uvaOcAdded + applied.araOcAdded;
      const parts: string[] = [];
      if (applied.budgetsAdded > 0) parts.push(`${applied.budgetsAdded} presupuestos`);
      if (applied.catalogAdded > 0) parts.push(`${applied.catalogAdded} productos`);
      if (applied.equivalencesAdded > 0) parts.push(`${applied.equivalencesAdded} equivalencias`);
      if (totalReqs > 0) parts.push(`${totalReqs} solicitudes`);
      if (applied.rqMovementsAdded > 0) parts.push(`${applied.rqMovementsAdded} mov. RQ (retiro/consumo)`);
      if (totalOcs > 0) parts.push(`${totalOcs} líneas OC`);
      if (applied.pendingCatalogCreated > 0) {
        parts.push(`${applied.pendingCatalogCreated} código(s) OC "Pendiente de revisar en catálogo"`);
      }

      const summaryMsg =
        parts.length > 0
          ? parts.join(' · ')
          : `${scanRes.newProcessedFiles.length} archivo(s) nuevos (${scanRes.skippedDuplicatesCount} ya procesados omitidos)`;

      notify(
        applied.replacedFromZero
          ? `Carpeta real "${folderName}" vinculada desde 0 (Demo eliminada): ${summaryMsg}.`
          : `Carpeta "${folderName}" re-escaneada: ${summaryMsg}.`,
        scanRes.warnings.length > 0 || applied.pendingCatalogCreated > 0 ? 'warning' : 'success'
      );
    } catch (err) {
      notify(
        `Error al escanear carpeta raíz: ${err instanceof Error ? err.message : 'Verifica permisos de lectura'}`,
        'error'
      );
    } finally {
      setScanningRoot(false);
    }
  };

  const handleLinkAndScanRootFolder = async () => {
    try {
      const handle = await pickLocalDirectory('read');
      if (!handle) return;
      setRootDirHandle(handle);
      const files = await walkDirectorySpreadsheetFiles(handle);
      const isDifferent = Boolean(
        realWorkspace.rootFolderName &&
          realWorkspace.rootFolderName.trim().toLowerCase() !== handle.name.trim().toLowerCase()
      );
      await executeRootScan(files, handle.name, {
        forceReplaceFromZero: workspaceMode === 'DEMO' || !realWorkspace.isLinked || isDifferent,
        dirHandle: handle,
      });
    } catch (err) {
      notify(err instanceof Error ? err.message : 'No se pudo acceder a la carpeta raíz.', 'warning');
    }
  };

  const handleRescanLinkedRootFolder = async () => {
    if (!rootDirHandle) {
      await handleLinkAndScanRootFolder();
      return;
    }
    try {
      const files = await walkDirectorySpreadsheetFiles(rootDirHandle);
      await executeRootScan(files, rootDirHandle.name, {
        forceReplaceFromZero: false,
        dirHandle: rootDirHandle,
      });
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Error al re-escanear la carpeta vinculada.', 'error');
    }
  };

  const handleFallbackFolderUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const fileList = e.target.files;
    if (!fileList || fileList.length === 0) return;
    const rawFiles = Array.from(fileList);
    const firstRel = (rawFiles[0] as File & { webkitRelativePath?: string }).webkitRelativePath || '';
    const folderName = firstRel.includes('/') ? firstRel.split('/')[0] : 'Carpeta_Local';
    const entries = rawFiles
      .filter((f) => /\.(xlsx|xls|csv|pdf)$/i.test(f.name) && !f.name.startsWith('~$'))
      .map((f) => {
        const rel = (f as File & { webkitRelativePath?: string }).webkitRelativePath || f.name;
        // Strip top-level root folder prefix so classifyRootFilePath sees 00_MAESTROS/... or 01_PEDIDO_1/...
        const cleanRel = rel.includes('/') ? rel.slice(rel.indexOf('/') + 1) : rel;
        return { file: f, relativePath: cleanRel };
      });
    const isDifferent = Boolean(
      realWorkspace.rootFolderName &&
        realWorkspace.rootFolderName.trim().toLowerCase() !== folderName.trim().toLowerCase()
    );
    await executeRootScan(entries, folderName, {
      forceReplaceFromZero: workspaceMode === 'DEMO' || !realWorkspace.isLinked || isDifferent,
      dirHandle: null,
    });
    e.target.value = '';
  };

  const processIncomingFiles = async (fileList: FileList | File[]) => {
    const files = Array.from(fileList).filter((f) => /\.(xlsx|xls|csv)$/i.test(f.name));
    if (files.length === 0) {
      notify('Seleccione al menos un archivo .xlsx, .xls o .csv.', 'warning');
      return;
    }
    try {
      const unified = await loadUnifiedMasters();
      const result = await parseUserRequestFiles({
        files,
        catalog: unified.catalog,
        existingRequests: unified.allRequests,
        lotePeriodo,
        sedes: settings.sedesCustom,
      });
      setPreview(result);
      notify(
        `${result.filesProcessed} archivo(s) leídos: ${result.uvaCount} Uva · ${result.arandanosCount} Arándanos (Pisco) · ${result.validCount} válidas, ${result.errorCount} con error.`,
        result.errorCount > 0 ? 'warning' : 'info'
      );
    } catch (err) {
      notify(`Error al procesar archivos: ${err instanceof Error ? err.message : 'Formato inválido'}`, 'error');
    }
  };

  const handlePreviewSedeChange = (tempId: string, newSede: string) => {
    setPreview((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        rows: prev.rows.map((row) =>
          row.tempId === tempId
            ? {
                ...row,
                sede: newSede,
                consumidorPreview: resolveSedeConsumer(newSede, row.targetCrop),
                warnings: row.warnings.filter(
                  (w) => !w.includes('LA ESPERANZA 1, 2 o 3') && !w.includes('Pisco sin distinguir')
                ),
              }
            : row
        ),
      };
    });
  };

  const handleConfirmImportRequests = async () => {
    if (!preview) return;
    const validRows = preview.rows.filter(
      (r) => r.errors.length === 0 && (!skipDuplicates || !r.isDuplicate)
    );
    if (validRows.length === 0) {
      notify('No hay filas válidas para incorporar al conglomerado.', 'warning');
      return;
    }
    const now = new Date().toISOString();
    const toRequestLine = (r: (typeof validRows)[number], i: number): RequestLine => ({
      id: `req-${Date.now()}-${i}`,
      lotePeriodo: lotePeriodo.trim() || now.slice(0, 7),
      loteEtiqueta: loteEtiqueta.trim() || `${lotePeriodo} Pedido`,
      pedidoCarpeta: loteEtiqueta.trim() || '01_PEDIDO_1',
      tipoPedido: tipoPedidoManual,
      fechaSolicitud: r.fechaSolicitud,
      archivoOrigen: r.archivoOrigen,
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
      createdAt: now,
    });

    const uvaLines = validRows
      .filter((r) => r.targetCrop === 'UVA')
      .map((r, i) => toRequestLine(r, i));
    const arandanosLines = validRows
      .filter((r) => r.targetCrop === 'ARANDANOS')
      .map((r, i) => toRequestLine(r, i + uvaLines.length));

    const res = await importUnifiedRequests({
      uvaLines,
      arandanosLines,
      sourceDetail: `Importación unificada (${preview.filesProcessed} archivo(s))`,
    });

    setPreview(null);
    notify(
      `Importación unificada completada: ${res.uvaAdded} línea(s) enviadas a Uva y ${res.arandanosAdded} línea(s) enviadas a Arándanos (Piscu).`,
      'success'
    );
    setActiveModule('conglomerador');
  };

  const handleImportBdFormato = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    setImportingBd(true);
    try {
      const res = await parseBdFormatoMasterFile(file, settings);
      if (res.catalog.length === 0 && res.areas.length === 0) {
        notify(
          'No se detectaron las hojas "Salidas de Almacen  rpt_salid" ni "AREAS" con columnas válidas.',
          'warning'
        );
        return;
      }
      if (res.catalog.length > 0) {
        await setCatalog(res.catalog, `Importación maestro BD FORMATO (${file.name})`);
      }
      if (res.areas.length > 0) {
        await setAreas(res.areas, `Importación áreas BD FORMATO (${file.name})`);
      }
      if (res.gerencias.length > 0) {
        const mergedGer = Array.from(new Set([...settings.gerenciasCustom, ...res.gerencias])).sort();
        await updateSettings({ gerenciasCustom: mergedGer });
      }
      const reviewCount = res.areas.filter((a) => !a.resuelto).length;
      notify(
        `BD FORMATO absorbido: ${res.catalog.length} productos limpios (${res.duplicatesRemoved} duplicados omitidos) y ${res.areas.length} áreas (${reviewCount} marcadas para revisión en Maestros).`,
        reviewCount > 0 ? 'warning' : 'success'
      );
    } catch (err) {
      notify(`Error al importar BD FORMATO: ${err instanceof Error ? err.message : 'Archivo inválido'}`, 'error');
    } finally {
      setImportingBd(false);
      e.target.value = '';
    }
  };

  const handleExportConsolidadoCsv = () => {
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
      'AREA',
      'SEDE',
      'COLOR',
      'DESTINO',
      'ESTADO',
      'PRECIO_PRESUP_PEN',
      'PRECIO_REAL_OC_PEN',
      'NRO_OC',
      'ARCHIVO_ORIGEN',
    ];
    const rows = requests.map((r) => [
      r.lotePeriodo,
      r.loteEtiqueta,
      r.fechaSolicitud,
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
      r.precioPresupuestadoPen.toFixed(2),
      r.precioRealOcPen !== undefined ? r.precioRealOcPen.toFixed(2) : '',
      r.ocVinculada ?? '',
      r.archivoOrigen,
    ]);
    const csv = buildCsvSemicolonWithBom(headers, rows);
    downloadTextFile(csv, `Consolidado_ControlUtiles_${new Date().toISOString().slice(0, 10)}.csv`);
    notify('Consolidado exportado en CSV (UTF-8 con BOM, separador ;).', 'success');
  };

  const handleExportConsolidadoXlsx = async () => {
    const buf = await generateConsolidadoWorkbook(requests);
    downloadArrayBuffer(buf, `Consolidado_ControlUtiles_${new Date().toISOString().slice(0, 10)}.xlsx`);
    notify('Consolidado exportado en Excel (.xlsx).', 'success');
  };

  const handleExportCatalogCsv = () => {
    const headers = [
      'IDPRODUCTO',
      'DSC_PRODUCTO',
      'IDMEDIDA',
      'FAMILIA',
      'PRECIOMEX',
      'MONEDA_MEX',
      'PRECIO_PRESUPUESTADO_PEN',
      'PRECIO_REAL_OC_PEN',
      'ULTIMA_OC',
    ];
    const rows = catalog.map((c) => [
      normalizeCodeString(c.idProducto),
      c.dscProducto,
      c.idMedida,
      c.familia,
      c.precioMex.toFixed(2),
      c.precioMexCurrency,
      c.precioPresupuestadoPen.toFixed(2),
      c.precioRealOcPen !== undefined ? c.precioRealOcPen.toFixed(2) : '',
      c.lastOcNumber ?? '',
    ]);
    const csv = buildCsvSemicolonWithBom(headers, rows);
    downloadTextFile(csv, `Catalogo_Limpio_NISIRA_${new Date().toISOString().slice(0, 10)}.csv`);
    notify('Catálogo limpio exportado en CSV (;).', 'success');
  };

  const handleExportJsonBackup = () => {
    const payload = exportFullBackupObject();
    const json = JSON.stringify(payload, null, 2);
    downloadTextFile(
      json,
      `ControlUtiles_NISIRA_Backup_${new Date().toISOString().slice(0, 10)}.json`,
      'application/json;charset=utf-8'
    );
    notify('Respaldo completo JSON descargado.', 'success');
  };

  const handleLinkBackupFolder = async () => {
    try {
      const handle = await pickLocalDirectory('readwrite');
      if (!handle) return;
      setBackupDirHandle(handle);
      await updateSettings({ backupFolderName: handle.name });
      notify(`Carpeta local de respaldo vinculada: "${handle.name}".`, 'success');
    } catch (err) {
      notify(err instanceof Error ? err.message : 'No se pudo vincular la carpeta.', 'warning');
    }
  };

  const handleSaveBackupToFolder = async () => {
    if (!backupDirHandle) return;
    try {
      const stamp = new Date().toISOString().slice(0, 10);
      const payload = exportFullBackupObject();
      await writeTextFileToDirectory(
        backupDirHandle,
        `ControlUtiles_Backup_${stamp}.json`,
        JSON.stringify(payload, null, 2)
      );
      const csvCat = buildCsvSemicolonWithBom(
        ['IDPRODUCTO', 'DSC_PRODUCTO', 'IDMEDIDA', 'PRECIO_PRESUP_PEN', 'PRECIO_REAL_OC_PEN'],
        catalog.map((c) => [
          c.idProducto,
          c.dscProducto,
          c.idMedida,
          c.precioPresupuestadoPen.toFixed(2),
          c.precioRealOcPen !== undefined ? c.precioRealOcPen.toFixed(2) : '',
        ])
      );
      await writeTextFileToDirectory(backupDirHandle, `Catalogo_Maestro_${stamp}.csv`, csvCat);
      notify(`Respaldo JSON y CSV guardados directamente en "${backupDirHandle.name}".`, 'success');
    } catch (err) {
      notify(`Error escribiendo respaldo: ${err instanceof Error ? err.message : 'Permiso requerido'}`, 'error');
    }
  };

  const handleSelectJsonBackup = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const text = await file.text();
      const parsed = JSON.parse(text) as FullBackupPayload;
      if (!parsed || parsed.app !== 'ControlUtiles NISIRA' || !Array.isArray(parsed.catalog)) {
        notify('El archivo seleccionado no es un respaldo válido de ControlÚtiles NISIRA.', 'error');
        return;
      }
      setPendingBackupRestore(parsed);
    } catch {
      notify('No se pudo leer el archivo JSON de respaldo.', 'error');
    } finally {
      e.target.value = '';
    }
  };

  return (
    <div className="space-y-6">
      <SectionHeader
        title="Carpeta Raíz Local, Importación y Respaldos"
        subtitle="Vincula tu carpeta privada UTILES_OFICINA_2026 para leer maestros, solicitudes y OCs directamente desde tu PC sin subir datos a ningún servidor."
      />

      {/* Section 0: Local Root Folder Scanner (UTILES_OFICINA_2026) */}
      <div
        data-testid="root-folder-scanner-section"
        className="rounded-lg border-2 border-[#0F2942]/20 bg-white p-5 space-y-4"
      >
        <div className="flex flex-col gap-3 lg:flex-row lg:items-start lg:justify-between">
          <div className="space-y-1">
            <div className="flex items-center gap-2">
              <FolderSync className="h-4 w-4 text-[#0F2942]" />
              <h3 className="text-sm font-semibold text-slate-900">
                0. Vincular Carpeta Raíz Local (ej. UTILES_OFICINA_2026)
              </h3>
            </div>
            <p className="text-xs text-slate-600 max-w-2xl leading-relaxed">
              Escanea automáticamente <code className="font-mono text-[11px] bg-slate-100 px-1 rounded">00_MAESTROS/</code>{' '}
              (presupuestos de campaña, catálogo y equivalencias) y todas las subcarpetas{' '}
              <code className="font-mono text-[11px] bg-slate-100 px-1 rounded">XX_PEDIDO_N/</code> o{' '}
              <code className="font-mono text-[11px] bg-slate-100 px-1 rounded">05_EXCEPCIONES_EXTRAS/</code>{' '}
              (<code className="font-mono text-[11px]">01_SOLICITUDES/</code>,{' '}
              <code className="font-mono text-[11px]">02_REQUERIMIENTOS_RQ/</code>,{' '}
              <code className="font-mono text-[11px]">03_ORDENES_DE_COMPRA/</code>). Al re-escanear, los archivos ya leídos
              se omiten por firma (<code className="font-mono text-[11px]">ruta + tamaño + fecha</code>) sin duplicar datos.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {isFileSystemAccessSupported() && (
              <button
                type="button"
                data-testid="link-root-folder-btn"
                disabled={scanningRoot}
                onClick={handleLinkAndScanRootFolder}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#173b5c] disabled:opacity-60 whitespace-nowrap"
              >
                <FolderOpen className="h-3.5 w-3.5" />
                {rootDirHandle
                  ? `Cambiar carpeta (${rootDirHandle.name})`
                  : 'Vincular Carpeta Raíz'}
              </button>
            )}

            {rootDirHandle && (
              <button
                type="button"
                data-testid="rescan-root-folder-btn"
                disabled={scanningRoot}
                onClick={handleRescanLinkedRootFolder}
                className="inline-flex items-center gap-1.5 rounded-md bg-teal-700 px-3.5 py-2 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-60 whitespace-nowrap"
              >
                <RefreshCw className={`h-3.5 w-3.5 ${scanningRoot ? 'animate-spin' : ''}`} />
                {scanningRoot ? 'Escaneando...' : 'Re-escanear carpeta'}
              </button>
            )}

            <input
              ref={rootFallbackFolderRef}
              type="file"
              multiple
              {...({ webkitdirectory: '' } as React.InputHTMLAttributes<HTMLInputElement>)}
              onChange={handleFallbackFolderUpload}
              className="hidden"
            />
            <button
              type="button"
              data-testid="fallback-root-folder-btn"
              disabled={scanningRoot}
              onClick={() => rootFallbackFolderRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-60 whitespace-nowrap"
            >
              <Upload className="h-3.5 w-3.5" />
              Cargar carpeta (modo compatible)
            </button>

            {workspaceMode === 'REAL' && realWorkspace.isLinked && (
              <button
                type="button"
                data-testid="unlink-reset-real-btn"
                disabled={scanningRoot}
                onClick={() => setConfirmUnlink(true)}
                className="inline-flex items-center gap-1.5 rounded-md border border-red-200 bg-white px-3 py-2 text-xs font-medium text-red-700 hover:bg-red-50 disabled:opacity-60 whitespace-nowrap"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Desvincular
              </button>
            )}
          </div>
        </div>

        {workspaceMode === 'DEMO' && (
          <div className="rounded-md border border-amber-200 bg-amber-50/70 px-3.5 py-2.5 text-xs text-amber-950">
            <strong>Estás viendo la Demo:</strong> al vincular tu carpeta local aquí, la aplicación cambiará
            automáticamente a tu <strong>Espacio Real desde 0</strong>, eliminará cualquier dato de demostración y
            reflejará únicamente tus archivos (incluso si hoy solo tienes <code className="font-mono">00_MAESTROS/</code>).
          </div>
        )}

        {/* Folder structure guide */}
        <div className="grid grid-cols-1 gap-3 md:grid-cols-3 text-xs">
          <div className="rounded-md border border-slate-200 bg-slate-50/70 p-3 space-y-1">
            <div className="font-mono text-[11px] font-semibold text-[#0F2942]">00_MAESTROS/</div>
            <p className="text-slate-600 leading-relaxed">
              Presupuesto anual por área/cultivo, catálogo maestro de productos (TRIM + 12 dígitos) y equivalencias.
            </p>
          </div>
          <div className="rounded-md border border-slate-200 bg-slate-50/70 p-3 space-y-1">
            <div className="font-mono text-[11px] font-semibold text-teal-800">01_PEDIDO_1/ … 04_PEDIDO_4/</div>
            <p className="text-slate-600 leading-relaxed">
              Acepta cualquier carpeta <code className="font-mono text-[11px]">XX_*</code> con subcarpetas{' '}
              <code className="font-mono text-[11px]">01_SOLICITUDES</code>, <code className="font-mono text-[11px]">02_REQUERIMIENTOS_RQ</code> y{' '}
              <code className="font-mono text-[11px]">03_ORDENES_DE_COMPRA</code> (lee PDF oficiales de NISIRA, Excel y CSV).
            </p>
          </div>
          <div className="rounded-md border border-amber-200 bg-amber-50/60 p-3 space-y-1">
            <div className="font-mono text-[11px] font-semibold text-amber-900">05_EXCEPCIONES_EXTRAS/</div>
            <p className="text-amber-900/80 leading-relaxed">
              Se etiqueta automáticamente como <strong>Excepción</strong> y descuenta del presupuesto de campaña junto a los pedidos regulares.
            </p>
          </div>
        </div>

        {/* Last scan result banner */}
        {lastRootScan && (
          <div
            data-testid="root-scan-result-banner"
            className="rounded-md border border-teal-200 bg-teal-50/50 p-3.5 text-xs space-y-2.5"
          >
            <div className="flex flex-wrap items-center justify-between gap-2">
              <span className="font-semibold text-teal-900">
                Carpeta vinculada ({lastRootScan.rootFolderName}):{' '}
                {lastRootScan.newProcessedFiles.length} archivo(s) nuevos ·{' '}
                {lastRootScan.skippedDuplicatesCount} duplicados omitidos
              </span>
              <span className="font-mono-num text-[11px] text-teal-800">
                Carpetas detectadas:{' '}
                {lastRootScan.detectedOrderFolders.map((f) => f.pedidoCarpeta).join(' · ') || 'Solo 00_MAESTROS'}
              </span>
            </div>
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap gap-4 text-slate-700 tabular-nums">
                <span>
                  Presupuestos:{' '}
                  <strong>{lastRootScan.budgetsUva.length + lastRootScan.budgetsArandanos.length}</strong>
                </span>
                <span>
                  Catálogo maestro: <strong>{lastRootScan.catalogItems.length}</strong>
                </span>
                <span>
                  Equivalencias:{' '}
                  <strong>{lastRootScan.equivalencesUva.length + lastRootScan.equivalencesArandanos.length}</strong>
                </span>
                <span>Solicitudes Uva: <strong>+{lastRootScan.requestsUva.length}</strong></span>
                <span>Solicitudes Arándanos: <strong>+{lastRootScan.requestsArandanos.length}</strong></span>
                <span>
                  OCs: <strong>+{lastRootScan.ocLinesUva.length + lastRootScan.ocLinesArandanos.length}</strong>
                </span>
              </div>
              <button
                type="button"
                data-testid="goto-real-dashboard-after-scan-btn"
                onClick={() => setActiveModule('dashboard')}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap"
              >
                Ver Dashboard Real
                <ArrowRight className="h-3.5 w-3.5" />
              </button>
            </div>
            {lastRootScan.warnings.length > 0 && (
              <div className="text-amber-800 text-[11px]">
                Observaciones: {lastRootScan.warnings.slice(0, 3).join(' · ')}
              </div>
            )}
          </div>
        )}

        {/* Processed files deduplication table */}
        {rootFiles.length > 0 && (
          <div className="space-y-2 border-t border-slate-100 pt-3">
            <div className="flex items-center justify-between text-xs">
              <span className="font-semibold text-slate-800">
                Archivos indexados desde carpeta raíz ({rootFiles.length} en este cultivo)
              </span>
              {settings.rootFolderName && (
                <span className="font-mono text-[11px] text-slate-500">
                  Raíz vinculada: {settings.rootFolderName}
                </span>
              )}
            </div>
            <div className="max-h-44 overflow-auto rounded border border-slate-200">
              <table className="min-w-full text-xs">
                <thead className="bg-slate-50 sticky top-0 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-1.5 px-3 font-semibold">Ruta relativa</th>
                    <th className="py-1.5 px-3 font-semibold">Carpeta</th>
                    <th className="py-1.5 px-3 font-semibold">Categoría</th>
                    <th className="py-1.5 px-3 font-semibold">Tipo</th>
                    <th className="py-1.5 px-3 font-semibold">Resumen</th>
                    <th className="py-1.5 px-3 font-semibold text-right">Procesado</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {rootFiles.map((rf) => (
                    <tr key={rf.id} className="hover:bg-slate-50">
                      <td className="py-1.5 px-3 font-mono text-[11px] text-slate-800">{rf.relativePath}</td>
                      <td className="py-1.5 px-3 font-mono-num text-slate-600">{rf.pedidoCarpeta ?? '00_MAESTROS'}</td>
                      <td className="py-1.5 px-3 text-slate-600">{rf.category}</td>
                      <td className="py-1.5 px-3">
                        <span className={rf.tipoPedido === 'EXCEPCION' ? 'text-amber-800 font-semibold' : 'text-slate-600'}>
                          {rf.tipoPedido === 'EXCEPCION' ? 'Excepción' : rf.tipoPedido === 'REGULAR' ? 'Regular' : 'Maestro'}
                        </span>
                      </td>
                      <td className="py-1.5 px-3 text-slate-600">{rf.summary}</td>
                      <td className="py-1.5 px-3 text-right font-mono-num text-slate-500">
                        {formatDatePe(rf.importedAt)}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>

      {/* Section 0B: 3-Excel Master Templates Pack for 00_MAESTROS/ */}
      <div
        data-testid="master-templates-pack-section"
        className="rounded-lg border border-slate-200 bg-white p-5 space-y-4"
      >
        <div className="flex flex-col gap-3 lg:flex-row lg:items-start lg:justify-between">
          <div className="space-y-1">
            <div className="flex items-center gap-2">
              <FileSpreadsheet className="h-4 w-4 text-teal-700" />
              <h3 className="text-sm font-semibold text-slate-900">
                Plantillas Excel para <code className="font-mono text-xs bg-slate-100 px-1.5 py-0.5 rounded">00_MAESTROS/</code> (3 archivos listos para leer)
              </h3>
            </div>
            <p className="text-xs text-slate-600 max-w-2xl leading-relaxed">
              Descarga los 3 libros <code className="font-mono text-[11px]">.xlsx</code> con cabeceras exactas, validaciones desplegables,
              formato de texto en códigos de 12/16 dígitos y hoja <code className="font-mono text-[11px]">INSTRUCCIONES</code>.
              Colócalos en tu carpeta <code className="font-mono text-[11px]">00_MAESTROS/</code> y pulsa <strong>Vincular Carpeta Raíz</strong>.
            </p>
          </div>

          <button
            type="button"
            data-testid="download-all-master-templates-btn"
            disabled={generatingMasterTpl !== null}
            onClick={() => handleDownloadMasterTemplate('ALL')}
            className="inline-flex items-center gap-2 rounded-md bg-teal-700 px-4 py-2 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            <Download className="h-3.5 w-3.5" />
            {generatingMasterTpl === 'ALL'
              ? 'Generando 3 plantillas...'
              : 'Descargar las 3 plantillas (.xlsx)'}
          </button>
        </div>

        {/* Template configuration controls */}
        <div className="flex flex-wrap items-end gap-4 rounded-md border border-slate-200 bg-slate-50/70 p-3">
          <div>
            <label
              htmlFor="master-tpl-campana"
              className="block text-[11px] font-medium text-slate-600 mb-1"
            >
              Campaña para Presupuesto (Abr → Mar)
            </label>
            <input
              id="master-tpl-campana"
              data-testid="master-tpl-campana-input"
              type="text"
              value={masterTplCampana}
              onChange={(e) => setMasterTplCampana(e.target.value)}
              placeholder="27_28"
              className="w-32 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs font-mono-num focus:border-teal-600 focus:outline-none"
            />
          </div>

          <div className="flex-1 min-w-[260px]">
            <span className="block text-[11px] font-medium text-slate-600 mb-1">
              Contenido inicial de los 3 archivos
            </span>
            <div className="inline-flex items-center gap-1 rounded-md bg-slate-200/70 p-0.5">
              <button
                type="button"
                data-testid="master-tpl-mode-empty"
                onClick={() => setMasterTplMode('EMPTY_WITH_EXAMPLES')}
                className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                  masterTplMode === 'EMPTY_WITH_EXAMPLES'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Plantilla limpia con ejemplos
              </button>
              <button
                type="button"
                data-testid="master-tpl-mode-prefill"
                onClick={() => setMasterTplMode('PREFILL_CURRENT')}
                className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                  masterTplMode === 'PREFILL_CURRENT'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Prellenar con datos actuales
              </button>
            </div>
          </div>
        </div>

        {/* 3 Master Excel Cards */}
        <div className="grid grid-cols-1 gap-3 md:grid-cols-3 text-xs">
          {/* Card 1: Catalog */}
          <div className="flex flex-col justify-between rounded-md border border-slate-200 bg-white p-3.5 space-y-3">
            <div className="space-y-1.5">
              <div className="flex items-center justify-between gap-2">
                <span className="font-semibold text-slate-900">1. Catálogo de Productos</span>
                <span className="font-mono text-[10px] text-teal-800">12 díg. · 4 dec.</span>
              </div>
              <div className="font-mono text-[11px] text-[#0F2942] bg-slate-50 border border-slate-200/80 rounded px-2 py-1 truncate">
                Catalogo_Utiles_NISIRA.xlsx
              </div>
              <p className="text-slate-600 leading-relaxed">
                Columnas: <code className="font-mono text-[10px]">IDPRODUCTO</code>,{' '}
                <code className="font-mono text-[10px]">DSC_PRODUCTO</code>,{' '}
                <code className="font-mono text-[10px]">IDMEDIDA</code>,{' '}
                <code className="font-mono text-[10px]">PRECIOMEX</code> y{' '}
                <code className="font-mono text-[10px]">MONEDA</code> (desplegable USD/PEN).
              </p>
            </div>
            <button
              type="button"
              data-testid="download-template-catalog-btn"
              disabled={generatingMasterTpl !== null}
              onClick={() => handleDownloadMasterTemplate('CATALOG')}
              className="inline-flex w-full items-center justify-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-50 disabled:opacity-60"
            >
              <Download className="h-3.5 w-3.5 text-teal-700" />
              {generatingMasterTpl === 'CATALOG' ? 'Generando...' : 'Descargar Catálogo (.xlsx)'}
            </button>
          </div>

          {/* Card 2: Equivalences */}
          <div className="flex flex-col justify-between rounded-md border border-slate-200 bg-white p-3.5 space-y-3">
            <div className="space-y-1.5">
              <div className="flex items-center justify-between gap-2">
                <span className="font-semibold text-slate-900">2. Equivalencias NISIRA</span>
                <span className="font-mono text-[10px] text-teal-800">Uva + Arándanos</span>
              </div>
              <div className="font-mono text-[11px] text-[#0F2942] bg-slate-50 border border-slate-200/80 rounded px-2 py-1 truncate">
                Equivalencias_Consumidores.xlsx
              </div>
              <p className="text-slate-600 leading-relaxed">
                Columnas: <code className="font-mono text-[10px]">CULTIVO</code>,{' '}
                <code className="font-mono text-[10px]">SEDE</code>,{' '}
                <code className="font-mono text-[10px]">AREA</code>,{' '}
                <code className="font-mono text-[10px]">COD_CONSUMIDOR_RQ</code>,{' '}
                <code className="font-mono text-[10px]">COD_CONSUMIDOR_COMPRA</code> y{' '}
                <code className="font-mono text-[10px]">PARTIDA_PRESUPUESTAL</code> (16 díg.).
              </p>
            </div>
            <button
              type="button"
              data-testid="download-template-equivalences-btn"
              disabled={generatingMasterTpl !== null}
              onClick={() => handleDownloadMasterTemplate('EQUIVALENCES')}
              className="inline-flex w-full items-center justify-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-50 disabled:opacity-60"
            >
              <Download className="h-3.5 w-3.5 text-teal-700" />
              {generatingMasterTpl === 'EQUIVALENCES' ? 'Generando...' : 'Descargar Equivalencias (.xlsx)'}
            </button>
          </div>

          {/* Card 3: Budget */}
          <div className="flex flex-col justify-between rounded-md border border-slate-200 bg-white p-3.5 space-y-3">
            <div className="space-y-1.5">
              <div className="flex items-center justify-between gap-2">
                <span className="font-semibold text-slate-900">3. Presupuesto Área / Cultivo</span>
                <span className="font-mono text-[10px] text-teal-800">USD / PEN</span>
              </div>
              <div className="font-mono text-[11px] text-[#0F2942] bg-slate-50 border border-slate-200/80 rounded px-2 py-1 truncate">
                Presupuesto_Campana_{safeMasterCampana}.xlsx
              </div>
              <p className="text-slate-600 leading-relaxed">
                Columnas: <code className="font-mono text-[10px]">CULTIVO</code>,{' '}
                <code className="font-mono text-[10px]">CAMPANA</code>,{' '}
                <code className="font-mono text-[10px]">GERENCIA</code>,{' '}
                <code className="font-mono text-[10px]">AREA</code>,{' '}
                <code className="font-mono text-[10px]">SEDE</code>,{' '}
                <code className="font-mono text-[10px]">PRESUPUESTO_USD</code> y{' '}
                <code className="font-mono text-[10px]">PRESUPUESTO_PEN</code>.
              </p>
            </div>
            <button
              type="button"
              data-testid="download-template-budget-btn"
              disabled={generatingMasterTpl !== null}
              onClick={() => handleDownloadMasterTemplate('BUDGET')}
              className="inline-flex w-full items-center justify-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-50 disabled:opacity-60"
            >
              <Download className="h-3.5 w-3.5 text-teal-700" />
              {generatingMasterTpl === 'BUDGET' ? 'Generando...' : 'Descargar Presupuesto (.xlsx)'}
            </button>
          </div>
        </div>
      </div>

      {/* Section 1: Unified Multi-Crop User Responses Importer */}
      <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
        <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              1. Subir archivo unificado o múltiples respuestas (.xlsx / .xls / .csv)
            </h3>
            <p className="text-xs text-slate-500 mt-0.5">
              Un solo libro basta: las 7 hojas de fundos Uva (incl. LA ESPERANZA 1/2/3) van automáticamente a <strong>Uva</strong> y la hoja <strong>PISCU</strong> (Campo/Packing) va automáticamente a <strong>Arándanos</strong>.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2">
            <div>
              <label htmlFor="imp-periodo" className="block text-[11px] font-medium text-slate-600 mb-0.5">
                Periodo (YYYY-MM)
              </label>
              <input
                id="imp-periodo"
                type="text"
                value={lotePeriodo}
                onChange={(e) => setLotePeriodo(e.target.value)}
                className="w-28 rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono-num"
              />
            </div>
            <div>
              <label htmlFor="imp-lote" className="block text-[11px] font-medium text-slate-600 mb-0.5">
                Carpeta / Lote
              </label>
              <input
                id="imp-lote"
                type="text"
                value={loteEtiqueta}
                onChange={(e) => setLoteEtiqueta(e.target.value)}
                className="w-40 rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
            </div>
            <div>
              <label htmlFor="imp-tipo-pedido" className="block text-[11px] font-medium text-slate-600 mb-0.5">
                Tipo de pedido
              </label>
              <select
                id="imp-tipo-pedido"
                value={tipoPedidoManual}
                onChange={(e) => setTipoPedidoManual(e.target.value as OrderType)}
                className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
              >
                <option value="REGULAR">Regular (01–04)</option>
                <option value="EXCEPCION">Excepción / Extra (05)</option>
              </select>
            </div>
          </div>
        </div>

        <div
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragging(true);
          }}
          onDragLeave={() => setIsDragging(false)}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragging(false);
            if (e.dataTransfer.files?.length) {
              void processIncomingFiles(e.dataTransfer.files);
            }
          }}
          className={`flex flex-col items-center justify-center rounded-lg border-2 border-dashed p-8 text-center transition-colors ${
            isDragging ? 'border-teal-600 bg-teal-50/40' : 'border-slate-300 bg-slate-50/60'
          }`}
        >
          <Upload className="h-7 w-7 text-slate-500 mb-2" />
          <p className="text-sm font-medium text-slate-800">
            Arrastra el archivo Excel unificado (Uva + Piscu Arándanos) o varios archivos aquí
          </p>
          <p className="text-xs text-slate-500 mt-1">
            Clasificación automática por cultivo (Piscu/Pisco → Arándanos · Resto de fundos → Uva) y consumidor NISIRA por sede
          </p>
          <input
            ref={multiFileRef}
            type="file"
            multiple
            accept=".xlsx,.xls,.csv"
            onChange={(e) => {
              if (e.target.files?.length) void processIncomingFiles(e.target.files);
              e.target.value = '';
            }}
            className="hidden"
          />
          <button
            type="button"
            onClick={() => multiFileRef.current?.click()}
            className="mt-4 inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-4 py-2 text-xs font-medium text-white hover:bg-[#173b5c]"
          >
            <FileSpreadsheet className="h-3.5 w-3.5" />
            Seleccionar archivo(s) de solicitudes
          </button>
        </div>

        {/* Validation Preview */}
        {preview && (
          <div className="space-y-3 border-t border-slate-200 pt-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex flex-wrap items-center gap-4 text-xs">
                <span className="font-semibold text-slate-900">
                  Vista previa ({preview.rows.length} filas)
                </span>
                <span className="font-semibold text-[#0F2942]">
                  Uva: {preview.uvaCount}
                </span>
                <span className="font-semibold text-teal-800">
                  Arándanos (Pisco): {preview.arandanosCount}
                </span>
                <span className="inline-flex items-center gap-1 text-emerald-700 font-medium">
                  <CheckCircle2 className="h-3.5 w-3.5" /> {preview.validCount} válidas
                </span>
                {preview.errorCount > 0 && (
                  <span className="inline-flex items-center gap-1 text-red-700 font-medium">
                    <XCircle className="h-3.5 w-3.5" /> {preview.errorCount} con error
                  </span>
                )}
                {preview.duplicateCount > 0 && (
                  <span className="inline-flex items-center gap-1 text-amber-700 font-medium">
                    <AlertTriangle className="h-3.5 w-3.5" /> {preview.duplicateCount} duplicadas
                  </span>
                )}
              </div>

              <div className="flex items-center gap-3">
                <label className="inline-flex items-center gap-1.5 text-xs text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={skipDuplicates}
                    onChange={(e) => setSkipDuplicates(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  Omitir duplicados exactos
                </label>
                <button
                  type="button"
                  onClick={() => setPreview(null)}
                  className="rounded-md border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
                >
                  Descartar
                </button>
                <button
                  type="button"
                  data-testid="confirm-unified-import-btn"
                  onClick={handleConfirmImportRequests}
                  className="rounded-md bg-teal-700 px-3.5 py-1.5 text-xs font-medium text-white hover:bg-teal-800 whitespace-nowrap"
                >
                  Confirmar y separar por cultivo
                </button>
              </div>
            </div>

            <div className="max-h-72 overflow-auto rounded border border-slate-200">
              <table className="min-w-full text-xs">
                <thead className="bg-slate-50 sticky top-0">
                  <tr className="border-b border-slate-200 text-left text-slate-600">
                    <th className="py-2 px-3 font-semibold">Cultivo destino</th>
                    <th className="py-2 px-3 font-semibold">Hoja</th>
                    <th className="py-2 px-3 font-semibold">Sede · Consumidor</th>
                    <th className="py-2 px-3 font-semibold">Área</th>
                    <th className="py-2 px-3 font-semibold">Producto</th>
                    <th className="py-2 px-3 font-semibold text-right">Cant.</th>
                    <th className="py-2 px-3 font-semibold">Validación</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {preview.rows.map((r) => (
                    <tr key={r.tempId} className={r.errors.length > 0 ? 'bg-red-50/50' : ''}>
                      <td className="py-1.5 px-3 font-semibold whitespace-nowrap">
                        <span className={r.targetCrop === 'ARANDANOS' ? 'text-teal-800' : 'text-[#0F2942]'}>
                          {CROP_LABELS[r.targetCrop]}
                        </span>
                      </td>
                      <td className="py-1.5 px-3 text-slate-500 whitespace-nowrap">{r.hojaOrigen}</td>
                      <td className="py-1.5 px-3 text-slate-800 whitespace-nowrap">
                        {r.needsSedeDisambiguation ? (
                          <div className="flex items-center gap-1.5">
                            <select
                              aria-label={`Seleccionar sede exacta fila ${r.filaOrigen}`}
                              value={r.sede}
                              onChange={(e) => handlePreviewSedeChange(r.tempId, e.target.value)}
                              className="rounded border border-amber-400 bg-amber-50 px-1.5 py-0.5 text-[11px] font-medium text-slate-900"
                            >
                              {(r.needsSedeDisambiguation === 'PISCO'
                                ? PISCO_SUBSEDES
                                : LA_ESPERANZA_SUBSEDES
                              ).map((opt) => (
                                <option key={opt} value={opt}>
                                  {opt}
                                </option>
                              ))}
                            </select>
                            <span className="font-mono-num text-[11px] text-teal-800">{r.consumidorPreview}</span>
                          </div>
                        ) : (
                          <span>
                            {r.sede}{' '}
                            <span className="font-mono-num text-[11px] text-teal-800">
                              ({r.consumidorPreview || 'Sin cons.'})
                            </span>
                          </span>
                        )}
                      </td>
                      <td className="py-1.5 px-3 text-slate-700">{r.area || 'Sin área'}</td>
                      <td className="py-1.5 px-3 text-slate-900 max-w-[200px] truncate">{r.producto || '—'}</td>
                      <td className="py-1.5 px-3 text-right font-mono-num font-semibold">{r.cantidad}</td>
                      <td className="py-1.5 px-3">
                        {r.errors.length > 0 ? (
                          <span className="text-red-700 font-medium">{r.errors.join(' · ')}</span>
                        ) : r.warnings.length > 0 ? (
                          <span className="text-amber-700 font-medium">{r.warnings.join(' · ')}</span>
                        ) : (
                          <span className="text-emerald-700 font-medium">
                            OK ({formatPen(r.cantidad * r.precioPresupuestadoPen)})
                          </span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>

      {/* Section 2: Master BD FORMATO Importer + Backup/Export */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
          <div className="flex items-start justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                2. Importación Inicial de Maestros (BD FORMATO)
              </h3>
              <p className="mt-1 text-xs text-slate-600 leading-relaxed">
                Carga tu libro <code className="font-mono text-[11px]">BD FORMATO PARA SOLICITAR UTILES DE OFICIN.xlsx</code>{' '}
                para absorber automáticamente los productos de la hoja{' '}
                <code className="font-mono text-[11px]">Salidas de Almacen  rpt_salid</code> (con{' '}
                <code className="font-mono text-[11px]">TRIM()</code>, deduplicación y clasificación por prefijo) y el
                maestro de gerencias y áreas de la hoja <code className="font-mono text-[11px]">AREAS</code>.
              </p>
            </div>
            <Database className="h-5 w-5 text-teal-700 shrink-0" />
          </div>

          <div className="rounded-md bg-slate-50 border border-slate-200 p-3 text-xs text-slate-600 space-y-1">
            <div>
              Catálogo actual en IndexedDB: <strong className="font-mono-num text-slate-900">{catalog.length}</strong> productos
            </div>
            <div>
              Áreas maestras actuales: <strong className="font-mono-num text-slate-900">{areas.length}</strong> áreas ·{' '}
              <span className="text-amber-700 font-medium">
                {areas.filter((a) => !a.resuelto).length} pendientes de revisión
              </span>
            </div>
          </div>

          <input
            ref={bdFileRef}
            type="file"
            accept=".xlsx,.xls"
            onChange={handleImportBdFormato}
            className="hidden"
          />
          <button
            type="button"
            disabled={importingBd}
            onClick={() => bdFileRef.current?.click()}
            className="inline-flex items-center gap-2 rounded-md bg-teal-700 px-4 py-2 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-60"
          >
            <Upload className="h-3.5 w-3.5" />
            {importingBd ? 'Procesando BD FORMATO...' : 'Cargar BD FORMATO (.xlsx)'}
          </button>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
          <div className="flex items-start justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                3. Exportación de Tablas y Respaldo Offline (JSON / CSV ;)
              </h3>
              <p className="mt-1 text-xs text-slate-600 leading-relaxed">
                Todos los CSV incluyen BOM UTF-8 y separador punto y coma (<code className="font-mono">;</code>) para
                abrir tildes y <code className="font-mono">ñ</code> directamente en Excel en español sin dañar códigos de 12 dígitos.
              </p>
            </div>
            <HardDriveDownload className="h-5 w-5 text-[#0F2942] shrink-0" />
          </div>

          <div className="flex flex-wrap gap-2">
            <button
              type="button"
              onClick={handleExportConsolidadoCsv}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Consolidado CSV (;)
            </button>
            <button
              type="button"
              onClick={handleExportConsolidadoXlsx}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <FileSpreadsheet className="h-3.5 w-3.5" />
              Consolidado Excel (.xlsx)
            </button>
            <button
              type="button"
              onClick={handleExportCatalogCsv}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Catálogo Limpio CSV (;)
            </button>
          </div>

          <div className="border-t border-slate-100 pt-3 flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={handleExportJsonBackup}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Exportar Respaldo JSON
            </button>
            <input
              ref={jsonBackupRef}
              type="file"
              accept=".json"
              onChange={handleSelectJsonBackup}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => jsonBackupRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <Upload className="h-3.5 w-3.5" />
              Restaurar Respaldo JSON
            </button>

            {isFileSystemAccessSupported() && (
              <>
                <button
                  type="button"
                  onClick={handleLinkBackupFolder}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  {backupDirHandle ? `Carpeta: ${backupDirHandle.name}` : 'Vincular Carpeta Respaldo'}
                </button>
                {backupDirHandle && (
                  <button
                    type="button"
                    onClick={handleSaveBackupToFolder}
                    className="inline-flex items-center gap-1.5 rounded-md bg-teal-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-teal-800 whitespace-nowrap"
                  >
                    Escribir respaldo ahora
                  </button>
                )}
              </>
            )}
          </div>
          {!isFileSystemAccessSupported() && (
            <p className="text-[11px] text-slate-500">
              Nota: La vinculación directa de carpeta local funciona de forma óptima en Google Chrome o Microsoft Edge.
            </p>
          )}
        </div>
      </div>

      <ConfirmModal
        open={Boolean(pendingBackupRestore)}
        title="Restaurar respaldo completo JSON"
        message={`Esto reemplazará todos los datos locales en IndexedDB con el respaldo del ${
          pendingBackupRestore?.exportedAt.slice(0, 10) ?? ''
        } (${pendingBackupRestore?.catalog.length ?? 0} productos, ${
          pendingBackupRestore?.requests.length ?? 0
        } solicitudes). ¿Desea continuar?`}
        confirmLabel="Sí, restaurar respaldo"
        destructive
        onCancel={() => setPendingBackupRestore(null)}
        onConfirm={async () => {
          if (!pendingBackupRestore) return;
          await importFullBackupObject(pendingBackupRestore);
          setPendingBackupRestore(null);
          notify('Respaldo JSON restaurado correctamente.', 'success');
        }}
      />

      <ConfirmModal
        open={confirmUnlink}
        title="Desvincular carpeta y reiniciar espacio real"
        message="Se borrará la memoria de la carpeta vinculada y los datos reales almacenados en IndexedDB para ambos cultivos (tus archivos en tu PC nunca se modifican). Podrás volver a vincular desde 0 cuando quieras."
        confirmLabel="Sí, desvincular y limpiar"
        destructive
        onCancel={() => setConfirmUnlink(false)}
        onConfirm={async () => {
          setConfirmUnlink(false);
          setLastRootScan(null);
          await unlinkAndResetRealWorkspace();
        }}
      />
    </div>
  );
};
