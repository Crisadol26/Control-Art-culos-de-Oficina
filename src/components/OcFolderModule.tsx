import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  Calculator,
  CheckCircle2,
  FolderOpen,
  History,
  RefreshCw,
  Settings2,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import { useAppStore } from '../context/AppStore';
import {
  formatDatePe,
  formatNumber,
  formatPen,
  formatUnitPricePen,
  formatUnitPriceUsd,
  normalizeCodeString,
  PriceRecalcResult,
} from '../core/calculations';
import { buildSampleOcLines } from '../core/seedData';
import { OcColumnMapping, OcPriceRule, ProcessedOcFile, PurchaseOrderLine } from '../core/types';
import { extractSheetHeadersAndSample, parseOcFileWithMapping } from '../services/fileParsers';
import {
  buildFileSignature,
  isFileSystemAccessSupported,
  pickLocalDirectory,
  readSpreadsheetFilesFromDirectory,
} from '../services/fileSystemAccess';
import { ConfirmModal, EmptyStateBox, SectionHeader } from './ui/CommonUi';

const OC_MAPPING_FIELDS: Array<{ key: keyof OcColumnMapping; label: string; required?: boolean }> = [
  { key: 'nroOc', label: 'NRO_OC (Número de Orden)', required: true },
  { key: 'fechaOc', label: 'FECHA_OC', required: true },
  { key: 'proveedor', label: 'PROVEEDOR' },
  { key: 'codigoProducto', label: 'CODIGO_PRODUCTO (12 dígitos)', required: true },
  { key: 'descripcion', label: 'DESCRIPCION' },
  { key: 'um', label: 'U.M.' },
  { key: 'cantidad', label: 'CANTIDAD', required: true },
  { key: 'precioUnitario', label: 'PRECIO_UNITARIO', required: true },
  { key: 'moneda', label: 'MONEDA (PEN/USD)' },
  { key: 'igvIncluido', label: 'IGV_INCLUIDO (Sí/No)' },
  { key: 'codConsumidor', label: 'COD_CONSUMIDOR (Opcional)' },
  { key: 'area', label: 'AREA (Opcional)' },
];

export const OcFolderModule: React.FC = () => {
  const {
    activeCrop,
    catalog,
    ocFiles,
    ocLines,
    priceHistory,
    settings,
    ocDirHandle,
    setOcDirHandle,
    setActiveModule,
    updateSettings,
    appendOcData,
    clearOcData,
    runPriceRecalculation,
    notify,
  } = useAppStore();

  const pendingCatalogCodes = useMemo(
    () => new Set(catalog.filter((c) => c.pendienteRevisionCatalogo).map((c) => normalizeCodeString(c.idProducto))),
    [catalog]
  );

  const [showMapper, setShowMapper] = useState(false);
  const [detectedHeaders, setDetectedHeaders] = useState<string[]>([]);
  const [draftMapping, setDraftMapping] = useState<OcColumnMapping>(settings.ocMapping);
  const [syncing, setSyncing] = useState(false);
  const [recalcModalResult, setRecalcModalResult] = useState<PriceRecalcResult | null>(null);
  const [confirmClearOpen, setConfirmClearOpen] = useState(false);
  const [activeSubTab, setActiveSubTab] = useState<'LINES' | 'HISTORY' | 'FILES'>('LINES');

  const fileInputRef = useRef<HTMLInputElement>(null);
  const inspectInputRef = useRef<HTMLInputElement>(null);

  const absorbFiles = async (files: File[], source: 'DIRECTORY' | 'UPLOAD') => {
    setSyncing(true);
    try {
      const existingSigs = new Set(ocFiles.map((f) => f.signature));
      const newFiles: ProcessedOcFile[] = [];
      const newLines: PurchaseOrderLine[] = [];
      let skipped = 0;

      for (const file of files) {
        const signature = buildFileSignature(file);
        if (existingSigs.has(signature)) {
          skipped++;
          continue;
        }
        const fileId = `ocf-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
        const parsedLines = await parseOcFileWithMapping({
          file,
          fileId,
          mapping: settings.ocMapping,
          settings,
        });
        if (parsedLines.length > 0) {
          newFiles.push({
            id: fileId,
            fileName: file.name,
            fileSize: file.size,
            lastModified: file.lastModified,
            signature,
            importedAt: new Date().toISOString(),
            lineCount: parsedLines.length,
            source,
          });
          newLines.push(...parsedLines);
          existingSigs.add(signature);
        }
      }

      if (newFiles.length === 0) {
        notify(
          skipped > 0
            ? `Carpeta al día: ${skipped} archivo(s) ya habían sido procesados anteriormente.`
            : 'No se encontraron líneas válidas con el mapeo de columnas actual. Revisa el Asistente de Mapeo.',
          skipped > 0 ? 'info' : 'warning'
        );
        return;
      }

      const res = await appendOcData(newFiles, newLines);
      notify(
        `Sincronización completada: ${newFiles.length} archivo(s) nuevos · ${newLines.length} líneas de OC importadas${
          res.autoCreatedCatalogCount > 0
            ? ` · ${res.autoCreatedCatalogCount} código(s) creados como "Pendiente de revisar en catálogo"`
            : ''
        }${skipped > 0 ? ` (${skipped} ya procesados omitidos)` : ''}.`,
        res.autoCreatedCatalogCount > 0 ? 'warning' : 'success'
      );
    } catch (err) {
      notify(`Error leyendo OC: ${err instanceof Error ? err.message : 'Formato inválido'}`, 'error');
    } finally {
      setSyncing(false);
    }
  };

  const handleLinkOcFolder = async () => {
    try {
      const handle = await pickLocalDirectory('read');
      if (!handle) return;
      setOcDirHandle(handle);
      await updateSettings({ ocFolderName: handle.name });
      notify(`Carpeta local de OC vinculada: "${handle.name}". Ahora puedes sincronizar sus archivos.`, 'success');
    } catch (err) {
      notify(err instanceof Error ? err.message : 'No se pudo vincular la carpeta.', 'warning');
    }
  };

  const handleSyncOcFolder = async () => {
    if (!ocDirHandle) {
      notify('Primero vincula una carpeta local de OC o sube los archivos manualmente.', 'warning');
      return;
    }
    try {
      const files = await readSpreadsheetFilesFromDirectory(ocDirHandle);
      if (files.length === 0) {
        notify(`La carpeta "${ocDirHandle.name}" no contiene archivos .xlsx, .xls o .csv.`, 'info');
        return;
      }
      await absorbFiles(files, 'DIRECTORY');
    } catch (err) {
      notify(err instanceof Error ? err.message : 'Error accediendo a la carpeta.', 'error');
    }
  };

  const handleInspectFileForMapper = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const { headers } = await extractSheetHeadersAndSample(file);
      setDetectedHeaders(headers);
      setShowMapper(true);
      notify(`${headers.length} columnas detectadas en "${file.name}". Asigna el mapeo y guarda.`, 'info');
    } catch {
      notify('No se pudieron leer encabezados del archivo.', 'error');
    } finally {
      e.target.value = '';
    }
  };

  const handleSaveMapping = async () => {
    await updateSettings({ ocMapping: draftMapping }, 'Actualización de mapeo de columnas OC');
    setShowMapper(false);
    notify('Mapeo de columnas OC guardado permanentemente en IndexedDB.', 'success');
  };

  const handleLoadSampleOc = async () => {
    const sampleLines = buildSampleOcLines(settings.tipoCambioUsdPen, activeCrop);
    const sampleFile: ProcessedOcFile = {
      id: `sample-oc-file-${activeCrop}-2027-04`,
      fileName: `OC_NISIRA_${activeCrop}_2027_04_UTILES.xlsx`,
      fileSize: 18420,
      lastModified: Date.now(),
      signature: `sample-oc-${activeCrop}-2027-04`,
      importedAt: new Date().toISOString(),
      lineCount: sampleLines.length,
      source: 'SAMPLE',
    };
    if (ocFiles.some((f) => f.signature === sampleFile.signature)) {
      notify('El lote OC de prueba ya está cargado.', 'info');
      return;
    }
    await appendOcData([sampleFile], sampleLines);
    notify(
      'Lote OC de prueba cargado (4 líneas con variaciones en PEN y USD). Ejecuta "Recalcular presupuestos" para ver el impacto.',
      'success'
    );
  };

  const handleRecalculateAll = async () => {
    if (ocLines.length === 0) {
      notify('Carga primero al menos una Orden de Compra para recalcular precios reales.', 'warning');
      return;
    }
    const result = await runPriceRecalculation();
    setRecalcModalResult(result);
  };

  return (
    <div className="space-y-6">
      <SectionHeader
        title="Carpeta de Órdenes de Compra (OC) y Actualización Real de Precios"
        subtitle="Vincula tu carpeta local de OC descargadas de NISIRA, normaliza USD/PEN e IGV, y actualiza automáticamente el presupuesto real descontado a cada área."
        actions={
          <>
            <button
              type="button"
              onClick={() => {
                setDraftMapping(settings.ocMapping);
                setShowMapper((v) => !v);
              }}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Settings2 className="h-3.5 w-3.5" />
              Mapeo de columnas OC
            </button>
            <button
              type="button"
              onClick={handleRecalculateAll}
              disabled={ocLines.length === 0}
              className="inline-flex items-center gap-1.5 rounded-md bg-teal-700 px-3.5 py-2 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <Calculator className="h-3.5 w-3.5" />
              Recalcular presupuestos de todas las áreas
            </button>
          </>
        }
      />

      {/* Folder Link & Controls Panel */}
      <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
        <div className="flex flex-col gap-4 lg:flex-row lg:items-center lg:justify-between">
          <div className="space-y-1">
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <span className="font-semibold text-slate-900">Conexión con carpeta local de OC</span>
              <span className="text-slate-400">·</span>
              <span className="text-slate-600">
                {ocDirHandle
                  ? `Vinculada: ${ocDirHandle.name}`
                  : settings.ocFolderName
                    ? `Última carpeta: ${settings.ocFolderName} (vuelve a vincular por seguridad del navegador)`
                    : 'Ninguna carpeta vinculada'}
              </span>
            </div>
            <p className="text-xs text-slate-500">
              {isFileSystemAccessSupported()
                ? 'Compatible con File System Access API (óptimo en Chrome / Edge). Identifica archivos nuevos por nombre, tamaño y fecha sin duplicar registros.'
                : 'Aviso: Tu navegador actual no expone showDirectoryPicker; utiliza Chrome o Edge para vinculación directa o sube tus archivos OC abajo.'}
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {isFileSystemAccessSupported() && (
              <>
                <button
                  type="button"
                  onClick={handleLinkOcFolder}
                  className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  Vincular Carpeta de OC
                </button>
                <button
                  type="button"
                  onClick={handleSyncOcFolder}
                  disabled={!ocDirHandle || syncing}
                  className="inline-flex items-center gap-1.5 rounded-md border border-teal-700 bg-white px-3.5 py-2 text-xs font-medium text-teal-800 hover:bg-teal-50 disabled:opacity-50 whitespace-nowrap"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${syncing ? 'animate-spin' : ''}`} />
                  Sincronizar / Absorber OC
                </button>
              </>
            )}

            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.csv"
              onChange={(e) => {
                if (e.target.files?.length) void absorbFiles(Array.from(e.target.files), 'UPLOAD');
                e.target.value = '';
              }}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <Upload className="h-3.5 w-3.5" />
              Subir archivos OC (.xlsx / .csv)
            </button>
          </div>
        </div>

        {/* Rule, IGV 18% & Currency Normalization Strip */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-3.5 text-xs">
          <div className="flex flex-wrap items-center gap-4">
            <div className="flex items-center gap-1.5">
              <label htmlFor="oc-rule" className="font-medium text-slate-700">
                Regla OC:
              </label>
              <select
                id="oc-rule"
                value={settings.ocPriceRule}
                onChange={(e) =>
                  void updateSettings({ ocPriceRule: e.target.value as OcPriceRule }, 'Cambio de regla de precio OC')
                }
                className="rounded border border-slate-300 bg-white px-2 py-1 text-xs"
              >
                <option value="LAST_OC">Última OC por fecha</option>
                <option value="WEIGHTED_AVG">Promedio ponderado</option>
                <option value="CONSUMER_PERIOD">Por Cod.Consumidor + Periodo</option>
              </select>
            </div>

            <div className="flex flex-wrap items-center gap-1.5">
              <span className="font-medium text-slate-700">Control IGV ({settings.igvPct}%):</span>
              <div className="inline-flex rounded-md bg-slate-100 p-0.5">
                <button
                  type="button"
                  data-testid="oc-igv-without"
                  onClick={async () => {
                    if (!settings.normalizarConIgv) return;
                    await updateSettings({ normalizarConIgv: false }, 'Normalización OC sin IGV (valor venta)');
                    notify('OC normalizadas sin IGV (valor venta) con hasta 4 decimales.', 'info');
                  }}
                  className={`rounded px-2.5 py-1 text-[11px] font-medium transition-colors whitespace-nowrap ${
                    !settings.normalizarConIgv ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Sin IGV (valor venta)
                </button>
                <button
                  type="button"
                  data-testid="oc-igv-with"
                  onClick={async () => {
                    if (settings.normalizarConIgv) return;
                    await updateSettings({ normalizarConIgv: true }, `Normalización OC con IGV (+${settings.igvPct}%)`);
                    notify(`Control IGV activo: se suma +${settings.igvPct}% a reportes OC que vengan sin IGV.`, 'success');
                  }}
                  className={`rounded px-2.5 py-1 text-[11px] font-medium transition-colors whitespace-nowrap ${
                    settings.normalizarConIgv ? 'bg-teal-700 text-white shadow-sm' : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Con IGV (+{settings.igvPct}% si viene sin IGV)
                </button>
              </div>
            </div>

            <span className="text-slate-600 font-mono-num">
              TC: <strong>S/ {settings.tipoCambioUsdPen.toFixed(2)}</strong>
            </span>
          </div>

          {ocLines.length > 0 && (
            <button
              type="button"
              onClick={() => setConfirmClearOpen(true)}
              className="inline-flex items-center gap-1 text-red-700 hover:text-red-900 font-medium"
            >
              <Trash2 className="h-3.5 w-3.5" />
              Limpiar OC cargadas
            </button>
          )}
        </div>
      </div>

      {/* Pending Catalog Review Banner */}
      {pendingCatalogCodes.size > 0 && (
        <div
          data-testid="oc-pending-catalog-banner"
          className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-amber-300 bg-amber-50/70 px-4 py-3 text-xs text-amber-950"
        >
          <div className="flex items-center gap-2">
            <AlertTriangle className="h-4 w-4 text-amber-700 shrink-0" />
            <span>
              Se detectaron <strong>{pendingCatalogCodes.size}</strong> código(s) de OC que no figuraban en{' '}
              <span className="font-mono-num">CATALOGO_PRODUCTOS</span> y se crearon automáticamente como{' '}
              <strong>&ldquo;Pendiente de revisar en catálogo&rdquo;</strong> sin descartarlos.
            </span>
          </div>
          <button
            type="button"
            onClick={() => setActiveModule('maestros')}
            className="inline-flex items-center gap-1 rounded-md bg-amber-800 px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-amber-900 whitespace-nowrap"
          >
            Revisar en Catálogo
            <ArrowRight className="h-3 w-3" />
          </button>
        </div>
      )}

      {/* Column Mapping Wizard */}
      {showMapper && (
        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                Asistente de Mapeo de Columnas OC (guardar una sola vez)
              </h3>
              <p className="text-xs text-slate-500">
                Indica el nombre exacto de cada columna tal como aparece en tu reporte descargado de NISIRA.
              </p>
            </div>
            <div>
              <input
                ref={inspectInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleInspectFileForMapper}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => inspectInputRef.current?.click()}
                className="rounded border border-slate-300 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100"
              >
                Detectar columnas desde un archivo OC
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-4">
            {OC_MAPPING_FIELDS.map((field) => (
              <div key={field.key}>
                <label className="block text-[11px] font-medium text-slate-700 mb-1">
                  {field.label} {field.required && <span className="text-red-600">*</span>}
                </label>
                {detectedHeaders.length > 0 ? (
                  <select
                    value={draftMapping[field.key]}
                    onChange={(e) =>
                      setDraftMapping((prev) => ({ ...prev, [field.key]: e.target.value }))
                    }
                    className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-xs"
                  >
                    <option value="">— No aplica —</option>
                    {detectedHeaders.map((h) => (
                      <option key={h} value={h}>
                        {h}
                      </option>
                    ))}
                    {draftMapping[field.key] && !detectedHeaders.includes(draftMapping[field.key]) && (
                      <option value={draftMapping[field.key]}>{draftMapping[field.key]}</option>
                    )}
                  </select>
                ) : (
                  <input
                    type="text"
                    value={draftMapping[field.key]}
                    onChange={(e) =>
                      setDraftMapping((prev) => ({ ...prev, [field.key]: e.target.value }))
                    }
                    className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs font-mono-num"
                  />
                )}
              </div>
            ))}
          </div>

          <div className="flex justify-end gap-2 border-t border-slate-100 pt-3">
            <button
              type="button"
              onClick={() => setShowMapper(false)}
              className="rounded-md border border-slate-300 px-3.5 py-1.5 text-xs font-medium text-slate-700"
            >
              Cancelar
            </button>
            <button
              type="button"
              onClick={handleSaveMapping}
              className="rounded-md bg-[#0F2942] px-4 py-1.5 text-xs font-medium text-white hover:bg-[#173b5c]"
            >
              Guardar mapeo OC
            </button>
          </div>
        </div>
      )}

      {/* Main Content: Empty State vs Sub-Tabs */}
      {ocLines.length === 0 ? (
        <EmptyStateBox
          icon={<FolderOpen className="h-5 w-5" />}
          title="Aún no se han absorbido Órdenes de Compra (OC)"
          description="Vincula tu carpeta local de OC de NISIRA o sube tus archivos Excel/CSV con precios reales para actualizar automáticamente el consumo y la variación presupuestal de cada área."
          action={
            <>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-4 py-2 text-xs font-medium text-white hover:bg-[#173b5c]"
              >
                <Upload className="h-3.5 w-3.5" />
                Subir archivo OC (.xlsx / .csv)
              </button>
              <button
                type="button"
                onClick={handleLoadSampleOc}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <Sparkles className="h-3.5 w-3.5 text-teal-700" />
                Cargar lote OC de demostración
              </button>
            </>
          }
        />
      ) : (
        <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-200 px-4 py-3">
            <div className="flex items-center gap-1 rounded-md bg-slate-100 p-1">
              <button
                type="button"
                onClick={() => setActiveSubTab('LINES')}
                className={`rounded px-3 py-1 text-xs font-medium ${
                  activeSubTab === 'LINES' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
                }`}
              >
                Líneas de OC ({ocLines.length})
              </button>
              <button
                type="button"
                onClick={() => setActiveSubTab('HISTORY')}
                className={`inline-flex items-center gap-1 rounded px-3 py-1 text-xs font-medium ${
                  activeSubTab === 'HISTORY' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
                }`}
              >
                <History className="h-3 w-3" />
                Historial de Precios ({priceHistory.length})
              </button>
              <button
                type="button"
                onClick={() => setActiveSubTab('FILES')}
                className={`rounded px-3 py-1 text-xs font-medium ${
                  activeSubTab === 'FILES' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
                }`}
              >
                Archivos Procesados ({ocFiles.length})
              </button>
            </div>
          </div>

          {activeSubTab === 'LINES' && (
            <div className="overflow-x-auto">
              <table className="min-w-full text-xs" data-testid="oc-lines-table">
                <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-4 pr-3 font-semibold">Nro OC · Fecha</th>
                    <th className="py-2.5 px-3 font-semibold">Consumidor</th>
                    <th className="py-2.5 px-3 font-semibold">Proveedor</th>
                    <th className="py-2.5 px-3 font-semibold">Código / Producto</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Cantidad</th>
                    <th className="py-2.5 px-3 font-semibold text-right">P. Unitario Orig.</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Normalizado (PEN)</th>
                    <th className="py-2.5 pl-3 pr-4 font-semibold">Archivo</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {ocLines.map((l) => {
                    const isPendingCat = pendingCatalogCodes.has(normalizeCodeString(l.codigoProducto));
                    return (
                      <tr key={l.id} className={isPendingCat ? 'bg-amber-50/40 hover:bg-amber-50/70' : 'hover:bg-slate-50'}>
                        <td className="py-2.5 pl-4 pr-3 whitespace-nowrap">
                          <div className="font-mono-num font-semibold text-slate-900">{l.nroOc}</div>
                          <div className="text-[11px] text-slate-500">{formatDatePe(l.fechaOc)}</div>
                        </td>
                        <td className="py-2.5 px-3 font-mono-num text-[11px] font-medium text-slate-700 whitespace-nowrap">
                          {l.codConsumidor || '—'}
                        </td>
                        <td className="py-2.5 px-3 text-slate-700">{l.proveedor}</td>
                        <td className="py-2.5 px-3">
                          <div className="font-mono-num text-[11px] text-slate-500">{l.codigoProducto} · {l.um}</div>
                          <div className="font-medium text-slate-900">{l.descripcion || '—'}</div>
                          {isPendingCat && (
                            <div className="text-[10px] font-semibold text-amber-800 mt-0.5">
                              Pendiente de revisar en catálogo
                            </div>
                          )}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-semibold">{formatNumber(l.cantidad)}</td>
                        <td className="py-2.5 px-3 text-right font-mono-num text-slate-700 whitespace-nowrap">
                          {l.moneda === 'USD'
                            ? formatUnitPriceUsd(l.precioUnitarioOriginal)
                            : formatUnitPricePen(l.precioUnitarioOriginal)}
                          <div className="text-[10px] text-slate-400">
                            {l.moneda} · {l.igvIncluido ? 'Inc. IGV' : 'Sin IGV'}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-teal-800 whitespace-nowrap">
                          {formatUnitPricePen(l.precioUnitarioPen)}
                        </td>
                        <td className="py-2.5 pl-3 pr-4 text-slate-500 max-w-[180px] truncate">{l.archivoOrigen}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          )}

          {activeSubTab === 'HISTORY' && (
            <div className="overflow-x-auto">
              <table className="min-w-full text-xs">
                <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-4 pr-3 font-semibold">Código / Producto</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Presup. Antes</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Real OC</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Variación</th>
                    <th className="py-2.5 px-3 font-semibold">Nro OC · Fecha</th>
                    <th className="py-2.5 pl-3 pr-4 font-semibold">Proveedor · Archivo</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {priceHistory.map((h) => (
                    <tr key={h.id} className="hover:bg-slate-50">
                      <td className="py-2.5 pl-4 pr-3">
                        <div className="font-mono-num text-[11px] text-slate-500">{h.codigoProducto}</div>
                        <div className="font-medium text-slate-900">{h.producto}</div>
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-600">
                        {formatUnitPricePen(h.precioPresupuestadoAnteriorPen)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-slate-900">
                        {formatUnitPricePen(h.precioRealOcPen)}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right font-mono-num font-semibold ${
                          h.variacionPen > 0 ? 'text-red-700' : 'text-emerald-700'
                        }`}
                      >
                        {h.variacionPen > 0 ? '+' : ''}
                        {formatUnitPricePen(h.variacionPen)} ({h.variacionPct > 0 ? '+' : ''}
                        {h.variacionPct.toFixed(1)}%)
                      </td>
                      <td className="py-2.5 px-3 whitespace-nowrap">
                        <div className="font-mono-num font-medium">{h.nroOc}</div>
                        <div className="text-[11px] text-slate-500">{formatDatePe(h.fechaOc)}</div>
                      </td>
                      <td className="py-2.5 pl-3 pr-4 text-slate-600">
                        {h.proveedor} · <span className="text-slate-400">{h.archivoOrigen}</span>
                      </td>
                    </tr>
                  ))}
                  {priceHistory.length === 0 && (
                    <tr>
                      <td colSpan={6} className="py-8 text-center text-slate-500">
                        Presiona &ldquo;Recalcular presupuestos de todas las áreas&rdquo; para registrar el historial de variaciones.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}

          {activeSubTab === 'FILES' && (
            <div className="overflow-x-auto">
              <table className="min-w-full text-xs">
                <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-4 pr-3 font-semibold">Archivo</th>
                    <th className="py-2.5 px-3 font-semibold">Origen</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Líneas</th>
                    <th className="py-2.5 pl-3 pr-4 font-semibold">Importado</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {ocFiles.map((f) => (
                    <tr key={f.id}>
                      <td className="py-2.5 pl-4 pr-3 font-medium text-slate-900">{f.fileName}</td>
                      <td className="py-2.5 px-3 text-slate-600">{f.source}</td>
                      <td className="py-2.5 px-3 text-right font-mono-num">{f.lineCount}</td>
                      <td className="py-2.5 pl-3 pr-4 font-mono-num text-slate-500">{formatDatePe(f.importedAt)}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      {/* Recalculation Summary Modal */}
      {recalcModalResult && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="recalc-modal-title"
        >
          <div className="w-full max-w-2xl rounded-lg border border-slate-200 bg-white p-6 shadow-xl space-y-4 max-h-[85vh] overflow-y-auto">
            <div className="flex items-start justify-between gap-4">
              <div>
                <h3 id="recalc-modal-title" className="text-base font-semibold text-slate-900 flex items-center gap-2">
                  <CheckCircle2 className="h-5 w-5 text-emerald-600" />
                  Recálculo Presupuestal Completado
                </h3>
                <p className="text-xs text-slate-600 mt-0.5">
                  Los precios reales de OC fueron aplicados al conglomerado y descontados del presupuesto de cada área solicitante.
                </p>
              </div>
              <span
                className={`font-mono-num text-sm font-bold whitespace-nowrap shrink-0 ${
                  recalcModalResult.totalImpactoPen > 0 ? 'text-red-700' : 'text-emerald-700'
                }`}
              >
                Impacto neto: {recalcModalResult.totalImpactoPen > 0 ? '+' : ''}
                {formatPen(recalcModalResult.totalImpactoPen)}
              </span>
            </div>

            {recalcModalResult.impacts.length === 0 ? (
              <p className="text-xs text-slate-600 py-4">
                No hubo coincidencias nuevas de códigos entre las OC cargadas y las líneas del conglomerado.
              </p>
            ) : (
              <>
                <div className="overflow-x-auto rounded border border-slate-200">
                  <table className="min-w-full text-xs">
                    <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600">
                      <tr>
                        <th className="py-2 px-3 font-semibold">Producto</th>
                        <th className="py-2 px-3 font-semibold text-right">Antes (Presup.)</th>
                        <th className="py-2 px-3 font-semibold text-right">Después (OC)</th>
                        <th className="py-2 px-3 font-semibold text-right">Unid.</th>
                        <th className="py-2 px-3 font-semibold text-right">Impacto (S/)</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {recalcModalResult.impacts.map((imp) => (
                        <tr key={imp.codigoProducto}>
                          <td className="py-2 px-3">
                            <div className="font-mono-num text-[10px] text-slate-500">
                              {imp.codigoProducto} · {imp.nroOc}
                            </div>
                            <div className="font-medium text-slate-900">{imp.producto}</div>
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num text-slate-600">
                            {formatUnitPricePen(imp.precioAntesPen)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num font-semibold text-slate-900">
                            {formatUnitPricePen(imp.precioDespuesPen)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono-num">{imp.unidadesAfectadas}</td>
                          <td
                            className={`py-2 px-3 text-right font-mono-num font-semibold ${
                              imp.impactoTotalPen > 0 ? 'text-red-700' : 'text-emerald-700'
                            }`}
                          >
                            {imp.impactoTotalPen > 0 ? '+' : ''}
                            {formatPen(imp.impactoTotalPen)} ({imp.variacionPct > 0 ? '+' : ''}
                            {imp.variacionPct.toFixed(1)}%)
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                {recalcModalResult.areaImpacts.length > 0 && (
                  <div className="space-y-1.5">
                    <p className="text-xs font-semibold text-slate-800">Impacto presupuestal por área solicitante</p>
                    <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                      {recalcModalResult.areaImpacts.map((ai) => (
                        <div
                          key={`${ai.sede}-${ai.area}`}
                          className="flex items-center justify-between rounded border border-slate-200 px-3 py-2 text-xs"
                        >
                          <span className="text-slate-700 truncate pr-2">
                            <strong>{ai.sede}</strong> · {ai.area}
                          </span>
                          <span
                            className={`font-mono-num font-semibold whitespace-nowrap ${
                              ai.impactoPen > 0 ? 'text-red-700' : 'text-emerald-700'
                            }`}
                          >
                            {ai.impactoPen > 0 ? '+' : ''}
                            {formatPen(ai.impactoPen)}
                          </span>
                        </div>
                      ))}
                    </div>
                  </div>
                )}
              </>
            )}

            <div className="flex justify-end pt-2">
              <button
                type="button"
                onClick={() => setRecalcModalResult(null)}
                className="rounded-md bg-[#0F2942] px-4 py-2 text-xs font-medium text-white hover:bg-[#173b5c]"
              >
                Entendido
              </button>
            </div>
          </div>
        </div>
      )}

      <ConfirmModal
        open={confirmClearOpen}
        title="Limpiar Órdenes de Compra cargadas"
        message="Se eliminarán las OC absorbidas y se revertirán los precios reales aplicados en el conglomerado para volver al cálculo estimado. ¿Continuar?"
        confirmLabel="Sí, limpiar OC"
        destructive
        onCancel={() => setConfirmClearOpen(false)}
        onConfirm={async () => {
          await clearOcData();
          setConfirmClearOpen(false);
          notify('Órdenes de Compra eliminadas.', 'info');
        }}
      />
    </div>
  );
};
