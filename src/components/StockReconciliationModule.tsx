import React, { useMemo, useRef, useState } from 'react';
import {
  Download,
  Scale,
  Search,
  Settings2,
  Sparkles,
  Trash2,
  Upload,
} from 'lucide-react';
import { useAppStore } from '../context/AppStore';
import {
  buildCsvSemicolonWithBom,
  computeStockReconciliation,
  formatDatePe,
  formatNumber,
  StockReconciliationStatus,
} from '../core/calculations';
import { buildSampleRealStock } from '../core/seedData';
import { RealStockColumnMapping, RealStockInterpretation } from '../core/types';
import { extractSheetHeadersAndSample, parseRealStockFileWithMapping } from '../services/fileParsers';
import { downloadTextFile } from '../services/fileSystemAccess';
import { ConfirmModal, EmptyStateBox, SectionHeader, StockStatusLabel } from './ui/CommonUi';

const REAL_MAPPING_FIELDS: Array<{ key: keyof RealStockColumnMapping; label: string; required?: boolean }> = [
  { key: 'codigoProducto', label: 'CODIGO_PRODUCTO (12 dígitos)', required: true },
  { key: 'cantidadReal', label: 'CANTIDAD / RETIRO RQ', required: true },
  { key: 'descripcion', label: 'DESCRIPCION (Opcional)' },
  { key: 'fecha', label: 'FECHA' },
  { key: 'codConsumidor', label: 'CONSUMIDOR (Normalizado)' },
  { key: 'nroRq', label: 'NRO_RQ (Opcional)' },
  { key: 'sede', label: 'SEDE / ALMACÉN (Opcional)' },
];

export const StockReconciliationModule: React.FC = () => {
  const {
    activeCrop,
    requests,
    ocLines,
    realStock,
    catalog,
    settings,
    setRealStock,
    updateSettings,
    setActiveModule,
    notify,
  } = useAppStore();

  const [search, setSearch] = useState('');
  const [filterStatus, setFilterStatus] = useState<StockReconciliationStatus | 'ALL'>('ALL');
  const [activeSubTab, setActiveSubTab] = useState<'RECONCILIACION' | 'MOVIMIENTOS_RQ'>('RECONCILIACION');
  const [showMapper, setShowMapper] = useState(false);
  const [detectedHeaders, setDetectedHeaders] = useState<string[]>([]);
  const [draftMapping, setDraftMapping] = useState<RealStockColumnMapping>(settings.realStockMapping);
  const [confirmClearOpen, setConfirmClearOpen] = useState(false);

  const fileInputRef = useRef<HTMLInputElement>(null);
  const inspectRef = useRef<HTMLInputElement>(null);

  const allRows = useMemo(
    () => computeStockReconciliation({ requests, ocLines, realStock, catalog }),
    [requests, ocLines, realStock, catalog]
  );

  // Only show rows that have OC or Real data when reconciling, or all if user prefers
  const reconciledRows = useMemo(() => {
    const q = search.trim().toLowerCase();
    return allRows.filter((row) => {
      if (ocLines.length > 0 || realStock.length > 0) {
        // Keep rows participating in OC/Real or active requests
        if (row.totalOrdenadoOc === 0 && row.realCargado === 0 && row.totalSolicitado === 0) return false;
      }
      if (filterStatus !== 'ALL' && row.estado !== filterStatus) return false;
      if (q && !`${row.codigo} ${row.producto}`.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [allRows, ocLines.length, realStock.length, filterStatus, search]);

  const summary = useMemo(() => {
    let totalOc = 0;
    let totalReal = 0;
    let totalPendiente = 0;
    let pendientesCount = 0;
    let completosCount = 0;
    let sobreCount = 0;
    for (const r of allRows) {
      totalOc += r.totalOrdenadoOc;
      totalReal += r.realCargado;
      totalPendiente += r.pendienteOcMenosReal;
      if (r.totalOrdenadoOc > 0 || r.realCargado > 0) {
        if (r.estado === 'COMPLETO') completosCount++;
        else if (r.estado === 'PENDIENTE') pendientesCount++;
        else sobreCount++;
      }
    }
    return { totalOc, totalReal, totalPendiente, pendientesCount, completosCount, sobreCount };
  }, [allRows]);

  const handleUploadRealFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const entries = await parseRealStockFileWithMapping({
        file,
        mapping: settings.realStockMapping,
      });
      if (entries.length === 0) {
        notify('No se encontraron registros válidos con el mapeo actual. Revisa el Asistente de Mapeo.', 'warning');
        return;
      }
      await setRealStock(entries, `Importación RQ / Real de Almacén (${file.name})`);
      const rqCount = entries.filter((item) => item.tipoMovimiento === 'RQ_RETIRO').length;
      notify(
        rqCount > 0
          ? `${entries.length} movimiento(s) RQ de cantidades (retiro/consumo) cargados sin alterar precios.`
          : `${entries.length} registro(s) de Real de Almacén cargados.`,
        'success'
      );
    } catch (err) {
      notify(`Error al leer archivo RQ / Real: ${err instanceof Error ? err.message : 'Formato inválido'}`, 'error');
    } finally {
      e.target.value = '';
    }
  };

  const handleInspectRealHeaders = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const { headers } = await extractSheetHeadersAndSample(file);
      setDetectedHeaders(headers);
      setShowMapper(true);
      notify(`${headers.length} columnas detectadas en "${file.name}".`, 'info');
    } catch {
      notify('No se pudieron detectar encabezados.', 'error');
    } finally {
      e.target.value = '';
    }
  };

  const handleLoadSampleReal = async () => {
    const sample = buildSampleRealStock(activeCrop);
    await setRealStock(sample, 'Carga de Real de Almacén de demostración');
    notify('Datos de prueba de Real de Almacén cargados (4 productos).', 'success');
  };

  const handleExportCsv = () => {
    const headers = [
      'CODIGO',
      'PRODUCTO',
      'U.M.',
      'TOTAL_SOLICITADO',
      'TOTAL_RQ_ALMACEN',
      'TOTAL_ORDENADO_OC',
      'REAL_CARGADO',
      'PENDIENTE (OC - REAL)',
      'ESTADO',
    ];
    const rows = reconciledRows.map((r) => [
      r.codigo,
      r.producto,
      r.um,
      r.totalSolicitado,
      r.totalRqAlmacen,
      r.totalOrdenadoOc,
      r.realCargado,
      r.pendienteOcMenosReal,
      r.estado,
    ]);
    const csv = buildCsvSemicolonWithBom(headers, rows);
    downloadTextFile(csv, `Conciliacion_Stock_Pendiente_${new Date().toISOString().slice(0, 10)}.csv`);
    notify('Cuadro de conciliación exportado en CSV (;).', 'success');
  };

  const interpretationLabel =
    settings.realStockInterpretation === 'RECEPCIONES'
      ? 'Pendiente por recibir (en tránsito del proveedor)'
      : 'Pendiente / Saldo en stock físico';

  const hasData = ocLines.length > 0 || realStock.length > 0;

  return (
    <div className="space-y-6">
      <SectionHeader
        title="Conciliación de Stock Pendiente (OC − RQ / Real)"
        subtitle="Controla Stock Pendiente = Σ Órdenes de Compra (OC) − Real / Retiros RQ. Los Requerimientos (RQ) se absorben solo como movimiento de cantidades (retiro/consumo); las OC son la fuente oficial de precios y compras."
        actions={
          <>
            <button
              type="button"
              onClick={() => {
                setDraftMapping(settings.realStockMapping);
                setShowMapper((v) => !v);
              }}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Settings2 className="h-3.5 w-3.5" />
              Mapeo archivo RQ / Real
            </button>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              onChange={handleUploadRealFile}
              className="hidden"
            />
            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap shrink-0"
            >
              <Upload className="h-3.5 w-3.5" />
              Cargar RQ / Real (.xlsx / .csv)
            </button>
            {hasData && (
              <button
                type="button"
                onClick={handleExportCsv}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
              >
                <Download className="h-3.5 w-3.5" />
                Exportar CSV (;)
              </button>
            )}
          </>
        }
      />

      {/* Interpretation Selector & Formula Banner */}
      <div className="rounded-lg border border-slate-200 bg-white p-4 space-y-3">
        <div className="flex flex-col gap-3 lg:flex-row lg:items-center lg:justify-between">
          <div>
            <p className="text-xs font-semibold text-slate-900">
              Regla de negocio aplicada:{' '}
              <span className="font-mono-num text-teal-800">Stock Pendiente = Σ Órdenes de Compra (OC) − Real</span>
            </p>
            <p className="text-xs text-slate-500 mt-0.5">
              Interpretación activa ante gerencia: <strong className="text-slate-700">{interpretationLabel}</strong>
            </p>
          </div>
          <div className="flex items-center gap-1 rounded-md bg-slate-100 p-1">
            <button
              type="button"
              onClick={() =>
                void updateSettings({ realStockInterpretation: 'RECEPCIONES' as RealStockInterpretation })
              }
              className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                settings.realStockInterpretation === 'RECEPCIONES'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Opción A: Ingresos / Recepciones Reales
            </button>
            <button
              type="button"
              onClick={() =>
                void updateSettings({ realStockInterpretation: 'CONSUMO_STOCK' as RealStockInterpretation })
              }
              className={`rounded px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                settings.realStockInterpretation === 'CONSUMO_STOCK'
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Opción B: Consumo / Salida o Stock Físico Real
            </button>
          </div>
        </div>

        {hasData && (
          <div className="grid grid-cols-2 gap-3 sm:grid-cols-4 border-t border-slate-100 pt-3 text-xs">
            <div>
              <span className="text-slate-500 block">Σ Ordenado (OC)</span>
              <span className="text-lg font-bold font-mono-num text-slate-900">
                {formatNumber(summary.totalOc)} unid.
              </span>
            </div>
            <div>
              <span className="text-slate-500 block">Real Cargado</span>
              <span className="text-lg font-bold font-mono-num text-teal-800">
                {formatNumber(summary.totalReal)} unid.
              </span>
            </div>
            <div>
              <span className="text-slate-500 block">Pendiente Total (OC − Real)</span>
              <span
                className={`text-lg font-bold font-mono-num ${
                  summary.totalPendiente > 0
                    ? 'text-amber-700'
                    : summary.totalPendiente < 0
                      ? 'text-red-700'
                      : 'text-emerald-700'
                }`}
              >
                {formatNumber(summary.totalPendiente)} unid.
              </span>
            </div>
            <div className="flex flex-col justify-between">
              <span className="text-slate-500">Semáforo de ítems</span>
              <div className="text-[11px] font-medium space-x-2 tabular-nums">
                <span className="text-emerald-700">{summary.completosCount} completo</span>
                <span className="text-amber-700">{summary.pendientesCount} pendiente</span>
                <span className="text-red-700">{summary.sobreCount} sobre-recibido</span>
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Column Mapping Wizard */}
      {showMapper && (
        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">Mapeo de Columnas — Real de Almacén</h3>
              <p className="text-xs text-slate-500">
                Asigna los encabezados de tu reporte NISIRA de ingresos, recepciones o stock real.
              </p>
            </div>
            <div>
              <input
                ref={inspectRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleInspectRealHeaders}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => inspectRef.current?.click()}
                className="rounded border border-slate-300 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100"
              >
                Detectar columnas de archivo
              </button>
            </div>
          </div>
          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 lg:grid-cols-5">
            {REAL_MAPPING_FIELDS.map((field) => (
              <div key={field.key}>
                <label className="block text-[11px] font-medium text-slate-700 mb-1">
                  {field.label} {field.required && <span className="text-red-600">*</span>}
                </label>
                {detectedHeaders.length > 0 ? (
                  <select
                    value={draftMapping[field.key] ?? ''}
                    onChange={(e) =>
                      setDraftMapping((p) => ({ ...p, [field.key]: e.target.value }))
                    }
                    className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-xs"
                  >
                    <option value="">— No aplica —</option>
                    {detectedHeaders.map((h) => (
                      <option key={h} value={h}>
                        {h}
                      </option>
                    ))}
                  </select>
                ) : (
                  <input
                    type="text"
                    value={draftMapping[field.key] ?? ''}
                    onChange={(e) =>
                      setDraftMapping((p) => ({ ...p, [field.key]: e.target.value }))
                    }
                    className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs font-mono-num"
                  />
                )}
              </div>
            ))}
          </div>
          <div className="flex justify-end gap-2">
            <button
              type="button"
              onClick={() => setShowMapper(false)}
              className="rounded border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700"
            >
              Cancelar
            </button>
            <button
              type="button"
              onClick={async () => {
                await updateSettings({ realStockMapping: draftMapping }, 'Actualización mapeo Real de Almacén');
                setShowMapper(false);
                notify('Mapeo de archivo Real guardado.', 'success');
              }}
              className="rounded bg-[#0F2942] px-4 py-1.5 text-xs font-medium text-white"
            >
              Guardar mapeo
            </button>
          </div>
        </div>
      )}

      {/* Empty State or Reconciliation Table */}
      {!hasData ? (
        <EmptyStateBox
          icon={<Scale className="h-5 w-5" />}
          title="Aún no se han cargado Órdenes de Compra ni reporte Real de Almacén"
          description="Para calcular Stock Pendiente (Σ OC − Real) sin datos simulados, carga primero tus archivos de Órdenes de Compra y/o tu reporte Real de Almacén de NISIRA."
          action={
            <>
              <button
                type="button"
                onClick={() => setActiveModule('ordenes_compra')}
                className="rounded-md bg-[#0F2942] px-4 py-2 text-xs font-medium text-white hover:bg-[#173b5c]"
              >
                Ir a Carpeta de OC
              </button>
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <Upload className="h-3.5 w-3.5" />
                Cargar archivo Real (.xlsx / .csv)
              </button>
              <button
                type="button"
                onClick={handleLoadSampleReal}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <Sparkles className="h-3.5 w-3.5 text-teal-700" />
                Cargar Real de demostración
              </button>
            </>
          }
        />
      ) : (
        <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 p-4">
            <div className="flex flex-wrap items-center gap-2.5">
              <div className="inline-flex rounded-md bg-slate-100 p-1">
                <button
                  type="button"
                  onClick={() => setActiveSubTab('RECONCILIACION')}
                  className={`rounded px-2.5 py-1 text-xs font-medium whitespace-nowrap ${
                    activeSubTab === 'RECONCILIACION' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
                  }`}
                >
                  Conciliación OC − Real ({reconciledRows.length})
                </button>
                <button
                  type="button"
                  onClick={() => setActiveSubTab('MOVIMIENTOS_RQ')}
                  className={`rounded px-2.5 py-1 text-xs font-medium whitespace-nowrap ${
                    activeSubTab === 'MOVIMIENTOS_RQ' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
                  }`}
                >
                  Movimientos RQ / Real ({realStock.length})
                </button>
              </div>
              <div className="relative">
                <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
                <input
                  type="text"
                  value={search}
                  onChange={(e) => setSearch(e.target.value)}
                  placeholder="Buscar código o producto..."
                  className="w-56 rounded-md border border-slate-300 pl-8 pr-3 py-1.5 text-xs"
                />
              </div>
              {activeSubTab === 'RECONCILIACION' && (
                <select
                  aria-label="Filtrar por estado de stock"
                  value={filterStatus}
                  onChange={(e) => setFilterStatus(e.target.value as StockReconciliationStatus | 'ALL')}
                  className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
                >
                  <option value="ALL">Todos los estados</option>
                  <option value="PENDIENTE">Pendiente (&gt; 0)</option>
                  <option value="COMPLETO">Completo (= 0)</option>
                  <option value="SOBRE_RECIBIDO">Sobre-recibido / Revisar (&lt; 0)</option>
                </select>
              )}
            </div>

            <div className="flex items-center gap-3 text-xs">
              {realStock.length === 0 && (
                <button
                  type="button"
                  onClick={handleLoadSampleReal}
                  className="inline-flex items-center gap-1 font-medium text-teal-700 hover:underline"
                >
                  <Sparkles className="h-3.5 w-3.5" />
                  Cargar Real de demostración
                </button>
              )}
              {realStock.length > 0 && (
                <button
                  type="button"
                  onClick={() => setConfirmClearOpen(true)}
                  className="inline-flex items-center gap-1 text-red-700 hover:text-red-900 font-medium"
                >
                  <Trash2 className="h-3.5 w-3.5" />
                  Limpiar RQ / Real cargado
                </button>
              )}
            </div>
          </div>

          {activeSubTab === 'RECONCILIACION' ? (
            <div className="overflow-x-auto">
              <table className="min-w-full text-xs" data-testid="stock-reconciliation-table">
                <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-4 pr-3 font-semibold">Código</th>
                    <th className="py-2.5 px-3 font-semibold">Producto</th>
                    <th className="py-2.5 px-3 font-semibold">U.M.</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Total Solicitado</th>
                    <th className="py-2.5 px-3 font-semibold text-right">RQ Almacén</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Ordenado (OC)</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Real / Retiro RQ</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Pendiente (OC − Real)</th>
                    <th className="py-2.5 pl-3 pr-4 font-semibold text-right">Estado</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {reconciledRows.map((r) => (
                    <tr key={r.codigo} className="hover:bg-slate-50">
                      <td className="py-2.5 pl-4 pr-3 font-mono-num text-slate-700">{r.codigo}</td>
                      <td className="py-2.5 px-3 font-medium text-slate-900 max-w-[260px] truncate" title={r.producto}>
                        {r.producto}
                      </td>
                      <td className="py-2.5 px-3 text-slate-600">{r.um}</td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-600">
                        {formatNumber(r.totalSolicitado)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num text-slate-600">
                        {formatNumber(r.totalRqAlmacen)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-slate-900">
                        {formatNumber(r.totalOrdenadoOc)}
                      </td>
                      <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-teal-800">
                        {formatNumber(r.realCargado)}
                      </td>
                      <td
                        className={`py-2.5 px-3 text-right font-mono-num font-bold ${
                          r.pendienteOcMenosReal > 0
                            ? 'text-amber-700'
                            : r.pendienteOcMenosReal < 0
                              ? 'text-red-700'
                              : 'text-emerald-700'
                        }`}
                      >
                        {formatNumber(r.pendienteOcMenosReal)}
                      </td>
                      <td className="py-2.5 pl-3 pr-4 text-right">
                        <StockStatusLabel status={r.estado} />
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="min-w-full text-xs" data-testid="rq-movements-table">
                <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-4 pr-3 font-semibold">Fecha · Tipo</th>
                    <th className="py-2.5 px-3 font-semibold">Nro RQ / Ref.</th>
                    <th className="py-2.5 px-3 font-semibold">Consumidor</th>
                    <th className="py-2.5 px-3 font-semibold">Código / Producto</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Cantidad (Retiro/Consumo)</th>
                    <th className="py-2.5 pl-3 pr-4 font-semibold">Archivo</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {realStock
                    .filter((item) => {
                      const q = search.trim().toLowerCase();
                      if (!q) return true;
                      return `${item.codigoProducto} ${item.descripcion} ${item.codConsumidor ?? ''} ${item.nroRq ?? ''}`
                        .toLowerCase()
                        .includes(q);
                    })
                    .map((item) => (
                      <tr key={item.id} className="hover:bg-slate-50">
                        <td className="py-2.5 pl-4 pr-3 whitespace-nowrap">
                          <div className="font-mono-num text-slate-900">{formatDatePe(item.fecha)}</div>
                          <div className="text-[10px] font-medium text-teal-800">
                            {item.tipoMovimiento === 'RQ_RETIRO' ? 'RQ Retiro/Consumo' : 'Real Almacén'}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 font-mono-num text-slate-700 whitespace-nowrap">
                          {item.nroRq || '—'}
                        </td>
                        <td className="py-2.5 px-3 font-mono-num font-medium text-slate-800 whitespace-nowrap">
                          {item.codConsumidor || item.sede || '—'}
                        </td>
                        <td className="py-2.5 px-3">
                          <div className="font-mono-num text-[11px] text-slate-500">{item.codigoProducto}</div>
                          <div className="font-medium text-slate-900">{item.descripcion || '—'}</div>
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-teal-800">
                          {formatNumber(item.cantidadReal)}
                        </td>
                        <td className="py-2.5 pl-3 pr-4 text-slate-500 max-w-[200px] truncate">{item.archivoOrigen}</td>
                      </tr>
                    ))}
                  {realStock.length === 0 && (
                    <tr>
                      <td colSpan={6} className="py-8 text-center text-slate-500">
                        Sin movimientos RQ ni registros reales cargados aún.
                      </td>
                    </tr>
                  )}
                </tbody>
              </table>
            </div>
          )}
        </div>
      )}

      <ConfirmModal
        open={confirmClearOpen}
        title="Limpiar reporte Real de Almacén"
        message="Se borrarán los registros reales cargados actualmente. Las Órdenes de Compra permanecerán intactas."
        confirmLabel="Sí, limpiar Real"
        destructive
        onCancel={() => setConfirmClearOpen(false)}
        onConfirm={async () => {
          await setRealStock([], 'Limpieza de Real de Almacén');
          setConfirmClearOpen(false);
          notify('Registros de Real de Almacén eliminados.', 'info');
        }}
      />
    </div>
  );
};
