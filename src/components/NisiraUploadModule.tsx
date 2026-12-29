import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ClipboardCopy,
  Columns,
  Download,
  History,
  Send,
} from 'lucide-react';
import { useAppStore } from '../context/AppStore';
import {
  buildCsvSemicolonWithBom,
  buildNisiraCompraRows,
  buildNisiraRqRows,
  buildTsv,
  CompraPriceMode,
  formatDatePe,
  formatNumber,
  formatPen,
  NISIRA_COMPRA_HEADERS_CLEAN,
  NISIRA_COMPRA_HEADERS_LITERAL,
  NISIRA_RQ_HEADERS_CLEAN,
  NISIRA_RQ_HEADERS_LITERAL,
  NisiraCompraRow,
  NisiraRqRow,
} from '../core/calculations';
import { NisiraDateFormat } from '../core/types';
import { copyToClipboardSmart, downloadTextFile } from '../services/fileSystemAccess';
import { EmptyStateBox, SectionHeader } from './ui/CommonUi';

export const NisiraUploadModule: React.FC = () => {
  const {
    requests,
    equivalences,
    catalog,
    nisiraBatches,
    settings,
    updateSettings,
    addNisiraBatch,
    setActiveModule,
    notify,
  } = useAppStore();

  const [tab, setTab] = useState<'RQ' | 'COMPRA'>('RQ');
  const [paraFechaIso, setParaFechaIso] = useState(() => new Date().toISOString().slice(0, 10));
  const [includeExactSpaces, setIncludeExactSpaces] = useState(true);

  // RQ options
  const [groupRq, setGroupRq] = useState(true);
  const [autoFillRqObs, setAutoFillRqObs] = useState(true);
  const [rqOverrides, setRqOverrides] = useState<Record<string, Partial<NisiraRqRow>>>({});
  const [rqBatchConsumer, setRqBatchConsumer] = useState('ADMIN_CP_LC');
  const [rqBatchActividad, setRqBatchActividad] = useState('502');
  const [selectedColRq, setSelectedColRq] = useState(1); // default Cod.Producto

  // Compra options
  const [groupCompra, setGroupCompra] = useState(true);
  const [priceMode, setPriceMode] = useState<CompraPriceMode>('ZERO');
  const [defaultCompraObs, setDefaultCompraObs] = useState('NO');
  const [compraOverrides, setCompraOverrides] = useState<Record<string, Partial<NisiraCompraRow>>>({});
  const [compraBatchConsumer, setCompraBatchConsumer] = useState('ADMIN_PL');
  const [compraBatchPartida, setCompraBatchPartida] = useState('2026270000000097');
  const [selectedColCompra, setSelectedColCompra] = useState(0); // default Cod.Producto

  const rqHeaders = includeExactSpaces ? NISIRA_RQ_HEADERS_LITERAL : NISIRA_RQ_HEADERS_CLEAN;
  const compraHeaders = includeExactSpaces ? NISIRA_COMPRA_HEADERS_LITERAL : NISIRA_COMPRA_HEADERS_CLEAN;

  const rqRows = useMemo(
    () =>
      buildNisiraRqRows({
        requests,
        equivalences,
        paraFechaIso,
        dateFormat: settings.nisiraDateFormat,
        groupByProductAndConsumer: groupRq,
        autoFillObservaciones: autoFillRqObs,
        overrides: rqOverrides,
      }),
    [requests, equivalences, paraFechaIso, settings.nisiraDateFormat, groupRq, autoFillRqObs, rqOverrides]
  );

  const compraRows = useMemo(
    () =>
      buildNisiraCompraRows({
        requests,
        equivalences,
        catalog,
        paraFechaIso,
        dateFormat: settings.nisiraDateFormat,
        priceMode,
        groupByProductConsumerPartida: groupCompra,
        defaultObs: defaultCompraObs,
        overrides: compraOverrides,
      }),
    [
      requests,
      equivalences,
      catalog,
      paraFechaIso,
      settings.nisiraDateFormat,
      priceMode,
      groupCompra,
      defaultCompraObs,
      compraOverrides,
    ]
  );

  const rqMatrix = useMemo(
    () =>
      rqRows.map((r) => [
        r.item,
        r.codProducto,
        r.codUnidMedida,
        r.cantidad,
        r.codConsumidor,
        r.paraFecha,
        r.loteProduccion,
        r.serie,
        r.campDm,
        r.codClienteProveedor,
        r.observaciones,
        r.actividad,
      ]),
    [rqRows]
  );

  const compraMatrix = useMemo(
    () =>
      compraRows.map((r) => [
        r.codProducto,
        r.codUnidMedida,
        r.cantidad,
        r.precio,
        r.codConsumidor,
        r.codClienteProveedor,
        r.partidaPresupuestal,
        r.paraFecha,
        r.codActividad,
        r.codLabor,
        r.observaciones,
        r.codProyecto,
      ]),
    [compraRows]
  );

  const activeMatrix = tab === 'RQ' ? rqMatrix : compraMatrix;
  const activeHeaders = tab === 'RQ' ? rqHeaders : compraHeaders;
  const activeMissingCount =
    tab === 'RQ'
      ? rqRows.filter((r) => r.missingRequired).length
      : compraRows.filter((r) => r.missingRequired).length;

  const handleCopyTsv = async (withHeaders: boolean) => {
    if (activeMatrix.length === 0) {
      notify('No hay filas disponibles en esta pestaña para copiar.', 'warning');
      return;
    }
    const tsv = buildTsv(activeMatrix, withHeaders ? activeHeaders : undefined);
    const ok = await copyToClipboardSmart(tsv);
    notify(
      ok
        ? `Copiado en formato TSV (${activeMatrix.length} fila(s)${withHeaders ? ' + encabezados' : ''}). Pega directo con Ctrl+V en tu plantilla NISIRA.`
        : 'No se pudo copiar al portapapeles.',
      ok ? 'success' : 'error'
    );
  };

  const handleCopySingleColumn = async () => {
    const colIdx = tab === 'RQ' ? selectedColRq : selectedColCompra;
    const colName = activeHeaders[colIdx] ?? '';
    const values = activeMatrix.map((row) => String(row[colIdx] ?? '')).join('\r\n');
    const ok = await copyToClipboardSmart(values);
    notify(
      ok
        ? `Columna "${colName}" copiada (${activeMatrix.length} valores).`
        : 'Error al copiar columna.',
      ok ? 'success' : 'error'
    );
  };

  const handleDownloadCsvBackup = () => {
    const csv = buildCsvSemicolonWithBom(activeHeaders, activeMatrix);
    const prefix = tab === 'RQ' ? 'NISIRA_SUBIDA_RQ' : 'NISIRA_SUBIDA_MASIVA_COMPRA';
    downloadTextFile(csv, `${prefix}_${paraFechaIso}.csv`);
    notify('Archivo CSV (;) de respaldo descargado.', 'success');
  };

  const handleApplyBatchRq = () => {
    const next: Record<string, Partial<NisiraRqRow>> = { ...rqOverrides };
    for (const r of rqRows) {
      next[r.rowKey] = {
        ...(next[r.rowKey] ?? {}),
        codConsumidor: rqBatchConsumer.trim() || r.codConsumidor,
        actividad: rqBatchActividad.trim() || r.actividad,
      };
    }
    setRqOverrides(next);
    notify('Cod.Consumidor y Actividad aplicados en lote a todas las filas RQ.', 'info');
  };

  const handleApplyBatchCompra = () => {
    const next: Record<string, Partial<NisiraCompraRow>> = { ...compraOverrides };
    for (const r of compraRows) {
      next[r.rowKey] = {
        ...(next[r.rowKey] ?? {}),
        codConsumidor: compraBatchConsumer.trim() || r.codConsumidor,
        partidaPresupuestal: compraBatchPartida.trim() || r.partidaPresupuestal,
      };
    }
    setCompraOverrides(next);
    notify('Cod.Consumidor y Partida Presupuestal aplicados en lote.', 'info');
  };

  const handleMarkBatchUploaded = async () => {
    if (tab === 'RQ') {
      if (rqRows.length === 0) return;
      const lineIds = Array.from(new Set(rqRows.flatMap((r) => r.requestLineIds)));
      const totalUnidades = rqRows.reduce((acc, r) => acc + r.cantidad, 0);
      const monto = requests
        .filter((req) => lineIds.includes(req.id))
        .reduce((acc, req) => acc + req.cantidad * (req.precioRealOcPen ?? req.precioPresupuestadoPen), 0);
      await addNisiraBatch(
        {
          id: `batch-rq-${Date.now()}`,
          tipo: 'RQ_ALMACEN',
          fechaSubida: new Date().toISOString(),
          paraFecha: paraFechaIso,
          totalFilas: rqRows.length,
          totalUnidades,
          montoEstimadoPen: Number(monto.toFixed(2)),
          requestLineIds: lineIds,
          notas: `SUBIDA DE RQ (${groupRq ? 'Agrupada' : 'Detallada'})`,
        },
        'APROBADO_RQ'
      );
      notify(`Tanda RQ Almacén registrada en historial (${rqRows.length} filas).`, 'success');
    } else {
      if (compraRows.length === 0) return;
      const lineIds = Array.from(new Set(compraRows.flatMap((r) => r.requestLineIds)));
      const totalUnidades = compraRows.reduce((acc, r) => acc + r.cantidad, 0);
      const monto = requests
        .filter((req) => lineIds.includes(req.id))
        .reduce((acc, req) => acc + req.cantidad * (req.precioRealOcPen ?? req.precioPresupuestadoPen), 0);
      await addNisiraBatch(
        {
          id: `batch-cp-${Date.now()}`,
          tipo: 'COMPRA_MASIVA',
          fechaSubida: new Date().toISOString(),
          paraFecha: paraFechaIso,
          totalFilas: compraRows.length,
          totalUnidades,
          montoEstimadoPen: Number(monto.toFixed(2)),
          requestLineIds: lineIds,
          notas: `SUBIDA MASIVA COMPRA (${groupCompra ? 'Agrupada' : 'Detallada'})`,
        },
        'PENDIENTE_COMPRA'
      );
      notify(`Tanda de Compra Masiva registrada en historial (${compraRows.length} filas).`, 'success');
    }
  };

  return (
    <div className="space-y-6">
      <SectionHeader
        title="Carga Masiva en NISIRA (Copiar y Pegar Directo)"
        subtitle="Copia las filas exactas en formato TSV (Ctrl+V directo a tus plantillas oficiales SUBIDA DE RQ o SUBIDA MASIVA) respetando columnas vacías y códigos como texto."
        actions={
          <>
            <button
              type="button"
              onClick={() => handleCopyTsv(false)}
              title="Copiar solo filas en formato TSV para pegar directo con Ctrl+V en tu plantilla Excel NISIRA"
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap shrink-0"
            >
              <ClipboardCopy className="h-3.5 w-3.5" />
              Copiar solo filas (TSV)
            </button>
            <button
              type="button"
              onClick={() => handleCopyTsv(true)}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              Copiar con encabezados
            </button>
            <button
              type="button"
              onClick={handleMarkBatchUploaded}
              disabled={activeMatrix.length === 0}
              className="inline-flex items-center gap-1.5 rounded-md bg-teal-700 px-3.5 py-2 text-xs font-medium text-white hover:bg-teal-800 disabled:opacity-50 whitespace-nowrap shrink-0"
            >
              <Send className="h-3.5 w-3.5" />
              Marcar tanda como subida a NISIRA
            </button>
          </>
        }
      />

      {/* Mode Tabs + Global Controls */}
      <div className="rounded-lg border border-slate-200 bg-white p-4 space-y-4">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-1 rounded-md bg-slate-100 p-1" role="tablist">
            <button
              type="button"
              role="tab"
              aria-selected={tab === 'RQ'}
              onClick={() => setTab('RQ')}
              className={`rounded px-3.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                tab === 'RQ' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Pestaña A — RQ Salida de Almacén (SUBIDA DE RQ · {rqRows.length})
            </button>
            <button
              type="button"
              role="tab"
              aria-selected={tab === 'COMPRA'}
              onClick={() => setTab('COMPRA')}
              className={`rounded px-3.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                tab === 'COMPRA' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Pestaña B — Pedido de Compra Masiva (SUBIDA MASIVA · {compraRows.length})
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            <div className="flex items-center gap-1.5">
              <label htmlFor="nisira-fecha" className="text-xs font-medium text-slate-600 whitespace-nowrap">
                Para Fecha:
              </label>
              <input
                id="nisira-fecha"
                type="date"
                value={paraFechaIso}
                onChange={(e) => setParaFechaIso(e.target.value)}
                className="rounded border border-slate-300 px-2 py-1 text-xs font-mono-num"
              />
            </div>
            <div className="flex items-center gap-1.5">
              <label htmlFor="nisira-datefmt" className="text-xs font-medium text-slate-600 whitespace-nowrap">
                Formato:
              </label>
              <select
                id="nisira-datefmt"
                value={settings.nisiraDateFormat}
                onChange={(e) => void updateSettings({ nisiraDateFormat: e.target.value as NisiraDateFormat })}
                className="rounded border border-slate-300 bg-white px-2 py-1 text-xs font-mono-num"
              >
                <option value="YYYY-MM-DD">YYYY-MM-DD</option>
                <option value="DD/MM/YYYY">DD/MM/YYYY</option>
                <option value="MM-DD-YY">MM-DD-YY</option>
              </select>
            </div>
          </div>
        </div>

        {/* Specific Toggles & Column Copy */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-3 text-xs">
          <div className="flex flex-wrap items-center gap-4">
            <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={includeExactSpaces}
                onChange={(e) => setIncludeExactSpaces(e.target.checked)}
                className="rounded border-slate-300"
              />
              Incluir espacios exactos en encabezados NISIRA
            </label>

            {tab === 'RQ' ? (
              <>
                <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={groupRq}
                    onChange={(e) => setGroupRq(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  Agrupar por Cod.Producto + Cod.Consumidor
                </label>
                <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={autoFillRqObs}
                    onChange={(e) => setAutoFillRqObs(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  Autocompletar Observaciones (SEDE - ÁREA - COLOR)
                </label>
              </>
            ) : (
              <>
                <label className="inline-flex items-center gap-1.5 text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={groupCompra}
                    onChange={(e) => setGroupCompra(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  Agrupar por Cod.Producto + Cod.Consumidor + Partida
                </label>
                <div className="inline-flex items-center gap-1.5">
                  <label htmlFor="compra-price-mode" className="text-slate-600">
                    Columna Precio:
                  </label>
                  <select
                    id="compra-price-mode"
                    value={priceMode}
                    onChange={(e) => setPriceMode(e.target.value as CompraPriceMode)}
                    className="rounded border border-slate-300 bg-white px-2 py-1 text-xs"
                  >
                    <option value="ZERO">0 (Plantilla NISIRA por defecto)</option>
                    <option value="PRESUPUESTADO">Precio Presupuestado (S/)</option>
                    <option value="ULTIMO_OC">Último Precio OC (S/)</option>
                  </select>
                </div>
                <div className="inline-flex items-center gap-1.5">
                  <label htmlFor="compra-obs-def" className="text-slate-600">
                    Obs. defecto:
                  </label>
                  <input
                    id="compra-obs-def"
                    type="text"
                    value={defaultCompraObs}
                    onChange={(e) => setDefaultCompraObs(e.target.value)}
                    className="w-16 rounded border border-slate-300 px-2 py-1 text-xs"
                  />
                </div>
              </>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <select
              aria-label="Seleccionar columna para copiar"
              value={tab === 'RQ' ? selectedColRq : selectedColCompra}
              onChange={(e) =>
                tab === 'RQ'
                  ? setSelectedColRq(Number(e.target.value))
                  : setSelectedColCompra(Number(e.target.value))
              }
              className="rounded border border-slate-300 bg-white px-2 py-1 text-xs"
            >
              {activeHeaders.map((h, idx) => (
                <option key={`${h}-${idx}`} value={idx}>
                  Col {idx + 1}: {h.trim()}
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={handleCopySingleColumn}
              className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <Columns className="h-3.5 w-3.5" />
              Copiar columna
            </button>
            <button
              type="button"
              onClick={handleDownloadCsvBackup}
              className="inline-flex items-center gap-1 rounded border border-slate-300 bg-white px-2.5 py-1 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Respaldo CSV (;)
            </button>
          </div>
        </div>

        {/* Batch edit helper bar */}
        <div className="flex flex-wrap items-center justify-between gap-3 border-t border-slate-100 pt-3 text-xs">
          {tab === 'RQ' ? (
            <div className="flex flex-wrap items-center gap-2">
              <span className="font-medium text-slate-600">Edición en lote RQ:</span>
              <input
                type="text"
                value={rqBatchConsumer}
                onChange={(e) => setRqBatchConsumer(e.target.value)}
                placeholder="Cod.Consumidor (ej. ADMIN_CP_LC)"
                className="w-40 rounded border border-slate-300 px-2 py-1 text-xs font-mono-num"
              />
              <input
                type="text"
                value={rqBatchActividad}
                onChange={(e) => setRqBatchActividad(e.target.value)}
                placeholder="Actividad (ej. 502)"
                className="w-24 rounded border border-slate-300 px-2 py-1 text-xs font-mono-num"
              />
              <button
                type="button"
                onClick={handleApplyBatchRq}
                className="rounded border border-slate-300 bg-slate-50 px-2.5 py-1 font-medium text-slate-700 hover:bg-slate-100"
              >
                Aplicar a todas las filas
              </button>
            </div>
          ) : (
            <div className="flex flex-wrap items-center gap-2">
              <span className="font-medium text-slate-600">Edición en lote Compra:</span>
              <input
                type="text"
                value={compraBatchConsumer}
                onChange={(e) => setCompraBatchConsumer(e.target.value)}
                placeholder="Cod.Consumidor (ej. ADMI_ADM_UVA)"
                className="w-44 rounded border border-slate-300 px-2 py-1 text-xs font-mono-num"
              />
              <input
                type="text"
                value={compraBatchPartida}
                onChange={(e) => setCompraBatchPartida(e.target.value)}
                placeholder="Partida 16 dígitos"
                className="w-44 rounded border border-slate-300 px-2 py-1 text-xs font-mono-num"
              />
              <button
                type="button"
                onClick={handleApplyBatchCompra}
                className="rounded border border-slate-300 bg-slate-50 px-2.5 py-1 font-medium text-slate-700 hover:bg-slate-100"
              >
                Aplicar a todas las filas
              </button>
            </div>
          )}

          {activeMissingCount > 0 ? (
            <span className="inline-flex items-center gap-1.5 font-semibold text-red-700">
              <AlertTriangle className="h-3.5 w-3.5" />
              {activeMissingCount} fila(s) con celdas obligatorias faltantes (resaltadas en rojo)
            </span>
          ) : (
            <span className="inline-flex items-center gap-1.5 font-medium text-emerald-700">
              <CheckCircle2 className="h-3.5 w-3.5" />
              Todas las columnas obligatorias están completas
            </span>
          )}
        </div>
      </div>

      {/* Exact 12-Column Editable Table */}
      {activeMatrix.length === 0 ? (
        <EmptyStateBox
          icon={<ClipboardCopy className="h-5 w-5" />}
          title={
            tab === 'RQ'
              ? 'No hay líneas enrutadas a RQ Salida de Almacén'
              : 'No hay líneas enrutadas a Pedido de Compra Masiva'
          }
          description="Asigna el destino de tus solicitudes en el Conglomerador (Almacén vs. Compra) para generar las filas exactas de NISIRA."
          action={
            <button
              type="button"
              onClick={() => setActiveModule('conglomerador')}
              className="rounded-md bg-[#0F2942] px-4 py-2 text-xs font-medium text-white hover:bg-[#173b5c]"
            >
              Ir al Conglomerador
            </button>
          }
        />
      ) : tab === 'RQ' ? (
        <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="overflow-x-auto">
            <table className="min-w-full text-xs" data-testid="nisira-rq-table">
              <thead className="bg-[#0F2942] text-white">
                <tr>
                  {rqHeaders.map((h, i) => (
                    <th key={i} className="py-2.5 px-2.5 text-left font-mono text-[11px] whitespace-nowrap border-r border-slate-700 last:border-r-0">
                      {includeExactSpaces ? `'${h}'` : h}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {rqRows.map((row) => (
                  <tr key={row.rowKey} className="hover:bg-slate-50">
                    <td className="py-2 px-2.5 font-mono-num text-slate-600">{row.item}</td>
                    <td className="py-2 px-2.5 font-mono-num font-semibold text-slate-900">{row.codProducto}</td>
                    <td className="py-2 px-2.5 text-slate-700">{row.codUnidMedida}</td>
                    <td className="py-2 px-2.5 font-mono-num text-right font-semibold text-slate-900">
                      {row.cantidad}
                    </td>
                    <td className={`py-1.5 px-2 ${!row.codConsumidor.trim() ? 'bg-red-50' : ''}`}>
                      <input
                        type="text"
                        aria-label={`Cod.Consumidor fila ${row.item}`}
                        value={row.codConsumidor}
                        onChange={(e) =>
                          setRqOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), codConsumidor: e.target.value },
                          }))
                        }
                        className={`w-32 rounded border px-1.5 py-0.5 font-mono-num text-xs ${
                          !row.codConsumidor.trim() ? 'border-red-400 bg-white' : 'border-slate-200'
                        }`}
                      />
                    </td>
                    <td className="py-2 px-2.5 font-mono-num text-slate-700 whitespace-nowrap">{row.paraFecha}</td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Lote Producción fila ${row.item}`}
                        value={row.loteProduccion}
                        onChange={(e) =>
                          setRqOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), loteProduccion: e.target.value },
                          }))
                        }
                        className="w-20 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Serie fila ${row.item}`}
                        value={row.serie}
                        onChange={(e) =>
                          setRqOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), serie: e.target.value },
                          }))
                        }
                        className="w-16 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Camp./DM fila ${row.item}`}
                        value={row.campDm}
                        onChange={(e) =>
                          setRqOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), campDm: e.target.value },
                          }))
                        }
                        className="w-16 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Cod.Cliente/Proveedor fila ${row.item}`}
                        value={row.codClienteProveedor}
                        onChange={(e) =>
                          setRqOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), codClienteProveedor: e.target.value },
                          }))
                        }
                        className="w-24 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Observaciones fila ${row.item}`}
                        value={row.observaciones}
                        onChange={(e) =>
                          setRqOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), observaciones: e.target.value },
                          }))
                        }
                        className="w-44 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                    <td className={`py-1.5 px-2 ${!row.actividad.trim() ? 'bg-red-50' : ''}`}>
                      <input
                        type="text"
                        aria-label={`Actividad fila ${row.item}`}
                        value={row.actividad}
                        onChange={(e) =>
                          setRqOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), actividad: e.target.value },
                          }))
                        }
                        className={`w-20 rounded border px-1.5 py-0.5 font-mono-num text-xs ${
                          !row.actividad.trim() ? 'border-red-400 bg-white' : 'border-slate-200'
                        }`}
                      />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      ) : (
        <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="overflow-x-auto">
            <table className="min-w-full text-xs" data-testid="nisira-compra-table">
              <thead className="bg-[#0F2942] text-white">
                <tr>
                  {compraHeaders.map((h, i) => (
                    <th key={i} className="py-2.5 px-2.5 text-left font-mono text-[11px] whitespace-nowrap border-r border-slate-700 last:border-r-0">
                      {includeExactSpaces ? `'${h}'` : h}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {compraRows.map((row, idx) => (
                  <tr key={row.rowKey} className="hover:bg-slate-50">
                    <td className="py-2 px-2.5 font-mono-num font-semibold text-slate-900">{row.codProducto}</td>
                    <td className="py-2 px-2.5 text-slate-700">{row.codUnidMedida}</td>
                    <td className="py-2 px-2.5 font-mono-num text-right font-semibold text-slate-900">
                      {row.cantidad}
                    </td>
                    <td className="py-2 px-2.5 font-mono-num text-right text-slate-700">{row.precio}</td>
                    <td className={`py-1.5 px-2 ${!row.codConsumidor.trim() ? 'bg-red-50' : ''}`}>
                      <input
                        type="text"
                        aria-label={`Cod.Consumidor compra fila ${idx + 1}`}
                        value={row.codConsumidor}
                        onChange={(e) =>
                          setCompraOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), codConsumidor: e.target.value },
                          }))
                        }
                        className={`w-32 rounded border px-1.5 py-0.5 font-mono-num text-xs ${
                          !row.codConsumidor.trim() ? 'border-red-400 bg-white' : 'border-slate-200'
                        }`}
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Cod.Cliente/Proveedor compra fila ${idx + 1}`}
                        value={row.codClienteProveedor}
                        onChange={(e) =>
                          setCompraOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), codClienteProveedor: e.target.value },
                          }))
                        }
                        className="w-24 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                    <td className={`py-1.5 px-2 ${!row.partidaPresupuestal.trim() ? 'bg-red-50' : ''}`}>
                      <input
                        type="text"
                        aria-label={`Partida Presupuestal fila ${idx + 1}`}
                        value={row.partidaPresupuestal}
                        onChange={(e) =>
                          setCompraOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), partidaPresupuestal: e.target.value },
                          }))
                        }
                        className={`w-40 rounded border px-1.5 py-0.5 font-mono-num text-xs ${
                          !row.partidaPresupuestal.trim() ? 'border-red-400 bg-white' : 'border-slate-200'
                        }`}
                      />
                    </td>
                    <td className="py-2 px-2.5 font-mono-num text-slate-700 whitespace-nowrap">{row.paraFecha}</td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Cod.Actividad compra fila ${idx + 1}`}
                        value={row.codActividad}
                        onChange={(e) =>
                          setCompraOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), codActividad: e.target.value },
                          }))
                        }
                        className="w-20 rounded border border-slate-200 px-1.5 py-0.5 font-mono-num text-xs"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Cod.Labor compra fila ${idx + 1}`}
                        value={row.codLabor}
                        onChange={(e) =>
                          setCompraOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), codLabor: e.target.value },
                          }))
                        }
                        className="w-16 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Observaciones compra fila ${idx + 1}`}
                        value={row.observaciones}
                        onChange={(e) =>
                          setCompraOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), observaciones: e.target.value },
                          }))
                        }
                        className="w-20 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                    <td className="py-1.5 px-2">
                      <input
                        type="text"
                        aria-label={`Cod.Proyecto compra fila ${idx + 1}`}
                        value={row.codProyecto}
                        onChange={(e) =>
                          setCompraOverrides((prev) => ({
                            ...prev,
                            [row.rowKey]: { ...(prev[row.rowKey] ?? {}), codProyecto: e.target.value },
                          }))
                        }
                        className="w-20 rounded border border-slate-200 px-1.5 py-0.5 text-xs"
                      />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Batch Upload Traceability History */}
      <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-3">
        <div className="flex items-center gap-2">
          <History className="h-4 w-4 text-slate-600" />
          <h3 className="text-sm font-semibold text-slate-900">
            Historial de tandas marcadas como subidas a NISIRA ({nisiraBatches.length})
          </h3>
        </div>
        {nisiraBatches.length === 0 ? (
          <p className="text-xs text-slate-500">
            Aún no se ha registrado ninguna tanda subida. Al copiar y pegar tus datos en NISIRA, presiona &ldquo;Marcar tanda como subida a NISIRA&rdquo; para llevar trazabilidad.
          </p>
        ) : (
          <div className="overflow-x-auto">
            <table className="min-w-full text-xs">
              <thead>
                <tr className="border-b border-slate-200 text-left text-slate-500">
                  <th className="py-2 pr-3 font-medium">Fecha Registro</th>
                  <th className="py-2 px-3 font-medium">Tipo</th>
                  <th className="py-2 px-3 font-medium">Para Fecha</th>
                  <th className="py-2 px-3 font-medium text-right">Filas</th>
                  <th className="py-2 px-3 font-medium text-right">Unidades</th>
                  <th className="py-2 px-3 font-medium text-right">Monto Est.</th>
                  <th className="py-2 pl-3 font-medium">Notas</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {nisiraBatches.map((b) => (
                  <tr key={b.id}>
                    <td className="py-2 pr-3 font-mono-num text-slate-700">{formatDatePe(b.fechaSubida)}</td>
                    <td className="py-2 px-3 font-medium text-slate-900">
                      {b.tipo === 'RQ_ALMACEN' ? 'RQ Salida Almacén' : 'Compra Masiva'}
                    </td>
                    <td className="py-2 px-3 font-mono-num text-slate-600">{formatDatePe(b.paraFecha)}</td>
                    <td className="py-2 px-3 text-right font-mono-num">{b.totalFilas}</td>
                    <td className="py-2 px-3 text-right font-mono-num">{formatNumber(b.totalUnidades)}</td>
                    <td className="py-2 px-3 text-right font-mono-num font-semibold">{formatPen(b.montoEstimadoPen)}</td>
                    <td className="py-2 pl-3 text-slate-600">{b.notas ?? '—'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};
