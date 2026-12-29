import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  GitFork,
  Package,
  Plus,
  Search,
  ShoppingCart,
  Trash2,
} from 'lucide-react';
import { useAppStore } from '../context/AppStore';
import {
  classifyProductFamily,
  formatDatePe,
  formatNumber,
  formatPen,
  normalizeCodeString,
  resolveEquivalenceForRequest,
} from '../core/calculations';
import {
  RequestLine,
  RequestLineStatus,
  REQUEST_STATUS_LABELS,
  RoutingDestination,
} from '../core/types';
import { ConfirmModal, RequestStatusText, SectionHeader } from './ui/CommonUi';

export const ConglomeratorModule: React.FC = () => {
  const { requests, budgets, catalog, areas, equivalences, settings, setRequests, setActiveModule, notify } = useAppStore();

  const [viewMode, setViewMode] = useState<'DETALLADA' | 'AGRUPADA'>('DETALLADA');
  const [search, setSearch] = useState('');
  const [filterSede, setFilterSede] = useState('ALL');
  const [filterDestino, setFilterDestino] = useState<RoutingDestination | 'ALL'>('ALL');
  const [filterEstado, setFilterEstado] = useState<RequestLineStatus | 'ALL'>('ALL');
  const [selectedIds, setSelectedIds] = useState<Set<string>>(new Set());

  // Split modal state
  const [splitTarget, setSplitTarget] = useState<RequestLine | null>(null);
  const [splitRqQty, setSplitRqQty] = useState<number>(1);

  // Add manual line modal state
  const [showAddForm, setShowAddForm] = useState(false);
  const [manualLine, setManualLine] = useState({
    codigo: catalog[0]?.idProducto ?? '',
    cantidad: '10',
    sede: settings.sedesCustom[0] ?? 'PACKING',
    gerencia: settings.gerenciasCustom[0] ?? 'GAF',
    area: areas[0]?.area ?? '',
    responsable: '',
    color: 'NO APLICA',
    lotePeriodo: '2026-04',
  });

  React.useEffect(() => {
    setManualLine((prev) => ({
      ...prev,
      sede: settings.sedesCustom.includes(prev.sede) ? prev.sede : (settings.sedesCustom[0] ?? 'PACKING'),
      area: areas.some((a) => a.area === prev.area) ? prev.area : (areas[0]?.area ?? ''),
    }));
  }, [settings.sedesCustom, areas]);

  // Delete confirmation
  const [deleteConfirmIds, setDeleteConfirmIds] = useState<string[] | null>(null);

  // Compute live budget balance per Sede||Area (falling back to consolidated *||Area campaign budgets)
  const areaBudgetRemainingMap = useMemo(() => {
    const budgetTotal = new Map<string, number>();
    const consolidatedBudget = new Map<string, number>();
    const spentTotal = new Map<string, number>();
    const consolidatedSpent = new Map<string, number>();

    for (const b of budgets) {
      const areaKey = b.area.trim().toUpperCase();
      if (b.sede === '*') {
        consolidatedBudget.set(areaKey, (consolidatedBudget.get(areaKey) ?? 0) + b.presupuestoPen);
      } else {
        const k = `${b.sede.toUpperCase()}||${areaKey}`;
        budgetTotal.set(k, (budgetTotal.get(k) ?? 0) + b.presupuestoPen);
      }
    }
    for (const r of requests) {
      if (r.estado === 'EXCLUIDO') continue;
      const areaKey = r.area.trim().toUpperCase();
      const k = `${r.sede.toUpperCase()}||${areaKey}`;
      const unit = r.precioRealOcPen ?? r.precioPresupuestadoPen;
      const lineTotal = r.cantidad * unit;
      spentTotal.set(k, (spentTotal.get(k) ?? 0) + lineTotal);
      consolidatedSpent.set(areaKey, (consolidatedSpent.get(areaKey) ?? 0) + lineTotal);
    }

    const result = new Map<string, { budget: number; spent: number; balance: number }>();
    const allKeys = new Set([...budgetTotal.keys(), ...spentTotal.keys()]);
    for (const k of allKeys) {
      const areaKey = k.split('||')[1] ?? '';
      if (budgetTotal.has(k)) {
        const budget = budgetTotal.get(k) ?? 0;
        const spent = spentTotal.get(k) ?? 0;
        result.set(k, { budget, spent, balance: budget - spent });
      } else if (consolidatedBudget.has(areaKey)) {
        const budget = consolidatedBudget.get(areaKey) ?? 0;
        const spent = consolidatedSpent.get(areaKey) ?? 0;
        result.set(k, { budget, spent, balance: budget - spent });
      } else {
        const spent = spentTotal.get(k) ?? 0;
        result.set(k, { budget: 0, spent, balance: -spent });
      }
    }
    return result;
  }, [budgets, requests]);

  const filteredRequests = useMemo(() => {
    const q = search.trim().toLowerCase();
    return requests.filter((r) => {
      if (filterSede !== 'ALL' && r.sede !== filterSede) return false;
      if (filterDestino !== 'ALL' && r.destino !== filterDestino) return false;
      if (filterEstado !== 'ALL' && r.estado !== filterEstado) return false;
      if (q) {
        const hay = `${r.codigo} ${r.producto} ${r.area} ${r.sede} ${r.responsable} ${r.gerencia}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [requests, search, filterSede, filterDestino, filterEstado]);

  const groupedByProduct = useMemo(() => {
    const map = new Map<
      string,
      {
        codigo: string;
        producto: string;
        um: string;
        totalCantidad: number;
        cantidadRq: number;
        cantidadCompra: number;
        cantidadSinAsignar: number;
        montoEstimadoPen: number;
        areasCount: number;
        areasSet: Set<string>;
      }
    >();
    for (const r of filteredRequests) {
      if (r.estado === 'EXCLUIDO') continue;
      const unit = r.precioRealOcPen ?? r.precioPresupuestadoPen;
      let item = map.get(r.codigo);
      if (!item) {
        item = {
          codigo: r.codigo,
          producto: r.producto,
          um: r.um,
          totalCantidad: 0,
          cantidadRq: 0,
          cantidadCompra: 0,
          cantidadSinAsignar: 0,
          montoEstimadoPen: 0,
          areasCount: 0,
          areasSet: new Set<string>(),
        };
        map.set(r.codigo, item);
      }
      item.totalCantidad += r.cantidad;
      if (r.destino === 'RQ_ALMACEN') item.cantidadRq += r.cantidad;
      else if (r.destino === 'COMPRA_MASIVA') item.cantidadCompra += r.cantidad;
      else item.cantidadSinAsignar += r.cantidad;
      item.montoEstimadoPen += r.cantidad * unit;
      item.areasSet.add(`${r.sede} - ${r.area}`);
      item.areasCount = item.areasSet.size;
    }
    return Array.from(map.values()).sort((a, b) => b.montoEstimadoPen - a.montoEstimadoPen);
  }, [filteredRequests]);

  const toggleSelect = (id: string) => {
    setSelectedIds((prev) => {
      const next = new Set(prev);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  };

  const toggleSelectAll = () => {
    if (selectedIds.size === filteredRequests.length && filteredRequests.length > 0) {
      setSelectedIds(new Set());
    } else {
      setSelectedIds(new Set(filteredRequests.map((r) => r.id)));
    }
  };

  const applyBulkRouting = async (destino: RoutingDestination, estado: RequestLineStatus) => {
    if (selectedIds.size === 0) {
      notify('Seleccione al menos una línea con los checkboxes.', 'warning');
      return;
    }
    const next = requests.map((r) => (selectedIds.has(r.id) ? { ...r, destino, estado } : r));
    await setRequests(next, `Enrutamiento masivo (${selectedIds.size} líneas → ${destino})`);
    notify(`${selectedIds.size} línea(s) actualizadas a ${REQUEST_STATUS_LABELS[estado]}.`, 'success');
    setSelectedIds(new Set());
  };

  const updateSingleLine = async (id: string, patch: Partial<RequestLine>) => {
    const next = requests.map((r) => (r.id === id ? { ...r, ...patch } : r));
    await setRequests(next);
  };

  const handleConfirmSplit = async () => {
    if (!splitTarget) return;
    const rqQty = Number(splitRqQty);
    const compraQty = Number((splitTarget.cantidad - rqQty).toFixed(2));
    if (rqQty <= 0 || compraQty <= 0) {
      notify('Ambas cantidades divididas deben ser mayores a 0.', 'warning');
      return;
    }
    const rqLine: RequestLine = {
      ...splitTarget,
      id: `${splitTarget.id}-rq-${Date.now()}`,
      cantidad: rqQty,
      destino: 'RQ_ALMACEN',
      estado: 'APROBADO_RQ',
      observacionInterna: `Dividido desde línea original (${splitTarget.cantidad} unid.)`,
    };
    const compraLine: RequestLine = {
      ...splitTarget,
      id: `${splitTarget.id}-cp-${Date.now() + 1}`,
      cantidad: compraQty,
      destino: 'COMPRA_MASIVA',
      estado: 'PENDIENTE_COMPRA',
      observacionInterna: `Dividido desde línea original (${splitTarget.cantidad} unid.)`,
    };
    const next = requests.flatMap((r) => (r.id === splitTarget.id ? [rqLine, compraLine] : [r]));
    await setRequests(next, `División RQ/Compra de ${splitTarget.codigo}`);
    notify(`Línea dividida: ${rqQty} a RQ Almacén y ${compraQty} a Compra Masiva.`, 'success');
    setSplitTarget(null);
  };

  const handleAddManualLine = async (e: React.FormEvent) => {
    e.preventDefault();
    const qty = Number(manualLine.cantidad);
    const prod = catalog.find((c) => c.idProducto === manualLine.codigo);
    if (!prod || !qty || qty <= 0 || !manualLine.area) {
      notify('Complete producto, área y una cantidad mayor a 0.', 'warning');
      return;
    }
    const line: RequestLine = {
      id: `req-man-${Date.now()}`,
      lotePeriodo: manualLine.lotePeriodo || '2026-04',
      loteEtiqueta: `${manualLine.lotePeriodo || '2026-04'} Registro Manual`,
      fechaSolicitud: new Date().toISOString().slice(0, 10),
      archivoOrigen: 'Registro Manual',
      codigo: normalizeCodeString(prod.idProducto),
      producto: prod.dscProducto,
      um: prod.idMedida,
      cantidad: qty,
      responsable: manualLine.responsable.trim().toUpperCase() || 'ADMINISTRACION',
      gerencia: manualLine.gerencia,
      area: manualLine.area,
      sede: manualLine.sede,
      color: manualLine.color,
      familia: classifyProductFamily(prod.idProducto),
      estado: 'SOLICITADO',
      destino: 'SIN_ASIGNAR',
      precioPresupuestadoPen: prod.precioPresupuestadoPen,
      createdAt: new Date().toISOString(),
    };
    await setRequests([line, ...requests], `Alta manual de solicitud (${prod.idProducto})`);
    setShowAddForm(false);
    notify(`Solicitud agregada para ${prod.dscProducto}.`, 'success');
  };

  const totals = useMemo(() => {
    let rq = 0;
    let compra = 0;
    let sinAsignar = 0;
    let monto = 0;
    for (const r of filteredRequests) {
      if (r.estado === 'EXCLUIDO') continue;
      if (r.destino === 'RQ_ALMACEN') rq++;
      else if (r.destino === 'COMPRA_MASIVA') compra++;
      else sinAsignar++;
      monto += r.cantidad * (r.precioRealOcPen ?? r.precioPresupuestadoPen);
    }
    return { rq, compra, sinAsignar, monto };
  }, [filteredRequests]);

  return (
    <div className="space-y-6">
      <SectionHeader
        title="Conglomerador y Clasificación (Almacén vs. Compra)"
        subtitle="Enruta solicitudes hacia RQ de Almacén o Pedido de Compra Masiva NISIRA, divide cantidades parciales y valida el saldo presupuestal en vivo."
        actions={
          <>
            <button
              type="button"
              onClick={() => setShowAddForm((v) => !v)}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Plus className="h-3.5 w-3.5" />
              Nueva línea manual
            </button>
            <button
              type="button"
              onClick={() => setActiveModule('nisira')}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap shrink-0"
            >
              Ir a Carga Masiva NISIRA
              <ArrowRight className="h-3.5 w-3.5" />
            </button>
          </>
        }
      />

      {/* Manual line drawer */}
      {showAddForm && (
        <form
          onSubmit={handleAddManualLine}
          className="rounded-lg border border-slate-200 bg-white p-4 grid grid-cols-1 gap-3 sm:grid-cols-4 lg:grid-cols-8 items-end"
        >
          <div className="sm:col-span-2 lg:col-span-3">
            <label htmlFor="man-prod" className="block text-xs font-medium text-slate-600 mb-1">
              Producto del catálogo
            </label>
            <select
              id="man-prod"
              value={manualLine.codigo}
              onChange={(e) => setManualLine((m) => ({ ...m, codigo: e.target.value }))}
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
            >
              {catalog.map((c) => (
                <option key={c.idProducto} value={c.idProducto}>
                  {c.idProducto} — {c.dscProducto} ({c.idMedida})
                </option>
              ))}
            </select>
          </div>
          <div>
            <label htmlFor="man-cant" className="block text-xs font-medium text-slate-600 mb-1">
              Cantidad
            </label>
            <input
              id="man-cant"
              type="number"
              min="1"
              value={manualLine.cantidad}
              onChange={(e) => setManualLine((m) => ({ ...m, cantidad: e.target.value }))}
              className="w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono-num"
            />
          </div>
          <div>
            <label htmlFor="man-sede" className="block text-xs font-medium text-slate-600 mb-1">
              Sede
            </label>
            <select
              id="man-sede"
              value={manualLine.sede}
              onChange={(e) => setManualLine((m) => ({ ...m, sede: e.target.value }))}
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
            >
              {settings.sedesCustom.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>
          </div>
          <div className="lg:col-span-2">
            <label htmlFor="man-area" className="block text-xs font-medium text-slate-600 mb-1">
              Área
            </label>
            <select
              id="man-area"
              value={manualLine.area}
              onChange={(e) => {
                const chosen = areas.find((a) => a.area === e.target.value);
                setManualLine((m) => ({
                  ...m,
                  area: e.target.value,
                  gerencia: chosen?.gerencia || m.gerencia,
                }));
              }}
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
            >
              {areas.map((a) => (
                <option key={a.id} value={a.area}>
                  {a.area}
                </option>
              ))}
            </select>
          </div>
          <button
            type="submit"
            className="rounded-md bg-teal-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-teal-800 h-[30px]"
          >
            Agregar
          </button>
        </form>
      )}

      {/* Toolbar & Filters */}
      <div className="rounded-lg border border-slate-200 bg-white p-4 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-3">
          <div className="flex items-center gap-1 rounded-md bg-slate-100 p-1">
            <button
              type="button"
              onClick={() => setViewMode('DETALLADA')}
              className={`rounded px-3 py-1.5 text-xs font-medium whitespace-nowrap ${
                viewMode === 'DETALLADA' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
              }`}
            >
              Vista Detallada ({filteredRequests.length})
            </button>
            <button
              type="button"
              onClick={() => setViewMode('AGRUPADA')}
              className={`rounded px-3 py-1.5 text-xs font-medium whitespace-nowrap ${
                viewMode === 'AGRUPADA' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
              }`}
            >
              Agrupada por Producto ({groupedByProduct.length})
            </button>
          </div>

          <div className="flex flex-wrap items-center gap-4 text-xs text-slate-600 tabular-nums">
            <span>RQ Almacén: <strong className="text-teal-800">{totals.rq}</strong></span>
            <span>Compra Masiva: <strong className="text-amber-800">{totals.compra}</strong></span>
            <span>Sin asignar: <strong className="text-slate-900">{totals.sinAsignar}</strong></span>
            <span>Valorizado: <strong className="font-mono-num text-slate-900">{formatPen(totals.monto)}</strong></span>
          </div>
        </div>

        <div className="grid grid-cols-1 gap-2.5 sm:grid-cols-2 lg:grid-cols-4">
          <div className="relative">
            <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder="Buscar código, producto, área o solicitante..."
              className="w-full rounded-md border border-slate-300 pl-8 pr-3 py-1.5 text-xs focus:border-teal-600 focus:outline-none"
            />
          </div>
          <select
            aria-label="Filtrar por sede"
            value={filterSede}
            onChange={(e) => setFilterSede(e.target.value)}
            className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
          >
            <option value="ALL">Todas las sedes</option>
            {settings.sedesCustom.map((s) => (
              <option key={s} value={s}>
                {s}
              </option>
            ))}
          </select>
          <select
            aria-label="Filtrar por destino"
            value={filterDestino}
            onChange={(e) => setFilterDestino(e.target.value as RoutingDestination | 'ALL')}
            className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
          >
            <option value="ALL">Todos los destinos</option>
            <option value="SIN_ASIGNAR">Sin asignar</option>
            <option value="RQ_ALMACEN">RQ Almacén</option>
            <option value="COMPRA_MASIVA">Compra Masiva NISIRA</option>
          </select>
          <select
            aria-label="Filtrar por estado"
            value={filterEstado}
            onChange={(e) => setFilterEstado(e.target.value as RequestLineStatus | 'ALL')}
            className="rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
          >
            <option value="ALL">Todos los estados</option>
            {(Object.keys(REQUEST_STATUS_LABELS) as RequestLineStatus[]).map((st) => (
              <option key={st} value={st}>
                {REQUEST_STATUS_LABELS[st]}
              </option>
            ))}
          </select>
        </div>

        {/* Bulk action bar when rows selected */}
        {viewMode === 'DETALLADA' && selectedIds.size > 0 && (
          <div className="flex flex-wrap items-center justify-between gap-2 rounded-md bg-slate-900 px-3.5 py-2.5 text-xs text-white">
            <span className="font-medium tabular-nums">{selectedIds.size} línea(s) seleccionada(s)</span>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => applyBulkRouting('RQ_ALMACEN', 'APROBADO_RQ')}
                className="inline-flex items-center gap-1 rounded bg-teal-600 px-2.5 py-1 font-medium hover:bg-teal-500 whitespace-nowrap"
              >
                <Package className="h-3.5 w-3.5" />
                Enviar a RQ Almacén
              </button>
              <button
                type="button"
                onClick={() => applyBulkRouting('COMPRA_MASIVA', 'PENDIENTE_COMPRA')}
                className="inline-flex items-center gap-1 rounded bg-amber-600 px-2.5 py-1 font-medium hover:bg-amber-500 whitespace-nowrap"
              >
                <ShoppingCart className="h-3.5 w-3.5" />
                Enviar a Compra Masiva
              </button>
              <button
                type="button"
                onClick={() => applyBulkRouting('SIN_ASIGNAR', 'OBSERVADO')}
                className="rounded border border-slate-600 px-2.5 py-1 font-medium hover:bg-slate-800 whitespace-nowrap"
              >
                Marcar Observado
              </button>
              <button
                type="button"
                onClick={() => applyBulkRouting('SIN_ASIGNAR', 'EXCLUIDO')}
                className="rounded border border-slate-600 px-2.5 py-1 font-medium hover:bg-slate-800 whitespace-nowrap"
              >
                Excluir
              </button>
              <button
                type="button"
                onClick={() => setDeleteConfirmIds(Array.from(selectedIds))}
                className="inline-flex items-center gap-1 rounded bg-red-600 px-2.5 py-1 font-medium hover:bg-red-500 whitespace-nowrap"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Eliminar
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Main Data Grid */}
      {viewMode === 'DETALLADA' ? (
        <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="overflow-x-auto max-h-[580px]">
            <table className="min-w-full text-xs">
              <thead className="bg-slate-50 sticky top-0 z-10 border-b border-slate-200">
                <tr className="text-left text-slate-600">
                  <th className="py-2.5 pl-4 pr-2 w-8">
                    <input
                      type="checkbox"
                      aria-label="Seleccionar todas las líneas visibles"
                      checked={filteredRequests.length > 0 && selectedIds.size === filteredRequests.length}
                      onChange={toggleSelectAll}
                      className="rounded border-slate-300"
                    />
                  </th>
                  <th className="py-2.5 px-2.5 font-semibold">Código / Producto</th>
                  <th className="py-2.5 px-2.5 font-semibold">Sede · Área · Solicitante</th>
                  <th className="py-2.5 px-2.5 font-semibold text-right">Cant.</th>
                  <th className="py-2.5 px-2.5 font-semibold text-right">P. Presup. (S/)</th>
                  <th className="py-2.5 px-2.5 font-semibold text-right">Monto Est. / Real</th>
                  <th className="py-2.5 px-2.5 font-semibold">Destino</th>
                  <th className="py-2.5 px-2.5 font-semibold">Estado</th>
                  <th className="py-2.5 pl-2.5 pr-4 font-semibold text-right">Acciones</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredRequests.map((r) => {
                  const unitApplied = r.precioRealOcPen ?? r.precioPresupuestadoPen;
                  const lineTotal = r.cantidad * unitApplied;
                  const budgetInfo = areaBudgetRemainingMap.get(`${r.sede.toUpperCase()}||${r.area.toUpperCase()}`);
                  const isOverrun = budgetInfo && budgetInfo.budget > 0 && budgetInfo.balance < 0;
                  const resolvedEq = resolveEquivalenceForRequest(equivalences, r.sede, r.area);
                  const isExcepcion = r.tipoPedido === 'EXCEPCION';

                  return (
                    <tr key={r.id} className={`hover:bg-slate-50 ${r.estado === 'EXCLUIDO' ? 'opacity-50' : ''}`}>
                      <td className="py-2.5 pl-4 pr-2">
                        <input
                          type="checkbox"
                          aria-label={`Seleccionar ${r.producto}`}
                          checked={selectedIds.has(r.id)}
                          onChange={() => toggleSelect(r.id)}
                          className="rounded border-slate-300"
                        />
                      </td>
                      <td className="py-2.5 px-2.5 max-w-[260px]">
                        <div className="font-mono-num text-[11px] text-slate-500">
                          {r.codigo} · {r.um}
                          {r.color && r.color !== 'NO APLICA' ? ` · ${r.color}` : ''}
                        </div>
                        <div className="font-medium text-slate-900 truncate" title={r.producto}>
                          {r.producto}
                        </div>
                        <div className="text-[11px] text-slate-400 flex items-center gap-1.5 flex-wrap">
                          <span>{formatDatePe(r.fechaSolicitud)} · {r.lotePeriodo}</span>
                          {r.pedidoCarpeta && (
                            <span className={`font-mono-num font-medium ${isExcepcion ? 'text-amber-700' : 'text-slate-500'}`}>
                              · {isExcepcion ? 'Excepción' : 'Regular'} ({r.pedidoCarpeta})
                            </span>
                          )}
                        </div>
                      </td>
                      <td className="py-2.5 px-2.5">
                        <div className="flex items-center gap-1.5 flex-wrap">
                          <select
                            aria-label={`Sede de ${r.producto} (${r.area})`}
                            value={r.sede}
                            onChange={(e) => {
                              const nextSede = e.target.value;
                              void updateSingleLine(r.id, { sede: nextSede });
                            }}
                            className={`rounded border px-1.5 py-0.5 text-[11px] font-semibold bg-white ${
                              r.sede === 'ADM'
                                ? 'border-amber-400 text-amber-900 bg-amber-50/70'
                                : 'border-slate-300 text-slate-800'
                            }`}
                          >
                            {settings.sedesCustom.map((s) => (
                              <option key={s} value={s}>
                                {s}
                              </option>
                            ))}
                            {!settings.sedesCustom.includes(r.sede) && (
                              <option value={r.sede}>{r.sede}</option>
                            )}
                          </select>
                          <span className="font-medium text-slate-800">{r.area}</span>
                        </div>
                        <div className="text-[11px] text-slate-500 mt-0.5 flex items-center gap-1.5 flex-wrap">
                          <span>{r.gerencia || 'Sin Ger.'} · {r.responsable}</span>
                          <span className="font-mono-num text-teal-800 font-medium">
                            · {resolvedEq?.codConsumidorRq || 'Sin cons.'}
                          </span>
                        </div>
                        {isOverrun && r.estado !== 'EXCLUIDO' && (
                          <div className="mt-0.5 inline-flex items-center gap-1 text-[11px] font-medium text-red-700">
                            <AlertTriangle className="h-3 w-3" />
                            Área en sobregiro ({formatPen(budgetInfo.balance)})
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num font-semibold text-slate-900">
                        {formatNumber(r.cantidad)}
                      </td>
                      <td className="py-2.5 px-2.5 text-right">
                        <input
                          type="number"
                          step="0.01"
                          min="0"
                          aria-label={`Precio presupuestado de ${r.producto}`}
                          value={r.precioPresupuestadoPen}
                          onChange={(e) => {
                            const v = Number(e.target.value);
                            if (Number.isFinite(v) && v >= 0) {
                              void updateSingleLine(r.id, { precioPresupuestadoPen: v });
                            }
                          }}
                          className="w-20 rounded border border-slate-200 px-1.5 py-0.5 text-right font-mono-num text-xs focus:border-teal-600 focus:outline-none"
                        />
                        {r.precioRealOcPen !== undefined && (
                          <div className="text-[10px] font-mono-num text-teal-700 mt-0.5">
                            OC: {formatPen(r.precioRealOcPen)}
                          </div>
                        )}
                      </td>
                      <td className="py-2.5 px-2.5 text-right font-mono-num font-semibold text-slate-900">
                        {formatPen(lineTotal)}
                        <div className="text-[10px] font-normal text-slate-500">
                          {r.precioRealOcPen !== undefined ? `Real (${r.ocVinculada})` : 'Estimado'}
                        </div>
                      </td>
                      <td className="py-2.5 px-2.5">
                        <select
                          aria-label={`Destino de ${r.producto}`}
                          value={r.destino}
                          onChange={(e) => {
                            const dest = e.target.value as RoutingDestination;
                            const nextStatus: RequestLineStatus =
                              dest === 'RQ_ALMACEN'
                                ? 'APROBADO_RQ'
                                : dest === 'COMPRA_MASIVA'
                                  ? 'PENDIENTE_COMPRA'
                                  : 'SOLICITADO';
                            void updateSingleLine(r.id, { destino: dest, estado: nextStatus });
                          }}
                          className="rounded border border-slate-300 bg-white px-2 py-1 text-xs"
                        >
                          <option value="SIN_ASIGNAR">Sin asignar</option>
                          <option value="RQ_ALMACEN">RQ Almacén</option>
                          <option value="COMPRA_MASIVA">Compra Masiva</option>
                        </select>
                      </td>
                      <td className="py-2.5 px-2.5">
                        <RequestStatusText status={r.estado} />
                      </td>
                      <td className="py-2.5 pl-2.5 pr-4 text-right whitespace-nowrap">
                        {r.cantidad > 1 && r.estado !== 'EXCLUIDO' && (
                          <button
                            type="button"
                            onClick={() => {
                              setSplitTarget(r);
                              setSplitRqQty(Math.max(1, Math.floor(r.cantidad / 2)));
                            }}
                            title="Dividir cantidad entre RQ Almacén y Compra Masiva"
                            className="inline-flex items-center gap-1 rounded border border-slate-300 px-2 py-1 text-[11px] font-medium text-slate-700 hover:bg-slate-100"
                          >
                            <GitFork className="h-3 w-3" />
                            Dividir
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        </div>
      ) : (
        <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
          <div className="overflow-x-auto">
            <table className="min-w-full text-xs">
              <thead className="bg-slate-50 border-b border-slate-200">
                <tr className="text-left text-slate-600">
                  <th className="py-2.5 pl-5 pr-3 font-semibold">Código (12 díg.)</th>
                  <th className="py-2.5 px-3 font-semibold">Producto</th>
                  <th className="py-2.5 px-3 font-semibold">U.M.</th>
                  <th className="py-2.5 px-3 font-semibold text-right">Total Solicitado</th>
                  <th className="py-2.5 px-3 font-semibold text-right">A RQ Almacén</th>
                  <th className="py-2.5 px-3 font-semibold text-right">A Compra Masiva</th>
                  <th className="py-2.5 px-3 font-semibold text-right">Sin asignar</th>
                  <th className="py-2.5 px-3 font-semibold text-right">Áreas</th>
                  <th className="py-2.5 pl-3 pr-5 font-semibold text-right">Monto Total (S/)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {groupedByProduct.map((g) => (
                  <tr key={g.codigo} className="hover:bg-slate-50">
                    <td className="py-2.5 pl-5 pr-3 font-mono-num text-slate-700">{g.codigo}</td>
                    <td className="py-2.5 px-3 font-medium text-slate-900">{g.producto}</td>
                    <td className="py-2.5 px-3 text-slate-600">{g.um}</td>
                    <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-slate-900">
                      {formatNumber(g.totalCantidad)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num text-teal-800">
                      {formatNumber(g.cantidadRq)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num text-amber-800">
                      {formatNumber(g.cantidadCompra)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num text-slate-500">
                      {formatNumber(g.cantidadSinAsignar)}
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono-num text-slate-600">{g.areasCount}</td>
                    <td className="py-2.5 pl-3 pr-5 text-right font-mono-num font-semibold text-slate-900">
                      {formatPen(g.montoEstimadoPen)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      {/* Split Modal */}
      {splitTarget && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="split-modal-title"
        >
          <div className="w-full max-w-md rounded-lg border border-slate-200 bg-white p-6 shadow-lg space-y-4">
            <h3 id="split-modal-title" className="text-base font-semibold text-slate-900">
              Dividir cantidad entre Almacén (RQ) y Compra
            </h3>
            <p className="text-xs text-slate-600">
              <strong>{splitTarget.producto}</strong> ({splitTarget.sede} · {splitTarget.area}) — Total solicitado:{' '}
              <strong className="font-mono-num text-slate-900">{splitTarget.cantidad} {splitTarget.um}</strong>
            </p>
            <div className="grid grid-cols-2 gap-3">
              <div>
                <label htmlFor="split-rq" className="block text-xs font-medium text-teal-800 mb-1">
                  Cantidad a RQ Almacén
                </label>
                <input
                  id="split-rq"
                  type="number"
                  min={1}
                  max={splitTarget.cantidad - 1}
                  value={splitRqQty}
                  onChange={(e) => setSplitRqQty(Number(e.target.value))}
                  className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono-num"
                />
              </div>
              <div>
                <label className="block text-xs font-medium text-amber-800 mb-1">
                  Saldo a Compra Masiva
                </label>
                <div className="rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-sm font-mono-num font-semibold text-slate-900">
                  {Math.max(0, splitTarget.cantidad - splitRqQty)}
                </div>
              </div>
            </div>
            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setSplitTarget(null)}
                className="rounded-md border border-slate-300 px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={handleConfirmSplit}
                className="rounded-md bg-[#0F2942] px-4 py-2 text-xs font-medium text-white hover:bg-[#173b5c]"
              >
                Confirmar división
              </button>
            </div>
          </div>
        </div>
      )}

      <ConfirmModal
        open={Boolean(deleteConfirmIds)}
        title="Eliminar líneas del conglomerado"
        message={`¿Seguro que deseas eliminar permanentemente ${deleteConfirmIds?.length ?? 0} línea(s) seleccionada(s)? Esta acción actualizará el cálculo presupuestal.`}
        confirmLabel="Eliminar definitivamente"
        destructive
        onCancel={() => setDeleteConfirmIds(null)}
        onConfirm={async () => {
          if (!deleteConfirmIds) return;
          const delSet = new Set(deleteConfirmIds);
          await setRequests(
            requests.filter((r) => !delSet.has(r.id)),
            `Eliminación de ${deleteConfirmIds.length} solicitud(es)`
          );
          setSelectedIds(new Set());
          setDeleteConfirmIds(null);
          notify('Líneas eliminadas.', 'info');
        }}
      />
    </div>
  );
};
