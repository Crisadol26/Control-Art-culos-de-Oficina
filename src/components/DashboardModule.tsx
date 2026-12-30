import React, { useMemo, useRef, useState } from 'react';
import {
  Bar,
  BarChart,
  CartesianGrid,
  Legend,
  Line,
  LineChart,
  ResponsiveContainer,
  Tooltip,
  XAxis,
  YAxis,
} from 'recharts';
import {
  ArrowRight,
  Copy,
  Download,
  Edit3,
  Plus,
  RotateCcw,
  Save,
  Upload,
} from 'lucide-react';
import { useAppStore, INITIAL_FILTERS } from '../context/AppStore';
import {
  buildCsvSemicolonWithBom,
  buildExecutiveEmailSummary,
  computeDashboardMetrics,
  detectPeriodoTipo,
  formatCampaignLabel,
  formatMonthShortEs,
  formatNumber,
  formatPen,
  formatUsd,
  getCampaignFromMonth,
  isCampaignCode,
  normalizeCampaignCode,
  normalizeFilterKey,
} from '../core/calculations';
import {
  AreaBudget,
  CROP_LABELS,
  CurrencyCode,
  PRODUCT_FAMILY_LABELS,
  ProductFamily,
  REQUEST_STATUS_LABELS,
  RequestLineStatus,
} from '../core/types';
import { ACTIVE_DEFAULT_CAMPAIGN } from '../core/seedData';
import { copyToClipboardSmart, downloadTextFile } from '../services/fileSystemAccess';
import { parseBudgetsFile } from '../services/fileParsers';
import { SectionHeader, SemaphoreLabel } from './ui/CommonUi';

export const DashboardModule: React.FC = () => {
  const {
    activeCrop,
    requests,
    budgets,
    ocLines,
    realStock,
    catalog,
    areas,
    settings,
    dashboardFilters,
    setDashboardFilters,
    setBudgets,
    setActiveModule,
    notify,
  } = useAppStore();

  const tc = settings.tipoCambioUsdPen > 0 ? settings.tipoCambioUsdPen : 3.75;
  const [displayCurrency, setDisplayCurrency] = useState<CurrencyCode>('USD');
  const [chartScope, setChartScope] = useState<'AREA' | 'SEDE'>('AREA');
  const [showBudgetEditor, setShowBudgetEditor] = useState(false);
  const [budgetSearch, setBudgetSearch] = useState('');
  const [newBudget, setNewBudget] = useState<{
    periodo: string;
    sede: string;
    gerencia: string;
    area: string;
    moneda: CurrencyCode;
    monto: string;
  }>({
    periodo: ACTIVE_DEFAULT_CAMPAIGN,
    sede: '*',
    gerencia: settings.gerenciasCustom[0] ?? 'GAF',
    area: areas[0]?.area ?? '',
    moneda: 'USD',
    monto: '500',
  });
  const [editingBudgetId, setEditingBudgetId] = useState<string | null>(null);
  const [editingBudgetVal, setEditingBudgetVal] = useState<string>('');
  const budgetFileRef = useRef<HTMLInputElement>(null);

  const fmtMoney = (penAmount: number, exactUsd?: number): string => {
    if (displayCurrency === 'USD') {
      const usd = typeof exactUsd === 'number' ? exactUsd : penAmount / tc;
      return formatUsd(usd);
    }
    return formatPen(penAmount);
  };

  const toChartVal = (penAmount: number, exactUsd?: number): number => {
    if (displayCurrency === 'USD') {
      const usd = typeof exactUsd === 'number' ? exactUsd : penAmount / tc;
      return Number(usd.toFixed(2));
    }
    return Number(penAmount.toFixed(2));
  };

  const availablePeriodos = useMemo(() => {
    const campaignSet = new Set<string>([ACTIVE_DEFAULT_CAMPAIGN]);
    const monthSet = new Set<string>();
    budgets.forEach((b) => {
      if (isCampaignCode(b.periodo)) campaignSet.add(b.periodo);
      else if (/^\d{4}-\d{2}$/.test(b.periodo)) {
        monthSet.add(b.periodo);
        const camp = getCampaignFromMonth(b.periodo);
        if (camp) campaignSet.add(camp);
      }
    });
    requests.forEach((r) => {
      if (/^\d{4}-\d{2}$/.test(r.lotePeriodo)) {
        monthSet.add(r.lotePeriodo);
        const camp = getCampaignFromMonth(r.lotePeriodo);
        if (camp) campaignSet.add(camp);
      }
    });
    return {
      campaigns: Array.from(campaignSet).sort().reverse(),
      months: Array.from(monthSet).sort(),
    };
  }, [budgets, requests]);

  const availableAreas = useMemo(() => {
    const map = new Map<string, string>();
    // Prefer original display casing from budgets first, then master areas, then requests
    for (const b of budgets) {
      const label = b.area.trim().replace(/\s+/g, ' ');
      const key = normalizeFilterKey(label);
      if (key && !map.has(key)) map.set(key, label);
    }
    for (const a of areas) {
      const label = a.area.trim().replace(/\s+/g, ' ');
      const key = normalizeFilterKey(label);
      if (key && !map.has(key)) map.set(key, label);
    }
    for (const r of requests) {
      const label = r.area.trim().replace(/\s+/g, ' ');
      const key = normalizeFilterKey(label);
      if (key && !map.has(key)) map.set(key, label);
    }
    return Array.from(map.values()).sort((a, b) => a.localeCompare(b, 'es'));
  }, [budgets, areas, requests]);

  const availableGerencias = useMemo(() => {
    const map = new Map<string, string>();
    for (const g of settings.gerenciasCustom) {
      const label = g.trim();
      const key = normalizeFilterKey(label);
      if (key && !map.has(key)) map.set(key, label);
    }
    for (const b of budgets) {
      const label = b.gerencia.trim();
      const key = normalizeFilterKey(label);
      if (key && !map.has(key)) map.set(key, label);
    }
    for (const r of requests) {
      const label = r.gerencia.trim();
      const key = normalizeFilterKey(label);
      if (key && !map.has(key)) map.set(key, label);
    }
    return Array.from(map.values()).sort((a, b) => a.localeCompare(b, 'es'));
  }, [settings.gerenciasCustom, budgets, requests]);

  const metrics = useMemo(
    () =>
      computeDashboardMetrics({
        requests,
        budgets,
        ocLines,
        realStock,
        catalog,
        filters: dashboardFilters,
        exchangeRate: tc,
      }),
    [requests, budgets, ocLines, realStock, catalog, dashboardFilters, tc]
  );

  const filteredEditorBudgets = useMemo(() => {
    const q = budgetSearch.trim().toLowerCase();
    return budgets.filter((b) => {
      if (!q) return true;
      return `${b.periodo} ${b.sede} ${b.gerencia} ${b.area}`.toLowerCase().includes(q);
    });
  }, [budgets, budgetSearch]);

  const editorTotals = useMemo(() => {
    let usd = 0;
    let pen = 0;
    for (const b of filteredEditorBudgets) {
      usd += typeof b.presupuestoUsd === 'number' ? b.presupuestoUsd : b.presupuestoPen / tc;
      pen += typeof b.presupuestoUsd === 'number' ? b.presupuestoUsd * tc : b.presupuestoPen;
    }
    return { usd: Number(usd.toFixed(2)), pen: Number(pen.toFixed(2)) };
  }, [filteredEditorBudgets, tc]);

  const handleCopySummary = async () => {
    const periodoLabel =
      dashboardFilters.periodo === 'ALL'
        ? 'Todos los periodos'
        : isCampaignCode(dashboardFilters.periodo)
          ? formatCampaignLabel(dashboardFilters.periodo)
          : dashboardFilters.periodo;
    const text = buildExecutiveEmailSummary(metrics, `${CROP_LABELS[activeCrop]} · ${periodoLabel}`);
    const ok = await copyToClipboardSmart(text);
    notify(
      ok
        ? 'Resumen ejecutivo copiado al portapapeles listo para correo.'
        : 'No se pudo acceder al portapapeles.',
      ok ? 'success' : 'error'
    );
  };

  const handleExportSummaryCsv = () => {
    const headers = [
      'SEDE',
      'GERENCIA',
      'ÁREA',
      'PRESUPUESTO ASIGNADO (US$)',
      'PRESUPUESTO ASIGNADO (S/)',
      'CONSUMIDO REAL OC (S/)',
      'COMPROMETIDO ESTIMADO (S/)',
      'TOTAL PROYECTADO (S/)',
      'SALDO CONTABLE REAL (S/)',
      'SALDO PROYECTADO (S/)',
      'VARIACIÓN PRECIO (S/)',
      '% EJECUCIÓN',
      'SEMÁFORO',
    ];
    const rows = metrics.byArea.map((a) => [
      a.sede,
      a.gerencia,
      a.area,
      a.presupuestoUsd.toFixed(2),
      a.presupuestoPen.toFixed(2),
      a.consumidoRealPen.toFixed(2),
      a.comprometidoPen.toFixed(2),
      a.totalProyectadoPen.toFixed(2),
      a.saldoContableRealPen.toFixed(2),
      a.saldoProyectadoPen.toFixed(2),
      a.variacionPrecioPen.toFixed(2),
      `${a.ejecucionPct.toFixed(1)}%`,
      a.semaforo,
    ]);
    const csv = buildCsvSemicolonWithBom(headers, rows);
    downloadTextFile(csv, `Resumen_Gerencial_${activeCrop}_${dashboardFilters.periodo}_${new Date().toISOString().slice(0, 10)}.csv`);
    notify('Tabla resumen gerencial exportada en CSV (UTF-8 con BOM, separador ;).', 'success');
  };

  const handleAddBudget = async (e: React.FormEvent) => {
    e.preventDefault();
    const amount = Number(newBudget.monto);
    const normPeriodo = normalizeCampaignCode(newBudget.periodo);
    if (!newBudget.area.trim() || !normPeriodo || !Number.isFinite(amount) || amount < 0) {
      notify('Ingrese periodo/campaña, área y monto presupuestal válido (>= 0).', 'warning');
      return;
    }
    const usdVal = newBudget.moneda === 'USD' ? Number(amount.toFixed(2)) : undefined;
    const penVal =
      newBudget.moneda === 'USD' ? Number((amount * tc).toFixed(2)) : Number(amount.toFixed(2));

    const existingIdx = budgets.findIndex(
      (b) =>
        b.periodo === normPeriodo &&
        b.sede === newBudget.sede &&
        b.area.trim().toUpperCase() === newBudget.area.trim().toUpperCase()
    );
    let next: AreaBudget[];
    if (existingIdx >= 0) {
      next = budgets.map((b, i) =>
        i === existingIdx
          ? { ...b, gerencia: newBudget.gerencia, presupuestoUsd: usdVal, presupuestoPen: penVal }
          : b
      );
    } else {
      next = [
        ...budgets,
        {
          id: `bud-${Date.now()}`,
          periodo: normPeriodo,
          tipoPeriodo: detectPeriodoTipo(normPeriodo),
          sede: newBudget.sede,
          gerencia: newBudget.gerencia,
          area: newBudget.area.trim(),
          presupuestoUsd: usdVal,
          presupuestoPen: penVal,
        },
      ];
    }
    await setBudgets(next, `Actualización manual de presupuesto (${normPeriodo})`);
    notify(`Presupuesto guardado para ${newBudget.area} (${normPeriodo}).`, 'success');
  };

  const handleSaveInlineBudget = async (id: string) => {
    const val = Number(editingBudgetVal);
    if (!Number.isFinite(val) || val < 0) {
      notify('Monto inválido.', 'warning');
      return;
    }
    const next = budgets.map((b) => {
      if (b.id !== id) return b;
      const usd = Number(val.toFixed(2));
      return {
        ...b,
        presupuestoUsd: usd,
        presupuestoPen: Number((usd * tc).toFixed(2)),
      };
    });
    await setBudgets(next, 'Edición en línea de presupuesto (USD)');
    setEditingBudgetId(null);
    notify('Presupuesto actualizado en US$ y recalculado en S/ en IndexedDB.', 'success');
  };

  const handleImportBudgetsFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const targetPeriod = dashboardFilters.periodo === 'ALL' ? ACTIVE_DEFAULT_CAMPAIGN : dashboardFilters.periodo;
      const parsed = await parseBudgetsFile(file, targetPeriod, tc);
      if (parsed.length === 0) {
        notify('No se encontraron columnas válidas (AREA, PRESUPUESTO / US$) en el archivo.', 'warning');
        return;
      }
      const merged = [...budgets];
      for (const incoming of parsed) {
        const idx = merged.findIndex(
          (b) =>
            b.periodo === incoming.periodo &&
            b.sede === incoming.sede &&
            b.area.trim().toUpperCase() === incoming.area.trim().toUpperCase()
        );
        if (idx >= 0) {
          merged[idx] = {
            ...merged[idx],
            presupuestoUsd: incoming.presupuestoUsd,
            presupuestoPen: incoming.presupuestoPen,
            gerencia: incoming.gerencia || merged[idx].gerencia,
          };
        } else {
          merged.push(incoming);
        }
      }
      await setBudgets(merged, `Importación de presupuestos (${file.name})`);
      notify(`${parsed.length} asignaciones presupuestales importadas.`, 'success');
    } catch (err) {
      notify(`Error al leer presupuestos: ${err instanceof Error ? err.message : 'Archivo inválido'}`, 'error');
    } finally {
      e.target.value = '';
    }
  };

  const chartData = useMemo(() => {
    if (chartScope === 'SEDE') {
      return metrics.bySede.map((s) => ({
        name: s.sede,
        Presupuesto: toChartVal(s.presupuestoPen),
        'Consumido Real': toChartVal(s.consumidoRealPen),
        Comprometido: toChartVal(s.comprometidoPen),
        Saldo: Math.max(0, toChartVal(s.saldoProyectadoPen)),
      }));
    }
    return metrics.byArea.slice(0, 10).map((a) => ({
      name: a.area.length > 15 ? `${a.area.slice(0, 14)}…` : a.area,
      fullName: `${a.sede} · ${a.area}`,
      Presupuesto: toChartVal(a.presupuestoPen, a.presupuestoUsd),
      'Consumido Real': toChartVal(a.consumidoRealPen),
      Comprometido: toChartVal(a.comprometidoPen),
      Saldo: Math.max(0, toChartVal(a.saldoProyectadoPen)),
    }));
  }, [chartScope, metrics.byArea, metrics.bySede, displayCurrency, tc]);

  const monthChartData = useMemo(
    () =>
      metrics.byMonth.map((m) => ({
        periodo: m.periodo,
        label: m.label,
        Presupuesto: toChartVal(m.presupuestoPen),
        'Consumido Real': toChartVal(m.consumidoRealPen),
        'Total Proyectado': toChartVal(m.proyectadoPen),
      })),
    [metrics.byMonth, displayCurrency, tc]
  );

  const activeFiltersCount = (Object.keys(dashboardFilters) as Array<keyof typeof dashboardFilters>).filter(
    (k) => dashboardFilters[k] !== INITIAL_FILTERS[k]
  ).length;

  const currencySymbol = displayCurrency === 'USD' ? '$' : 'S/';

  return (
    <div className="space-y-6">
      <SectionHeader
        title={`Dashboard Ejecutivo — ${CROP_LABELS[activeCrop]}`}
        subtitle={`Control presupuestal por campaña agrícola (Abril → Marzo), variación real por órdenes de compra y stock pendiente · Moneda activa: ${displayCurrency === 'USD' ? 'Dólares (US$)' : 'Soles (S/)'} (TC ${tc.toFixed(2)}).`}
        actions={
          <>
            <div
              className="inline-flex rounded-md bg-slate-100 p-0.5 border border-slate-200"
              role="group"
              aria-label="Moneda de visualización"
            >
              <button
                type="button"
                data-testid="currency-toggle-USD"
                aria-pressed={displayCurrency === 'USD'}
                onClick={() => setDisplayCurrency('USD')}
                className={`rounded px-2.5 py-1.5 text-xs font-semibold whitespace-nowrap transition-colors ${
                  displayCurrency === 'USD' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                US$ (USD)
              </button>
              <button
                type="button"
                data-testid="currency-toggle-PEN"
                aria-pressed={displayCurrency === 'PEN'}
                onClick={() => setDisplayCurrency('PEN')}
                className={`rounded px-2.5 py-1.5 text-xs font-semibold whitespace-nowrap transition-colors ${
                  displayCurrency === 'PEN' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                S/ (PEN)
              </button>
            </div>
            <button
              type="button"
              data-testid="toggle-budget-editor-btn"
              onClick={() => setShowBudgetEditor((v) => !v)}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Edit3 className="h-3.5 w-3.5" />
              {showBudgetEditor ? 'Ocultar presupuestos' : 'Presupuesto por Área'}
            </button>
            <button
              type="button"
              onClick={handleExportSummaryCsv}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              Exportar CSV (;)
            </button>
            <button
              type="button"
              onClick={handleCopySummary}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap shrink-0"
            >
              <Copy className="h-3.5 w-3.5" />
              Copiar resumen
            </button>
          </>
        }
      />

      {/* Global Persistent Filters */}
      <div className="rounded-lg border border-slate-200 bg-white p-4">
        <div className="grid grid-cols-2 gap-3 sm:grid-cols-3 lg:grid-cols-7">
          <div className="col-span-2 sm:col-span-2 lg:col-span-2">
            <label htmlFor="f-periodo" className="block text-xs font-medium text-slate-600 mb-1">
              Campaña (Abr–Mar) / Mes
            </label>
            <select
              id="f-periodo"
              value={dashboardFilters.periodo}
              onChange={(e) => setDashboardFilters((f) => ({ ...f, periodo: e.target.value }))}
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-teal-600 focus:outline-none"
            >
              <optgroup label="Campañas Agrícolas (Abril → Marzo)">
                {availablePeriodos.campaigns.map((c) => (
                  <option key={c} value={c}>
                    {formatCampaignLabel(c)}
                  </option>
                ))}
              </optgroup>
              {availablePeriodos.months.length > 0 && (
                <optgroup label="Meses específicos">
                  {availablePeriodos.months.map((m) => (
                    <option key={m} value={m}>
                      {formatMonthShortEs(m)} ({m})
                    </option>
                  ))}
                </optgroup>
              )}
              <option value="ALL">Todos los periodos</option>
            </select>
          </div>

          <div>
            <label htmlFor="f-sede" className="block text-xs font-medium text-slate-600 mb-1">
              Sede (Fundo)
            </label>
            <select
              id="f-sede"
              value={dashboardFilters.sede}
              onChange={(e) => setDashboardFilters((f) => ({ ...f, sede: e.target.value }))}
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-teal-600 focus:outline-none"
            >
              <option value="ALL">Todas las sedes</option>
              {settings.sedesCustom.map((s) => (
                <option key={s} value={s}>
                  {s}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="f-gerencia" className="block text-xs font-medium text-slate-600 mb-1">
              Gerencia
            </label>
            <select
              id="f-gerencia"
              value={dashboardFilters.gerencia}
              onChange={(e) => setDashboardFilters((f) => ({ ...f, gerencia: e.target.value }))}
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-teal-600 focus:outline-none"
            >
              <option value="ALL">Todas las gerencias</option>
              {availableGerencias.map((g) => (
                <option key={g} value={g}>
                  {g}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="f-area" className="block text-xs font-medium text-slate-600 mb-1">
              Área
            </label>
            <select
              id="f-area"
              value={dashboardFilters.area}
              onChange={(e) => setDashboardFilters((f) => ({ ...f, area: e.target.value }))}
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-teal-600 focus:outline-none"
            >
              <option value="ALL">Todas las áreas</option>
              {availableAreas.map((areaLabel) => (
                <option key={areaLabel} value={areaLabel}>
                  {areaLabel}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="f-familia" className="block text-xs font-medium text-slate-600 mb-1">
              Familia de Producto
            </label>
            <select
              id="f-familia"
              value={dashboardFilters.familia}
              onChange={(e) =>
                setDashboardFilters((f) => ({ ...f, familia: e.target.value as ProductFamily | 'ALL' }))
              }
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-teal-600 focus:outline-none"
            >
              <option value="ALL">Todas las familias</option>
              {(Object.keys(PRODUCT_FAMILY_LABELS) as ProductFamily[]).map((fam) => (
                <option key={fam} value={fam}>
                  {PRODUCT_FAMILY_LABELS[fam]}
                </option>
              ))}
            </select>
          </div>

          <div>
            <label htmlFor="f-estado" className="block text-xs font-medium text-slate-600 mb-1">
              Estado de Línea
            </label>
            <select
              id="f-estado"
              value={dashboardFilters.estado}
              onChange={(e) =>
                setDashboardFilters((f) => ({ ...f, estado: e.target.value as RequestLineStatus | 'ALL' }))
              }
              className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs text-slate-800 focus:border-teal-600 focus:outline-none"
            >
              <option value="ALL">Todos los estados</option>
              {(['SOLICITADO', 'APROBADO_RQ', 'PENDIENTE_COMPRA', 'OC_EMITIDA', 'RECIBIDO'] as RequestLineStatus[]).map(
                (st) => (
                  <option key={st} value={st}>
                    {REQUEST_STATUS_LABELS[st]}
                  </option>
                )
              )}
            </select>
          </div>
        </div>
        {activeFiltersCount > 0 && (
          <div className="mt-3 flex items-center justify-between border-t border-slate-100 pt-2.5 text-xs text-slate-600">
            <span>{activeFiltersCount} filtro(s) activo(s)</span>
            <button
              type="button"
              onClick={() => setDashboardFilters(INITIAL_FILTERS)}
              className="inline-flex items-center gap-1 font-medium text-teal-700 hover:text-teal-900"
            >
              <RotateCcw className="h-3 w-3" />
              Limpiar filtros
            </button>
          </div>
        )}
      </div>

      {/* 8 Executive KPI Cards */}
      <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 xl:grid-cols-4">
        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <p className="text-xs font-medium text-slate-500">Presupuesto Total Asignado</p>
          <p className="mt-1.5 text-2xl font-bold text-slate-900 font-mono-num" data-testid="kpi-presupuesto">
            {fmtMoney(metrics.presupuestoTotalPen, metrics.presupuestoTotalUsd)}
          </p>
          <p className="mt-1 text-xs text-slate-500 tabular-nums">
            {displayCurrency === 'USD'
              ? `${formatPen(metrics.presupuestoTotalPen)} · ${metrics.byArea.length} áreas`
              : `${formatUsd(metrics.presupuestoTotalUsd)} · ${metrics.byArea.length} áreas`}
          </p>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <p className="text-xs font-medium text-slate-500">Consumido Real (OC)</p>
          <p className="mt-1.5 text-2xl font-bold text-slate-900 font-mono-num" data-testid="kpi-consumido-real">
            {fmtMoney(metrics.consumidoRealPen)}
          </p>
          <p className="mt-1 text-xs text-slate-500">
            {metrics.hasOcData ? (
              'Respaldado por precio real de OC'
            ) : (
              <button
                type="button"
                onClick={() => setActiveModule('ordenes_compra')}
                className="inline-flex items-center gap-1 font-medium text-teal-700 hover:underline"
              >
                Sin OC cargadas · Cargar carpeta OC
                <ArrowRight className="h-3 w-3" />
              </button>
            )}
          </p>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <p className="text-xs font-medium text-slate-500">Comprometido (Pendiente de OC)</p>
          <p className="mt-1.5 text-2xl font-bold text-slate-900 font-mono-num" data-testid="kpi-comprometido">
            {fmtMoney(metrics.comprometidoPen)}
          </p>
          <p className="mt-1 text-xs text-slate-500">Valorizado al precio presupuestado estimado</p>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <p className="text-xs font-medium text-slate-500">Total Proyectado</p>
          <p className="mt-1.5 text-2xl font-bold text-slate-900 font-mono-num" data-testid="kpi-proyectado">
            {fmtMoney(metrics.totalProyectadoPen)}
          </p>
          <p className="mt-1 text-xs text-slate-500">Consumido Real + Comprometido</p>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <p className="text-xs font-medium text-slate-500">Saldo Disponible (&ldquo;Cuánto sobra&rdquo;)</p>
          <p
            className={`mt-1.5 text-2xl font-bold font-mono-num ${
              metrics.saldoProyectadoPen < 0 ? 'text-red-700' : 'text-emerald-700'
            }`}
            data-testid="kpi-saldo-proyectado"
          >
            {fmtMoney(metrics.saldoProyectadoPen)}
          </p>
          <div className="mt-1 space-y-0.5 text-[11px] text-slate-600 tabular-nums">
            <div className="whitespace-nowrap">Saldo proyectado (disponible neto)</div>
            <div className="font-mono-num whitespace-nowrap text-slate-500">
              Contable real: {fmtMoney(metrics.saldoContableRealPen)}
            </div>
          </div>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <p className="text-xs font-medium text-slate-500">% de Ejecución Presupuestal</p>
          <div className="mt-1.5 flex items-baseline justify-between gap-2">
            <p className="text-2xl font-bold text-slate-900 font-mono-num" data-testid="kpi-ejecucion-pct">
              {metrics.ejecucionPct.toFixed(1)}%
            </p>
            <SemaphoreLabel status={metrics.semaforo} />
          </div>
          <div className="mt-2 h-1.5 w-full overflow-hidden rounded-full bg-slate-100">
            <div
              className={`h-full transition-all ${
                metrics.semaforo === 'ROJO'
                  ? 'bg-red-600'
                  : metrics.semaforo === 'AMBAR'
                    ? 'bg-amber-500'
                    : 'bg-emerald-600'
              }`}
              style={{ width: `${Math.min(100, Math.max(0, metrics.ejecucionPct))}%` }}
            />
          </div>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <p className="text-xs font-medium text-slate-500">Impacto por Variación de Precios</p>
          <p
            className={`mt-1.5 text-2xl font-bold font-mono-num ${
              metrics.impactoVariacionPen > 0
                ? 'text-red-700'
                : metrics.impactoVariacionPen < 0
                  ? 'text-emerald-700'
                  : 'text-slate-900'
            }`}
            data-testid="kpi-variacion"
          >
            {metrics.impactoVariacionPen > 0 ? '+' : ''}
            {fmtMoney(metrics.impactoVariacionPen)}
          </p>
          <p className="mt-1 text-xs text-slate-500 tabular-nums">
            {metrics.hasOcData
              ? `${metrics.impactoVariacionPct > 0 ? '+' : ''}${metrics.impactoVariacionPct.toFixed(1)}% vs. presupuestado`
              : 'Pendiente de conciliación con OC'}
          </p>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-4">
          <p className="text-xs font-medium text-slate-500">Stock Pendiente Total (Σ OC − Real)</p>
          <p className="mt-1.5 text-2xl font-bold text-slate-900 font-mono-num" data-testid="kpi-stock-pendiente">
            {metrics.hasOcData || metrics.hasRealStockData
              ? `${formatNumber(metrics.stockPendienteTotalUnidades)} unid.`
              : 'Sin cargar'}
          </p>
          <p className="mt-1 text-xs text-slate-500">
            {!metrics.hasRealStockData ? (
              <button
                type="button"
                onClick={() => setActiveModule('conciliacion')}
                className="inline-flex items-center gap-1 font-medium text-teal-700 hover:underline"
              >
                Cargar Real de Almacén
                <ArrowRight className="h-3 w-3" />
              </button>
            ) : (
              `${ocLines.length} líneas OC · ${realStock.length} registros Real`
            )}
          </p>
        </div>
      </div>

      {/* Empty Workspace Banner (after "Limpiar demo / Iniciar vacío") */}
      {budgets.length === 0 && requests.length === 0 && ocLines.length === 0 && (
        <div className="rounded-lg border border-dashed border-slate-300 bg-white p-6 flex flex-col gap-4 sm:flex-row sm:items-center sm:justify-between">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              Espacio de trabajo vacío — {CROP_LABELS[activeCrop]}
            </h3>
            <p className="mt-1 text-xs text-slate-600 max-w-2xl">
              Vincula tu carpeta raíz local (<code className="font-mono text-[11px]">UTILES_OFICINA_2026</code>) para absorber automáticamente <code className="font-mono text-[11px]">00_MAESTROS/</code>, solicitudes y órdenes de compra sin subir ningún dato a internet.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => setActiveModule('importar')}
              className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-2 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap"
            >
              Vincular Carpeta Raíz
              <ArrowRight className="h-3.5 w-3.5" />
            </button>
          </div>
        </div>
      )}

      {/* Campaign Budget Discount Breakdown: Pedidos Regulares vs. Excepciones (05_EXCEPCIONES_EXTRAS) */}
      {(metrics.byPedidoCarpeta.length > 0 || metrics.consumidoRealPen > 0 || metrics.comprometidoPen > 0) && (
        <div
          className="rounded-lg border border-slate-200 bg-white p-5 space-y-4"
          data-testid="regular-vs-exceptions-panel"
        >
          <div className="flex flex-col gap-1 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                Descuento al Presupuesto de Campaña: Pedidos Regulares vs. Excepciones
              </h3>
              <p className="text-xs text-slate-500">
                El presupuesto general de campaña descuenta las OC de pedidos regulares más{' '}
                <code className="font-mono text-[11px]">05_EXCEPCIONES_EXTRAS</code>.
              </p>
            </div>
            <div className="text-xs font-mono-num text-slate-600">
              Total OC descontado: <strong className="text-slate-900">{fmtMoney(metrics.consumidoRealPen)}</strong>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-4 md:grid-cols-12">
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 md:col-span-5">
              <div className="rounded-md border border-slate-200 bg-slate-50/70 p-3.5">
                <p className="text-[11px] font-semibold uppercase tracking-wide text-slate-500">
                  Pedidos Regulares (01–04)
                </p>
                <p
                  className="mt-1 text-lg font-bold text-[#0F2942] font-mono-num"
                  data-testid="kpi-regulares-oc"
                >
                  {fmtMoney(metrics.consumidoRegularesPen)}
                </p>
                <p className="mt-1 text-[11px] text-slate-600 tabular-nums">
                  OC Real · {metrics.consumidoRealPen > 0 ? ((metrics.consumidoRegularesPen / metrics.consumidoRealPen) * 100).toFixed(1) : '0.0'}% del real
                </p>
                <p className="mt-0.5 text-[11px] text-slate-500 font-mono-num">
                  Comprometido: {fmtMoney(metrics.comprometidoRegularesPen)}
                </p>
              </div>

              <div className="rounded-md border border-amber-200 bg-amber-50/50 p-3.5">
                <p className="text-[11px] font-semibold uppercase tracking-wide text-amber-800">
                  Excepciones / Extras (05)
                </p>
                <p
                  className="mt-1 text-lg font-bold text-amber-900 font-mono-num"
                  data-testid="kpi-excepciones-oc"
                >
                  {fmtMoney(metrics.consumidoExcepcionesPen)}
                </p>
                <p className="mt-1 text-[11px] text-amber-800 tabular-nums">
                  OC Real · {metrics.consumidoRealPen > 0 ? ((metrics.consumidoExcepcionesPen / metrics.consumidoRealPen) * 100).toFixed(1) : '0.0'}% del real
                </p>
                <p className="mt-0.5 text-[11px] text-amber-700 font-mono-num">
                  Comprometido: {fmtMoney(metrics.comprometidoExcepcionesPen)}
                </p>
              </div>
            </div>

            <div className="md:col-span-7 overflow-x-auto">
              <table className="min-w-full text-xs">
                <thead>
                  <tr className="border-b border-slate-200 text-left text-slate-500">
                    <th className="py-1.5 pr-3 font-medium">Carpeta / Lote de Pedido</th>
                    <th className="py-1.5 px-2 font-medium">Tipo</th>
                    <th className="py-1.5 px-2 font-medium text-right">Líneas</th>
                    <th className="py-1.5 px-2 font-medium text-right">OC Real ({currencySymbol})</th>
                    <th className="py-1.5 px-2 font-medium text-right">Comprom. ({currencySymbol})</th>
                    <th className="py-1.5 pl-2 font-medium text-right">Total ({currencySymbol})</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {metrics.byPedidoCarpeta.map((row) => (
                    <tr key={`${row.pedidoCarpeta}-${row.tipoPedido}`} className="hover:bg-slate-50">
                      <td className="py-1.5 pr-3 font-mono-num font-medium text-slate-800 whitespace-nowrap">
                        {row.pedidoCarpeta}
                      </td>
                      <td className="py-1.5 px-2 whitespace-nowrap">
                        <span
                          className={`text-[11px] font-semibold ${
                            row.tipoPedido === 'EXCEPCION' ? 'text-amber-800' : 'text-teal-800'
                          }`}
                        >
                          {row.tipoPedido === 'EXCEPCION' ? 'Excepción' : 'Regular'}
                        </span>
                      </td>
                      <td className="py-1.5 px-2 text-right font-mono-num text-slate-600">{row.lineas}</td>
                      <td className="py-1.5 px-2 text-right font-mono-num font-semibold text-slate-900">
                        {fmtMoney(row.consumidoRealPen)}
                      </td>
                      <td className="py-1.5 px-2 text-right font-mono-num text-slate-600">
                        {fmtMoney(row.comprometidoPen)}
                      </td>
                      <td className="py-1.5 pl-2 text-right font-mono-num font-semibold text-[#0F2942]">
                        {fmtMoney(row.totalPen)}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* Collapsible Editable Budget per Area Panel */}
      {showBudgetEditor && (
        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-4">
          <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <h3 className="text-base font-semibold text-slate-900">
                Presupuesto por Campaña (Abr–Mar) / Área — {CROP_LABELS[activeCrop]}
              </h3>
              <p className="text-xs text-slate-600">
                Asigne presupuesto por campaña agrícola (<span className="font-mono-num">27_28</span> = Abr 2027 – Mar 2028) o por mes (<span className="font-mono-num">YYYY-MM</span>) en US$ o S/.
              </p>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <input
                type="text"
                value={budgetSearch}
                onChange={(e) => setBudgetSearch(e.target.value)}
                placeholder="Buscar área..."
                className="w-48 rounded-md border border-slate-300 px-2.5 py-1.5 text-xs"
              />
              <input
                ref={budgetFileRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={handleImportBudgetsFile}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => budgetFileRef.current?.click()}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
              >
                <Upload className="h-3.5 w-3.5" />
                Importar presupuestos CSV/Excel
              </button>
            </div>
          </div>

          <form onSubmit={handleAddBudget} className="grid grid-cols-1 gap-3 sm:grid-cols-6 items-end">
            <div>
              <label htmlFor="nb-periodo" className="block text-xs font-medium text-slate-600 mb-1">
                Campaña / Mes
              </label>
              <input
                id="nb-periodo"
                type="text"
                value={newBudget.periodo}
                onChange={(e) => setNewBudget((p) => ({ ...p, periodo: e.target.value }))}
                placeholder="27_28"
                className="w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono-num"
              />
            </div>
            <div>
              <label htmlFor="nb-sede" className="block text-xs font-medium text-slate-600 mb-1">
                Sede
              </label>
              <select
                id="nb-sede"
                value={newBudget.sede}
                onChange={(e) => setNewBudget((p) => ({ ...p, sede: e.target.value }))}
                className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
              >
                <option value="*">* (Consolidado)</option>
                {settings.sedesCustom.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label htmlFor="nb-gerencia" className="block text-xs font-medium text-slate-600 mb-1">
                Gerencia
              </label>
              <select
                id="nb-gerencia"
                value={newBudget.gerencia}
                onChange={(e) => setNewBudget((p) => ({ ...p, gerencia: e.target.value }))}
                className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
              >
                {settings.gerenciasCustom.map((g) => (
                  <option key={g} value={g}>
                    {g}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label htmlFor="nb-area" className="block text-xs font-medium text-slate-600 mb-1">
                Área
              </label>
              <select
                id="nb-area"
                value={newBudget.area}
                onChange={(e) => setNewBudget((p) => ({ ...p, area: e.target.value }))}
                className="w-full rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
              >
                {areas.map((a) => (
                  <option key={a.id} value={a.area}>
                    {a.area}
                  </option>
                ))}
              </select>
            </div>
            <div className="sm:col-span-2 flex gap-2 items-end">
              <div className="flex-1">
                <label htmlFor="nb-monto" className="block text-xs font-medium text-slate-600 mb-1">
                  Monto + Moneda
                </label>
                <div className="flex gap-1">
                  <input
                    id="nb-monto"
                    type="number"
                    step="0.01"
                    min="0"
                    value={newBudget.monto}
                    onChange={(e) => setNewBudget((p) => ({ ...p, monto: e.target.value }))}
                    className="w-full rounded-md border border-slate-300 px-2.5 py-1.5 text-xs font-mono-num"
                  />
                  <select
                    aria-label="Moneda de presupuesto"
                    value={newBudget.moneda}
                    onChange={(e) => setNewBudget((p) => ({ ...p, moneda: e.target.value as CurrencyCode }))}
                    className="rounded-md border border-slate-300 bg-white px-2 py-1.5 text-xs"
                  >
                    <option value="USD">US$</option>
                    <option value="PEN">S/</option>
                  </select>
                </div>
              </div>
              <button
                type="submit"
                className="inline-flex items-center gap-1 rounded-md bg-teal-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-teal-800 whitespace-nowrap shrink-0 h-[30px]"
              >
                <Plus className="h-3.5 w-3.5" />
                Guardar
              </button>
            </div>
          </form>

          <div className="overflow-x-auto max-h-96 border-t border-slate-200 pt-2">
            <table className="min-w-full text-xs">
              <thead className="sticky top-0 bg-slate-50">
                <tr className="border-b border-slate-200 text-left text-slate-500">
                  <th className="py-2 pr-3 font-medium">Campaña / Periodo</th>
                  <th className="py-2 px-3 font-medium">Sede</th>
                  <th className="py-2 px-3 font-medium">Gerencia</th>
                  <th className="py-2 px-3 font-medium">Área</th>
                  <th className="py-2 px-3 font-medium text-right">Presupuesto (US$)</th>
                  <th className="py-2 px-3 font-medium text-right">Equiv. (S/)</th>
                  <th className="py-2 pl-3 font-medium text-right">Acción</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {filteredEditorBudgets.map((b) => {
                  const usdAmount = typeof b.presupuestoUsd === 'number' ? b.presupuestoUsd : Number((b.presupuestoPen / tc).toFixed(2));
                  const penAmount = typeof b.presupuestoUsd === 'number' ? Number((b.presupuestoUsd * tc).toFixed(2)) : b.presupuestoPen;
                  return (
                    <tr key={b.id} className="hover:bg-slate-50">
                      <td className="py-2 pr-3 font-mono-num text-slate-700 whitespace-nowrap">
                        {isCampaignCode(b.periodo) ? `Campaña ${b.periodo}` : b.periodo}
                      </td>
                      <td className="py-2 px-3 text-slate-700">{b.sede === '*' ? 'TODAS' : b.sede}</td>
                      <td className="py-2 px-3 text-slate-600">{b.gerencia || '—'}</td>
                      <td className="py-2 px-3 font-medium text-slate-900">{b.area}</td>
                      <td className="py-2 px-3 text-right font-mono-num font-medium text-slate-900">
                        {editingBudgetId === b.id ? (
                          <input
                            type="number"
                            step="0.01"
                            value={editingBudgetVal}
                            onChange={(e) => setEditingBudgetVal(e.target.value)}
                            aria-label={`Editar presupuesto USD de ${b.area}`}
                            className="w-28 rounded border border-teal-600 px-2 py-0.5 text-right font-mono-num"
                          />
                        ) : (
                          formatUsd(usdAmount)
                        )}
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num text-slate-600">
                        {formatPen(penAmount)}
                      </td>
                      <td className="py-2 pl-3 text-right">
                        {editingBudgetId === b.id ? (
                          <button
                            type="button"
                            onClick={() => handleSaveInlineBudget(b.id)}
                            className="inline-flex items-center gap-1 font-medium text-teal-700 hover:text-teal-900"
                          >
                            <Save className="h-3.5 w-3.5" />
                            Guardar
                          </button>
                        ) : (
                          <button
                            type="button"
                            onClick={() => {
                              setEditingBudgetId(b.id);
                              setEditingBudgetVal(String(usdAmount));
                            }}
                            className="font-medium text-slate-600 hover:text-slate-900"
                          >
                            Editar
                          </button>
                        )}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
              <tfoot className="sticky bottom-0 bg-slate-50 border-t border-slate-200 font-semibold text-slate-900">
                <tr>
                  <td colSpan={4} className="py-2.5 pr-3">
                    Total general ({filteredEditorBudgets.length} áreas)
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num">{formatUsd(editorTotals.usd)}</td>
                  <td className="py-2.5 px-3 text-right font-mono-num text-slate-700">{formatPen(editorTotals.pen)}</td>
                  <td />
                </tr>
              </tfoot>
            </table>
          </div>
        </div>
      )}

      {/* Charts Row */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        <div className="rounded-lg border border-slate-200 bg-white p-5 lg:col-span-7">
          <div className="mb-4 flex flex-wrap items-center justify-between gap-2">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                Presupuesto vs. Consumido Real vs. Comprometido
              </h3>
              <p className="text-xs text-slate-500">
                Top 10 áreas con mayor presupuesto · Expresado en {displayCurrency === 'USD' ? 'Dólares (US$)' : 'Soles (PEN)'}
              </p>
            </div>
            <div className="flex items-center gap-1 rounded-md bg-slate-100 p-1">
              <button
                type="button"
                onClick={() => setChartScope('AREA')}
                className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                  chartScope === 'AREA'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Por Área
              </button>
              <button
                type="button"
                onClick={() => setChartScope('SEDE')}
                className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                  chartScope === 'SEDE'
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Por Sede
              </button>
            </div>
          </div>

          <div className="h-72 w-full">
            <ResponsiveContainer width="100%" height="100%">
              <BarChart data={chartData} margin={{ top: 8, right: 12, left: 24, bottom: 28 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                <XAxis
                  dataKey="name"
                  tick={{ fontSize: 10, fill: '#475569' }}
                  interval={0}
                  angle={-15}
                  textAnchor="end"
                  height={54}
                />
                <YAxis tick={{ fontSize: 11, fill: '#475569' }} tickFormatter={(v) => `${currencySymbol}${v}`} />
                <Tooltip
                  formatter={(value) =>
                    displayCurrency === 'USD' ? formatUsd(Number(value ?? 0)) : formatPen(Number(value ?? 0))
                  }
                />
                <Legend wrapperStyle={{ fontSize: 11 }} />
                <Bar dataKey="Presupuesto" fill="#0F2942" radius={[3, 3, 0, 0]} isAnimationActive={false} />
                <Bar dataKey="Consumido Real" fill="#0F766E" radius={[3, 3, 0, 0]} isAnimationActive={false} />
                <Bar dataKey="Comprometido" fill="#D97706" radius={[3, 3, 0, 0]} isAnimationActive={false} />
                <Bar dataKey="Saldo" fill="#94A3B8" radius={[3, 3, 0, 0]} isAnimationActive={false} />
              </BarChart>
            </ResponsiveContainer>
          </div>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-5 lg:col-span-5">
          <div className="mb-4">
            <h3 className="text-sm font-semibold text-slate-900">
              Evolución Mensual de Campaña (Abril → Marzo)
            </h3>
            <p className="text-xs text-slate-500">
              Ritmo mensual referencial (Ppto / 12) vs. Consumido Real y Proyectado
            </p>
          </div>
          <div className="h-72 w-full">
            <ResponsiveContainer width="100%" height="100%">
              {monthChartData.length > 1 ? (
                <LineChart data={monthChartData} margin={{ top: 8, right: 16, left: 12, bottom: 8 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                  <XAxis dataKey="label" tick={{ fontSize: 10, fill: '#475569' }} />
                  <YAxis tick={{ fontSize: 11, fill: '#475569' }} tickFormatter={(v) => `${currencySymbol}${v}`} />
                  <Tooltip
                    formatter={(value) =>
                      displayCurrency === 'USD' ? formatUsd(Number(value ?? 0)) : formatPen(Number(value ?? 0))
                    }
                  />
                  <Legend wrapperStyle={{ fontSize: 11 }} />
                  <Line type="monotone" dataKey="Presupuesto" name="Ppto Mensual Ref." stroke="#0F2942" strokeWidth={2} dot={false} isAnimationActive={false} />
                  <Line type="monotone" dataKey="Consumido Real" stroke="#0F766E" strokeWidth={2} isAnimationActive={false} />
                  <Line type="monotone" dataKey="Total Proyectado" stroke="#D97706" strokeWidth={2} strokeDasharray="4 4" isAnimationActive={false} />
                </LineChart>
              ) : (
                <BarChart data={monthChartData} margin={{ top: 8, right: 16, left: 12, bottom: 8 }} barCategoryGap="30%">
                  <CartesianGrid strokeDasharray="3 3" stroke="#e2e8f0" />
                  <XAxis dataKey="label" tick={{ fontSize: 11, fill: '#475569' }} />
                  <YAxis tick={{ fontSize: 11, fill: '#475569' }} tickFormatter={(v) => `${currencySymbol}${v}`} />
                  <Tooltip
                    formatter={(value) =>
                      displayCurrency === 'USD' ? formatUsd(Number(value ?? 0)) : formatPen(Number(value ?? 0))
                    }
                  />
                  <Legend wrapperStyle={{ fontSize: 11 }} />
                  <Bar dataKey="Presupuesto" name="Presupuesto" fill="#0F2942" radius={[4, 4, 0, 0]} maxBarSize={48} isAnimationActive={false} />
                  <Bar dataKey="Consumido Real" fill="#0F766E" radius={[4, 4, 0, 0]} maxBarSize={48} isAnimationActive={false} />
                  <Bar dataKey="Total Proyectado" fill="#D97706" radius={[4, 4, 0, 0]} maxBarSize={48} isAnimationActive={false} />
                </BarChart>
              )}
            </ResponsiveContainer>
          </div>
        </div>
      </div>

      {/* Top 10 Products Spend + Top 10 Price Variance */}
      <div className="grid grid-cols-1 gap-6 lg:grid-cols-2">
        <div className="rounded-lg border border-slate-200 bg-white p-5">
          <h3 className="text-sm font-semibold text-slate-900">Top 10 Productos con Mayor Gasto</h3>
          <p className="text-xs text-slate-500 mb-3">Valorizado con precio real OC cuando existe, o estimado</p>
          <div className="overflow-x-auto">
            <table className="min-w-full text-xs">
              <thead>
                <tr className="border-b border-slate-200 text-left text-slate-500">
                  <th className="py-2 pr-2 font-medium">Código</th>
                  <th className="py-2 px-2 font-medium">Producto</th>
                  <th className="py-2 px-2 font-medium text-right">Unid.</th>
                  <th className="py-2 pl-2 font-medium text-right">Gasto ({currencySymbol})</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {metrics.topProductosGasto.map((p) => (
                  <tr key={p.codigo} className="hover:bg-slate-50">
                    <td className="py-2 pr-2 font-mono-num text-slate-600">{p.codigo}</td>
                    <td className="py-2 px-2 text-slate-800 max-w-[240px] truncate" title={p.producto}>
                      {p.producto}
                    </td>
                    <td className="py-2 px-2 text-right font-mono-num text-slate-700">
                      {formatNumber(p.unidades)}
                    </td>
                    <td className="py-2 pl-2 text-right font-mono-num font-semibold text-slate-900">
                      {fmtMoney(p.montoTotalPen)}
                    </td>
                  </tr>
                ))}
                {metrics.topProductosGasto.length === 0 && (
                  <tr>
                    <td colSpan={4} className="py-6 text-center text-slate-500">
                      Sin líneas para el filtro seleccionado.
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white p-5">
          <h3 className="text-sm font-semibold text-slate-900">
            Top 10 Productos con Mayor Variación de Precio (OC vs. Presupuestado)
          </h3>
          <p className="text-xs text-slate-500 mb-3">
            Compara PRECIO_REAL_OC frente a PRECIO_PRESUPUESTADO
          </p>
          {metrics.topProductosVariacion.length === 0 ? (
            <div className="rounded-md border border-dashed border-slate-200 p-6 text-center">
              <p className="text-xs text-slate-600">
                Aún no se han conciliado Órdenes de Compra con precios reales.
              </p>
              <button
                type="button"
                onClick={() => setActiveModule('ordenes_compra')}
                className="mt-3 inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#173b5c]"
              >
                Ir a Carpeta de OC y Precios
                <ArrowRight className="h-3.5 w-3.5" />
              </button>
            </div>
          ) : (
            <div className="overflow-x-auto">
              <table className="min-w-full text-xs">
                <thead>
                  <tr className="border-b border-slate-200 text-left text-slate-500">
                    <th className="py-2 pr-2 font-medium">Producto</th>
                    <th className="py-2 px-2 font-medium text-right">Presup.</th>
                    <th className="py-2 px-2 font-medium text-right">Real OC</th>
                    <th className="py-2 px-2 font-medium text-right">Var. %</th>
                    <th className="py-2 pl-2 font-medium text-right">Impacto</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {metrics.topProductosVariacion.map((v) => (
                    <tr key={v.codigo} className="hover:bg-slate-50">
                      <td className="py-2 pr-2 text-slate-800 max-w-[200px] truncate" title={v.producto}>
                        <span className="font-mono-num text-[11px] text-slate-500 block">{v.codigo}</span>
                        {v.producto}
                      </td>
                      <td className="py-2 px-2 text-right font-mono-num text-slate-600">
                        {fmtMoney(v.precioPresupuestadoPen)}
                      </td>
                      <td className="py-2 px-2 text-right font-mono-num font-medium text-slate-900">
                        {fmtMoney(v.precioRealOcPen)}
                      </td>
                      <td
                        className={`py-2 px-2 text-right font-mono-num font-semibold ${
                          v.variacionPct > 0 ? 'text-red-700' : 'text-emerald-700'
                        }`}
                      >
                        {v.variacionPct > 0 ? '+' : ''}
                        {v.variacionPct.toFixed(1)}%
                      </td>
                      <td
                        className={`py-2 pl-2 text-right font-mono-num font-semibold ${
                          v.impactoTotalPen > 0 ? 'text-red-700' : 'text-emerald-700'
                        }`}
                      >
                        {v.impactoTotalPen > 0 ? '+' : ''}
                        {fmtMoney(v.impactoTotalPen)}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
        </div>
      </div>

      {/* Executive Summary Table */}
      <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
        <div className="border-b border-slate-200 px-5 py-3.5 flex items-center justify-between">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              Tabla Resumen Gerencial por Área ({CROP_LABELS[activeCrop]})
            </h3>
            <p className="text-xs text-slate-500">
              Semáforo de ejecución: Verde &lt;80% · Ámbar 80%–95% · Rojo &gt;95% o sobregiro · Montos en {displayCurrency === 'USD' ? 'US$' : 'S/'}
            </p>
          </div>
          <span className="text-xs text-slate-500 tabular-nums">{metrics.byArea.length} áreas</span>
        </div>
        <div className="overflow-x-auto max-h-[520px]">
          <table className="min-w-full text-xs">
            <thead className="bg-slate-50 sticky top-0 z-10">
              <tr className="border-b border-slate-200 text-left text-slate-600">
                <th className="py-2.5 pl-5 pr-3 font-semibold">Sede</th>
                <th className="py-2.5 px-3 font-semibold">Gerencia</th>
                <th className="py-2.5 px-3 font-semibold">Área</th>
                <th className="py-2.5 px-3 font-semibold text-right">Presupuesto ({currencySymbol})</th>
                <th className="py-2.5 px-3 font-semibold text-right">Consumido Real</th>
                <th className="py-2.5 px-3 font-semibold text-right">Comprometido</th>
                <th className="py-2.5 px-3 font-semibold text-right">Total Proyectado</th>
                <th className="py-2.5 px-3 font-semibold text-right">Saldo Proyectado</th>
                <th className="py-2.5 px-3 font-semibold text-right">Var. Precio</th>
                <th className="py-2.5 pl-3 pr-5 font-semibold text-right">Ejecución</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {metrics.byArea.map((row) => (
                <tr key={row.key} className="hover:bg-slate-50">
                  <td className="py-2.5 pl-5 pr-3 font-medium text-slate-800 whitespace-nowrap">{row.sede}</td>
                  <td className="py-2.5 px-3 text-slate-600 whitespace-nowrap">{row.gerencia || '—'}</td>
                  <td className="py-2.5 px-3 font-medium text-slate-900">{row.area}</td>
                  <td className="py-2.5 px-3 text-right font-mono-num text-slate-800">
                    {fmtMoney(row.presupuestoPen, row.presupuestoUsd)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num text-teal-800">
                    {fmtMoney(row.consumidoRealPen)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num text-amber-800">
                    {fmtMoney(row.comprometidoPen)}
                  </td>
                  <td className="py-2.5 px-3 text-right font-mono-num font-semibold text-slate-900">
                    {fmtMoney(row.totalProyectadoPen)}
                  </td>
                  <td
                    className={`py-2.5 px-3 text-right font-mono-num font-semibold ${
                      row.saldoProyectadoPen < 0 ? 'text-red-700' : 'text-emerald-700'
                    }`}
                  >
                    {fmtMoney(row.saldoProyectadoPen)}
                  </td>
                  <td
                    className={`py-2.5 px-3 text-right font-mono-num ${
                      row.variacionPrecioPen > 0
                        ? 'text-red-700'
                        : row.variacionPrecioPen < 0
                          ? 'text-emerald-700'
                          : 'text-slate-500'
                    }`}
                  >
                    {row.variacionPrecioPen > 0 ? '+' : ''}
                    {fmtMoney(row.variacionPrecioPen)}
                  </td>
                  <td className="py-2.5 pl-3 pr-5 text-right">
                    <SemaphoreLabel status={row.semaforo} pct={row.ejecucionPct} />
                  </td>
                </tr>
              ))}
            </tbody>
            <tfoot className="sticky bottom-0 bg-slate-50 border-t border-slate-200 font-semibold text-slate-900">
              <tr>
                <td colSpan={3} className="py-2.5 pl-5 pr-3">
                  Total general ({metrics.byArea.length} áreas)
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {fmtMoney(metrics.presupuestoTotalPen, metrics.presupuestoTotalUsd)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num text-teal-800">
                  {fmtMoney(metrics.consumidoRealPen)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num text-amber-800">
                  {fmtMoney(metrics.comprometidoPen)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {fmtMoney(metrics.totalProyectadoPen)}
                </td>
                <td
                  className={`py-2.5 px-3 text-right font-mono-num ${
                    metrics.saldoProyectadoPen < 0 ? 'text-red-700' : 'text-emerald-700'
                  }`}
                >
                  {fmtMoney(metrics.saldoProyectadoPen)}
                </td>
                <td className="py-2.5 px-3 text-right font-mono-num">
                  {metrics.impactoVariacionPen > 0 ? '+' : ''}
                  {fmtMoney(metrics.impactoVariacionPen)}
                </td>
                <td className="py-2.5 pl-3 pr-5 text-right">
                  <SemaphoreLabel status={metrics.semaforo} pct={metrics.ejecucionPct} />
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </div>
  );
};
