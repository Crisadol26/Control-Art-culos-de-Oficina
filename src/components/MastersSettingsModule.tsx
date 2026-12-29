import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  ClipboardPaste,
  FileSpreadsheet,
  Plus,
  RefreshCw,
  RotateCcw,
  Search,
  Trash2,
  Upload,
  X,
} from 'lucide-react';
import { useAppStore } from '../context/AppStore';
import {
  BulkProductCandidate,
  classifyProductFamily,
  formatDatePe,
  formatPen,
  formatUnitPricePen,
  normalizeCodeString,
  parseBulkProductsText,
} from '../core/calculations';
import {
  AreaMaster,
  CatalogProduct,
  CROP_LABELS,
  CropId,
  CurrencyCode,
  NisiraEquivalence,
  OcPriceRule,
  PRODUCT_FAMILY_LABELS,
} from '../core/types';
import { parseBulkCatalogFile } from '../services/fileParsers';
import { ConfirmModal, SectionHeader } from './ui/CommonUi';

type MasterSubTab = 'CATALOGO' | 'AREAS' | 'EQUIVALENCIAS' | 'CONFIGURACION';

export const MastersSettingsModule: React.FC = () => {
  const {
    activeCrop,
    catalog,
    areas,
    equivalences,
    auditLogs,
    settings,
    setCatalog,
    bulkMergeCatalog,
    setAreas,
    setEquivalences,
    updateSettings,
    resetDemoSeed,
    notify,
  } = useAppStore();

  const otherCrop: CropId = activeCrop === 'UVA' ? 'ARANDANOS' : 'UVA';

  const [subTab, setSubTab] = useState<MasterSubTab>('CATALOGO');
  const [search, setSearch] = useState('');
  const [onlyPendingCatalog, setOnlyPendingCatalog] = useState(false);
  const [onlyPendingAreas, setOnlyPendingAreas] = useState(false);
  const [confirmResetOpen, setConfirmResetOpen] = useState(false);

  // Bulk product import state
  const [bulkOpen, setBulkOpen] = useState(false);
  const [bulkMode, setBulkMode] = useState<'PASTE' | 'FILE'>('PASTE');
  const [bulkRawText, setBulkRawText] = useState('');
  const [bulkFileName, setBulkFileName] = useState('');
  const [bulkFileCandidates, setBulkFileCandidates] = useState<BulkProductCandidate[]>([]);
  const [bulkDefaultCurrency, setBulkDefaultCurrency] = useState<CurrencyCode>(settings.precioMexDefaultCurrency);
  const [bulkUpdateExisting, setBulkUpdateExisting] = useState(true);
  const [bulkSyncOtherCrop, setBulkSyncOtherCrop] = useState(true);
  const [bulkImporting, setBulkImporting] = useState(false);
  const bulkFileInputRef = useRef<HTMLInputElement | null>(null);

  // New Product form
  const [newProd, setNewProd] = useState({
    idProducto: '',
    dscProducto: '',
    idMedida: 'UND',
    precioMex: '1.00',
    precioMexCurrency: settings.precioMexDefaultCurrency as CurrencyCode,
  });

  // New Area form
  const [newArea, setNewArea] = useState({ area: '', gerencia: settings.gerenciasCustom[0] ?? 'GAF' });

  // New Equivalence form
  const [newEq, setNewEq] = useState<Omit<NisiraEquivalence, 'id'>>({
    sede: settings.sedesCustom[0] ?? 'PACKING',
    area: '*',
    codConsumidorRq: activeCrop === 'ARANDANOS' ? 'ADMIN_CP' : 'ADMIN_PL',
    actividadRq: '502',
    codConsumidorCompra: activeCrop === 'ARANDANOS' ? 'ADMIN_CP' : 'ADMIN_PL',
    partidaPresupuestal: '2026270000000097',
    codActividadCompra: '502',
    codLabor: '',
    codProyecto: '',
    observacionesCompra: 'NO',
  });

  useEffect(() => {
    setNewEq((prev) => ({
      ...prev,
      sede: settings.sedesCustom.includes(prev.sede) ? prev.sede : (settings.sedesCustom[0] ?? 'PACKING'),
      area: prev.area === '*' || areas.some((a) => a.area === prev.area) ? prev.area : '*',
      codConsumidorRq: activeCrop === 'ARANDANOS' ? 'ADMIN_CP' : 'ADMIN_PL',
      codConsumidorCompra: activeCrop === 'ARANDANOS' ? 'ADMIN_CP' : 'ADMIN_PL',
    }));
  }, [activeCrop, areas, settings.sedesCustom]);

  // New custom Sede/Gerencia
  const [newSedeText, setNewSedeText] = useState('');
  const [newGerenciaText, setNewGerenciaText] = useState('');

  const pendingCatalogCount = useMemo(
    () => catalog.filter((c) => c.pendienteRevisionCatalogo).length,
    [catalog]
  );

  const pendingAreasCount = useMemo(() => areas.filter((a) => !a.resuelto).length, [areas]);

  const existingCatalogCodes = useMemo(
    () => new Set(catalog.map((c) => normalizeCodeString(c.idProducto))),
    [catalog]
  );

  const bulkCandidates = useMemo(() => {
    if (bulkMode === 'FILE') return bulkFileCandidates;
    if (!bulkRawText.trim()) return [];
    return parseBulkProductsText({
      rawText: bulkRawText,
      defaultCurrency: bulkDefaultCurrency,
      exchangeRate: settings.tipoCambioUsdPen,
    });
  }, [bulkMode, bulkFileCandidates, bulkRawText, bulkDefaultCurrency, settings.tipoCambioUsdPen]);

  const bulkStats = useMemo(() => {
    let valid = 0;
    let newCount = 0;
    let existingCount = 0;
    let errorCount = 0;
    for (const c of bulkCandidates) {
      if (c.error) {
        errorCount++;
      } else {
        valid++;
        if (existingCatalogCodes.has(c.idProducto)) existingCount++;
        else newCount++;
      }
    }
    return { valid, newCount, existingCount, errorCount };
  }, [bulkCandidates, existingCatalogCodes]);

  const handleBulkFileChange = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = await parseBulkCatalogFile(file, bulkDefaultCurrency, settings.tipoCambioUsdPen);
      setBulkFileName(file.name);
      setBulkFileCandidates(parsed);
      if (parsed.length === 0) {
        notify('El archivo no contiene filas de productos reconocibles.', 'warning');
      } else {
        notify(`Se leyeron ${parsed.length} fila(s) desde ${file.name}. Revisa la vista previa antes de importar.`, 'info');
      }
    } catch (err) {
      notify(err instanceof Error ? err.message : 'No se pudo leer el archivo seleccionado.', 'error');
    } finally {
      e.target.value = '';
    }
  };

  const handleExecuteBulkImport = async () => {
    if (bulkStats.valid === 0) {
      notify('No hay productos válidos para importar.', 'warning');
      return;
    }
    setBulkImporting(true);
    try {
      const res = await bulkMergeCatalog({
        candidates: bulkCandidates,
        updateExisting: bulkUpdateExisting,
        syncOtherCrop: bulkSyncOtherCrop,
      });
      setBulkRawText('');
      setBulkFileName('');
      setBulkFileCandidates([]);
      setBulkOpen(false);
      const syncMsg = bulkSyncOtherCrop ? ` (sincronizado también con ${CROP_LABELS[otherCrop]})` : '';
      notify(
        `Carga masiva completada: ${res.addedCount} nuevo(s), ${res.updatedCount} actualizado(s), ${res.skippedCount} omitido(s)${syncMsg}.`,
        'success'
      );
    } finally {
      setBulkImporting(false);
    }
  };

  const filteredCatalog = useMemo(() => {
    const q = search.trim().toLowerCase();
    return catalog.filter((c) => {
      if (onlyPendingCatalog && !c.pendienteRevisionCatalogo) return false;
      if (q && !`${c.idProducto} ${c.dscProducto} ${c.idMedida}`.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [catalog, search, onlyPendingCatalog]);

  const filteredAreas = useMemo(() => {
    const q = search.trim().toLowerCase();
    return areas.filter((a) => {
      if (onlyPendingAreas && a.resuelto) return false;
      if (q && !`${a.area} ${a.gerencia} ${a.revisionFlag ?? ''}`.toLowerCase().includes(q)) return false;
      return true;
    });
  }, [areas, search, onlyPendingAreas]);

  const handleAddProduct = async (e: React.FormEvent) => {
    e.preventDefault();
    const id = normalizeCodeString(newProd.idProducto);
    const desc = newProd.dscProducto.trim().toUpperCase();
    const precioMex = Number(newProd.precioMex);
    if (!id || !desc || !Number.isFinite(precioMex) || precioMex < 0) {
      notify('Completa código de 12 dígitos, descripción y precio válido.', 'warning');
      return;
    }
    if (catalog.some((c) => c.idProducto === id)) {
      notify(`El código ${id} ya existe en el catálogo.`, 'warning');
      return;
    }
    const precioPen =
      newProd.precioMexCurrency === 'USD'
        ? Number((precioMex * settings.tipoCambioUsdPen).toFixed(4))
        : Number(precioMex.toFixed(4));
    const created: CatalogProduct = {
      idProducto: id,
      dscProducto: desc,
      idMedida: newProd.idMedida.trim().toUpperCase() || 'UND',
      precioMex: Number(precioMex.toFixed(4)),
      precioMexCurrency: newProd.precioMexCurrency,
      precioPresupuestadoPen: precioPen,
      familia: classifyProductFamily(id),
      activo: true,
      pendienteRevisionCatalogo: false,
      origenCatalogo: 'MAESTRO',
    };
    await setCatalog([created, ...catalog], `Alta de producto ${id}`);
    setNewProd({ idProducto: '', dscProducto: '', idMedida: 'UND', precioMex: '1.00', precioMexCurrency: settings.precioMexDefaultCurrency });
    notify(`Producto ${id} agregado al catálogo.`, 'success');
  };

  const handleApproveCatalogProduct = async (idProducto: string) => {
    await setCatalog(
      catalog.map((c) =>
        c.idProducto === idProducto
          ? { ...c, pendienteRevisionCatalogo: false, origenCatalogo: 'MAESTRO' }
          : c
      ),
      `Aprobación en catálogo del producto ${idProducto}`
    );
    notify(`Producto ${idProducto} aprobado en el catálogo maestro.`, 'success');
  };

  const handleApproveAllPendingCatalog = async () => {
    const count = catalog.filter((c) => c.pendienteRevisionCatalogo).length;
    if (count === 0) return;
    await setCatalog(
      catalog.map((c) =>
        c.pendienteRevisionCatalogo
          ? { ...c, pendienteRevisionCatalogo: false, origenCatalogo: 'MAESTRO' }
          : c
      ),
      `Aprobación masiva de ${count} producto(s) OC en catálogo`
    );
    setOnlyPendingCatalog(false);
    notify(`${count} producto(s) aprobados e incorporados oficialmente al catálogo.`, 'success');
  };

  const handleRecalcCatalogPenFromMex = async () => {
    const tc = settings.tipoCambioUsdPen > 0 ? settings.tipoCambioUsdPen : 3.75;
    const next = catalog.map((p) => ({
      ...p,
      precioPresupuestadoPen:
        p.precioMexCurrency === 'USD'
          ? Number((p.precioMex * tc).toFixed(4))
          : Number(p.precioMex.toFixed(4)),
    }));
    await setCatalog(next, `Recálculo de precios presupuestados PEN con TC ${tc.toFixed(2)}`);
    notify(`Precios presupuestados en S/ recalculados para ${next.length} productos (TC: ${tc.toFixed(2)}).`, 'success');
  };

  const handleAddArea = async (e: React.FormEvent) => {
    e.preventDefault();
    const clean = newArea.area.trim().toUpperCase();
    if (!clean) {
      notify('Ingresa el nombre del área.', 'warning');
      return;
    }
    if (areas.some((a) => a.area.toUpperCase() === clean)) {
      notify('Esa área ya existe.', 'warning');
      return;
    }
    const created: AreaMaster = {
      id: `area-${Date.now()}`,
      area: clean,
      gerencia: newArea.gerencia,
      resuelto: Boolean(newArea.gerencia),
      sinGerencia: !newArea.gerencia || undefined,
    };
    await setAreas([...areas, created].sort((a, b) => a.area.localeCompare(b.area)), `Alta de área ${clean}`);
    setNewArea({ area: '', gerencia: settings.gerenciasCustom[0] ?? 'GAF' });
    notify(`Área "${clean}" agregada.`, 'success');
  };

  const handleAddEquivalence = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!newEq.sede || !newEq.area) {
      notify('Selecciona Sede y Área.', 'warning');
      return;
    }
    const created: NisiraEquivalence = {
      ...newEq,
      id: `eq-${Date.now()}`,
      partidaPresupuestal: normalizeCodeString(newEq.partidaPresupuestal),
    };
    await setEquivalences([created, ...equivalences], `Alta equivalencia NISIRA ${newEq.sede} - ${newEq.area}`);
    notify('Equivalencia NISIRA guardada.', 'success');
  };

  return (
    <div className="space-y-6">
      <SectionHeader
        title={`Maestros y Configuración — ${CROP_LABELS[activeCrop]}`}
        subtitle={`Administra el catálogo maestro de productos (individual o carga masiva), áreas y gerencias oficiales de ${CROP_LABELS[activeCrop]}, equivalencias NISIRA y parámetros de moneda e IGV.`}
      />

      {/* Sub-navigation */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-1 rounded-md bg-slate-100 p-1">
          <button
            type="button"
            onClick={() => {
              setSubTab('CATALOGO');
              setSearch('');
            }}
            className={`rounded px-3 py-1.5 text-xs font-semibold whitespace-nowrap ${
              subTab === 'CATALOGO' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
            }`}
          >
            Catálogo ({catalog.length}
            {pendingCatalogCount > 0 ? ` · ${pendingCatalogCount} por revisar` : ''})
          </button>
          <button
            type="button"
            onClick={() => {
              setSubTab('AREAS');
              setSearch('');
            }}
            className={`rounded px-3 py-1.5 text-xs font-semibold whitespace-nowrap ${
              subTab === 'AREAS' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
            }`}
          >
            Áreas y Gerencias ({areas.length}
            {pendingAreasCount > 0 ? ` · ${pendingAreasCount} por revisar` : ''})
          </button>
          <button
            type="button"
            onClick={() => {
              setSubTab('EQUIVALENCIAS');
              setSearch('');
            }}
            className={`rounded px-3 py-1.5 text-xs font-semibold whitespace-nowrap ${
              subTab === 'EQUIVALENCIAS' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
            }`}
          >
            Equivalencias NISIRA ({equivalences.length})
          </button>
          <button
            type="button"
            onClick={() => setSubTab('CONFIGURACION')}
            className={`rounded px-3 py-1.5 text-xs font-semibold whitespace-nowrap ${
              subTab === 'CONFIGURACION' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
            }`}
          >
            Parámetros y Auditoría
          </button>
        </div>

        {(subTab === 'CATALOGO' || subTab === 'AREAS') && (
          <div className="relative">
            <Search className="pointer-events-none absolute left-2.5 top-2 h-3.5 w-3.5 text-slate-400" />
            <input
              type="text"
              value={search}
              onChange={(e) => setSearch(e.target.value)}
              placeholder={subTab === 'CATALOGO' ? 'Buscar código o descripción...' : 'Buscar área o gerencia...'}
              className="w-64 rounded-md border border-slate-300 bg-white pl-8 pr-3 py-1.5 text-xs"
            />
          </div>
        )}
      </div>

      {/* TAB 1: CATALOGO */}
      {subTab === 'CATALOGO' && (
        <div className="space-y-4">
          <div className="rounded-lg border border-slate-200 bg-white p-4 space-y-3">
            <div className="flex flex-wrap items-center justify-between gap-2">
              <h3 className="text-xs font-semibold text-slate-800">
                Agregar producto al catálogo maestro (código 12 dígitos tratado como texto)
              </h3>
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  data-testid="toggle-bulk-catalog-btn"
                  onClick={() => setBulkOpen((v) => !v)}
                  className={`inline-flex items-center gap-1.5 rounded-md px-3 py-1.5 text-xs font-medium whitespace-nowrap transition-colors ${
                    bulkOpen
                      ? 'border border-slate-300 bg-slate-100 text-slate-800 hover:bg-slate-200'
                      : 'bg-[#0F2942] text-white hover:bg-[#173b5c]'
                  }`}
                >
                  {bulkOpen ? <X className="h-3.5 w-3.5" /> : <FileSpreadsheet className="h-3.5 w-3.5" />}
                  {bulkOpen ? 'Cerrar carga masiva' : 'Carga masiva de productos'}
                </button>
                <button
                  type="button"
                  onClick={handleRecalcCatalogPenFromMex}
                  className="inline-flex items-center gap-1.5 rounded-md bg-teal-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-teal-800 whitespace-nowrap"
                >
                  <RefreshCw className="h-3.5 w-3.5" />
                  Recalcular precios presupuestados en S/ (TC {settings.tipoCambioUsdPen.toFixed(2)})
                </button>
              </div>
            </div>
            <form onSubmit={handleAddProduct} className="grid grid-cols-1 gap-2.5 sm:grid-cols-6 items-end">
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">IDPRODUCTO (12 díg.)</label>
                <input
                  type="text"
                  value={newProd.idProducto}
                  onChange={(e) => setNewProd((p) => ({ ...p, idProducto: e.target.value }))}
                  placeholder="252404100999"
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs font-mono-num"
                />
              </div>
              <div className="sm:col-span-2">
                <label className="block text-[11px] font-medium text-slate-600 mb-1">DSC_PRODUCTO</label>
                <input
                  type="text"
                  value={newProd.dscProducto}
                  onChange={(e) => setNewProd((p) => ({ ...p, dscProducto: e.target.value }))}
                  placeholder="DESCRIPCION DEL PRODUCTO"
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">U.M.</label>
                <input
                  type="text"
                  value={newProd.idMedida}
                  onChange={(e) => setNewProd((p) => ({ ...p, idMedida: e.target.value }))}
                  className="w-full rounded border border-slate-300 px-2.5 py-1.5 text-xs"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">PRECIOMEX + Moneda</label>
                <div className="flex gap-1">
                  <input
                    type="number"
                    step="0.0001"
                    min="0"
                    value={newProd.precioMex}
                    onChange={(e) => setNewProd((p) => ({ ...p, precioMex: e.target.value }))}
                    className="w-20 rounded border border-slate-300 px-2 py-1.5 text-xs font-mono-num"
                  />
                  <select
                    value={newProd.precioMexCurrency}
                    onChange={(e) =>
                      setNewProd((p) => ({ ...p, precioMexCurrency: e.target.value as CurrencyCode }))
                    }
                    className="rounded border border-slate-300 bg-white px-1.5 py-1.5 text-xs"
                  >
                    <option value="USD">USD</option>
                    <option value="PEN">PEN</option>
                  </select>
                </div>
              </div>
              <button
                type="submit"
                className="inline-flex items-center justify-center gap-1 rounded-md bg-[#0F2942] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#173b5c] h-[30px]"
              >
                <Plus className="h-3.5 w-3.5" />
                Agregar
              </button>
            </form>
          </div>

          {/* Bulk product importer panel */}
          {bulkOpen && (
            <div
              data-testid="bulk-catalog-panel"
              className="rounded-lg border border-slate-300 bg-white p-4 space-y-4"
            >
              <div className="flex flex-wrap items-start justify-between gap-3 border-b border-slate-100 pb-3">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900">
                    Carga masiva de productos al catálogo ({CROP_LABELS[activeCrop]})
                  </h3>
                  <p className="text-xs text-slate-500 mt-0.5">
                    Pega tus filas directamente desde Excel (separadas por tabulador, punto y coma o coma) o sube un
                    archivo <span className="font-mono-num">.xlsx / .xls / .csv</span>. Orden de columnas:{' '}
                    <span className="font-mono-num text-slate-700">
                      IDPRODUCTO | DSC_PRODUCTO | U.M. | PRECIOMEX | MONEDA (opcional)
                    </span>
                  </p>
                </div>
                <div className="inline-flex rounded-md bg-slate-100 p-1">
                  <button
                    type="button"
                    onClick={() => setBulkMode('PASTE')}
                    className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1 text-xs font-semibold whitespace-nowrap ${
                      bulkMode === 'PASTE' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
                    }`}
                  >
                    <ClipboardPaste className="h-3.5 w-3.5" />
                    Pegar desde Excel / CSV
                  </button>
                  <button
                    type="button"
                    onClick={() => setBulkMode('FILE')}
                    className={`inline-flex items-center gap-1.5 rounded px-2.5 py-1 text-xs font-semibold whitespace-nowrap ${
                      bulkMode === 'FILE' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600'
                    }`}
                  >
                    <Upload className="h-3.5 w-3.5" />
                    Subir archivo (.xlsx / .csv)
                  </button>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-4 text-xs">
                <div className="flex items-center gap-2">
                  <label htmlFor="bulk-currency-select" className="font-medium text-slate-700 whitespace-nowrap">
                    Moneda por defecto:
                  </label>
                  <select
                    id="bulk-currency-select"
                    value={bulkDefaultCurrency}
                    onChange={(e) => setBulkDefaultCurrency(e.target.value as CurrencyCode)}
                    className="rounded border border-slate-300 bg-white px-2 py-1 text-xs"
                  >
                    <option value="USD">USD ($)</option>
                    <option value="PEN">PEN (S/)</option>
                  </select>
                </div>

                <label className="inline-flex items-center gap-2 text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={bulkUpdateExisting}
                    onChange={(e) => setBulkUpdateExisting(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  Actualizar si el código ya existe
                </label>

                <label className="inline-flex items-center gap-2 text-slate-700 cursor-pointer">
                  <input
                    type="checkbox"
                    data-testid="bulk-sync-other-crop"
                    checked={bulkSyncOtherCrop}
                    onChange={(e) => setBulkSyncOtherCrop(e.target.checked)}
                    className="rounded border-slate-300"
                  />
                  Aplicar también a {CROP_LABELS[otherCrop]}
                </label>
              </div>

              {bulkMode === 'PASTE' ? (
                <div className="space-y-1.5">
                  <textarea
                    data-testid="bulk-catalog-textarea"
                    rows={6}
                    value={bulkRawText}
                    onChange={(e) => setBulkRawText(e.target.value)}
                    placeholder={`IDPRODUCTO\tDSC_PRODUCTO\tIDMEDIDA\tPRECIOMEX\tMONEDA\n252404100901\tFOLDER MANILA A4 AMARILLO\tUND\t0.15\tUSD\n252404100902\tGRAPAS 26/6 CAJA X 5000\tCAJ\t4.80\tPEN`}
                    className="w-full rounded-md border border-slate-300 bg-slate-50/50 p-3 font-mono-num text-xs text-slate-900 focus:border-teal-600 focus:bg-white focus:outline-none"
                  />
                  <div className="flex items-center justify-between text-[11px] text-slate-500">
                    <span>Los códigos de 12 dígitos se conservan como texto y las U.M. se limpian automáticamente con TRIM().</span>
                    {bulkRawText && (
                      <button
                        type="button"
                        onClick={() => setBulkRawText('')}
                        className="font-medium text-slate-600 hover:text-slate-900"
                      >
                        Limpiar texto
                      </button>
                    )}
                  </div>
                </div>
              ) : (
                <div className="rounded-md border border-dashed border-slate-300 bg-slate-50 p-5 text-center space-y-2">
                  <input
                    ref={bulkFileInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    onChange={handleBulkFileChange}
                    className="hidden"
                  />
                  <p className="text-xs text-slate-700">
                    {bulkFileName ? (
                      <>
                        Archivo cargado: <strong className="text-slate-900">{bulkFileName}</strong> (
                        {bulkFileCandidates.length} filas)
                      </>
                    ) : (
                      'Selecciona un archivo Excel (.xlsx / .xls) o CSV con columnas IDPRODUCTO, DSC_PRODUCTO, IDMEDIDA y PRECIOMEX.'
                    )}
                  </p>
                  <button
                    type="button"
                    onClick={() => bulkFileInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-1.5 text-xs font-medium text-slate-800 hover:bg-slate-100"
                  >
                    <Upload className="h-3.5 w-3.5" />
                    {bulkFileName ? 'Cambiar archivo' : 'Seleccionar archivo Excel / CSV'}
                  </button>
                </div>
              )}

              {bulkCandidates.length > 0 && (
                <div className="space-y-3">
                  <div className="flex flex-wrap items-center justify-between gap-2 rounded-md border border-slate-200 bg-slate-50 px-3 py-2 text-xs">
                    <div className="flex flex-wrap items-center gap-4">
                      <span className="font-medium text-slate-700">
                        Válidos: <strong className="font-mono-num text-slate-900">{bulkStats.valid}</strong>
                      </span>
                      <span className="text-emerald-700">
                        Nuevos: <strong className="font-mono-num">{bulkStats.newCount}</strong>
                      </span>
                      <span className="text-slate-700">
                        Existentes:{' '}
                        <strong className="font-mono-num">{bulkStats.existingCount}</strong> (
                        {bulkUpdateExisting ? 'se actualizarán' : 'se omitirán'})
                      </span>
                      {bulkStats.errorCount > 0 && (
                        <span className="text-red-700 font-medium">
                          Con error: <strong className="font-mono-num">{bulkStats.errorCount}</strong>
                        </span>
                      )}
                    </div>
                    <button
                      type="button"
                      data-testid="bulk-catalog-submit-btn"
                      disabled={bulkStats.valid === 0 || bulkImporting}
                      onClick={handleExecuteBulkImport}
                      className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-[#173b5c] disabled:opacity-50 whitespace-nowrap"
                    >
                      <Plus className="h-3.5 w-3.5" />
                      {bulkImporting
                        ? 'Importando...'
                        : `Importar ${bulkStats.valid} producto(s) al catálogo`}
                    </button>
                  </div>

                  <div className="overflow-x-auto max-h-60 rounded border border-slate-200">
                    <table className="min-w-full text-xs">
                      <thead className="bg-slate-50 sticky top-0 border-b border-slate-200 text-left text-slate-600">
                        <tr>
                          <th className="py-2 pl-3 pr-2 font-semibold">Fila</th>
                          <th className="py-2 px-2 font-semibold">IDPRODUCTO</th>
                          <th className="py-2 px-2 font-semibold">DSC_PRODUCTO</th>
                          <th className="py-2 px-2 font-semibold">U.M.</th>
                          <th className="py-2 px-2 font-semibold text-right">PRECIOMEX</th>
                          <th className="py-2 px-2 font-semibold text-right">Presup. (S/)</th>
                          <th className="py-2 pl-2 pr-3 font-semibold text-right">Acción</th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {bulkCandidates.slice(0, 50).map((c) => {
                          const exists = existingCatalogCodes.has(c.idProducto);
                          return (
                            <tr key={`${c.rowNum}-${c.idProducto}`} className={c.error ? 'bg-red-50/60' : ''}>
                              <td className="py-1.5 pl-3 pr-2 font-mono-num text-slate-400">{c.rowNum}</td>
                              <td className="py-1.5 px-2 font-mono-num text-slate-800">{c.idProducto || '—'}</td>
                              <td className="py-1.5 px-2 text-slate-900">{c.dscProducto || '—'}</td>
                              <td className="py-1.5 px-2 text-slate-600">{c.idMedida}</td>
                              <td className="py-1.5 px-2 text-right font-mono-num text-slate-700">
                                {c.precioMex.toFixed(2)} {c.precioMexCurrency}
                              </td>
                              <td className="py-1.5 px-2 text-right font-mono-num text-slate-900">
                                {formatPen(c.precioPresupuestadoPen)}
                              </td>
                              <td className="py-1.5 pl-2 pr-3 text-right whitespace-nowrap">
                                {c.error ? (
                                  <span className="text-red-700 font-medium">{c.error}</span>
                                ) : exists ? (
                                  <span className={bulkUpdateExisting ? 'text-amber-700 font-medium' : 'text-slate-500'}>
                                    {bulkUpdateExisting ? 'Actualizar' : 'Omitir'}
                                  </span>
                                ) : (
                                  <span className="text-emerald-700 font-medium">Nuevo</span>
                                )}
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                    {bulkCandidates.length > 50 && (
                      <div className="border-t border-slate-100 bg-slate-50 px-3 py-1.5 text-[11px] text-slate-500">
                        Mostrando las primeras 50 filas de {bulkCandidates.length} leídas. Se importarán todas las
                        filas válidas.
                      </div>
                    )}
                  </div>
                </div>
              )}
            </div>
          )}

          {pendingCatalogCount > 0 && (
            <div
              data-testid="catalog-pending-review-bar"
              className="flex flex-wrap items-center justify-between gap-3 rounded-lg border border-amber-300 bg-amber-50/70 px-4 py-3 text-xs text-amber-950"
            >
              <div className="flex flex-wrap items-center gap-3">
                <span className="inline-flex items-center gap-1.5 font-semibold text-amber-900">
                  <AlertTriangle className="h-4 w-4 text-amber-700 shrink-0" />
                  {pendingCatalogCount} producto(s) creados desde OC como &ldquo;Pendiente de revisar en catálogo&rdquo;
                </span>
                <label className="inline-flex items-center gap-1.5 text-amber-900 cursor-pointer">
                  <input
                    type="checkbox"
                    data-testid="filter-pending-catalog"
                    checked={onlyPendingCatalog}
                    onChange={(e) => setOnlyPendingCatalog(e.target.checked)}
                    className="rounded border-amber-400"
                  />
                  Mostrar solo pendientes de revisar ({pendingCatalogCount})
                </label>
              </div>
              <button
                type="button"
                onClick={handleApproveAllPendingCatalog}
                className="inline-flex items-center gap-1 rounded-md bg-teal-700 px-3 py-1.5 text-[11px] font-semibold text-white hover:bg-teal-800 whitespace-nowrap"
              >
                <CheckCircle2 className="h-3.5 w-3.5" />
                Aprobar todos en catálogo
              </button>
            </div>
          )}

          <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
            <div className="overflow-x-auto max-h-[520px]">
              <table className="min-w-full text-xs" data-testid="catalog-master-table">
                <thead className="bg-slate-50 sticky top-0 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-4 pr-3 font-semibold">IDPRODUCTO</th>
                    <th className="py-2.5 px-3 font-semibold">DSC_PRODUCTO</th>
                    <th className="py-2.5 px-3 font-semibold">U.M.</th>
                    <th className="py-2.5 px-3 font-semibold">Familia</th>
                    <th className="py-2.5 px-3 font-semibold text-right">PRECIOMEX</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Presup. (S/)</th>
                    <th className="py-2.5 px-3 font-semibold text-right">Último OC (S/)</th>
                    <th className="py-2.5 pl-3 pr-4 font-semibold text-right">Acción</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredCatalog.map((p) => (
                    <tr
                      key={p.idProducto}
                      className={p.pendienteRevisionCatalogo ? 'bg-amber-50/50 hover:bg-amber-50' : 'hover:bg-slate-50'}
                    >
                      <td className="py-2 pl-4 pr-3 font-mono-num text-slate-700">{p.idProducto}</td>
                      <td className="py-2 px-3">
                        <div className="font-medium text-slate-900">{p.dscProducto}</div>
                        {p.pendienteRevisionCatalogo && (
                          <div className="inline-flex items-center gap-1 text-[10px] font-semibold text-amber-800 mt-0.5">
                            <AlertTriangle className="h-3 w-3 shrink-0" />
                            Pendiente de revisar en catálogo {p.lastOcNumber ? `· ${p.lastOcNumber}` : ''}
                          </div>
                        )}
                      </td>
                      <td className="py-2 px-3 text-slate-600">{p.idMedida}</td>
                      <td className="py-2 px-3 text-slate-500 text-[11px]">{PRODUCT_FAMILY_LABELS[p.familia]}</td>
                      <td className="py-1.5 px-3 text-right whitespace-nowrap">
                        <input
                          type="number"
                          step="0.0001"
                          value={p.precioMex}
                          aria-label={`PRECIOMEX de ${p.idProducto}`}
                          onChange={(e) => {
                            const val = Number(e.target.value);
                            if (!Number.isFinite(val) || val < 0) return;
                            void setCatalog(
                              catalog.map((c) => (c.idProducto === p.idProducto ? { ...c, precioMex: val } : c))
                            );
                          }}
                          className="w-20 rounded border border-slate-200 px-1.5 py-0.5 text-right font-mono-num text-xs"
                        />
                        <select
                          aria-label={`Moneda PRECIOMEX de ${p.idProducto}`}
                          value={p.precioMexCurrency}
                          onChange={(e) => {
                            const cur = e.target.value as CurrencyCode;
                            void setCatalog(
                              catalog.map((c) => (c.idProducto === p.idProducto ? { ...c, precioMexCurrency: cur } : c))
                            );
                          }}
                          className="ml-1 rounded border border-slate-200 bg-white px-1 py-0.5 text-[11px]"
                        >
                          <option value="USD">USD</option>
                          <option value="PEN">PEN</option>
                        </select>
                      </td>
                      <td className="py-1.5 px-3 text-right">
                        <input
                          type="number"
                          step="0.0001"
                          value={p.precioPresupuestadoPen}
                          aria-label={`Precio presupuestado PEN de ${p.idProducto}`}
                          onChange={(e) => {
                            const val = Number(e.target.value);
                            if (!Number.isFinite(val) || val < 0) return;
                            void setCatalog(
                              catalog.map((c) =>
                                c.idProducto === p.idProducto ? { ...c, precioPresupuestadoPen: val } : c
                              )
                            );
                          }}
                          className="w-24 rounded border border-slate-200 px-1.5 py-0.5 text-right font-mono-num text-xs"
                        />
                      </td>
                      <td className="py-2 px-3 text-right font-mono-num text-teal-800 whitespace-nowrap">
                        {p.precioRealOcPen !== undefined ? formatUnitPricePen(p.precioRealOcPen) : '—'}
                      </td>
                      <td className="py-2 pl-3 pr-4 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-2">
                          {p.pendienteRevisionCatalogo && (
                            <button
                              type="button"
                              aria-label={`Aprobar producto ${p.idProducto} en catálogo`}
                              onClick={() => void handleApproveCatalogProduct(p.idProducto)}
                              className="rounded bg-teal-700 px-2 py-1 text-[11px] font-medium text-white hover:bg-teal-800"
                            >
                              Aprobar
                            </button>
                          )}
                          <button
                            type="button"
                            aria-label={`Eliminar producto ${p.idProducto}`}
                            onClick={() =>
                              void setCatalog(
                                catalog.filter((c) => c.idProducto !== p.idProducto),
                                `Eliminación producto ${p.idProducto}`
                              )
                            }
                            className="text-slate-400 hover:text-red-600"
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* TAB 2: AREAS Y GERENCIAS */}
      {subTab === 'AREAS' && (
        <div className="space-y-4">
          <div className="rounded-lg border border-slate-200 bg-white p-4 flex flex-wrap items-end justify-between gap-3">
            <form onSubmit={handleAddArea} className="flex flex-wrap items-end gap-2.5">
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Nueva Área</label>
                <input
                  type="text"
                  value={newArea.area}
                  onChange={(e) => setNewArea((a) => ({ ...a, area: e.target.value }))}
                  placeholder="NOMBRE DEL ÁREA"
                  className="w-60 rounded border border-slate-300 px-2.5 py-1.5 text-xs"
                />
              </div>
              <div>
                <label className="block text-[11px] font-medium text-slate-600 mb-1">Gerencia</label>
                <select
                  value={newArea.gerencia}
                  onChange={(e) => setNewArea((a) => ({ ...a, gerencia: e.target.value }))}
                  className="rounded border border-slate-300 bg-white px-2.5 py-1.5 text-xs"
                >
                  <option value="">Sin asignar</option>
                  {settings.gerenciasCustom.map((g) => (
                    <option key={g} value={g}>
                      {g}
                    </option>
                  ))}
                </select>
              </div>
              <button
                type="submit"
                className="inline-flex items-center gap-1 rounded-md bg-[#0F2942] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#173b5c] h-[30px]"
              >
                <Plus className="h-3.5 w-3.5" />
                Agregar área
              </button>
            </form>

            <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={onlyPendingAreas}
                onChange={(e) => setOnlyPendingAreas(e.target.checked)}
                className="rounded border-slate-300"
              />
              Mostrar solo áreas con alertas / conflictos ({pendingAreasCount})
            </label>
          </div>

          <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
            <div className="overflow-x-auto max-h-[520px]">
              <table className="min-w-full text-xs">
                <thead className="bg-slate-50 sticky top-0 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-4 pr-3 font-semibold">Nombre de Área (editable)</th>
                    <th className="py-2.5 px-3 font-semibold">Gerencia Oficial</th>
                    <th className="py-2.5 px-3 font-semibold">Observación / Conflicto</th>
                    <th className="py-2.5 pl-3 pr-4 font-semibold text-right">Estado</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredAreas.map((a) => (
                    <tr key={a.id} className={!a.resuelto ? 'bg-amber-50/40' : 'hover:bg-slate-50'}>
                      <td className="py-2 pl-4 pr-3">
                        <input
                          type="text"
                          value={a.area}
                          aria-label={`Nombre área ${a.area}`}
                          onChange={(e) =>
                            void setAreas(
                              areas.map((item) => (item.id === a.id ? { ...item, area: e.target.value } : item))
                            )
                          }
                          className="w-72 rounded border border-slate-200 bg-white px-2 py-1 text-xs font-medium text-slate-900"
                        />
                      </td>
                      <td className="py-2 px-3">
                        <select
                          aria-label={`Gerencia para ${a.area}`}
                          value={a.gerencia}
                          onChange={(e) => {
                            const g = e.target.value;
                            void setAreas(
                              areas.map((item) =>
                                item.id === a.id
                                  ? { ...item, gerencia: g, sinGerencia: !g || undefined }
                                  : item
                              )
                            );
                          }}
                          className={`rounded border bg-white px-2 py-1 text-xs ${
                            !a.gerencia ? 'border-red-400' : 'border-slate-300'
                          }`}
                        >
                          <option value="">— Sin gerencia —</option>
                          {settings.gerenciasCustom.map((g) => (
                            <option key={g} value={g}>
                              {g}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td className="py-2 px-3 text-slate-600">
                        {a.revisionFlag ? (
                          <span className="inline-flex items-center gap-1 text-amber-800 font-medium">
                            <AlertTriangle className="h-3.5 w-3.5 shrink-0" />
                            {a.revisionFlag}
                          </span>
                        ) : (
                          '—'
                        )}
                      </td>
                      <td className="py-2 pl-3 pr-4 text-right whitespace-nowrap">
                        {!a.resuelto ? (
                          <button
                            type="button"
                            onClick={() => {
                              if (!a.gerencia) {
                                notify('Asigna una Gerencia antes de marcar como resuelta.', 'warning');
                                return;
                              }
                              void setAreas(
                                areas.map((item) =>
                                  item.id === a.id
                                    ? {
                                        ...item,
                                        resuelto: true,
                                        revisionFlag: undefined,
                                        conflictoGerencias: undefined,
                                        sinGerencia: undefined,
                                      }
                                    : item
                                ),
                                `Resolución de conflicto en área ${a.area}`
                              );
                              notify(`Área "${a.area}" marcada como validada.`, 'success');
                            }}
                            className="rounded bg-teal-700 px-2.5 py-1 text-[11px] font-medium text-white hover:bg-teal-800"
                          >
                            Marcar resuelto
                          </button>
                        ) : (
                          <span className="inline-flex items-center gap-1 text-emerald-700 font-medium">
                            <CheckCircle2 className="h-3.5 w-3.5" />
                            Validada
                          </span>
                        )}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* TAB 3: EQUIVALENCIAS NISIRA */}
      {subTab === 'EQUIVALENCIAS' && (
        <div className="space-y-4">
          <form
            onSubmit={handleAddEquivalence}
            className="rounded-lg border border-slate-200 bg-white p-4 grid grid-cols-2 gap-2.5 sm:grid-cols-5 items-end"
          >
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">Sede</label>
              <select
                value={newEq.sede}
                onChange={(e) => setNewEq((p) => ({ ...p, sede: e.target.value }))}
                className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-xs"
              >
                {settings.sedesCustom.map((s) => (
                  <option key={s} value={s}>
                    {s}
                  </option>
                ))}
              </select>
            </div>
            <div className="sm:col-span-2">
              <label className="block text-[11px] font-medium text-slate-600 mb-1">Área (o todas las del fundo)</label>
              <select
                value={newEq.area}
                onChange={(e) => setNewEq((p) => ({ ...p, area: e.target.value }))}
                className="w-full rounded border border-slate-300 bg-white px-2 py-1.5 text-xs"
              >
                <option value="*">* (Todas las áreas de esta sede)</option>
                {areas.map((a) => (
                  <option key={a.id} value={a.area}>
                    {a.area}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">Cod.Consumidor RQ</label>
              <input
                type="text"
                value={newEq.codConsumidorRq}
                onChange={(e) => setNewEq((p) => ({ ...p, codConsumidorRq: e.target.value }))}
                className="w-full rounded border border-slate-300 px-2 py-1.5 text-xs font-mono-num"
              />
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">Actividad RQ</label>
              <input
                type="text"
                value={newEq.actividadRq}
                onChange={(e) => setNewEq((p) => ({ ...p, actividadRq: e.target.value }))}
                className="w-full rounded border border-slate-300 px-2 py-1.5 text-xs font-mono-num"
              />
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">Cod.Consumidor Compra</label>
              <input
                type="text"
                value={newEq.codConsumidorCompra}
                onChange={(e) => setNewEq((p) => ({ ...p, codConsumidorCompra: e.target.value }))}
                className="w-full rounded border border-slate-300 px-2 py-1.5 text-xs font-mono-num"
              />
            </div>
            <div className="sm:col-span-2">
              <label className="block text-[11px] font-medium text-slate-600 mb-1">
                Partida Presupuestal (16 dígitos texto)
              </label>
              <input
                type="text"
                value={newEq.partidaPresupuestal}
                onChange={(e) => setNewEq((p) => ({ ...p, partidaPresupuestal: e.target.value }))}
                className="w-full rounded border border-slate-300 px-2 py-1.5 text-xs font-mono-num"
              />
            </div>
            <div>
              <label className="block text-[11px] font-medium text-slate-600 mb-1">Obs. Compra</label>
              <input
                type="text"
                value={newEq.observacionesCompra}
                onChange={(e) => setNewEq((p) => ({ ...p, observacionesCompra: e.target.value }))}
                className="w-full rounded border border-slate-300 px-2 py-1.5 text-xs"
              />
            </div>
            <button
              type="submit"
              className="inline-flex items-center justify-center gap-1 rounded-md bg-[#0F2942] px-3 py-1.5 text-xs font-medium text-white hover:bg-[#173b5c] h-[30px]"
            >
              <Plus className="h-3.5 w-3.5" />
              Guardar regla
            </button>
          </form>

          <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
            <div className="overflow-x-auto">
              <table className="min-w-full text-xs">
                <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600">
                  <tr>
                    <th className="py-2.5 pl-4 pr-3 font-semibold">Sede · Alcance</th>
                    <th className="py-2.5 px-3 font-semibold">Cod.Cons. RQ</th>
                    <th className="py-2.5 px-3 font-semibold">Act. RQ</th>
                    <th className="py-2.5 px-3 font-semibold">Cod.Cons. Compra</th>
                    <th className="py-2.5 px-3 font-semibold">Partida Presupuestal</th>
                    <th className="py-2.5 px-3 font-semibold">Obs. Compra</th>
                    <th className="py-2.5 pl-3 pr-4 font-semibold text-right">Quitar</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {equivalences.map((eq) => (
                    <tr key={eq.id} className="hover:bg-slate-50">
                      <td className="py-2 pl-4 pr-3 font-medium text-slate-900">
                        {eq.sede}{' '}
                        <span className="font-normal text-slate-500">
                          · {eq.area === '*' ? 'Todas las áreas del fundo' : eq.area}
                        </span>
                      </td>
                      <td className="py-2 px-3 font-mono-num text-teal-800">{eq.codConsumidorRq}</td>
                      <td className="py-2 px-3 font-mono-num">{eq.actividadRq}</td>
                      <td className="py-2 px-3 font-mono-num text-slate-900">{eq.codConsumidorCompra}</td>
                      <td className="py-2 px-3 font-mono-num text-slate-700">{eq.partidaPresupuestal}</td>
                      <td className="py-2 px-3 text-slate-600">{eq.observacionesCompra}</td>
                      <td className="py-2 pl-3 pr-4 text-right">
                        <button
                          type="button"
                          aria-label={`Eliminar equivalencia ${eq.sede} ${eq.area}`}
                          onClick={() =>
                            void setEquivalences(
                              equivalences.filter((e) => e.id !== eq.id),
                              'Eliminación equivalencia NISIRA'
                            )
                          }
                          className="text-slate-400 hover:text-red-600"
                        >
                          <Trash2 className="h-3.5 w-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      )}

      {/* TAB 4: PARAMETROS Y AUDITORIA */}
      {subTab === 'CONFIGURACION' && (
        <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
          <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-5 lg:col-span-6">
            <h3 className="text-sm font-semibold text-slate-900">Parámetros Monetarios y Reglas</h3>
            <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
              <div>
                <label htmlFor="cfg-tc" className="block text-xs font-medium text-slate-700 mb-1">
                  Tipo de Cambio USD → PEN (S/)
                </label>
                <input
                  id="cfg-tc"
                  type="number"
                  step="0.01"
                  min="1"
                  value={settings.tipoCambioUsdPen}
                  onChange={(e) => {
                    const v = Number(e.target.value);
                    if (v > 0) void updateSettings({ tipoCambioUsdPen: v }, `TC actualizado a ${v}`);
                  }}
                  className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono-num"
                />
              </div>
              <div>
                <label htmlFor="cfg-igv" className="block text-xs font-medium text-slate-700 mb-1">
                  Porcentaje IGV (%)
                </label>
                <input
                  id="cfg-igv"
                  type="number"
                  step="1"
                  min="0"
                  value={settings.igvPct}
                  onChange={(e) => {
                    const v = Number(e.target.value);
                    if (v >= 0) void updateSettings({ igvPct: v });
                  }}
                  className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono-num"
                />
              </div>
              <div>
                <label htmlFor="cfg-mex-cur" className="block text-xs font-medium text-slate-700 mb-1">
                  Moneda por defecto de PRECIOMEX
                </label>
                <select
                  id="cfg-mex-cur"
                  value={settings.precioMexDefaultCurrency}
                  onChange={(e) =>
                    void updateSettings({ precioMexDefaultCurrency: e.target.value as CurrencyCode })
                  }
                  className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs"
                >
                  <option value="USD">USD ($) — Recomendado por defecto</option>
                  <option value="PEN">PEN (S/)</option>
                </select>
              </div>
              <div>
                <label htmlFor="cfg-oc-rule" className="block text-xs font-medium text-slate-700 mb-1">
                  Regla de asignación de precio OC
                </label>
                <select
                  id="cfg-oc-rule"
                  value={settings.ocPriceRule}
                  onChange={(e) => void updateSettings({ ocPriceRule: e.target.value as OcPriceRule })}
                  className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs"
                >
                  <option value="LAST_OC">Última OC por fecha</option>
                  <option value="WEIGHTED_AVG">Promedio ponderado</option>
                  <option value="CONSUMER_PERIOD">Por Cod.Consumidor + Periodo</option>
                </select>
              </div>
            </div>

            <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
              <input
                type="checkbox"
                checked={settings.normalizarConIgv}
                onChange={(e) => void updateSettings({ normalizarConIgv: e.target.checked })}
                className="rounded border-slate-300"
              />
              Normalizar precios de OC incluyendo IGV ({settings.igvPct}%) en vez de valor venta neto
            </label>

            {/* Sedes & Gerencias quick add */}
            <div className="border-t border-slate-100 pt-4 space-y-3">
              <p className="text-xs font-semibold text-slate-800">
                Sedes / Fundos ({settings.sedesCustom.length}) y Gerencias ({settings.gerenciasCustom.length})
              </p>
              <p className="text-xs text-slate-600">
                <strong>Sedes:</strong> {settings.sedesCustom.join(' · ')}
              </p>
              <div className="flex gap-2">
                <input
                  type="text"
                  value={newSedeText}
                  onChange={(e) => setNewSedeText(e.target.value)}
                  placeholder="Agregar nueva sede..."
                  className="flex-1 rounded border border-slate-300 px-2.5 py-1.5 text-xs"
                />
                <button
                  type="button"
                  onClick={() => {
                    const s = newSedeText.trim().toUpperCase();
                    if (!s || settings.sedesCustom.includes(s)) return;
                    void updateSettings({ sedesCustom: [...settings.sedesCustom, s] }, `Nueva sede ${s}`);
                    setNewSedeText('');
                  }}
                  className="rounded border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
                >
                  Añadir sede
                </button>
              </div>
              <p className="text-xs text-slate-600">
                <strong>Gerencias:</strong> {settings.gerenciasCustom.join(' · ')}
              </p>
              <div className="flex gap-2">
                <input
                  type="text"
                  value={newGerenciaText}
                  onChange={(e) => setNewGerenciaText(e.target.value)}
                  placeholder="Agregar nueva gerencia..."
                  className="flex-1 rounded border border-slate-300 px-2.5 py-1.5 text-xs"
                />
                <button
                  type="button"
                  onClick={() => {
                    const g = newGerenciaText.trim().toUpperCase();
                    if (!g || settings.gerenciasCustom.includes(g)) return;
                    void updateSettings({ gerenciasCustom: [...settings.gerenciasCustom, g] }, `Nueva gerencia ${g}`);
                    setNewGerenciaText('');
                  }}
                  className="rounded border border-slate-300 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50"
                >
                  Añadir gerencia
                </button>
              </div>
            </div>

            <div className="border-t border-slate-100 pt-4 flex flex-wrap gap-2">
              <button
                type="button"
                onClick={() => setConfirmResetOpen(true)}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                <RotateCcw className="h-3.5 w-3.5" />
                Restablecer datos demo ficticios
              </button>
            </div>
          </div>

          {/* Audit Log */}
          <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-3 lg:col-span-6">
            <h3 className="text-sm font-semibold text-slate-900">
              Registro de Auditoría Local ({auditLogs.length})
            </h3>
            <div className="max-h-[420px] overflow-y-auto divide-y divide-slate-100 text-xs">
              {auditLogs.map((log) => (
                <div key={log.id} className="py-2.5">
                  <div className="flex items-center justify-between gap-2">
                    <span className="font-semibold text-slate-900">
                      {log.modulo} · {log.accion}
                    </span>
                    <span className="font-mono-num text-[11px] text-slate-400">
                      {formatDatePe(log.timestamp)} {log.timestamp.slice(11, 16)}
                    </span>
                  </div>
                  <p className="text-slate-600 mt-0.5">{log.detalle}</p>
                </div>
              ))}
            </div>
          </div>
        </div>
      )}

      <ConfirmModal
        open={confirmResetOpen}
        title={`Restablecer datos demo ficticios de ${CROP_LABELS[activeCrop]}`}
        message={`Se reemplazarán los datos locales actuales de ${CROP_LABELS[activeCrop]} por el conjunto de demostración ficticio de portafolio. Los datos de ${CROP_LABELS[otherCrop]} no se verán afectados. ¿Continuar?`}
        confirmLabel={`Sí, cargar demo en ${CROP_LABELS[activeCrop]}`}
        destructive
        onCancel={() => setConfirmResetOpen(false)}
        onConfirm={async () => {
          await resetDemoSeed();
          setConfirmResetOpen(false);
        }}
      />
    </div>
  );
};
