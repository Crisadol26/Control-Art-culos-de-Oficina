import React, { createContext, useCallback, useContext, useEffect, useState } from 'react';
import {
  AppSettings,
  AreaBudget,
  AreaMaster,
  AuditEntry,
  CatalogProduct,
  CROP_LABELS,
  CropId,
  FullBackupPayload,
  ModuleId,
  NisiraEquivalence,
  NisiraUploadBatch,
  PriceHistoryEntry,
  ProcessedOcFile,
  ProcessedRootFile,
  PurchaseOrderLine,
  RealStockEntry,
  RealWorkspaceSummary,
  RequestLine,
  WorkspaceMode,
} from '../core/types';
import {
  ACTIVE_DEFAULT_CAMPAIGN,
  DEFAULT_SETTINGS,
  getEmptyWorkspaceForCrop,
} from '../core/seedData';
import {
  buildDemoDatabaseSnapshot,
  clearToEmptyWorkspace,
  getLinkedWorkspaceMeta,
  getPersistedRootDirHandle,
  getRealWorkspaceSummary,
  hydrateDatabase,
  replaceStoreItems,
  saveFullBackupToDb,
  saveLinkedWorkspaceMeta,
  savePersistedRootDirHandle,
  setDemoDataFlag,
} from '../db/indexedDb';
import {
  BulkProductCandidate,
  DashboardFilters,
  ensureOcProductsInCatalog,
  mergeCatalogProducts,
  pickBestActivePeriodo,
  PriceRecalcResult,
  recalculatePricesFromOcs,
  renormalizeOcLines,
} from '../core/calculations';
import { FileSystemDirectoryHandleLike } from '../services/fileSystemAccess';
import { RootFolderScanResult } from '../services/rootFolderScanner';

export interface ToastMessage {
  id: string;
  tone: 'success' | 'info' | 'warning' | 'error';
  text: string;
}

const ACTIVE_CROP_STORAGE_KEY = 'controlutiles_active_crop';
const DEMO_READONLY_STORAGE_KEY = 'controlutiles_demo_readonly';

const EMPTY_REAL_SUMMARY: RealWorkspaceSummary = {
  isLinked: false,
  rootFolderName: null,
  lastScanAt: null,
  hasSavedDirHandle: false,
  totalCatalog: 0,
  totalBudgets: 0,
  totalAreas: 0,
  totalRequests: 0,
  totalOcLines: 0,
  totalEquivalences: 0,
};

function loadInitialCrop(): CropId {
  try {
    const saved = localStorage.getItem(ACTIVE_CROP_STORAGE_KEY);
    if (saved === 'ARANDANOS' || saved === 'UVA') return saved;
  } catch {
    // ignore storage errors
  }
  return 'UVA';
}

function loadInitialReadOnly(): boolean {
  try {
    return localStorage.getItem(DEMO_READONLY_STORAGE_KEY) === 'true';
  } catch {
    return false;
  }
}

interface AppContextValue {
  ready: boolean;
  workspaceMode: WorkspaceMode;
  realWorkspace: RealWorkspaceSummary;
  activeCrop: CropId;
  setActiveCrop: (crop: CropId) => void;
  activeModule: ModuleId;
  setActiveModule: (mod: ModuleId) => void;
  dashboardFilters: DashboardFilters;
  setDashboardFilters: React.Dispatch<React.SetStateAction<DashboardFilters>>;

  isDemoData: boolean;
  demoReadOnly: boolean;
  setDemoReadOnly: (val: boolean) => void;

  // Workspace mode & memory actions
  enterDemoMode: (readOnly?: boolean) => void;
  enterRealWorkspace: () => Promise<void>;
  startFreshRealWorkspace: (options?: { markAsLinkedManual?: boolean; silent?: boolean }) => Promise<void>;
  unlinkAndResetRealWorkspace: () => Promise<void>;
  refreshRealWorkspaceSummary: () => Promise<RealWorkspaceSummary>;

  catalog: CatalogProduct[];
  areas: AreaMaster[];
  budgets: AreaBudget[];
  equivalences: NisiraEquivalence[];
  requests: RequestLine[];
  nisiraBatches: NisiraUploadBatch[];
  ocFiles: ProcessedOcFile[];
  ocLines: PurchaseOrderLine[];
  priceHistory: PriceHistoryEntry[];
  realStock: RealStockEntry[];
  rootFiles: ProcessedRootFile[];
  auditLogs: AuditEntry[];
  settings: AppSettings;

  rootDirHandle: FileSystemDirectoryHandleLike | null;
  setRootDirHandle: (h: FileSystemDirectoryHandleLike | null) => void;
  ocDirHandle: FileSystemDirectoryHandleLike | null;
  setOcDirHandle: (h: FileSystemDirectoryHandleLike | null) => void;
  backupDirHandle: FileSystemDirectoryHandleLike | null;
  setBackupDirHandle: (h: FileSystemDirectoryHandleLike | null) => void;

  toasts: ToastMessage[];
  notify: (text: string, tone?: ToastMessage['tone']) => void;
  dismissToast: (id: string) => void;

  // Persistable mutators (write to IndexedDB ONLY in REAL mode; DEMO stays isolated in memory)
  setCatalog: (next: CatalogProduct[], auditAction?: string) => Promise<void>;
  bulkMergeCatalog: (params: {
    candidates: BulkProductCandidate[];
    updateExisting: boolean;
    syncOtherCrop: boolean;
  }) => Promise<{ addedCount: number; updatedCount: number; skippedCount: number }>;
  setAreas: (next: AreaMaster[], auditAction?: string) => Promise<void>;
  setBudgets: (next: AreaBudget[], auditAction?: string) => Promise<void>;
  setEquivalences: (next: NisiraEquivalence[], auditAction?: string) => Promise<void>;
  setRequests: (next: RequestLine[], auditAction?: string) => Promise<void>;
  importUnifiedRequests: (params: {
    uvaLines: RequestLine[];
    arandanosLines: RequestLine[];
    sourceDetail: string;
  }) => Promise<{ uvaAdded: number; arandanosAdded: number }>;
  loadUnifiedMasters: (options?: { forFreshRootLink?: boolean }) => Promise<{
    catalog: CatalogProduct[];
    areasUva: AreaMaster[];
    areasArandanos: AreaMaster[];
    budgetsUva: AreaBudget[];
    budgetsArandanos: AreaBudget[];
    equivalencesUva: NisiraEquivalence[];
    equivalencesArandanos: NisiraEquivalence[];
    allRequests: RequestLine[];
    allRootSignatures: Set<string>;
    allOcSignatures: Set<string>;
  }>;
  applyRootFolderScan: (
    scan: RootFolderScanResult,
    options?: { replaceFromZero?: boolean; dirHandle?: FileSystemDirectoryHandleLike | null }
  ) => Promise<{
    uvaReqAdded: number;
    araReqAdded: number;
    uvaOcAdded: number;
    araOcAdded: number;
    rqMovementsAdded: number;
    pendingCatalogCreated: number;
    catalogAdded: number;
    budgetsAdded: number;
    equivalencesAdded: number;
    replacedFromZero: boolean;
  }>;
  addNisiraBatch: (batch: NisiraUploadBatch, markStatus: 'APROBADO_RQ' | 'PENDIENTE_COMPRA') => Promise<void>;
  appendOcData: (
    newFiles: ProcessedOcFile[],
    newLines: PurchaseOrderLine[]
  ) => Promise<{ autoCreatedCatalogCount: number; autoCreatedCodes: string[] }>;
  clearOcData: () => Promise<void>;
  runPriceRecalculation: () => Promise<PriceRecalcResult>;
  setRealStock: (next: RealStockEntry[], auditAction?: string) => Promise<void>;
  updateSettings: (partial: Partial<AppSettings>, auditAction?: string) => Promise<void>;
  exportFullBackupObject: () => FullBackupPayload;
  importFullBackupObject: (payload: FullBackupPayload) => Promise<void>;
  clearDemoStartEmpty: (bothCrops?: boolean) => Promise<void>;
  resetDemoSeed: (bothCrops?: boolean) => Promise<void>;
}

const AppContext = createContext<AppContextValue | null>(null);

export const INITIAL_FILTERS: DashboardFilters = {
  periodo: ACTIVE_DEFAULT_CAMPAIGN,
  sede: 'ALL',
  gerencia: 'ALL',
  area: 'ALL',
  familia: 'ALL',
  estado: 'ALL',
};

export const AppStoreProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [workspaceMode, setWorkspaceMode] = useState<WorkspaceMode>('DEMO');
  const [realWorkspace, setRealWorkspace] = useState<RealWorkspaceSummary>(EMPTY_REAL_SUMMARY);
  const [bootstrapped, setBootstrapped] = useState(false);

  const [activeCrop, setActiveCropState] = useState<CropId>(loadInitialCrop);
  const [ready, setReady] = useState(false);
  const [activeModule, setActiveModule] = useState<ModuleId>('dashboard');
  const [dashboardFilters, setDashboardFilters] = useState<DashboardFilters>(INITIAL_FILTERS);

  const [demoReadOnly, setDemoReadOnlyState] = useState<boolean>(loadInitialReadOnly);

  const [catalog, setCatalogState] = useState<CatalogProduct[]>([]);
  const [areas, setAreasState] = useState<AreaMaster[]>([]);
  const [budgets, setBudgetsState] = useState<AreaBudget[]>([]);
  const [equivalences, setEquivalencesState] = useState<NisiraEquivalence[]>([]);
  const [requests, setRequestsState] = useState<RequestLine[]>([]);
  const [nisiraBatches, setNisiraBatchesState] = useState<NisiraUploadBatch[]>([]);
  const [ocFiles, setOcFilesState] = useState<ProcessedOcFile[]>([]);
  const [ocLines, setOcLinesState] = useState<PurchaseOrderLine[]>([]);
  const [priceHistory, setPriceHistoryState] = useState<PriceHistoryEntry[]>([]);
  const [realStock, setRealStockState] = useState<RealStockEntry[]>([]);
  const [rootFiles, setRootFilesState] = useState<ProcessedRootFile[]>([]);
  const [auditLogs, setAuditLogsState] = useState<AuditEntry[]>([]);
  const [settings, setSettingsState] = useState<AppSettings>(DEFAULT_SETTINGS);

  const [rootDirHandle, setRootDirHandleState] = useState<FileSystemDirectoryHandleLike | null>(null);
  const [ocDirHandles, setOcDirHandles] = useState<Record<CropId, FileSystemDirectoryHandleLike | null>>({
    UVA: null,
    ARANDANOS: null,
  });
  const [backupDirHandle, setBackupDirHandle] = useState<FileSystemDirectoryHandleLike | null>(null);
  const [toasts, setToasts] = useState<ToastMessage[]>([]);

  const isDemoData = workspaceMode === 'DEMO';

  const setRootDirHandle = useCallback((h: FileSystemDirectoryHandleLike | null) => {
    setRootDirHandleState(h);
    void savePersistedRootDirHandle(h);
  }, []);

  const ocDirHandle = ocDirHandles[activeCrop];
  const setOcDirHandle = useCallback(
    (h: FileSystemDirectoryHandleLike | null) => {
      setOcDirHandles((prev) => ({ ...prev, [activeCrop]: h }));
    },
    [activeCrop]
  );

  const notify = useCallback((text: string, tone: ToastMessage['tone'] = 'info') => {
    const id = `toast-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`;
    setToasts((prev) => [...prev.slice(-3), { id, tone, text }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 4500);
  }, []);

  const dismissToast = useCallback((id: string) => {
    setToasts((prev) => prev.filter((t) => t.id !== id));
  }, []);

  const setDemoReadOnly = useCallback(
    (val: boolean) => {
      setDemoReadOnlyState(val);
      try {
        localStorage.setItem(DEMO_READONLY_STORAGE_KEY, String(val));
      } catch {
        // ignore
      }
      notify(
        val
          ? 'Modo Demostración (solo lectura) activado: puedes explorar reportes y vistas sin modificar datos.'
          : 'Modo edición habilitado.',
        'info'
      );
    },
    [notify]
  );

  const guardWritable = useCallback((): boolean => {
    if (workspaceMode === 'DEMO' && demoReadOnly) {
      notify(
        'Modo Demostración (solo lectura) activo. Desactívalo en la barra superior para probar cambios en el sandbox.',
        'warning'
      );
      return false;
    }
    return true;
  }, [workspaceMode, demoReadOnly, notify]);

  const applyHydratedToState = useCallback(
    (db: Awaited<ReturnType<typeof hydrateDatabase>>, autoPickCampaign = true) => {
      setCatalogState(db.catalog);
      setAreasState(db.areas);
      setBudgetsState(db.budgets);
      setEquivalencesState(db.equivalences);
      setRequestsState(db.requests);
      setNisiraBatchesState(db.nisiraBatches);
      setOcFilesState(db.ocFiles);
      setOcLinesState(db.ocLines);
      setPriceHistoryState(db.priceHistory);
      setRealStockState(db.realStock);
      setRootFilesState(db.rootFiles);
      setAuditLogsState(db.auditLogs);
      setSettingsState(db.settings);

      if (autoPickCampaign) {
        setDashboardFilters((prev) => {
          const bestPeriodo = pickBestActivePeriodo(
            db.budgets,
            db.requests,
            prev.periodo,
            ACTIVE_DEFAULT_CAMPAIGN
          );
          return bestPeriodo === prev.periodo ? prev : { ...prev, periodo: bestPeriodo };
        });
      }
    },
    []
  );

  const refreshRealWorkspaceSummary = useCallback(async (): Promise<RealWorkspaceSummary> => {
    const summary = await getRealWorkspaceSummary();
    setRealWorkspace(summary);
    return summary;
  }, []);

  const markRealWorkspaceActiveInMeta = useCallback(
    async (folderName?: string | null) => {
      const current = await getLinkedWorkspaceMeta();
      const now = new Date().toISOString();
      await saveLinkedWorkspaceMeta({
        linked: true,
        rootFolderName: folderName !== undefined ? folderName : current.rootFolderName,
        linkedAt: current.linkedAt ?? now,
        lastScanAt: folderName ? now : current.lastScanAt,
        mode: folderName || current.rootFolderName ? 'FOLDER' : 'MANUAL_ZERO',
      });
      await refreshRealWorkspaceSummary();
    },
    [refreshRealWorkspaceSummary]
  );

  // Initial bootstrap: check IndexedDB memory for linked real workspace + persisted directory handle
  useEffect(() => {
    let active = true;
    Promise.all([getRealWorkspaceSummary(), getPersistedRootDirHandle()])
      .then(([summary, savedHandle]) => {
        if (!active) return;
        setRealWorkspace(summary);
        if (savedHandle) setRootDirHandleState(savedHandle);
        setWorkspaceMode(summary.isLinked ? 'REAL' : 'DEMO');
        setBootstrapped(true);
      })
      .catch((err) => {
        console.error('Error leyendo memoria de IndexedDB:', err);
        if (active) {
          setWorkspaceMode('DEMO');
          setBootstrapped(true);
        }
      });
    return () => {
      active = false;
    };
  }, []);

  // Hydrate whenever activeCrop or workspaceMode changes
  useEffect(() => {
    if (!bootstrapped) return;
    let active = true;

    if (workspaceMode === 'DEMO') {
      const demoSnap = buildDemoDatabaseSnapshot(activeCrop);
      applyHydratedToState(demoSnap, true);
      setReady(true);
      return;
    }

    hydrateDatabase(activeCrop)
      .then(async (db) => {
        if (!active) return;
        // Safety guard: if legacy v5 demo records were still in IndexedDB, never display them in REAL mode
        if (db.isDemoData) {
          const clean = await clearToEmptyWorkspace(activeCrop);
          if (!active) return;
          applyHydratedToState(clean, true);
        } else {
          applyHydratedToState(db, true);
        }
        setReady(true);
      })
      .catch((err) => {
        console.error('Error hidratando IndexedDB real:', err);
        if (active) setReady(true);
      });

    return () => {
      active = false;
    };
  }, [bootstrapped, activeCrop, workspaceMode, applyHydratedToState]);

  const setActiveCrop = useCallback(
    (crop: CropId) => {
      if (crop === activeCrop) return;
      try {
        localStorage.setItem(ACTIVE_CROP_STORAGE_KEY, crop);
      } catch {
        // ignore
      }
      setDashboardFilters(INITIAL_FILTERS);
      setActiveCropState(crop);
      notify(`Entorno cambiado a cultivo ${CROP_LABELS[crop]}.`, 'info');
    },
    [activeCrop, notify]
  );

  const enterDemoMode = useCallback(
    (readOnly = false) => {
      setDemoReadOnlyState(readOnly);
      try {
        localStorage.setItem(DEMO_READONLY_STORAGE_KEY, String(readOnly));
      } catch {
        // ignore
      }
      setDashboardFilters(INITIAL_FILTERS);
      setWorkspaceMode('DEMO');
      const demoSnap = buildDemoDatabaseSnapshot(activeCrop);
      applyHydratedToState(demoSnap, true);
      setReady(true);
    },
    [activeCrop, applyHydratedToState]
  );

  const enterRealWorkspace = useCallback(async () => {
    setDemoReadOnlyState(false);
    try {
      localStorage.setItem(DEMO_READONLY_STORAGE_KEY, 'false');
    } catch {
      // ignore
    }
    setDashboardFilters(INITIAL_FILTERS);
    setWorkspaceMode('REAL');
    const db = await hydrateDatabase(activeCrop);
    if (db.isDemoData) {
      const clean = await clearToEmptyWorkspace(activeCrop);
      applyHydratedToState(clean, true);
    } else {
      applyHydratedToState(db, true);
    }
    await refreshRealWorkspaceSummary();
    setReady(true);
  }, [activeCrop, applyHydratedToState, refreshRealWorkspaceSummary]);

  const startFreshRealWorkspace = useCallback(
    async (options?: { markAsLinkedManual?: boolean; silent?: boolean }) => {
      await Promise.all([
        clearToEmptyWorkspace('UVA', { resetLinkedMeta: !options?.markAsLinkedManual }),
        clearToEmptyWorkspace('ARANDANOS'),
      ]);
      if (options?.markAsLinkedManual) {
        const now = new Date().toISOString();
        await saveLinkedWorkspaceMeta({
          linked: true,
          rootFolderName: null,
          linkedAt: now,
          lastScanAt: null,
          mode: 'MANUAL_ZERO',
        });
      }
      setRootDirHandleState(null);
      setDemoReadOnlyState(false);
      try {
        localStorage.setItem(DEMO_READONLY_STORAGE_KEY, 'false');
      } catch {
        // ignore
      }
      setDashboardFilters(INITIAL_FILTERS);
      setWorkspaceMode('REAL');
      const clean = await hydrateDatabase(activeCrop);
      applyHydratedToState(clean, true);
      await refreshRealWorkspaceSummary();
      setReady(true);
      if (!options?.silent) {
        notify(
          options?.markAsLinkedManual
            ? 'Espacio real iniciado desde 0 sin datos de demostración. Puedes cargar tus maestros y solicitudes poco a poco.'
            : 'Espacio real limpio desde 0 (cero datos demo). Selecciona tu carpeta local UTILES_OFICINA_2026 para vincularla.',
          'success'
        );
      }
    },
    [activeCrop, applyHydratedToState, refreshRealWorkspaceSummary, notify]
  );

  const unlinkAndResetRealWorkspace = useCallback(async () => {
    await Promise.all([
      clearToEmptyWorkspace('UVA', { resetLinkedMeta: true }),
      clearToEmptyWorkspace('ARANDANOS'),
    ]);
    setRootDirHandleState(null);
    await refreshRealWorkspaceSummary();
    if (workspaceMode === 'REAL') {
      const clean = await hydrateDatabase(activeCrop);
      applyHydratedToState(clean, true);
    }
    notify('Carpeta desvinculada y espacio real reiniciado en blanco.', 'info');
  }, [activeCrop, workspaceMode, applyHydratedToState, refreshRealWorkspaceSummary, notify]);

  const appendAudit = useCallback(
    async (modulo: string, accion: string, detalle: string) => {
      const entry: AuditEntry = {
        id: `aud-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
        timestamp: new Date().toISOString(),
        modulo,
        accion,
        detalle,
      };
      setAuditLogsState((prev) => {
        const next = [entry, ...prev].slice(0, 250);
        if (workspaceMode === 'REAL') {
          void replaceStoreItems(activeCrop, 'auditLogs', next);
        }
        return next;
      });
    },
    [activeCrop, workspaceMode]
  );

  const setCatalog = useCallback(
    async (next: CatalogProduct[], auditAction?: string) => {
      if (!guardWritable()) return;
      setCatalogState(next);
      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'catalog', next);
        await markRealWorkspaceActiveInMeta();
      }
      if (auditAction) await appendAudit('Catálogo', auditAction, `${next.length} productos activos/registrados.`);
    },
    [activeCrop, workspaceMode, appendAudit, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const bulkMergeCatalog = useCallback(
    async (params: {
      candidates: BulkProductCandidate[];
      updateExisting: boolean;
      syncOtherCrop: boolean;
    }) => {
      if (!guardWritable()) return { addedCount: 0, updatedCount: 0, skippedCount: 0 };
      const res = mergeCatalogProducts({
        existing: catalog,
        candidates: params.candidates,
        updateExisting: params.updateExisting,
      });
      setCatalogState(res.merged);
      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'catalog', res.merged);
        if (params.syncOtherCrop) {
          const otherCrop: CropId = activeCrop === 'UVA' ? 'ARANDANOS' : 'UVA';
          const otherDb = await hydrateDatabase(otherCrop);
          const otherRes = mergeCatalogProducts({
            existing: otherDb.catalog,
            candidates: params.candidates,
            updateExisting: params.updateExisting,
          });
          await replaceStoreItems(otherCrop, 'catalog', otherRes.merged);
        }
        await markRealWorkspaceActiveInMeta();
      }

      await appendAudit(
        'Catálogo',
        'Carga masiva de productos',
        `${res.addedCount} nuevos · ${res.updatedCount} actualizados · ${res.skippedCount} omitidos${
          params.syncOtherCrop ? ' (sincronizado en Uva y Arándanos)' : ''
        }.`
      );
      return {
        addedCount: res.addedCount,
        updatedCount: res.updatedCount,
        skippedCount: res.skippedCount,
      };
    },
    [activeCrop, workspaceMode, catalog, appendAudit, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const setAreas = useCallback(
    async (next: AreaMaster[], auditAction?: string) => {
      if (!guardWritable()) return;
      setAreasState(next);
      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'areas', next);
        await markRealWorkspaceActiveInMeta();
      }
      if (auditAction) await appendAudit('Áreas', auditAction, `${next.length} áreas maestras guardadas.`);
    },
    [activeCrop, workspaceMode, appendAudit, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const setBudgets = useCallback(
    async (next: AreaBudget[], auditAction?: string) => {
      if (!guardWritable()) return;
      setBudgetsState(next);
      setDashboardFilters((prev) => {
        const best = pickBestActivePeriodo(next, requests, prev.periodo, ACTIVE_DEFAULT_CAMPAIGN);
        return best === prev.periodo ? prev : { ...prev, periodo: best };
      });
      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'budgets', next);
        await markRealWorkspaceActiveInMeta();
      }
      if (auditAction) await appendAudit('Presupuestos', auditAction, `${next.length} asignaciones presupuestales.`);
    },
    [activeCrop, workspaceMode, requests, appendAudit, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const setEquivalences = useCallback(
    async (next: NisiraEquivalence[], auditAction?: string) => {
      if (!guardWritable()) return;
      setEquivalencesState(next);
      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'equivalences', next);
        await markRealWorkspaceActiveInMeta();
      }
      if (auditAction) await appendAudit('Equivalencias NISIRA', auditAction, `${next.length} reglas guardadas.`);
    },
    [activeCrop, workspaceMode, appendAudit, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const setRequests = useCallback(
    async (next: RequestLine[], auditAction?: string) => {
      if (!guardWritable()) return;
      setRequestsState(next);
      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'requests', next);
        await markRealWorkspaceActiveInMeta();
      }
      if (auditAction) await appendAudit('Solicitudes', auditAction, `${next.length} líneas en conglomerado.`);
    },
    [activeCrop, workspaceMode, appendAudit, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const loadUnifiedMasters = useCallback(
    async (options?: { forFreshRootLink?: boolean }) => {
      // When linking a brand-new root folder from zero (or migrating off Demo), return empty masters/signatures
      // so all files in 00_MAESTROS/ and XX_* are scanned fresh without demo contamination!
      if (options?.forFreshRootLink) {
        return {
          catalog: [],
          areasUva: [],
          areasArandanos: [],
          budgetsUva: [],
          budgetsArandanos: [],
          equivalencesUva: [],
          equivalencesArandanos: [],
          allRequests: [],
          allRootSignatures: new Set<string>(),
          allOcSignatures: new Set<string>(),
        };
      }

      if (workspaceMode === 'DEMO') {
        const uvaDemo = buildDemoDatabaseSnapshot('UVA');
        const araDemo = buildDemoDatabaseSnapshot('ARANDANOS');
        const catMap = new Map<string, CatalogProduct>();
        for (const p of [...uvaDemo.catalog, ...araDemo.catalog]) {
          if (!catMap.has(p.idProducto)) catMap.set(p.idProducto, p);
        }
        return {
          catalog: Array.from(catMap.values()),
          areasUva: uvaDemo.areas,
          areasArandanos: araDemo.areas,
          budgetsUva: uvaDemo.budgets,
          budgetsArandanos: araDemo.budgets,
          equivalencesUva: uvaDemo.equivalences,
          equivalencesArandanos: araDemo.equivalences,
          allRequests: [...uvaDemo.requests, ...araDemo.requests],
          allRootSignatures: new Set<string>(),
          allOcSignatures: new Set<string>(),
        };
      }

      const [uvaDb, araDb] = await Promise.all([hydrateDatabase('UVA'), hydrateDatabase('ARANDANOS')]);
      const catMap = new Map<string, CatalogProduct>();
      for (const p of [...uvaDb.catalog, ...araDb.catalog]) {
        if (!catMap.has(p.idProducto)) catMap.set(p.idProducto, p);
      }
      const allRootSignatures = new Set<string>([
        ...uvaDb.rootFiles.map((f) => f.signature),
        ...araDb.rootFiles.map((f) => f.signature),
      ]);
      const allOcSignatures = new Set<string>([
        ...uvaDb.ocFiles.map((f) => f.signature),
        ...araDb.ocFiles.map((f) => f.signature),
      ]);
      return {
        catalog: Array.from(catMap.values()),
        areasUva: uvaDb.areas,
        areasArandanos: araDb.areas,
        budgetsUva: uvaDb.budgets,
        budgetsArandanos: araDb.budgets,
        equivalencesUva: uvaDb.equivalences,
        equivalencesArandanos: araDb.equivalences,
        allRequests: [...uvaDb.requests, ...araDb.requests],
        allRootSignatures,
        allOcSignatures,
      };
    },
    [workspaceMode]
  );

  const importUnifiedRequests = useCallback(
    async (params: {
      uvaLines: RequestLine[];
      arandanosLines: RequestLine[];
      sourceDetail: string;
    }) => {
      if (!guardWritable()) return { uvaAdded: 0, arandanosAdded: 0 };
      const { uvaLines, arandanosLines, sourceDetail } = params;
      const now = new Date().toISOString();

      if (workspaceMode === 'DEMO') {
        const addedActive = activeCrop === 'UVA' ? uvaLines : arandanosLines;
        if (addedActive.length > 0) {
          setRequestsState((prev) => [...addedActive, ...prev]);
        }
        return { uvaAdded: uvaLines.length, arandanosAdded: arandanosLines.length };
      }

      if (uvaLines.length > 0) {
        const uvaDb = await hydrateDatabase('UVA');
        const nextUva = [...uvaLines, ...uvaDb.requests];
        await replaceStoreItems('UVA', 'requests', nextUva);
        const uvaAudit: AuditEntry = {
          id: `aud-uni-uva-${Date.now()}`,
          timestamp: now,
          modulo: 'Importación Unificada',
          accion: sourceDetail,
          detalle: `${uvaLines.length} línea(s) clasificadas automáticamente en Uva.`,
        };
        await replaceStoreItems('UVA', 'auditLogs', [uvaAudit, ...uvaDb.auditLogs].slice(0, 250));
        await setDemoDataFlag('UVA', false);
        if (activeCrop === 'UVA') {
          setRequestsState(nextUva);
          setAuditLogsState((prev) => [uvaAudit, ...prev].slice(0, 250));
        }
      }

      if (arandanosLines.length > 0) {
        const araDb = await hydrateDatabase('ARANDANOS');
        const nextAra = [...arandanosLines, ...araDb.requests];
        await replaceStoreItems('ARANDANOS', 'requests', nextAra);
        const araAudit: AuditEntry = {
          id: `aud-uni-ara-${Date.now()}`,
          timestamp: now,
          modulo: 'Importación Unificada',
          accion: sourceDetail,
          detalle: `${arandanosLines.length} línea(s) de Pisco clasificadas automáticamente en Arándanos.`,
        };
        await replaceStoreItems('ARANDANOS', 'auditLogs', [araAudit, ...araDb.auditLogs].slice(0, 250));
        await setDemoDataFlag('ARANDANOS', false);
        if (activeCrop === 'ARANDANOS') {
          setRequestsState(nextAra);
          setAuditLogsState((prev) => [araAudit, ...prev].slice(0, 250));
        }
      }

      await markRealWorkspaceActiveInMeta();
      return { uvaAdded: uvaLines.length, arandanosAdded: arandanosLines.length };
    },
    [activeCrop, workspaceMode, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const applyRootFolderScan = useCallback(
    async (
      scan: RootFolderScanResult,
      options?: { replaceFromZero?: boolean; dirHandle?: FileSystemDirectoryHandleLike | null }
    ) => {
      const now = new Date().toISOString();
      const prevMeta = await getLinkedWorkspaceMeta();
      const [uvaExisting, araExisting] = await Promise.all([
        hydrateDatabase('UVA'),
        hydrateDatabase('ARANDANOS'),
      ]);

      // ALWAYS wipe demo / start clean when linking for the first time, migrating from legacy demo,
      // switching to a different root folder, or when caller explicitly requests replaceFromZero!
      const isDifferentFolder = Boolean(
        prevMeta.rootFolderName &&
          scan.rootFolderName &&
          prevMeta.rootFolderName.trim().toLowerCase() !== scan.rootFolderName.trim().toLowerCase()
      );
      const shouldReplaceFromZero = Boolean(
        options?.replaceFromZero ||
          !prevMeta.linked ||
          uvaExisting.isDemoData ||
          araExisting.isDemoData ||
          isDifferentFolder
      );

      const applyForCrop = async (crop: CropId) => {
        const rawDb = crop === 'UVA' ? uvaExisting : araExisting;
        const emptyBase = getEmptyWorkspaceForCrop(crop);
        const isAra = crop === 'ARANDANOS';

        const baseCatalog = shouldReplaceFromZero ? [] : rawDb.catalog;
        const baseAreas = shouldReplaceFromZero ? [] : rawDb.areas;
        const baseBudgets = shouldReplaceFromZero ? [] : rawDb.budgets;
        const baseEquivalences = shouldReplaceFromZero ? emptyBase.equivalences : rawDb.equivalences;
        const baseRequests = shouldReplaceFromZero ? [] : rawDb.requests;
        const baseOcFiles = shouldReplaceFromZero ? [] : rawDb.ocFiles;
        const baseOcLines = shouldReplaceFromZero ? [] : rawDb.ocLines;
        const basePriceHistory = shouldReplaceFromZero ? [] : rawDb.priceHistory;
        const baseRealStock = shouldReplaceFromZero ? [] : rawDb.realStock;
        const baseNisiraBatches = shouldReplaceFromZero ? [] : rawDb.nisiraBatches;
        const baseRootFiles = shouldReplaceFromZero ? [] : rawDb.rootFiles;
        const baseAuditLogs = shouldReplaceFromZero ? [] : rawDb.auditLogs;

        // 1. Merge catalog
        const catMap = new Map(baseCatalog.map((c) => [c.idProducto, c]));
        let catAdded = 0;
        for (const p of scan.catalogItems) {
          if (!catMap.has(p.idProducto)) catAdded++;
          catMap.set(p.idProducto, { ...catMap.get(p.idProducto), ...p });
        }
        let nextCatalog = Array.from(catMap.values());

        // 2. Merge areas
        const incomingAreas = isAra ? scan.areasArandanos : scan.areasUva;
        const areaMap = new Map(baseAreas.map((a) => [a.area.trim().toUpperCase(), a]));
        for (const a of incomingAreas) {
          const k = a.area.trim().toUpperCase();
          if (!areaMap.has(k)) areaMap.set(k, a);
        }
        const nextAreas = Array.from(areaMap.values());

        // 3. Merge budgets
        const incomingBudgets = isAra ? scan.budgetsArandanos : scan.budgetsUva;
        const nextBudgets = [...baseBudgets];
        for (const b of incomingBudgets) {
          const idx = nextBudgets.findIndex(
            (x) =>
              x.periodo === b.periodo &&
              x.sede === b.sede &&
              x.area.trim().toUpperCase() === b.area.trim().toUpperCase()
          );
          if (idx >= 0) nextBudgets[idx] = { ...nextBudgets[idx], ...b, id: nextBudgets[idx].id };
          else nextBudgets.push(b);
        }

        // 4. Merge equivalences (if user provided their own equivalences in 00_MAESTROS/, upsert on top of base)
        const incomingEq = isAra ? scan.equivalencesArandanos : scan.equivalencesUva;
        const nextEq = [...baseEquivalences];
        for (const e of incomingEq) {
          const idx = nextEq.findIndex(
            (x) =>
              x.sede.trim().toUpperCase() === e.sede.trim().toUpperCase() &&
              x.area.trim().toUpperCase() === e.area.trim().toUpperCase()
          );
          if (idx >= 0) nextEq[idx] = { ...nextEq[idx], ...e, id: nextEq[idx].id };
          else nextEq.push(e);
        }

        // 5. Append requests
        const incomingReqs = isAra ? scan.requestsArandanos : scan.requestsUva;
        let nextRequests = [...incomingReqs, ...baseRequests];

        // 5b. Append RQ quantity movements (retiro / consumo — strictly quantities, never alters prices)
        const incomingRqMovements = isAra ? scan.realStockArandanos : scan.realStockUva;
        const nextRealStock = [...incomingRqMovements, ...baseRealStock];

        // 6. Append OC files & lines
        const incomingOcFiles = isAra ? scan.ocFilesArandanos : scan.ocFilesUva;
        const incomingOcLines = isAra ? scan.ocLinesArandanos : scan.ocLinesUva;
        const nextOcFiles = [...incomingOcFiles, ...baseOcFiles];
        const nextOcLines = [...incomingOcLines, ...baseOcLines];

        // 6b. Ensure unknown OC product codes are auto-created as "Pendiente de revisar en catálogo" (never discarded)
        let pendingCatalogCreated = 0;
        if (nextOcLines.length > 0) {
          const ensured = ensureOcProductsInCatalog({ catalog: nextCatalog, ocLines: nextOcLines });
          nextCatalog = ensured.updatedCatalog;
          pendingCatalogCreated = ensured.createdProducts.length;
        }

        // 7. Auto-recalculate prices when new OCs or requests arrived
        let nextPriceHistory = basePriceHistory;
        if (incomingOcLines.length > 0 || (incomingReqs.length > 0 && nextOcLines.length > 0)) {
          const recalc = recalculatePricesFromOcs({
            requests: nextRequests,
            catalog: nextCatalog,
            ocLines: nextOcLines,
            equivalences: nextEq,
            rule: rawDb.settings.ocPriceRule,
          });
          nextRequests = recalc.updatedRequests;
          nextCatalog = recalc.updatedCatalog;
          const catRefMap = new Map(nextCatalog.map((c) => [c.idProducto, c]));
          const addedHist: PriceHistoryEntry[] = recalc.impacts.map((imp, idx) => {
            const ocMatch = nextOcLines.find(
              (l) => l.nroOc === imp.nroOc && l.codigoProducto === imp.codigoProducto
            );
            return {
              id: `ph-root-${Date.now()}-${idx}`,
              codigoProducto: imp.codigoProducto,
              producto: imp.producto,
              precioReferenciaCatalogoPen:
                catRefMap.get(imp.codigoProducto)?.precioPresupuestadoPen ?? imp.precioAntesPen,
              precioPresupuestadoAnteriorPen: imp.precioAntesPen,
              precioRealOcPen: imp.precioDespuesPen,
              variacionPen: imp.variacionUnitariaPen,
              variacionPct: imp.variacionPct,
              nroOc: imp.nroOc,
              proveedor: ocMatch?.proveedor ?? 'OC Carpeta Local',
              fechaOc: ocMatch?.fechaOc ?? now.slice(0, 10),
              archivoOrigen: ocMatch?.archivoOrigen ?? scan.rootFolderName,
              recordedAt: now,
            };
          });
          nextPriceHistory = [...addedHist, ...basePriceHistory].slice(0, 500);
        }

        // 8. Save root file registry & settings
        const nextRootFiles = [...scan.newProcessedFiles, ...baseRootFiles].slice(0, 1000);
        const nextSettings: AppSettings = { ...rawDb.settings, rootFolderName: scan.rootFolderName };
        const auditEntry: AuditEntry = {
          id: `aud-root-${crop}-${Date.now()}`,
          timestamp: now,
          modulo: 'Carpeta Raíz Local',
          accion: shouldReplaceFromZero
            ? `Vinculación desde 0 "${scan.rootFolderName}" (${CROP_LABELS[crop]})`
            : `Re-escaneo "${scan.rootFolderName}" (${CROP_LABELS[crop]})`,
          detalle: `${scan.newProcessedFiles.length} archivo(s) nuevos (${scan.skippedDuplicatesCount} deduplicados) · ${nextCatalog.length} catálogo${
            pendingCatalogCreated > 0 ? ` (${pendingCatalogCreated} pendientes de revisar)` : ''
          } · ${incomingBudgets.length} presupuestos · ${incomingEq.length} equivalencias · ${incomingReqs.length} solicitudes · ${incomingRqMovements.length} mov. RQ · ${incomingOcLines.length} líneas OC.`,
        };
        const nextAudit = [auditEntry, ...baseAuditLogs].slice(0, 250);

        await Promise.all([
          replaceStoreItems(crop, 'catalog', nextCatalog),
          replaceStoreItems(crop, 'areas', nextAreas),
          replaceStoreItems(crop, 'budgets', nextBudgets),
          replaceStoreItems(crop, 'equivalences', nextEq),
          replaceStoreItems(crop, 'requests', nextRequests),
          replaceStoreItems(crop, 'nisiraBatches', baseNisiraBatches),
          replaceStoreItems(crop, 'ocFiles', nextOcFiles),
          replaceStoreItems(crop, 'ocLines', nextOcLines),
          replaceStoreItems(crop, 'priceHistory', nextPriceHistory),
          replaceStoreItems(crop, 'realStock', nextRealStock),
          replaceStoreItems(crop, 'rootFiles', nextRootFiles),
          replaceStoreItems(crop, 'auditLogs', nextAudit),
          replaceStoreItems(crop, 'settings', [nextSettings]),
        ]);
        await setDemoDataFlag(crop, false);

        return {
          catAdded,
          budgetsAdded: incomingBudgets.length,
          equivalencesAdded: incomingEq.length,
          reqAdded: incomingReqs.length,
          rqMovementsAdded: incomingRqMovements.length,
          ocAdded: incomingOcLines.length,
          pendingCatalogCreated,
          hasCropData:
            nextBudgets.length > 0 ||
            nextRequests.length > 0 ||
            nextOcLines.length > 0 ||
            nextRealStock.length > 0,
        };
      };

      const [uvaRes, araRes] = await Promise.all([applyForCrop('UVA'), applyForCrop('ARANDANOS')]);

      // Persist linked folder memory & handle in IndexedDB
      await saveLinkedWorkspaceMeta({
        linked: true,
        rootFolderName: scan.rootFolderName,
        linkedAt: shouldReplaceFromZero ? now : prevMeta.linkedAt ?? now,
        lastScanAt: now,
        mode: 'FOLDER',
      });
      if (options?.dirHandle !== undefined) {
        setRootDirHandleState(options.dirHandle);
        await savePersistedRootDirHandle(options.dirHandle);
      }

      // Switch immediately into REAL mode (exiting Demo cleanly)
      setDemoReadOnlyState(false);
      try {
        localStorage.setItem(DEMO_READONLY_STORAGE_KEY, 'false');
      } catch {
        // ignore
      }
      setWorkspaceMode('REAL');

      // If active crop has no budgets/requests but the other crop does, switch to the crop with data
      let targetCrop = activeCrop;
      if (activeCrop === 'UVA' && !uvaRes.hasCropData && araRes.hasCropData) {
        targetCrop = 'ARANDANOS';
        setActiveCropState('ARANDANOS');
      } else if (activeCrop === 'ARANDANOS' && !araRes.hasCropData && uvaRes.hasCropData) {
        targetCrop = 'UVA';
        setActiveCropState('UVA');
      }

      const refreshed = await hydrateDatabase(targetCrop);
      applyHydratedToState(refreshed, true);
      await refreshRealWorkspaceSummary();
      setReady(true);

      return {
        uvaReqAdded: uvaRes.reqAdded,
        araReqAdded: araRes.reqAdded,
        uvaOcAdded: uvaRes.ocAdded,
        araOcAdded: araRes.ocAdded,
        rqMovementsAdded: uvaRes.rqMovementsAdded + araRes.rqMovementsAdded,
        pendingCatalogCreated: uvaRes.pendingCatalogCreated + araRes.pendingCatalogCreated,
        catalogAdded: uvaRes.catAdded,
        budgetsAdded: uvaRes.budgetsAdded + araRes.budgetsAdded,
        equivalencesAdded: uvaRes.equivalencesAdded + araRes.equivalencesAdded,
        replacedFromZero: shouldReplaceFromZero,
      };
    },
    [activeCrop, applyHydratedToState, refreshRealWorkspaceSummary]
  );

  const addNisiraBatch = useCallback(
    async (batch: NisiraUploadBatch, markStatus: 'APROBADO_RQ' | 'PENDIENTE_COMPRA') => {
      if (!guardWritable()) return;
      const nextBatches = [batch, ...nisiraBatches];
      setNisiraBatchesState(nextBatches);

      const idSet = new Set(batch.requestLineIds);
      const nextRequests = requests.map((r) =>
        idSet.has(r.id) ? { ...r, nisiraBatchId: batch.id, estado: markStatus } : r
      );
      setRequestsState(nextRequests);

      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'nisiraBatches', nextBatches);
        await replaceStoreItems(activeCrop, 'requests', nextRequests);
      }
      await appendAudit(
        'Carga Masiva NISIRA',
        `Tanda ${batch.tipo === 'RQ_ALMACEN' ? 'RQ Almacén' : 'Compra Masiva'} registrada`,
        `${batch.totalFilas} filas · ${batch.totalUnidades} unid. · Para fecha ${batch.paraFecha}`
      );
    },
    [activeCrop, workspaceMode, nisiraBatches, requests, appendAudit, guardWritable]
  );

  const appendOcData = useCallback(
    async (
      newFiles: ProcessedOcFile[],
      newLines: PurchaseOrderLine[]
    ): Promise<{ autoCreatedCatalogCount: number; autoCreatedCodes: string[] }> => {
      if (!guardWritable()) return { autoCreatedCatalogCount: 0, autoCreatedCodes: [] };
      const nextFiles = [...newFiles, ...ocFiles];
      const nextLines = [...newLines, ...ocLines];
      setOcFilesState(nextFiles);
      setOcLinesState(nextLines);

      // Auto-create unknown OC product codes as "Pendiente de revisar en catálogo" (never discard!)
      const ensured = ensureOcProductsInCatalog({ catalog, ocLines: newLines });
      if (ensured.createdProducts.length > 0) {
        setCatalogState(ensured.updatedCatalog);
      }

      if (workspaceMode === 'REAL') {
        const writes: Promise<void>[] = [
          replaceStoreItems(activeCrop, 'ocFiles', nextFiles),
          replaceStoreItems(activeCrop, 'ocLines', nextLines),
        ];
        if (ensured.createdProducts.length > 0) {
          writes.push(replaceStoreItems(activeCrop, 'catalog', ensured.updatedCatalog));
        }
        await Promise.all(writes);
        await markRealWorkspaceActiveInMeta();
      }
      await appendAudit(
        'Órdenes de Compra',
        'Importación de OC',
        `${newFiles.length} archivo(s) nuevos · ${newLines.length} líneas de OC absorbidas${
          ensured.createdProducts.length > 0
            ? ` · ${ensured.createdProducts.length} código(s) creados como "Pendiente de revisar en catálogo"`
            : ''
        }.`
      );
      return {
        autoCreatedCatalogCount: ensured.createdProducts.length,
        autoCreatedCodes: ensured.createdProducts.map((p) => p.idProducto),
      };
    },
    [activeCrop, workspaceMode, ocFiles, ocLines, catalog, appendAudit, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const clearOcData = useCallback(async () => {
    if (!guardWritable()) return;
    setOcFilesState([]);
    setOcLinesState([]);
    setPriceHistoryState([]);
    const revertedRequests = requests.map((r) => ({
      ...r,
      precioRealOcPen: undefined,
      ocVinculada: undefined,
      fechaOcVinculada: undefined,
      estado: r.estado === 'OC_EMITIDA' ? 'PENDIENTE_COMPRA' : r.estado,
    }));
    const revertedCatalog = catalog.map((c) => ({
      ...c,
      precioRealOcPen: undefined,
      lastOcNumber: undefined,
      lastOcDate: undefined,
    }));
    setRequestsState(revertedRequests);
    setCatalogState(revertedCatalog);
    if (workspaceMode === 'REAL') {
      await Promise.all([
        replaceStoreItems(activeCrop, 'ocFiles', []),
        replaceStoreItems(activeCrop, 'ocLines', []),
        replaceStoreItems(activeCrop, 'priceHistory', []),
        replaceStoreItems(activeCrop, 'requests', revertedRequests),
        replaceStoreItems(activeCrop, 'catalog', revertedCatalog),
      ]);
      await refreshRealWorkspaceSummary();
    }
    await appendAudit('Órdenes de Compra', 'Limpieza de OC', 'Se limpiaron las OC cargadas y precios reales aplicados.');
  }, [activeCrop, workspaceMode, requests, catalog, appendAudit, guardWritable, refreshRealWorkspaceSummary]);

  const runPriceRecalculation = useCallback(async (): Promise<PriceRecalcResult> => {
    const result = recalculatePricesFromOcs({
      requests,
      catalog,
      ocLines,
      equivalences,
      rule: settings.ocPriceRule,
    });
    if (!guardWritable()) return result;

    setRequestsState(result.updatedRequests);
    setCatalogState(result.updatedCatalog);

    const now = new Date().toISOString();
    const catMap = new Map(catalog.map((c) => [c.idProducto, c]));
    const newHistory: PriceHistoryEntry[] = result.impacts.map((imp, idx) => {
      const ocMatch = ocLines.find((l) => l.nroOc === imp.nroOc && l.codigoProducto === imp.codigoProducto);
      const cat = catMap.get(imp.codigoProducto);
      return {
        id: `ph-${Date.now()}-${idx}`,
        codigoProducto: imp.codigoProducto,
        producto: imp.producto,
        precioReferenciaCatalogoPen: cat?.precioPresupuestadoPen ?? imp.precioAntesPen,
        precioPresupuestadoAnteriorPen: imp.precioAntesPen,
        precioRealOcPen: imp.precioDespuesPen,
        variacionPen: imp.variacionUnitariaPen,
        variacionPct: imp.variacionPct,
        nroOc: imp.nroOc,
        proveedor: ocMatch?.proveedor ?? 'OC NISIRA',
        fechaOc: ocMatch?.fechaOc ?? now.slice(0, 10),
        archivoOrigen: ocMatch?.archivoOrigen ?? 'OC',
        recordedAt: now,
      };
    });

    const nextHistory = [...newHistory, ...priceHistory].slice(0, 500);
    setPriceHistoryState(nextHistory);

    if (workspaceMode === 'REAL') {
      await Promise.all([
        replaceStoreItems(activeCrop, 'requests', result.updatedRequests),
        replaceStoreItems(activeCrop, 'catalog', result.updatedCatalog),
        replaceStoreItems(activeCrop, 'priceHistory', nextHistory),
      ]);
    }

    await appendAudit(
      'Recálculo Presupuestal',
      'Actualización de precios reales desde OC',
      `${result.impacts.length} producto(s) actualizados · Impacto neto: S/ ${result.totalImpactoPen.toFixed(2)}`
    );

    return result;
  }, [activeCrop, workspaceMode, requests, catalog, ocLines, equivalences, settings.ocPriceRule, priceHistory, appendAudit, guardWritable]);

  const setRealStock = useCallback(
    async (next: RealStockEntry[], auditAction?: string) => {
      if (!guardWritable()) return;
      setRealStockState(next);
      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'realStock', next);
        await markRealWorkspaceActiveInMeta();
      }
      if (auditAction) await appendAudit('Conciliación Stock', auditAction, `${next.length} registros reales cargados.`);
    },
    [activeCrop, workspaceMode, appendAudit, guardWritable, markRealWorkspaceActiveInMeta]
  );

  const updateSettings = useCallback(
    async (partial: Partial<AppSettings>, auditAction?: string) => {
      if (!guardWritable()) return;
      const next: AppSettings = {
        ...settings,
        ...partial,
        id: 'default',
        ocMapping: { ...settings.ocMapping, ...(partial.ocMapping ?? {}) },
        realStockMapping: { ...settings.realStockMapping, ...(partial.realStockMapping ?? {}) },
      };
      setSettingsState(next);
      if (workspaceMode === 'REAL') {
        await replaceStoreItems(activeCrop, 'settings', [next]);
      }
      const pricingParamsChanged =
        (typeof partial.tipoCambioUsdPen === 'number' &&
          partial.tipoCambioUsdPen > 0 &&
          partial.tipoCambioUsdPen !== settings.tipoCambioUsdPen) ||
        (typeof partial.normalizarConIgv === 'boolean' &&
          partial.normalizarConIgv !== settings.normalizarConIgv) ||
        (typeof partial.igvPct === 'number' &&
          partial.igvPct > 0 &&
          partial.igvPct !== settings.igvPct);

      if (pricingParamsChanged && ocLines.length > 0) {
        const renormalized = renormalizeOcLines({ ocLines, settings: next });
        setOcLinesState(renormalized);
        if (workspaceMode === 'REAL') {
          await replaceStoreItems(activeCrop, 'ocLines', renormalized);
        }
      }

      if (
        typeof partial.tipoCambioUsdPen === 'number' &&
        partial.tipoCambioUsdPen > 0 &&
        partial.tipoCambioUsdPen !== settings.tipoCambioUsdPen
      ) {
        const tc = partial.tipoCambioUsdPen;
        const syncedBudgets = budgets.map((b) =>
          typeof b.presupuestoUsd === 'number'
            ? { ...b, presupuestoPen: Number((b.presupuestoUsd * tc).toFixed(2)) }
            : b
        );
        setBudgetsState(syncedBudgets);
        if (workspaceMode === 'REAL') {
          await replaceStoreItems(activeCrop, 'budgets', syncedBudgets);
        }
      }
      if (auditAction) await appendAudit('Configuración', auditAction, 'Parámetros actualizados.');
    },
    [activeCrop, workspaceMode, settings, budgets, ocLines, appendAudit, guardWritable]
  );

  const exportFullBackupObject = useCallback((): FullBackupPayload => {
    return {
      version: 1,
      exportedAt: new Date().toISOString(),
      app: 'ControlUtiles NISIRA',
      crop: activeCrop,
      catalog,
      areas,
      budgets,
      equivalences,
      requests,
      nisiraBatches,
      ocFiles,
      ocLines,
      priceHistory,
      realStock,
      auditLogs,
      settings,
    };
  }, [
    activeCrop,
    catalog,
    areas,
    budgets,
    equivalences,
    requests,
    nisiraBatches,
    ocFiles,
    ocLines,
    priceHistory,
    realStock,
    auditLogs,
    settings,
  ]);

  const importFullBackupObject = useCallback(
    async (payload: FullBackupPayload) => {
      await saveFullBackupToDb(activeCrop, payload);
      await markRealWorkspaceActiveInMeta(payload.settings?.rootFolderName ?? null);
      setWorkspaceMode('REAL');
      setDemoReadOnlyState(false);
      const db = await hydrateDatabase(activeCrop);
      applyHydratedToState(db, true);
      await appendAudit(
        'Respaldo JSON',
        `Restauración completa (${CROP_LABELS[activeCrop]})`,
        `Backup importado (${payload.exportedAt}).`
      );
    },
    [activeCrop, applyHydratedToState, appendAudit, markRealWorkspaceActiveInMeta]
  );

  const clearDemoStartEmpty = useCallback(
    async (_bothCrops = true) => {
      await startFreshRealWorkspace({ markAsLinkedManual: true });
    },
    [startFreshRealWorkspace]
  );

  const resetDemoSeed = useCallback(
    async (_bothCrops = false) => {
      enterDemoMode(false);
      notify(`Entorno Demo cargado (${CROP_LABELS[activeCrop]}). Tu espacio real no fue modificado.`, 'info');
    },
    [activeCrop, enterDemoMode, notify]
  );

  return (
    <AppContext.Provider
      value={{
        ready,
        workspaceMode,
        realWorkspace,
        activeCrop,
        setActiveCrop,
        activeModule,
        setActiveModule,
        dashboardFilters,
        setDashboardFilters,
        isDemoData,
        demoReadOnly,
        setDemoReadOnly,
        enterDemoMode,
        enterRealWorkspace,
        startFreshRealWorkspace,
        unlinkAndResetRealWorkspace,
        refreshRealWorkspaceSummary,
        catalog,
        areas,
        budgets,
        equivalences,
        requests,
        nisiraBatches,
        ocFiles,
        ocLines,
        priceHistory,
        realStock,
        rootFiles,
        auditLogs,
        settings,
        rootDirHandle,
        setRootDirHandle,
        ocDirHandle,
        setOcDirHandle,
        backupDirHandle,
        setBackupDirHandle,
        toasts,
        notify,
        dismissToast,
        setCatalog,
        bulkMergeCatalog,
        setAreas,
        setBudgets,
        setEquivalences,
        setRequests,
        importUnifiedRequests,
        loadUnifiedMasters,
        applyRootFolderScan,
        addNisiraBatch,
        appendOcData,
        clearOcData,
        runPriceRecalculation,
        setRealStock,
        updateSettings,
        exportFullBackupObject,
        importFullBackupObject,
        clearDemoStartEmpty,
        resetDemoSeed,
      }}
    >
      {children}
    </AppContext.Provider>
  );
};

export function useAppStore(): AppContextValue {
  const ctx = useContext(AppContext);
  if (!ctx) throw new Error('useAppStore debe usarse dentro de AppStoreProvider');
  return ctx;
}
