import {
  AppSettings,
  AreaBudget,
  AreaMaster,
  AuditEntry,
  CatalogProduct,
  CROP_LABELS,
  CropId,
  FullBackupPayload,
  NisiraEquivalence,
  NisiraUploadBatch,
  PriceHistoryEntry,
  ProcessedOcFile,
  ProcessedRootFile,
  PurchaseOrderLine,
  RealStockEntry,
  RealWorkspaceMeta,
  RealWorkspaceSummary,
  RequestLine,
} from '../core/types';
import {
  getDefaultSettingsForCrop,
  getEmptyWorkspaceForCrop,
  getSeedDataForCrop,
} from '../core/seedData';
import { FileSystemDirectoryHandleLike } from '../services/fileSystemAccess';

const DB_PREFIX = 'ControlUtilesNisiraDB';
const DB_VERSION = 2;
const SEED_META_KEY = 'seeded_v5_portfolio_demo';
const DEMO_FLAG_META_KEY = 'is_demo_dataset';
const LINKED_WORKSPACE_META_KEY = 'real_workspace_linked_meta_v1';
const ROOT_DIR_HANDLE_META_KEY = 'persisted_root_dir_handle_v1';

export const STORE_NAMES = [
  'catalog',
  'areas',
  'budgets',
  'equivalences',
  'requests',
  'nisiraBatches',
  'ocFiles',
  'ocLines',
  'priceHistory',
  'realStock',
  'rootFiles',
  'auditLogs',
  'settings',
  'meta',
] as const;

export type StoreName = (typeof STORE_NAMES)[number];

const dbPromises = new Map<CropId, Promise<IDBDatabase>>();

function getDbName(crop: CropId): string {
  return `${DB_PREFIX}_${crop}`;
}

function openDb(crop: CropId): Promise<IDBDatabase> {
  const cached = dbPromises.get(crop);
  if (cached) return cached;

  const promise = new Promise<IDBDatabase>((resolve, reject) => {
    const request = indexedDB.open(getDbName(crop), DB_VERSION);
    request.onupgradeneeded = () => {
      const db = request.result;
      const keyPathMap: Record<StoreName, string> = {
        catalog: 'idProducto',
        areas: 'id',
        budgets: 'id',
        equivalences: 'id',
        requests: 'id',
        nisiraBatches: 'id',
        ocFiles: 'id',
        ocLines: 'id',
        priceHistory: 'id',
        realStock: 'id',
        rootFiles: 'id',
        auditLogs: 'id',
        settings: 'id',
        meta: 'key',
      };
      for (const store of STORE_NAMES) {
        if (!db.objectStoreNames.contains(store)) {
          db.createObjectStore(store, { keyPath: keyPathMap[store] });
        }
      }
    };
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error ?? new Error(`No se pudo abrir IndexedDB (${crop})`));
  });

  dbPromises.set(crop, promise);
  return promise;
}

export async function getAllFromStore<T>(crop: CropId, storeName: StoreName): Promise<T[]> {
  const db = await openDb(crop);
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readonly');
    const store = tx.objectStore(storeName);
    const req = store.getAll();
    req.onsuccess = () => resolve(req.result as T[]);
    req.onerror = () => reject(req.error);
  });
}

export async function replaceStoreItems<T>(crop: CropId, storeName: StoreName, items: T[]): Promise<void> {
  const db = await openDb(crop);
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readwrite');
    const store = tx.objectStore(storeName);
    store.clear();
    for (const item of items) {
      store.put(item);
    }
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function getMeta(crop: CropId, key: string): Promise<{ key: string; value: unknown } | undefined> {
  const db = await openDb(crop);
  return new Promise((resolve, reject) => {
    const tx = db.transaction('meta', 'readonly');
    const req = tx.objectStore('meta').get(key);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

export async function putMeta(crop: CropId, key: string, value: unknown): Promise<void> {
  const db = await openDb(crop);
  return new Promise((resolve, reject) => {
    const tx = db.transaction('meta', 'readwrite');
    tx.objectStore('meta').put({ key, value });
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export async function deleteMeta(crop: CropId, key: string): Promise<void> {
  const db = await openDb(crop);
  return new Promise((resolve, reject) => {
    const tx = db.transaction('meta', 'readwrite');
    tx.objectStore('meta').delete(key);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

export interface HydratedDatabase {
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
  isDemoData: boolean;
}

/**
 * Builds an isolated in-memory Demo snapshot (never writes to or pollutes real IndexedDB).
 */
export function buildDemoDatabaseSnapshot(crop: CropId): HydratedDatabase {
  const seed = getSeedDataForCrop(crop);
  const initialAudit: AuditEntry[] = [
    {
      id: `aud-demo-${crop}`,
      timestamp: new Date().toISOString(),
      modulo: 'Modo Demo',
      accion: `Entorno de demostración ficticio (${CROP_LABELS[crop]})`,
      detalle: `Sandbox aislado con ${seed.catalog.length} productos ficticios, ${seed.areas.length} áreas demo y pedidos de ejemplo. No altera tu espacio real en IndexedDB.`,
    },
  ];
  return {
    catalog: seed.catalog,
    areas: seed.areas,
    budgets: seed.budgets,
    equivalences: seed.equivalences,
    requests: seed.requests,
    nisiraBatches: [],
    ocFiles: seed.ocFiles,
    ocLines: seed.ocLines,
    priceHistory: [],
    realStock: seed.realStock,
    rootFiles: [],
    auditLogs: initialAudit,
    settings: getDefaultSettingsForCrop(crop),
    isDemoData: true,
  };
}

/**
 * Hydrates the user's REAL IndexedDB workspace.
 * Never seeds synthetic demo records into IndexedDB: brand-new workspaces start clean (0 demo data)
 * with only base NISIRA sede equivalences. If a legacy v5 demo dataset is detected, it is flagged
 * via isDemoData=true and wiped automatically on first real link/start-from-zero.
 */
export async function hydrateDatabase(crop: CropId): Promise<HydratedDatabase> {
  const seeded = await getMeta(crop, SEED_META_KEY);
  if (!seeded) {
    const empty = getEmptyWorkspaceForCrop(crop);
    await Promise.all([
      replaceStoreItems(crop, 'catalog', empty.catalog),
      replaceStoreItems(crop, 'areas', empty.areas),
      replaceStoreItems(crop, 'budgets', empty.budgets),
      replaceStoreItems(crop, 'equivalences', empty.equivalences),
      replaceStoreItems(crop, 'requests', empty.requests),
      replaceStoreItems(crop, 'nisiraBatches', []),
      replaceStoreItems(crop, 'ocFiles', []),
      replaceStoreItems(crop, 'ocLines', []),
      replaceStoreItems(crop, 'priceHistory', []),
      replaceStoreItems(crop, 'realStock', []),
      replaceStoreItems(crop, 'rootFiles', []),
      replaceStoreItems(crop, 'auditLogs', []),
      replaceStoreItems(crop, 'settings', [getDefaultSettingsForCrop(crop)]),
    ]);
    await putMeta(crop, SEED_META_KEY, true);
    await putMeta(crop, DEMO_FLAG_META_KEY, false);
  }

  const [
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
    settingsList,
    demoMeta,
  ] = await Promise.all([
    getAllFromStore<CatalogProduct>(crop, 'catalog'),
    getAllFromStore<AreaMaster>(crop, 'areas'),
    getAllFromStore<AreaBudget>(crop, 'budgets'),
    getAllFromStore<NisiraEquivalence>(crop, 'equivalences'),
    getAllFromStore<RequestLine>(crop, 'requests'),
    getAllFromStore<NisiraUploadBatch>(crop, 'nisiraBatches'),
    getAllFromStore<ProcessedOcFile>(crop, 'ocFiles'),
    getAllFromStore<PurchaseOrderLine>(crop, 'ocLines'),
    getAllFromStore<PriceHistoryEntry>(crop, 'priceHistory'),
    getAllFromStore<RealStockEntry>(crop, 'realStock'),
    getAllFromStore<ProcessedRootFile>(crop, 'rootFiles'),
    getAllFromStore<AuditEntry>(crop, 'auditLogs'),
    getAllFromStore<AppSettings>(crop, 'settings'),
    getMeta(crop, DEMO_FLAG_META_KEY),
  ]);

  const cropDefaults = getDefaultSettingsForCrop(crop);
  const settings: AppSettings = {
    ...cropDefaults,
    ...(settingsList[0] ?? {}),
    ocMapping: { ...cropDefaults.ocMapping, ...(settingsList[0]?.ocMapping ?? {}) },
    realStockMapping: { ...cropDefaults.realStockMapping, ...(settingsList[0]?.realStockMapping ?? {}) },
  };

  return {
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
    auditLogs: auditLogs.sort((a, b) => b.timestamp.localeCompare(a.timestamp)),
    settings,
    isDemoData: Boolean(demoMeta?.value),
  };
}

export const DEFAULT_LINKED_META: RealWorkspaceMeta = {
  linked: false,
  rootFolderName: null,
  linkedAt: null,
  lastScanAt: null,
  mode: 'FOLDER',
};

export async function getLinkedWorkspaceMeta(): Promise<RealWorkspaceMeta> {
  try {
    const rec = await getMeta('UVA', LINKED_WORKSPACE_META_KEY);
    if (rec?.value && typeof rec.value === 'object') {
      return { ...DEFAULT_LINKED_META, ...(rec.value as Partial<RealWorkspaceMeta>) };
    }
  } catch {
    // ignore
  }
  return DEFAULT_LINKED_META;
}

export async function saveLinkedWorkspaceMeta(meta: RealWorkspaceMeta): Promise<void> {
  await putMeta('UVA', LINKED_WORKSPACE_META_KEY, meta);
}

export async function savePersistedRootDirHandle(
  handle: FileSystemDirectoryHandleLike | null
): Promise<void> {
  try {
    if (!handle) {
      await deleteMeta('UVA', ROOT_DIR_HANDLE_META_KEY);
      return;
    }
    await putMeta('UVA', ROOT_DIR_HANDLE_META_KEY, handle);
  } catch {
    // Some browsers or mock handles may not support structured-cloning directory handles
  }
}

export async function getPersistedRootDirHandle(): Promise<FileSystemDirectoryHandleLike | null> {
  try {
    const rec = await getMeta('UVA', ROOT_DIR_HANDLE_META_KEY);
    if (rec?.value && typeof rec.value === 'object' && 'name' in (rec.value as Record<string, unknown>)) {
      return rec.value as FileSystemDirectoryHandleLike;
    }
  } catch {
    // ignore
  }
  return null;
}

function hasLegacyDemoRecords(db: HydratedDatabase): boolean {
  if (db.isDemoData) return true;
  const startsDemo = (x: { id: string }) => typeof x.id === 'string' && x.id.startsWith('demo-');
  return (
    db.requests.some(startsDemo) ||
    db.ocLines.some(startsDemo) ||
    db.ocFiles.some(startsDemo) ||
    db.realStock.some(startsDemo) ||
    db.budgets.some(startsDemo) ||
    db.areas.some(startsDemo)
  );
}

export async function getRealWorkspaceSummary(): Promise<RealWorkspaceSummary> {
  const [uva, ara, linkedMeta, savedHandle] = await Promise.all([
    hydrateDatabase('UVA'),
    hydrateDatabase('ARANDANOS'),
    getLinkedWorkspaceMeta(),
    getPersistedRootDirHandle(),
  ]);

  // If legacy demo records from an earlier version (before Demo/Real isolation) are still present
  // in IndexedDB, purge them automatically so the user starts with a 100% clean unlinked workspace.
  if (hasLegacyDemoRecords(uva) || hasLegacyDemoRecords(ara)) {
    await Promise.all([
      clearToEmptyWorkspace('UVA', { resetLinkedMeta: true }),
      clearToEmptyWorkspace('ARANDANOS'),
    ]);
    return {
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
  }

  const catIds = new Set<string>([
    ...uva.catalog.map((c) => c.idProducto),
    ...ara.catalog.map((c) => c.idProducto),
  ]);
  const totalBudgets = uva.budgets.length + ara.budgets.length;
  const totalAreas = uva.areas.length + ara.areas.length;
  const totalRequests = uva.requests.length + ara.requests.length;
  const totalOcLines = uva.ocLines.length + ara.ocLines.length;
  const totalEquivalences = uva.equivalences.length + ara.equivalences.length;

  const inferredFolderName =
    linkedMeta.rootFolderName ||
    savedHandle?.name ||
    uva.settings.rootFolderName ||
    ara.settings.rootFolderName ||
    null;

  const hasAnyRealRecords =
    catIds.size > 0 ||
    totalBudgets > 0 ||
    totalAreas > 0 ||
    totalRequests > 0 ||
    totalOcLines > 0 ||
    uva.rootFiles.length > 0 ||
    ara.rootFiles.length > 0;

  const isLinked = Boolean(linkedMeta.linked || inferredFolderName || hasAnyRealRecords);

  return {
    isLinked,
    rootFolderName: inferredFolderName,
    lastScanAt: linkedMeta.lastScanAt,
    hasSavedDirHandle: Boolean(savedHandle),
    totalCatalog: catIds.size,
    totalBudgets,
    totalAreas,
    totalRequests,
    totalOcLines,
    totalEquivalences,
  };
}

export async function saveFullBackupToDb(crop: CropId, payload: FullBackupPayload): Promise<void> {
  await Promise.all([
    replaceStoreItems(crop, 'catalog', payload.catalog ?? []),
    replaceStoreItems(crop, 'areas', payload.areas ?? []),
    replaceStoreItems(crop, 'budgets', payload.budgets ?? []),
    replaceStoreItems(crop, 'equivalences', payload.equivalences ?? []),
    replaceStoreItems(crop, 'requests', payload.requests ?? []),
    replaceStoreItems(crop, 'nisiraBatches', payload.nisiraBatches ?? []),
    replaceStoreItems(crop, 'ocFiles', payload.ocFiles ?? []),
    replaceStoreItems(crop, 'ocLines', payload.ocLines ?? []),
    replaceStoreItems(crop, 'priceHistory', payload.priceHistory ?? []),
    replaceStoreItems(crop, 'realStock', payload.realStock ?? []),
    replaceStoreItems(crop, 'auditLogs', payload.auditLogs ?? []),
    replaceStoreItems(crop, 'settings', [
      { ...getDefaultSettingsForCrop(crop), ...(payload.settings ?? {}), id: 'default' },
    ]),
  ]);
  await putMeta(crop, SEED_META_KEY, true);
  await putMeta(crop, DEMO_FLAG_META_KEY, false);
}

export async function setDemoDataFlag(crop: CropId, isDemo: boolean): Promise<void> {
  await putMeta(crop, DEMO_FLAG_META_KEY, isDemo);
}

export async function resetToSeedData(crop: CropId): Promise<HydratedDatabase> {
  return buildDemoDatabaseSnapshot(crop);
}

/**
 * Wipes all data for a crop while preserving editable base NISIRA sede consumers,
 * leaving a 100% clean private real workspace ready to link the user's local folder.
 */
export async function clearToEmptyWorkspace(
  crop: CropId,
  options?: { resetLinkedMeta?: boolean }
): Promise<HydratedDatabase> {
  const empty = getEmptyWorkspaceForCrop(crop);
  const audit: AuditEntry[] = [
    {
      id: `aud-empty-${crop}-${Date.now()}`,
      timestamp: new Date().toISOString(),
      modulo: 'Sistema',
      accion: `Espacio real iniciado desde 0 (${CROP_LABELS[crop]})`,
      detalle: 'Entorno limpio sin datos de demostración. Listo para vincular carpeta local e incorporar maestros y solicitudes progresivamente.',
    },
  ];
  await Promise.all([
    replaceStoreItems(crop, 'catalog', empty.catalog),
    replaceStoreItems(crop, 'areas', empty.areas),
    replaceStoreItems(crop, 'budgets', empty.budgets),
    replaceStoreItems(crop, 'equivalences', empty.equivalences),
    replaceStoreItems(crop, 'requests', empty.requests),
    replaceStoreItems(crop, 'nisiraBatches', []),
    replaceStoreItems(crop, 'ocFiles', []),
    replaceStoreItems(crop, 'ocLines', []),
    replaceStoreItems(crop, 'priceHistory', []),
    replaceStoreItems(crop, 'realStock', []),
    replaceStoreItems(crop, 'rootFiles', []),
    replaceStoreItems(crop, 'auditLogs', audit),
    replaceStoreItems(crop, 'settings', [getDefaultSettingsForCrop(crop)]),
  ]);
  await putMeta(crop, SEED_META_KEY, true);
  await putMeta(crop, DEMO_FLAG_META_KEY, false);
  if (options?.resetLinkedMeta) {
    await saveLinkedWorkspaceMeta(DEFAULT_LINKED_META);
    await savePersistedRootDirHandle(null);
  }
  return hydrateDatabase(crop);
}
