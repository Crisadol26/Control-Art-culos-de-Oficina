import React, { useState } from 'react';
import {
  ArrowRight,
  BarChart3,
  BookOpen,
  ChevronLeft,
  ChevronRight,
  ClipboardCopy,
  Database,
  Download,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FolderOpen,
  FolderSync,
  Layers,
  Menu,
  Scale,
  Upload,
  X,
} from 'lucide-react';
import { AppStoreProvider, useAppStore } from './context/AppStore';
import { CROP_LABELS, CropId, ModuleId } from './core/types';
import { HomeGuideModule } from './components/HomeGuideModule';
import { DashboardModule } from './components/DashboardModule';
import { TemplateGeneratorModule } from './components/TemplateGeneratorModule';
import { ImportExportModule } from './components/ImportExportModule';
import { ConglomeratorModule } from './components/ConglomeratorModule';
import { NisiraUploadModule } from './components/NisiraUploadModule';
import { OcFolderModule } from './components/OcFolderModule';
import { StockReconciliationModule } from './components/StockReconciliationModule';
import { MastersSettingsModule } from './components/MastersSettingsModule';
import { ConfirmModal, ToastStack } from './components/ui/CommonUi';
import { downloadTextFile } from './services/fileSystemAccess';

interface NavItem {
  id: ModuleId;
  label: string;
  shortLabel: string;
  icon: React.ComponentType<{ className?: string }>;
}

const NAV_ITEMS: NavItem[] = [
  { id: 'dashboard', label: 'Dashboard Ejecutivo', shortLabel: 'Dashboard', icon: BarChart3 },
  { id: 'plantilla', label: 'Plantilla Usuarios', shortLabel: 'Plantilla', icon: FileSpreadsheet },
  { id: 'importar', label: 'Carpeta Raíz e Importar', shortLabel: 'Carpeta Raíz', icon: Upload },
  { id: 'conglomerador', label: 'Conglomerador', shortLabel: 'Conglomerador', icon: Layers },
  { id: 'nisira', label: 'Carga Masiva NISIRA', shortLabel: 'NISIRA', icon: ClipboardCopy },
  { id: 'ordenes_compra', label: 'Órdenes de Compra (OC)', shortLabel: 'OC y Precios', icon: FolderSync },
  { id: 'conciliacion', label: 'Conciliación Stock', shortLabel: 'Stock OC−Real', icon: Scale },
  { id: 'maestros', label: 'Maestros y Config.', shortLabel: 'Maestros', icon: Database },
];

function shouldAutoStart(): boolean {
  try {
    return new URLSearchParams(window.location.search).get('autostart') === '1';
  } catch {
    return false;
  }
}

const AppShell: React.FC = () => {
  const {
    ready,
    workspaceMode,
    realWorkspace,
    activeCrop,
    setActiveCrop,
    activeModule,
    setActiveModule,
    demoReadOnly,
    setDemoReadOnly,
    enterDemoMode,
    enterRealWorkspace,
    startFreshRealWorkspace,
    unlinkAndResetRealWorkspace,
    rootDirHandle,
    settings,
    toasts,
    dismissToast,
    exportFullBackupObject,
    notify,
  } = useAppStore();

  const [showLanding, setShowLanding] = useState(() => !shouldAutoStart());
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [mobileMenuOpen, setMobileMenuOpen] = useState(false);
  const [confirmUnlinkLanding, setConfirmUnlinkLanding] = useState(false);

  const currentNav = NAV_ITEMS.find((n) => n.id === activeModule) ?? NAV_ITEMS[0];
  const nextCrop: CropId = activeCrop === 'UVA' ? 'ARANDANOS' : 'UVA';

  const handleQuickBackup = () => {
    const payload = exportFullBackupObject();
    downloadTextFile(
      JSON.stringify(payload, null, 2),
      `ControlUtiles_NISIRA_${activeCrop}_Backup_${new Date().toISOString().slice(0, 10)}.json`,
      'application/json;charset=utf-8'
    );
    notify(`Respaldo JSON offline de ${CROP_LABELS[activeCrop]} descargado.`, 'success');
  };

  const handleSelectNav = (id: ModuleId) => {
    setActiveModule(id);
    setMobileMenuOpen(false);
  };

  const handleEnterRealSystem = async () => {
    await enterRealWorkspace();
    setActiveModule('dashboard');
    setShowLanding(false);
  };

  const handleStartLinkFolderFromZero = async () => {
    await startFreshRealWorkspace({ markAsLinkedManual: false });
    setActiveModule('importar');
    setShowLanding(false);
  };

  const handleOpenLinkFolderExisting = async () => {
    await enterRealWorkspace();
    setActiveModule('importar');
    setShowLanding(false);
  };

  const handleStartEmptyManual = async () => {
    await startFreshRealWorkspace({ markAsLinkedManual: true });
    setActiveModule('dashboard');
    setShowLanding(false);
  };

  const handleEnterDemo = (readOnly = false) => {
    enterDemoMode(readOnly);
    setActiveModule('dashboard');
    setShowLanding(false);
  };

  if (showLanding) {
    return (
      <>
        <HomeGuideModule
          realWorkspace={realWorkspace}
          onEnterRealSystem={() => void handleEnterRealSystem()}
          onStartLinkFolderFromZero={() => void handleStartLinkFolderFromZero()}
          onOpenLinkFolderExisting={() => void handleOpenLinkFolderExisting()}
          onStartEmptyManual={() => void handleStartEmptyManual()}
          onUnlinkWorkspace={() => setConfirmUnlinkLanding(true)}
          onEnterDemo={() => handleEnterDemo(false)}
          onEnterDemoReadOnly={() => handleEnterDemo(true)}
          onNotify={notify}
        />
        <ConfirmModal
          open={confirmUnlinkLanding}
          title="Desvincular carpeta y reiniciar desde 0"
          message="Se borrará la memoria de la carpeta vinculada y los datos guardados en el navegador (tus archivos locales en tu PC nunca se modifican). Volverás a ver los 2 apartados iniciales."
          confirmLabel="Sí, desvincular y limpiar"
          destructive
          onCancel={() => setConfirmUnlinkLanding(false)}
          onConfirm={async () => {
            setConfirmUnlinkLanding(false);
            await unlinkAndResetRealWorkspace();
          }}
        />
        <ToastStack toasts={toasts} onDismiss={dismissToast} />
      </>
    );
  }

  const activeFolderLabel =
    workspaceMode === 'DEMO'
      ? 'Vincular Carpeta Real'
      : rootDirHandle?.name || realWorkspace.rootFolderName || settings.rootFolderName || 'Vincular Carpeta';

  return (
    <div className="flex min-h-screen bg-slate-50 text-slate-900">
      {/* Mobile Sidebar Drawer Backdrop */}
      {mobileMenuOpen && (
        <div
          className="fixed inset-0 z-40 bg-slate-900/40 lg:hidden"
          onClick={() => setMobileMenuOpen(false)}
          aria-hidden="true"
        />
      )}

      {/* Collapsible Sidebar */}
      <aside
        className={`fixed inset-y-0 left-0 z-50 flex flex-col border-r border-slate-200 bg-[#0F2942] text-slate-100 transition-transform duration-200 lg:static lg:translate-x-0 ${
          mobileMenuOpen ? 'translate-x-0' : '-translate-x-full'
        } ${sidebarCollapsed ? 'lg:w-16' : 'w-64'}`}
        aria-label="Navegación principal"
      >
        {/* Brand Header */}
        <div className="flex h-14 items-center justify-between border-b border-slate-700/70 px-4">
          {!sidebarCollapsed && (
            <button
              type="button"
              onClick={() => setShowLanding(true)}
              title="Volver a la portada y guía de estructura"
              className="text-sm font-bold tracking-tight text-white hover:text-teal-300 transition-colors whitespace-nowrap truncate text-left"
            >
              ControlÚtiles NISIRA
            </button>
          )}
          <button
            type="button"
            onClick={() => setSidebarCollapsed((c) => !c)}
            aria-label={sidebarCollapsed ? 'Expandir barra lateral' : 'Colapsar barra lateral'}
            className="hidden lg:inline-flex h-8 w-8 items-center justify-center rounded-md text-slate-300 hover:bg-slate-800 hover:text-white"
          >
            {sidebarCollapsed ? <ChevronRight className="h-4 w-4" /> : <ChevronLeft className="h-4 w-4" />}
          </button>
          <button
            type="button"
            onClick={() => setMobileMenuOpen(false)}
            aria-label="Cerrar menú"
            className="lg:hidden inline-flex h-8 w-8 items-center justify-center rounded-md text-slate-300 hover:bg-slate-800 hover:text-white"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        {/* Crop Switcher (Uva / Arándanos) */}
        <div className="border-b border-slate-700/70 px-3 py-3">
          {!sidebarCollapsed ? (
            <div className="space-y-1.5">
              <span className="block text-[11px] font-medium text-slate-400 px-0.5">
                Cultivo activo
              </span>
              <div
                className="grid grid-cols-2 gap-1 rounded-md bg-slate-900/60 p-1"
                role="group"
                aria-label="Selector de cultivo"
              >
                <button
                  type="button"
                  aria-pressed={activeCrop === 'UVA'}
                  onClick={() => setActiveCrop('UVA')}
                  className={`rounded px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                    activeCrop === 'UVA'
                      ? 'bg-white text-[#0F2942] shadow-sm'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  Uva
                </button>
                <button
                  type="button"
                  aria-pressed={activeCrop === 'ARANDANOS'}
                  onClick={() => setActiveCrop('ARANDANOS')}
                  className={`rounded px-2.5 py-1.5 text-xs font-semibold transition-colors whitespace-nowrap ${
                    activeCrop === 'ARANDANOS'
                      ? 'bg-white text-[#0F2942] shadow-sm'
                      : 'text-slate-300 hover:text-white'
                  }`}
                >
                  Arándanos
                </button>
              </div>
            </div>
          ) : (
            <button
              type="button"
              onClick={() => setActiveCrop(nextCrop)}
              title={`Cultivo actual: ${CROP_LABELS[activeCrop]}. Clic para cambiar a ${CROP_LABELS[nextCrop]}`}
              aria-label={`Cambiar cultivo a ${CROP_LABELS[nextCrop]}`}
              className="mx-auto flex h-9 w-9 items-center justify-center rounded-md bg-slate-800 text-[11px] font-bold text-white hover:bg-teal-700"
            >
              {activeCrop === 'UVA' ? 'UV' : 'AR'}
            </button>
          )}
        </div>

        {/* Navigation Links */}
        <nav className="flex-1 overflow-y-auto py-3 px-2 space-y-1">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const active = activeModule === item.id;
            return (
              <button
                key={item.id}
                type="button"
                onClick={() => handleSelectNav(item.id)}
                title={sidebarCollapsed ? item.label : undefined}
                aria-current={active ? 'page' : undefined}
                className={`flex w-full items-center gap-3 rounded-md px-3 py-2.5 text-left text-xs font-medium transition-colors whitespace-nowrap ${
                  active
                    ? 'bg-teal-700 text-white'
                    : 'text-slate-300 hover:bg-slate-800/80 hover:text-white'
                } ${sidebarCollapsed ? 'lg:justify-center lg:px-0' : ''}`}
              >
                <Icon className="h-4 w-4 shrink-0" aria-hidden="true" />
                {!sidebarCollapsed && <span className="truncate">{item.label}</span>}
              </button>
            );
          })}
        </nav>

        {/* Quiet Footer */}
        {!sidebarCollapsed && (
          <div className="border-t border-slate-700/70 px-3 py-2.5 space-y-1.5">
            <button
              type="button"
              data-testid="sidebar-back-to-landing-btn"
              onClick={() => setShowLanding(true)}
              className="flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-[11px] font-medium text-slate-300 hover:bg-slate-800 hover:text-white transition-colors"
            >
              <BookOpen className="h-3.5 w-3.5 shrink-0 text-teal-400" />
              <span>Portada y guía de carpetas</span>
            </button>
            <div className="px-2 text-[10px] text-slate-400 truncate" data-testid="sidebar-workspace-status">
              {workspaceMode === 'DEMO'
                ? `Entorno: Demo aislada (${CROP_LABELS[activeCrop]})`
                : `Entorno Real · ${realWorkspace.rootFolderName || 'Desde 0'}`}
            </div>
          </div>
        )}
      </aside>

      {/* Main Content Area */}
      <div className="flex min-w-0 flex-1 flex-col">
        {/* Clean Single-Row Top Bar */}
        <header className="sticky top-0 z-30 flex h-14 items-center justify-between gap-4 border-b border-slate-200 bg-white px-4 sm:px-6">
          <div className="flex items-center gap-3 min-w-0">
            <button
              type="button"
              onClick={() => setMobileMenuOpen(true)}
              aria-label="Abrir menú de navegación"
              className="lg:hidden inline-flex h-9 w-9 items-center justify-center rounded-md border border-slate-200 text-slate-700 hover:bg-slate-50"
            >
              <Menu className="h-4 w-4" />
            </button>
            <div className="flex items-center gap-2 text-sm min-w-0">
              <span className="hidden sm:inline font-semibold text-slate-900 whitespace-nowrap">
                ControlÚtiles NISIRA
              </span>
              <span className="hidden sm:inline text-slate-300" aria-hidden="true">
                /
              </span>
              <button
                type="button"
                onClick={() => setActiveCrop(nextCrop)}
                title={`Cambiar a cultivo ${CROP_LABELS[nextCrop]}`}
                className="font-semibold text-teal-800 hover:text-teal-950 hover:underline whitespace-nowrap shrink-0"
                data-testid="topbar-crop-indicator"
              >
                {CROP_LABELS[activeCrop]}
              </button>
              <span className="text-slate-300" aria-hidden="true">
                /
              </span>
              <h1 className="text-sm font-medium text-slate-600 truncate">
                {currentNav.label}
              </h1>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={() => {
                if (workspaceMode === 'DEMO') {
                  if (realWorkspace.isLinked) void handleOpenLinkFolderExisting();
                  else void handleStartLinkFolderFromZero();
                } else {
                  setActiveModule('importar');
                }
              }}
              className="hidden sm:inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <FolderOpen className="h-3.5 w-3.5 text-teal-700" />
              {activeFolderLabel}
            </button>
            <button
              type="button"
              onClick={handleQuickBackup}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
            >
              <Download className="h-3.5 w-3.5" />
              Respaldo JSON
            </button>
          </div>
        </header>

        {/* Demo Sandbox Strip (ONLY shown when inside DEMO mode — never shown in REAL workspace) */}
        {ready && workspaceMode === 'DEMO' && (
          <div
            className="border-b border-amber-200 bg-amber-50/80 px-4 py-2 sm:px-6"
            data-testid="demo-portfolio-bar"
          >
            <div className="mx-auto flex max-w-[1600px] flex-wrap items-center justify-between gap-2 text-xs">
              <div className="text-amber-950">
                <strong className="font-semibold">Entorno Demo (Portafolio):</strong>{' '}
                {demoReadOnly
                  ? 'Solo lectura activo con datos ficticios. Tu espacio real no se modifica.'
                  : 'Mostrando datos 100% ficticios en sandbox aislado (tus datos reales están protegidos aparte).'}
              </div>
              <div className="flex flex-wrap items-center gap-2 shrink-0">
                <button
                  type="button"
                  data-testid="toggle-demo-readonly-btn"
                  onClick={() => setDemoReadOnly(!demoReadOnly)}
                  className={`inline-flex items-center gap-1.5 rounded-md border px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                    demoReadOnly
                      ? 'border-amber-700 bg-amber-700 text-white hover:bg-amber-800'
                      : 'border-amber-300 bg-white text-amber-900 hover:bg-amber-100'
                  }`}
                >
                  {demoReadOnly ? <EyeOff className="h-3.5 w-3.5" /> : <Eye className="h-3.5 w-3.5" />}
                  {demoReadOnly ? 'Salir de solo lectura' : 'Solo lectura'}
                </button>
                {realWorkspace.isLinked ? (
                  <button
                    type="button"
                    data-testid="demo-bar-go-real-btn"
                    onClick={() => void handleEnterRealSystem()}
                    className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-2.5 py-1 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap"
                  >
                    Ir a mi sistema real
                    <ArrowRight className="h-3.5 w-3.5" />
                  </button>
                ) : (
                  <button
                    type="button"
                    data-testid="demo-bar-link-zero-btn"
                    onClick={() => void handleStartLinkFolderFromZero()}
                    className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-2.5 py-1 text-xs font-medium text-white hover:bg-[#173b5c] whitespace-nowrap"
                  >
                    <FolderOpen className="h-3.5 w-3.5" />
                    Vincular mi carpeta desde 0
                  </button>
                )}
              </div>
            </div>
          </div>
        )}

        {/* Viewport Content */}
        <main className="flex-1 p-4 sm:p-6 max-w-[1600px] w-full mx-auto">
          {!ready ? (
            <div className="space-y-4 py-8">
              <div className="h-8 w-64 rounded bg-slate-200 animate-pulse" />
              <div className="grid grid-cols-1 gap-4 sm:grid-cols-4">
                {[1, 2, 3, 4].map((i) => (
                  <div key={i} className="h-24 rounded-lg bg-slate-200 animate-pulse" />
                ))}
              </div>
            </div>
          ) : (
            <>
              {activeModule === 'dashboard' && <DashboardModule />}
              {activeModule === 'plantilla' && <TemplateGeneratorModule />}
              {activeModule === 'importar' && <ImportExportModule />}
              {activeModule === 'conglomerador' && <ConglomeratorModule />}
              {activeModule === 'nisira' && <NisiraUploadModule />}
              {activeModule === 'ordenes_compra' && <OcFolderModule />}
              {activeModule === 'conciliacion' && <StockReconciliationModule />}
              {activeModule === 'maestros' && <MastersSettingsModule />}
            </>
          )}
        </main>
      </div>

      <ToastStack toasts={toasts} onDismiss={dismissToast} />
    </div>
  );
};

export default function App() {
  return (
    <AppStoreProvider>
      <AppShell />
    </AppStoreProvider>
  );
}
