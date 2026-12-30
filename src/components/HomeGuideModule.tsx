import React, { useState } from 'react';
import {
  ArrowRight,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  ClipboardCopy,
  Download,
  Eye,
  FolderCheck,
  FolderOpen,
  FolderTree,
  Play,
  ShieldCheck,
  Sparkles,
  Terminal,
  Trash2,
} from 'lucide-react';
import { RealWorkspaceSummary } from '../core/types';
import { formatDatePe } from '../core/calculations';
import { copyToClipboardSmart, downloadTextFile } from '../services/fileSystemAccess';

const FOLDER_TREE_TEXT = `UTILES_OFICINA_2026/
├── 00_MAESTROS/
│   ├── Presupuesto_Campana_27_28.xlsx   # Presupuesto Abr→Mar por área
│   ├── Catalogo_Utiles_NISIRA.xlsx      # Catálogo (12 díg., U.M., precio)
│   └── Equivalencias_Consumidores.xlsx  # (Opcional) Sede/Área → Consumidor
│
├── 01_PEDIDO_1/
│   ├── 01_SOLICITUDES/                  # Excel unificado (7 Uva + PISCO)
│   ├── 02_REQUERIMIENTOS_RQ/            # Respaldos de salida almacén (RQ)
│   └── 03_ORDENES_DE_COMPRA/            # OC NISIRA (.pdf oficial, .xlsx o .csv)
│
├── 02_PEDIDO_2/
│   ├── 01_SOLICITUDES/
│   ├── 02_REQUERIMIENTOS_RQ/
│   └── 03_ORDENES_DE_COMPRA/
│
├── 03_PEDIDO_3/
│   ├── 01_SOLICITUDES/
│   ├── 02_REQUERIMIENTOS_RQ/
│   └── 03_ORDENES_DE_COMPRA/
│
├── 04_PEDIDO_4/
│   ├── 01_SOLICITUDES/
│   ├── 02_REQUERIMIENTOS_RQ/
│   └── 03_ORDENES_DE_COMPRA/
│
└── 05_EXCEPCIONES_EXTRAS/               # Urgencias (descuenta del ppto)
    ├── 01_SOLICITUDES/
    ├── 02_REQUERIMIENTOS_RQ/
    └── 03_ORDENES_DE_COMPRA/`;

const SCRIPT_WINDOWS_PS = `# PowerShell — Crea la estructura completa UTILES_OFICINA_2026
$root = "UTILES_OFICINA_2026"
$folders = @(
  "$root\\00_MAESTROS",
  "$root\\01_PEDIDO_1\\01_SOLICITUDES", "$root\\01_PEDIDO_1\\02_REQUERIMIENTOS_RQ", "$root\\01_PEDIDO_1\\03_ORDENES_DE_COMPRA",
  "$root\\02_PEDIDO_2\\01_SOLICITUDES", "$root\\02_PEDIDO_2\\02_REQUERIMIENTOS_RQ", "$root\\02_PEDIDO_2\\03_ORDENES_DE_COMPRA",
  "$root\\03_PEDIDO_3\\01_SOLICITUDES", "$root\\03_PEDIDO_3\\02_REQUERIMIENTOS_RQ", "$root\\03_PEDIDO_3\\03_ORDENES_DE_COMPRA",
  "$root\\04_PEDIDO_4\\01_SOLICITUDES", "$root\\04_PEDIDO_4\\02_REQUERIMIENTOS_RQ", "$root\\04_PEDIDO_4\\03_ORDENES_DE_COMPRA",
  "$root\\05_EXCEPCIONES_EXTRAS\\01_SOLICITUDES", "$root\\05_EXCEPCIONES_EXTRAS\\02_REQUERIMIENTOS_RQ", "$root\\05_EXCEPCIONES_EXTRAS\\03_ORDENES_DE_COMPRA"
)
$folders | ForEach-Object { New-Item -ItemType Directory -Force -Path $_ | Out-Null }
Write-Host "Estructura $root creada correctamente."`;

const SCRIPT_UNIX_SH = `# macOS / Linux / Git Bash — Crea la estructura completa UTILES_OFICINA_2026
mkdir -p UTILES_OFICINA_2026/00_MAESTROS \\
  UTILES_OFICINA_2026/{01_PEDIDO_1,02_PEDIDO_2,03_PEDIDO_3,04_PEDIDO_4,05_EXCEPCIONES_EXTRAS}/{01_SOLICITUDES,02_REQUERIMIENTOS_RQ,03_ORDENES_DE_COMPRA}
echo "Estructura UTILES_OFICINA_2026 creada correctamente."`;

const README_GUIDE_TXT = `GUÍA DE ESTRUCTURA LOCAL — CONTROLÚTILES NISIRA (100% OFFLINE)
================================================================

1. ESTRUCTURA EXACTA DE LA CARPETA RAÍZ
---------------------------------------
${FOLDER_TREE_TEXT}

Nota: Puedes empezar teniendo únicamente 00_MAESTROS/ (presupuesto, catálogo y equivalencias)
y sumar las solicitudes, RQ y OC poco a poco cuando comience la campaña.

2. COLUMNAS QUE LEE AUTOMÁTICAMENTE CADA ARCHIVO
------------------------------------------------
A) 00_MAESTROS / Presupuesto de Campaña (.xlsx o .csv)
   Columnas: CULTIVO (UVA | ARANDANOS), AREA, GERENCIA, PRESUPUESTO_USD (o PRESUPUESTO_PEN), CAMPANA (ej. 27_28)

B) 00_MAESTROS / Catálogo Maestro o BD FORMATO (.xlsx o .csv)
   Columnas: IDPRODUCTO (12 dígitos texto), DSC_PRODUCTO, IDMEDIDA (TRIM automático), PRECIOMEX, MONEDA (USD | PEN)

C) 00_MAESTROS / Equivalencias NISIRA (Opcional)
   Columnas: SEDE, AREA (* o nombre exacto), COD_CONSUMIDOR_RQ, COD_CONSUMIDOR_COMPRA, PARTIDA_PRESUPUESTAL (16 dígitos)

D) XX_* / 01_SOLICITUDES / Libro Excel Unificado de Usuarios
   7 hojas Uva (sin ADM; LA ESPERANZA con desplegable 1/2/3) + 1 hoja PISCU/PISCO para Arándanos (Campo / Packing).

E) XX_* / 03_ORDENES_DE_COMPRA / Órdenes de Compra de NISIRA (.pdf oficial, .xlsx o .csv)
   PDF NISIRA: lectura automática de Nro OC, Fecha, Proveedor, Código, Descripción, U.M., Cantidad, P.Unitario (4 dec.), Moneda e IGV (18%).
   Excel/CSV: NRO_OC, FECHA, PROVEEDOR, CODIGO, DESCRIPCION, UM, CANTIDAD, PRECIO_UNIT, MONEDA, IGV_INCLUIDO, CONSUMIDOR, AREA
`;

type TreeViewTab = 'TREE' | 'WINDOWS' | 'MAC_LINUX';

interface LandingScreenProps {
  realWorkspace: RealWorkspaceSummary;
  onEnterRealSystem: () => void;
  onStartLinkFolderFromZero: () => void;
  onOpenLinkFolderExisting: () => void;
  onStartEmptyManual: () => void;
  onUnlinkWorkspace: () => void;
  onEnterDemo: () => void;
  onEnterDemoReadOnly: () => void;
  onNotify: (text: string, tone?: 'success' | 'info' | 'warning' | 'error') => void;
}

export const HomeGuideModule: React.FC<LandingScreenProps> = ({
  realWorkspace,
  onEnterRealSystem,
  onStartLinkFolderFromZero,
  onOpenLinkFolderExisting,
  onStartEmptyManual,
  onUnlinkWorkspace,
  onEnterDemo,
  onEnterDemoReadOnly,
  onNotify,
}) => {
  const [codeTab, setCodeTab] = useState<TreeViewTab>('TREE');
  const [showSchemaTable, setShowSchemaTable] = useState(false);

  const activeSnippet =
    codeTab === 'TREE'
      ? FOLDER_TREE_TEXT
      : codeTab === 'WINDOWS'
        ? SCRIPT_WINDOWS_PS
        : SCRIPT_UNIX_SH;

  const handleCopySnippet = async () => {
    const ok = await copyToClipboardSmart(activeSnippet);
    onNotify(
      ok
        ? codeTab === 'TREE'
          ? 'Árbol de carpetas copiado al portapapeles.'
          : 'Script para crear carpetas copiado al portapapeles.'
        : 'No se pudo copiar al portapapeles.',
      ok ? 'success' : 'error'
    );
  };

  const handleDownloadGuide = () => {
    downloadTextFile(
      README_GUIDE_TXT,
      'GUIA_ESTRUCTURA_UTILES_OFICINA_2026.txt',
      'text/plain;charset=utf-8'
    );
    onNotify('Guía de estructura descargada (.txt).', 'success');
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* Minimal Clean Landing Header */}
      <header className="border-b border-slate-200 bg-white">
        <div className="mx-auto flex h-16 max-w-6xl items-center justify-between px-5 sm:px-8">
          <div className="flex items-center gap-3">
            <div className="h-8 w-8 rounded-md bg-[#0F2942] flex items-center justify-center text-white font-bold text-xs tracking-tight">
              CU
            </div>
            <div>
              <div className="text-sm font-bold tracking-tight text-[#0F2942]">
                ControlÚtiles NISIRA
              </div>
              <div className="text-[11px] text-slate-500">
                100% Offline-First · Sin servidor externo
              </div>
            </div>
          </div>

          <div className="flex items-center gap-2">
            {realWorkspace.isLinked ? (
              <button
                type="button"
                data-testid="landing-header-enter-btn"
                onClick={onEnterRealSystem}
                className="inline-flex items-center gap-1.5 rounded-md bg-[#0F2942] px-4 py-2 text-xs font-semibold text-white hover:bg-[#173b5c] transition-colors whitespace-nowrap"
              >
                Ingresar al sistema
                <ArrowRight className="h-3.5 w-3.5" />
              </button>
            ) : (
              <button
                type="button"
                data-testid="landing-header-demo-btn"
                onClick={onEnterDemo}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-semibold text-slate-700 hover:bg-slate-100 transition-colors whitespace-nowrap"
              >
                Ver Demo
                <ArrowRight className="h-3.5 w-3.5" />
              </button>
            )}
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="flex-1 mx-auto w-full max-w-6xl px-5 py-10 sm:px-8 sm:py-12 space-y-10">
        {/* Clean Hero Section */}
        <section className="max-w-3xl space-y-4">
          <div className="inline-flex items-center gap-2 text-xs font-semibold text-teal-800">
            <ShieldCheck className="h-4 w-4 shrink-0" />
            <span>Privacidad total para portafolio: Demo aislada y cero datos reales en el repositorio</span>
          </div>

          <h1 className="text-3xl font-bold tracking-tight text-[#0F2942] sm:text-4xl leading-tight">
            Gestión de útiles e insumos agrícolas integrada con NISIRA
          </h1>

          <p className="text-sm sm:text-base text-slate-600 leading-relaxed">
            Centraliza solicitudes de <strong>Uva</strong> y <strong>Arándanos</strong> en un solo archivo Excel,
            genera cargas masivas TSV para NISIRA (RQ y Compras), actualiza precios reales desde Órdenes de Compra y
            controla el presupuesto de campaña (<strong>Abril → Marzo</strong>) leyendo directamente desde tu carpeta
            local.
          </p>
        </section>

        {/* Dynamic Entry Section: Memory-Aware (3 buttons if linked, or 2 clear apartados if starting from scratch) */}
        {realWorkspace.isLinked ? (
          <section
            data-testid="landing-linked-memory-card"
            className="rounded-xl border border-teal-200 bg-white p-6 space-y-5"
          >
            <div className="flex flex-col gap-3 sm:flex-row sm:items-start sm:justify-between">
              <div className="space-y-1">
                <div className="inline-flex items-center gap-2 text-xs font-semibold text-teal-800">
                  <FolderCheck className="h-4 w-4 shrink-0" />
                  <span>Espacio real recordado en este navegador</span>
                </div>
                <h2 className="text-lg font-bold text-[#0F2942]">
                  {realWorkspace.rootFolderName
                    ? `Carpeta vinculada: ${realWorkspace.rootFolderName}`
                    : 'Espacio real configurado desde 0'}
                </h2>
                <p className="text-xs text-slate-600">
                  Tus datos reales viven únicamente en tu navegador (IndexedDB), totalmente separados de la Demo.
                  {realWorkspace.lastScanAt ? ` Última sincronización: ${formatDatePe(realWorkspace.lastScanAt)}.` : ''}
                </p>
              </div>

              <div className="flex flex-wrap gap-3 text-xs tabular-nums bg-slate-50 border border-slate-200 rounded-lg px-4 py-2.5 shrink-0">
                <div>
                  <span className="text-slate-500 block text-[11px]">Presupuestos</span>
                  <strong className="font-mono-num text-slate-900">{realWorkspace.totalBudgets}</strong>
                </div>
                <div className="border-l border-slate-200 pl-3">
                  <span className="text-slate-500 block text-[11px]">Catálogo</span>
                  <strong className="font-mono-num text-slate-900">{realWorkspace.totalCatalog}</strong>
                </div>
                <div className="border-l border-slate-200 pl-3">
                  <span className="text-slate-500 block text-[11px]">Solicitudes</span>
                  <strong className="font-mono-num text-slate-900">{realWorkspace.totalRequests}</strong>
                </div>
                <div className="border-l border-slate-200 pl-3">
                  <span className="text-slate-500 block text-[11px]">OCs</span>
                  <strong className="font-mono-num text-slate-900">{realWorkspace.totalOcLines}</strong>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-3 pt-1">
              <button
                type="button"
                data-testid="landing-enter-real-btn"
                onClick={onEnterRealSystem}
                className="inline-flex items-center gap-2 rounded-md bg-[#0F2942] px-5 py-2.5 text-sm font-semibold text-white hover:bg-[#173b5c] transition-colors whitespace-nowrap"
              >
                Ingresar al sistema
                <ArrowRight className="h-4 w-4" />
              </button>

              <button
                type="button"
                data-testid="landing-relink-folder-btn"
                onClick={onOpenLinkFolderExisting}
                className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-100 transition-colors whitespace-nowrap"
              >
                <FolderOpen className="h-4 w-4 text-teal-700" />
                Vincular carpeta
              </button>

              <button
                type="button"
                data-testid="landing-open-demo-btn"
                onClick={onEnterDemo}
                className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2.5 text-sm font-medium text-slate-700 hover:bg-slate-100 transition-colors whitespace-nowrap"
              >
                <Eye className="h-4 w-4 text-slate-600" />
                Demo
              </button>

              <button
                type="button"
                data-testid="landing-unlink-btn"
                onClick={onUnlinkWorkspace}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-3 py-2.5 text-xs font-medium text-slate-500 hover:border-red-200 hover:bg-red-50 hover:text-red-700 transition-colors whitespace-nowrap ml-auto"
              >
                <Trash2 className="h-3.5 w-3.5" />
                Desvincular y empezar desde 0
              </button>
            </div>
          </section>
        ) : (
          <section
            data-testid="landing-two-paths"
            className="grid grid-cols-1 gap-5 md:grid-cols-2"
          >
            {/* Apartado 1: Demo */}
            <div className="rounded-xl border border-slate-200 bg-white p-6 flex flex-col justify-between gap-5">
              <div className="space-y-2.5">
                <div className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-800">
                  <Sparkles className="h-4 w-4 shrink-0" />
                  <span>Apartado 1 · Entorno de Demostración</span>
                </div>
                <h2 className="text-lg font-bold text-slate-900">
                  Explorar la Demo (Portafolio)
                </h2>
                <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                  Recorre el flujo completo con datos 100% ficticios (presupuesto, solicitudes de Uva y Arándanos,
                  cargas TSV para NISIRA y Órdenes de Compra) para ver cómo funciona el sistema. Se ejecuta aislado
                  en memoria y nunca se mezcla con tu carpeta real.
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  data-testid="landing-enter-demo-btn"
                  onClick={onEnterDemo}
                  className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-slate-900 px-4 py-2.5 text-xs sm:text-sm font-semibold text-white hover:bg-slate-800 transition-colors whitespace-nowrap"
                >
                  <Play className="h-3.5 w-3.5" />
                  Ingresar a la Demo
                </button>
                <button
                  type="button"
                  data-testid="landing-portfolio-readonly-btn"
                  onClick={onEnterDemoReadOnly}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2.5 text-xs sm:text-sm font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
                >
                  <Eye className="h-4 w-4 text-slate-600" />
                  Solo lectura
                </button>
              </div>
            </div>

            {/* Apartado 2: Mi Espacio Real desde 0 */}
            <div className="rounded-xl border-2 border-[#0F2942]/25 bg-white p-6 flex flex-col justify-between gap-5">
              <div className="space-y-2.5">
                <div className="inline-flex items-center gap-1.5 text-xs font-semibold text-teal-800">
                  <FolderOpen className="h-4 w-4 shrink-0" />
                  <span>Apartado 2 · Uso Real desde 0</span>
                </div>
                <h2 className="text-lg font-bold text-[#0F2942]">
                  Vincular mi carpeta de útiles desde 0
                </h2>
                <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
                  Elimina por completo la demostración y carga únicamente tus archivos reales. Puedes empezar hoy solo
                  con <code className="font-mono text-xs bg-slate-100 px-1 rounded">00_MAESTROS/</code> (presupuesto,
                  catálogo y equivalencias) e ir agregando solicitudes y OC poco a poco durante la campaña. El sistema
                  recordará tu vinculación al volver.
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  data-testid="landing-link-folder-zero-btn"
                  onClick={onStartLinkFolderFromZero}
                  className="inline-flex items-center gap-2 rounded-md bg-[#0F2942] px-4 py-2.5 text-xs sm:text-sm font-semibold text-white hover:bg-[#173b5c] transition-colors whitespace-nowrap"
                >
                  <FolderOpen className="h-4 w-4" />
                  Vincular carpeta desde 0
                  <ArrowRight className="h-4 w-4" />
                </button>
                <button
                  type="button"
                  data-testid="landing-start-empty-manual-btn"
                  onClick={onStartEmptyManual}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2.5 text-xs sm:text-sm font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
                >
                  Empezar vacío sin carpeta
                </button>
              </div>
            </div>
          </section>
        )}

        {/* Folder Structure Guide Card */}
        <section
          data-testid="landing-folder-guide"
          className="rounded-xl border border-slate-200 bg-white overflow-hidden"
        >
          <div className="border-b border-slate-200 px-6 py-5 flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
            <div>
              <h2 className="text-base font-semibold text-slate-900 flex items-center gap-2">
                <FolderTree className="h-4 w-4 text-teal-700" />
                ¿Cómo debe estar estructurada la carpeta local para que la app lea todo correctamente?
              </h2>
              <p className="text-xs text-slate-500 mt-1">
                Guía de referencia para uso real o portafolio: organiza tus archivos privados dentro de una carpeta raíz
                como <code className="font-mono text-slate-700">UTILES_OFICINA_2026/</code> con estos nombres exactos.
              </p>
            </div>
            <div className="flex items-center gap-2 shrink-0">
              <button
                type="button"
                data-testid="landing-copy-tree-btn"
                onClick={handleCopySnippet}
                className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
              >
                <ClipboardCopy className="h-3.5 w-3.5" />
                Copiar
              </button>
              <button
                type="button"
                data-testid="landing-download-guide-btn"
                onClick={handleDownloadGuide}
                className="inline-flex items-center gap-1.5 rounded-md bg-teal-700 px-3 py-1.5 text-xs font-medium text-white hover:bg-teal-800 whitespace-nowrap"
              >
                <Download className="h-3.5 w-3.5" />
                Descargar Guía (.txt)
              </button>
            </div>
          </div>

          <div className="grid grid-cols-1 lg:grid-cols-12 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
            {/* Left: Visual Tree / OS Scripts */}
            <div className="p-6 space-y-4 lg:col-span-7">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="inline-flex rounded-md bg-slate-100 p-1 text-xs">
                  <button
                    type="button"
                    onClick={() => setCodeTab('TREE')}
                    className={`rounded px-3 py-1 font-medium whitespace-nowrap ${
                      codeTab === 'TREE' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Árbol de carpetas
                  </button>
                  <button
                    type="button"
                    onClick={() => setCodeTab('WINDOWS')}
                    className={`inline-flex items-center gap-1 rounded px-3 py-1 font-medium whitespace-nowrap ${
                      codeTab === 'WINDOWS' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    <Terminal className="h-3 w-3" />
                    Windows (PowerShell)
                  </button>
                  <button
                    type="button"
                    onClick={() => setCodeTab('MAC_LINUX')}
                    className={`inline-flex items-center gap-1 rounded px-3 py-1 font-medium whitespace-nowrap ${
                      codeTab === 'MAC_LINUX' ? 'bg-white text-slate-900 shadow-sm' : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    <Terminal className="h-3 w-3" />
                    Mac / Linux
                  </button>
                </div>
                <span className="text-[11px] text-slate-500">
                  Extensible a cualquier <code className="font-mono">XX_*</code> (ej. <code className="font-mono">06_PEDIDO_5</code>)
                </span>
              </div>

              <pre className="overflow-x-auto rounded-lg border border-slate-800 bg-slate-950 p-4 font-mono text-[11.5px] leading-relaxed text-slate-100">
                <code>{activeSnippet}</code>
              </pre>
            </div>

            {/* Right: Key Reading Rules */}
            <div className="p-6 space-y-4 lg:col-span-5 bg-slate-50/40">
              <h3 className="text-xs font-bold uppercase tracking-wider text-slate-500">
                Reglas de lectura automática
              </h3>

              <ul className="space-y-3.5 text-xs text-slate-700 leading-relaxed">
                <li className="flex items-start gap-2.5">
                  <CheckCircle2 className="h-4 w-4 text-teal-700 shrink-0 mt-0.5" />
                  <div>
                    <strong className="text-slate-900">Empieza solo con 00_MAESTROS/:</strong> puedes vincular tu
                    carpeta teniendo únicamente tu presupuesto anual (Abril → Marzo), tu catálogo maestro (
                    <code className="font-mono text-[11px]">IDPRODUCTO</code> de 12 dígitos) y tus equivalencias; la app
                    reflejará tus datos reales con 0 solicitudes hasta que lleguen los pedidos.
                  </div>
                </li>
                <li className="flex items-start gap-2.5">
                  <CheckCircle2 className="h-4 w-4 text-teal-700 shrink-0 mt-0.5" />
                  <div>
                    <strong className="text-slate-900">Subcarpetas en cada pedido:</strong> cuando comience la campaña,
                    coloca tus archivos dentro de <code className="font-mono text-[11px]">01_PEDIDO_1</code> …{' '}
                    <code className="font-mono text-[11px]">05_EXCEPCIONES_EXTRAS</code> manteniendo{' '}
                    <code className="font-mono text-[11px]">01_SOLICITUDES</code>,{' '}
                    <code className="font-mono text-[11px]">02_REQUERIMIENTOS_RQ</code> y{' '}
                    <code className="font-mono text-[11px]">03_ORDENES_DE_COMPRA</code>.
                  </div>
                </li>
                <li className="flex items-start gap-2.5">
                  <CheckCircle2 className="h-4 w-4 text-teal-700 shrink-0 mt-0.5" />
                  <div>
                    <strong className="text-slate-900">1 solo archivo para ambos cultivos:</strong> la hoja{' '}
                    <code className="font-mono text-[11px]">PISCU / PISCO</code> (
                    <code className="font-mono text-[11px]">Campo → ADMIN_CP</code> /{' '}
                    <code className="font-mono text-[11px]">Packing → ADMIN_PL</code>) se separa automáticamente a{' '}
                    <strong>Arándanos</strong>; los otros 7 fundos van a <strong>Uva</strong>.
                  </div>
                </li>
                <li className="flex items-start gap-2.5">
                  <CheckCircle2 className="h-4 w-4 text-teal-700 shrink-0 mt-0.5" />
                  <div>
                    <strong className="text-slate-900">Excepciones y reclasificación ADM:</strong> todo archivo en{' '}
                    <code className="font-mono text-[11px]">05_EXCEPCIONES_EXTRAS</code> descuenta del presupuesto de
                    campaña junto a los pedidos regulares. La sede <code className="font-mono text-[11px]">ADM</code> se
                    reclasifica manualmente en el Conglomerador.
                  </div>
                </li>
                <li className="flex items-start gap-2.5">
                  <CheckCircle2 className="h-4 w-4 text-teal-700 shrink-0 mt-0.5" />
                  <div>
                    <strong className="text-slate-900">Re-escaneo incremental sin duplicados:</strong> cada archivo se
                    registra por firma (ruta + tamaño + fecha). Puedes sumar solicitudes y OCs poco a poco y re-escanear
                    sin duplicar registros.
                  </div>
                </li>
              </ul>
            </div>
          </div>

          {/* Expandable Column Schema Reference */}
          <div className="border-t border-slate-200">
            <button
              type="button"
              data-testid="landing-toggle-schema-btn"
              onClick={() => setShowSchemaTable((v) => !v)}
              className="flex w-full items-center justify-between px-6 py-3.5 text-left text-xs font-semibold text-slate-700 hover:bg-slate-50 transition-colors"
            >
              <span>Ver columnas exactas que reconoce el escáner en cada archivo (.xlsx / .csv)</span>
              {showSchemaTable ? (
                <ChevronUp className="h-4 w-4 text-slate-500" />
              ) : (
                <ChevronDown className="h-4 w-4 text-slate-500" />
              )}
            </button>

            {showSchemaTable && (
              <div className="border-t border-slate-200 overflow-x-auto">
                <table className="min-w-full text-xs">
                  <thead className="bg-slate-50 border-b border-slate-200 text-left text-slate-600">
                    <tr>
                      <th className="py-2.5 pl-6 pr-3 font-semibold whitespace-nowrap">Carpeta</th>
                      <th className="py-2.5 px-3 font-semibold whitespace-nowrap">Archivo</th>
                      <th className="py-2.5 px-3 font-semibold">Columnas esperadas</th>
                      <th className="py-2.5 pl-3 pr-6 font-semibold">Procesamiento</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-slate-700">
                    <tr>
                      <td className="py-2.5 pl-6 pr-3 font-mono text-[11px] font-semibold text-[#0F2942] whitespace-nowrap">
                        00_MAESTROS/
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900 whitespace-nowrap">Presupuesto Campaña</td>
                      <td className="py-2.5 px-3 font-mono text-[11px] text-slate-600">
                        CULTIVO · AREA · GERENCIA · PRESUPUESTO_USD (o PEN) · CAMPANA (ej. 27_28)
                      </td>
                      <td className="py-2.5 pl-3 pr-6">Presupuesto anual Abr→Mar por cultivo (detecta títulos superiores).</td>
                    </tr>
                    <tr>
                      <td className="py-2.5 pl-6 pr-3 font-mono text-[11px] font-semibold text-[#0F2942] whitespace-nowrap">
                        00_MAESTROS/
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900 whitespace-nowrap">Catálogo / BD FORMATO</td>
                      <td className="py-2.5 px-3 font-mono text-[11px] text-slate-600">
                        IDPRODUCTO (12 díg.) · DSC_PRODUCTO · IDMEDIDA · PRECIOMEX · MONEDA
                      </td>
                      <td className="py-2.5 pl-3 pr-6">Limpieza TRIM() y prefijos útiles/limpieza.</td>
                    </tr>
                    <tr>
                      <td className="py-2.5 pl-6 pr-3 font-mono text-[11px] font-semibold text-[#0F2942] whitespace-nowrap">
                        00_MAESTROS/
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900 whitespace-nowrap">Equivalencias NISIRA</td>
                      <td className="py-2.5 px-3 font-mono text-[11px] text-slate-600">
                        SEDE · AREA (* o exacta) · COD_CONSUMIDOR_RQ · COD_CONSUMIDOR_COMPRA · PARTIDA_PRESUPUESTAL
                      </td>
                      <td className="py-2.5 pl-3 pr-6">Asigna consumidores para RQ y Compras.</td>
                    </tr>
                    <tr>
                      <td className="py-2.5 pl-6 pr-3 font-mono text-[11px] font-semibold text-teal-800 whitespace-nowrap">
                        XX_*/01_SOLICITUDES/
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900 whitespace-nowrap">Plantilla Unificada</td>
                      <td className="py-2.5 px-3 font-mono text-[11px] text-slate-600">
                        7 hojas Uva (LA ESPERANZA 1/2/3 en col. SEDE) + hoja PISCO (Campo/Packing)
                      </td>
                      <td className="py-2.5 pl-3 pr-6">Separa Uva/Arándanos y valida catálogo.</td>
                    </tr>
                    <tr>
                      <td className="py-2.5 pl-6 pr-3 font-mono text-[11px] font-semibold text-amber-800 whitespace-nowrap">
                        XX_*/03_ORDENES_DE_COMPRA/
                      </td>
                      <td className="py-2.5 px-3 font-medium text-slate-900 whitespace-nowrap">Órdenes de Compra (.pdf / .xlsx / .csv)</td>
                      <td className="py-2.5 px-3 font-mono text-[11px] text-slate-600">
                        PDF oficial NISIRA (automático) o Excel/CSV: NRO_OC · FECHA · PROVEEDOR · CODIGO · CANTIDAD · PRECIO_UNIT · MONEDA · IGV
                      </td>
                      <td className="py-2.5 pl-3 pr-6">Actualiza precios reales (4 dec.), controla IGV 18% y descuenta presupuesto.</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </section>
      </main>

      {/* Quiet Footer */}
      <footer className="border-t border-slate-200 bg-white">
        <div className="mx-auto flex max-w-6xl flex-wrap items-center justify-between gap-2 px-5 py-4 text-xs text-slate-500 sm:px-8">
          <span>ControlÚtiles NISIRA · Aplicación 100% local en navegador (IndexedDB + File System Access API)</span>
          <span>Compatible con GitHub Pages · Cero envío de archivos a servidores</span>
        </div>
      </footer>
    </div>
  );
};
