import React, { useEffect, useMemo, useState } from 'react';
import { Check, Download, FileSpreadsheet, Lock, ShieldCheck } from 'lucide-react';
import { useAppStore } from '../context/AppStore';
import {
  OFFICIAL_CONSUMERS_ARANDANOS,
  OFFICIAL_CONSUMERS_UVA,
  SUGGESTED_COLORS,
  UNIFIED_TEMPLATE_SHEETS_ARANDANOS,
  UNIFIED_TEMPLATE_SHEETS_UVA,
  USER_FORMAT_HEADERS,
} from '../core/types';
import { generateOfficialTemplateWorkbook } from '../services/templateGenerator';
import { downloadArrayBuffer } from '../services/fileSystemAccess';
import { SectionHeader } from './ui/CommonUi';

export const TemplateGeneratorModule: React.FC = () => {
  const { catalog, areas, settings, loadUnifiedMasters, notify } = useAppStore();

  const [onlyUtilesAndLimpieza, setOnlyUtilesAndLimpieza] = useState(true);
  const [protectFormulaCells, setProtectFormulaCells] = useState(false);
  const [campanaMes, setCampanaMes] = useState('2026-04');
  const [generating, setGenerating] = useState(false);
  const [unifiedCounts, setUnifiedCounts] = useState({ uvaAreas: 0, araAreas: 0 });

  useEffect(() => {
    let active = true;
    loadUnifiedMasters().then((u) => {
      if (active) {
        setUnifiedCounts({ uvaAreas: u.areasUva.length, araAreas: u.areasArandanos.length });
      }
    });
    return () => {
      active = false;
    };
  }, [loadUnifiedMasters, areas.length]);

  const activeCatalogCount = useMemo(() => {
    return catalog
      .filter((p) => p.activo)
      .filter((p) =>
        onlyUtilesAndLimpieza
          ? p.familia === 'UTILES_OFICINA' || p.familia === 'LIMPIEZA_COMPUTO'
          : true
      ).length;
  }, [catalog, onlyUtilesAndLimpieza]);

  const handleDownloadTemplate = async () => {
    setGenerating(true);
    try {
      const unified = await loadUnifiedMasters();
      const buffer = await generateOfficialTemplateWorkbook({
        onlyUtilesAndLimpieza,
        protectFormulaCells,
        campanaMes,
        gerencias: settings.gerenciasCustom,
        areasUva: unified.areasUva,
        areasArandanos: unified.areasArandanos,
        catalog: unified.catalog,
      });
      const suffix = onlyUtilesAndLimpieza ? 'Utiles_Limpieza' : 'Catalogo_Completo';
      downloadArrayBuffer(
        buffer,
        `Formato_Unificado_Utiles_Uva_Arandanos_${campanaMes}_${suffix}.xlsx`
      );
      notify(
        `Plantilla unificada .xlsx generada: ${UNIFIED_TEMPLATE_SHEETS_UVA.length} hojas Uva (sin ADM; LA ESPERANZA con desplegable 1/2/3) + 1 hoja PISCU Arándanos (Campo/Packing).`,
        'success'
      );
    } catch (err) {
      notify(
        `No se pudo generar la plantilla Excel: ${err instanceof Error ? err.message : 'Error inesperado'}`,
        'error'
      );
    } finally {
      setGenerating(false);
    }
  };

  return (
    <div className="space-y-6">
      <SectionHeader
        title="Generador de Plantilla Unificada (Uva + Arándanos)"
        subtitle="Descarga 1 solo archivo .xlsx con los 7 fundos operativos de Uva (sin pestaña ADM) y la hoja PISCU de Arándanos. Al importarlo, ControlÚtiles separa cada hoja automáticamente en el cultivo que corresponde."
        actions={
          <button
            type="button"
            data-testid="download-unified-template-btn"
            disabled={generating}
            onClick={handleDownloadTemplate}
            className="inline-flex items-center gap-2 rounded-md bg-[#0F2942] px-4 py-2.5 text-sm font-medium text-white hover:bg-[#173b5c] disabled:opacity-60 whitespace-nowrap shrink-0"
          >
            <Download className="h-4 w-4" />
            {generating ? 'Generando plantilla .xlsx...' : 'Descargar Plantilla Unificada (.xlsx)'}
          </button>
        }
      />

      <div className="grid grid-cols-1 gap-6 lg:grid-cols-12">
        {/* Configuration Panel */}
        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-5 lg:col-span-5">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">Parámetros del archivo unificado</h3>
            <p className="mt-0.5 text-xs text-slate-500">
              Las hojas ocultas CATALOGO y MAESTROS reúnen los maestros actuales en tu IndexedDB ({unifiedCounts.uvaAreas} áreas Uva + {unifiedCounts.araAreas} áreas Arándanos).
            </p>
          </div>

          <div>
            <label htmlFor="tpl-campana" className="block text-xs font-medium text-slate-700 mb-1">
              Campaña (Abr–Mar) / Mes prellenado en cabecera (celda G7)
            </label>
            <input
              id="tpl-campana"
              type="text"
              value={campanaMes}
              onChange={(e) => setCampanaMes(e.target.value)}
              placeholder="2026-04 (Campaña 26_27)"
              className="w-full rounded-md border border-slate-300 px-3 py-2 text-sm font-mono-num focus:border-teal-600 focus:outline-none"
            />
          </div>

          <div className="space-y-3 border-t border-slate-100 pt-4">
            <span className="block text-xs font-medium text-slate-700">
              Alcance del catálogo en el desplegable de PRODUCTO
            </span>
            <div className="flex items-center gap-1 rounded-md bg-slate-100 p-1">
              <button
                type="button"
                onClick={() => setOnlyUtilesAndLimpieza(true)}
                className={`flex-1 rounded px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap ${
                  onlyUtilesAndLimpieza
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Solo Útiles y Limpieza (2524041 + 2524043)
              </button>
              <button
                type="button"
                onClick={() => setOnlyUtilesAndLimpieza(false)}
                className={`flex-1 rounded px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap ${
                  !onlyUtilesAndLimpieza
                    ? 'bg-white text-slate-900 shadow-sm'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Todo el catálogo ({catalog.filter((c) => c.activo).length})
              </button>
            </div>
            <p className="text-xs text-slate-500">
              Se incluirán <strong className="font-mono-num text-slate-800">{activeCatalogCount}</strong> productos limpios
              con formato numérico <code className="font-mono text-[11px] text-slate-700">0</code> en códigos de 12 dígitos.
            </p>
          </div>

          <div className="flex items-start gap-3 border-t border-slate-100 pt-4">
            <input
              id="tpl-protect"
              type="checkbox"
              checked={protectFormulaCells}
              onChange={(e) => setProtectFormulaCells(e.target.checked)}
              className="mt-1 h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
            />
            <label htmlFor="tpl-protect" className="text-xs text-slate-700 leading-relaxed cursor-pointer">
              <span className="font-semibold text-slate-900 inline-flex items-center gap-1">
                <Lock className="h-3.5 w-3.5 text-slate-500" />
                Proteger celdas de fórmula (contraseña vacía)
              </span>
              <span className="block text-slate-500 mt-0.5">
                Bloquea las columnas con fórmula y deja editables las celdas de ingreso, incluyendo el selector de SEDE en LA ESPERANZA (1/2/3) y PISCU (Campo/Packing).
              </span>
            </label>
          </div>

          <div className="rounded-md bg-slate-50 border border-slate-200 p-3.5 text-xs text-slate-600 space-y-1.5">
            <div className="flex items-center gap-1.5 font-semibold text-slate-800">
              <ShieldCheck className="h-4 w-4 text-teal-700" />
              Reglas integradas en el libro unificado
            </div>
            <p>
              • Usa fórmulas <code className="font-mono text-[11px]">INDEX/MATCH</code> compatibles con Excel antiguo.
            </p>
            <p>
              • <strong>Sin pestaña ADM:</strong> los usuarios llenan su fundo/packing y Logística reclasifica manualmente a <code className="font-mono text-[11px]">ADM</code> (<code className="font-mono text-[11px]">ADMIN_ADM</code> / <code className="font-mono text-[11px]">ADMIN_ADM_UVA</code>) en el Conglomerador según confirmación de oficina.
            </p>
            <p>
              • <strong>1 sola hoja LA ESPERANZA</strong>: desplegable <code className="font-mono text-[11px]">LA ESPERANZA 1 / 2 / 3</code> en columna SEDE.
            </p>
            <p>
              • <strong>Hoja PISCU (Arándanos)</strong>: usa las áreas de Arándanos y desplegable{' '}
              <code className="font-mono text-[11px]">PISCU CAMPO</code> /{' '}
              <code className="font-mono text-[11px]">PISCU PACKING</code>.
            </p>
          </div>
        </div>

        {/* Structural Blueprint Preview */}
        <div className="rounded-lg border border-slate-200 bg-white p-5 space-y-5 lg:col-span-7">
          <div className="flex items-center justify-between">
            <div>
              <h3 className="text-sm font-semibold text-slate-900">
                Estructura del libro único ({UNIFIED_TEMPLATE_SHEETS_UVA.length + UNIFIED_TEMPLATE_SHEETS_ARANDANOS.length + 3} hojas)
              </h3>
              <p className="text-xs text-slate-500">
                Separación automática de cultivos y asignación de consumidores NISIRA por fundo
              </p>
            </div>
            <FileSpreadsheet className="h-5 w-5 text-teal-700" />
          </div>

          <div className="grid grid-cols-1 gap-3 sm:grid-cols-2 text-xs">
            <div className="rounded-md border border-slate-200 bg-slate-50/70 p-3 space-y-1.5">
              <p className="font-semibold text-slate-900">
                Pestañas de Uva ({UNIFIED_TEMPLATE_SHEETS_UVA.length} hojas · sin ADM)
              </p>
              <p className="text-slate-600 leading-5">
                {UNIFIED_TEMPLATE_SHEETS_UVA.join(' · ')}
              </p>
              <p className="text-[11px] text-teal-800 font-medium">
                LA ESPERANZA incluye desplegable en columna SEDE: 1, 2 o 3.
              </p>
            </div>

            <div className="rounded-md border border-slate-200 bg-slate-50/70 p-3 space-y-1.5">
              <p className="font-semibold text-slate-900">
                Pestaña de Arándanos ({UNIFIED_TEMPLATE_SHEETS_ARANDANOS.length} hoja)
              </p>
              <p className="text-slate-600 leading-5">
                {UNIFIED_TEMPLATE_SHEETS_ARANDANOS.join(' · ')} (único fundo de Arándanos)
              </p>
              <p className="text-[11px] text-teal-800 font-medium">
                Columna SEDE con desplegable: PISCU CAMPO o PISCU PACKING.
              </p>
            </div>
          </div>

          <div className="space-y-2 border-t border-slate-100 pt-4">
            <p className="text-xs font-medium text-slate-700">
              9 cabeceras obligatorias por hoja (fila 10 · B10:J10)
            </p>
            <div className="overflow-x-auto">
              <table className="min-w-full border border-slate-200 text-[11px]">
                <thead>
                  <tr className="bg-[#0F2942] text-white">
                    {USER_FORMAT_HEADERS.map((h) => (
                      <th key={h} className="border-r border-slate-700 px-2 py-2 font-semibold whitespace-nowrap">
                        {h}
                      </th>
                    ))}
                  </tr>
                </thead>
                <tbody>
                  <tr className="text-slate-600">
                    <td className="border-r border-slate-200 bg-slate-100 px-2 py-2 font-mono-num">INDEX/MATCH</td>
                    <td className="border-r border-slate-200 bg-white px-2 py-2 font-medium text-teal-800">Desplegable ({activeCatalogCount})</td>
                    <td className="border-r border-slate-200 bg-slate-100 px-2 py-2 font-mono-num">INDEX/MATCH</td>
                    <td className="border-r border-slate-200 bg-white px-2 py-2 font-medium text-teal-800">Entero &gt; 0</td>
                    <td className="border-r border-slate-200 bg-slate-100 px-2 py-2 font-mono-num">=$C$6</td>
                    <td className="border-r border-slate-200 bg-slate-100 px-2 py-2 font-mono-num">=$C$7</td>
                    <td className="border-r border-slate-200 bg-slate-100 px-2 py-2 font-mono-num">=$C$8</td>
                    <td className="border-r border-slate-200 bg-amber-50 px-2 py-2 font-medium text-slate-900">
                      Fijo o Lista (LE 1-3 / Piscu)
                    </td>
                    <td className="bg-white px-2 py-2 font-medium text-teal-800">Lista ({SUGGESTED_COLORS.length})</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </div>

          {/* Official Consumer Matrix by Fundo */}
          <div className="space-y-2 border-t border-slate-100 pt-4">
            <p className="text-xs font-semibold text-slate-800">
              Consumidores NISIRA precargados por Fundo (editables en Maestros y en línea)
            </p>
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div className="rounded border border-slate-200 overflow-hidden">
                <div className="bg-slate-50 px-3 py-1.5 text-[11px] font-semibold text-slate-700 border-b border-slate-200">
                  UVA (10 sedes · ADM solo reclasificación manual)
                </div>
                <table className="min-w-full text-[11px]">
                  <tbody className="divide-y divide-slate-100">
                    {Object.entries(OFFICIAL_CONSUMERS_UVA).map(([sede, cons]) => (
                      <tr key={sede}>
                        <td className="py-1 px-3 font-medium text-slate-800">
                          {sede}
                          {sede === 'ADM' && (
                            <span className="ml-1.5 text-[10px] text-amber-700 font-normal">(manual)</span>
                          )}
                        </td>
                        <td className="py-1 px-3 text-right font-mono-num font-semibold text-teal-800">{cons}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="space-y-3">
                <div className="rounded border border-slate-200 overflow-hidden">
                  <div className="bg-slate-50 px-3 py-1.5 text-[11px] font-semibold text-slate-700 border-b border-slate-200">
                    ARÁNDANOS — PISCU (2 sedes)
                  </div>
                  <table className="min-w-full text-[11px]">
                    <tbody className="divide-y divide-slate-100">
                      {Object.entries(OFFICIAL_CONSUMERS_ARANDANOS).map(([sede, cons]) => (
                        <tr key={sede}>
                          <td className="py-1.5 px-3 font-medium text-slate-800">{sede}</td>
                          <td className="py-1.5 px-3 text-right font-mono-num font-semibold text-teal-800">{cons}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div className="space-y-1 text-xs text-slate-600">
                  <p className="font-semibold text-slate-800">Regla de reclasificación ADM</p>
                  <p className="flex items-start gap-1.5">
                    <Check className="h-3.5 w-3.5 text-teal-700 mt-0.5 shrink-0" />
                    <span>Ejemplo Servicios Compartidos: en Campo → <code className="font-mono text-[11px]">ADMIN_CP_XXX</code>; en Packing → <code className="font-mono text-[11px]">ADMIN_PL</code>; al cambiar sede a <code className="font-mono text-[11px]">ADM</code> en Conglomerador → <code className="font-mono text-[11px]">ADMIN_ADM_UVA</code>.</span>
                  </p>
                  <p className="flex items-start gap-1.5">
                    <Check className="h-3.5 w-3.5 text-teal-700 mt-0.5 shrink-0" />
                    <span>Piscu separa Campo (<code className="font-mono text-[11px]">ADMIN_CP</code>) de Packing (<code className="font-mono text-[11px]">ADMIN_PL</code>).</span>
                  </p>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
