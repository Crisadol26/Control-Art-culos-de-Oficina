import React from 'react';
import { AlertTriangle, CheckCircle2, Info, X, XCircle } from 'lucide-react';
import { SemaphoreStatus, StockReconciliationStatus } from '../../core/calculations';
import { RequestLineStatus, REQUEST_STATUS_LABELS } from '../../core/types';

export const SectionHeader: React.FC<{
  title: string;
  subtitle?: string;
  actions?: React.ReactNode;
}> = ({ title, subtitle, actions }) => (
  <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between border-b border-slate-200 pb-4">
    <div className="min-w-0">
      <h2 className="text-xl font-semibold tracking-tight text-slate-900 text-balance">{title}</h2>
      {subtitle && <p className="mt-1 text-sm text-slate-600">{subtitle}</p>}
    </div>
    {actions && <div className="flex flex-wrap items-center gap-2 shrink-0">{actions}</div>}
  </div>
);

export const SemaphoreLabel: React.FC<{ status: SemaphoreStatus; pct?: number }> = ({ status, pct }) => {
  const config =
    status === 'VERDE'
      ? { color: 'text-emerald-700', label: 'En rango', icon: CheckCircle2 }
      : status === 'AMBAR'
        ? { color: 'text-amber-700', label: 'Alerta', icon: AlertTriangle }
        : { color: 'text-red-700', label: 'Sobregiro', icon: XCircle };
  const Icon = config.icon;
  return (
    <span className={`inline-flex items-center gap-1.5 text-xs font-semibold tabular-nums whitespace-nowrap ${config.color}`}>
      <Icon className="h-3.5 w-3.5 shrink-0" aria-hidden="true" />
      <span>{pct !== undefined ? `${pct.toFixed(1)}% · ${config.label}` : config.label}</span>
    </span>
  );
};

export const RequestStatusText: React.FC<{ status: RequestLineStatus }> = ({ status }) => {
  const styles: Record<RequestLineStatus, string> = {
    SOLICITADO: 'text-slate-700',
    APROBADO_RQ: 'text-teal-700',
    PENDIENTE_COMPRA: 'text-amber-700',
    OC_EMITIDA: 'text-blue-700',
    RECIBIDO: 'text-emerald-700',
    OBSERVADO: 'text-orange-700',
    EXCLUIDO: 'text-slate-400 line-through',
  };
  return (
    <span className={`text-xs font-semibold whitespace-nowrap ${styles[status]}`}>
      {REQUEST_STATUS_LABELS[status]}
    </span>
  );
};

export const StockStatusLabel: React.FC<{ status: StockReconciliationStatus }> = ({ status }) => {
  if (status === 'COMPLETO') {
    return (
      <span className="inline-flex items-center gap-1 text-xs font-semibold text-emerald-700 whitespace-nowrap">
        <CheckCircle2 className="h-3.5 w-3.5" aria-hidden="true" />
        Completo (= 0)
      </span>
    );
  }
  if (status === 'PENDIENTE') {
    return (
      <span className="inline-flex items-center gap-1 text-xs font-semibold text-amber-700 whitespace-nowrap">
        <AlertTriangle className="h-3.5 w-3.5" aria-hidden="true" />
        Pendiente (&gt; 0)
      </span>
    );
  }
  return (
    <span className="inline-flex items-center gap-1 text-xs font-semibold text-red-700 whitespace-nowrap">
      <XCircle className="h-3.5 w-3.5" aria-hidden="true" />
      Sobre-recibido (&lt; 0)
    </span>
  );
};

export const EmptyStateBox: React.FC<{
  icon: React.ReactNode;
  title: string;
  description: string;
  action?: React.ReactNode;
}> = ({ icon, title, description, action }) => (
  <div className="flex flex-col items-center justify-center rounded-lg border border-dashed border-slate-300 bg-white px-6 py-12 text-center">
    <div className="mb-3 flex h-11 w-11 items-center justify-center rounded-lg bg-slate-100 text-slate-600">
      {icon}
    </div>
    <h3 className="text-base font-semibold text-slate-900">{title}</h3>
    <p className="mt-1.5 max-w-lg text-sm text-slate-600">{description}</p>
    {action && <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">{action}</div>}
  </div>
);

export const ConfirmModal: React.FC<{
  open: boolean;
  title: string;
  message: string;
  confirmLabel?: string;
  destructive?: boolean;
  onConfirm: () => void;
  onCancel: () => void;
}> = ({ open, title, message, confirmLabel = 'Confirmar', destructive = false, onConfirm, onCancel }) => {
  if (!open) return null;
  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/50 p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="confirm-modal-title"
    >
      <div className="w-full max-w-md rounded-lg border border-slate-200 bg-white p-6 shadow-lg">
        <div className="flex items-start justify-between gap-4">
          <h3 id="confirm-modal-title" className="text-base font-semibold text-slate-900">
            {title}
          </h3>
          <button
            type="button"
            onClick={onCancel}
            aria-label="Cerrar diálogo"
            className="rounded p-1 text-slate-400 hover:bg-slate-100 hover:text-slate-700"
          >
            <X className="h-4 w-4" />
          </button>
        </div>
        <p className="mt-2.5 text-sm text-slate-600 leading-relaxed">{message}</p>
        <div className="mt-6 flex items-center justify-end gap-2.5">
          <button
            type="button"
            onClick={onCancel}
            className="rounded-md border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap shrink-0"
          >
            Cancelar
          </button>
          <button
            type="button"
            onClick={onConfirm}
            className={`rounded-md px-4 py-2 text-sm font-medium text-white whitespace-nowrap shrink-0 ${
              destructive
                ? 'bg-red-600 hover:bg-red-700'
                : 'bg-[#0F2942] hover:bg-[#173b5c]'
            }`}
          >
            {confirmLabel}
          </button>
        </div>
      </div>
    </div>
  );
};

export const ToastStack: React.FC<{
  toasts: Array<{ id: string; tone: 'success' | 'info' | 'warning' | 'error'; text: string }>;
  onDismiss: (id: string) => void;
}> = ({ toasts, onDismiss }) => {
  if (toasts.length === 0) return null;
  return (
    <div className="fixed bottom-4 right-4 z-50 flex flex-col gap-2 max-w-md" aria-live="polite">
      {toasts.map((t) => {
        const iconMap = {
          success: <CheckCircle2 className="h-4 w-4 text-emerald-600 shrink-0" />,
          info: <Info className="h-4 w-4 text-blue-600 shrink-0" />,
          warning: <AlertTriangle className="h-4 w-4 text-amber-600 shrink-0" />,
          error: <XCircle className="h-4 w-4 text-red-600 shrink-0" />,
        };
        return (
          <div
            key={t.id}
            className="flex items-start gap-2.5 rounded-lg border border-slate-200 bg-white px-4 py-3 text-sm text-slate-800 shadow-md"
          >
            <span className="mt-0.5">{iconMap[t.tone]}</span>
            <span className="flex-1 leading-snug">{t.text}</span>
            <button
              type="button"
              onClick={() => onDismiss(t.id)}
              aria-label="Cerrar aviso"
              className="text-slate-400 hover:text-slate-700"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        );
      })}
    </div>
  );
};
