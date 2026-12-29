import React, { useEffect, useState } from 'react';
import { ChevronDown, ChevronRight, EyeOff, RotateCcw } from 'lucide-react';
import {
  clearAllIgnoredImports,
  getIgnoredImportsList,
  IgnoredImportEntry,
  subscribeIgnoredImports,
  unignoreImport,
} from '../utils/ignoredImportsService';
import { isAdmin } from '../utils/authService';
import { Badge, UiButton } from './common/ui';

export const IgnoredImportsPanel: React.FC = () => {
  const [entries, setEntries] = useState<IgnoredImportEntry[]>(() => getIgnoredImportsList());
  const [expanded, setExpanded] = useState(false);
  const canManage = isAdmin();

  useEffect(() => {
    setEntries(getIgnoredImportsList());
    return subscribeIgnoredImports((next) => setEntries(next));
  }, []);

  if (entries.length === 0) {
    return null;
  }

  return (
    <div className="rounded-xl border border-slate-200 bg-slate-50/70 overflow-hidden">
      <button
        type="button"
        onClick={() => setExpanded((prev) => !prev)}
        className="w-full px-4 py-3 flex items-center justify-between gap-3 text-left hover:bg-slate-100/60 transition cursor-pointer"
        aria-expanded={expanded}
      >
        <div className="flex items-center gap-2.5 min-w-0">
          {expanded ? (
            <ChevronDown className="w-4 h-4 text-slate-400 shrink-0" />
          ) : (
            <ChevronRight className="w-4 h-4 text-slate-400 shrink-0" />
          )}
          <EyeOff className="w-4 h-4 text-slate-500 shrink-0" />
          <div className="min-w-0">
            <div className="flex items-center gap-2 flex-wrap">
              <span className="text-sm font-medium text-slate-800">
                Importações ignoradas
              </span>
              <Badge tone="slate">{entries.length}</Badge>
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Arquivos removidos não voltam nas sincronizações do Drive nem entram nos cálculos.
            </p>
          </div>
        </div>
      </button>

      {expanded && (
        <div className="px-4 pb-3.5 pt-2 border-t border-slate-200/80 space-y-2.5">
          <div className="divide-y divide-slate-200/70 rounded-lg border border-slate-200 bg-white">
            {entries.map((entry) => (
              <div
                key={entry.key}
                className="px-3 py-2.5 flex items-center justify-between gap-3"
              >
                <div className="min-w-0">
                  <p className="text-xs font-medium text-slate-800 truncate" title={entry.fileName}>
                    {entry.fileName}
                  </p>
                  {entry.stage === 'ob_detalhe' && (
                    <p className="text-xs text-slate-500">Detalhamento mensal de OBs/PPs</p>
                  )}
                </div>

                {canManage && (
                  <UiButton
                    variant="ghost"
                    size="sm"
                    onClick={() => unignoreImport(entry.key)}
                    title="Remover da lista de ignoradas para permitir importar novamente"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    <span>Permitir novamente</span>
                  </UiButton>
                )}
              </div>
            ))}
          </div>

          {canManage && entries.length > 1 && (
            <div className="flex justify-end">
              <UiButton
                variant="ghost"
                size="sm"
                onClick={() => clearAllIgnoredImports()}
              >
                <RotateCcw className="w-3.5 h-3.5" />
                <span>Permitir todas novamente</span>
              </UiButton>
            </div>
          )}
        </div>
      )}
    </div>
  );
};
