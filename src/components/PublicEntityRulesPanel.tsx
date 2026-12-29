import React, { useState } from 'react';
import { Plus, Trash2, RotateCcw } from 'lucide-react';
import { CategoryDefinition } from '../types';
import {
  DEFAULT_PUBLIC_ENTITY_SUGGESTION_RULES,
  getPublicEntitySuggestionRules,
  PublicEntitySuggestionRule,
  savePublicEntitySuggestionRules,
} from '../utils/supplierAliasService';
import { Badge, UiButton } from './common/ui';

interface PublicEntityRulesPanelProps {
  categories: CategoryDefinition[];
  isAdminUser: boolean;
  onRulesChanged: () => void;
}

export const PublicEntityRulesPanel: React.FC<PublicEntityRulesPanelProps> = ({
  categories,
  isAdminUser,
  onRulesChanged,
}) => {
  const [rules, setRules] = useState<PublicEntitySuggestionRule[]>(() =>
    getPublicEntitySuggestionRules()
  );
  const [pattern, setPattern] = useState('');
  const [label, setLabel] = useState('');
  const [categoryId, setCategoryId] = useState<string>('cat_transf');

  const persist = (next: PublicEntitySuggestionRule[]) => {
    setRules(next);
    savePublicEntitySuggestionRules(next);
    onRulesChanged();
  };

  const handleAdd = (e: React.FormEvent) => {
    e.preventDefault();
    if (!isAdminUser || !pattern.trim()) return;
    const next: PublicEntitySuggestionRule[] = [
      ...rules,
      {
        id: `pub_custom_${Date.now()}`,
        pattern: pattern.trim().toUpperCase(),
        label: label.trim() || pattern.trim(),
        categoryId,
      },
    ];
    persist(next);
    setPattern('');
    setLabel('');
  };

  const handleRemove = (id: string) => {
    if (!isAdminUser) return;
    persist(rules.filter((r) => r.id !== id));
  };

  const handleReset = () => {
    if (!isAdminUser) return;
    persist(DEFAULT_PUBLIC_ENTITY_SUGGESTION_RULES);
  };

  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-center justify-between gap-2">
        <div>
          <h4 className="text-sm font-semibold text-slate-900">
            Regras de sugestão para entes públicos
          </h4>
          <p className="text-xs text-slate-500">
            Aparecem como sugestão com botão &quot;Aceitar&quot; na fila de Pendentes — nunca aplicam automaticamente em nomes ambíguos.
          </p>
        </div>
        {isAdminUser && (
          <UiButton variant="secondary" size="sm" onClick={handleReset}>
            <RotateCcw className="w-3.5 h-3.5" />
            <span>Restaurar regras padrão</span>
          </UiButton>
        )}
      </div>

      {isAdminUser && (
        <form
          onSubmit={handleAdd}
          className="grid grid-cols-1 sm:grid-cols-4 gap-2 bg-slate-50 border border-slate-200 rounded-xl p-3"
        >
          <input
            type="text"
            value={pattern}
            onChange={(e) => setPattern(e.target.value)}
            placeholder="Trecho do nome (ex.: FUNDO MUNICIP)"
            className="px-3 py-1.5 text-xs bg-white border border-slate-200 rounded-lg text-slate-800"
            required
          />
          <input
            type="text"
            value={label}
            onChange={(e) => setLabel(e.target.value)}
            placeholder="Rótulo da sugestão (opcional)"
            className="px-3 py-1.5 text-xs bg-white border border-slate-200 rounded-lg text-slate-800"
          />
          <select
            value={categoryId}
            onChange={(e) => setCategoryId(e.target.value)}
            className="px-3 py-1.5 text-xs bg-white border border-slate-200 rounded-lg text-slate-800"
          >
            {categories
              .filter((c) => c.id !== 'cat_outros')
              .map((c) => (
                <option key={c.id} value={c.id}>
                  {c.name}
                </option>
              ))}
          </select>
          <UiButton type="submit" variant="primary" size="sm">
            <Plus className="w-3.5 h-3.5" />
            <span>Adicionar regra</span>
          </UiButton>
        </form>
      )}

      <div className="flex flex-wrap gap-2">
        {rules.map((r) => {
          const cat = categories.find((c) => c.id === r.categoryId);
          return (
            <div
              key={r.id}
              className="inline-flex items-center gap-2 px-3 py-1.5 rounded-lg border border-slate-200 bg-white text-xs"
            >
              <span className="font-mono font-semibold text-slate-800">{r.pattern}</span>
              <span className="text-slate-400">→</span>
              <Badge tone={r.categoryId === 'cat_repasses_institucionais' || r.categoryId === 'cat_jud' ? 'violet' : 'sky'}>
                {cat?.name?.split(',')[0] || r.categoryId}
              </Badge>
              {isAdminUser && (
                <button
                  type="button"
                  onClick={() => handleRemove(r.id)}
                  className="text-slate-400 hover:text-rose-600 cursor-pointer"
                  title="Remover regra"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
};
