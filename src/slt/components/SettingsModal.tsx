import React, { useState } from 'react';
import { Plus, RotateCcw, Trash2, X } from 'lucide-react';
import { DEFAULT_SLT_SETTINGS, SltSettings } from '../types';

interface SettingsModalProps {
  open: boolean;
  settings: SltSettings;
  onSave: (next: SltSettings) => void;
  onClose: () => void;
}

export const SettingsModal: React.FC<SettingsModalProps> = ({ open, settings, onSave, onClose }) => {
  const [draft, setDraft] = useState<SltSettings>(() => ({
    subjectMap: { ...settings.subjectMap },
    btecPoints: { ...settings.btecPoints },
    senLabels: { ...settings.senLabels },
    residualFlagThreshold: settings.residualFlagThreshold,
    suppressionThreshold: settings.suppressionThreshold
  }));
  const [newSrc, setNewSrc] = useState('');
  const [newTarget, setNewTarget] = useState('');

  if (!open) return null;

  const handleAddMapping = () => {
    const s = newSrc.trim();
    const t = newTarget.trim();
    if (!s || !t) return;
    setDraft(prev => ({
      ...prev,
      subjectMap: { ...prev.subjectMap, [s]: t }
    }));
    setNewSrc('');
    setNewTarget('');
  };

  const handleRemoveMapping = (key: string) => {
    setDraft(prev => {
      const next = { ...prev.subjectMap };
      delete next[key];
      return { ...prev, subjectMap: next };
    });
  };

  const handleReset = () => {
    setDraft({
      subjectMap: { ...DEFAULT_SLT_SETTINGS.subjectMap },
      btecPoints: { ...DEFAULT_SLT_SETTINGS.btecPoints },
      senLabels: { ...DEFAULT_SLT_SETTINGS.senLabels },
      residualFlagThreshold: DEFAULT_SLT_SETTINGS.residualFlagThreshold,
      suppressionThreshold: DEFAULT_SLT_SETTINGS.suppressionThreshold
    });
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 backdrop-blur-[2px] p-4" role="dialog" aria-modal="true" aria-label="SLT Analysis Settings">
      <div className="w-full max-w-2xl max-h-[90vh] bg-[#161e1b] text-[#f8fafc] rounded-lg shadow-2xl border border-[#2d3c36] flex flex-col overflow-hidden">
        <div className="px-6 py-4 bg-[#1c2421] border-b border-[#2d3c36] border-l-[5px] border-l-[#2e6930] flex items-center justify-between">
          <div>
            <h2 className="text-base font-bold text-[#f8fafc]">SLT Methodology &amp; Mapping Settings</h2>
            <p className="text-xs text-[#a8d5ad] mt-0.5">Changes re-parse loaded broadsheets immediately in memory.</p>
          </div>
          <button type="button" onClick={onClose} className="p-1.5 rounded hover:bg-[#2d3c36] text-[#cbd5e1] hover:text-white cursor-pointer" aria-label="Close settings">
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 overflow-y-auto space-y-6 text-sm">
          {/* Thresholds */}
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
            <label className="block">
              <span className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">Residual movement flag threshold (±)</span>
              <input
                type="number"
                step="0.05"
                min="0.05"
                max="2"
                value={draft.residualFlagThreshold}
                onChange={e => setDraft(p => ({ ...p, residualFlagThreshold: Math.max(0.05, Number(e.target.value) || 0.3) }))}
                className="mt-1.5 w-full px-3 py-2 bg-[#1f2a26] border border-[#2d3c36] text-[#f8fafc] rounded-md tabular-nums focus:outline-none focus:border-[#4ade80]"
              />
            </label>
            <label className="block">
              <span className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">Small-group suppression threshold (n &lt;)</span>
              <input
                type="number"
                step="1"
                min="1"
                max="20"
                value={draft.suppressionThreshold}
                onChange={e => setDraft(p => ({ ...p, suppressionThreshold: Math.max(1, parseInt(e.target.value, 10) || 5) }))}
                className="mt-1.5 w-full px-3 py-2 bg-[#1f2a26] border border-[#2d3c36] text-[#f8fafc] rounded-md tabular-nums focus:outline-none focus:border-[#4ade80]"
              />
            </label>
          </div>

          {/* Subject Name Mapping */}
          <div>
            <h3 className="text-xs font-bold uppercase tracking-wider text-[#94a3b8] mb-2.5">Subject name normalisation</h3>
            <div className="space-y-1.5 mb-3">
              {Object.entries(draft.subjectMap).map(([src, target]) => (
                <div key={src} className="flex items-center gap-2 text-xs bg-[#1f2a26] border border-[#2d3c36] rounded px-3 py-2">
                  <span className="font-medium text-[#cbd5e1] flex-1">{src}</span>
                  <span className="text-[#4ade80]">→</span>
                  <span className="font-bold text-[#f8fafc] flex-1">{target}</span>
                  <button
                    type="button"
                    onClick={() => handleRemoveMapping(src)}
                    className="text-[#94a3b8] hover:text-[#f87171] p-1 cursor-pointer"
                    aria-label={`Remove mapping ${src}`}
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              ))}
            </div>
            <div className="flex flex-wrap sm:flex-nowrap gap-2">
              <input
                type="text"
                value={newSrc}
                onChange={e => setNewSrc(e.target.value)}
                placeholder="Raw broadsheet column (e.g. GSCE Art)"
                className="flex-1 px-3 py-2 text-xs bg-[#1f2a26] border border-[#2d3c36] text-[#f8fafc] placeholder-[#94a3b8] rounded-md focus:outline-none focus:border-[#4ade80]"
              />
              <input
                type="text"
                value={newTarget}
                onChange={e => setNewTarget(e.target.value)}
                placeholder="Normalised subject (e.g. Art & Design)"
                className="flex-1 px-3 py-2 text-xs bg-[#1f2a26] border border-[#2d3c36] text-[#f8fafc] placeholder-[#94a3b8] rounded-md focus:outline-none focus:border-[#4ade80]"
              />
              <button
                type="button"
                onClick={handleAddMapping}
                className="inline-flex items-center gap-1 px-3.5 py-2 text-xs font-bold text-white bg-[#2e6930] rounded-md hover:bg-[#235025] cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                Add
              </button>
            </div>
          </div>

          {/* BTEC / Tech Award Point Conversions */}
          <div>
            <h3 className="text-xs font-bold uppercase tracking-wider text-[#94a3b8] mb-2.5">BTEC / Tech Award point conversion table</h3>
            <div className="grid grid-cols-2 sm:grid-cols-4 gap-2.5">
              {Object.entries(draft.btecPoints).map(([grade, pts]) => (
                <label key={grade} className="block bg-[#1f2a26] border border-[#2d3c36] rounded p-2.5">
                  <span className="text-xs font-bold text-[#4ade80]">{grade}</span>
                  <input
                    type="number"
                    step="0.25"
                    min="0"
                    max="9"
                    value={pts}
                    onChange={e =>
                      setDraft(p => ({
                        ...p,
                        btecPoints: { ...p.btecPoints, [grade]: Number(e.target.value) }
                      }))
                    }
                    className="mt-1.5 w-full px-2.5 py-1.5 text-xs bg-[#0e1412] border border-[#2d3c36] text-[#f8fafc] rounded tabular-nums focus:outline-none focus:border-[#4ade80]"
                  />
                </label>
              ))}
            </div>
          </div>

          {/* SEN Status Labels */}
          <div>
            <h3 className="text-xs font-bold uppercase tracking-wider text-[#94a3b8] mb-2.5">SEN Status labels</h3>
            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              {(['K', 'E', 'N'] as const).map(code => (
                <label key={code} className="block">
                  <span className="text-xs font-semibold text-[#cbd5e1]">Code &quot;{code}&quot;{code === 'N' ? ' or blank' : ''}</span>
                  <input
                    type="text"
                    value={draft.senLabels[code]}
                    onChange={e =>
                      setDraft(p => ({
                        ...p,
                        senLabels: { ...p.senLabels, [code]: e.target.value }
                      }))
                    }
                    className="mt-1.5 w-full px-3 py-2 text-xs bg-[#1f2a26] border border-[#2d3c36] text-[#f8fafc] rounded-md focus:outline-none focus:border-[#4ade80]"
                  />
                </label>
              ))}
            </div>
          </div>
        </div>

        <div className="px-6 py-4 bg-[#0e1412] border-t border-[#2d3c36] flex items-center justify-between">
          <button
            type="button"
            onClick={handleReset}
            className="inline-flex items-center gap-1.5 text-xs font-semibold text-[#94a3b8] hover:text-white cursor-pointer"
          >
            <RotateCcw className="w-3.5 h-3.5" />
            Reset to defaults
          </button>
          <div className="flex items-center gap-2.5">
            <button
              type="button"
              onClick={onClose}
              className="px-3.5 py-2 text-xs font-bold text-[#cbd5e1] bg-[#1f2a26] border border-[#2d3c36] rounded-md hover:bg-[#2d3c36] cursor-pointer"
            >
              Cancel
            </button>
            <button
              type="button"
              onClick={() => {
                onSave(draft);
                onClose();
              }}
              className="px-4 py-2 text-xs font-bold text-white bg-[#2e6930] rounded-md hover:bg-[#235025] cursor-pointer"
            >
              Apply settings
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
