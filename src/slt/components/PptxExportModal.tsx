import React, { useState } from 'react';
import { FileDown, X } from 'lucide-react';
import { DEFAULT_SLT_PPTX_SELECTION, SltPptxSlideSelection } from '../types';

interface PptxExportModalProps {
  open: boolean;
  anonymise: boolean;
  exporting: boolean;
  onExport: (selection: SltPptxSlideSelection) => void;
  onClose: () => void;
}

const SLIDE_ITEMS: Array<{ key: keyof SltPptxSlideSelection; label: string }> = [
  { key: 'title', label: '1. Title slide (cohort, snapshots, date, active filters)' },
  { key: 'kpis', label: '2. Whole-school headline KPIs' },
  { key: 'keyMessages', label: '3. Key messages (top 5 positives & areas of concern)' },
  { key: 'subjectComparison', label: '4. Subject comparison (native editable bar chart & table)' },
  { key: 'subjectResiduals', label: '5. Subject residuals (diverging chart & flagged subjects)' },
  { key: 'gapDisadvantaged', label: '6a. Group gap: Disadvantaged vs Non-Disadvantaged' },
  { key: 'gapSex', label: '6b. Group gap: Sex (Male vs Female)' },
  { key: 'gapSen', label: '6c. Group gap: SEN Status' },
  { key: 'gapPriorAttainment', label: '6d. Group gap: Prior Attainment Bands' },
  { key: 'heatmap', label: '7. Subject × Group residual heatmap' },
  { key: 'progressScatter', label: '8. Progress & prior attainment scatter (with P8 caveat)' },
  { key: 'studentMovement', label: '9. Student movement & transition matrix' },
  { key: 'borderlineSummary', label: '10. Borderline summary (counts only by default)' },
  { key: 'attendance', label: '11. Attendance & attainment (PA overlap & scatter)' },
  { key: 'dataQuality', label: '12. Data quality & methodology' },
  { key: 'suggestedQuestions', label: '13. Suggested questions & next steps for SLT' }
];

export const PptxExportModal: React.FC<PptxExportModalProps> = ({
  open,
  anonymise,
  exporting,
  onExport,
  onClose
}) => {
  const [selection, setSelection] = useState<SltPptxSlideSelection>({ ...DEFAULT_SLT_PPTX_SELECTION });

  if (!open) return null;

  const toggle = (key: keyof SltPptxSlideSelection) => {
    setSelection(prev => ({ ...prev, [key]: !prev[key] }));
  };

  const setAllSlides = (val: boolean) => {
    setSelection(prev => {
      const next = { ...prev };
      for (const item of SLIDE_ITEMS) {
        next[item.key] = val;
      }
      return next;
    });
  };

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 backdrop-blur-[2px] p-4" role="dialog" aria-modal="true" aria-label="Export SLT PowerPoint Pack">
      <div className="w-full max-w-xl max-h-[90vh] bg-[#161e1b] text-[#f8fafc] rounded-lg shadow-2xl border border-[#2d3c36] flex flex-col overflow-hidden">
        <div className="px-6 py-4 bg-[#1c2421] border-b border-[#2d3c36] border-l-[5px] border-l-[#2e6930] flex items-center justify-between">
          <div>
            <h2 className="text-base font-bold text-[#f8fafc]">Export PowerPoint (&quot;SLT Pack&quot;)</h2>
            <p className="text-xs text-[#a8d5ad] mt-0.5">
              Choose slides to include. Every slide includes plain-English speaker notes narrating the data.
            </p>
          </div>
          <button type="button" onClick={onClose} className="p-1.5 rounded hover:bg-[#2d3c36] text-[#cbd5e1] hover:text-white cursor-pointer" aria-label="Close export modal">
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 overflow-y-auto space-y-4">
          <div className="flex items-center justify-between text-xs">
            <span className="font-bold uppercase tracking-wider text-[#94a3b8]">Select slides to include</span>
            <div className="space-x-3">
              <button type="button" onClick={() => setAllSlides(true)} className="text-[#4ade80] font-bold hover:underline cursor-pointer">
                Select all
              </button>
              <button type="button" onClick={() => setAllSlides(false)} className="text-[#94a3b8] font-semibold hover:text-white hover:underline cursor-pointer">
                Clear all
              </button>
            </div>
          </div>

          <div className="space-y-1.5">
            {SLIDE_ITEMS.map(item => (
              <label
                key={item.key}
                className="flex items-center gap-2.5 text-xs px-3 py-2 rounded border bg-[#1f2a26] border-[#2d3c36] text-[#f8fafc] hover:border-[#2e6930] cursor-pointer"
              >
                <input
                  type="checkbox"
                  checked={selection[item.key]}
                  onChange={() => toggle(item.key)}
                  className="accent-[#4ade80]"
                />
                <span>{item.label}</span>
              </label>
            ))}
          </div>

          {selection.borderlineSummary && (
            <label className="flex items-start gap-2.5 text-xs p-3.5 rounded bg-[#451a03]/60 border border-[#92400e] text-[#fde68a] cursor-pointer">
              <input
                type="checkbox"
                checked={selection.includeBorderlineNames}
                onChange={() => toggle('includeBorderlineNames')}
                className="mt-0.5 accent-[#4ade80]"
              />
              <span>
                <strong className="text-[#fbbf24]">Include student names on Borderline Summary slide</strong> (unchecked by default — counts only for governance packs).
                {anonymise ? ' Hide names mode is active, so Admission Numbers will be shown instead of names.' : ''}
              </span>
            </label>
          )}
        </div>

        <div className="px-6 py-4 bg-[#0e1412] border-t border-[#2d3c36] flex items-center justify-end gap-2.5">
          <button
            type="button"
            onClick={onClose}
            className="px-3.5 py-2 text-xs font-bold text-[#cbd5e1] bg-[#1f2a26] border border-[#2d3c36] rounded-md hover:bg-[#2d3c36] cursor-pointer"
          >
            Cancel
          </button>
          <button
            type="button"
            disabled={exporting}
            onClick={() => onExport(selection)}
            className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-bold text-white bg-[#2e6930] hover:bg-[#235025] disabled:opacity-60 rounded-md cursor-pointer"
          >
            <FileDown className="w-4 h-4" />
            {exporting ? 'Building SLT Pack…' : 'Download PowerPoint (.pptx)'}
          </button>
        </div>
      </div>
    </div>
  );
};
