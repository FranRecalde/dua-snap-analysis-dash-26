import React, { useEffect, useState } from 'react';
import { FileText, X } from 'lucide-react';
import { DEFAULT_SLT_PDF_SELECTION, SltPdfReportSelection } from '../types';

interface PdfExportModalProps {
  open: boolean;
  anonymise: boolean;
  exporting?: boolean;
  onExport: (selection: SltPdfReportSelection, hideNames: boolean) => void;
  onClose: () => void;
}

type SectionKey =
  | 'coverAndContents'
  | 'executiveSummary'
  | 'subjectAnalysis'
  | 'subjectResiduals'
  | 'groupGaps'
  | 'progressPrior'
  | 'studentMovement'
  | 'borderlines'
  | 'attendance'
  | 'tutorGroups'
  | 'nextSteps'
  | 'dataQuality';

const PDF_SECTION_ITEMS: Array<{ key: SectionKey; label: string; description: string }> = [
  {
    key: 'coverAndContents',
    label: 'Cover page & contents',
    description: 'Executive cover strip, active filters, and dynamic table of contents'
  },
  {
    key: 'executiveSummary',
    label: '1. Executive summary, KPIs & AP/Connect sensitivity',
    description: 'Plain-English narrative, full 11-measure KPI table, AP/Connect impact, and Top 5 shifts'
  },
  {
    key: 'subjectAnalysis',
    label: '2. Full subject performance breakdown',
    description: 'All subjects (entries, A vs B averages, Δ, 4+/5+/7+, U/X rates, bar chart & commentary)'
  },
  {
    key: 'subjectResiduals',
    label: '3. Subject residuals & cross-group residual matrix',
    description: 'Diverging residual chart, flagged movers, and full Subject × Group residual table'
  },
  {
    key: 'groupGaps',
    label: '4. Equity & group gaps (plus heatmaps)',
    description: 'Disadvantaged, Sex, SEN, Ethnicity & Prior KS2 gap tables + Residual & Grade heatmaps'
  },
  {
    key: 'progressPrior',
    label: '5. Progress, prior attainment & P8 distribution',
    description: 'KS2 scatter plot, P8 histogram, bin breakdown table, and Prior Band × Group P8 table'
  },
  {
    key: 'studentMovement',
    label: '6. Student movement & transition matrices',
    description: 'Full A8 band and E&M tier transition matrices (plus top improvers/decliners if named lists enabled)'
  },
  {
    key: 'borderlines',
    label: '7. Borderline cohorts & headline impact analysis',
    description: 'E&M 4+/5+ one-grade-away, EBacc one-subject-away, and Multiple U/X counts & lift estimates'
  },
  {
    key: 'attendance',
    label: '8. Attendance, attainment & Persistent Absence deep dive',
    description: 'Attendance band outcomes, PA movement & vulnerable group overlap, and scatter chart'
  },
  {
    key: 'tutorGroups',
    label: '9. Tutor group breakdown',
    description: 'Full tutor group attainment, progress, E&M thresholds, attendance, and U/X comparison'
  },
  {
    key: 'nextSteps',
    label: '10. Leadership lines of enquiry & recommended actions',
    description: 'Evidence-led questions for department line management and pastoral reviews'
  },
  {
    key: 'dataQuality',
    label: '11. Data quality audit & methodology appendix',
    description: 'Cohort matching, missing KS2, per-subject X/blank audit, BTEC scale, and formulas'
  }
];

export const PdfExportModal: React.FC<PdfExportModalProps> = ({
  open,
  anonymise,
  exporting = false,
  onExport,
  onClose
}) => {
  const [selection, setSelection] = useState<SltPdfReportSelection>({ ...DEFAULT_SLT_PDF_SELECTION });
  const [hideNames, setHideNames] = useState<boolean>(anonymise);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  useEffect(() => {
    if (open) {
      setHideNames(anonymise);
      setErrorMsg(null);
    }
  }, [open, anonymise]);

  if (!open) return null;

  const toggleSection = (key: SectionKey) => {
    setErrorMsg(null);
    setSelection(prev => ({ ...prev, [key]: !prev[key] }));
  };

  const setAllSections = (val: boolean) => {
    setErrorMsg(null);
    setSelection(prev => {
      const next = { ...prev };
      for (const item of PDF_SECTION_ITEMS) {
        next[item.key] = val;
      }
      return next;
    });
  };

  const applyPreset = (preset: 'full' | 'governors' | 'curriculum') => {
    setErrorMsg(null);
    if (preset === 'full') {
      setSelection({ ...DEFAULT_SLT_PDF_SELECTION, includeCharts: true });
    } else if (preset === 'governors') {
      setSelection({
        ...DEFAULT_SLT_PDF_SELECTION,
        coverAndContents: true,
        executiveSummary: true,
        subjectAnalysis: true,
        subjectResiduals: false,
        groupGaps: true,
        progressPrior: true,
        studentMovement: false,
        borderlines: true,
        attendance: true,
        tutorGroups: false,
        nextSteps: true,
        dataQuality: true,
        includeCharts: true,
        includeStudentLists: false,
        orientation: 'portrait'
      });
    } else {
      setSelection({
        ...DEFAULT_SLT_PDF_SELECTION,
        coverAndContents: true,
        executiveSummary: true,
        subjectAnalysis: true,
        subjectResiduals: true,
        groupGaps: true,
        progressPrior: true,
        studentMovement: true,
        borderlines: true,
        attendance: false,
        tutorGroups: false,
        nextSteps: true,
        dataQuality: false,
        includeCharts: true,
        includeStudentLists: true,
        orientation: 'landscape'
      });
    }
  };

  const selectedCount = PDF_SECTION_ITEMS.filter(item => selection[item.key]).length;

  const handleConfirm = () => {
    if (selectedCount === 0) {
      setErrorMsg('Please select at least one section to include in the PDF report.');
      return;
    }
    onExport(selection, hideNames);
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 backdrop-blur-[2px] p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Export Comprehensive SLT PDF Report"
    >
      <div className="w-full max-w-2xl max-h-[92vh] bg-[#161e1b] text-[#f8fafc] rounded-lg shadow-2xl border border-[#2d3c36] flex flex-col overflow-hidden">
        <div className="px-6 py-4 bg-[#1c2421] border-b border-[#2d3c36] border-l-[5px] border-l-[#2e6930] flex items-center justify-between">
          <div>
            <h2 className="text-base font-bold text-[#f8fafc]">Export Comprehensive SLT Report (PDF)</h2>
            <p className="text-xs text-[#a8d5ad] mt-0.5">
              Choose which aspects to include to download a ready-to-share .pdf report directly in your browser.
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded hover:bg-[#2d3c36] text-[#cbd5e1] hover:text-white cursor-pointer"
            aria-label="Close PDF export modal"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 overflow-y-auto space-y-5">
          {/* Quick Presets */}
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-1.5">
              <span className="text-[11px] font-bold uppercase tracking-wider text-[#94a3b8] mr-1">Presets:</span>
              <button
                type="button"
                onClick={() => applyPreset('full')}
                className="px-2.5 py-1 text-xs font-semibold rounded bg-[#1f2a26] border border-[#2d3c36] text-[#cbd5e1] hover:border-[#4ade80] hover:text-white cursor-pointer"
              >
                Full In-Depth Report
              </button>
              <button
                type="button"
                onClick={() => applyPreset('governors')}
                className="px-2.5 py-1 text-xs font-semibold rounded bg-[#1f2a26] border border-[#2d3c36] text-[#cbd5e1] hover:border-[#4ade80] hover:text-white cursor-pointer"
              >
                Governors / Executive Brief
              </button>
              <button
                type="button"
                onClick={() => applyPreset('curriculum')}
                className="px-2.5 py-1 text-xs font-semibold rounded bg-[#1f2a26] border border-[#2d3c36] text-[#cbd5e1] hover:border-[#4ade80] hover:text-white cursor-pointer"
              >
                Curriculum &amp; HoD Review
              </button>
            </div>
            <div className="space-x-3 text-xs">
              <button
                type="button"
                onClick={() => setAllSections(true)}
                className="text-[#4ade80] font-bold hover:underline cursor-pointer"
              >
                Select all
              </button>
              <button
                type="button"
                onClick={() => setAllSections(false)}
                className="text-[#94a3b8] font-semibold hover:text-white hover:underline cursor-pointer"
              >
                Clear all
              </button>
            </div>
          </div>

          {/* Section Checkboxes */}
          <div className="space-y-1.5">
            {PDF_SECTION_ITEMS.map(item => (
              <label
                key={item.key}
                className="flex items-start gap-2.5 text-xs px-3 py-2.5 rounded border bg-[#1f2a26] border-[#2d3c36] text-[#f8fafc] hover:border-[#2e6930] cursor-pointer"
              >
                <input
                  type="checkbox"
                  checked={selection[item.key]}
                  onChange={() => toggleSection(item.key)}
                  className="mt-0.5 accent-[#4ade80]"
                />
                <span>
                  <span className="font-bold text-[#f8fafc] block">{item.label}</span>
                  <span className="text-[11px] text-[#94a3b8]">{item.description}</span>
                </span>
              </label>
            ))}
          </div>

          {/* Depth, Privacy & Orientation Options */}
          <div className="grid grid-cols-1 md:grid-cols-2 gap-3 pt-2 border-t border-[#2d3c36]">
            <div className="space-y-2.5">
              <div className="text-[11px] font-bold uppercase tracking-wider text-[#94a3b8]">Detail &amp; Privacy</div>
              <label className="flex items-start gap-2.5 text-xs p-2.5 rounded bg-[#1f2a26] border border-[#2d3c36] cursor-pointer">
                <input
                  type="checkbox"
                  checked={selection.includeCharts}
                  onChange={e => setSelection(prev => ({ ...prev, includeCharts: e.target.checked }))}
                  className="mt-0.5 accent-[#4ade80]"
                />
                <span>
                  <strong className="text-[#f8fafc]">Include embedded charts &amp; heatmaps</strong>
                  <span className="block text-[11px] text-[#94a3b8]">Subject bars, residuals, heatmaps, KS2 &amp; attendance scatters, P8 histogram</span>
                </span>
              </label>

              <label className="flex items-start gap-2.5 text-xs p-2.5 rounded bg-[#451a03]/60 border border-[#92400e] text-[#fde68a] cursor-pointer">
                <input
                  type="checkbox"
                  checked={selection.includeStudentLists}
                  onChange={e => setSelection(prev => ({ ...prev, includeStudentLists: e.target.checked }))}
                  className="mt-0.5 accent-[#4ade80]"
                />
                <span>
                  <strong className="text-[#fbbf24]">Include individual student lists</strong>
                  <span className="block text-[11px] text-[#fde68a]/90">
                    Adds full borderline cohorts &amp; top A8 improvers/decliners tables (unchecked = counts only).
                  </span>
                </span>
              </label>

              <label className="flex items-start gap-2.5 text-xs p-2.5 rounded bg-[#1f2a26] border border-[#2d3c36] cursor-pointer">
                <input
                  type="checkbox"
                  checked={hideNames}
                  onChange={e => setHideNames(e.target.checked)}
                  className="mt-0.5 accent-[#4ade80]"
                />
                <span>
                  <strong className="text-[#f8fafc]">Hide student names (Admission Numbers only)</strong>
                  <span className="block text-[11px] text-[#94a3b8]">Replaces full names with Admission Numbers across all tables.</span>
                </span>
              </label>
            </div>

            <div className="space-y-2.5">
              <div className="text-[11px] font-bold uppercase tracking-wider text-[#94a3b8]">Page Orientation</div>
              <div className="space-y-2">
                <label className="flex items-start gap-2.5 text-xs p-2.5 rounded bg-[#1f2a26] border border-[#2d3c36] cursor-pointer">
                  <input
                    type="radio"
                    name="slt-pdf-orientation"
                    checked={selection.orientation === 'portrait'}
                    onChange={() => setSelection(prev => ({ ...prev, orientation: 'portrait' }))}
                    className="mt-0.5 accent-[#4ade80]"
                  />
                  <span>
                    <strong className="text-[#f8fafc]">A4 Portrait</strong>
                    <span className="block text-[11px] text-[#94a3b8]">Standard formal leadership &amp; governors report layout.</span>
                  </span>
                </label>
                <label className="flex items-start gap-2.5 text-xs p-2.5 rounded bg-[#1f2a26] border border-[#2d3c36] cursor-pointer">
                  <input
                    type="radio"
                    name="slt-pdf-orientation"
                    checked={selection.orientation === 'landscape'}
                    onChange={() => setSelection(prev => ({ ...prev, orientation: 'landscape' }))}
                    className="mt-0.5 accent-[#4ade80]"
                  />
                  <span>
                    <strong className="text-[#f8fafc]">A4 Landscape</strong>
                    <span className="block text-[11px] text-[#94a3b8]">Best for wide cross-group residual matrices and full subject heatmaps.</span>
                  </span>
                </label>
              </div>
            </div>
          </div>

          {errorMsg && (
            <div className="p-3 rounded bg-[#450a0a] border border-[#991b1b] text-xs text-[#fecaca]" role="alert">
              {errorMsg}
            </div>
          )}
        </div>

        <div className="px-6 py-4 bg-[#0e1412] border-t border-[#2d3c36] flex items-center justify-between gap-2.5">
          <span className="text-xs text-[#94a3b8]">
            {selectedCount} of {PDF_SECTION_ITEMS.length} sections selected
          </span>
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
              onClick={handleConfirm}
              disabled={exporting}
              className="inline-flex items-center gap-1.5 px-4 py-2 text-xs font-bold text-white bg-[#2e6930] hover:bg-[#235025] disabled:opacity-50 rounded-md cursor-pointer"
            >
              <FileText className="w-4 h-4" />
              {exporting ? 'Generating PDF…' : 'Download PDF Report'}
            </button>
          </div>
        </div>
      </div>
    </div>
  );
};
