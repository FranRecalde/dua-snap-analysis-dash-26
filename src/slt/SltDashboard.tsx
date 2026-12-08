import React, { useMemo, useRef, useState } from 'react';
import {
  AlertCircle,
  Building2,
  CheckCircle2,
  Eye,
  EyeOff,
  FileSpreadsheet,
  FileText,
  FolderOpen,
  Presentation,
  RotateCcw,
  Search,
  Settings,
  Upload
} from 'lucide-react';
import {
  DEFAULT_SLT_FILTERS,
  DEFAULT_SLT_SETTINGS,
  DrillDownContext,
  SltFilters,
  SltPdfReportSelection,
  SltPptxSlideSelection,
  SltSettings
} from './types';
import {
  parseBroadsheetMatrix,
  readSpreadsheetFileToMatrix
} from './parser';
import { formatStudentDisplay, runSltAnalysis } from './analysis';
import {
  GroupGapsPage,
  HeadlineDashboardPage,
  SubjectComparisonPage,
  SubjectResidualsPage
} from './pages/CoreAnalysisPages';
import {
  AttendanceAttainmentPage,
  DataQualityPage,
  ProgressPriorPage,
  StudentMovementPage,
  TutorGroupPage
} from './pages/CohortAnalysisPages';
import { DrillDownDrawer } from './components/DrillDownDrawer';
import { StudentProfileModal } from './components/StudentProfileModal';
import { SettingsModal } from './components/SettingsModal';
import { PptxExportModal } from './components/PptxExportModal';
import { PdfExportModal } from './components/PdfExportModal';
import { exportSltPowerPoint } from './pptxExport';
import { exportSltPdf } from './pdfExport';

type SltTabKey =
  | 'headline'
  | 'subjects'
  | 'residuals'
  | 'gaps'
  | 'progress'
  | 'movement'
  | 'attendance'
  | 'tutors'
  | 'quality';

const SLT_TABS: Array<{ key: SltTabKey; label: string }> = [
  { key: 'headline', label: 'Headline Dashboard' },
  { key: 'subjects', label: 'Subject Comparison' },
  { key: 'residuals', label: 'Subject Residuals' },
  { key: 'gaps', label: 'Group Gaps' },
  { key: 'progress', label: 'Progress & KS2' },
  { key: 'movement', label: 'Movement & Borderlines' },
  { key: 'attendance', label: 'Attendance' },
  { key: 'tutors', label: 'Tutor Groups' },
  { key: 'quality', label: 'Data Quality' }
];

interface RawUploadedSlot {
  fileName: string;
  matrix: unknown[][];
}

export const SltDashboard: React.FC = () => {
  // Strictly in-memory state (never persisted to localStorage)
  const [rawA, setRawA] = useState<RawUploadedSlot | null>(null);
  const [rawB, setRawB] = useState<RawUploadedSlot | null>(null);
  const [labelA, setLabelA] = useState('June (Year 10 Mocks)');
  const [labelB, setLabelB] = useState('November (Year 11 Mocks 1)');
  const [uploadError, setUploadError] = useState<string | null>(null);
  const [dragSlot, setDragSlot] = useState<'A' | 'B' | null>(null);

  const [settings, setSettings] = useState<SltSettings>({ ...DEFAULT_SLT_SETTINGS });
  const [filters, setFilters] = useState<SltFilters>({ ...DEFAULT_SLT_FILTERS });
  const [anonymise, setAnonymise] = useState(false);
  const [activeTab, setActiveTab] = useState<SltTabKey>('headline');

  // Interactive overlays
  const [drillDown, setDrillDown] = useState<DrillDownContext | null>(null);
  const [selectedStudentAdm, setSelectedStudentAdm] = useState<string | null>(null);
  const [studentSearchQuery, setStudentSearchQuery] = useState('');
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [pptxModalOpen, setPptxModalOpen] = useState(false);
  const [pdfModalOpen, setPdfModalOpen] = useState(false);
  const [pptxExporting, setPptxExporting] = useState(false);
  const [pdfExporting, setPdfExporting] = useState(false);
  const [statusNotice, setStatusNotice] = useState<string | null>(null);

  const fileInputA = useRef<HTMLInputElement>(null);
  const fileInputB = useRef<HTMLInputElement>(null);

  // Re-parse snapshots reactively when raw matrices, labels, or settings change
  const snapshotA = useMemo(() => {
    if (!rawA) return null;
    try {
      return parseBroadsheetMatrix(rawA.matrix, rawA.fileName, 'A', labelA, settings);
    } catch {
      return null;
    }
  }, [rawA, labelA, settings]);

  const snapshotB = useMemo(() => {
    if (!rawB) return null;
    try {
      return parseBroadsheetMatrix(rawB.matrix, rawB.fileName, 'B', labelB, settings);
    } catch {
      return null;
    }
  }, [rawB, labelB, settings]);

  const analysis = useMemo(() => {
    if (!snapshotA || !snapshotB) return null;
    return runSltAnalysis(snapshotA, snapshotB, null, filters, settings);
  }, [snapshotA, snapshotB, filters, settings]);

  const handleUploadSlot = async (slot: 'A' | 'B', file: File | undefined) => {
    if (!file) return;
    setUploadError(null);
    setStatusNotice(null);
    try {
      const matrix = await readSpreadsheetFileToMatrix(file);
      if (slot === 'A') {
        const cleanDefault = file.name.replace(/\.(xlsx|xls|csv)$/i, '').replace(/[_-]+/g, ' ').trim();
        parseBroadsheetMatrix(matrix, file.name, 'A', cleanDefault || labelA, settings);
        setRawA({ fileName: file.name, matrix });
        if (!rawA && cleanDefault) setLabelA(cleanDefault.slice(0, 40));
      } else {
        const cleanDefault = file.name.replace(/\.(xlsx|xls|csv)$/i, '').replace(/[_-]+/g, ' ').trim();
        parseBroadsheetMatrix(matrix, file.name, 'B', cleanDefault || labelB, settings);
        setRawB({ fileName: file.name, matrix });
        if (!rawB && cleanDefault) setLabelB(cleanDefault.slice(0, 40));
      }
    } catch (err: unknown) {
      setUploadError(err instanceof Error ? err.message : `Could not parse "${file.name}".`);
    }
  };

  const handleDropSlot = (slot: 'A' | 'B', e: React.DragEvent) => {
    e.preventDefault();
    setDragSlot(null);
    const file = e.dataTransfer.files?.[0];
    if (file) {
      void handleUploadSlot(slot, file);
    }
  };

  const handleResetAll = () => {
    setRawA(null);
    setRawB(null);
    setLabelA('June (Year 10 Mocks)');
    setLabelB('November (Year 11 Mocks 1)');
    setFilters({ ...DEFAULT_SLT_FILTERS });
    setUploadError(null);
    setStatusNotice('Cleared all SLT broadsheets from memory.');
    if (fileInputA.current) fileInputA.current.value = '';
    if (fileInputB.current) fileInputB.current.value = '';
  };

  // Student quick-search results
  const searchMatches = useMemo(() => {
    if (!analysis || !studentSearchQuery.trim()) return [];
    const q = studentSearchQuery.trim().toLowerCase();
    const seen = new Set<string>();
    const results = [];
    for (const s of [...analysis.studentsB, ...analysis.studentsA]) {
      if (seen.has(s.admissionNumber)) continue;
      seen.add(s.admissionNumber);
      const display = formatStudentDisplay(s, anonymise).toLowerCase();
      if (display.includes(q) || s.admissionNumber.toLowerCase().includes(q) || s.tutorGroup.toLowerCase().includes(q)) {
        results.push(s);
        if (results.length >= 8) break;
      }
    }
    return results;
  }, [analysis, studentSearchQuery, anonymise]);

  const handleExportPptx = async (selection: SltPptxSlideSelection) => {
    if (!analysis) return;
    setPptxExporting(true);
    try {
      const fileName = await exportSltPowerPoint({
        analysis,
        filters,
        settings,
        selection,
        anonymise
      });
      setPptxModalOpen(false);
      setStatusNotice(`Downloaded ${fileName}`);
    } catch (err: unknown) {
      setUploadError(err instanceof Error ? err.message : 'PowerPoint export failed.');
    } finally {
      setPptxExporting(false);
    }
  };

  const handleExportPdf = async (selection: SltPdfReportSelection, hideNames: boolean) => {
    if (!analysis) return;
    setPdfExporting(true);
    try {
      const fileName = await exportSltPdf({
        analysis,
        filters,
        settings,
        anonymise: hideNames,
        selection,
        includeBorderlineNames: selection.includeStudentLists
      });
      setPdfModalOpen(false);
      setStatusNotice(`Downloaded ${fileName}`);
    } catch (err: unknown) {
      setUploadError(err instanceof Error ? err.message : 'PDF export failed.');
    } finally {
      setPdfExporting(false);
    }
  };

  return (
    <div className="min-h-[calc(100vh-52px)] bg-[#0e1412] text-[#f8fafc]">
      <div className="max-w-[1280px] mx-auto px-5 py-6 pb-16 space-y-6">
        {/* Masthead Header mirroring HoD .app-header */}
        <div className="bg-[#161e1b] border border-[#2d3c36] border-l-[5px] border-l-[#2e6930] rounded-lg px-6 py-5 shadow-md flex flex-wrap items-center justify-between gap-4">
          <div className="flex items-center gap-4">
            <div className="w-13 h-13 rounded-md bg-[#2e6930] text-white flex items-center justify-center shrink-0 shadow-[0_2px_6px_rgba(46,105,48,0.45)]">
              <Building2 className="w-7 h-7" />
            </div>
            <div>
              <div className="text-xs font-extrabold tracking-widest uppercase text-[#4ade80]">
                DIXONS UNITY ACADEMY
              </div>
              <h1 className="text-2xl font-bold text-[#f8fafc] tracking-tight mt-0.5">
                Whole-School Broadsheet Dashboard
              </h1>
              <p className="text-sm text-[#94a3b8] mt-0.5">
                Private, browser-only cohort comparison for Senior Leadership Team
              </p>
            </div>
          </div>

          <div className="flex items-center gap-3">
            <span className="inline-flex items-center px-3.5 py-1.5 rounded-full bg-[#16291b] border border-[#235025] text-[#4ade80] text-xs font-bold tracking-wide whitespace-nowrap">
              Senior Leadership Hub
            </span>
          </div>
        </div>

        {/* 2 Upload Dropzone Cards (Snapshot A Baseline & Snapshot B Latest) */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-5">
          {/* Snapshot A (Baseline) */}
          <div
            onDragOver={e => {
              e.preventDefault();
              setDragSlot('A');
            }}
            onDragLeave={() => setDragSlot(null)}
            onDrop={e => handleDropSlot('A', e)}
            className={`rounded-lg p-6 text-center transition-all flex flex-col justify-between shadow-sm ${
              rawA
                ? 'bg-[#052e16]/75 border-2 border-solid border-[#166534]'
                : dragSlot === 'A'
                  ? 'bg-[#16291b] border-2 border-dashed border-[#4ade80]'
                  : 'bg-[#161e1b] border-2 border-dashed border-[#2d3c36] hover:border-[#2e6930]'
            }`}
          >
            <div>
              <div className="flex items-center justify-center gap-2 mb-4">
                <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded text-[11px] font-bold tracking-wider uppercase bg-[#451a03] text-[#fbbf24] border border-[#92400e]">
                  {rawA ? <CheckCircle2 className="w-3.5 h-3.5 text-[#4ade80]" /> : null}
                  OLDER DATA · BASELINE (A)
                </span>
              </div>

              <div className="w-11 h-11 rounded-md bg-[#1f2a26] border border-[#2d3c36] text-[#fbbf24] flex items-center justify-center mx-auto mb-3">
                <FolderOpen className="w-6 h-6" />
              </div>

              <h2 className="text-base font-bold text-[#f8fafc]">
                Snapshot A — Baseline (e.g. June)
              </h2>
              <p className="text-xs text-[#94a3b8] mt-1.5 leading-relaxed">
                Drag and drop or browse your earlier Bromcom Result Broadsheet (<code>.xlsx</code> or <code>.csv</code>).
              </p>

              <label className="block text-left mt-4">
                <span className="text-[11px] font-bold uppercase tracking-wider text-[#94a3b8]">Snapshot A label</span>
                <input
                  type="text"
                  value={labelA}
                  onChange={e => setLabelA(e.target.value)}
                  className="mt-1 w-full px-3 py-2 text-xs bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                />
              </label>
            </div>

            <div className="mt-4 pt-2 space-y-2">
              <input
                ref={fileInputA}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={e => handleUploadSlot('A', e.target.files?.[0])}
              />
              <button
                type="button"
                onClick={() => fileInputA.current?.click()}
                className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 text-xs font-bold text-white bg-[#2e6930] hover:bg-[#235025] rounded-md shadow-sm transition-colors cursor-pointer"
              >
                <Upload className="w-4 h-4" />
                {rawA ? 'Replace Snapshot A File' : 'Choose Snapshot A (Baseline)'}
              </button>
              {snapshotA && rawA && (
                <div className="text-xs text-[#86efac] font-medium tabular-nums truncate" title={rawA.fileName}>
                  ✓ {snapshotA.students.length} pupils · {snapshotA.subjects.length} subjects · {rawA.fileName}
                </div>
              )}
            </div>
          </div>

          {/* Snapshot B (Latest) */}
          <div
            onDragOver={e => {
              e.preventDefault();
              setDragSlot('B');
            }}
            onDragLeave={() => setDragSlot(null)}
            onDrop={e => handleDropSlot('B', e)}
            className={`rounded-lg p-6 text-center transition-all flex flex-col justify-between shadow-sm ${
              rawB
                ? 'bg-[#052e16]/75 border-2 border-solid border-[#166534]'
                : dragSlot === 'B'
                  ? 'bg-[#16291b] border-2 border-dashed border-[#4ade80]'
                  : 'bg-[#161e1b] border-2 border-dashed border-[#2d3c36] hover:border-[#2e6930]'
            }`}
          >
            <div>
              <div className="flex items-center justify-center gap-2 mb-4">
                <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded text-[11px] font-bold tracking-wider uppercase bg-[#052e16] text-[#4ade80] border border-[#166534]">
                  {rawB ? <CheckCircle2 className="w-3.5 h-3.5 text-[#4ade80]" /> : null}
                  LATEST DATA · SNAPSHOT B
                </span>
              </div>

              <div className="w-11 h-11 rounded-md bg-[#1f2a26] border border-[#2d3c36] text-[#4ade80] flex items-center justify-center mx-auto mb-3">
                <FolderOpen className="w-6 h-6" />
              </div>

              <h2 className="text-base font-bold text-[#f8fafc]">
                Snapshot B — Latest (e.g. November)
              </h2>
              <p className="text-xs text-[#94a3b8] mt-1.5 leading-relaxed">
                Drag and drop or browse your current Bromcom Result Broadsheet to measure cohort progress from Snapshot A.
              </p>

              <label className="block text-left mt-4">
                <span className="text-[11px] font-bold uppercase tracking-wider text-[#94a3b8]">Snapshot B label</span>
                <input
                  type="text"
                  value={labelB}
                  onChange={e => setLabelB(e.target.value)}
                  className="mt-1 w-full px-3 py-2 text-xs bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                />
              </label>
            </div>

            <div className="mt-4 pt-2 space-y-2">
              <input
                ref={fileInputB}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={e => handleUploadSlot('B', e.target.files?.[0])}
              />
              <button
                type="button"
                onClick={() => fileInputB.current?.click()}
                className="w-full inline-flex items-center justify-center gap-2 px-4 py-2.5 text-xs font-bold text-white bg-[#2e6930] hover:bg-[#235025] rounded-md shadow-sm transition-colors cursor-pointer"
              >
                <Upload className="w-4 h-4" />
                {rawB ? 'Replace Snapshot B File' : 'Choose Snapshot B (Latest)'}
              </button>
              {snapshotB && rawB && (
                <div className="text-xs text-[#86efac] font-medium tabular-nums truncate" title={rawB.fileName}>
                  ✓ {snapshotB.students.length} pupils · {snapshotB.subjects.length} subjects · {rawB.fileName}
                </div>
              )}
            </div>
          </div>

        </div>

        {/* HoD-style Action Button Bar (Exports, Hide Names, Settings, Start Again) */}
        <div className="flex flex-wrap items-center gap-2.5">
          <button
            type="button"
            disabled={!analysis}
            onClick={() => setPdfModalOpen(true)}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-bold text-white bg-[#2e6930] hover:bg-[#235025] disabled:opacity-45 disabled:cursor-not-allowed rounded-md shadow-sm transition-colors cursor-pointer whitespace-nowrap"
          >
            <FileText className="w-3.5 h-3.5" />
            Export SLT Report (PDF)
          </button>

          <button
            type="button"
            disabled={!analysis}
            onClick={() => setPptxModalOpen(true)}
            className="inline-flex items-center gap-2 px-4 py-2 text-xs font-bold text-white bg-[#2e6930] hover:bg-[#235025] disabled:opacity-45 disabled:cursor-not-allowed rounded-md shadow-sm transition-colors cursor-pointer whitespace-nowrap"
          >
            <Presentation className="w-3.5 h-3.5" />
            Export SLT Pack (PowerPoint)
          </button>

          <button
            type="button"
            onClick={() => setAnonymise(v => !v)}
            className={`inline-flex items-center gap-2 px-3.5 py-2 text-xs font-bold rounded-md border transition-colors cursor-pointer whitespace-nowrap ${
              anonymise
                ? 'bg-[#451a03] border-[#92400e] text-[#fbbf24]'
                : 'bg-[#161e1b] border-[#2d3c36] text-[#cbd5e1] hover:bg-[#1f2a26] hover:text-white'
            }`}
          >
            {anonymise ? <EyeOff className="w-3.5 h-3.5" /> : <Eye className="w-3.5 h-3.5" />}
            Hide names: {anonymise ? 'On' : 'Off'}
          </button>

          <button
            type="button"
            onClick={() => setSettingsOpen(true)}
            className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-bold text-[#cbd5e1] bg-[#161e1b] border border-[#2d3c36] hover:bg-[#1f2a26] hover:text-white rounded-md transition-colors cursor-pointer whitespace-nowrap"
          >
            <Settings className="w-3.5 h-3.5" />
            Settings
          </button>

          {(rawA || rawB) && (
            <button
              type="button"
              onClick={handleResetAll}
              className="inline-flex items-center gap-2 px-3.5 py-2 text-xs font-bold text-[#fca5a5] bg-[#450a0a]/60 border border-[#991b1b] hover:bg-[#7f1d1d]/70 rounded-md transition-colors cursor-pointer whitespace-nowrap"
            >
              <RotateCcw className="w-3.5 h-3.5" />
              Start again
            </button>
          )}
        </div>

        {uploadError && (
          <div className="flex items-center gap-2.5 bg-[#450a0a] border border-[#991b1b] text-[#fecaca] px-4 py-3 rounded-lg text-xs" role="alert">
            <AlertCircle className="w-4 h-4 shrink-0 text-[#f87171]" />
            <span>{uploadError}</span>
          </div>
        )}

        {statusNotice && (
          <div className="bg-[#052e16] border border-[#166534] text-[#bbf7d0] px-4 py-3 rounded-lg text-xs flex items-center justify-between gap-3">
            <span>{statusNotice}</span>
            <button type="button" onClick={() => setStatusNotice(null)} className="text-[#4ade80] font-bold hover:underline cursor-pointer">
              Dismiss
            </button>
          </div>
        )}

        {/* Empty State */}
        {!analysis ? (
          <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg px-8 py-12 text-center shadow-sm">
            <div className="w-14 h-14 rounded-lg bg-[#16291b] border border-[#235025] text-[#4ade80] flex items-center justify-center mx-auto mb-4">
              <FileSpreadsheet className="w-7 h-7" />
            </div>
            <h2 className="text-lg font-bold text-[#f8fafc]">
              Upload Snapshot A and Snapshot B to begin SLT analysis
            </h2>
            <p className="text-sm text-[#94a3b8] mt-2 max-w-2xl mx-auto leading-relaxed">
              Accepts Bromcom &quot;Result Broadsheet&quot; exports in <code className="text-[#cbd5e1] bg-[#1f2a26] px-1.5 py-0.5 rounded">.xlsx</code> or{' '}
              <code className="text-[#cbd5e1] bg-[#1f2a26] px-1.5 py-0.5 rounded">.csv</code>. Fixed demographic and headline columns are detected automatically by header name, and every column after <em>Total Non GCSE Entries</em> is parsed as a subject (including Combined Science double grades like <code className="text-[#cbd5e1] bg-[#1f2a26] px-1.5 py-0.5 rounded">6-5</code> and BTEC/Tech Award grades <code className="text-[#cbd5e1] bg-[#1f2a26] px-1.5 py-0.5 rounded">L1P</code>–<code className="text-[#cbd5e1] bg-[#1f2a26] px-1.5 py-0.5 rounded">L2D*</code>).
            </p>
          </div>
        ) : (
          <>
            {/* Cohort Match Summary & Student Quick Search */}
            <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg px-5 py-4 flex flex-wrap items-center justify-between gap-4 shadow-sm">
              <div className="text-xs text-[#cbd5e1] tabular-nums flex flex-wrap items-center gap-2">
                <strong className="text-[#f8fafc] uppercase tracking-wider text-[11px]">Cohort match:</strong>
                <span className="px-2 py-0.5 rounded bg-[#052e16] border border-[#166534] font-bold text-[#4ade80]">
                  {analysis.dataQuality.matchedCount} matched
                </span>
                <button
                  type="button"
                  onClick={() =>
                    setDrillDown({
                      title: `Leavers (in ${analysis.snapshotALabel} only)`,
                      subtitle: `${analysis.dataQuality.leavers.length} students`,
                      admissionNumbers: analysis.dataQuality.leavers.map(s => s.admissionNumber)
                    })
                  }
                  className="px-2 py-0.5 rounded bg-[#1f2a26] border border-[#2d3c36] hover:border-[#2e6930] font-semibold text-[#cbd5e1] cursor-pointer"
                >
                  {analysis.dataQuality.leavers.length} leavers (A only)
                </button>
                <button
                  type="button"
                  onClick={() =>
                    setDrillDown({
                      title: `Joiners (in ${analysis.snapshotBLabel} only)`,
                      subtitle: `${analysis.dataQuality.joiners.length} students`,
                      admissionNumbers: analysis.dataQuality.joiners.map(s => s.admissionNumber)
                    })
                  }
                  className="px-2 py-0.5 rounded bg-[#1f2a26] border border-[#2d3c36] hover:border-[#2e6930] font-semibold text-[#cbd5e1] cursor-pointer"
                >
                  {analysis.dataQuality.joiners.length} joiners (B only)
                </button>
              </div>

              {/* Student Quick Search */}
              <div className="relative">
                <Search className="w-3.5 h-3.5 text-[#94a3b8] absolute left-3 top-1/2 -translate-y-1/2" />
                <input
                  type="text"
                  value={studentSearchQuery}
                  onChange={e => setStudentSearchQuery(e.target.value)}
                  placeholder={anonymise ? 'Search Admission No…' : 'Find student profile…'}
                  className="w-60 pl-9 pr-3 py-2 text-xs bg-[#1f2a26] border border-[#2d3c36] text-[#f8fafc] placeholder-[#94a3b8] rounded-md focus:outline-none focus:border-[#4ade80]"
                />
                {searchMatches.length > 0 && (
                  <div className="absolute right-0 mt-1.5 w-76 bg-[#161e1b] border border-[#2d3c36] rounded-md shadow-xl z-30 divide-y divide-[#1f2a26]">
                    {searchMatches.map(s => (
                      <button
                        key={s.admissionNumber}
                        type="button"
                        onClick={() => {
                          setSelectedStudentAdm(s.admissionNumber);
                          setStudentSearchQuery('');
                        }}
                        className="w-full px-3.5 py-2.5 text-left text-xs hover:bg-[#1f2a26] flex items-center justify-between gap-2 cursor-pointer"
                      >
                        <span className="font-semibold text-[#f8fafc]">{formatStudentDisplay(s, anonymise)}</span>
                        <span className="text-[#94a3b8]">{s.tutorGroup || s.admissionNumber}</span>
                      </button>
                    ))}
                  </div>
                )}
              </div>
            </div>

            {/* Global Filter Bar */}
            <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 space-y-4 shadow-sm">
              <div className="flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-3 text-xs">
                  <div className="inline-flex bg-[#0e1412] border border-[#2d3c36] p-1 rounded-md">
                    <button
                      type="button"
                      onClick={() => setFilters(f => ({ ...f, cohortScope: 'matched' }))}
                      className={`px-3 py-1.5 rounded text-xs font-bold transition-colors cursor-pointer ${
                        filters.cohortScope === 'matched'
                          ? 'bg-[#2e6930] text-white'
                          : 'text-[#94a3b8] hover:text-white'
                      }`}
                    >
                      Matched students ({analysis.dataQuality.matchedCount})
                    </button>
                    <button
                      type="button"
                      onClick={() => setFilters(f => ({ ...f, cohortScope: 'all' }))}
                      className={`px-3 py-1.5 rounded text-xs font-bold transition-colors cursor-pointer ${
                        filters.cohortScope === 'all'
                          ? 'bg-[#2e6930] text-white'
                          : 'text-[#94a3b8] hover:text-white'
                      }`}
                    >
                      All students in each snapshot
                    </button>
                  </div>

                  <label className="inline-flex items-center gap-2 px-3 py-1.5 bg-[#1f2a26] border border-[#2d3c36] rounded-md cursor-pointer hover:border-[#2e6930]">
                    <input
                      type="checkbox"
                      checked={filters.excludeApConnect}
                      onChange={e => setFilters(f => ({ ...f, excludeApConnect: e.target.checked }))}
                      className="accent-[#4ade80]"
                    />
                    <span className="font-semibold text-[#cbd5e1]">
                      Exclude AP / Connect ({analysis.apImpact.apCountB})
                    </span>
                  </label>
                </div>

                <button
                  type="button"
                  onClick={() => setFilters({ ...DEFAULT_SLT_FILTERS })}
                  className="text-xs font-bold text-[#4ade80] hover:underline cursor-pointer"
                >
                  Reset filters
                </button>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-2.5 text-xs">
                <select
                  aria-label="Filter by Sex"
                  value={filters.sex}
                  onChange={e => setFilters(f => ({ ...f, sex: e.target.value }))}
                  className="px-2.5 py-2 bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                >
                  <option value="ALL">Sex: All</option>
                  <option value="M">Male</option>
                  <option value="F">Female</option>
                </select>

                <select
                  aria-label="Filter by Disadvantaged"
                  value={filters.disadvantaged}
                  onChange={e => setFilters(f => ({ ...f, disadvantaged: e.target.value }))}
                  className="px-2.5 py-2 bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                >
                  <option value="ALL">Disadv: All</option>
                  <option value="Yes">Disadvantaged</option>
                  <option value="No">Non-Disadvantaged</option>
                </select>

                <select
                  aria-label="Filter by SEN"
                  value={filters.sen}
                  onChange={e => setFilters(f => ({ ...f, sen: e.target.value }))}
                  className="px-2.5 py-2 bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                >
                  <option value="ALL">SEN: All</option>
                  <option value="ALL_SEN">All SEN (K + E)</option>
                  <option value="K">{settings.senLabels.K}</option>
                  <option value="E">{settings.senLabels.E}</option>
                  <option value="N">{settings.senLabels.N}</option>
                </select>

                <select
                  aria-label="Filter by Ethnicity"
                  value={filters.ethnicity}
                  onChange={e => setFilters(f => ({ ...f, ethnicity: e.target.value }))}
                  className="px-2.5 py-2 bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                >
                  <option value="ALL">Ethnicity: All</option>
                  {analysis.filterOptions.ethnicities.map(eth => (
                    <option key={eth} value={eth}>{eth}</option>
                  ))}
                </select>

                <select
                  aria-label="Filter by Prior Attainment"
                  value={filters.priorAttainment}
                  onChange={e => setFilters(f => ({ ...f, priorAttainment: e.target.value }))}
                  className="px-2.5 py-2 bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                >
                  <option value="ALL">Prior KS2: All</option>
                  <option value="High">High (≥110)</option>
                  <option value="Middle">Middle (100–109.5)</option>
                  <option value="Low">Low (&lt;100)</option>
                  <option value="No KS2">No KS2</option>
                </select>

                <select
                  aria-label="Filter by Attendance Band"
                  value={filters.attendanceBand}
                  onChange={e => setFilters(f => ({ ...f, attendanceBand: e.target.value }))}
                  className="px-2.5 py-2 bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                >
                  <option value="ALL">Attendance: All</option>
                  <option value="≥ 96%">≥ 96%</option>
                  <option value="90–95.99%">90–95.99%</option>
                  <option value="< 90%">&lt; 90% (PA)</option>
                </select>

                <select
                  aria-label="Filter by Tutor Group"
                  value={filters.tutorGroup}
                  onChange={e => setFilters(f => ({ ...f, tutorGroup: e.target.value }))}
                  className="px-2.5 py-2 bg-[#1f2a26] border border-[#2d3c36] rounded-md text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                >
                  <option value="ALL">Tutor Group: All</option>
                  {analysis.filterOptions.tutorGroups.map(tg => (
                    <option key={tg} value={tg}>{tg}</option>
                  ))}
                </select>
              </div>
            </div>

            {/* 9 Analysis Tabs */}
            <nav
              className="flex items-center gap-1.5 overflow-x-auto bg-[#161e1b] border border-[#2d3c36] p-1.5 rounded-lg shadow-sm"
              aria-label="SLT Analysis Sections"
            >
              {SLT_TABS.map(tab => (
                <button
                  key={tab.key}
                  type="button"
                  onClick={() => setActiveTab(tab.key)}
                  className={`px-3.5 py-2 text-xs font-bold whitespace-nowrap shrink-0 rounded-md transition-colors cursor-pointer ${
                    activeTab === tab.key
                      ? 'bg-[#2e6930] text-white shadow-sm'
                      : 'text-[#cbd5e1] hover:bg-[#1f2a26] hover:text-white'
                  }`}
                >
                  {tab.label}
                </button>
              ))}
            </nav>

            {/* Active Analysis Page */}
            <div>
              {activeTab === 'headline' && (
                <HeadlineDashboardPage
                  analysis={analysis}
                  onDrillDown={setDrillDown}
                />
              )}
              {activeTab === 'subjects' && (
                <SubjectComparisonPage analysis={analysis} onDrillDown={setDrillDown} />
              )}
              {activeTab === 'residuals' && (
                <SubjectResidualsPage analysis={analysis} settings={settings} onDrillDown={setDrillDown} />
              )}
              {activeTab === 'gaps' && (
                <GroupGapsPage analysis={analysis} settings={settings} onDrillDown={setDrillDown} />
              )}
              {activeTab === 'progress' && (
                <ProgressPriorPage
                  analysis={analysis}
                  settings={settings}
                  anonymise={anonymise}
                  onDrillDown={setDrillDown}
                  onSelectStudent={setSelectedStudentAdm}
                />
              )}
              {activeTab === 'movement' && (
                <StudentMovementPage
                  analysis={analysis}
                  anonymise={anonymise}
                  onDrillDown={setDrillDown}
                  onSelectStudent={setSelectedStudentAdm}
                />
              )}
              {activeTab === 'attendance' && (
                <AttendanceAttainmentPage
                  analysis={analysis}
                  settings={settings}
                  anonymise={anonymise}
                  onDrillDown={setDrillDown}
                  onSelectStudent={setSelectedStudentAdm}
                />
              )}
              {activeTab === 'tutors' && (
                <TutorGroupPage analysis={analysis} settings={settings} onDrillDown={setDrillDown} />
              )}
              {activeTab === 'quality' && (
                <DataQualityPage analysis={analysis} anonymise={anonymise} onDrillDown={setDrillDown} />
              )}
            </div>
          </>
        )}
      </div>

      {/* Overlays */}
      {analysis && (
        <>
          <DrillDownDrawer
            context={drillDown}
            studentLookupA={analysis.studentLookupA}
            studentLookupB={analysis.studentLookupB}
            anonymise={anonymise}
            onClose={() => setDrillDown(null)}
            onSelectStudent={adm => {
              setSelectedStudentAdm(adm);
            }}
          />
          <StudentProfileModal
            admissionNumber={selectedStudentAdm}
            studentA={selectedStudentAdm ? analysis.studentLookupA[selectedStudentAdm] : undefined}
            studentB={selectedStudentAdm ? analysis.studentLookupB[selectedStudentAdm] : undefined}
            labelA={analysis.snapshotALabel}
            labelB={analysis.snapshotBLabel}
            anonymise={anonymise}
            onClose={() => setSelectedStudentAdm(null)}
          />
          <PptxExportModal
            open={pptxModalOpen}
            anonymise={anonymise}
            exporting={pptxExporting}
            onExport={handleExportPptx}
            onClose={() => setPptxModalOpen(false)}
          />
          <PdfExportModal
            open={pdfModalOpen}
            anonymise={anonymise}
            exporting={pdfExporting}
            onExport={handleExportPdf}
            onClose={() => setPdfModalOpen(false)}
          />
        </>
      )}

      <SettingsModal
        open={settingsOpen}
        settings={settings}
        onSave={next => setSettings(next)}
        onClose={() => setSettingsOpen(false)}
      />
    </div>
  );
};
