import React, { useMemo, useState } from 'react';
import { AlertTriangle, Download, Search } from 'lucide-react';
import {
  DrillDownContext,
  MatchedStudentComparison,
  SltAnalysisResult,
  SltSettings,
  TransitionMatrix
} from '../types';
import {
  downloadCsvFile,
  formatStudentDisplay,
  formatSuppressedLabel
} from '../analysis';
import {
  AttendanceScatterChart,
  Ks2ScatterChart,
  P8HistogramChart
} from '../charts';

/* -------------------------------------------------------------------------- */
/* (e) Progress & Prior Attainment                                             */
/* -------------------------------------------------------------------------- */
export const ProgressPriorPage: React.FC<{
  analysis: SltAnalysisResult;
  settings: SltSettings;
  anonymise: boolean;
  onDrillDown: (ctx: DrillDownContext) => void;
  onSelectStudent: (adm: string) => void;
}> = ({ analysis, settings, anonymise, onDrillDown, onSelectStudent }) => {
  const [colorBy, setColorBy] = useState<'disadvantaged' | 'sex' | 'priorAttainmentBand' | 'senStatus'>('disadvantaged');
  const [scatterMode, setScatterMode] = useState<'B' | 'A' | 'both'>('B');
  const suppText = formatSuppressedLabel(settings.suppressionThreshold);

  return (
    <div className="space-y-6">
      <div className="bg-[#451a03]/65 border border-[#92400e] rounded-lg px-4 py-3 text-xs text-[#fde68a]">
        <strong className="text-[#fbbf24]">Estimated Progress 8 disclaimer:</strong> All Progress 8 figures are internal estimates derived from mock broadsheet data and are not validated DfE performance measures.
        {' '}<strong className="text-white">{analysis.noKs2ExcludedCountB}</strong> students in {analysis.snapshotBLabel} ({analysis.noKs2ExcludedCountA} in {analysis.snapshotALabel}) have no KS2 data and are excluded from Progress 8 calculations.
      </div>

      <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
            <h3 className="text-sm font-bold text-[#f8fafc]">KS2 Ave Scaled Score vs Attainment 8</h3>
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <select
                value={colorBy}
                onChange={e => setColorBy(e.target.value as typeof colorBy)}
                className="px-2.5 py-1.5 border border-[#2d3c36] rounded bg-[#1f2a26] text-[#f8fafc] focus:outline-none focus:border-[#4ade80]"
                aria-label="Colour scatter points by group"
              >
                <option value="disadvantaged">Colour: Disadvantaged</option>
                <option value="sex">Colour: Sex</option>
                <option value="priorAttainmentBand">Colour: Prior Band</option>
                <option value="senStatus">Colour: SEN</option>
              </select>
              <div className="flex bg-[#0e1412] border border-[#2d3c36] rounded p-0.5">
                {(['B', 'A', 'both'] as const).map(m => (
                  <button
                    key={m}
                    type="button"
                    onClick={() => setScatterMode(m)}
                    className={`px-2.5 py-1 rounded text-xs font-bold cursor-pointer ${
                      scatterMode === m ? 'bg-[#2e6930] text-white' : 'text-[#94a3b8] hover:text-white'
                    }`}
                  >
                    {m === 'both' ? 'A + B' : `Snap ${m}`}
                  </button>
                ))}
              </div>
            </div>
          </div>
          <Ks2ScatterChart
            pointsA={analysis.ks2ScatterA}
            pointsB={analysis.ks2ScatterB}
            labelA={analysis.snapshotALabel}
            labelB={analysis.snapshotBLabel}
            colorBy={colorBy}
            mode={scatterMode}
            anonymise={anonymise}
            onSelectStudent={onSelectStudent}
          />
        </div>

        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-3">Progress 8 Distribution Histogram (A vs B)</h3>
          <P8HistogramChart
            bins={analysis.p8Histogram}
            labelA={analysis.snapshotALabel}
            labelB={analysis.snapshotBLabel}
            onSelectBin={(bin, snap) =>
              onDrillDown({
                title: `Progress 8 (${bin.label}) — Snapshot ${snap}`,
                subtitle: `${snap === 'A' ? bin.countA : bin.countB} students`,
                admissionNumbers: snap === 'A' ? bin.studentIdsA : bin.studentIdsB
              })
            }
          />
        </div>
      </div>

      {/* P8 by Prior Attainment Band & Group */}
      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
        <h3 className="text-sm font-bold text-[#f8fafc] mb-3">
          Estimated Progress 8 by Prior Attainment Band &amp; Group ({analysis.snapshotBLabel})
        </h3>
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs tabular-nums">
            <thead>
              <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                <th className="py-2.5 px-3">Prior Band</th>
                <th className="py-2.5 px-2 text-right">All (n)</th>
                <th className="py-2.5 px-2 text-right">P8 (A)</th>
                <th className="py-2.5 px-2 text-right">P8 (B)</th>
                <th className="py-2.5 px-2 text-right">Disadvantaged</th>
                <th className="py-2.5 px-2 text-right">Non-Disadv.</th>
                <th className="py-2.5 px-2 text-right">All SEN</th>
                <th className="py-2.5 px-2 text-right">Male</th>
                <th className="py-2.5 px-2 text-right">Female</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#1f2a26]">
              {analysis.p8ByPriorAndGroup.map(row => {
                const fmtCell = (c: { n: number; p8B: number | null; suppressed: boolean }) =>
                  c.suppressed ? (
                    <span className="text-[#64748b] italic text-[11px]">{suppText}</span>
                  ) : c.p8B !== null ? (
                    <span className={c.p8B >= 0 ? 'text-[#4ade80] font-bold' : 'text-[#f87171] font-bold'}>
                      {c.p8B > 0 ? '+' : ''}{c.p8B.toFixed(2)} <span className="text-[#94a3b8] font-normal">(n={c.n})</span>
                    </span>
                  ) : (
                    '—'
                  );
                return (
                  <tr key={row.band} className="hover:bg-[#1f2a26]">
                    <td className="py-2.5 px-3 font-bold text-[#f8fafc]">{row.band} KS2</td>
                    <td className="py-2.5 px-2 text-right text-[#94a3b8]">{row.all.n}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">
                      {row.all.p8A !== null ? `${row.all.p8A > 0 ? '+' : ''}${row.all.p8A.toFixed(2)}` : '—'}
                    </td>
                    <td className="py-2.5 px-2 text-right font-bold text-[#f8fafc]">
                      {row.all.suppressed ? suppText : row.all.p8B !== null ? `${row.all.p8B > 0 ? '+' : ''}${row.all.p8B.toFixed(2)}` : '—'}
                    </td>
                    <td className="py-2.5 px-2 text-right">{fmtCell(row.disadvantaged)}</td>
                    <td className="py-2.5 px-2 text-right">{fmtCell(row.nonDisadvantaged)}</td>
                    <td className="py-2.5 px-2 text-right">{fmtCell(row.sen)}</td>
                    <td className="py-2.5 px-2 text-right">{fmtCell(row.male)}</td>
                    <td className="py-2.5 px-2 text-right">{fmtCell(row.female)}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* (f) Student Movement & Borderline Lists (A → B, matched students)           */
/* -------------------------------------------------------------------------- */
const MatrixTable: React.FC<{
  matrix: TransitionMatrix;
  labelA: string;
  labelB: string;
  onSelectCell: (rLabel: string, cLabel: string, ids: string[]) => void;
}> = ({ matrix, labelA, labelB, onSelectCell }) => (
  <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
    <h3 className="text-sm font-bold text-[#f8fafc] mb-1">{matrix.title}</h3>
    <p className="text-xs text-[#94a3b8] mb-3">
      Rows = {labelA} (A), Columns = {labelB} (B). Shaded green above diagonal (improved), amber on diagonal (maintained), red below diagonal (declined). Click any cell to inspect students.
    </p>
    <div className="overflow-x-auto">
      <table className="w-full text-left border-collapse text-xs tabular-nums">
        <thead>
          <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
            <th className="py-2 px-2">A \ B</th>
            {matrix.bands.map(b => (
              <th key={b} className="py-2 px-2 text-center whitespace-nowrap">{b}</th>
            ))}
            <th className="py-2 px-2 text-right">Total</th>
          </tr>
        </thead>
        <tbody className="divide-y divide-[#1f2a26]">
          {matrix.bands.map((rLabel, rIdx) => (
            <tr key={rLabel}>
              <td className="py-2 px-2 font-bold text-[#f8fafc] whitespace-nowrap">{rLabel}</td>
              {matrix.bands.map((cLabel, cIdx) => {
                const ids = matrix.cells[rIdx][cIdx];
                const count = ids.length;
                const cellCls =
                  count === 0
                    ? 'text-[#475569]'
                    : cIdx > rIdx
                      ? 'bg-[#052e16] text-[#4ade80] font-bold cursor-pointer hover:bg-[#166534]'
                      : cIdx < rIdx
                        ? 'bg-[#450a0a] text-[#f87171] font-bold cursor-pointer hover:bg-[#991b1b]'
                        : 'bg-[#451a03]/70 text-[#fbbf24] font-bold cursor-pointer hover:bg-[#92400e]';
                return (
                  <td
                    key={cLabel}
                    onClick={() => count > 0 && onSelectCell(rLabel, cLabel, ids)}
                    className={`py-2 px-2 text-center ${cellCls}`}
                  >
                    {count > 0 ? count : '·'}
                  </td>
                );
              })}
              <td className="py-2 px-2 text-right font-bold text-[#cbd5e1] bg-[#1f2a26]">{matrix.rowTotals[rIdx]}</td>
            </tr>
          ))}
          <tr className="bg-[#1f2a26] font-bold text-[#cbd5e1]">
            <td className="py-2 px-2">Total</td>
            {matrix.colTotals.map((t, i) => (
              <td key={i} className="py-2 px-2 text-center">{t}</td>
            ))}
            <td className="py-2 px-2 text-right">{matrix.total}</td>
          </tr>
        </tbody>
      </table>
    </div>
  </div>
);

export const StudentMovementPage: React.FC<{
  analysis: SltAnalysisResult;
  anonymise: boolean;
  onDrillDown: (ctx: DrillDownContext) => void;
  onSelectStudent: (adm: string) => void;
}> = ({ analysis, anonymise, onDrillDown, onSelectStudent }) => {
  const [activeList, setActiveList] = useState<
    'improvers' | 'decliners_a8' | 'decliners_drops' | 'em4' | 'em5' | 'ebacc4' | 'ux'
  >('em4');
  const [searchTerm, setSearchTerm] = useState('');

  const listMeta: Record<
    typeof activeList,
    { label: string; rows: MatchedStudentComparison[]; detailCol: string; getDetail: (p: MatchedStudentComparison) => string }
  > = {
    em4: {
      label: `E&M 4+ One Grade Away (${analysis.borderlineLists.em4OneAway.length})`,
      rows: analysis.borderlineLists.em4OneAway,
      detailCol: 'Borderline Detail',
      getDetail: p => p.oneAwayEm4Reason
    },
    em5: {
      label: `E&M 5+ One Grade Away (${analysis.borderlineLists.em5OneAway.length})`,
      rows: analysis.borderlineLists.em5OneAway,
      detailCol: 'Borderline Detail',
      getDetail: p => p.oneAwayEm5Reason
    },
    ebacc4: {
      label: `EBacc 9–4 One Subject Away (${analysis.borderlineLists.ebacc4OneAway.length})`,
      rows: analysis.borderlineLists.ebacc4OneAway,
      detailCol: 'Missing Pillar',
      getDetail: p => p.oneAwayEbacc4Reason
    },
    ux: {
      label: `Multiple U / X (${analysis.borderlineLists.multipleUX.length})`,
      rows: analysis.borderlineLists.multipleUX,
      detailCol: 'U / X Entries',
      getDetail: p => p.multipleUXDetail
    },
    improvers: {
      label: `Biggest Improvers (A8) (${analysis.biggestImproversByA8.length})`,
      rows: analysis.biggestImproversByA8,
      detailCol: 'Subjects ↑ / ↓',
      getDetail: p => `+${p.subjectsImproved} improved · ${p.subjectsDropped} dropped`
    },
    decliners_a8: {
      label: `Biggest Decliners (A8) (${analysis.biggestDeclinersByA8.length})`,
      rows: analysis.biggestDeclinersByA8,
      detailCol: 'Subjects ↑ / ↓',
      getDetail: p => `${p.subjectsDropped} dropped · +${p.subjectsImproved} improved`
    },
    decliners_drops: {
      label: `Most Subjects Dropped (${analysis.biggestDeclinersByDrops.length})`,
      rows: analysis.biggestDeclinersByDrops,
      detailCol: 'Subjects Dropped',
      getDetail: p => `${p.subjectsDropped} subjects dropped a grade`
    }
  };

  const currentList = listMeta[activeList];
  const filteredRows = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    if (!q) return currentList.rows;
    return currentList.rows.filter(p => {
      const name = formatStudentDisplay(p.b, anonymise).toLowerCase();
      return (
        name.includes(q) ||
        p.admissionNumber.toLowerCase().includes(q) ||
        p.b.tutorGroup.toLowerCase().includes(q) ||
        currentList.getDetail(p).toLowerCase().includes(q)
      );
    });
  }, [currentList, searchTerm, anonymise]);

  const handleDownloadListCsv = () => {
    downloadCsvFile(
      `slt-${activeList}.csv`,
      [anonymise ? 'Admission Number' : 'Student', 'Tutor Group', 'Disadvantaged', 'SEN', 'Att. % (B)', 'A8 (A)', 'A8 (B)', 'A8 Change', 'Subjects Dropped', currentList.detailCol],
      filteredRows.map(p => [
        anonymise ? p.admissionNumber : p.b.fullName,
        p.b.tutorGroup,
        p.b.disadvantaged,
        p.b.senStatus,
        p.b.attendance?.toFixed(1) ?? '',
        p.a.attainment8?.toFixed(2) ?? '',
        p.b.attainment8?.toFixed(2) ?? '',
        p.a8Delta?.toFixed(2) ?? '',
        p.subjectsDropped,
        currentList.getDetail(p)
      ])
    );
  };

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
        <MatrixTable
          matrix={analysis.a8TransitionMatrix}
          labelA={analysis.snapshotALabel}
          labelB={analysis.snapshotBLabel}
          onSelectCell={(r, c, ids) =>
            onDrillDown({
              title: `A8 Transition: ${r} → ${c}`,
              subtitle: `${ids.length} matched students`,
              admissionNumbers: ids
            })
          }
        />
        <MatrixTable
          matrix={analysis.emTransitionMatrix}
          labelA={analysis.snapshotALabel}
          labelB={analysis.snapshotBLabel}
          onSelectCell={(r, c, ids) =>
            onDrillDown({
              title: `E&M Transition: ${r} → ${c}`,
              subtitle: `${ids.length} matched students`,
              admissionNumbers: ids
            })
          }
        />
      </div>

      {/* Interactive Borderline & Movement Lists */}
      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
          <div className="flex flex-wrap gap-1.5">
            {(Object.keys(listMeta) as Array<keyof typeof listMeta>).map(key => (
              <button
                key={key}
                type="button"
                onClick={() => setActiveList(key)}
                className={`px-3 py-1.5 text-xs font-bold rounded-md transition-colors whitespace-nowrap cursor-pointer ${
                  activeList === key
                    ? 'bg-[#2e6930] text-white'
                    : 'bg-[#1f2a26] border border-[#2d3c36] text-[#cbd5e1] hover:bg-[#2d3c36] hover:text-white'
                }`}
              >
                {listMeta[key].label}
              </button>
            ))}
          </div>
        </div>

        <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
          <div className="relative flex-1 min-w-[220px] max-w-md">
            <Search className="w-4 h-4 text-[#94a3b8] absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchTerm}
              onChange={e => setSearchTerm(e.target.value)}
              placeholder="Filter this student list…"
              className="w-full pl-9 pr-3 py-2 text-xs bg-[#1f2a26] border border-[#2d3c36] text-[#f8fafc] placeholder-[#94a3b8] rounded-md focus:outline-none focus:border-[#4ade80]"
            />
          </div>
          <button
            type="button"
            onClick={handleDownloadListCsv}
            className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-bold text-[#cbd5e1] bg-[#1f2a26] border border-[#2d3c36] rounded-md hover:bg-[#2d3c36] cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            Download CSV ({filteredRows.length})
          </button>
        </div>

        {filteredRows.length === 0 ? (
          <p className="text-xs text-[#94a3b8] py-6 text-center">No matched students appear in this list under current filters.</p>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs tabular-nums">
              <thead>
                <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                  <th className="py-2.5 px-3">Student</th>
                  <th className="py-2.5 px-2">Tutor</th>
                  <th className="py-2.5 px-2">Groups</th>
                  <th className="py-2.5 px-2 text-right">Att. %</th>
                  <th className="py-2.5 px-2 text-right">A8 (A→B)</th>
                  <th className="py-2.5 px-2 text-right">A8 Δ</th>
                  <th className="py-2.5 px-3">{currentList.detailCol}</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#1f2a26]">
                {filteredRows.map(p => (
                  <tr
                    key={p.admissionNumber}
                    onClick={() => onSelectStudent(p.admissionNumber)}
                    className="hover:bg-[#1f2a26] cursor-pointer transition-colors"
                  >
                    <td className="py-2.5 px-3 font-semibold text-[#f8fafc]">
                      {formatStudentDisplay(p.b, anonymise)}
                    </td>
                    <td className="py-2.5 px-2 text-[#cbd5e1]">{p.b.tutorGroup || '—'}</td>
                    <td className="py-2.5 px-2 text-[#94a3b8]">
                      {[p.b.disadvantaged === 'Yes' ? 'Disadv' : null, p.b.senCode !== 'N' ? p.b.senStatus : null, p.b.priorAttainmentBand]
                        .filter(Boolean)
                        .join(' · ')}
                    </td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{p.b.attendance !== null ? `${p.b.attendance.toFixed(1)}%` : '—'}</td>
                    <td className="py-2.5 px-2 text-right text-[#94a3b8]">
                      {p.a.attainment8?.toFixed(1) ?? '—'} → <strong className="text-[#f8fafc]">{p.b.attainment8?.toFixed(1) ?? '—'}</strong>
                    </td>
                    <td className={`py-2.5 px-2 text-right font-bold ${p.a8Delta === null ? 'text-[#64748b]' : p.a8Delta > 0 ? 'text-[#4ade80]' : p.a8Delta < 0 ? 'text-[#f87171]' : 'text-[#fbbf24]'}`}>
                      {p.a8Delta !== null ? `${p.a8Delta > 0 ? '+' : ''}${p.a8Delta.toFixed(1)}` : '—'}
                    </td>
                    <td className="py-2.5 px-3 text-[#cbd5e1]">{currentList.getDetail(p)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* (g) Attendance & Attainment                                                 */
/* -------------------------------------------------------------------------- */
export const AttendanceAttainmentPage: React.FC<{
  analysis: SltAnalysisResult;
  settings: SltSettings;
  anonymise: boolean;
  onDrillDown: (ctx: DrillDownContext) => void;
  onSelectStudent: (adm: string) => void;
}> = ({ analysis, settings, anonymise, onDrillDown, onSelectStudent }) => {
  const { paOverlap } = analysis;
  const suppText = formatSuppressedLabel(settings.suppressionThreshold);

  return (
    <div className="space-y-6">
      {/* PA Overlap KPI Strip */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 tabular-nums">
        <div
          onClick={() =>
            onDrillDown({
              title: `Persistent Absence (< 90%) — ${analysis.snapshotBLabel}`,
              subtitle: `${paOverlap.paCountB} students`,
              admissionNumbers: paOverlap.paStudentIdsB
            })
          }
          className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 cursor-pointer hover:border-[#4ade80] transition-colors shadow-sm"
        >
          <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">Persistent Absence (&lt; 90%)</div>
          <div className="text-2xl font-bold text-[#f8fafc] mt-1.5">
            {paOverlap.paPctB !== null ? `${paOverlap.paPctB.toFixed(1)}%` : '—'}
          </div>
          <div className="text-xs text-[#94a3b8] mt-1">
            {paOverlap.paCountB} pupils (A: {paOverlap.paCountA}, {paOverlap.paPctA?.toFixed(1) ?? '—'}%)
          </div>
        </div>

        <div
          onClick={() =>
            onDrillDown({
              title: 'Newly Persistently Absent (A → B)',
              subtitle: 'Moved from ≥ 90% into < 90% PA',
              admissionNumbers: paOverlap.newlyPaIds
            })
          }
          className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 cursor-pointer hover:border-[#4ade80] transition-colors shadow-sm"
        >
          <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">PA Movement (Matched)</div>
          <div className="text-sm font-bold text-[#f87171] mt-2">+{paOverlap.newlyPaIds.length} newly PA</div>
          <div className="text-xs text-[#4ade80] font-semibold mt-1">
            {paOverlap.recoveredFromPaIds.length} moved above 90% · {paOverlap.persistentPaIds.length} remained PA
          </div>
        </div>

        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 shadow-sm">
          <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">PA Overlap: Disadvantaged</div>
          <div className="text-2xl font-bold text-[#f8fafc] mt-1.5">
            {paOverlap.paDisadvantagedPct !== null ? `${paOverlap.paDisadvantagedPct.toFixed(1)}%` : '—'}
          </div>
          <div className="text-xs text-[#94a3b8] mt-1">
            {paOverlap.paDisadvantagedCount} of {paOverlap.paCountB} PA students are Disadvantaged
          </div>
        </div>

        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 shadow-sm">
          <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">PA Overlap: SEN &amp; Combined</div>
          <div className="text-2xl font-bold text-[#f8fafc] mt-1.5">
            {paOverlap.paSenPct !== null ? `${paOverlap.paSenPct.toFixed(1)}%` : '—'}
          </div>
          <div className="text-xs text-[#94a3b8] mt-1">
            {paOverlap.paSenCount} SEN · {paOverlap.paBothDisadvAndSenCount} both Disadvantaged &amp; SEN
          </div>
        </div>
      </div>

      <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-3">Attainment 8 &amp; Progress 8 by Attendance Band</h3>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs tabular-nums">
              <thead>
                <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                  <th className="py-2.5 px-3">Band</th>
                  <th className="py-2.5 px-2 text-right">n (A/B)</th>
                  <th className="py-2.5 px-2 text-right">A8 (A→B)</th>
                  <th className="py-2.5 px-2 text-right">P8 (B)</th>
                  <th className="py-2.5 px-2 text-right">E&amp;M 4+</th>
                  <th className="py-2.5 px-2 text-right">E&amp;M 5+</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#1f2a26]">
                {analysis.attendanceBands.map(row => (
                  <tr
                    key={row.band}
                    onClick={() =>
                      onDrillDown({
                        title: `Attendance Band: ${row.band}`,
                        subtitle: `${row.nB} students in ${analysis.snapshotBLabel}`,
                        admissionNumbers: row.studentIdsB
                      })
                    }
                    className="hover:bg-[#1f2a26] cursor-pointer transition-colors"
                  >
                    <td className="py-2.5 px-3 font-bold text-[#f8fafc]">{row.band}</td>
                    <td className="py-2.5 px-2 text-right text-[#94a3b8]">{row.nA} / {row.nB}</td>
                    {row.suppressedB ? (
                      <td colSpan={4} className="py-2.5 px-2 text-center text-[#64748b] italic">{suppText}</td>
                    ) : (
                      <>
                        <td className="py-2.5 px-2 text-right text-[#94a3b8]">
                          {row.a8A?.toFixed(1) ?? '—'} → <strong className="text-[#f8fafc]">{row.a8B?.toFixed(1) ?? '—'}</strong>
                        </td>
                        <td className="py-2.5 px-2 text-right text-[#cbd5e1]">
                          {row.p8B !== null ? `${row.p8B > 0 ? '+' : ''}${row.p8B.toFixed(2)}` : '—'}
                        </td>
                        <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{row.em4B !== null ? `${row.em4B.toFixed(1)}%` : '—'}</td>
                        <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{row.em5B !== null ? `${row.em5B.toFixed(1)}%` : '—'}</td>
                      </>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>

        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-3">Attendance % vs Attainment 8 ({analysis.snapshotBLabel})</h3>
          <AttendanceScatterChart
            points={analysis.attendanceScatterB}
            anonymise={anonymise}
            onSelectStudent={onSelectStudent}
          />
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* (h) Tutor Group / Class View                                                */
/* -------------------------------------------------------------------------- */
export const TutorGroupPage: React.FC<{
  analysis: SltAnalysisResult;
  settings: SltSettings;
  onDrillDown: (ctx: DrillDownContext) => void;
}> = ({ analysis, settings, onDrillDown }) => {
  const suppText = formatSuppressedLabel(settings.suppressionThreshold);

  return (
    <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
      <h3 className="text-sm font-bold text-[#f8fafc] mb-1">Tutor Group Overview ({analysis.snapshotBLabel})</h3>
      <p className="text-xs text-[#94a3b8] mb-4">
        Where tutor group names changed between Year 10 and Year 11, change figures compare each tutor group&apos;s current matched students against their own Snapshot A baseline. Click any row to view students.
      </p>
      <div className="overflow-x-auto">
        <table className="w-full text-left border-collapse text-xs tabular-nums">
          <thead>
            <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
              <th className="py-2.5 px-3">Tutor Group</th>
              <th className="py-2.5 px-2 text-right">n</th>
              <th className="py-2.5 px-2 text-right">A8 (B)</th>
              <th className="py-2.5 px-2 text-right">A8 Δ</th>
              <th className="py-2.5 px-2 text-right">P8 (B)</th>
              <th className="py-2.5 px-2 text-right">E&amp;M 4+</th>
              <th className="py-2.5 px-2 text-right">E&amp;M 5+</th>
              <th className="py-2.5 px-2 text-right">EBacc APS</th>
              <th className="py-2.5 px-2 text-right">Att. %</th>
              <th className="py-2.5 px-2 text-right">Any U/X</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-[#1f2a26]">
            {analysis.tutorGroups.map(tg => (
              <tr
                key={tg.tutorGroup}
                onClick={() =>
                  onDrillDown({
                    title: `Tutor Group: ${tg.tutorGroup}`,
                    subtitle: `${tg.nB} students in ${analysis.snapshotBLabel}`,
                    admissionNumbers: tg.studentIdsB
                  })
                }
                className="hover:bg-[#1f2a26] cursor-pointer transition-colors"
              >
                <td className="py-2.5 px-3 font-bold text-[#f8fafc]">
                  {tg.tutorGroup}
                  {tg.isApConnect && <span className="ml-1.5 text-[10.5px] font-semibold text-[#fbbf24]">· AP / Connect</span>}
                </td>
                <td className="py-2.5 px-2 text-right text-[#94a3b8]">{tg.nB}</td>
                {tg.suppressed ? (
                  <td colSpan={8} className="py-2.5 px-2 text-center text-[#64748b] italic">{suppText}</td>
                ) : (
                  <>
                    <td className="py-2.5 px-2 text-right font-bold text-[#f8fafc]">{tg.a8B?.toFixed(2) ?? '—'}</td>
                    <td className={`py-2.5 px-2 text-right font-bold ${tg.a8Delta === null ? 'text-[#64748b]' : tg.a8Delta > 0 ? 'text-[#4ade80]' : tg.a8Delta < 0 ? 'text-[#f87171]' : 'text-[#fbbf24]'}`}>
                      {tg.a8Delta !== null ? `${tg.a8Delta > 0 ? '+' : ''}${tg.a8Delta.toFixed(2)}` : '—'}
                    </td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{tg.p8B !== null ? `${tg.p8B > 0 ? '+' : ''}${tg.p8B.toFixed(2)}` : '—'}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{tg.em4B !== null ? `${tg.em4B.toFixed(1)}%` : '—'}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{tg.em5B !== null ? `${tg.em5B.toFixed(1)}%` : '—'}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{tg.ebaccApsB !== null ? tg.ebaccApsB.toFixed(2) : '—'}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{tg.attB !== null ? `${tg.attB.toFixed(1)}%` : '—'}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{tg.uxPctB !== null ? `${tg.uxPctB.toFixed(1)}%` : '—'}</td>
                  </>
                )}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* (i) Data Quality Panel                                                      */
/* -------------------------------------------------------------------------- */
export const DataQualityPage: React.FC<{
  analysis: SltAnalysisResult;
  anonymise: boolean;
  onDrillDown: (ctx: DrillDownContext) => void;
}> = ({ analysis, anonymise, onDrillDown }) => {
  const dq = analysis.dataQuality;

  return (
    <div className="space-y-6">
      {/* Top Integrity Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 tabular-nums">
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 shadow-sm">
          <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">Cohort Matching</div>
          <div className="text-2xl font-bold text-[#f8fafc] mt-1.5">{dq.matchedCount} matched</div>
          <div className="text-xs text-[#94a3b8] mt-1">
            {dq.leavers.length} leavers (A only) · {dq.joiners.length} joiners (B only)
          </div>
        </div>
        <div
          onClick={() =>
            onDrillDown({
              title: `Missing KS2 Data — ${analysis.snapshotBLabel}`,
              subtitle: 'Excluded from Progress 8 measures',
              admissionNumbers: dq.missingKs2B.map(s => s.admissionNumber)
            })
          }
          className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 cursor-pointer hover:border-[#4ade80] transition-colors shadow-sm"
        >
          <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">Missing KS2 (Excluded from P8)</div>
          <div className="text-2xl font-bold text-[#f8fafc] mt-1.5">{dq.missingKs2B.length} in B</div>
          <div className="text-xs text-[#94a3b8] mt-1">{dq.missingKs2A.length} in A · Click to inspect</div>
        </div>
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 shadow-sm">
          <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">Single-Snapshot Subjects</div>
          <div className="text-2xl font-bold text-[#f8fafc] mt-1.5">{dq.singleSnapshotSubjects.length}</div>
          <div className="text-xs text-[#94a3b8] mt-1">
            {dq.singleSnapshotSubjects.length === 0
              ? 'All subjects present in A & B'
              : dq.singleSnapshotSubjects.map(s => `${s.subject} (${s.presentIn})`).join(', ')}
          </div>
        </div>
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 shadow-sm">
          <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">Unrecognised Grade Values</div>
          <div className={`text-2xl font-bold mt-1.5 ${dq.unrecognisedGrades.length > 0 ? 'text-[#f87171]' : 'text-[#4ade80]'}`}>
            {dq.unrecognisedGrades.length}
          </div>
          <div className="text-xs text-[#94a3b8] mt-1">
            {dq.unrecognisedGrades.length === 0 ? 'All grade tokens parsed cleanly' : 'Check entries below'}
          </div>
        </div>
      </div>

      {/* Leavers & Joiners */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-2">Leavers (in {analysis.snapshotALabel} only: {dq.leavers.length})</h3>
          {dq.leavers.length === 0 ? (
            <p className="text-xs text-[#94a3b8]">None — every Snapshot A student is present in Snapshot B.</p>
          ) : (
            <div className="max-h-52 overflow-y-auto text-xs divide-y divide-[#1f2a26]">
              {dq.leavers.map(s => (
                <div key={s.admissionNumber} className="py-2 flex justify-between">
                  <span className="font-semibold text-[#f8fafc]">{formatStudentDisplay(s, anonymise)}</span>
                  <span className="text-[#94a3b8]">{s.tutorGroup || '—'} · A8 {s.attainment8?.toFixed(1) ?? '—'}</span>
                </div>
              ))}
            </div>
          )}
        </div>
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-2">Joiners (in {analysis.snapshotBLabel} only: {dq.joiners.length})</h3>
          {dq.joiners.length === 0 ? (
            <p className="text-xs text-[#94a3b8]">None — every Snapshot B student was present in Snapshot A.</p>
          ) : (
            <div className="max-h-52 overflow-y-auto text-xs divide-y divide-[#1f2a26]">
              {dq.joiners.map(s => (
                <div key={s.admissionNumber} className="py-2 flex justify-between">
                  <span className="font-semibold text-[#f8fafc]">{formatStudentDisplay(s, anonymise)}</span>
                  <span className="text-[#94a3b8]">{s.tutorGroup || '—'} · A8 {s.attainment8?.toFixed(1) ?? '—'}</span>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      {/* X & Blank Counts by Subject */}
      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
        <h3 className="text-sm font-bold text-[#f8fafc] mb-3">Absent (&quot;X&quot;) &amp; Blank Entry Counts by Subject</h3>
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs tabular-nums">
            <thead>
              <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                <th className="py-2.5 px-3">Subject</th>
                <th className="py-2.5 px-2 text-center">Snapshots</th>
                <th className="py-2.5 px-2 text-right">X Count (A)</th>
                <th className="py-2.5 px-2 text-right">X Count (B)</th>
                <th className="py-2.5 px-2 text-right">Blank (A)</th>
                <th className="py-2.5 px-2 text-right">Blank (B)</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#1f2a26]">
              {dq.subjectIssues.map(row => (
                <tr key={row.subject} className="hover:bg-[#1f2a26]">
                  <td className="py-2 px-3 font-semibold text-[#f8fafc]">{row.subject}</td>
                  <td className="py-2 px-2 text-center text-[#94a3b8]">
                    {row.onlyIn === 'both' ? 'A & B' : `${row.onlyIn} only (no comparison)`}
                  </td>
                  <td className={`py-2 px-2 text-right ${row.xA > 0 ? 'text-[#fbbf24] font-bold' : 'text-[#64748b]'}`}>{row.xA}</td>
                  <td className={`py-2 px-2 text-right ${row.xB > 0 ? 'text-[#fbbf24] font-bold' : 'text-[#64748b]'}`}>{row.xB}</td>
                  <td className="py-2 px-2 text-right text-[#94a3b8]">{row.blankA}</td>
                  <td className="py-2 px-2 text-right text-[#94a3b8]">{row.blankB}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>

      {/* Unrecognised Grades */}
      {dq.unrecognisedGrades.length > 0 && (
        <div className="bg-[#450a0a]/75 border border-[#991b1b] rounded-lg p-5">
          <div className="flex items-center gap-2 text-sm font-bold text-[#fecaca] mb-2">
            <AlertTriangle className="w-4 h-4 text-[#f87171]" />
            Unrecognised Grade Values ({dq.unrecognisedGrades.length})
          </div>
          <div className="max-h-56 overflow-y-auto text-xs divide-y divide-[#7f1d1d]">
            {dq.unrecognisedGrades.map((u, idx) => (
              <div key={`${u.admissionNumber}_${u.subject}_${idx}`} className="py-1.5 flex justify-between gap-4 text-[#fecaca]">
                <span>
                  Snapshot {u.snapshot} · {anonymise ? `Adm ${u.admissionNumber}` : u.studentName} · <strong>{u.subject}</strong>
                </span>
                <span className="font-mono font-bold text-[#fca5a5]">&quot;{u.rawValue}&quot;</span>
              </div>
            ))}
          </div>
        </div>
      )}
    </div>
  );
};
