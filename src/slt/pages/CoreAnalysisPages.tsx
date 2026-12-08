import React, { useMemo, useState } from 'react';
import { ArrowDown, ArrowRight, ArrowUp, ChevronDown, ChevronUp, Download, Info } from 'lucide-react';
import {
  DrillDownContext,
  GroupGapRow,
  KpiMetric,
  SltAnalysisResult,
  SltSettings,
  SubjectComparisonRow
} from '../types';
import {
  downloadCsvFile,
  formatSuppressedLabel
} from '../analysis';
import {
  DivergingResidualChart,
  DumbbellSubjectChart,
  GapTrendChart,
  GroupedSubjectBarChart
} from '../charts';

function formatKpiVal(val: number | null, format: KpiMetric['format']): string {
  if (val === null) return '—';
  switch (format) {
    case 'int':
      return String(Math.round(val));
    case 'dec1':
      return val.toFixed(1);
    case 'dec2':
      return val.toFixed(2);
    case 'signed2':
      return `${val > 0 ? '+' : ''}${val.toFixed(2)}`;
    case 'pct1':
      return `${val.toFixed(1)}%`;
  }
}

function formatKpiDelta(val: number | null, format: KpiMetric['format']): string {
  if (val === null) return '—';
  const sign = val > 0 ? '+' : '';
  switch (format) {
    case 'int':
      return `${sign}${Math.round(val)}`;
    case 'dec1':
      return `${sign}${val.toFixed(1)}`;
    case 'dec2':
    case 'signed2':
      return `${sign}${val.toFixed(2)}`;
    case 'pct1':
      return `${sign}${val.toFixed(1)} pp`;
  }
}

/* -------------------------------------------------------------------------- */
/* (a) Headline Dashboard + Key Messages                                      */
/* -------------------------------------------------------------------------- */
export const HeadlineDashboardPage: React.FC<{
  analysis: SltAnalysisResult;
  onDrillDown: (ctx: DrillDownContext) => void;
}> = ({ analysis, onDrillDown }) => {
  return (
    <div className="space-y-6">
      {/* Progress 8 Estimate Notice & AP/Connect Impact */}
      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg px-4 py-3 flex flex-wrap items-center justify-between gap-3 text-xs text-[#cbd5e1]">
        <div className="flex items-center gap-2">
          <Info className="w-4 h-4 text-[#4ade80] shrink-0" />
          <span>
            <strong className="text-[#f8fafc]">Progress 8 note:</strong> P8 values are internal estimates from mock broadsheets (not validated DfE figures).{' '}
            <span className="tabular-nums font-semibold text-[#f8fafc]">
              {analysis.p8CountB} students with KS2 in {analysis.snapshotBLabel} ({analysis.noKs2ExcludedCountB} excluded: No KS2).
            </span>
          </span>
        </div>
        {analysis.apImpact.apCountB > 0 && (
          <div className="tabular-nums text-[#cbd5e1]">
            <strong className="text-[#f8fafc]">AP / Connect ({analysis.apImpact.apCountB} pupils):</strong>{' '}
            Excluding them shifts A8 by{' '}
            <span className="font-bold text-[#4ade80]">
              {analysis.apImpact.a8Diff !== null ? `${analysis.apImpact.a8Diff > 0 ? '+' : ''}${analysis.apImpact.a8Diff.toFixed(2)}` : '—'}
            </span>
            , P8 by{' '}
            <span className="font-bold text-[#4ade80]">
              {analysis.apImpact.p8Diff !== null ? `${analysis.apImpact.p8Diff > 0 ? '+' : ''}${analysis.apImpact.p8Diff.toFixed(2)}` : '—'}
            </span>
            , E&amp;M 4+ by{' '}
            <span className="font-bold text-[#4ade80]">
              {analysis.apImpact.em4Diff !== null ? `${analysis.apImpact.em4Diff > 0 ? '+' : ''}${analysis.apImpact.em4Diff.toFixed(1)} pp` : '—'}
            </span>
          </div>
        )}
      </div>

      {/* 11 Headline KPI Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-4">
        {analysis.kpis.map(kpi => {
          const toneClasses =
            kpi.rag === 'green'
              ? 'text-[#4ade80] bg-[#052e16] border border-[#166534]'
              : kpi.rag === 'red'
                ? 'text-[#f87171] bg-[#450a0a] border border-[#991b1b]'
                : kpi.rag === 'amber'
                  ? 'text-[#fbbf24] bg-[#451a03] border border-[#92400e]'
                  : 'text-[#cbd5e1] bg-[#1f2a26] border border-[#2d3c36]';

          const ArrowIcon =
            kpi.direction === 'up' ? ArrowUp : kpi.direction === 'down' ? ArrowDown : ArrowRight;

          return (
            <div
              key={kpi.key}
              className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-4 flex flex-col justify-between shadow-sm"
            >
              <div className="flex items-start justify-between gap-2">
                <div className="text-xs font-bold uppercase tracking-wider text-[#94a3b8]">{kpi.label}</div>
                <span
                  className={`inline-flex items-center gap-1 px-2 py-0.5 rounded text-xs font-bold tabular-nums ${toneClasses}`}
                  title={`Change from ${analysis.snapshotALabel} to ${analysis.snapshotBLabel}`}
                >
                  <ArrowIcon className="w-3 h-3" aria-hidden="true" />
                  {formatKpiDelta(kpi.delta, kpi.format)}
                </span>
              </div>
              <div className="mt-3 flex items-baseline justify-between gap-2 tabular-nums">
                <div className="text-2xl font-bold text-[#f8fafc]">
                  {formatKpiVal(kpi.valueB, kpi.format)}
                </div>
                <div className="text-xs text-[#94a3b8]">
                  A: <span className="font-semibold text-[#cbd5e1]">{formatKpiVal(kpi.valueA, kpi.format)}</span>
                </div>
              </div>
              {kpi.subtext && (
                <div className="mt-2.5 pt-2 border-t border-[#1f2a26] text-[11px] text-[#94a3b8] tabular-nums">
                  {kpi.subtext}
                </div>
              )}
            </div>
          );
        })}
      </div>

      {/* Auto-generated Plain-English Key Messages */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div className="bg-[#161e1b] border border-[#2d3c36] border-t-[3px] border-t-[#2e6930] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-3">
            Top 5 Positive Changes ({analysis.snapshotALabel} → {analysis.snapshotBLabel})
          </h3>
          {analysis.keyMessages.positives.length === 0 ? (
            <p className="text-xs text-[#94a3b8]">No notable positive shifts detected under current filters.</p>
          ) : (
            <ul className="divide-y divide-[#1f2a26]">
              {analysis.keyMessages.positives.map((msg, i) => (
                <li key={msg.id} className="py-2.5 first:pt-0 last:pb-0">
                  <div className="flex items-start justify-between gap-2">
                    <div>
                      <div className="text-xs font-bold text-[#4ade80]">
                        {i + 1}. {msg.headline}
                      </div>
                      <div className="text-xs text-[#cbd5e1] mt-0.5 tabular-nums">{msg.detail}</div>
                    </div>
                    {msg.drillDownFilter && (
                      <button
                        type="button"
                        onClick={() => onDrillDown(msg.drillDownFilter!)}
                        className="text-[11px] font-bold text-[#4ade80] hover:underline shrink-0 cursor-pointer"
                      >
                        Inspect
                      </button>
                    )}
                  </div>
                </li>
              ))}
            </ul>
          )}
        </div>

        <div className="bg-[#161e1b] border border-[#2d3c36] border-t-[3px] border-t-[#991b1b] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-3">
            Top 5 Areas of Concern ({analysis.snapshotALabel} → {analysis.snapshotBLabel})
          </h3>
          {analysis.keyMessages.negatives.length === 0 ? (
            <p className="text-xs text-[#94a3b8]">No notable negative shifts detected under current filters.</p>
          ) : (
            <ul className="divide-y divide-[#1f2a26]">
              {analysis.keyMessages.negatives.map((msg, i) => (
                <li key={msg.id} className="py-2.5 first:pt-0 last:pb-0">
                  <div className="flex items-start justify-between gap-2">
                    <div>
                      <div className="text-xs font-bold text-[#f87171]">
                        {i + 1}. {msg.headline}
                      </div>
                      <div className="text-xs text-[#cbd5e1] mt-0.5 tabular-nums">{msg.detail}</div>
                    </div>
                    {msg.drillDownFilter && (
                      <button
                        type="button"
                        onClick={() => onDrillDown(msg.drillDownFilter!)}
                        className="text-[11px] font-bold text-[#4ade80] hover:underline shrink-0 cursor-pointer"
                      >
                        Inspect
                      </button>
                    )}
                  </div>
                </li>
              ))}
            </ul>
          )}
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* (b) Subject Comparison                                                      */
/* -------------------------------------------------------------------------- */
export const SubjectComparisonPage: React.FC<{
  analysis: SltAnalysisResult;
  onDrillDown: (ctx: DrillDownContext) => void;
}> = ({ analysis, onDrillDown }) => {
  type SortKey = 'subject' | 'entries' | 'avgB' | 'delta' | 'pct4' | 'pct5' | 'pct7' | 'pctU' | 'pctX' | 'resB' | 'resDelta';
  const [sortKey, setSortKey] = useState<SortKey>('avgB');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');

  const toggleSort = (key: SortKey) => {
    if (sortKey === key) setSortDir(d => (d === 'asc' ? 'desc' : 'asc'));
    else {
      setSortKey(key);
      setSortDir(key === 'subject' ? 'asc' : 'desc');
    }
  };

  const sorted = useMemo(() => {
    const getVal = (r: SubjectComparisonRow): number | string => {
      switch (sortKey) {
        case 'subject': return r.subject;
        case 'entries': return r.b.entries;
        case 'avgB': return r.b.avgPoints ?? -99;
        case 'delta': return r.avgPointsDelta ?? -99;
        case 'pct4': return r.b.pct4Plus ?? -99;
        case 'pct5': return r.b.pct5Plus ?? -99;
        case 'pct7': return r.b.pct7Plus ?? -99;
        case 'pctU': return r.b.pctU ?? -99;
        case 'pctX': return r.b.pctX ?? -99;
        case 'resB': return r.b.avgResidual ?? -99;
        case 'resDelta': return r.residualDelta ?? -99;
      }
    };
    return [...analysis.subjects].sort((a, b) => {
      const va = getVal(a);
      const vb = getVal(b);
      if (typeof va === 'string' && typeof vb === 'string') {
        return sortDir === 'asc' ? va.localeCompare(vb) : vb.localeCompare(va);
      }
      return sortDir === 'asc' ? Number(va) - Number(vb) : Number(vb) - Number(va);
    });
  }, [analysis.subjects, sortKey, sortDir]);

  const SortIcon: React.FC<{ k: SortKey }> = ({ k }) =>
    sortKey === k ? (
      sortDir === 'asc' ? <ChevronUp className="w-3.5 h-3.5 inline ml-0.5 text-[#4ade80]" /> : <ChevronDown className="w-3.5 h-3.5 inline ml-0.5 text-[#4ade80]" />
    ) : null;

  const handleCsv = () => {
    downloadCsvFile(
      'slt-subject-comparison.csv',
      ['Subject', 'Entries (A)', 'Entries (B)', 'Avg Grade (A)', 'Avg Grade (B)', 'Change', '% 4+ (B)', '% 4-4+ (Double)', '% 5+ (B)', '% 7+ (B)', '% U (B)', '% X (B)', 'Residual (B)', 'Residual Change', 'Note'],
      sorted.map(r => [
        r.subject,
        r.a.entries,
        r.b.entries,
        r.a.avgPoints?.toFixed(2) ?? '',
        r.b.avgPoints?.toFixed(2) ?? '',
        r.avgPointsDelta?.toFixed(2) ?? '',
        r.b.pct4Plus?.toFixed(1) ?? '',
        r.b.pct44Plus?.toFixed(1) ?? '',
        r.b.pct5Plus?.toFixed(1) ?? '',
        r.b.pct7Plus?.toFixed(1) ?? '',
        r.b.pctU?.toFixed(1) ?? '',
        r.b.pctX?.toFixed(1) ?? '',
        r.b.avgResidual?.toFixed(2) ?? '',
        r.residualDelta?.toFixed(2) ?? '',
        r.noComparisonAvailable ? 'No comparison available' : ''
      ])
    );
  };

  return (
    <div className="space-y-6">
      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-2 mb-4">
          <div>
            <h3 className="text-sm font-bold text-[#f8fafc]">Subject Performance Table</h3>
            <p className="text-xs text-[#94a3b8] mt-0.5">
              Click column headers to sort. Click any subject row to view the underlying student list. For Combined Science double award, % 4+ uses the higher grade and % 4-4+ is shown alongside.
            </p>
          </div>
          <button
            type="button"
            onClick={handleCsv}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-[#cbd5e1] bg-[#1f2a26] border border-[#2d3c36] rounded-md hover:bg-[#2d3c36] cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            Download CSV
          </button>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs tabular-nums">
            <thead>
              <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                <th className="py-2.5 px-3 cursor-pointer hover:text-white" onClick={() => toggleSort('subject')}>Subject<SortIcon k="subject" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('entries')}>Entries (A/B)<SortIcon k="entries" /></th>
                <th className="py-2.5 px-2 text-right">Avg (A)</th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('avgB')}>Avg (B)<SortIcon k="avgB" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('delta')}>Δ Grade<SortIcon k="delta" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('pct4')}>% 4+<SortIcon k="pct4" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('pct5')}>% 5+<SortIcon k="pct5" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('pct7')}>% 7+<SortIcon k="pct7" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('pctU')}>% U<SortIcon k="pctU" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('pctX')}>% X<SortIcon k="pctX" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('resB')}>Residual (B)<SortIcon k="resB" /></th>
                <th className="py-2.5 px-2 text-right cursor-pointer hover:text-white" onClick={() => toggleSort('resDelta')}>Δ Residual<SortIcon k="resDelta" /></th>
              </tr>
            </thead>
            <tbody className="divide-y divide-[#1f2a26]">
              {sorted.map(row => {
                const deltaCls =
                  row.avgPointsDelta === null
                    ? 'text-[#64748b]'
                    : row.avgPointsDelta > 0.05
                      ? 'text-[#4ade80] bg-[#052e16]/60 font-bold'
                      : row.avgPointsDelta < -0.05
                        ? 'text-[#f87171] bg-[#450a0a]/60 font-bold'
                        : 'text-[#fbbf24] bg-[#451a03]/50';
                const resCls =
                  row.b.avgResidual === null
                    ? 'text-[#64748b]'
                    : row.b.avgResidual >= 0.3
                      ? 'text-[#4ade80] font-bold'
                      : row.b.avgResidual <= -0.3
                        ? 'text-[#f87171] font-bold'
                        : 'text-[#cbd5e1]';

                return (
                  <tr
                    key={row.subject}
                    onClick={() =>
                      onDrillDown({
                        title: `${row.subject} — Subject entries`,
                        subtitle: `${row.b.entries} entries in ${analysis.snapshotBLabel}`,
                        admissionNumbers: row.studentIdsB.length > 0 ? row.studentIdsB : row.studentIdsA
                      })
                    }
                    className="hover:bg-[#1f2a26] cursor-pointer transition-colors"
                  >
                    <td className="py-2.5 px-3 font-semibold text-[#f8fafc]">
                      <div>{row.subject}</div>
                      {row.noComparisonAvailable && (
                        <div className="text-[10.5px] text-[#fbbf24]">no comparison available ({row.inB ? 'B only' : 'A only'})</div>
                      )}
                      {row.isDoubleAward && (
                        <div className="text-[10.5px] text-[#94a3b8]">Double award · 4-4+: {row.b.pct44Plus !== null ? `${row.b.pct44Plus.toFixed(1)}%` : '—'}</div>
                      )}
                    </td>
                    <td className="py-2.5 px-2 text-right text-[#94a3b8]">{row.a.entries} / {row.b.entries}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{row.a.avgPoints?.toFixed(2) ?? '—'}</td>
                    <td className="py-2.5 px-2 text-right font-bold text-[#f8fafc]">{row.b.avgPoints?.toFixed(2) ?? '—'}</td>
                    <td className={`py-2.5 px-2 text-right ${deltaCls}`}>
                      {row.avgPointsDelta !== null ? `${row.avgPointsDelta > 0 ? '▲ +' : row.avgPointsDelta < 0 ? '▼ ' : '► '}${row.avgPointsDelta.toFixed(2)}` : '—'}
                    </td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{row.b.pct4Plus !== null ? `${row.b.pct4Plus.toFixed(1)}%` : '—'}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{row.b.pct5Plus !== null ? `${row.b.pct5Plus.toFixed(1)}%` : '—'}</td>
                    <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{row.b.pct7Plus !== null ? `${row.b.pct7Plus.toFixed(1)}%` : '—'}</td>
                    <td className={`py-2.5 px-2 text-right ${(row.b.pctU ?? 0) >= 10 ? 'text-[#f87171] font-bold' : 'text-[#cbd5e1]'}`}>
                      {row.b.pctU !== null ? `${row.b.pctU.toFixed(1)}%` : '—'}
                    </td>
                    <td className={`py-2.5 px-2 text-right ${(row.b.pctX ?? 0) >= 5 ? 'text-[#fbbf24] font-bold' : 'text-[#cbd5e1]'}`}>
                      {row.b.pctX !== null ? `${row.b.pctX.toFixed(1)}%` : '—'}
                    </td>
                    <td className={`py-2.5 px-2 text-right ${resCls}`}>
                      {row.b.avgResidual !== null ? `${row.b.avgResidual > 0 ? '+' : ''}${row.b.avgResidual.toFixed(2)}` : '—'}
                    </td>
                    <td className={`py-2.5 px-2 text-right ${row.residualFlagged ? 'text-[#fbbf24] bg-[#451a03]/70 font-bold' : 'text-[#94a3b8]'}`}>
                      {row.residualDelta !== null ? `${row.residualDelta > 0 ? '+' : ''}${row.residualDelta.toFixed(2)}${row.residualFlagged ? ' ★' : ''}` : '—'}
                    </td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>

      <div className="grid grid-cols-1 xl:grid-cols-2 gap-4">
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-3">Average Grade by Subject (A vs B)</h3>
          <GroupedSubjectBarChart
            subjects={analysis.subjects}
            labelA={analysis.snapshotALabel}
            labelB={analysis.snapshotBLabel}
            onSelectSubject={row =>
              onDrillDown({
                title: `${row.subject} — Students`,
                subtitle: `Avg grade ${row.a.avgPoints?.toFixed(2) ?? '—'} → ${row.b.avgPoints?.toFixed(2) ?? '—'}`,
                admissionNumbers: row.studentIdsB
              })
            }
          />
        </div>
        <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-3">Subject Grade Movement (Dumbbell Slope)</h3>
          <DumbbellSubjectChart
            subjects={analysis.subjects}
            labelA={analysis.snapshotALabel}
            labelB={analysis.snapshotBLabel}
            onSelectSubject={row =>
              onDrillDown({
                title: `${row.subject} — Movement`,
                subtitle: `Avg grade change: ${row.avgPointsDelta !== null ? `${row.avgPointsDelta > 0 ? '+' : ''}${row.avgPointsDelta.toFixed(2)}` : '—'}`,
                admissionNumbers: row.studentIdsB
              })
            }
          />
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* (c) Subject Residuals                                                       */
/* -------------------------------------------------------------------------- */
export const SubjectResidualsPage: React.FC<{
  analysis: SltAnalysisResult;
  settings: SltSettings;
  onDrillDown: (ctx: DrillDownContext) => void;
}> = ({ analysis, settings, onDrillDown }) => {
  const flagged = analysis.subjects.filter(s => s.residualFlagged);

  return (
    <div className="space-y-6">
      {/* Plain-English Explainer */}
      <div className="bg-[#16291b] border border-[#235025] rounded-lg p-4 text-xs text-[#cbd5e1] leading-relaxed">
        <strong className="text-[#4ade80] block mb-1">What is a Subject Residual?</strong>
        A subject residual compares each student&apos;s grade in a subject against their own average grade across all their <em>other</em> subjects
        (<span className="font-mono text-[#f8fafc]">residual = grade in subject − mean grade in all other subjects</span>). A positive residual (e.g. <strong className="text-[#4ade80]">+0.45</strong>) means
        students typically achieve nearly half a grade <em>higher</em> in that subject than they do elsewhere; a negative residual (e.g. <strong className="text-[#f87171]">−0.45</strong>)
        means the same students achieve lower than in their other subjects. Because every student acts as their own baseline, residuals strip out intake differences between option subjects.
        Subjects whose residual moved by more than <strong className="text-[#f8fafc]">±{settings.residualFlagThreshold.toFixed(2)}</strong> between {analysis.snapshotALabel} and {analysis.snapshotBLabel} are flagged (<span className="font-bold text-[#fbbf24]">★</span>).
      </div>

      {flagged.length > 0 && (
        <div className="bg-[#451a03]/65 border border-[#92400e] rounded-lg px-4 py-3 text-xs text-[#fde68a]">
          <strong className="text-[#fbbf24]">{flagged.length} subject{flagged.length === 1 ? '' : 's'} moved by more than ±{settings.residualFlagThreshold.toFixed(2)}:</strong>{' '}
          {flagged
            .map(s => `${s.subject} (${s.residualDelta! > 0 ? '+' : ''}${s.residualDelta!.toFixed(2)})`)
            .join(' · ')}
        </div>
      )}

      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
        <h3 className="text-sm font-bold text-[#f8fafc] mb-3">
          Subject Residuals: {analysis.snapshotALabel} vs {analysis.snapshotBLabel}
        </h3>
        <DivergingResidualChart
          subjects={analysis.subjects}
          labelA={analysis.snapshotALabel}
          labelB={analysis.snapshotBLabel}
          flagThreshold={settings.residualFlagThreshold}
          onSelectSubject={row =>
            onDrillDown({
              title: `${row.subject} — Residual Cohort`,
              subtitle: `Residual ${row.a.avgResidual?.toFixed(2) ?? '—'} → ${row.b.avgResidual?.toFixed(2) ?? '—'}`,
              admissionNumbers: row.studentIdsB
            })
          }
        />
      </div>

      {/* Group Residual Breakdown Table */}
      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
        <h3 className="text-sm font-bold text-[#f8fafc] mb-1">Subject Residuals by Student Group ({analysis.snapshotBLabel})</h3>
        <p className="text-xs text-[#94a3b8] mb-4">
          Groups with fewer than {settings.suppressionThreshold} students in a subject are shown as {formatSuppressedLabel(settings.suppressionThreshold)}.
        </p>
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs tabular-nums">
            <thead>
              <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                <th className="py-2.5 px-3">Subject</th>
                <th className="py-2.5 px-2 text-right">All (A)</th>
                <th className="py-2.5 px-2 text-right">All (B)</th>
                <th className="py-2.5 px-2 text-right">Δ</th>
                {analysis.heatmapGroups.slice(0, 8).map(g => (
                  <th key={g.key} className="py-2.5 px-2 text-right whitespace-nowrap">{g.label}</th>
                ))}
              </tr>
            </thead>
            <tbody className="divide-y divide-[#1f2a26]">
              {analysis.subjects.map(row => (
                <tr key={row.subject} className="hover:bg-[#1f2a26]">
                  <td className="py-2 px-3 font-semibold text-[#f8fafc] whitespace-nowrap">
                    {row.residualFlagged ? <span className="text-[#fbbf24]">★ </span> : ''}{row.subject}
                  </td>
                  <td className="py-2 px-2 text-right text-[#94a3b8]">
                    {row.a.avgResidual !== null ? `${row.a.avgResidual > 0 ? '+' : ''}${row.a.avgResidual.toFixed(2)}` : '—'}
                  </td>
                  <td className="py-2 px-2 text-right font-bold text-[#f8fafc]">
                    {row.b.avgResidual !== null ? `${row.b.avgResidual > 0 ? '+' : ''}${row.b.avgResidual.toFixed(2)}` : '—'}
                  </td>
                  <td className={`py-2 px-2 text-right ${row.residualFlagged ? 'text-[#fbbf24] bg-[#451a03]/70 font-bold' : 'text-[#94a3b8]'}`}>
                    {row.residualDelta !== null ? `${row.residualDelta > 0 ? '+' : ''}${row.residualDelta.toFixed(2)}` : '—'}
                  </td>
                  {analysis.heatmapGroups.slice(0, 8).map(g => {
                    const cell = row.groupResidualsB[g.key];
                    if (!cell || cell.suppressed) {
                      return (
                        <td key={g.key} className="py-2 px-2 text-right text-[10.5px] text-[#64748b] italic">
                          suppressed (n&lt;{settings.suppressionThreshold})
                        </td>
                      );
                    }
                    const v = cell.value;
                    const cls = v === null ? 'text-[#64748b]' : v >= 0.3 ? 'text-[#4ade80] bg-[#052e16]/60 font-bold' : v <= -0.3 ? 'text-[#f87171] bg-[#450a0a]/60 font-bold' : 'text-[#cbd5e1]';
                    return (
                      <td key={g.key} className={`py-2 px-2 text-right ${cls}`}>
                        {v !== null ? `${v > 0 ? '+' : ''}${v.toFixed(2)}` : '—'}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* (d) Group Gaps + Subject × Group Heatmap                                    */
/* -------------------------------------------------------------------------- */
export const GroupGapsPage: React.FC<{
  analysis: SltAnalysisResult;
  settings: SltSettings;
  onDrillDown: (ctx: DrillDownContext) => void;
}> = ({ analysis, settings, onDrillDown }) => {
  const [heatmapMetric, setHeatmapMetric] = useState<'residual' | 'avgGrade'>('residual');

  const cellMap = useMemo(() => {
    const m = new Map<string, (typeof analysis.heatmapCells)[number]>();
    analysis.heatmapCells.forEach(c => m.set(`${c.subject}__${c.groupKey}`, c));
    return m;
  }, [analysis.heatmapCells]);

  const dimensions = useMemo(() => {
    const grouped = new Map<string, { label: string; rows: GroupGapRow[] }>();
    for (const row of analysis.groupGaps) {
      if (!grouped.has(row.dimension)) {
        grouped.set(row.dimension, { label: row.dimensionLabel, rows: [] });
      }
      grouped.get(row.dimension)!.rows.push(row);
    }
    return Array.from(grouped.entries());
  }, [analysis.groupGaps]);

  const suppText = formatSuppressedLabel(settings.suppressionThreshold);

  return (
    <div className="space-y-6">
      {/* Gap Trend Visual */}
      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
        <h3 className="text-sm font-bold text-[#f8fafc] mb-1">Attainment 8 Gap Trend ({analysis.snapshotALabel} → {analysis.snapshotBLabel})</h3>
        <p className="text-xs text-[#94a3b8] mb-3">
          Hollow circle = {analysis.snapshotALabel}; filled circle = {analysis.snapshotBLabel}. Moving towards 0.0 means the equity gap is closing.
        </p>
        <GapTrendChart
          gaps={analysis.groupGaps}
          labelA={analysis.snapshotALabel}
          labelB={analysis.snapshotBLabel}
          onSelectGroup={row =>
            onDrillDown({
              title: `${row.groupLabel} (${row.dimensionLabel})`,
              subtitle: `Gap vs ${row.comparatorLabel}: ${row.gapStatus}`,
              admissionNumbers: row.studentIdsB
            })
          }
        />
      </div>

      {/* Dimension Gap Tables */}
      {dimensions.map(([dimKey, { label, rows }]) => (
        <div key={dimKey} className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
          <h3 className="text-sm font-bold text-[#f8fafc] mb-3">{label}</h3>
          <div className="overflow-x-auto">
            <table className="w-full text-left border-collapse text-xs tabular-nums">
              <thead>
                <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                  <th className="py-2.5 px-3">Group</th>
                  <th className="py-2.5 px-2 text-right">n (A/B)</th>
                  <th className="py-2.5 px-2 text-right">A8 (A→B)</th>
                  <th className="py-2.5 px-2 text-right">P8 (B)</th>
                  <th className="py-2.5 px-2 text-right">E&amp;M 4+ (B)</th>
                  <th className="py-2.5 px-2 text-right">E&amp;M 5+ (B)</th>
                  <th className="py-2.5 px-2 text-right">EBacc APS</th>
                  <th className="py-2.5 px-2 text-right">Att. %</th>
                  <th className="py-2.5 px-2 text-right">A8 Gap (A)</th>
                  <th className="py-2.5 px-2 text-right">A8 Gap (B)</th>
                  <th className="py-2.5 px-2 text-center">Gap Trend</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#1f2a26]">
                {rows.map(r => (
                  <tr
                    key={`${r.dimension}_${r.groupLabel}`}
                    onClick={() =>
                      onDrillDown({
                        title: `${r.groupLabel} (${label})`,
                        subtitle: `${r.nB} students in ${analysis.snapshotBLabel}`,
                        admissionNumbers: r.studentIdsB
                      })
                    }
                    className="hover:bg-[#1f2a26] cursor-pointer transition-colors"
                  >
                    <td className="py-2.5 px-3 font-semibold text-[#f8fafc]">
                      {r.groupLabel}
                      {r.isComparator && <span className="ml-1.5 text-[10.5px] text-[#94a3b8] font-normal">(comparator)</span>}
                    </td>
                    <td className="py-2.5 px-2 text-right text-[#94a3b8]">{r.nA} / {r.nB}</td>
                    {r.suppressedB ? (
                      <td colSpan={9} className="py-2.5 px-2 text-center text-[#64748b] italic">
                        {suppText}
                      </td>
                    ) : (
                      <>
                        <td className="py-2.5 px-2 text-right">
                          <span className="text-[#94a3b8]">{r.a8A?.toFixed(1) ?? '—'}</span>
                          <span className="mx-1 text-[#64748b]">→</span>
                          <span className="font-bold text-[#f8fafc]">{r.a8B?.toFixed(1) ?? '—'}</span>
                        </td>
                        <td className="py-2.5 px-2 text-right text-[#cbd5e1]">
                          {r.p8B !== null ? `${r.p8B > 0 ? '+' : ''}${r.p8B.toFixed(2)}` : '—'}
                        </td>
                        <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{r.em4B !== null ? `${r.em4B.toFixed(1)}%` : '—'}</td>
                        <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{r.em5B !== null ? `${r.em5B.toFixed(1)}%` : '—'}</td>
                        <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{r.ebaccApsB !== null ? r.ebaccApsB.toFixed(2) : '—'}</td>
                        <td className="py-2.5 px-2 text-right text-[#cbd5e1]">{r.attB !== null ? `${r.attB.toFixed(1)}%` : '—'}</td>
                        <td className="py-2.5 px-2 text-right text-[#94a3b8]">
                          {r.gapA8_A !== null ? `${r.gapA8_A > 0 ? '+' : ''}${r.gapA8_A.toFixed(2)}` : '—'}
                        </td>
                        <td className="py-2.5 px-2 text-right font-bold text-[#f8fafc]">
                          {r.gapA8_B !== null ? `${r.gapA8_B > 0 ? '+' : ''}${r.gapA8_B.toFixed(2)}` : '—'}
                        </td>
                        <td className="py-2.5 px-2 text-center">
                          <span
                            className={`inline-block px-2 py-0.5 rounded text-[11px] font-bold ${
                              r.gapStatus === 'Closing'
                                ? 'bg-[#052e16] text-[#4ade80] border border-[#166534]'
                                : r.gapStatus === 'Widening'
                                  ? 'bg-[#450a0a] text-[#f87171] border border-[#991b1b]'
                                  : r.gapStatus === 'Stable'
                                    ? 'bg-[#451a03] text-[#fbbf24] border border-[#92400e]'
                                    : 'text-[#94a3b8]'
                            }`}
                          >
                            {r.gapStatus === 'Closing' ? '▲ Closing' : r.gapStatus === 'Widening' ? '▼ Widening' : r.gapStatus}
                          </span>
                        </td>
                      </>
                    )}
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      ))}

      {/* Subject × Group Heatmap */}
      <div className="bg-[#161e1b] border border-[#2d3c36] rounded-lg p-5 shadow-sm">
        <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
          <div>
            <h3 className="text-sm font-bold text-[#f8fafc]">Subject × Group Heatmap ({analysis.snapshotBLabel})</h3>
            <p className="text-xs text-[#94a3b8] mt-0.5">Click any cell to inspect the underlying students.</p>
          </div>
          <div className="flex items-center gap-1 p-1 bg-[#0e1412] border border-[#2d3c36] rounded-md">
            <button
              type="button"
              onClick={() => setHeatmapMetric('residual')}
              className={`px-3 py-1.5 text-xs font-bold rounded transition-colors cursor-pointer ${
                heatmapMetric === 'residual' ? 'bg-[#2e6930] text-white' : 'text-[#94a3b8] hover:text-white'
              }`}
            >
              Subject Residual
            </button>
            <button
              type="button"
              onClick={() => setHeatmapMetric('avgGrade')}
              className={`px-3 py-1.5 text-xs font-bold rounded transition-colors cursor-pointer ${
                heatmapMetric === 'avgGrade' ? 'bg-[#2e6930] text-white' : 'text-[#94a3b8] hover:text-white'
              }`}
            >
              Average Grade
            </button>
          </div>
        </div>
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse text-xs tabular-nums">
            <thead>
              <tr className="border-b border-[#2d3c36] bg-[#1f2a26] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                <th className="py-2.5 px-3 sticky left-0 bg-[#1f2a26]">Subject</th>
                {analysis.heatmapGroups.map(g => (
                  <th key={g.key} className="py-2.5 px-2 text-center whitespace-nowrap">{g.label}</th>
                ))}
              </tr>
            </thead>
            <tbody className="divide-y divide-[#1f2a26]">
              {analysis.subjects.map(subj => (
                <tr key={subj.subject}>
                  <td className="py-2 px-3 font-semibold text-[#f8fafc] whitespace-nowrap sticky left-0 bg-[#161e1b]">
                    {subj.subject}
                  </td>
                  {analysis.heatmapGroups.map(g => {
                    const cell = cellMap.get(`${subj.subject}__${g.key}`);
                    if (!cell || cell.suppressed) {
                      return (
                        <td
                          key={g.key}
                          className="py-2 px-2 text-center text-[10px] text-[#64748b] bg-[#0e1412]/70"
                          title={suppText}
                        >
                          n&lt;{settings.suppressionThreshold}
                        </td>
                      );
                    }
                    const val = heatmapMetric === 'residual' ? cell.residual : cell.avgGrade;
                    let cls = 'bg-[#1f2a26] text-[#94a3b8]';
                    if (val !== null) {
                      if (heatmapMetric === 'residual') {
                        cls =
                          val >= 0.3
                            ? 'bg-[#052e16] text-[#4ade80] font-bold'
                            : val <= -0.3
                              ? 'bg-[#450a0a] text-[#f87171] font-bold'
                              : 'bg-[#451a03]/60 text-[#fbbf24]';
                      } else {
                        cls =
                          val >= 5
                            ? 'bg-[#052e16] text-[#4ade80] font-bold'
                            : val >= 4
                              ? 'bg-[#451a03]/60 text-[#fbbf24] font-semibold'
                              : 'bg-[#450a0a] text-[#f87171] font-bold';
                      }
                    }
                    return (
                      <td
                        key={g.key}
                        onClick={() =>
                          onDrillDown({
                            title: `${subj.subject} · ${g.label}`,
                            subtitle: `${cell.n} students (${heatmapMetric === 'residual' ? 'Residual' : 'Avg grade'}: ${val !== null ? val.toFixed(2) : '—'})`,
                            admissionNumbers: cell.studentIds
                          })
                        }
                        className={`py-2 px-2 text-center cursor-pointer hover:ring-2 hover:ring-inset hover:ring-[#4ade80] ${cls}`}
                        title={`${subj.subject} / ${g.label} (n=${cell.n})`}
                      >
                        {val !== null ? (heatmapMetric === 'residual' ? `${val > 0 ? '+' : ''}${val.toFixed(2)}` : val.toFixed(1)) : '—'}
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
};
