import React, { useMemo, useState } from 'react';
import { Download, Search, X } from 'lucide-react';
import { DrillDownContext, SltStudentRecord } from '../types';
import { downloadCsvFile, formatStudentDisplay } from '../analysis';

interface DrillDownDrawerProps {
  context: DrillDownContext | null;
  studentLookupA: Record<string, SltStudentRecord>;
  studentLookupB: Record<string, SltStudentRecord>;
  anonymise: boolean;
  onClose: () => void;
  onSelectStudent: (admissionNumber: string) => void;
}

export const DrillDownDrawer: React.FC<DrillDownDrawerProps> = ({
  context,
  studentLookupA,
  studentLookupB,
  anonymise,
  onClose,
  onSelectStudent
}) => {
  const [query, setQuery] = useState('');

  const rows = useMemo(() => {
    if (!context) return [];
    const seen = new Set<string>();
    const list: Array<{ adm: string; a?: SltStudentRecord; b?: SltStudentRecord }> = [];
    for (const adm of context.admissionNumbers) {
      if (seen.has(adm)) continue;
      seen.add(adm);
      const a = studentLookupA[adm];
      const b = studentLookupB[adm];
      if (!a && !b) continue;
      list.push({ adm, a, b });
    }
    const q = query.trim().toLowerCase();
    if (!q) return list;
    return list.filter(({ adm, a, b }) => {
      const ref = b || a!;
      const label = formatStudentDisplay(ref, anonymise).toLowerCase();
      return label.includes(q) || adm.toLowerCase().includes(q) || (ref.tutorGroup || '').toLowerCase().includes(q);
    });
  }, [context, studentLookupA, studentLookupB, query, anonymise]);

  if (!context) return null;

  const handleExportCsv = () => {
    const headers = [
      anonymise ? 'Admission Number' : 'Student',
      'Tutor Group',
      'Sex',
      'Disadvantaged',
      'SEN',
      'Prior Band',
      'Att. % (B)',
      'A8 (A)',
      'A8 (B)',
      'A8 Change',
      'P8 (B)'
    ];
    const csvRows = rows.map(({ adm, a, b }) => {
      const ref = b || a!;
      const a8Delta = a?.attainment8 !== null && a?.attainment8 !== undefined && b?.attainment8 !== null && b?.attainment8 !== undefined
        ? (b.attainment8 - a.attainment8).toFixed(2)
        : '';
      return [
        anonymise ? adm : ref.fullName,
        ref.tutorGroup,
        ref.sex,
        ref.disadvantaged,
        ref.senStatus,
        ref.priorAttainmentBand,
        b?.attendance !== null && b?.attendance !== undefined ? b.attendance.toFixed(1) : '',
        a?.attainment8 !== null && a?.attainment8 !== undefined ? a.attainment8.toFixed(2) : '',
        b?.attainment8 !== null && b?.attainment8 !== undefined ? b.attainment8.toFixed(2) : '',
        a8Delta,
        b?.progress8 !== null && b?.progress8 !== undefined ? b.progress8.toFixed(2) : ''
      ];
    });
    const safeName = context.title.toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
    downloadCsvFile(`slt-drilldown-${safeName || 'students'}.csv`, headers, csvRows);
  };

  return (
    <div className="fixed inset-0 z-50 flex justify-end bg-black/70 backdrop-blur-[2px]" role="dialog" aria-modal="true" aria-label={context.title}>
      <div className="w-full max-w-2xl bg-[#161e1b] text-[#f8fafc] h-full shadow-2xl flex flex-col border-l border-[#2d3c36]">
        <div className="px-6 py-4 border-b border-[#2d3c36] flex items-start justify-between gap-4 bg-[#1c2421] border-l-[5px] border-l-[#2e6930]">
          <div>
            <h2 className="text-base font-bold text-[#f8fafc] leading-snug">{context.title}</h2>
            <p className="text-xs text-[#a8d5ad] mt-0.5">
              {context.subtitle} · {rows.length} student{rows.length === 1 ? '' : 's'}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-md hover:bg-[#2d3c36] text-[#cbd5e1] hover:text-white transition-colors cursor-pointer"
            aria-label="Close drill-down drawer"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="px-6 py-3 border-b border-[#2d3c36] flex flex-wrap items-center justify-between gap-3 bg-[#0e1412]">
          <div className="relative flex-1 min-w-[200px]">
            <Search className="w-4 h-4 text-[#94a3b8] absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={query}
              onChange={e => setQuery(e.target.value)}
              placeholder={anonymise ? 'Filter by Admission Number or tutor group…' : 'Filter by student name, Adm No, or tutor group…'}
              className="w-full pl-9 pr-3 py-1.5 text-sm bg-[#1f2a26] border border-[#2d3c36] text-[#f8fafc] placeholder-[#94a3b8] rounded-md focus:outline-none focus:border-[#4ade80]"
            />
          </div>
          <button
            type="button"
            onClick={handleExportCsv}
            className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-bold text-[#f8fafc] bg-[#1f2a26] border border-[#2d3c36] rounded-md hover:bg-[#2d3c36] whitespace-nowrap cursor-pointer"
          >
            <Download className="w-3.5 h-3.5" />
            Download CSV
          </button>
        </div>

        <div className="flex-1 overflow-y-auto px-6 py-4">
          {rows.length === 0 ? (
            <p className="text-sm text-[#94a3b8] py-8 text-center">No students match this filter.</p>
          ) : (
            <table className="w-full text-left border-collapse text-xs">
              <thead>
                <tr className="border-b border-[#2d3c36] text-[#94a3b8] font-bold uppercase tracking-wider text-[11px]">
                  <th className="py-2 pr-3">Student</th>
                  <th className="py-2 px-2">Tutor</th>
                  <th className="py-2 px-2">Groups</th>
                  <th className="py-2 px-2 text-right">Att. %</th>
                  <th className="py-2 px-2 text-right">A8 (A→B)</th>
                  <th className="py-2 pl-2 text-right">P8 (B)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-[#1f2a26] tabular-nums">
                {rows.map(({ adm, a, b }) => {
                  const ref = b || a!;
                  const a8A = a?.attainment8;
                  const a8B = b?.attainment8;
                  const diff = a8A !== null && a8A !== undefined && a8B !== null && a8B !== undefined ? a8B - a8A : null;
                  return (
                    <tr
                      key={adm}
                      onClick={() => onSelectStudent(adm)}
                      className="hover:bg-[#1f2a26] cursor-pointer transition-colors"
                    >
                      <td className="py-2.5 pr-3 font-semibold text-[#f8fafc]">
                        <div>{formatStudentDisplay(ref, anonymise)}</div>
                        {!anonymise && <div className="text-[11px] text-[#94a3b8] font-normal">{adm}</div>}
                      </td>
                      <td className="py-2.5 px-2 text-[#cbd5e1]">{ref.tutorGroup || '—'}</td>
                      <td className="py-2.5 px-2 text-[#94a3b8]">
                        {[
                          ref.disadvantaged === 'Yes' ? 'Disadv' : null,
                          ref.senCode !== 'N' ? ref.senStatus : null,
                          ref.eal === 'Yes' ? 'EAL' : null,
                          ref.priorAttainmentBand
                        ]
                          .filter(Boolean)
                          .join(' · ')}
                      </td>
                      <td className="py-2.5 px-2 text-right text-[#cbd5e1]">
                        {b?.attendance !== null && b?.attendance !== undefined ? `${b.attendance.toFixed(1)}%` : '—'}
                      </td>
                      <td className="py-2.5 px-2 text-right">
                        <span className="text-[#94a3b8]">{a8A !== null && a8A !== undefined ? a8A.toFixed(1) : '—'}</span>
                        <span className="mx-1 text-[#64748b]">→</span>
                        <span className="font-bold text-[#f8fafc]">{a8B !== null && a8B !== undefined ? a8B.toFixed(1) : '—'}</span>
                        {diff !== null && (
                          <span className={`ml-1 font-bold ${diff > 0 ? 'text-[#4ade80]' : diff < 0 ? 'text-[#f87171]' : 'text-[#fbbf24]'}`}>
                            ({diff > 0 ? '+' : ''}{diff.toFixed(1)})
                          </span>
                        )}
                      </td>
                      <td className="py-2.5 pl-2 text-right font-semibold text-[#cbd5e1]">
                        {b?.progress8 !== null && b?.progress8 !== undefined
                          ? `${b.progress8 > 0 ? '+' : ''}${b.progress8.toFixed(2)}`
                          : 'No KS2'}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </div>
      </div>
    </div>
  );
};
