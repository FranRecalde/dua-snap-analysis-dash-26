import React from 'react';
import { X } from 'lucide-react';
import { SltStudentRecord } from '../types';
import { formatStudentDisplay } from '../analysis';

interface StudentProfileModalProps {
  admissionNumber: string | null;
  studentA?: SltStudentRecord;
  studentB?: SltStudentRecord;
  labelA: string;
  labelB: string;
  anonymise: boolean;
  onClose: () => void;
}

export const StudentProfileModal: React.FC<StudentProfileModalProps> = ({
  admissionNumber,
  studentA,
  studentB,
  labelA,
  labelB,
  anonymise,
  onClose
}) => {
  if (!admissionNumber || (!studentA && !studentB)) return null;
  const ref = studentB || studentA!;

  const allSubjects = Array.from(
    new Set([
      ...Object.keys(studentA?.subjects || {}),
      ...Object.keys(studentB?.subjects || {})
    ])
  ).sort((a, b) => a.localeCompare(b));

  const activeSubjects = allSubjects.filter(subj => {
    const ga = studentA?.subjects[subj];
    const gb = studentB?.subjects[subj];
    return (ga && ga.kind !== 'blank') || (gb && gb.kind !== 'blank');
  });

  const a8Delta =
    studentA?.attainment8 !== null &&
    studentA?.attainment8 !== undefined &&
    studentB?.attainment8 !== null &&
    studentB?.attainment8 !== undefined
      ? studentB.attainment8 - studentA.attainment8
      : null;

  const p8Delta =
    studentA?.progress8 !== null &&
    studentA?.progress8 !== undefined &&
    studentB?.progress8 !== null &&
    studentB?.progress8 !== undefined
      ? studentB.progress8 - studentA.progress8
      : null;

  return (
    <div className="fixed inset-0 z-50 flex items-center justify-center bg-black/75 backdrop-blur-[2px] p-4" role="dialog" aria-modal="true">
      <div className="w-full max-w-3xl max-h-[90vh] bg-[#161e1b] text-[#f8fafc] rounded-lg shadow-2xl border border-[#2d3c36] flex flex-col overflow-hidden">
        <div className="px-6 py-4 bg-[#1c2421] border-b border-[#2d3c36] border-l-[5px] border-l-[#2e6930] flex items-start justify-between gap-4">
          <div>
            <h2 className="text-lg font-bold text-[#f8fafc]">{formatStudentDisplay(ref, anonymise)}</h2>
            <p className="text-xs text-[#a8d5ad] mt-0.5">
              Admission No: {ref.admissionNumber} · Tutor: {ref.tutorGroup || '—'} · Sex: {ref.sex} · {ref.disadvantaged === 'Yes' ? 'Disadvantaged' : 'Non-Disadvantaged'} · {ref.senStatus} · KS2: {ref.priorAttainmentBand}
              {ref.eal ? ` · EAL: ${ref.eal}` : ''}
              {ref.isApConnect ? ' · AP / Connect' : ''}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded hover:bg-[#2d3c36] text-[#cbd5e1] hover:text-white cursor-pointer"
            aria-label="Close student profile"
          >
            <X className="w-5 h-5" />
          </button>
        </div>

        <div className="p-6 overflow-y-auto space-y-6">
          {/* Headline Comparison Strip */}
          <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 tabular-nums">
            <div className="p-3.5 bg-[#1f2a26] border border-[#2d3c36] rounded-md">
              <div className="text-xs text-[#94a3b8]">Attainment 8</div>
              <div className="text-base font-bold text-[#f8fafc] mt-0.5">
                {studentA?.attainment8?.toFixed(1) ?? '—'} → {studentB?.attainment8?.toFixed(1) ?? '—'}
              </div>
              {a8Delta !== null && (
                <div className={`text-xs font-bold mt-0.5 ${a8Delta > 0 ? 'text-[#4ade80]' : a8Delta < 0 ? 'text-[#f87171]' : 'text-[#fbbf24]'}`}>
                  {a8Delta > 0 ? '▲ +' : a8Delta < 0 ? '▼ ' : '► '}{a8Delta.toFixed(2)}
                </div>
              )}
            </div>
            <div className="p-3.5 bg-[#1f2a26] border border-[#2d3c36] rounded-md">
              <div className="text-xs text-[#94a3b8]">Progress 8 (est.)</div>
              <div className="text-base font-bold text-[#f8fafc] mt-0.5">
                {studentA?.progress8 !== null && studentA?.progress8 !== undefined ? `${studentA.progress8 > 0 ? '+' : ''}${studentA.progress8.toFixed(2)}` : 'No KS2'}
                {' → '}
                {studentB?.progress8 !== null && studentB?.progress8 !== undefined ? `${studentB.progress8 > 0 ? '+' : ''}${studentB.progress8.toFixed(2)}` : 'No KS2'}
              </div>
              {p8Delta !== null && (
                <div className={`text-xs font-bold mt-0.5 ${p8Delta > 0 ? 'text-[#4ade80]' : p8Delta < 0 ? 'text-[#f87171]' : 'text-[#fbbf24]'}`}>
                  {p8Delta > 0 ? '▲ +' : p8Delta < 0 ? '▼ ' : '► '}{p8Delta.toFixed(2)}
                </div>
              )}
            </div>
            <div className="p-3.5 bg-[#1f2a26] border border-[#2d3c36] rounded-md">
              <div className="text-xs text-[#94a3b8]">Attendance</div>
              <div className="text-base font-bold text-[#f8fafc] mt-0.5">
                {studentA?.attendance !== null && studentA?.attendance !== undefined ? `${studentA.attendance.toFixed(1)}%` : '—'}
                {' → '}
                {studentB?.attendance !== null && studentB?.attendance !== undefined ? `${studentB.attendance.toFixed(1)}%` : '—'}
              </div>
              <div className="text-xs text-[#94a3b8] mt-0.5">Band: {ref.attendanceBand}</div>
            </div>
            <div className="p-3.5 bg-[#1f2a26] border border-[#2d3c36] rounded-md">
              <div className="text-xs text-[#94a3b8]">E&amp;M / EBacc ({labelB})</div>
              <div className="text-sm font-bold text-[#f8fafc] mt-1">
                E&amp;M: {studentB?.em5Plus ? '5+' : studentB?.em4Plus ? '4+' : 'Below 4'}
              </div>
              <div className="text-xs text-[#cbd5e1] mt-0.5">
                EBacc: {studentB?.ebaccPass95 ? '9–5 Pass' : studentB?.ebaccPass94 ? '9–4 Pass' : studentB?.ebaccEntry ? 'Entered' : 'Not entered'}
              </div>
            </div>
          </div>

          {/* Extra supplementary flags if present */}
          {Object.keys(ref.extraFlags).length > 0 && (
            <div className="text-xs text-[#cbd5e1] bg-[#1f2a26] border border-[#2d3c36] rounded-md px-3.5 py-2.5">
              <span className="font-bold text-[#f8fafc]">Supplementary flags: </span>
              {Object.entries(ref.extraFlags)
                .map(([k, v]) => `${k}: ${v}`)
                .join(' · ')}
            </div>
          )}

          {/* Subject-by-Subject Profile */}
          <div>
            <h3 className="text-sm font-bold text-[#f8fafc] mb-2.5">
              Subject grades &amp; residuals ({labelA} → {labelB})
            </h3>
            <div className="overflow-x-auto border border-[#2d3c36] rounded-md">
              <table className="w-full text-left border-collapse text-xs tabular-nums">
                <thead>
                  <tr className="bg-[#1f2a26] border-b border-[#2d3c36] text-[#94a3b8] font-bold">
                    <th className="py-2.5 px-3">Subject</th>
                    <th className="py-2.5 px-3 text-center">Grade ({labelA})</th>
                    <th className="py-2.5 px-3 text-center">Grade ({labelB})</th>
                    <th className="py-2.5 px-3 text-right">Points Δ</th>
                    <th className="py-2.5 px-3 text-right">Residual ({labelB})</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-[#1f2a26]">
                  {activeSubjects.map(subj => {
                    const ga = studentA?.subjects[subj];
                    const gb = studentB?.subjects[subj];
                    const ptsDiff =
                      ga?.countsInAverage && gb?.countsInAverage && ga.points !== null && gb.points !== null
                        ? gb.points - ga.points
                        : null;
                    const resB = studentB?.residuals[subj];
                    return (
                      <tr key={subj} className="hover:bg-[#1f2a26]">
                        <td className="py-2 px-3 font-semibold text-[#f8fafc]">{subj}</td>
                        <td className="py-2 px-3 text-center text-[#cbd5e1]">{ga?.normalised || '—'}</td>
                        <td className="py-2 px-3 text-center font-bold text-[#f8fafc]">{gb?.normalised || '—'}</td>
                        <td className={`py-2 px-3 text-right font-bold ${ptsDiff === null ? 'text-[#64748b]' : ptsDiff > 0 ? 'text-[#4ade80]' : ptsDiff < 0 ? 'text-[#f87171]' : 'text-[#fbbf24]'}`}>
                          {ptsDiff === null ? '—' : `${ptsDiff > 0 ? '+' : ''}${ptsDiff.toFixed(2)}`}
                        </td>
                        <td className={`py-2 px-3 text-right font-semibold ${resB === undefined ? 'text-[#64748b]' : resB >= 0.3 ? 'text-[#4ade80]' : resB <= -0.3 ? 'text-[#f87171]' : 'text-[#cbd5e1]'}`}>
                          {resB !== undefined ? `${resB > 0 ? '+' : ''}${resB.toFixed(2)}` : '—'}
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        </div>
      </div>
    </div>
  );
};
