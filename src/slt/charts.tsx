/**
 * Accessible, colour-blind-safe (Okabe-Ito + Dixons Unity Forest Green) interactive SVG charts
 * for SLT analysis views, plus shared SVG string builders & canvas PNG rasteriser for PPTX/PDF exports.
 */

import React, { useState } from 'react';
import {
  GroupGapRow,
  HeatmapCell,
  HistogramBin,
  ScatterPoint,
  SubjectComparisonRow
} from './types';

// Colour-blind-safe palette (Okabe-Ito harmonized with Dixons Unity Forest Green)
// Used by static white-background PDF/PPTX export SVG builders
export const SLT_PALETTE = {
  forest: '#1E3A24',
  brandGreen: '#2E6930',
  snapA: '#56B4E9',       // Sky blue (Snapshot A / Baseline)
  snapB: '#0072B2',       // Deep blue (Snapshot B / Latest)
  positive: '#009E73',    // Bluish green (Positive / Closing)
  negative: '#D55E00',    // Vermilion (Negative / Widening / Alert)
  amber: '#E69F00',       // Amber / Orange (Caution / Stable)
  purple: '#CC79A7',      // Reddish purple (Secondary group)
  neutral: '#64748B',
  grid: '#E2E8F0',
  axis: '#94A3B8',
  textDark: '#1C2421',
  textMuted: '#475569'
};

// High-contrast colour-blind-safe dark surface tokens for interactive on-screen charts
const DARK_UI = {
  snapA: '#56B4E9',       // Sky blue (Snapshot A / Baseline)
  snapB: '#4ADE80',       // Dixons Dark-Mode Emerald (Snapshot B / Latest)
  positive: '#4ADE80',    // Bright emerald green
  negative: '#FB923C',    // Bright Okabe-Ito vermilion-orange (high contrast on dark)
  amber: '#FBBF24',       // Amber
  purple: '#E879F9',      // Orchid
  grid: '#2D3C36',        // HoD dark border
  gridStrong: '#475569',
  zeroLine: '#94A3B8',
  textPrimary: '#F8FAFC',
  textMuted: '#94A3B8',
  hoverBg: '#1F2A26',
  hollowFill: '#161E1B',
  flaggedText: '#FBBF24'
};

export const GROUP_COLORS: Record<string, string> = {
  Yes: '#FB923C',
  No: '#56B4E9',
  M: '#56B4E9',
  F: '#E879F9',
  High: '#4ADE80',
  Middle: '#56B4E9',
  Low: '#FB923C',
  'No KS2': '#94A3B8',
  'SEN Support': '#FBBF24',
  EHCP: '#FB923C',
  'No SEN': '#56B4E9',
  '≥ 96%': '#4ADE80',
  '90–95.99%': '#FBBF24',
  '< 90%': '#FB923C',
  Unknown: '#94A3B8'
};

function escXml(s: string): string {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function truncateLabel(s: string, max = 18): string {
  return s.length > max ? `${s.slice(0, max - 1)}…` : s;
}

/* -------------------------------------------------------------------------- */
/* 1. Grouped Bar Chart: Subject Average Grade (A vs B)                        */
/* -------------------------------------------------------------------------- */
export const GroupedSubjectBarChart: React.FC<{
  subjects: SubjectComparisonRow[];
  labelA: string;
  labelB: string;
  onSelectSubject?: (row: SubjectComparisonRow) => void;
}> = ({ subjects, labelA, labelB, onSelectSubject }) => {
  const [hovered, setHovered] = useState<SubjectComparisonRow | null>(null);
  const rows = subjects.filter(s => s.a.avgPoints !== null || s.b.avgPoints !== null);
  if (rows.length === 0) {
    return <p className="text-sm text-[#94a3b8] py-6">No subject grade data available for current filters.</p>;
  }

  const width = Math.max(720, rows.length * 56 + 90);
  const height = 310;
  const padL = 46;
  const padR = 20;
  const padT = 28;
  const padB = 86;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;
  const maxY = 9;
  const groupW = plotW / rows.length;
  const barW = Math.min(18, Math.max(8, (groupW - 12) / 2));

  const yOf = (v: number) => padT + plotH - (Math.max(0, Math.min(maxY, v)) / maxY) * plotH;

  return (
    <div className="relative">
      <div className="flex flex-wrap items-center justify-between gap-3 mb-2">
        <div className="flex items-center gap-4 text-xs text-[#cbd5e1]">
          <span className="inline-flex items-center gap-1.5">
            <span className="inline-block w-3 h-3 rounded-xs" style={{ background: DARK_UI.snapA }} />
            {labelA} (A)
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="inline-block w-3 h-3 rounded-xs" style={{ background: DARK_UI.snapB }} />
            {labelB} (B)
          </span>
          <span className="text-[#94a3b8]">Click any subject bar to inspect students</span>
        </div>
        {hovered && (
          <div className="text-xs font-semibold text-[#f8fafc] bg-[#1f2a26] border border-[#2d3c36] px-2.5 py-1 rounded tabular-nums">
            {hovered.subject}: A {hovered.a.avgPoints?.toFixed(2) ?? '—'} · B {hovered.b.avgPoints?.toFixed(2) ?? '—'}
            {hovered.avgPointsDelta !== null
              ? ` (${hovered.avgPointsDelta > 0 ? '+' : ''}${hovered.avgPointsDelta.toFixed(2)})`
              : ' (no comparison)'}
          </div>
        )}
      </div>
      <div className="overflow-x-auto">
        <svg
          width={width}
          height={height}
          viewBox={`0 0 ${width} ${height}`}
          role="img"
          aria-label="Grouped bar chart comparing subject average grades between Snapshot A and Snapshot B"
          className="block"
        >
          {[0, 2, 4, 5, 7, 9].map(tick => (
            <g key={tick}>
              <line
                x1={padL}
                x2={width - padR}
                y1={yOf(tick)}
                y2={yOf(tick)}
                stroke={tick === 4 || tick === 5 ? DARK_UI.gridStrong : DARK_UI.grid}
                strokeDasharray={tick === 4 || tick === 5 ? '4 3' : undefined}
              />
              <text
                x={padL - 8}
                y={yOf(tick) + 4}
                textAnchor="end"
                fontSize="11"
                fill={DARK_UI.textMuted}
              >
                {tick}
              </text>
            </g>
          ))}
          {rows.map((row, idx) => {
            const cx = padL + idx * groupW + groupW / 2;
            const valA = row.a.avgPoints;
            const valB = row.b.avgPoints;
            const isActive = hovered?.subject === row.subject;
            return (
              <g
                key={row.subject}
                className="cursor-pointer"
                onMouseEnter={() => setHovered(row)}
                onMouseLeave={() => setHovered(null)}
                onClick={() => onSelectSubject?.(row)}
              >
                {isActive && (
                  <rect
                    x={padL + idx * groupW + 2}
                    y={padT}
                    width={groupW - 4}
                    height={plotH}
                    fill={DARK_UI.hoverBg}
                    rx={4}
                  />
                )}
                {valA !== null && (
                  <rect
                    x={cx - barW - 1}
                    y={yOf(valA)}
                    width={barW}
                    height={padT + plotH - yOf(valA)}
                    fill={DARK_UI.snapA}
                    rx={2}
                  />
                )}
                {valB !== null && (
                  <rect
                    x={cx + 1}
                    y={yOf(valB)}
                    width={barW}
                    height={padT + plotH - yOf(valB)}
                    fill={DARK_UI.snapB}
                    rx={2}
                  />
                )}
                {valB !== null && (
                  <text
                    x={cx + 1 + barW / 2}
                    y={yOf(valB) - 4}
                    textAnchor="middle"
                    fontSize="9.5"
                    fontWeight="600"
                    fill={DARK_UI.textPrimary}
                  >
                    {valB.toFixed(1)}
                  </text>
                )}
                <text
                  x={cx}
                  y={padT + plotH + 14}
                  textAnchor="end"
                  transform={`rotate(-36 ${cx} ${padT + plotH + 14})`}
                  fontSize="10.5"
                  fill={DARK_UI.textPrimary}
                >
                  {truncateLabel(row.subject, 16)}
                </text>
              </g>
            );
          })}
        </svg>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 2. Dumbbell / Slope Chart: Subject Movement (A → B)                         */
/* -------------------------------------------------------------------------- */
export const DumbbellSubjectChart: React.FC<{
  subjects: SubjectComparisonRow[];
  labelA: string;
  labelB: string;
  onSelectSubject?: (row: SubjectComparisonRow) => void;
}> = ({ subjects, labelA, labelB, onSelectSubject }) => {
  const [hovered, setHovered] = useState<string | null>(null);
  const rows = [...subjects]
    .filter(s => s.a.avgPoints !== null && s.b.avgPoints !== null)
    .sort((x, y) => (y.avgPointsDelta ?? 0) - (x.avgPointsDelta ?? 0));

  if (rows.length === 0) {
    return <p className="text-sm text-[#94a3b8] py-6">No subjects present in both snapshots for movement comparison.</p>;
  }

  const rowH = 28;
  const padL = 155;
  const padR = 72;
  const padT = 26;
  const padB = 30;
  const width = 700;
  const height = padT + rows.length * rowH + padB;
  const plotW = width - padL - padR;

  const minV = 1;
  const maxV = 9;
  const xOf = (v: number) => padL + ((Math.max(minV, Math.min(maxV, v)) - minV) / (maxV - minV)) * plotW;

  return (
    <div>
      <div className="flex flex-wrap items-center gap-4 text-xs text-[#cbd5e1] mb-2">
        <span className="inline-flex items-center gap-1.5">
          <span className="inline-block w-3 h-3 rounded-full border-2 border-[#56B4E9] bg-[#161e1b]" />
          {labelA} (A)
        </span>
        <span className="inline-flex items-center gap-1.5">
          <span className="inline-block w-3 h-3 rounded-full" style={{ background: DARK_UI.positive }} />
          Improved in {labelB} (▲)
        </span>
        <span className="inline-flex items-center gap-1.5">
          <span className="inline-block w-3 h-3 rounded-full" style={{ background: DARK_UI.negative }} />
          Declined in {labelB} (▼)
        </span>
      </div>
      <div className="overflow-x-auto">
        <svg
          width="100%"
          viewBox={`0 0 ${width} ${height}`}
          role="img"
          aria-label="Dumbbell chart of subject average grade movement from Snapshot A to Snapshot B"
          className="max-w-full block"
        >
          {[1, 2, 3, 4, 5, 6, 7, 8, 9].map(tick => (
            <g key={tick}>
              <line
                x1={xOf(tick)}
                x2={xOf(tick)}
                y1={padT - 6}
                y2={height - padB}
                stroke={tick === 4 || tick === 5 ? DARK_UI.gridStrong : DARK_UI.grid}
                strokeDasharray={tick === 4 || tick === 5 ? '3 3' : undefined}
              />
              <text
                x={xOf(tick)}
                y={height - 10}
                textAnchor="middle"
                fontSize="10.5"
                fill={DARK_UI.textMuted}
              >
                {tick}
              </text>
            </g>
          ))}
          {rows.map((row, idx) => {
            const y = padT + idx * rowH + rowH / 2;
            const xa = xOf(row.a.avgPoints as number);
            const xb = xOf(row.b.avgPoints as number);
            const d = row.avgPointsDelta ?? 0;
            const lineColor = d > 0.05 ? DARK_UI.positive : d < -0.05 ? DARK_UI.negative : DARK_UI.amber;
            const arrow = d > 0.05 ? '▲' : d < -0.05 ? '▼' : '►';
            return (
              <g
                key={row.subject}
                className="cursor-pointer"
                onMouseEnter={() => setHovered(row.subject)}
                onMouseLeave={() => setHovered(null)}
                onClick={() => onSelectSubject?.(row)}
              >
                {hovered === row.subject && (
                  <rect x={4} y={y - rowH / 2 + 1} width={width - 8} height={rowH - 2} fill={DARK_UI.hoverBg} rx={4} />
                )}
                <text x={padL - 10} y={y + 4} textAnchor="end" fontSize="11.5" fill={DARK_UI.textPrimary}>
                  {truncateLabel(row.subject, 21)}
                </text>
                <line x1={xa} x2={xb} y1={y} y2={y} stroke={lineColor} strokeWidth="3" strokeLinecap="round" />
                <circle cx={xa} cy={y} r={5} fill={DARK_UI.hollowFill} stroke={DARK_UI.snapA} strokeWidth="2" />
                <circle cx={xb} cy={y} r={5.5} fill={lineColor} />
                <text
                  x={width - padR + 8}
                  y={y + 4}
                  fontSize="11"
                  fontWeight="600"
                  fill={lineColor}
                >
                  {arrow} {d > 0 ? '+' : ''}{d.toFixed(2)}
                </text>
              </g>
            );
          })}
        </svg>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 3. Diverging Horizontal Bar Chart: Subject Residuals (A vs B)               */
/* -------------------------------------------------------------------------- */
export const DivergingResidualChart: React.FC<{
  subjects: SubjectComparisonRow[];
  labelA: string;
  labelB: string;
  flagThreshold: number;
  onSelectSubject?: (row: SubjectComparisonRow) => void;
}> = ({ subjects, labelA, labelB, flagThreshold, onSelectSubject }) => {
  const [hovered, setHovered] = useState<string | null>(null);
  const rows = [...subjects]
    .filter(s => s.b.avgResidual !== null || s.a.avgResidual !== null)
    .sort((x, y) => (y.b.avgResidual ?? -99) - (x.b.avgResidual ?? -99));

  if (rows.length === 0) {
    return <p className="text-sm text-[#94a3b8] py-6">No subject residual data available.</p>;
  }

  const maxAbs = Math.max(
    1.2,
    ...rows.flatMap(r => [Math.abs(r.a.avgResidual ?? 0), Math.abs(r.b.avgResidual ?? 0)])
  );
  const bound = Math.ceil(maxAbs * 2) / 2;

  const rowH = 34;
  const padL = 165;
  const padR = 110;
  const padT = 26;
  const padB = 32;
  const width = 760;
  const height = padT + rows.length * rowH + padB;
  const plotW = width - padL - padR;
  const zeroX = padL + plotW / 2;
  const xOf = (v: number) => zeroX + (v / bound) * (plotW / 2);

  return (
    <div>
      <div className="flex flex-wrap items-center gap-4 text-xs text-[#cbd5e1] mb-2">
        <span className="inline-flex items-center gap-1.5">
          <span className="inline-block w-3 h-2.5 rounded-xs" style={{ background: '#64748B' }} />
          {labelA} (A)
        </span>
        <span className="inline-flex items-center gap-1.5">
          <span className="inline-block w-3 h-2.5 rounded-xs" style={{ background: DARK_UI.positive }} />
          {labelB} Positive residual (above student&apos;s other subjects)
        </span>
        <span className="inline-flex items-center gap-1.5">
          <span className="inline-block w-3 h-2.5 rounded-xs" style={{ background: DARK_UI.negative }} />
          {labelB} Negative residual (below student&apos;s other subjects)
        </span>
        <span className="text-[#fbbf24] font-semibold">★ Flagged: |Δ| &gt; {flagThreshold.toFixed(2)}</span>
      </div>
      <div className="overflow-x-auto">
        <svg
          width="100%"
          viewBox={`0 0 ${width} ${height}`}
          role="img"
          aria-label="Diverging horizontal bar chart of subject residuals for Snapshot A and Snapshot B"
          className="max-w-full block"
        >
          {[-bound, -bound / 2, 0, bound / 2, bound].map(tick => (
            <g key={tick}>
              <line
                x1={xOf(tick)}
                x2={xOf(tick)}
                y1={padT - 8}
                y2={height - padB}
                stroke={tick === 0 ? DARK_UI.zeroLine : DARK_UI.grid}
                strokeWidth={tick === 0 ? 1.5 : 1}
              />
              <text
                x={xOf(tick)}
                y={height - 10}
                textAnchor="middle"
                fontSize="10.5"
                fill={DARK_UI.textMuted}
              >
                {tick > 0 ? `+${tick.toFixed(1)}` : tick.toFixed(1)}
              </text>
            </g>
          ))}
          {rows.map((row, idx) => {
            const top = padT + idx * rowH;
            const resA = row.a.avgResidual;
            const resB = row.b.avgResidual;
            const barH = 10;
            const colorB = (resB ?? 0) >= 0 ? DARK_UI.positive : DARK_UI.negative;
            return (
              <g
                key={row.subject}
                className="cursor-pointer"
                onMouseEnter={() => setHovered(row.subject)}
                onMouseLeave={() => setHovered(null)}
                onClick={() => onSelectSubject?.(row)}
              >
                {hovered === row.subject && (
                  <rect x={4} y={top + 1} width={width - 8} height={rowH - 2} fill={DARK_UI.hoverBg} rx={4} />
                )}
                <text x={padL - 10} y={top + 20} textAnchor="end" fontSize="11.5" fill={DARK_UI.textPrimary}>
                  {row.residualFlagged ? '★ ' : ''}{truncateLabel(row.subject, 20)}
                </text>
                {resA !== null && (
                  <rect
                    x={resA >= 0 ? zeroX : xOf(resA)}
                    y={top + 5}
                    width={Math.max(2, Math.abs(xOf(resA) - zeroX))}
                    height={barH}
                    fill="#64748B"
                    opacity={0.85}
                    rx={2}
                  />
                )}
                {resB !== null && (
                  <rect
                    x={resB >= 0 ? zeroX : xOf(resB)}
                    y={top + 17}
                    width={Math.max(2, Math.abs(xOf(resB) - zeroX))}
                    height={barH}
                    fill={colorB}
                    rx={2}
                  />
                )}
                <text
                  x={width - padR + 8}
                  y={top + 21}
                  fontSize="10.5"
                  fontWeight={row.residualFlagged ? '700' : '500'}
                  fill={row.residualFlagged ? DARK_UI.flaggedText : DARK_UI.textPrimary}
                >
                  {resB !== null ? `${resB > 0 ? '+' : ''}${resB.toFixed(2)}` : '—'}
                  {row.residualDelta !== null
                    ? ` (${row.residualDelta > 0 ? '+' : ''}${row.residualDelta.toFixed(2)})`
                    : ''}
                </text>
              </g>
            );
          })}
        </svg>
      </div>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 4. Gap Trend Chart (A → B closing vs widening)                              */
/* -------------------------------------------------------------------------- */
export const GapTrendChart: React.FC<{
  gaps: GroupGapRow[];
  labelA: string;
  labelB: string;
  onSelectGroup?: (row: GroupGapRow) => void;
}> = ({ gaps, labelA, labelB, onSelectGroup }) => {
  const rows = gaps.filter(
    g => !g.isComparator && !g.suppressedB && g.gapA8_A !== null && g.gapA8_B !== null
  );
  if (rows.length === 0) {
    return <p className="text-sm text-[#94a3b8] py-4">No unsuppressed group gaps available to plot.</p>;
  }

  const maxAbs = Math.max(10, ...rows.flatMap(r => [Math.abs(r.gapA8_A ?? 0), Math.abs(r.gapA8_B ?? 0)]));
  const bound = Math.ceil(maxAbs / 5) * 5;
  const rowH = 34;
  const padL = 175;
  const padR = 115;
  const padT = 24;
  const padB = 30;
  const width = 720;
  const height = padT + rows.length * rowH + padB;
  const plotW = width - padL - padR;
  const zeroX = padL + plotW / 2;
  const xOf = (v: number) => zeroX + (v / bound) * (plotW / 2);

  return (
    <div className="overflow-x-auto">
      <svg
        width="100%"
        viewBox={`0 0 ${width} ${height}`}
        role="img"
        aria-label="Attainment 8 gap trend from Snapshot A to Snapshot B"
        className="max-w-full block"
      >
        {[-bound, -bound / 2, 0, bound / 2, bound].map(tick => (
          <g key={tick}>
            <line
              x1={xOf(tick)}
              x2={xOf(tick)}
              y1={padT - 6}
              y2={height - padB}
              stroke={tick === 0 ? DARK_UI.zeroLine : DARK_UI.grid}
              strokeWidth={tick === 0 ? 1.5 : 1}
            />
            <text x={xOf(tick)} y={height - 10} textAnchor="middle" fontSize="10.5" fill={DARK_UI.textMuted}>
              {tick > 0 ? `+${tick}` : tick}
            </text>
          </g>
        ))}
        {rows.map((row, idx) => {
          const y = padT + idx * rowH + rowH / 2;
          const xa = xOf(row.gapA8_A as number);
          const xb = xOf(row.gapA8_B as number);
          const color =
            row.gapStatus === 'Closing'
              ? DARK_UI.positive
              : row.gapStatus === 'Widening'
                ? DARK_UI.negative
                : DARK_UI.amber;
          return (
            <g
              key={`${row.dimension}_${row.groupLabel}`}
              className="cursor-pointer hover:opacity-90"
              onClick={() => onSelectGroup?.(row)}
            >
              <text x={padL - 10} y={y + 4} textAnchor="end" fontSize="11.5" fill={DARK_UI.textPrimary}>
                {truncateLabel(`${row.groupLabel} vs ${row.comparatorLabel}`, 24)}
              </text>
              <line x1={xa} x2={xb} y1={y} y2={y} stroke={color} strokeWidth="3" strokeLinecap="round" />
              <circle cx={xa} cy={y} r={5} fill={DARK_UI.hollowFill} stroke={DARK_UI.snapA} strokeWidth="2">
                <title>{`${labelA}: ${row.gapA8_A?.toFixed(2)}`}</title>
              </circle>
              <circle cx={xb} cy={y} r={5.5} fill={color}>
                <title>{`${labelB}: ${row.gapA8_B?.toFixed(2)}`}</title>
              </circle>
              <text x={width - padR + 8} y={y + 4} fontSize="11" fontWeight="600" fill={color}>
                {row.gapStatus} ({row.gapA8_B! > 0 ? '+' : ''}{row.gapA8_B!.toFixed(1)})
              </text>
            </g>
          );
        })}
      </svg>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 5. KS2 Ave Scaled Score vs Attainment 8 Scatter Chart                       */
/* -------------------------------------------------------------------------- */
export const Ks2ScatterChart: React.FC<{
  pointsA: ScatterPoint[];
  pointsB: ScatterPoint[];
  labelA: string;
  labelB: string;
  colorBy: 'disadvantaged' | 'sex' | 'priorAttainmentBand' | 'senStatus';
  mode: 'B' | 'A' | 'both';
  anonymise: boolean;
  onSelectStudent?: (admissionNumber: string) => void;
}> = ({ pointsA, pointsB, labelA, labelB, colorBy, mode, anonymise, onSelectStudent }) => {
  const [hovered, setHovered] = useState<ScatterPoint | null>(null);
  const activePoints = mode === 'A' ? pointsA : mode === 'B' ? pointsB : [...pointsA, ...pointsB];

  if (activePoints.length === 0) {
    return <p className="text-sm text-[#94a3b8] py-6">No students with both KS2 Ave Scaled Score and Attainment 8 in current filters.</p>;
  }

  const width = 680;
  const height = 340;
  const padL = 52;
  const padR = 24;
  const padT = 20;
  const padB = 46;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;

  const xs = activePoints.map(p => p.x);
  const minX = Math.max(75, Math.floor((Math.min(...xs) - 2) / 5) * 5);
  const maxX = Math.min(125, Math.ceil((Math.max(...xs) + 2) / 5) * 5);
  const minY = 0;
  const maxY = 90;

  const xOf = (v: number) => padL + ((v - minX) / Math.max(1, maxX - minX)) * plotW;
  const yOf = (v: number) => padT + plotH - ((v - minY) / (maxY - minY)) * plotH;

  const legendKeys = Array.from(new Set(activePoints.map(p => String(p[colorBy]))));

  return (
    <div>
      <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
        <div className="flex flex-wrap items-center gap-3 text-xs text-[#cbd5e1]">
          {legendKeys.map(k => (
            <span key={k} className="inline-flex items-center gap-1.5">
              <span
                className="inline-block w-2.5 h-2.5 rounded-full"
                style={{ background: GROUP_COLORS[k] || DARK_UI.purple }}
              />
              {colorBy === 'disadvantaged' ? (k === 'Yes' ? 'Disadvantaged' : 'Non-Disadvantaged') : k}
            </span>
          ))}
          {mode === 'both' && (
            <span className="text-[#94a3b8]">· Hollow = {labelA}, Filled = {labelB}</span>
          )}
        </div>
        {hovered && (
          <div className="text-xs font-semibold text-[#f8fafc] bg-[#1f2a26] border border-[#2d3c36] px-2.5 py-1 rounded tabular-nums">
            {anonymise ? `Adm ${hovered.admissionNumber}` : hovered.label} ({hovered.snapshot}): KS2 {hovered.x.toFixed(1)}, A8 {hovered.y.toFixed(1)}
          </div>
        )}
      </div>
      <svg
        width="100%"
        viewBox={`0 0 ${width} ${height}`}
        role="img"
        aria-label="Scatter chart of KS2 Average Scaled Score versus Attainment 8"
        className="max-w-full block"
      >
        {[0, 20, 40, 60, 80].map(t => (
          <g key={t}>
            <line x1={padL} x2={width - padR} y1={yOf(t)} y2={yOf(t)} stroke={DARK_UI.grid} />
            <text x={padL - 8} y={yOf(t) + 4} textAnchor="end" fontSize="10.5" fill={DARK_UI.textMuted}>
              {t}
            </text>
          </g>
        ))}
        {[85, 95, 100, 105, 110, 115, 120]
          .filter(t => t >= minX && t <= maxX)
          .map(t => (
            <g key={t}>
              <line
                x1={xOf(t)}
                x2={xOf(t)}
                y1={padT}
                y2={height - padB}
                stroke={t === 100 || t === 110 ? DARK_UI.gridStrong : DARK_UI.grid}
                strokeDasharray={t === 100 || t === 110 ? '4 3' : undefined}
              />
              <text x={xOf(t)} y={height - padB + 16} textAnchor="middle" fontSize="10.5" fill={DARK_UI.textMuted}>
                {t}
              </text>
            </g>
          ))}
        <text x={padL + plotW / 2} y={height - 8} textAnchor="middle" fontSize="11" fill={DARK_UI.textMuted}>
          KS2 Average Scaled Score (Low &lt;100 · Middle 100–109.5 · High ≥110)
        </text>
        <text
          x={14}
          y={padT + plotH / 2}
          textAnchor="middle"
          fontSize="11"
          fill={DARK_UI.textMuted}
          transform={`rotate(-90 14 ${padT + plotH / 2})`}
        >
          Attainment 8
        </text>

        {activePoints.map((pt, idx) => {
          const color = GROUP_COLORS[String(pt[colorBy])] || DARK_UI.purple;
          const isA = pt.snapshot === 'A' && mode === 'both';
          return (
            <circle
              key={`${pt.snapshot}_${pt.admissionNumber}_${idx}`}
              cx={xOf(pt.x)}
              cy={yOf(pt.y)}
              r={hovered?.admissionNumber === pt.admissionNumber && hovered.snapshot === pt.snapshot ? 6.5 : 4.5}
              fill={isA ? DARK_UI.hollowFill : color}
              fillOpacity={isA ? 0.95 : 0.85}
              stroke={color}
              strokeWidth={isA ? 1.8 : 1}
              className="cursor-pointer"
              onMouseEnter={() => setHovered(pt)}
              onMouseLeave={() => setHovered(null)}
              onClick={() => onSelectStudent?.(pt.admissionNumber)}
            />
          );
        })}
      </svg>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 6. Progress 8 Distribution Histogram (A vs B)                               */
/* -------------------------------------------------------------------------- */
export const P8HistogramChart: React.FC<{
  bins: HistogramBin[];
  labelA: string;
  labelB: string;
  onSelectBin?: (bin: HistogramBin, snapshot: 'A' | 'B') => void;
}> = ({ bins, labelA, labelB, onSelectBin }) => {
  const maxC = Math.max(4, ...bins.flatMap(b => [b.countA, b.countB]));
  const width = 640;
  const height = 270;
  const padL = 42;
  const padR = 16;
  const padT = 22;
  const padB = 54;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;
  const groupW = plotW / bins.length;
  const barW = Math.min(22, (groupW - 10) / 2);
  const yOf = (v: number) => padT + plotH - (v / maxC) * plotH;

  return (
    <div>
      <div className="flex items-center gap-4 text-xs text-[#cbd5e1] mb-2">
        <span className="inline-flex items-center gap-1.5">
          <span className="inline-block w-3 h-3 rounded-xs" style={{ background: DARK_UI.snapA }} />
          {labelA} (A)
        </span>
        <span className="inline-flex items-center gap-1.5">
          <span className="inline-block w-3 h-3 rounded-xs" style={{ background: DARK_UI.snapB }} />
          {labelB} (B)
        </span>
        <span className="text-[#94a3b8]">Click a bar to drill down to students in that P8 band</span>
      </div>
      <svg
        width="100%"
        viewBox={`0 0 ${width} ${height}`}
        role="img"
        aria-label="Progress 8 distribution histogram comparing Snapshot A and Snapshot B"
        className="max-w-full block"
      >
        {[0, Math.round(maxC / 2), maxC].map(t => (
          <g key={t}>
            <line x1={padL} x2={width - padR} y1={yOf(t)} y2={yOf(t)} stroke={DARK_UI.grid} />
            <text x={padL - 8} y={yOf(t) + 4} textAnchor="end" fontSize="10.5" fill={DARK_UI.textMuted}>
              {t}
            </text>
          </g>
        ))}
        {/* Zero line between -0.5..0.0 (index 3) and 0.0..+0.5 (index 4) */}
        <line
          x1={padL + 4 * groupW}
          x2={padL + 4 * groupW}
          y1={padT - 4}
          y2={padT + plotH}
          stroke={DARK_UI.zeroLine}
          strokeDasharray="4 3"
        />
        {bins.map((bin, idx) => {
          const cx = padL + idx * groupW + groupW / 2;
          return (
            <g key={bin.label}>
              <rect
                x={cx - barW - 1}
                y={yOf(bin.countA)}
                width={barW}
                height={padT + plotH - yOf(bin.countA)}
                fill={DARK_UI.snapA}
                rx={2}
                className="cursor-pointer hover:opacity-80"
                onClick={() => onSelectBin?.(bin, 'A')}
              >
                <title>{`${labelA} (${bin.label}): ${bin.countA} students`}</title>
              </rect>
              <rect
                x={cx + 1}
                y={yOf(bin.countB)}
                width={barW}
                height={padT + plotH - yOf(bin.countB)}
                fill={DARK_UI.snapB}
                rx={2}
                className="cursor-pointer hover:opacity-80"
                onClick={() => onSelectBin?.(bin, 'B')}
              >
                <title>{`${labelB} (${bin.label}): ${bin.countB} students`}</title>
              </rect>
              {bin.countB > 0 && (
                <text
                  x={cx + 1 + barW / 2}
                  y={yOf(bin.countB) - 4}
                  textAnchor="middle"
                  fontSize="9.5"
                  fontWeight="600"
                  fill={DARK_UI.textPrimary}
                >
                  {bin.countB}
                </text>
              )}
              <text
                x={cx}
                y={padT + plotH + 16}
                textAnchor="middle"
                fontSize="9.5"
                fill={DARK_UI.textPrimary}
              >
                {bin.label}
              </text>
            </g>
          );
        })}
        <text x={padL + plotW / 2} y={height - 8} textAnchor="middle" fontSize="10.5" fill={DARK_UI.textMuted}>
          Estimated Progress 8 Band (dashed line = 0.00)
        </text>
      </svg>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* 7. Attendance % vs Attainment 8 Scatter Chart                               */
/* -------------------------------------------------------------------------- */
export const AttendanceScatterChart: React.FC<{
  points: ScatterPoint[];
  anonymise: boolean;
  onSelectStudent?: (admissionNumber: string) => void;
}> = ({ points, anonymise, onSelectStudent }) => {
  const [hovered, setHovered] = useState<ScatterPoint | null>(null);
  if (points.length === 0) {
    return <p className="text-sm text-[#94a3b8] py-6">No attendance and Attainment 8 pairs available.</p>;
  }

  const width = 660;
  const height = 310;
  const padL = 50;
  const padR = 24;
  const padT = 20;
  const padB = 46;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;

  const minX = Math.max(40, Math.floor((Math.min(...points.map(p => p.x)) - 3) / 5) * 5);
  const maxX = 100;
  const xOf = (v: number) => padL + ((Math.max(minX, Math.min(maxX, v)) - minX) / Math.max(1, maxX - minX)) * plotW;
  const yOf = (v: number) => padT + plotH - (Math.max(0, Math.min(90, v)) / 90) * plotH;

  return (
    <div>
      <div className="flex flex-wrap items-center justify-between gap-2 mb-2">
        <div className="flex items-center gap-4 text-xs text-[#cbd5e1]">
          <span className="inline-flex items-center gap-1.5">
            <span className="inline-block w-2.5 h-2.5 rounded-full" style={{ background: DARK_UI.positive }} />
            ≥ 96%
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="inline-block w-2.5 h-2.5 rounded-full" style={{ background: DARK_UI.amber }} />
            90–95.99%
          </span>
          <span className="inline-flex items-center gap-1.5">
            <span className="inline-block w-2.5 h-2.5 rounded-full" style={{ background: DARK_UI.negative }} />
            &lt; 90% (PA)
          </span>
        </div>
        {hovered && (
          <div className="text-xs font-semibold text-[#f8fafc] bg-[#1f2a26] border border-[#2d3c36] px-2.5 py-1 rounded tabular-nums">
            {anonymise ? `Adm ${hovered.admissionNumber}` : hovered.label}: Att {hovered.x.toFixed(1)}%, A8 {hovered.y.toFixed(1)}
          </div>
        )}
      </div>
      <svg
        width="100%"
        viewBox={`0 0 ${width} ${height}`}
        role="img"
        aria-label="Scatter chart of Attendance percentage versus Attainment 8"
        className="max-w-full block"
      >
        {[0, 20, 40, 60, 80].map(t => (
          <g key={t}>
            <line x1={padL} x2={width - padR} y1={yOf(t)} y2={yOf(t)} stroke={DARK_UI.grid} />
            <text x={padL - 8} y={yOf(t) + 4} textAnchor="end" fontSize="10.5" fill={DARK_UI.textMuted}>
              {t}
            </text>
          </g>
        ))}
        {[50, 60, 70, 80, 90, 96, 100]
          .filter(t => t >= minX && t <= maxX)
          .map(t => (
            <g key={t}>
              <line
                x1={xOf(t)}
                x2={xOf(t)}
                y1={padT}
                y2={height - padB}
                stroke={t === 90 ? DARK_UI.negative : t === 96 ? DARK_UI.positive : DARK_UI.grid}
                strokeDasharray={t === 90 || t === 96 ? '4 3' : undefined}
              />
              <text x={xOf(t)} y={height - padB + 16} textAnchor="middle" fontSize="10.5" fill={DARK_UI.textMuted}>
                {t}%
              </text>
            </g>
          ))}
        <text x={padL + plotW / 2} y={height - 8} textAnchor="middle" fontSize="11" fill={DARK_UI.textMuted}>
          Attendance % (90% PA threshold in orange · 96% target in green)
        </text>
        <text
          x={14}
          y={padT + plotH / 2}
          textAnchor="middle"
          fontSize="11"
          fill={DARK_UI.textMuted}
          transform={`rotate(-90 14 ${padT + plotH / 2})`}
        >
          Attainment 8
        </text>
        {points.map((pt, idx) => {
          const color = GROUP_COLORS[pt.attendanceBand] || DARK_UI.snapA;
          return (
            <circle
              key={`${pt.admissionNumber}_${idx}`}
              cx={xOf(pt.x)}
              cy={yOf(pt.y)}
              r={hovered?.admissionNumber === pt.admissionNumber ? 6.5 : 4.5}
              fill={color}
              fillOpacity={0.85}
              stroke="#0e1412"
              strokeWidth={0.9}
              className="cursor-pointer"
              onMouseEnter={() => setHovered(pt)}
              onMouseLeave={() => setHovered(null)}
              onClick={() => onSelectStudent?.(pt.admissionNumber)}
            />
          );
        })}
      </svg>
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* Static SVG String Builders for PDF Report & High-Res PowerPoint Images      */
/* -------------------------------------------------------------------------- */

export function buildResidualsSvgString(
  subjects: SubjectComparisonRow[],
  labelA: string,
  labelB: string
): string {
  const rows = [...subjects]
    .filter(s => s.b.avgResidual !== null || s.a.avgResidual !== null)
    .sort((x, y) => (y.b.avgResidual ?? -99) - (x.b.avgResidual ?? -99))
    .slice(0, 18);
  if (rows.length === 0) return '';

  const maxAbs = Math.max(1.2, ...rows.flatMap(r => [Math.abs(r.a.avgResidual ?? 0), Math.abs(r.b.avgResidual ?? 0)]));
  const bound = Math.ceil(maxAbs * 2) / 2;
  const rowH = 28;
  const padL = 155;
  const padR = 95;
  const padT = 30;
  const padB = 28;
  const width = 760;
  const height = padT + rows.length * rowH + padB;
  const plotW = width - padL - padR;
  const zeroX = padL + plotW / 2;
  const xOf = (v: number) => zeroX + (v / bound) * (plotW / 2);

  const ticks = [-bound, -bound / 2, 0, bound / 2, bound]
    .map(
      t =>
        `<line x1="${xOf(t)}" x2="${xOf(t)}" y1="${padT - 6}" y2="${height - padB}" stroke="${t === 0 ? '#1C2421' : '#E2E8F0'}" stroke-width="${t === 0 ? 1.5 : 1}"/>` +
        `<text x="${xOf(t)}" y="${height - 8}" text-anchor="middle" font-size="10.5" fill="#475569">${t > 0 ? '+' : ''}${t.toFixed(1)}</text>`
    )
    .join('');

  const bars = rows
    .map((row, idx) => {
      const top = padT + idx * rowH;
      const resA = row.a.avgResidual;
      const resB = row.b.avgResidual;
      const colorB = (resB ?? 0) >= 0 ? SLT_PALETTE.positive : SLT_PALETTE.negative;
      const rectA =
        resA !== null
          ? `<rect x="${resA >= 0 ? zeroX : xOf(resA)}" y="${top + 4}" width="${Math.max(2, Math.abs(xOf(resA) - zeroX))}" height="8" fill="#94A3B8" rx="2"/>`
          : '';
      const rectB =
        resB !== null
          ? `<rect x="${resB >= 0 ? zeroX : xOf(resB)}" y="${top + 14}" width="${Math.max(2, Math.abs(xOf(resB) - zeroX))}" height="9" fill="${colorB}" rx="2"/>`
          : '';
      const lbl = `${resB !== null ? `${resB > 0 ? '+' : ''}${resB.toFixed(2)}` : '—'}${row.residualDelta !== null ? ` (${row.residualDelta > 0 ? '+' : ''}${row.residualDelta.toFixed(2)})` : ''}`;
      return (
        `<text x="${padL - 8}" y="${top + 18}" text-anchor="end" font-size="11" fill="#1C2421">${escXml((row.residualFlagged ? '★ ' : '') + truncateLabel(row.subject, 20))}</text>` +
        rectA +
        rectB +
        `<text x="${width - padR + 6}" y="${top + 18}" font-size="10.5" font-weight="${row.residualFlagged ? '700' : '500'}" fill="${row.residualFlagged ? '#92400E' : '#1C2421'}">${escXml(lbl)}</text>`
      );
    })
    .join('');

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" style="font-family:Calibri,Arial,sans-serif;background:#FFFFFF;">
    <rect width="${width}" height="${height}" fill="#FFFFFF"/>
    <text x="${padL}" y="16" font-size="10.5" fill="#475569">Grey = ${escXml(labelA)} · Green/Red = ${escXml(labelB)} · ★ = |Δ| above threshold</text>
    ${ticks}${bars}
  </svg>`;
}

export function buildKs2ScatterSvgString(pointsB: ScatterPoint[], title = 'KS2 Ave Scaled Score vs Attainment 8 (Snapshot B)'): string {
  if (pointsB.length === 0) return '';
  const width = 680;
  const height = 340;
  const padL = 50;
  const padR = 24;
  const padT = 30;
  const padB = 42;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;
  const xs = pointsB.map(p => p.x);
  const minX = Math.max(75, Math.floor((Math.min(...xs) - 2) / 5) * 5);
  const maxX = Math.min(125, Math.ceil((Math.max(...xs) + 2) / 5) * 5);
  const xOf = (v: number) => padL + ((v - minX) / Math.max(1, maxX - minX)) * plotW;
  const yOf = (v: number) => padT + plotH - (Math.max(0, Math.min(90, v)) / 90) * plotH;

  const yGrid = [0, 20, 40, 60, 80]
    .map(
      t =>
        `<line x1="${padL}" x2="${width - padR}" y1="${yOf(t)}" y2="${yOf(t)}" stroke="#E2E8F0"/>` +
        `<text x="${padL - 8}" y="${yOf(t) + 4}" text-anchor="end" font-size="10.5" fill="#475569">${t}</text>`
    )
    .join('');
  const xGrid = [85, 95, 100, 105, 110, 115, 120]
    .filter(t => t >= minX && t <= maxX)
    .map(
      t =>
        `<line x1="${xOf(t)}" x2="${xOf(t)}" y1="${padT}" y2="${height - padB}" stroke="${t === 100 || t === 110 ? '#94A3B8' : '#E2E8F0'}" ${t === 100 || t === 110 ? 'stroke-dasharray="4 3"' : ''}/>` +
        `<text x="${xOf(t)}" y="${height - padB + 15}" text-anchor="middle" font-size="10.5" fill="#475569">${t}</text>`
    )
    .join('');

  const dots = pointsB
    .map(pt => {
      const fill = pt.disadvantaged === 'Yes' ? SLT_PALETTE.negative : SLT_PALETTE.snapB;
      return `<circle cx="${xOf(pt.x).toFixed(1)}" cy="${yOf(pt.y).toFixed(1)}" r="4.2" fill="${fill}" fill-opacity="0.78" stroke="#FFFFFF" stroke-width="0.6"/>`;
    })
    .join('');

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" style="font-family:Calibri,Arial,sans-serif;background:#FFFFFF;">
    <rect width="${width}" height="${height}" fill="#FFFFFF"/>
    <text x="${padL}" y="18" font-size="11.5" font-weight="700" fill="#1E3A24">${escXml(title)}</text>
    <circle cx="${width - 190}" cy="14" r="4.5" fill="${SLT_PALETTE.negative}"/><text x="${width - 181}" y="18" font-size="10.5" fill="#1C2421">Disadvantaged</text>
    <circle cx="${width - 96}" cy="14" r="4.5" fill="${SLT_PALETTE.snapB}"/><text x="${width - 87}" y="18" font-size="10.5" fill="#1C2421">Non-Disadv.</text>
    ${yGrid}${xGrid}${dots}
    <text x="${padL + plotW / 2}" y="${height - 8}" text-anchor="middle" font-size="10.5" fill="#475569">KS2 Average Scaled Score</text>
    <text x="14" y="${padT + plotH / 2}" text-anchor="middle" font-size="10.5" fill="#475569" transform="rotate(-90 14 ${padT + plotH / 2})">Attainment 8</text>
  </svg>`;
}

export function buildAttendanceScatterSvgString(points: ScatterPoint[]): string {
  if (points.length === 0) return '';
  const width = 660;
  const height = 300;
  const padL = 50;
  const padR = 24;
  const padT = 26;
  const padB = 42;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;
  const minX = Math.max(40, Math.floor((Math.min(...points.map(p => p.x)) - 3) / 5) * 5);
  const xOf = (v: number) => padL + ((Math.max(minX, Math.min(100, v)) - minX) / Math.max(1, 100 - minX)) * plotW;
  const yOf = (v: number) => padT + plotH - (Math.max(0, Math.min(90, v)) / 90) * plotH;

  const yGrid = [0, 20, 40, 60, 80]
    .map(
      t =>
        `<line x1="${padL}" x2="${width - padR}" y1="${yOf(t)}" y2="${yOf(t)}" stroke="#E2E8F0"/>` +
        `<text x="${padL - 8}" y="${yOf(t) + 4}" text-anchor="end" font-size="10.5" fill="#475569">${t}</text>`
    )
    .join('');
  const xGrid = [50, 60, 70, 80, 90, 96, 100]
    .filter(t => t >= minX && t <= 100)
    .map(
      t =>
        `<line x1="${xOf(t)}" x2="${xOf(t)}" y1="${padT}" y2="${height - padB}" stroke="${t === 90 ? SLT_PALETTE.negative : t === 96 ? SLT_PALETTE.positive : '#E2E8F0'}" ${t === 90 || t === 96 ? 'stroke-dasharray="4 3"' : ''}/>` +
        `<text x="${xOf(t)}" y="${height - padB + 15}" text-anchor="middle" font-size="10.5" fill="#475569">${t}%</text>`
    )
    .join('');

  const dots = points
    .map(pt => {
      const fill = GROUP_COLORS[pt.attendanceBand] || SLT_PALETTE.snapB;
      return `<circle cx="${xOf(pt.x).toFixed(1)}" cy="${yOf(pt.y).toFixed(1)}" r="4.2" fill="${fill}" fill-opacity="0.78" stroke="#FFFFFF" stroke-width="0.6"/>`;
    })
    .join('');

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" style="font-family:Calibri,Arial,sans-serif;background:#FFFFFF;">
    <rect width="${width}" height="${height}" fill="#FFFFFF"/>
    <text x="${padL}" y="16" font-size="11" font-weight="700" fill="#1E3A24">Attendance % vs Attainment 8 (Snapshot B)</text>
    ${yGrid}${xGrid}${dots}
    <text x="${padL + plotW / 2}" y="${height - 8}" text-anchor="middle" font-size="10.5" fill="#475569">Attendance % (90% PA dashed red · 96% dashed green)</text>
    <text x="14" y="${padT + plotH / 2}" text-anchor="middle" font-size="10.5" fill="#475569" transform="rotate(-90 14 ${padT + plotH / 2})">Attainment 8</text>
  </svg>`;
}

export function buildHeatmapSvgString(
  subjects: string[],
  groups: Array<{ key: string; label: string }>,
  cells: HeatmapCell[],
  metric: 'residual' | 'avgGrade' = 'residual'
): string {
  const displaySubjects = subjects.slice(0, 16);
  const displayGroups = groups.slice(0, 10);
  if (displaySubjects.length === 0 || displayGroups.length === 0) return '';

  const cellMap = new Map<string, HeatmapCell>();
  cells.forEach(c => cellMap.set(`${c.subject}__${c.groupKey}`, c));

  const labelW = 140;
  const colW = 66;
  const rowH = 24;
  const headerH = 44;
  const width = labelW + displayGroups.length * colW + 12;
  const height = headerH + displaySubjects.length * rowH + 14;

  const headers = displayGroups
    .map(
      (g, cIdx) =>
        `<text x="${labelW + cIdx * colW + colW / 2}" y="${headerH - 12}" text-anchor="middle" font-size="9.5" font-weight="700" fill="#1E3A24">${escXml(truncateLabel(g.label, 11))}</text>`
    )
    .join('');

  const rows = displaySubjects
    .map((subj, rIdx) => {
      const y = headerH + rIdx * rowH;
      const cellsSvg = displayGroups
        .map((g, cIdx) => {
          const x = labelW + cIdx * colW;
          const cell = cellMap.get(`${subj}__${g.key}`);
          if (!cell || cell.suppressed) {
            return `<rect x="${x + 1}" y="${y + 1}" width="${colW - 2}" height="${rowH - 2}" fill="#F1F5F9" rx="2"/><text x="${x + colW / 2}" y="${y + 15}" text-anchor="middle" font-size="8.5" fill="#94A3B8">&lt;n</text>`;
          }
          const v = metric === 'residual' ? cell.residual : cell.avgGrade;
          if (v === null) {
            return `<rect x="${x + 1}" y="${y + 1}" width="${colW - 2}" height="${rowH - 2}" fill="#F8FAFC" rx="2"/><text x="${x + colW / 2}" y="${y + 15}" text-anchor="middle" font-size="9" fill="#94A3B8">—</text>`;
          }
          let bg = '#F8FAFC';
          let fg = '#1C2421';
          if (metric === 'residual') {
            if (v >= 0.3) { bg = '#DCFCE7'; fg = '#166534'; }
            else if (v <= -0.3) { bg = '#FEE2E2'; fg = '#991B1B'; }
            else { bg = '#FEF9C3'; fg = '#854D0E'; }
          } else {
            if (v >= 5) { bg = '#DCFCE7'; fg = '#166534'; }
            else if (v >= 4) { bg = '#FEF3C7'; fg = '#92400E'; }
            else { bg = '#FEE2E2'; fg = '#991B1B'; }
          }
          const txt = metric === 'residual' ? `${v > 0 ? '+' : ''}${v.toFixed(2)}` : v.toFixed(1);
          return `<rect x="${x + 1}" y="${y + 1}" width="${colW - 2}" height="${rowH - 2}" fill="${bg}" rx="2"/><text x="${x + colW / 2}" y="${y + 15}" text-anchor="middle" font-size="9.5" font-weight="600" fill="${fg}">${txt}</text>`;
        })
        .join('');
      return (
        `<text x="${labelW - 8}" y="${y + 15}" text-anchor="end" font-size="10" fill="#1C2421">${escXml(truncateLabel(subj, 19))}</text>` +
        cellsSvg
      );
    })
    .join('');

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" style="font-family:Calibri,Arial,sans-serif;background:#FFFFFF;">
    <rect width="${width}" height="${height}" fill="#FFFFFF"/>
    ${headers}${rows}
  </svg>`;
}

export function buildSubjectBarSvgString(
  subjects: SubjectComparisonRow[],
  labelA: string,
  labelB: string
): string {
  const rows = [...subjects]
    .filter(s => s.b.avgPoints !== null || s.a.avgPoints !== null)
    .sort((x, y) => (y.b.avgPoints ?? -1) - (x.b.avgPoints ?? -1))
    .slice(0, 22);
  if (rows.length === 0) return '';

  const rowH = 26;
  const padL = 155;
  const padR = 88;
  const padT = 30;
  const padB = 26;
  const width = 760;
  const height = padT + rows.length * rowH + padB;
  const plotW = width - padL - padR;
  const xOf = (v: number) => padL + (Math.max(0, Math.min(9, v)) / 9) * plotW;

  const grid = [0, 2, 4, 5, 7, 9]
    .map(
      t =>
        `<line x1="${xOf(t)}" x2="${xOf(t)}" y1="${padT - 4}" y2="${height - padB}" stroke="${t === 4 || t === 5 ? '#94A3B8' : '#E2E8F0'}" ${t === 4 || t === 5 ? 'stroke-dasharray="3 3"' : ''}/>` +
        `<text x="${xOf(t)}" y="${height - 8}" text-anchor="middle" font-size="10" fill="#475569">${t}</text>`
    )
    .join('');

  const bars = rows
    .map((r, idx) => {
      const top = padT + idx * rowH;
      const wA = r.a.avgPoints !== null ? Math.max(2, xOf(r.a.avgPoints) - padL) : 0;
      const wB = r.b.avgPoints !== null ? Math.max(2, xOf(r.b.avgPoints) - padL) : 0;
      const rectA = r.a.avgPoints !== null ? `<rect x="${padL}" y="${top + 4}" width="${wA.toFixed(1)}" height="7" fill="${SLT_PALETTE.snapA}" rx="1.5"/>` : '';
      const rectB = r.b.avgPoints !== null ? `<rect x="${padL}" y="${top + 13}" width="${wB.toFixed(1)}" height="8" fill="${SLT_PALETTE.snapB}" rx="1.5"/>` : '';
      const dStr = r.avgPointsDelta !== null ? ` (${r.avgPointsDelta > 0 ? '+' : ''}${r.avgPointsDelta.toFixed(2)})` : '';
      const valStr = `${r.b.avgPoints !== null ? r.b.avgPoints.toFixed(2) : '—'}${dStr}`;
      return (
        `<text x="${padL - 8}" y="${top + 17}" text-anchor="end" font-size="10.5" fill="#1C2421">${escXml(truncateLabel(r.subject, 21))}</text>` +
        rectA +
        rectB +
        `<text x="${width - padR + 6}" y="${top + 17}" font-size="10" font-weight="600" fill="${r.avgPointsDelta !== null && r.avgPointsDelta > 0.05 ? '#166534' : r.avgPointsDelta !== null && r.avgPointsDelta < -0.05 ? '#991B1B' : '#334155'}">${escXml(valStr)}</text>`
      );
    })
    .join('');

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" style="font-family:Calibri,Arial,sans-serif;background:#FFFFFF;">
    <rect width="${width}" height="${height}" fill="#FFFFFF"/>
    <rect x="${padL}" y="8" width="12" height="7" fill="${SLT_PALETTE.snapA}" rx="1.5"/>
    <text x="${padL + 16}" y="15" font-size="10" fill="#334155">${escXml(labelA)}</text>
    <rect x="${padL + 185}" y="8" width="12" height="8" fill="${SLT_PALETTE.snapB}" rx="1.5"/>
    <text x="${padL + 201}" y="15" font-size="10" fill="#334155">${escXml(labelB)} (dashed lines at Grade 4 &amp; Grade 5)</text>
    ${grid}${bars}
  </svg>`;
}

export function buildP8HistogramSvgString(
  bins: HistogramBin[],
  labelA: string,
  labelB: string
): string {
  if (bins.length === 0) return '';
  const maxCount = Math.max(4, ...bins.flatMap(b => [b.countA, b.countB]));
  const width = 680;
  const height = 240;
  const padL = 44;
  const padR = 20;
  const padT = 30;
  const padB = 46;
  const plotW = width - padL - padR;
  const plotH = height - padT - padB;
  const groupW = plotW / bins.length;
  const barW = Math.min(26, (groupW - 10) / 2);

  const yOf = (v: number) => padT + plotH - (v / maxCount) * plotH;

  const yGrid = [0, 0.25, 0.5, 0.75, 1]
    .map(f => Math.round(maxCount * f))
    .filter((v, i, arr) => arr.indexOf(v) === i)
    .map(
      t =>
        `<line x1="${padL}" x2="${width - padR}" y1="${yOf(t).toFixed(1)}" y2="${yOf(t).toFixed(1)}" stroke="#E2E8F0"/>` +
        `<text x="${padL - 8}" y="${(yOf(t) + 4).toFixed(1)}" text-anchor="end" font-size="9.5" fill="#475569">${t}</text>`
    )
    .join('');

  const bars = bins
    .map((b, idx) => {
      const cx = padL + idx * groupW + groupW / 2;
      const hA = (b.countA / maxCount) * plotH;
      const hB = (b.countB / maxCount) * plotH;
      return (
        `<rect x="${(cx - barW - 1.5).toFixed(1)}" y="${(padT + plotH - hA).toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(0, hA).toFixed(1)}" fill="${SLT_PALETTE.snapA}" rx="1.5"/>` +
        `<rect x="${(cx + 1.5).toFixed(1)}" y="${(padT + plotH - hB).toFixed(1)}" width="${barW.toFixed(1)}" height="${Math.max(0, hB).toFixed(1)}" fill="${SLT_PALETTE.snapB}" rx="1.5"/>` +
        (b.countB > 0 ? `<text x="${(cx + 1.5 + barW / 2).toFixed(1)}" y="${(padT + plotH - hB - 4).toFixed(1)}" text-anchor="middle" font-size="8.5" font-weight="700" fill="#1E3A24">${b.countB}</text>` : '') +
        `<text x="${cx.toFixed(1)}" y="${height - padB + 15}" text-anchor="middle" font-size="8.5" fill="#334155">${escXml(b.label)}</text>`
      );
    })
    .join('');

  return `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}" style="font-family:Calibri,Arial,sans-serif;background:#FFFFFF;">
    <rect width="${width}" height="${height}" fill="#FFFFFF"/>
    <text x="${padL}" y="17" font-size="11" font-weight="700" fill="#1E3A24">Progress 8 Distribution (Mock Estimate)</text>
    <rect x="${width - 285}" y="8" width="11" height="8" fill="${SLT_PALETTE.snapA}" rx="1.5"/>
    <text x="${width - 270}" y="16" font-size="9.5" fill="#334155">${escXml(truncateLabel(labelA, 18))}</text>
    <rect x="${width - 145}" y="8" width="11" height="8" fill="${SLT_PALETTE.snapB}" rx="1.5"/>
    <text x="${width - 130}" y="16" font-size="9.5" fill="#334155">${escXml(truncateLabel(labelB, 18))}</text>
    ${yGrid}${bars}
    <text x="${padL + plotW / 2}" y="${height - 8}" text-anchor="middle" font-size="9.5" fill="#475569">Estimated Progress 8 Band (Students per Bin)</text>
  </svg>`;
}

/**
 * Rasterise an SVG string to a high-resolution PNG data URL in the browser (for PPTX embedding).
 * Gracefully returns null in headless Node/Vitest environments where Canvas/Image is absent.
 */
export async function svgStringToPngDataUrl(svgString: string, scale = 2): Promise<string | null> {
  if (!svgString || typeof document === 'undefined' || typeof Image === 'undefined') {
    return null;
  }
  const wMatch = svgString.match(/width="(\d+(?:\.\d+)?)"/);
  const hMatch = svgString.match(/height="(\d+(?:\.\d+)?)"/);
  const width = wMatch ? Number(wMatch[1]) : 720;
  const height = hMatch ? Number(hMatch[1]) : 360;

  return new Promise(resolve => {
    try {
      const blob = new Blob([svgString], { type: 'image/svg+xml;charset=utf-8' });
      const url = URL.createObjectURL(blob);
      const img = new Image();
      img.onload = () => {
        try {
          const canvas = document.createElement('canvas');
          canvas.width = Math.round(width * scale);
          canvas.height = Math.round(height * scale);
          const ctx = canvas.getContext('2d');
          if (!ctx) {
            URL.revokeObjectURL(url);
            resolve(null);
            return;
          }
          ctx.fillStyle = '#FFFFFF';
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          ctx.scale(scale, scale);
          ctx.drawImage(img, 0, 0, width, height);
          const dataUrl = canvas.toDataURL('image/png');
          URL.revokeObjectURL(url);
          resolve(dataUrl);
        } catch {
          URL.revokeObjectURL(url);
          resolve(null);
        }
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        resolve(null);
      };
      img.src = url;
    } catch {
      resolve(null);
    }
  });
}
