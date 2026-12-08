/**
 * Comprehensive, In-Depth SLT PDF Report Generator ("SLT Report").
 * Uses crisp vector SVG charts and valid print-styled HTML via synchronous window.print()
 * (matching HoD's proven browser-only print pipeline — zero network calls, zero window.open).
 * Significantly deeper than the executive PowerPoint deck, with user-selectable sections,
 * plain-English analytical commentary, full multi-page tables, transition matrices, and audit tables.
 */

import {
  buildActiveFiltersDescription,
  formatStudentDisplay,
  formatSuppressedLabel
} from './analysis';
import {
  buildAttendanceScatterSvgString,
  buildHeatmapSvgString,
  buildKs2ScatterSvgString,
  buildP8HistogramSvgString,
  buildResidualsSvgString,
  buildSubjectBarSvgString
} from './charts';
import {
  DEFAULT_SLT_PDF_SELECTION,
  GroupGapRow,
  MatchedStudentComparison,
  SltAnalysisResult,
  SltFilters,
  SltPdfReportSelection,
  SltSettings,
  TransitionMatrix
} from './types';

function esc(s: unknown): string {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fmt(v: number | null, dec = 2, signed = false): string {
  if (v === null || !Number.isFinite(v)) return '—';
  return `${signed && v > 0 ? '+' : ''}${v.toFixed(dec)}`;
}

function fmtPct(v: number | null): string {
  if (v === null || !Number.isFinite(v)) return '—';
  return `${v.toFixed(1)}%`;
}

function fmtPp(v: number | null): string {
  if (v === null || !Number.isFinite(v)) return '—';
  return `${v > 0 ? '+' : ''}${v.toFixed(1)} pp`;
}

function ragClass(val: number | null, neutralBand = 0.05, inverse = false): string {
  if (val === null || !Number.isFinite(val)) return '';
  if (Math.abs(val) <= neutralBand) return 'slt-rag-amber';
  const good = inverse ? val < 0 : val > 0;
  return good ? 'slt-rag-green' : 'slt-rag-red';
}

function renderTransitionMatrixHtml(matrix: TransitionMatrix, labelA: string, labelB: string): string {
  let movedUp = 0;
  let stayed = 0;
  let movedDown = 0;
  matrix.cells.forEach((row, r) =>
    row.forEach((cell, c) => {
      if (c > r) movedUp += cell.length;
      else if (c < r) movedDown += cell.length;
      else stayed += cell.length;
    })
  );
  const pctUp = matrix.total > 0 ? ((movedUp / matrix.total) * 100).toFixed(1) : '0.0';
  const pctStay = matrix.total > 0 ? ((stayed / matrix.total) * 100).toFixed(1) : '0.0';
  const pctDown = matrix.total > 0 ? ((movedDown / matrix.total) * 100).toFixed(1) : '0.0';

  const headerCells = matrix.bands.map(b => `<th class="slt-ctr">${esc(b)}</th>`).join('');
  const bodyRows = matrix.bands
    .map((rLabel, rIdx) => {
      const cells = matrix.bands
        .map((_, cIdx) => {
          const count = matrix.cells[rIdx][cIdx].length;
          if (count === 0) return '<td class="slt-ctr slt-muted">·</td>';
          const cls = cIdx > rIdx ? 'slt-rag-green' : cIdx < rIdx ? 'slt-rag-red' : 'slt-rag-amber';
          return `<td class="slt-ctr ${cls}">${count}</td>`;
        })
        .join('');
      return `<tr><td><strong>${esc(rLabel)}</strong></td>${cells}<td class="slt-num"><strong>${matrix.rowTotals[rIdx]}</strong></td></tr>`;
    })
    .join('');

  const totalCells = matrix.colTotals.map(t => `<td class="slt-ctr"><strong>${t}</strong></td>`).join('');

  return `
    <h3>${esc(matrix.title)}</h3>
    <p class="slt-muted">Rows = ${esc(labelA)} (starting band); Columns = ${esc(labelB)} (latest band). Out of ${matrix.total} matched students: <strong>${movedUp} (${pctUp}%)</strong> moved up (green), <strong>${stayed} (${pctStay}%)</strong> stayed in band (amber), and <strong>${movedDown} (${pctDown}%)</strong> moved down (red).</p>
    <table class="slt-pdf-table slt-pdf-compact">
      <thead><tr><th>A \\ B</th>${headerCells}<th class="slt-num">Total</th></tr></thead>
      <tbody>
        ${bodyRows}
        <tr><td><strong>Total</strong></td>${totalCells}<td class="slt-num"><strong>${matrix.total}</strong></td></tr>
      </tbody>
    </table>
  `;
}

function renderStudentDetailTableHtml(
  title: string,
  rows: MatchedStudentComparison[],
  detailHeading: string,
  getDetail: (p: MatchedStudentComparison) => string,
  anonymise: boolean
): string {
  if (rows.length === 0) {
    return `<h3>${esc(title)} (0 students)</h3><p class="slt-muted">No matched students fall into this group under the active filters.</p>`;
  }
  const body = rows
    .map(p => {
      const groups = [
        p.b.disadvantaged === 'Yes' ? 'Disadv' : null,
        p.b.senCode !== 'N' ? p.b.senStatus : null,
        p.b.priorAttainmentBand
      ]
        .filter(Boolean)
        .join(' · ');
      return `<tr>
        <td><strong>${esc(formatStudentDisplay(p.b, anonymise))}</strong></td>
        <td>${esc(p.b.tutorGroup || '—')}</td>
        <td>${esc(groups || '—')}</td>
        <td class="slt-num">${fmtPct(p.b.attendance)}</td>
        <td class="slt-num">${fmt(p.a.attainment8, 1)} → <strong>${fmt(p.b.attainment8, 1)}</strong></td>
        <td class="slt-num ${ragClass(p.a8Delta, 0.5)}">${fmt(p.a8Delta, 1, true)}</td>
        <td>${esc(getDetail(p))}</td>
      </tr>`;
    })
    .join('');

  return `
    <h3>${esc(title)} (${rows.length} student${rows.length === 1 ? '' : 's'})</h3>
    <table class="slt-pdf-table slt-pdf-compact">
      <thead>
        <tr>
          <th>${anonymise ? 'Admission No.' : 'Student'}</th>
          <th>Tutor</th>
          <th>Context</th>
          <th class="slt-num">Att. %</th>
          <th class="slt-num">A8 (A→B)</th>
          <th class="slt-num">A8 Δ</th>
          <th>${esc(detailHeading)}</th>
        </tr>
      </thead>
      <tbody>${body}</tbody>
    </table>
  `;
}

export interface BuildSltPdfHtmlOptions {
  analysis: SltAnalysisResult;
  filters: SltFilters;
  settings: SltSettings;
  anonymise: boolean;
  selection?: Partial<SltPdfReportSelection>;
  includeBorderlineNames?: boolean;
  ukDateToday?: string;
}

export function buildSltPdfReportHtml({
  analysis,
  filters,
  settings,
  anonymise,
  selection: selectionOverride,
  includeBorderlineNames,
  ukDateToday = new Date().toLocaleDateString('en-GB', { day: 'numeric', month: 'long', year: 'numeric' })
}: BuildSltPdfHtmlOptions): string {
  const sel: SltPdfReportSelection = {
    ...DEFAULT_SLT_PDF_SELECTION,
    ...selectionOverride,
    includeStudentLists:
      selectionOverride?.includeStudentLists !== undefined
        ? selectionOverride.includeStudentLists
        : Boolean(includeBorderlineNames)
  };

  const activeFilters = buildActiveFiltersDescription(filters, analysis.hasEalData);
  const suppText = formatSuppressedLabel(settings.suppressionThreshold);

  const a8Kpi = analysis.kpis.find(k => k.key === 'a8');
  const p8Kpi = analysis.kpis.find(k => k.key === 'p8');
  const em4Kpi = analysis.kpis.find(k => k.key === 'em4');
  const em5Kpi = analysis.kpis.find(k => k.key === 'em5');
  const attKpi = analysis.kpis.find(k => k.key === 'attendance');
  const uxKpi = analysis.kpis.find(k => k.key === 'uxPct');

  // Dynamic numbered sections list (only sections the user ticked!)
  const tocItems: string[] = [];
  let sectionNum = 0;
  const nextNum = (title: string): string => {
    sectionNum += 1;
    const numbered = `${sectionNum}. ${title}`;
    tocItems.push(numbered);
    return numbered;
  };

  // Pre-compute section HTML blocks so the dynamic Contents list on Cover matches exact numbers
  const sectionsHtml: string[] = [];

  // ── SECTION: Executive Summary & KPIs ──
  if (sel.executiveSummary) {
    const heading = nextNum('Executive Summary, Headline KPIs & AP/Connect Sensitivity');
    const kpiRows = analysis.kpis
      .map(k => {
        const fv = (v: number | null) =>
          v === null ? '—' : k.format === 'int' ? String(Math.round(v)) : k.format === 'pct1' ? `${v.toFixed(1)}%` : fmt(v, 2, k.format === 'signed2');
        const fd =
          k.delta === null
            ? '—'
            : k.format === 'pct1'
              ? fmtPp(k.delta)
              : k.format === 'int'
                ? `${k.delta > 0 ? '+' : ''}${Math.round(k.delta)}`
                : fmt(k.delta, 2, true);
        const cls = k.rag === 'green' ? 'slt-rag-green' : k.rag === 'red' ? 'slt-rag-red' : k.rag === 'amber' ? 'slt-rag-amber' : '';
        return `<tr>
          <td><strong>${esc(k.label)}</strong></td>
          <td class="slt-num">${fv(k.valueA)}</td>
          <td class="slt-num"><strong>${fv(k.valueB)}</strong></td>
          <td class="slt-num ${cls}">${esc(fd)}</td>
          <td class="slt-muted">${esc(k.subtext || '')}</td>
        </tr>`;
      })
      .join('');

    const a8Dir = a8Kpi?.delta !== null && a8Kpi?.delta !== undefined
      ? a8Kpi.delta > 0.25 ? `rose by ${fmt(a8Kpi.delta, 2, true)} points` : a8Kpi.delta < -0.25 ? `fell by ${fmt(a8Kpi.delta, 2, true)} points` : `remained broadly stable (${fmt(a8Kpi.delta, 2, true)})`
      : 'could not be compared';
    const em4Dir = em4Kpi?.delta !== null && em4Kpi?.delta !== undefined ? fmtPp(em4Kpi.delta) : '—';
    const em5Dir = em5Kpi?.delta !== null && em5Kpi?.delta !== undefined ? fmtPp(em5Kpi.delta) : '—';
    const topPos = analysis.keyMessages.positives[0];
    const topNeg = analysis.keyMessages.negatives[0];

    const ap = analysis.apImpact;
    const apBlock = ap.apCountB > 0
      ? `<h3>AP / Connect Sensitivity Analysis (${ap.apCountB} students in ${esc(analysis.snapshotBLabel)})</h3>
         <table class="slt-pdf-table slt-pdf-compact">
           <thead><tr><th>Measure</th><th class="slt-num">Whole Cohort (incl. AP/Connect)</th><th class="slt-num">Mainstream Only (excl. AP/Connect)</th><th class="slt-num">Impact of Excluding AP/Connect</th></tr></thead>
           <tbody>
             <tr><td><strong>Attainment 8</strong></td><td class="slt-num">${fmt(ap.a8AllB, 2)}</td><td class="slt-num">${fmt(ap.a8ExclApB, 2)}</td><td class="slt-num">${fmt(ap.a8Diff, 2, true)}</td></tr>
             <tr><td><strong>Progress 8 (est.)</strong></td><td class="slt-num">${fmt(ap.p8AllB, 2, true)}</td><td class="slt-num">${fmt(ap.p8ExclApB, 2, true)}</td><td class="slt-num">${fmt(ap.p8Diff, 2, true)}</td></tr>
             <tr><td><strong>English &amp; Maths 4+</strong></td><td class="slt-num">${fmtPct(ap.em4AllB)}</td><td class="slt-num">${fmtPct(ap.em4ExclApB)}</td><td class="slt-num">${fmtPp(ap.em4Diff)}</td></tr>
             <tr><td><strong>English &amp; Maths 5+</strong></td><td class="slt-num">${fmtPct(ap.em5AllB)}</td><td class="slt-num">${fmtPct(ap.em5ExclApB)}</td><td class="slt-num">${fmtPp(ap.em5Diff)}</td></tr>
             <tr><td><strong>Average Attendance</strong></td><td class="slt-num">${fmtPct(ap.attAllB)}</td><td class="slt-num">${fmtPct(ap.attExclApB)}</td><td class="slt-num">${fmtPp(ap.attDiff)}</td></tr>
           </tbody>
         </table>`
      : '';

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-narrative">
          <p><strong>Headline Picture:</strong> Between <strong>${esc(analysis.snapshotALabel)}</strong> and <strong>${esc(analysis.snapshotBLabel)}</strong> (${analysis.studentsB.length} students in the active view), whole-school Attainment 8 ${esc(a8Dir)} to <strong>${fmt(a8Kpi?.valueB ?? null, 2)}</strong>. Estimated Progress 8 stands at <strong>${fmt(p8Kpi?.valueB ?? null, 2, true)}</strong> (${fmt(p8Kpi?.delta ?? null, 2, true)} change across ${analysis.p8CountB} students with KS2 prior attainment; ${analysis.noKs2ExcludedCountB} excluded due to missing KS2).</p>
          <p><strong>Core Thresholds &amp; Attendance:</strong> English &amp; Maths 4+ is <strong>${fmtPct(em4Kpi?.valueB ?? null)}</strong> (${esc(em4Dir)}) and English &amp; Maths 5+ is <strong>${fmtPct(em5Kpi?.valueB ?? null)}</strong> (${esc(em5Dir)}). Average cohort attendance is <strong>${fmtPct(attKpi?.valueB ?? null)}</strong>, while <strong>${fmtPct(uxKpi?.valueB ?? null)}</strong> of students recorded at least one U (ungraded) or X (absent) entry.</p>
          <p><strong>Headline Signal:</strong> ${topPos ? `Strongest positive movement: <em>${esc(topPos.headline)}</em> (${esc(topPos.detail)}).` : 'No major positive outlier detected.'} ${topNeg ? `Primary area for leadership scrutiny: <em>${esc(topNeg.headline)}</em> (${esc(topNeg.detail)}).` : ''}</p>
        </div>

        <table class="slt-pdf-table">
          <thead><tr><th>Measure</th><th class="slt-num">${esc(analysis.snapshotALabel)}</th><th class="slt-num">${esc(analysis.snapshotBLabel)}</th><th class="slt-num">Change</th><th>Notes</th></tr></thead>
          <tbody>${kpiRows}</tbody>
        </table>

        ${apBlock}

        <div class="slt-pdf-two-col">
          <div class="slt-pdf-panel slt-pdf-panel-green">
            <h3>Top 5 Positive Shifts</h3>
            <ul>${analysis.keyMessages.positives.map(m => `<li><strong>${esc(m.headline)}</strong> — ${esc(m.detail)}</li>`).join('') || '<li>No notable positive shifts detected under active filters.</li>'}</ul>
          </div>
          <div class="slt-pdf-panel slt-pdf-panel-red">
            <h3>Top 5 Areas of Concern</h3>
            <ul>${analysis.keyMessages.negatives.map(m => `<li><strong>${esc(m.headline)}</strong> — ${esc(m.detail)}</li>`).join('') || '<li>No notable negative shifts detected under active filters.</li>'}</ul>
          </div>
        </div>
      </section>
    `);
  }

  // ── SECTION: Full Subject Performance Breakdown ──
  if (sel.subjectAnalysis) {
    const heading = nextNum('Full Subject Performance Breakdown (All Subjects)');
    const sortedSubs = [...analysis.subjects].sort((a, b) => (b.b.avgPoints ?? -99) - (a.b.avgPoints ?? -99));
    const comparable = sortedSubs.filter(s => !s.noComparisonAvailable && s.avgPointsDelta !== null && s.b.validCount >= settings.suppressionThreshold);
    const risers = [...comparable].sort((a, b) => (b.avgPointsDelta ?? 0) - (a.avgPointsDelta ?? 0)).slice(0, 3);
    const fallers = [...comparable].sort((a, b) => (a.avgPointsDelta ?? 0) - (b.avgPointsDelta ?? 0)).slice(0, 3);
    const highUx = [...sortedSubs].filter(s => ((s.b.pctU ?? 0) + (s.b.pctX ?? 0)) >= 10).sort((a, b) => ((b.b.pctU ?? 0) + (b.b.pctX ?? 0)) - ((a.b.pctU ?? 0) + (a.b.pctX ?? 0))).slice(0, 4);

    const subjectRows = sortedSubs
      .map(r => `<tr>
        <td><strong>${esc(r.subject)}</strong>${r.noComparisonAvailable ? ` <span class="slt-muted">(${r.inB ? 'B only' : 'A only'})</span>` : ''}${r.isDoubleAward ? `<div class="slt-muted">Double award · 4-4+: ${fmtPct(r.b.pct44Plus)}</div>` : ''}</td>
        <td class="slt-num">${r.a.entries}/${r.b.entries}</td>
        <td class="slt-num">${fmt(r.a.avgPoints)}</td>
        <td class="slt-num"><strong>${fmt(r.b.avgPoints)}</strong></td>
        <td class="slt-num ${ragClass(r.avgPointsDelta, 0.05)}">${fmt(r.avgPointsDelta, 2, true)}</td>
        <td class="slt-num">${fmtPct(r.b.pct4Plus)}<div class="slt-muted">${fmtPp(r.pct4PlusDelta)}</div></td>
        <td class="slt-num">${fmtPct(r.b.pct5Plus)}<div class="slt-muted">${fmtPp(r.pct5PlusDelta)}</div></td>
        <td class="slt-num">${fmtPct(r.b.pct7Plus)}<div class="slt-muted">${fmtPp(r.pct7PlusDelta)}</div></td>
        <td class="slt-num">${r.b.uCount} (${fmtPct(r.b.pctU)})</td>
        <td class="slt-num">${r.b.xCount} (${fmtPct(r.b.pctX)})</td>
        <td class="slt-num ${ragClass(r.b.avgResidual, 0.15)}">${fmt(r.b.avgResidual, 2, true)}</td>
        <td class="slt-num ${r.residualFlagged ? 'slt-rag-amber' : ''}">${fmt(r.residualDelta, 2, true)}${r.residualFlagged ? ' ★' : ''}</td>
      </tr>`)
      .join('');

    const barSvg = sel.includeCharts ? buildSubjectBarSvgString(analysis.subjects, analysis.snapshotALabel, analysis.snapshotBLabel) : '';

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-narrative">
          <p><strong>Full Curriculum Coverage:</strong> This table includes all <strong>${analysis.subjects.length}</strong> parsed subjects (unlike the PowerPoint summary which displays only top headlines). Combined Science double award reports % 4+ using the higher grade alongside % 4-4+ (both grades ≥ 4).</p>
          <p><strong>Largest Grade Gains:</strong> ${risers.length > 0 ? risers.map(s => `<strong>${esc(s.subject)}</strong> (${fmt(s.a.avgPoints)} → ${fmt(s.b.avgPoints)}, ${fmt(s.avgPointsDelta, 2, true)})`).join('; ') : 'None'}.<br/>
          <strong>Largest Grade Declines:</strong> ${fallers.length > 0 ? fallers.map(s => `<strong>${esc(s.subject)}</strong> (${fmt(s.a.avgPoints)} → ${fmt(s.b.avgPoints)}, ${fmt(s.avgPointsDelta, 2, true)})`).join('; ') : 'None'}.</p>
          ${highUx.length > 0 ? `<p><strong>High U/X Watchlist (≥10% combined U+X):</strong> ${highUx.map(s => `${esc(s.subject)} (${fmtPct(s.b.pctU)} U, ${fmtPct(s.b.pctX)} X)`).join(' · ')}.</p>` : ''}
        </div>
        <table class="slt-pdf-table slt-pdf-compact">
          <thead>
            <tr>
              <th>Subject</th>
              <th class="slt-num">Ent A/B</th>
              <th class="slt-num">Avg A</th>
              <th class="slt-num">Avg B</th>
              <th class="slt-num">Δ Grade</th>
              <th class="slt-num">% 4+ (Δ)</th>
              <th class="slt-num">% 5+ (Δ)</th>
              <th class="slt-num">% 7+ (Δ)</th>
              <th class="slt-num">U n (%)</th>
              <th class="slt-num">X n (%)</th>
              <th class="slt-num">Res B</th>
              <th class="slt-num">Δ Res</th>
            </tr>
          </thead>
          <tbody>${subjectRows}</tbody>
        </table>
        ${barSvg ? `<div class="slt-pdf-chart-wrap">${barSvg}</div>` : ''}
      </section>
    `);
  }

  // ── SECTION: Subject Residuals & Cross-Group Residual Matrix ──
  if (sel.subjectResiduals) {
    const heading = nextNum('Subject Residuals & Cross-Group Residual Matrix');
    const flagged = analysis.subjects.filter(s => s.residualFlagged);
    const residualsSvg = sel.includeCharts
      ? buildResidualsSvgString(analysis.subjects, analysis.snapshotALabel, analysis.snapshotBLabel)
      : '';

    const displayGroups = analysis.heatmapGroups.slice(0, 8);
    const resMatrixRows = [...analysis.subjects]
      .sort((a, b) => (b.b.avgResidual ?? -99) - (a.b.avgResidual ?? -99))
      .map(row => {
        const groupCells = displayGroups
          .map(g => {
            const cell = row.groupResidualsB[g.key];
            if (!cell || cell.suppressed) return `<td class="slt-ctr slt-muted">&lt;${settings.suppressionThreshold}</td>`;
            const cls = cell.value === null ? '' : cell.value >= 0.3 ? 'slt-rag-green' : cell.value <= -0.3 ? 'slt-rag-red' : '';
            return `<td class="slt-num ${cls}">${fmt(cell.value, 2, true)}</td>`;
          })
          .join('');
        return `<tr>
          <td><strong>${row.residualFlagged ? '★ ' : ''}${esc(row.subject)}</strong></td>
          <td class="slt-num">${fmt(row.a.avgResidual, 2, true)}</td>
          <td class="slt-num ${ragClass(row.b.avgResidual, 0.15)}">${fmt(row.b.avgResidual, 2, true)}</td>
          <td class="slt-num ${row.residualFlagged ? 'slt-rag-amber' : ''}">${fmt(row.residualDelta, 2, true)}</td>
          ${groupCells}
        </tr>`;
      })
      .join('');

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-narrative">
          <p><strong>How to Read Subject Residuals:</strong> A subject residual compares each student&apos;s grade in a subject against their own mean grade across all their <em>other</em> subjects. A positive score (e.g. +0.40) means students perform better here than in their other subjects; a negative score (e.g. −0.40) means the same students underperform relative to their other subjects. Because each student acts as their own baseline, residuals strip out option intake bias.</p>
          <p><strong>Flagged Movements (|Δ| &gt; ±${settings.residualFlagThreshold.toFixed(2)}):</strong> ${flagged.length > 0 ? flagged.map(s => `<strong>${esc(s.subject)}</strong> (${fmt(s.a.avgResidual, 2, true)} → ${fmt(s.b.avgResidual, 2, true)}, Δ ${fmt(s.residualDelta, 2, true)})`).join(' · ') : 'No subjects exceeded the movement flag threshold between snapshots.'}</p>
        </div>
        ${residualsSvg ? `<div class="slt-pdf-chart-wrap">${residualsSvg}</div>` : ''}
        <h3>Cross-Group Subject Residuals (${esc(analysis.snapshotBLabel)})</h3>
        <p class="slt-muted">Green = ≥ +0.30 residual · Red = ≤ −0.30 residual · &lt;${settings.suppressionThreshold} = ${esc(suppText)}.</p>
        <table class="slt-pdf-table slt-pdf-compact">
          <thead>
            <tr>
              <th>Subject</th>
              <th class="slt-num">All A</th>
              <th class="slt-num">All B</th>
              <th class="slt-num">Δ</th>
              ${displayGroups.map(g => `<th class="slt-num">${esc(g.label)}</th>`).join('')}
            </tr>
          </thead>
          <tbody>${resMatrixRows}</tbody>
        </table>
      </section>
    `);
  }

  // ── SECTION: Comprehensive Equity & Group Gaps ──
  if (sel.groupGaps) {
    const heading = nextNum('Equity & Group Gaps Analysis (All Dimensions & Heatmaps)');
    const closingGaps = analysis.groupGaps.filter(g => g.gapStatus === 'Closing');
    const wideningGaps = analysis.groupGaps.filter(g => g.gapStatus === 'Widening');

    const groupedDims = new Map<string, { label: string; rows: GroupGapRow[] }>();
    for (const row of analysis.groupGaps) {
      if (!groupedDims.has(row.dimension)) groupedDims.set(row.dimension, { label: row.dimensionLabel, rows: [] });
      groupedDims.get(row.dimension)!.rows.push(row);
    }

    const dimTablesHtml = Array.from(groupedDims.values())
      .map(({ label, rows }) => {
        const body = rows
          .map(g => {
            if (g.suppressedB) {
              return `<tr><td><strong>${esc(g.groupLabel)}</strong></td><td class="slt-num">${g.nA}/${g.nB}</td><td colspan="9" class="slt-ctr slt-muted">${esc(suppText)}</td></tr>`;
            }
            const trendCls = g.gapStatus === 'Closing' ? 'slt-rag-green' : g.gapStatus === 'Widening' ? 'slt-rag-red' : g.gapStatus === 'Stable' ? 'slt-rag-amber' : '';
            return `<tr>
              <td><strong>${esc(g.groupLabel)}</strong>${g.isComparator ? ' <span class="slt-muted">(comp.)</span>' : ''}</td>
              <td class="slt-num">${g.nA}/${g.nB}</td>
              <td class="slt-num">${fmt(g.a8A, 1)} → <strong>${fmt(g.a8B, 1)}</strong></td>
              <td class="slt-num">${fmt(g.p8A, 2, true)} → <strong>${fmt(g.p8B, 2, true)}</strong></td>
              <td class="slt-num">${fmtPct(g.em4A)} → ${fmtPct(g.em4B)}</td>
              <td class="slt-num">${fmtPct(g.em5A)} → ${fmtPct(g.em5B)}</td>
              <td class="slt-num">${fmt(g.ebaccApsB, 2)}</td>
              <td class="slt-num">${fmtPct(g.attB)}</td>
              <td class="slt-num">${fmt(g.gapA8_A, 1, true)} → <strong>${fmt(g.gapA8_B, 1, true)}</strong></td>
              <td class="slt-num">${fmt(g.gapP8_B, 2, true)}</td>
              <td class="slt-ctr ${trendCls}">${esc(g.gapStatus)}</td>
            </tr>`;
          })
          .join('');
        return `
          <h3>${esc(label)}</h3>
          <table class="slt-pdf-table slt-pdf-compact">
            <thead>
              <tr>
                <th>Group</th>
                <th class="slt-num">n A/B</th>
                <th class="slt-num">A8 (A→B)</th>
                <th class="slt-num">P8 (A→B)</th>
                <th class="slt-num">E&amp;M 4+ (A→B)</th>
                <th class="slt-num">E&amp;M 5+ (A→B)</th>
                <th class="slt-num">EBacc APS</th>
                <th class="slt-num">Att %</th>
                <th class="slt-num">A8 Gap (A→B)</th>
                <th class="slt-num">P8 Gap B</th>
                <th class="slt-ctr">Trend</th>
              </tr>
            </thead>
            <tbody>${body}</tbody>
          </table>
        `;
      })
      .join('');

    const heatmapResidualSvg = sel.includeCharts
      ? buildHeatmapSvgString(analysis.subjects.map(s => s.subject), analysis.heatmapGroups, analysis.heatmapCells, 'residual')
      : '';
    const heatmapGradeSvg = sel.includeCharts
      ? buildHeatmapSvgString(analysis.subjects.map(s => s.subject), analysis.heatmapGroups, analysis.heatmapCells, 'avgGrade')
      : '';

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-narrative">
          <p><strong>Equity Gap Overview:</strong> Gaps measure each focal group minus its comparator (negative = trailing comparator). A gap is marked <strong>Closing</strong> when its absolute distance from zero shrinks by at least 0.25 A8 points, and <strong>Widening</strong> when it expands by at least 0.25.</p>
          <p><strong>Closing Gaps (${closingGaps.length}):</strong> ${closingGaps.length > 0 ? closingGaps.map(g => `${esc(g.groupLabel)} vs ${esc(g.comparatorLabel)} (${fmt(g.gapA8_A, 1, true)} → ${fmt(g.gapA8_B, 1, true)})`).join('; ') : 'None'}.<br/>
          <strong>Widening Gaps (${wideningGaps.length}):</strong> ${wideningGaps.length > 0 ? wideningGaps.map(g => `${esc(g.groupLabel)} vs ${esc(g.comparatorLabel)} (${fmt(g.gapA8_A, 1, true)} → ${fmt(g.gapA8_B, 1, true)})`).join('; ') : 'None'}.</p>
        </div>
        ${dimTablesHtml}
        ${heatmapResidualSvg ? `<h3>Subject × Group Heatmap — Subject Residuals (${esc(analysis.snapshotBLabel)})</h3><div class="slt-pdf-chart-wrap">${heatmapResidualSvg}</div>` : ''}
        ${heatmapGradeSvg ? `<h3>Subject × Group Heatmap — Average Grades (${esc(analysis.snapshotBLabel)})</h3><div class="slt-pdf-chart-wrap">${heatmapGradeSvg}</div>` : ''}
      </section>
    `);
  }

  // ── SECTION: Progress, Prior Attainment & Distribution ──
  if (sel.progressPrior) {
    const heading = nextNum('Progress, Prior Attainment (KS2) & P8 Distribution');
    const ks2Svg = sel.includeCharts ? buildKs2ScatterSvgString(analysis.ks2ScatterB) : '';
    const histSvg = sel.includeCharts
      ? buildP8HistogramSvgString(analysis.p8Histogram, analysis.snapshotALabel, analysis.snapshotBLabel)
      : '';

    const priorRows = analysis.p8ByPriorAndGroup
      .map(row => {
        const cell = (c: { n: number; p8B: number | null; suppressed: boolean }) =>
          c.suppressed ? `<span class="slt-muted">${esc(suppText)}</span>` : `<strong>${fmt(c.p8B, 2, true)}</strong> <span class="slt-muted">(n=${c.n})</span>`;
        return `<tr>
          <td><strong>${esc(row.band)} KS2</strong></td>
          <td class="slt-num">${row.all.n}</td>
          <td class="slt-num">${fmt(row.all.p8A, 2, true)}</td>
          <td class="slt-num ${row.all.suppressed ? '' : ragClass(row.all.p8B, 0.05)}">${row.all.suppressed ? esc(suppText) : fmt(row.all.p8B, 2, true)}</td>
          <td class="slt-num">${cell(row.disadvantaged)}</td>
          <td class="slt-num">${cell(row.nonDisadvantaged)}</td>
          <td class="slt-num">${cell(row.sen)}</td>
          <td class="slt-num">${cell(row.male)}</td>
          <td class="slt-num">${cell(row.female)}</td>
        </tr>`;
      })
      .join('');

    const totalP8A = analysis.p8Histogram.reduce((s, b) => s + b.countA, 0);
    const totalP8B = analysis.p8Histogram.reduce((s, b) => s + b.countB, 0);
    const binRows = analysis.p8Histogram
      .map(b => {
        const pA = totalP8A > 0 ? (b.countA / totalP8A) * 100 : null;
        const pB = totalP8B > 0 ? (b.countB / totalP8B) * 100 : null;
        const diff = b.countB - b.countA;
        return `<tr>
          <td><strong>${esc(b.label)}</strong></td>
          <td class="slt-num">${b.countA} (${fmtPct(pA)})</td>
          <td class="slt-num"><strong>${b.countB} (${fmtPct(pB)})</strong></td>
          <td class="slt-num">${diff > 0 ? `+${diff}` : String(diff)}</td>
        </tr>`;
      })
      .join('');

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-callout-amber">
          <strong>Estimated Progress 8 Caveat:</strong> All Progress 8 values are internal mock-derived estimates and not validated DfE performance measures. <strong>${analysis.p8CountB}</strong> students in ${esc(analysis.snapshotBLabel)} have KS2 prior attainment; <strong>${analysis.noKs2ExcludedCountB}</strong> students without KS2 data (${analysis.noKs2ExcludedCountA} in ${esc(analysis.snapshotALabel)}) are excluded from P8 calculations.
        </div>
        <h3>Estimated Progress 8 by Prior Attainment Band × Demographic Group (${esc(analysis.snapshotBLabel)})</h3>
        <table class="slt-pdf-table slt-pdf-compact">
          <thead>
            <tr>
              <th>Prior KS2 Band</th>
              <th class="slt-num">n (B)</th>
              <th class="slt-num">P8 (A)</th>
              <th class="slt-num">P8 (B)</th>
              <th class="slt-num">Disadvantaged</th>
              <th class="slt-num">Non-Disadv.</th>
              <th class="slt-num">All SEN</th>
              <th class="slt-num">Male</th>
              <th class="slt-num">Female</th>
            </tr>
          </thead>
          <tbody>${priorRows}</tbody>
        </table>
        ${ks2Svg ? `<div class="slt-pdf-chart-wrap">${ks2Svg}</div>` : ''}
        ${histSvg ? `<div class="slt-pdf-chart-wrap">${histSvg}</div>` : ''}
        <h3>Progress 8 Distribution Breakdown by Band</h3>
        <table class="slt-pdf-table slt-pdf-compact">
          <thead><tr><th>Estimated P8 Band</th><th class="slt-num">${esc(analysis.snapshotALabel)} n (%)</th><th class="slt-num">${esc(analysis.snapshotBLabel)} n (%)</th><th class="slt-num">Count Shift</th></tr></thead>
          <tbody>${binRows}</tbody>
        </table>
      </section>
    `);
  }

  // ── SECTION: Student Movement & Transition Matrices ──
  if (sel.studentMovement) {
    const heading = nextNum('Student Movement & Transition Matrices (Matched Cohort)');
    const topMoversHtml = sel.includeStudentLists
      ? renderStudentDetailTableHtml(
          'Top 15 Biggest Improvers (Attainment 8 Gain)',
          analysis.biggestImproversByA8.slice(0, 15),
          'Subject Movement',
          p => `+${p.subjectsImproved} improved · ${p.subjectsMaintained} maintained · ${p.subjectsDropped} dropped`,
          anonymise
        ) +
        renderStudentDetailTableHtml(
          'Top 15 Biggest Decliners (Attainment 8 Drop)',
          analysis.biggestDeclinersByA8.slice(0, 15),
          'Subject Movement',
          p => `${p.subjectsDropped} dropped · +${p.subjectsImproved} improved`,
          anonymise
        )
      : '<p class="slt-muted">Individual top improver/decliner student tables are omitted (counts-only mode). Tick &quot;Include individual student lists&quot; in the PDF export options to append named/anonymised mover lists.</p>';

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        ${renderTransitionMatrixHtml(analysis.a8TransitionMatrix, analysis.snapshotALabel, analysis.snapshotBLabel)}
        ${renderTransitionMatrixHtml(analysis.emTransitionMatrix, analysis.snapshotALabel, analysis.snapshotBLabel)}
        ${topMoversHtml}
      </section>
    `);
  }

  // ── SECTION: Borderline Intervention Cohorts ──
  if (sel.borderlines) {
    const heading = nextNum('Borderline Cohorts & Potential Headline Lift');
    const bl = analysis.borderlineLists;
    const cohortN = Math.max(1, analysis.studentsB.length);
    const lift = (n: number) => `+${((n / cohortN) * 100).toFixed(1)} pp`;

    const detailTables = sel.includeStudentLists
      ? [
          renderStudentDetailTableHtml('E&M 4+ — One Grade Away', bl.em4OneAway, 'Borderline Detail', p => p.oneAwayEm4Reason, anonymise),
          renderStudentDetailTableHtml('E&M 5+ — One Grade Away', bl.em5OneAway, 'Borderline Detail', p => p.oneAwayEm5Reason, anonymise),
          renderStudentDetailTableHtml('EBacc 9–4 — One Subject Away', bl.ebacc4OneAway, 'Missing Pillar', p => p.oneAwayEbacc4Reason, anonymise),
          renderStudentDetailTableHtml('Multiple U / X Grades (2+ Entries)', bl.multipleUX, 'U / X Breakdown', p => p.multipleUXDetail, anonymise)
        ].join('')
      : '<p class="slt-muted">Individual student names are excluded (counts-only governance mode). Tick &quot;Include individual student lists&quot; before exporting to include named or Admission Number action lists.</p>';

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-narrative">
          <p><strong>High-Leverage Intervention Opportunity:</strong> Converting all <strong>${bl.em4OneAway.length}</strong> students sitting one grade below E&amp;M 4+ would lift whole-school E&amp;M 4+ by <strong>${lift(bl.em4OneAway.length)}</strong>. Converting the <strong>${bl.em5OneAway.length}</strong> students one grade below E&amp;M 5+ would add <strong>${lift(bl.em5OneAway.length)}</strong>, and converting the <strong>${bl.ebacc4OneAway.length}</strong> students one pillar short of EBacc 9–4 would raise EBacc 9–4 by <strong>${lift(bl.ebacc4OneAway.length)}</strong>.</p>
        </div>
        <table class="slt-pdf-table">
          <thead><tr><th>Borderline Cohort</th><th class="slt-num">Students</th><th class="slt-num">% of Cohort</th><th>Potential Headline Impact / Focus</th></tr></thead>
          <tbody>
            <tr><td><strong>E&amp;M 4+ — One grade away</strong></td><td class="slt-num"><strong>${bl.em4OneAway.length}</strong></td><td class="slt-num">${((bl.em4OneAway.length / cohortN) * 100).toFixed(1)}%</td><td>Converting all raises E&amp;M 4+ by ${lift(bl.em4OneAway.length)}</td></tr>
            <tr><td><strong>E&amp;M 5+ — One grade away</strong></td><td class="slt-num"><strong>${bl.em5OneAway.length}</strong></td><td class="slt-num">${((bl.em5OneAway.length / cohortN) * 100).toFixed(1)}%</td><td>Converting all raises E&amp;M 5+ by ${lift(bl.em5OneAway.length)}</td></tr>
            <tr><td><strong>EBacc 9–4 — One subject away</strong></td><td class="slt-num"><strong>${bl.ebacc4OneAway.length}</strong></td><td class="slt-num">${((bl.ebacc4OneAway.length / cohortN) * 100).toFixed(1)}%</td><td>Converting all raises EBacc 9–4 by ${lift(bl.ebacc4OneAway.length)}</td></tr>
            <tr><td><strong>Multiple U / X grades (2+ entries)</strong></td><td class="slt-num ${bl.multipleUX.length > 0 ? 'slt-rag-red' : 'slt-rag-green'}"><strong>${bl.multipleUX.length}</strong></td><td class="slt-num">${((bl.multipleUX.length / cohortN) * 100).toFixed(1)}%</td><td>Urgent audit to separate non-attendance (X) from tiering/access gaps (U)</td></tr>
          </tbody>
        </table>
        ${detailTables}
      </section>
    `);
  }

  // ── SECTION: Attendance, Attainment & Persistent Absence ──
  if (sel.attendance) {
    const heading = nextNum('Attendance, Attainment & Persistent Absence Deep Dive');
    const pa = analysis.paOverlap;
    const highAtt = analysis.attendanceBands.find(b => b.band === '≥ 96%');
    const lowAtt = analysis.attendanceBands.find(b => b.band === '< 90%');
    const attGradient =
      highAtt && !highAtt.suppressedB && lowAtt && !lowAtt.suppressedB && highAtt.a8B !== null && lowAtt.a8B !== null
        ? (highAtt.a8B - lowAtt.a8B).toFixed(1)
        : null;

    const attRows = analysis.attendanceBands
      .map(b =>
        b.suppressedB
          ? `<tr><td><strong>${esc(b.band)}</strong></td><td class="slt-num">${b.nA}/${b.nB}</td><td colspan="6" class="slt-ctr slt-muted">${esc(suppText)}</td></tr>`
          : `<tr>
              <td><strong>${esc(b.band)}</strong></td>
              <td class="slt-num">${b.nA}/${b.nB}</td>
              <td class="slt-num">${fmt(b.a8A, 1)} → <strong>${fmt(b.a8B, 1)}</strong></td>
              <td class="slt-num ${ragClass(b.a8Delta, 0.25)}">${fmt(b.a8Delta, 1, true)}</td>
              <td class="slt-num">${fmt(b.p8A, 2, true)} → <strong>${fmt(b.p8B, 2, true)}</strong></td>
              <td class="slt-num ${ragClass(b.p8Delta, 0.03)}">${fmt(b.p8Delta, 2, true)}</td>
              <td class="slt-num">${fmtPct(b.em4B)}</td>
              <td class="slt-num">${fmtPct(b.em5B)}</td>
            </tr>`
      )
      .join('');

    const attSvg = sel.includeCharts ? buildAttendanceScatterSvgString(analysis.attendanceScatterB) : '';

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-narrative">
          <p><strong>Attendance-Attainment Gradient:</strong> ${attGradient ? `Students attending ≥96% achieve an average Attainment 8 score <strong>${attGradient} points higher</strong> than persistently absent students (&lt;90%).` : 'Compare band outcomes below to examine the attendance gradient.'} Persistent Absence (&lt;90%) currently affects <strong>${pa.paCountB} students (${fmtPct(pa.paPctB)})</strong>, compared with ${pa.paCountA} (${fmtPct(pa.paPctA)}) in ${esc(analysis.snapshotALabel)} (${fmtPp(pa.paPctDelta)}).</p>
          <p><strong>PA Movement &amp; Vulnerability Overlap:</strong> Among matched students, <strong>${pa.newlyPaIds.length}</strong> newly fell below 90%, <strong>${pa.recoveredFromPaIds.length}</strong> recovered above 90%, and <strong>${pa.persistentPaIds.length}</strong> remained persistently absent across both snapshots. Of current PA students, <strong>${fmtPct(pa.paDisadvantagedPct)}</strong> (${pa.paDisadvantagedCount}) are Disadvantaged, <strong>${fmtPct(pa.paSenPct)}</strong> (${pa.paSenCount}) have SEN, and <strong>${pa.paBothDisadvAndSenCount}</strong> are both Disadvantaged and SEN.</p>
        </div>
        <h3>Outcomes by Attendance Band</h3>
        <table class="slt-pdf-table slt-pdf-compact">
          <thead>
            <tr>
              <th>Attendance Band</th>
              <th class="slt-num">n A/B</th>
              <th class="slt-num">A8 (A→B)</th>
              <th class="slt-num">A8 Δ</th>
              <th class="slt-num">P8 (A→B)</th>
              <th class="slt-num">P8 Δ</th>
              <th class="slt-num">E&amp;M 4+ (B)</th>
              <th class="slt-num">E&amp;M 5+ (B)</th>
            </tr>
          </thead>
          <tbody>${attRows}</tbody>
        </table>
        ${attSvg ? `<div class="slt-pdf-chart-wrap">${attSvg}</div>` : ''}
      </section>
    `);
  }

  // ── SECTION: Tutor Group Breakdown ──
  if (sel.tutorGroups) {
    const heading = nextNum('Tutor Group Comparison');
    const visibleTutors = analysis.tutorGroups.filter(t => !t.suppressed && t.a8B !== null);
    const bestTg = [...visibleTutors].sort((a, b) => (b.a8B ?? 0) - (a.a8B ?? 0))[0];
    const lowestTg = [...visibleTutors].sort((a, b) => (a.a8B ?? 999) - (b.a8B ?? 999))[0];

    const tutorRows = analysis.tutorGroups
      .map(tg =>
        tg.suppressed
          ? `<tr><td><strong>${esc(tg.tutorGroup)}</strong>${tg.isApConnect ? ' (AP/Connect)' : ''}</td><td class="slt-num">${tg.nB}</td><td colspan="9" class="slt-ctr slt-muted">${esc(suppText)}</td></tr>`
          : `<tr>
              <td><strong>${esc(tg.tutorGroup)}</strong>${tg.isApConnect ? ' <span class="slt-muted">(AP/Connect)</span>' : ''}</td>
              <td class="slt-num">${tg.nB}</td>
              <td class="slt-num">${fmt(tg.a8A, 1)} → <strong>${fmt(tg.a8B, 1)}</strong></td>
              <td class="slt-num ${ragClass(tg.a8Delta, 0.25)}">${fmt(tg.a8Delta, 2, true)}</td>
              <td class="slt-num">${fmt(tg.p8B, 2, true)}</td>
              <td class="slt-num">${fmtPct(tg.em4B)} <span class="slt-muted">(${fmtPp(tg.em4Delta)})</span></td>
              <td class="slt-num">${fmtPct(tg.em5B)} <span class="slt-muted">(${fmtPp(tg.em5Delta)})</span></td>
              <td class="slt-num">${fmt(tg.ebaccApsB, 2)}</td>
              <td class="slt-num">${fmtPct(tg.attB)}</td>
              <td class="slt-num">${fmtPct(tg.uxPctB)}</td>
              <td class="slt-muted">${tg.mappingType === 'exact' ? 'Exact' : tg.mappingType === 'matched-baseline' ? 'Matched pupils' : '—'}</td>
            </tr>`
      )
      .join('');

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-narrative">
          <p><strong>Pastoral Overview:</strong> ${bestTg && lowestTg ? `Across unsuppressed tutor groups, <strong>${esc(bestTg.tutorGroup)}</strong> leads on Attainment 8 (${fmt(bestTg.a8B, 1)}, attendance ${fmtPct(bestTg.attB)}) while <strong>${esc(lowestTg.tutorGroup)}</strong> is lowest (${fmt(lowestTg.a8B, 1)}, attendance ${fmtPct(lowestTg.attB)}).` : 'Tutor group averages below reflect Snapshot B membership; where tutor group names changed between years, baseline deltas compare each group&apos;s current matched students against their own Snapshot A performance.'}</p>
        </div>
        <table class="slt-pdf-table slt-pdf-compact">
          <thead>
            <tr>
              <th>Tutor Group</th>
              <th class="slt-num">n</th>
              <th class="slt-num">A8 (A→B)</th>
              <th class="slt-num">A8 Δ</th>
              <th class="slt-num">P8 (B)</th>
              <th class="slt-num">E&amp;M 4+ (Δ)</th>
              <th class="slt-num">E&amp;M 5+ (Δ)</th>
              <th class="slt-num">EBacc APS</th>
              <th class="slt-num">Att %</th>
              <th class="slt-num">U/X %</th>
              <th>Baseline</th>
            </tr>
          </thead>
          <tbody>${tutorRows}</tbody>
        </table>
      </section>
    `);
  }

  // ── SECTION: Leadership Lines of Enquiry & Recommended Next Steps ──
  if (sel.nextSteps) {
    const heading = nextNum('Leadership Lines of Enquiry & Recommended Next Steps');
    const negFlagged = analysis.subjects.filter(r => r.residualFlagged && (r.residualDelta ?? 0) < 0);
    const posFlagged = analysis.subjects.filter(r => r.residualFlagged && (r.residualDelta ?? 0) > 0);
    const wideningGaps = analysis.groupGaps.filter(g => g.gapStatus === 'Widening');
    const bl = analysis.borderlineLists;
    const pa = analysis.paOverlap;

    const lines = [
      negFlagged.length > 0
        ? `<strong>Curriculum Line Management (Negative Residual Shifts):</strong> Investigate why subject residuals fell beyond ±${settings.residualFlagThreshold.toFixed(2)} in ${negFlagged.map(s => `${esc(s.subject)} (${fmt(s.residualDelta, 2, true)})`).join(', ')}. Audit mock paper difficulty, entry tiering, marking standardisation, and staffing consistency.`
        : `<strong>Curriculum Line Management:</strong> No subjects fell past the −${settings.residualFlagThreshold.toFixed(2)} residual flag. Focus department reviews on subjects with persistently negative residuals below −0.30.`,
      posFlagged.length > 0
        ? `<strong>Replicating Bright Spots:</strong> Capture and share what drove positive residual gains in ${posFlagged.map(s => `${esc(s.subject)} (${fmt(s.residualDelta, 2, true)})`).join(', ')} across middle leadership meetings.`
        : `<strong>Sharing Good Practice:</strong> Identify subjects sustaining positive residuals across Disadvantaged and SEN groups to share curriculum and revision routines.`,
      wideningGaps.length > 0
        ? `<strong>Equity &amp; Inclusion Intervention:</strong> Attainment 8 gaps widened for ${wideningGaps.map(g => `${esc(g.groupLabel)} vs ${esc(g.comparatorLabel)} (${fmt(g.gapA8_A, 1, true)} → ${fmt(g.gapA8_B, 1, true)})`).join('; ')}. Review Wave 1 teaching, attendance barriers, and targeted tutoring allocation.`
        : `<strong>Sustaining Equity Progress:</strong> No monitored demographic gaps widened significantly; maintain fortnightly tracking on Disadvantaged and SEN cohorts to lock in closing trends.`,
      `<strong>High-Leverage Borderline Conversion:</strong> Assign named curriculum and pastoral owners for the <strong>${bl.em4OneAway.length}</strong> students one grade below E&amp;M 4+, <strong>${bl.em5OneAway.length}</strong> one grade below E&amp;M 5+, and <strong>${bl.ebacc4OneAway.length}</strong> one pillar short of EBacc 9–4.`,
      `<strong>Attendance &amp; PA Alignment:</strong> Align pastoral attendance plans with academic catch-up for the <strong>${pa.paCountB}</strong> persistently absent students (${fmtPct(pa.paDisadvantagedPct)} Disadvantaged, ${fmtPct(pa.paSenPct)} SEN), prioritising the ${pa.newlyPaIds.length} students who newly dropped below 90%.`,
      `<strong>Assessment Completion &amp; U/X Audit:</strong> Audit the <strong>${bl.multipleUX.length}</strong> students with 2+ U/X grades to separate missed mock papers (X) requiring catch-up sittings from curriculum/tiering gaps (U).`
    ];

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <div class="slt-pdf-narrative">
          <p>These evidence-led lines of enquiry are generated directly from the active cohort and filter state to structure SLT meetings, HoD line management, and pastoral reviews.</p>
        </div>
        <ol>${lines.map(l => `<li>${l}</li>`).join('')}</ol>
      </section>
    `);
  }

  // ── SECTION: Data Quality Audit & Methodology Appendix ──
  if (sel.dataQuality) {
    const heading = nextNum('Data Quality & Methodology Appendix');
    const dq = analysis.dataQuality;
    const issueRows = dq.subjectIssues
      .map(
        r => `<tr>
          <td><strong>${esc(r.subject)}</strong></td>
          <td class="slt-ctr">${r.onlyIn === 'both' ? 'A &amp; B' : `${esc(r.onlyIn)} only`}</td>
          <td class="slt-num ${r.xA > 0 ? 'slt-rag-amber' : ''}">${r.xA}</td>
          <td class="slt-num ${r.xB > 0 ? 'slt-rag-amber' : ''}">${r.xB}</td>
          <td class="slt-num">${r.blankA}</td>
          <td class="slt-num">${r.blankB}</td>
        </tr>`
      )
      .join('');

    sectionsHtml.push(`
      <section class="slt-pdf-section${!sel.coverAndContents && sectionsHtml.length === 0 ? ' slt-pdf-first-section' : ''}">
        <h2>${esc(heading)}</h2>
        <h3>Methodology &amp; Calculation Rules</h3>
        <ul>
          <li><strong>Cohort matching:</strong> Matched strictly by Admission Number (${dq.matchedCount} matched, ${dq.leavers.length} leavers in ${esc(analysis.snapshotALabel)} only, ${dq.joiners.length} joiners in ${esc(analysis.snapshotBLabel)} only).</li>
          <li><strong>Subject residual formula:</strong> For each student and subject, residual = student&apos;s subject grade minus the mean of all their other valid subject grades. Subject residual = mean across entries. Flag threshold: ±${settings.residualFlagThreshold.toFixed(2)}.</li>
          <li><strong>Combined Science double award:</strong> Average points = mean of the two grades (e.g. 6-5 = 5.5); counts as two grades; % 4+ uses the higher grade and % 4-4+ is reported separately.</li>
          <li><strong>BTEC / Tech Award point conversions:</strong> ${esc(Object.entries(settings.btecPoints).map(([k, v]) => `${k} = ${v}`).join(', '))}.</li>
          <li><strong>Grade codes:</strong> U = entered, ungraded (0 points, included in averages). X = entered, absent/no result (excluded from averages, counted and reported). Blank = not entered.</li>
          <li><strong>Suppression rule:</strong> Any subgroup with n &lt; ${settings.suppressionThreshold} is suppressed and displayed as &quot;${esc(suppText)}&quot;.</li>
          <li><strong>Progress 8 caveat:</strong> Internal estimates from mock broadsheets, not validated DfE measures. Students without KS2 data (${dq.missingKs2B.length} in B, ${dq.missingKs2A.length} in A) are excluded.</li>
          <li><strong>Single-snapshot subjects:</strong> ${dq.singleSnapshotSubjects.length === 0 ? 'None — all subjects present in both snapshots.' : esc(dq.singleSnapshotSubjects.map(s => `${s.subject} (${s.presentIn} only)`).join(', '))}.</li>
          <li><strong>Unrecognised grade tokens:</strong> ${dq.unrecognisedGrades.length === 0 ? '0 — all grade tokens parsed cleanly.' : `${dq.unrecognisedGrades.length} token(s) flagged in the Data Quality tab.`}</li>
        </ul>

        <h3>Per-Subject Absent (&quot;X&quot;) &amp; Blank Entry Audit</h3>
        <table class="slt-pdf-table slt-pdf-compact">
          <thead>
            <tr>
              <th>Subject</th>
              <th class="slt-ctr">Snapshots</th>
              <th class="slt-num">X Count (A)</th>
              <th class="slt-num">X Count (B)</th>
              <th class="slt-num">Blank (A)</th>
              <th class="slt-num">Blank (B)</th>
            </tr>
          </thead>
          <tbody>${issueRows}</tbody>
        </table>
      </section>
    `);
  }

  // ── Cover Page & Dynamic Table of Contents ──
  const coverHtml = sel.coverAndContents
    ? `
      <section class="slt-pdf-cover">
        <div>
          <div class="slt-pdf-eyebrow">DIXONS UNITY ACADEMY · SENIOR LEADERSHIP TEAM</div>
          <h1>Whole-School Broadsheet Analysis Report</h1>
          <p class="slt-pdf-sub">${esc(analysis.snapshotALabel)} → ${esc(analysis.snapshotBLabel)}</p>

          <div class="slt-pdf-meta-box">
            <div><strong>Report Date:</strong> ${esc(ukDateToday)}</div>
            <div><strong>Cohort Scope:</strong> ${analysis.studentsB.length} students (${filters.cohortScope === 'matched' ? 'Matched students across both snapshots' : 'All students in each snapshot'})</div>
            <div><strong>Applied Filters:</strong> ${esc(activeFilters.join(' · '))}</div>
            <div><strong>Privacy Mode:</strong> ${anonymise ? 'Anonymised (Admission Numbers only)' : 'Standard staff report'} · ${sel.includeStudentLists ? 'Includes individual student tables' : 'Counts-only governance summary'}</div>
            <div><strong>Progress 8 Note:</strong> Internal mock estimates only (${analysis.p8CountB} with KS2 · ${analysis.noKs2ExcludedCountB} excluded: No KS2).</div>
          </div>

          <div class="slt-pdf-kpi-strip">
            <div class="slt-pdf-kpi-card">
              <div class="slt-pdf-kpi-label">Attainment 8</div>
              <div class="slt-pdf-kpi-val">${fmt(a8Kpi?.valueB ?? null, 2)}</div>
              <div class="slt-pdf-kpi-sub">A: ${fmt(a8Kpi?.valueA ?? null, 2)} · Δ ${fmt(a8Kpi?.delta ?? null, 2, true)}</div>
            </div>
            <div class="slt-pdf-kpi-card">
              <div class="slt-pdf-kpi-label">Progress 8 (est.)</div>
              <div class="slt-pdf-kpi-val">${fmt(p8Kpi?.valueB ?? null, 2, true)}</div>
              <div class="slt-pdf-kpi-sub">A: ${fmt(p8Kpi?.valueA ?? null, 2, true)} · Δ ${fmt(p8Kpi?.delta ?? null, 2, true)}</div>
            </div>
            <div class="slt-pdf-kpi-card">
              <div class="slt-pdf-kpi-label">English &amp; Maths 4+</div>
              <div class="slt-pdf-kpi-val">${fmtPct(em4Kpi?.valueB ?? null)}</div>
              <div class="slt-pdf-kpi-sub">A: ${fmtPct(em4Kpi?.valueA ?? null)} · Δ ${fmtPp(em4Kpi?.delta ?? null)}</div>
            </div>
            <div class="slt-pdf-kpi-card">
              <div class="slt-pdf-kpi-label">English &amp; Maths 5+</div>
              <div class="slt-pdf-kpi-val">${fmtPct(em5Kpi?.valueB ?? null)}</div>
              <div class="slt-pdf-kpi-sub">A: ${fmtPct(em5Kpi?.valueA ?? null)} · Δ ${fmtPp(em5Kpi?.delta ?? null)}</div>
            </div>
          </div>

          ${
            tocItems.length > 0
              ? `<div class="slt-pdf-toc">
                  <h3>Report Contents</h3>
                  <ol>${tocItems.map(item => `<li>${esc(item.replace(/^\d+\.\s*/, ''))}</li>`).join('')}</ol>
                </div>`
              : ''
          }
        </div>

        <div class="slt-pdf-footer-note">
          <span>Contains pupil data. Handle under the trust data protection policy.</span>
          <span>100% Browser-Only · Generated ${esc(ukDateToday)}</span>
        </div>
      </section>
    `
    : '';

  return `<div class="slt-pdf-report">${coverHtml}${sectionsHtml.join('')}</div>`;
}

export {
  buildSltPdfBuffer,
  buildSltPdfDocument,
  exportSltPdf,
  type BuildSltPdfOptions
} from './pdfGenerator';

export async function triggerSltPdfPrint(options: BuildSltPdfHtmlOptions): Promise<string> {
  const { exportSltPdf } = await import('./pdfGenerator');
  return exportSltPdf(options);
}
