/**
 * Direct Browser-Only Binary PDF Generator for the Comprehensive SLT Report.
 * Uses jsPDF + jspdf-autotable + vector-to-PNG chart rasterisation to create and directly
 * download a crisp, multi-page A4 .pdf file in the browser — works 100% reliably inside
 * sandboxed iframes and standalone browsers without relying on window.print() or window.open().
 */

import { jsPDF } from 'jspdf';
import autoTable, { CellInput, Styles } from 'jspdf-autotable';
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
  buildSubjectBarSvgString,
  svgStringToPngDataUrl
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

export interface BuildSltPdfOptions {
  analysis: SltAnalysisResult;
  filters: SltFilters;
  settings: SltSettings;
  anonymise: boolean;
  selection?: Partial<SltPdfReportSelection>;
  includeBorderlineNames?: boolean;
  ukDateToday?: string;
}

type Rgb = [number, number, number];

const COLORS = {
  darkGreen: [30, 58, 36] as Rgb,
  brandGreen: [46, 105, 48] as Rgb,
  mintText: [168, 213, 173] as Rgb,
  slate900: [15, 23, 42] as Rgb,
  slate700: [51, 65, 85] as Rgb,
  slate500: [100, 116, 139] as Rgb,
  slate200: [226, 232, 240] as Rgb,
  slate100: [248, 250, 252] as Rgb,
  white: [255, 255, 255] as Rgb,
  greenBg: [220, 252, 231] as Rgb,
  greenText: [22, 101, 52] as Rgb,
  redBg: [254, 226, 226] as Rgb,
  redText: [153, 27, 27] as Rgb,
  amberBg: [254, 243, 199] as Rgb,
  amberText: [146, 64, 14] as Rgb,
  amberBorder: [217, 119, 6] as Rgb,
  amberBoxBg: [255, 251, 235] as Rgb
};

/**
 * Normalise non-WinAnsi Unicode symbols to crisp ASCII/WinAnsi equivalents for jsPDF built-in Helvetica.
 */
function pdfText(value: unknown): string {
  return String(value ?? '')
    .replace(/→/g, '->')
    .replace(/←/g, '<-')
    .replace(/≥/g, '>=')
    .replace(/≤/g, '<=')
    .replace(/−/g, '-')
    .replace(/–/g, '-')
    .replace(/—/g, '-')
    .replace(/Δ/g, 'Change')
    .replace(/[‘’]/g, "'")
    .replace(/[“”]/g, '"')
    .replace(/…/g, '...')
    .replace(/\u00a0/g, ' ');
}

function fmt(v: number | null, dec = 2, signed = false): string {
  if (v === null || !Number.isFinite(v)) return '-';
  return `${signed && v > 0 ? '+' : ''}${v.toFixed(dec)}`;
}

function fmtPct(v: number | null): string {
  if (v === null || !Number.isFinite(v)) return '-';
  return `${v.toFixed(1)}%`;
}

function fmtPp(v: number | null): string {
  if (v === null || !Number.isFinite(v)) return '-';
  return `${v > 0 ? '+' : ''}${v.toFixed(1)} pp`;
}

function ragStyles(val: number | null, neutralBand = 0.05, inverse = false): Partial<Styles> {
  if (val === null || !Number.isFinite(val)) return {};
  if (Math.abs(val) <= neutralBand) {
    return { fillColor: COLORS.amberBg, textColor: COLORS.amberText, fontStyle: 'bold' };
  }
  const good = inverse ? val < 0 : val > 0;
  return good
    ? { fillColor: COLORS.greenBg, textColor: COLORS.greenText, fontStyle: 'bold' }
    : { fillColor: COLORS.redBg, textColor: COLORS.redText, fontStyle: 'bold' };
}

function ragCell(
  text: string,
  val: number | null,
  opts?: { neutralBand?: number; inverse?: boolean; halign?: 'left' | 'center' | 'right' }
): CellInput {
  return {
    content: pdfText(text),
    styles: {
      halign: opts?.halign ?? 'right',
      ...ragStyles(val, opts?.neutralBand ?? 0.05, opts?.inverse ?? false)
    }
  };
}

function cell(
  text: string,
  styles?: Partial<Styles>
): CellInput {
  return { content: pdfText(text), styles };
}

function getLastTableY(doc: jsPDF, fallbackY: number): number {
  const last = (doc as unknown as { lastAutoTable?: { finalY?: number } }).lastAutoTable;
  return typeof last?.finalY === 'number' ? last.finalY : fallbackY;
}

function parseSvgDimensions(svg: string): { width: number; height: number } {
  const wMatch = svg.match(/width="(\d+(?:\.\d+)?)"/);
  const hMatch = svg.match(/height="(\d+(?:\.\d+)?)"/);
  return {
    width: wMatch ? Number(wMatch[1]) : 720,
    height: hMatch ? Number(hMatch[1]) : 360
  };
}

export async function buildSltPdfDocument({
  analysis,
  filters,
  settings,
  anonymise,
  selection: selectionOverride,
  includeBorderlineNames,
  ukDateToday = new Date().toLocaleDateString('en-GB', {
    day: 'numeric',
    month: 'long',
    year: 'numeric'
  })
}: BuildSltPdfOptions): Promise<jsPDF> {
  const sel: SltPdfReportSelection = {
    ...DEFAULT_SLT_PDF_SELECTION,
    ...selectionOverride,
    includeStudentLists:
      selectionOverride?.includeStudentLists !== undefined
        ? selectionOverride.includeStudentLists
        : Boolean(includeBorderlineNames)
  };

  const orientation = sel.orientation === 'landscape' ? 'landscape' : 'portrait';
  const doc = new jsPDF({ orientation, unit: 'mm', format: 'a4', compress: true });
  doc.setProperties({
    title: pdfText(`SLT Report: ${analysis.snapshotALabel} vs ${analysis.snapshotBLabel}`),
    subject: 'Whole-School Broadsheet Analysis Report',
    author: 'Dixons Unity Academy'
  });

  const pageW = doc.internal.pageSize.getWidth();
  const pageH = doc.internal.pageSize.getHeight();
  const marginX = 12;
  const contentW = pageW - marginX * 2;
  const topY = 17;
  const bottomLimit = pageH - 16;

  const labelA = analysis.snapshotALabel;
  const labelB = analysis.snapshotBLabel;
  const totalB = analysis.studentsB.length;
  const activeFilters = buildActiveFiltersDescription(filters, analysis.hasEalData);
  const suppText = formatSuppressedLabel(settings.suppressionThreshold);

  // Pre-build section numbers & dynamic TOC entries (only selected sections)
  const plannedSections: Array<{ key: string; title: string; num: number }> = [];
  const registerSection = (enabled: boolean, key: string, title: string): number | null => {
    if (!enabled) return null;
    const num = plannedSections.length + 1;
    plannedSections.push({ key, title, num });
    return num;
  };

  const numExec = registerSection(sel.executiveSummary, 'executiveSummary', 'Executive Summary, Headline KPIs & AP/Connect Sensitivity');
  const numSubj = registerSection(sel.subjectAnalysis, 'subjectAnalysis', 'Full Subject Performance Breakdown (All Subjects)');
  const numRes = registerSection(sel.subjectResiduals, 'subjectResiduals', 'Subject Residuals & Cross-Group Residual Matrix');
  const numGaps = registerSection(sel.groupGaps, 'groupGaps', 'Equity & Group Gaps Analysis (All Dimensions & Heatmaps)');
  const numProg = registerSection(sel.progressPrior, 'progressPrior', 'Progress, Prior Attainment (KS2) & P8 Distribution');
  const numMove = registerSection(sel.studentMovement, 'studentMovement', 'Student Movement & Transition Matrices (Matched Cohort)');
  const numBord = registerSection(sel.borderlines, 'borderlines', 'Borderline Cohorts & Potential Headline Lift');
  const numAtt = registerSection(sel.attendance, 'attendance', 'Attendance, Attainment & Persistent Absence Deep Dive');
  const numTutor = registerSection(sel.tutorGroups, 'tutorGroups', 'Tutor Group Comparison');
  const numNext = registerSection(sel.nextSteps, 'nextSteps', 'Leadership Lines of Enquiry & Recommended Next Steps');
  const numDq = registerSection(sel.dataQuality, 'dataQuality', 'Data Quality & Methodology Appendix');

  // Pre-rasterise requested charts in parallel (returns null in headless Node/Vitest)
  const subjectBarSvg =
    sel.includeCharts && sel.subjectAnalysis
      ? buildSubjectBarSvgString(analysis.subjects, labelA, labelB)
      : '';
  const residualsSvg =
    sel.includeCharts && sel.subjectResiduals
      ? buildResidualsSvgString(analysis.subjects, labelA, labelB)
      : '';
  const heatmapResSvg =
    sel.includeCharts && sel.groupGaps
      ? buildHeatmapSvgString(
          analysis.subjects.map(s => s.subject),
          analysis.heatmapGroups,
          analysis.heatmapCells,
          'residual'
        )
      : '';
  const heatmapGradeSvg =
    sel.includeCharts && sel.groupGaps
      ? buildHeatmapSvgString(
          analysis.subjects.map(s => s.subject),
          analysis.heatmapGroups,
          analysis.heatmapCells,
          'avgGrade'
        )
      : '';
  const ks2ScatterSvg =
    sel.includeCharts && sel.progressPrior
      ? buildKs2ScatterSvgString(analysis.ks2ScatterB)
      : '';
  const p8HistSvg =
    sel.includeCharts && sel.progressPrior
      ? buildP8HistogramSvgString(analysis.p8Histogram, labelA, labelB)
      : '';
  const attScatterSvg =
    sel.includeCharts && sel.attendance
      ? buildAttendanceScatterSvgString(analysis.attendanceScatterB)
      : '';

  const [
    subjectBarPng,
    residualsPng,
    heatmapResPng,
    heatmapGradePng,
    ks2ScatterPng,
    p8HistPng,
    attScatterPng
  ] = await Promise.all([
    subjectBarSvg ? svgStringToPngDataUrl(subjectBarSvg, 2) : Promise.resolve(null),
    residualsSvg ? svgStringToPngDataUrl(residualsSvg, 2) : Promise.resolve(null),
    heatmapResSvg ? svgStringToPngDataUrl(heatmapResSvg, 2) : Promise.resolve(null),
    heatmapGradeSvg ? svgStringToPngDataUrl(heatmapGradeSvg, 2) : Promise.resolve(null),
    ks2ScatterSvg ? svgStringToPngDataUrl(ks2ScatterSvg, 2) : Promise.resolve(null),
    p8HistSvg ? svgStringToPngDataUrl(p8HistSvg, 2) : Promise.resolve(null),
    attScatterSvg ? svgStringToPngDataUrl(attScatterSvg, 2) : Promise.resolve(null)
  ]);

  let y = topY;
  let hasContentOnCurrentPage = false;

  const startFreshPage = () => {
    if (hasContentOnCurrentPage) {
      doc.addPage('a4', orientation);
    }
    y = topY;
    hasContentOnCurrentPage = true;
  };

  const ensureSpace = (neededMm: number) => {
    if (!hasContentOnCurrentPage) {
      hasContentOnCurrentPage = true;
      y = topY;
      return;
    }
    if (y + neededMm > bottomLimit) {
      doc.addPage('a4', orientation);
      y = topY;
    }
  };

  const addSectionHeader = (num: number, title: string, forceNewPage = true) => {
    if (forceNewPage) {
      startFreshPage();
    } else {
      ensureSpace(26);
    }
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(13.5);
    doc.setTextColor(...COLORS.darkGreen);
    doc.text(pdfText(`${num}. ${title}`), marginX, y);
    y += 2.2;
    doc.setDrawColor(...COLORS.brandGreen);
    doc.setLineWidth(0.7);
    doc.line(marginX, y, pageW - marginX, y);
    y += 5;
  };

  const addSubheading = (title: string) => {
    ensureSpace(14);
    doc.setFont('helvetica', 'bold');
    doc.setFontSize(10);
    doc.setTextColor(...COLORS.slate900);
    doc.text(pdfText(title), marginX, y);
    y += 4.2;
  };

  const addMutedNote = (text: string) => {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.2);
    const lines = doc.splitTextToSize(pdfText(text), contentW) as string[];
    ensureSpace(lines.length * 3.8 + 3);
    doc.setTextColor(...COLORS.slate500);
    doc.text(lines, marginX, y);
    y += lines.length * 3.8 + 2.5;
  };

  const addNarrativeBox = (paragraphs: string[], variant: 'green' | 'amber' = 'green') => {
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(8.6);
    const padX = 4;
    const padY = 3.2;
    const innerW = contentW - padX * 2 - 1.5;
    const wrappedBlocks = paragraphs.map(p => doc.splitTextToSize(pdfText(p), innerW) as string[]);
    const totalLines = wrappedBlocks.reduce((acc, b) => acc + b.length, 0);
    const gapH = Math.max(0, wrappedBlocks.length - 1) * 2.2;
    const boxH = padY * 2 + totalLines * 3.9 + gapH;

    ensureSpace(boxH + 4);
    const bg = variant === 'amber' ? COLORS.amberBoxBg : COLORS.slate100;
    const accent = variant === 'amber' ? COLORS.amberBorder : COLORS.brandGreen;
    const border = variant === 'amber' ? ([252, 211, 77] as Rgb) : COLORS.slate200;
    const textCol = variant === 'amber' ? COLORS.amberText : COLORS.slate900;

    doc.setFillColor(...bg);
    doc.setDrawColor(...border);
    doc.setLineWidth(0.3);
    doc.roundedRect(marginX, y, contentW, boxH, 1.5, 1.5, 'FD');
    doc.setFillColor(...accent);
    doc.rect(marginX, y, 1.8, boxH, 'F');

    doc.setTextColor(...textCol);
    let cy = y + padY + 2.8;
    wrappedBlocks.forEach((lines, idx) => {
      doc.text(lines, marginX + padX + 1.2, cy);
      cy += lines.length * 3.9 + (idx < wrappedBlocks.length - 1 ? 2.2 : 0);
    });
    y += boxH + 4;
  };

  const addChartBlock = (caption: string, pngDataUrl: string | null, svg: string, maxHeightMm = 82) => {
    if (!pngDataUrl || !svg) return;
    const { width, height } = parseSvgDimensions(svg);
    const ratio = height / Math.max(1, width);
    let drawW = contentW - 4;
    let drawH = drawW * ratio;
    if (drawH > maxHeightMm) {
      drawH = maxHeightMm;
      drawW = drawH / ratio;
    }
    const blockH = drawH + 9;
    ensureSpace(blockH + 3);

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(8.5);
    doc.setTextColor(...COLORS.slate700);
    doc.text(pdfText(caption), marginX, y);
    y += 2.5;

    const imgX = marginX + (contentW - drawW) / 2;
    doc.setDrawColor(...COLORS.slate200);
    doc.setLineWidth(0.3);
    doc.setFillColor(...COLORS.white);
    doc.rect(marginX, y, contentW, drawH + 3, 'FD');
    try {
      doc.addImage(pngDataUrl, 'PNG', imgX, y + 1.5, drawW, drawH);
    } catch {
      // Ignore image errors if canvas output was unavailable
    }
    y += drawH + 6.5;
  };

  const runTable = (
    head: CellInput[][],
    body: CellInput[][],
    opts?: {
      fontSize?: number;
      cellPadding?: number;
      columnStyles?: Record<number, Partial<Styles>>;
    }
  ) => {
    ensureSpace(22);
    autoTable(doc, {
      startY: y,
      head,
      body,
      margin: { left: marginX, right: marginX, top: topY, bottom: 16 },
      theme: 'grid',
      headStyles: {
        fillColor: COLORS.darkGreen,
        textColor: COLORS.white,
        fontStyle: 'bold',
        fontSize: opts?.fontSize ?? 7.8,
        cellPadding: opts?.cellPadding ?? 1.8,
        lineColor: COLORS.darkGreen,
        lineWidth: 0.2
      },
      bodyStyles: {
        fontSize: opts?.fontSize ?? 7.6,
        textColor: COLORS.slate900,
        cellPadding: opts?.cellPadding ?? 1.6,
        lineColor: COLORS.slate200,
        lineWidth: 0.2,
        valign: 'middle'
      },
      alternateRowStyles: {
        fillColor: COLORS.slate100
      },
      columnStyles: opts?.columnStyles
    });
    y = getLastTableY(doc, y) + 5;
  };

  const renderTransitionMatrixPdf = (matrix: TransitionMatrix) => {
    let movedUp = 0;
    let stayed = 0;
    let movedDown = 0;
    matrix.cells.forEach((row, r) =>
      row.forEach((cItems, c) => {
        if (c > r) movedUp += cItems.length;
        else if (c < r) movedDown += cItems.length;
        else stayed += cItems.length;
      })
    );
    const pctUp = matrix.total > 0 ? ((movedUp / matrix.total) * 100).toFixed(1) : '0.0';
    const pctStay = matrix.total > 0 ? ((stayed / matrix.total) * 100).toFixed(1) : '0.0';
    const pctDown = matrix.total > 0 ? ((movedDown / matrix.total) * 100).toFixed(1) : '0.0';

    addSubheading(matrix.title);
    addMutedNote(
      `Rows = ${labelA} (starting band); Columns = ${labelB} (latest band). Out of ${matrix.total} matched students: ${movedUp} (${pctUp}%) moved up (green), ${stayed} (${pctStay}%) stayed in band (amber), and ${movedDown} (${pctDown}%) moved down (red).`
    );

    const head: CellInput[][] = [
      [
        cell('A \\ B'),
        ...matrix.bands.map(b => cell(b, { halign: 'center' })),
        cell('Total', { halign: 'right' })
      ]
    ];
    const body: CellInput[][] = matrix.bands.map((rLabel, rIdx) => [
      cell(rLabel, { fontStyle: 'bold' }),
      ...matrix.bands.map((_, cIdx) => {
        const count = matrix.cells[rIdx][cIdx].length;
        if (count === 0) return cell('-', { halign: 'center', textColor: COLORS.slate500 });
        const tone = cIdx > rIdx ? 1 : cIdx < rIdx ? -1 : 0;
        return ragCell(String(count), tone, { neutralBand: 0, halign: 'center' });
      }),
      cell(String(matrix.rowTotals[rIdx]), { fontStyle: 'bold', halign: 'right' })
    ]);
    body.push([
      cell('Total', { fontStyle: 'bold' }),
      ...matrix.colTotals.map(t => cell(String(t), { fontStyle: 'bold', halign: 'center' })),
      cell(String(matrix.total), { fontStyle: 'bold', halign: 'right' })
    ]);

    runTable(head, body, { fontSize: 7.4, cellPadding: 1.5 });
  };

  const renderStudentListPdf = (
    title: string,
    rows: MatchedStudentComparison[],
    detailHeading: string,
    getDetail: (p: MatchedStudentComparison) => string
  ) => {
    addSubheading(`${title} (${rows.length} student${rows.length === 1 ? '' : 's'})`);
    if (rows.length === 0) {
      addMutedNote('No matched students fall into this group under the active filters.');
      return;
    }
    const head: CellInput[][] = [
      [
        cell(anonymise ? 'Admission No.' : 'Student'),
        cell('Tutor'),
        cell('Context'),
        cell('Att. %', { halign: 'right' }),
        cell('A8 (A -> B)', { halign: 'right' }),
        cell('A8 Diff', { halign: 'right' }),
        cell(detailHeading)
      ]
    ];
    const body: CellInput[][] = rows.map(p => {
      const groups = [
        p.b.disadvantaged === 'Yes' ? 'Disadv' : null,
        p.b.senCode !== 'N' ? p.b.senStatus : null,
        p.b.priorAttainmentBand
      ]
        .filter(Boolean)
        .join(' | ');
      return [
        cell(formatStudentDisplay(p.b, anonymise), { fontStyle: 'bold' }),
        cell(p.b.tutorGroup || '-'),
        cell(groups || '-'),
        cell(fmtPct(p.b.attendance), { halign: 'right' }),
        cell(`${fmt(p.a.attainment8, 1)} -> ${fmt(p.b.attainment8, 1)}`, { halign: 'right' }),
        ragCell(fmt(p.a8Delta, 1, true), p.a8Delta, { neutralBand: 0.5 }),
        cell(getDetail(p))
      ];
    });
    runTable(head, body, { fontSize: 7.2, cellPadding: 1.4 });
  };

  // =========================================================================
  // COVER PAGE & DYNAMIC TABLE OF CONTENTS
  // =========================================================================
  const a8Kpi = analysis.kpis.find(k => k.key === 'a8');
  const p8Kpi = analysis.kpis.find(k => k.key === 'p8');
  const em4Kpi = analysis.kpis.find(k => k.key === 'em4');
  const em5Kpi = analysis.kpis.find(k => k.key === 'em5');
  const attKpi = analysis.kpis.find(k => k.key === 'attendance');
  const uxKpi = analysis.kpis.find(k => k.key === 'uxPct');

  if (sel.coverAndContents) {
    hasContentOnCurrentPage = true;
    // Top banner
    doc.setFillColor(...COLORS.darkGreen);
    doc.rect(0, 0, pageW, 38, 'F');
    doc.setFillColor(...COLORS.brandGreen);
    doc.rect(0, 38, pageW, 2, 'F');

    doc.setFont('helvetica', 'bold');
    doc.setFontSize(9.5);
    doc.setTextColor(...COLORS.mintText);
    doc.text('DIXONS UNITY ACADEMY  |  SENIOR LEADERSHIP TEAM', marginX, 13);

    doc.setFontSize(20);
    doc.setTextColor(...COLORS.white);
    doc.text('Whole-School Broadsheet Analysis Report', marginX, 23);

    doc.setFont('helvetica', 'normal');
    doc.setFontSize(11.5);
    doc.setTextColor(220, 252, 231);
    doc.text(pdfText(`Comprehensive Cohort Comparison: ${labelA} -> ${labelB}`), marginX, 31.5);

    y = 48;

    // Metadata box
    const metaLines = [
      `Report date: ${ukDateToday}    |    Orientation: A4 ${orientation === 'landscape' ? 'Landscape' : 'Portrait'}`,
      `Cohort scope: ${filters.cohortScope === 'matched' ? `Matched cohort (${analysis.dataQuality.matchedCount} students in both snapshots)` : `All students (${analysis.studentsA.length} in A, ${totalB} in B)`}`,
      `Active filters: ${activeFilters.join(' | ')}`,
      `Privacy mode: ${anonymise ? 'Anonymised (Admission Numbers only)' : 'Standard SLT view'}    |    Student lists: ${sel.includeStudentLists ? 'Included' : 'Counts only (governance mode)'}    |    Suppression: n < ${settings.suppressionThreshold}`
    ];
    addNarrativeBox(metaLines, 'green');

    // 4-Card Executive KPI Strip
    const cardGap = 3.5;
    const cardW = (contentW - cardGap * 3) / 4;
    const cardH = 23;
    const cards = [
      {
        label: 'ATTAINMENT 8',
        val: fmt(a8Kpi?.valueB ?? null, 2),
        sub: `A: ${fmt(a8Kpi?.valueA ?? null, 2)} | Diff ${fmt(a8Kpi?.delta ?? null, 2, true)}`
      },
      {
        label: 'PROGRESS 8 (EST.)',
        val: fmt(p8Kpi?.valueB ?? null, 2, true),
        sub: `A: ${fmt(p8Kpi?.valueA ?? null, 2, true)} | Diff ${fmt(p8Kpi?.delta ?? null, 2, true)}`
      },
      {
        label: 'ENGLISH & MATHS 4+',
        val: fmtPct(em4Kpi?.valueB ?? null),
        sub: `A: ${fmtPct(em4Kpi?.valueA ?? null)} | Diff ${fmtPp(em4Kpi?.delta ?? null)}`
      },
      {
        label: 'ENGLISH & MATHS 5+',
        val: fmtPct(em5Kpi?.valueB ?? null),
        sub: `A: ${fmtPct(em5Kpi?.valueA ?? null)} | Diff ${fmtPp(em5Kpi?.delta ?? null)}`
      }
    ];

    cards.forEach((card, idx) => {
      const cx = marginX + idx * (cardW + cardGap);
      doc.setFillColor(...COLORS.slate100);
      doc.setDrawColor(...COLORS.slate200);
      doc.setLineWidth(0.3);
      doc.roundedRect(cx, y, cardW, cardH, 1.5, 1.5, 'FD');
      doc.setFillColor(...COLORS.brandGreen);
      doc.rect(cx, y, cardW, 1.6, 'F');

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.2);
      doc.setTextColor(...COLORS.slate500);
      doc.text(pdfText(card.label), cx + 3, y + 6.5);

      doc.setFontSize(14);
      doc.setTextColor(...COLORS.slate900);
      doc.text(pdfText(card.val), cx + 3, y + 14.2);

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.2);
      doc.setTextColor(...COLORS.slate700);
      doc.text(pdfText(card.sub), cx + 3, y + 19.5);
    });
    y += cardH + 8;

    // Dynamic Table of Contents
    if (plannedSections.length > 0) {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(10);
      doc.setTextColor(...COLORS.darkGreen);
      doc.text('REPORT CONTENTS', marginX, y);
      y += 2;
      doc.setDrawColor(...COLORS.slate200);
      doc.setLineWidth(0.4);
      doc.line(marginX, y, pageW - marginX, y);
      y += 5;

      doc.setFont('helvetica', 'normal');
      doc.setFontSize(9);
      doc.setTextColor(...COLORS.slate900);
      plannedSections.forEach(item => {
        if (y + 5.5 > bottomLimit) return;
        doc.setFont('helvetica', 'bold');
        doc.setTextColor(...COLORS.brandGreen);
        doc.text(`${item.num}.`, marginX + 1, y);
        doc.setFont('helvetica', 'normal');
        doc.setTextColor(...COLORS.slate900);
        doc.text(pdfText(item.title), marginX + 8, y);
        y += 5.8;
      });
    }
  }

  // =========================================================================
  // 1. EXECUTIVE SUMMARY, HEADLINE KPIs & AP/CONNECT SENSITIVITY
  // =========================================================================
  if (numExec !== null) {
    addSectionHeader(numExec, 'Executive Summary, Headline KPIs & AP/Connect Sensitivity', true);

    const a8Dir =
      a8Kpi?.delta !== null && a8Kpi?.delta !== undefined
        ? a8Kpi.delta > 0.25
          ? `rose by ${fmt(a8Kpi.delta, 2, true)} points`
          : a8Kpi.delta < -0.25
            ? `fell by ${fmt(a8Kpi.delta, 2, true)} points`
            : `remained broadly stable (${fmt(a8Kpi.delta, 2, true)})`
        : 'could not be compared';
    const topPos = analysis.keyMessages.positives[0];
    const topNeg = analysis.keyMessages.negatives[0];

    addNarrativeBox([
      `Headline trajectory (${labelA} -> ${labelB}): Across ${totalB} students, mean Attainment 8 ${a8Dir} to ${fmt(a8Kpi?.valueB ?? null, 2)} (estimated P8 ${fmt(p8Kpi?.valueB ?? null, 2, true)}). English & Maths 4+ stands at ${fmtPct(em4Kpi?.valueB ?? null)} (${fmtPp(em4Kpi?.delta ?? null)}), E&M 5+ at ${fmtPct(em5Kpi?.valueB ?? null)} (${fmtPp(em5Kpi?.delta ?? null)}), mean attendance at ${fmtPct(attKpi?.valueB ?? null)}, and students with any U/X entry at ${fmtPct(uxKpi?.valueB ?? null)}.`,
      `${topPos ? `Strongest positive movement: ${topPos.headline} - ${topPos.detail}` : 'No headline positive movements flagged.'} ${topNeg ? `Primary area for scrutiny: ${topNeg.headline} - ${topNeg.detail}` : ''}`
    ]);

    const kpiHead: CellInput[][] = [
      [
        cell('Headline Measure'),
        cell(labelA, { halign: 'right' }),
        cell(labelB, { halign: 'right' }),
        cell('Change (A -> B)', { halign: 'right' }),
        cell('Context & Notes')
      ]
    ];
    const kpiBody: CellInput[][] = analysis.kpis.map(k => {
      const fv = (v: number | null) =>
        v === null
          ? '-'
          : k.format === 'int'
            ? String(Math.round(v))
            : k.format === 'pct1'
              ? `${v.toFixed(1)}%`
              : fmt(v, 2, k.format === 'signed2');
      const fd =
        k.delta === null
          ? '-'
          : k.format === 'pct1'
            ? fmtPp(k.delta)
            : k.format === 'int'
              ? `${k.delta > 0 ? '+' : ''}${Math.round(k.delta)}`
              : fmt(k.delta, 2, true);
      const ragStyle: Partial<Styles> =
        k.rag === 'green'
          ? { fillColor: COLORS.greenBg, textColor: COLORS.greenText, fontStyle: 'bold', halign: 'right' }
          : k.rag === 'red'
            ? { fillColor: COLORS.redBg, textColor: COLORS.redText, fontStyle: 'bold', halign: 'right' }
            : k.rag === 'amber'
              ? { fillColor: COLORS.amberBg, textColor: COLORS.amberText, fontStyle: 'bold', halign: 'right' }
              : { halign: 'right' };
      return [
        cell(k.label, { fontStyle: 'bold' }),
        cell(fv(k.valueA), { halign: 'right' }),
        cell(fv(k.valueB), { fontStyle: 'bold', halign: 'right' }),
        cell(fd, ragStyle),
        cell(k.subtext || '', { textColor: COLORS.slate500 })
      ];
    });
    runTable(kpiHead, kpiBody, { fontSize: 7.8 });

    // AP / Connect Sensitivity Analysis
    const ap = analysis.apImpact;
    if (ap.apCountB > 0) {
      addSubheading(`AP / Connect Sensitivity Analysis (${ap.apCountB} students in ${labelB})`);
      runTable(
        [
          [
            cell('Measure'),
            cell('Whole Cohort (incl. AP/Connect)', { halign: 'right' }),
            cell('Mainstream Only (excl. AP/Connect)', { halign: 'right' }),
            cell('Impact of Excluding AP/Connect', { halign: 'right' })
          ]
        ],
        [
          [cell('Attainment 8', { fontStyle: 'bold' }), cell(fmt(ap.a8AllB, 2), { halign: 'right' }), cell(fmt(ap.a8ExclApB, 2), { halign: 'right' }), cell(fmt(ap.a8Diff, 2, true), { fontStyle: 'bold', halign: 'right' })],
          [cell('Progress 8 (est.)', { fontStyle: 'bold' }), cell(fmt(ap.p8AllB, 2, true), { halign: 'right' }), cell(fmt(ap.p8ExclApB, 2, true), { halign: 'right' }), cell(fmt(ap.p8Diff, 2, true), { fontStyle: 'bold', halign: 'right' })],
          [cell('English & Maths 4+', { fontStyle: 'bold' }), cell(fmtPct(ap.em4AllB), { halign: 'right' }), cell(fmtPct(ap.em4ExclApB), { halign: 'right' }), cell(fmtPp(ap.em4Diff), { fontStyle: 'bold', halign: 'right' })],
          [cell('English & Maths 5+', { fontStyle: 'bold' }), cell(fmtPct(ap.em5AllB), { halign: 'right' }), cell(fmtPct(ap.em5ExclApB), { halign: 'right' }), cell(fmtPp(ap.em5Diff), { fontStyle: 'bold', halign: 'right' })],
          [cell('Attendance %', { fontStyle: 'bold' }), cell(fmtPct(ap.attAllB), { halign: 'right' }), cell(fmtPct(ap.attExclApB), { halign: 'right' }), cell(fmtPp(ap.attDiff), { fontStyle: 'bold', halign: 'right' })]
        ],
        { fontSize: 7.6 }
      );
    }

    // Top 5 Positives & Concerns
    addSubheading('Key Messages: Top 5 Positive Shifts & Top 5 Areas of Concern');
    const maxLen = Math.max(analysis.keyMessages.positives.length, analysis.keyMessages.negatives.length, 1);
    const kmBody: CellInput[][] = [];
    for (let i = 0; i < maxLen; i += 1) {
      const p = analysis.keyMessages.positives[i];
      const n = analysis.keyMessages.negatives[i];
      kmBody.push([
        cell(p ? `${i + 1}. ${p.headline}\n${p.detail}` : i === 0 ? 'No significant positive shifts flagged.' : '', p ? { textColor: COLORS.greenText } : { textColor: COLORS.slate500 }),
        cell(n ? `${i + 1}. ${n.headline}\n${n.detail}` : i === 0 ? 'No significant negative shifts flagged.' : '', n ? { textColor: COLORS.redText } : { textColor: COLORS.slate500 })
      ]);
    }
    runTable(
      [[cell('Top 5 Positive Movements'), cell('Top 5 Areas of Concern')]],
      kmBody,
      { fontSize: 7.5, cellPadding: 2 }
    );
  }

  // =========================================================================
  // 2. FULL SUBJECT PERFORMANCE BREAKDOWN (ALL SUBJECTS)
  // =========================================================================
  if (numSubj !== null) {
    addSectionHeader(numSubj, 'Full Subject Performance Breakdown (All Subjects)', true);

    const sortedSubs = [...analysis.subjects].sort((a, b) => (b.b.avgPoints ?? -1) - (a.b.avgPoints ?? -1));
    const pairedSubs = sortedSubs.filter(s => s.avgPointsDelta !== null);
    const biggestRiser = [...pairedSubs].sort((a, b) => (b.avgPointsDelta ?? -99) - (a.avgPointsDelta ?? -99))[0];
    const biggestFaller = [...pairedSubs].sort((a, b) => (a.avgPointsDelta ?? 99) - (b.avgPointsDelta ?? 99))[0];
    const highUxSubs = sortedSubs.filter(s => (s.b.pctU ?? 0) + (s.b.pctX ?? 0) >= 10);

    addNarrativeBox([
      `All ${sortedSubs.length} subjects are included below, ordered by ${labelB} average grade. ${biggestRiser ? `Largest grade gain: ${biggestRiser.subject} (${fmt(biggestRiser.avgPointsDelta, 2, true)}, now ${fmt(biggestRiser.b.avgPoints)}).` : ''} ${biggestFaller ? `Largest grade drop: ${biggestFaller.subject} (${fmt(biggestFaller.avgPointsDelta, 2, true)}, now ${fmt(biggestFaller.b.avgPoints)}).` : ''}`,
      highUxSubs.length > 0
        ? `Elevated U/X rates (>=10% combined): ${highUxSubs.map(s => `${s.subject} (${fmtPct(s.b.pctU)} U, ${fmtPct(s.b.pctX)} X)`).join('; ')}.`
        : `No subject has 10% or more combined U/X entries in ${labelB}.`
    ]);

    if (sel.includeCharts) {
      addChartBlock(`Subject Average Grade Comparison (${labelA} vs ${labelB})`, subjectBarPng, subjectBarSvg, 78);
    }

    const subHead: CellInput[][] = [
      [
        cell('Subject'),
        cell('n (A/B)', { halign: 'right' }),
        cell('Avg A', { halign: 'right' }),
        cell('Avg B', { halign: 'right' }),
        cell('Diff', { halign: 'right' }),
        cell('% 4+ (B)', { halign: 'right' }),
        cell('% 5+ (B)', { halign: 'right' }),
        cell('% 7+ (B)', { halign: 'right' }),
        cell('% U / X (B)', { halign: 'right' }),
        cell('Res. B', { halign: 'right' })
      ]
    ];
    const subBody: CellInput[][] = sortedSubs.map(r => [
      cell(r.subject + (r.noComparisonAvailable ? ' *' : ''), { fontStyle: 'bold' }),
      cell(`${r.a.entries}/${r.b.entries}`, { halign: 'right' }),
      cell(fmt(r.a.avgPoints), { halign: 'right' }),
      cell(fmt(r.b.avgPoints), { fontStyle: 'bold', halign: 'right' }),
      ragCell(fmt(r.avgPointsDelta, 2, true), r.avgPointsDelta, { neutralBand: 0.05 }),
      cell(
        r.isDoubleAward
          ? `${fmtPct(r.b.pct4Plus)} (${fmtPct(r.b.pct44Plus)} 4-4+)`
          : `${fmtPct(r.b.pct4Plus)}`,
        { halign: 'right' }
      ),
      cell(fmtPct(r.b.pct5Plus), { halign: 'right' }),
      cell(fmtPct(r.b.pct7Plus), { halign: 'right' }),
      cell(`${fmtPct(r.b.pctU)} / ${fmtPct(r.b.pctX)}`, { halign: 'right' }),
      ragCell(fmt(r.b.avgResidual, 2, true), r.b.avgResidual, { neutralBand: 0.15 })
    ]);
    runTable(subHead, subBody, { fontSize: 7.1, cellPadding: 1.4 });
    if (sortedSubs.some(s => s.noComparisonAvailable)) {
      addMutedNote('* Subject present in one snapshot only — no A-to-B comparison available.');
    }
  }

  // =========================================================================
  // 3. SUBJECT RESIDUALS & CROSS-GROUP RESIDUAL MATRIX
  // =========================================================================
  if (numRes !== null) {
    addSectionHeader(numRes, 'Subject Residuals & Cross-Group Residual Matrix', true);

    const flagged = analysis.subjects.filter(s => s.residualFlagged);
    const bestRes = [...analysis.subjects]
      .filter(s => s.b.avgResidual !== null)
      .sort((a, b) => (b.b.avgResidual ?? -99) - (a.b.avgResidual ?? -99))[0];
    const worstRes = [...analysis.subjects]
      .filter(s => s.b.avgResidual !== null)
      .sort((a, b) => (a.b.avgResidual ?? 99) - (b.b.avgResidual ?? 99))[0];

    addNarrativeBox([
      `How to read residuals: A subject residual equals a student's grade in that subject minus their own average across all their other subjects. Positive residuals show relative outperformance; negative residuals show relative underperformance after controlling for cohort intake.`,
      `${bestRes ? `Strongest positive residual in ${labelB}: ${bestRes.subject} (${fmt(bestRes.b.avgResidual, 2, true)}). ` : ''}${worstRes ? `Weakest residual: ${worstRes.subject} (${fmt(worstRes.b.avgResidual, 2, true)}). ` : ''}${flagged.length > 0 ? `${flagged.length} subject(s) shifted beyond +/-${settings.residualFlagThreshold.toFixed(2)}: ${flagged.map(f => `${f.subject} (${fmt(f.residualDelta, 2, true)})`).join(', ')}.` : `No subject shifted past +/-${settings.residualFlagThreshold.toFixed(2)} between snapshots.`}`
    ]);

    if (sel.includeCharts) {
      addChartBlock(`Subject Residuals (${labelA} vs ${labelB})`, residualsPng, residualsSvg, 86);
    }

    // Cross-Group Residual Matrix
    addSubheading(`Cross-Group Subject Residual Matrix (${labelB}, Green >= +0.30, Red <= -0.30)`);
    const matrixGroups = analysis.heatmapGroups.slice(0, orientation === 'landscape' ? 9 : 7);
    const cellMap = new Map(analysis.heatmapCells.map(c => [`${c.subject}__${c.groupKey}`, c]));
    const resHead: CellInput[][] = [
      [
        cell('Subject'),
        cell('All (A)', { halign: 'right' }),
        cell('All (B)', { halign: 'right' }),
        cell('Diff', { halign: 'right' }),
        ...matrixGroups.map(g => cell(g.label, { halign: 'center' }))
      ]
    ];
    const resBody: CellInput[][] = [...analysis.subjects]
      .sort((a, b) => (b.b.avgResidual ?? -99) - (a.b.avgResidual ?? -99))
      .map(s => [
        cell(s.subject, { fontStyle: 'bold' }),
        cell(fmt(s.a.avgResidual, 2, true), { halign: 'right' }),
        ragCell(fmt(s.b.avgResidual, 2, true), s.b.avgResidual, { neutralBand: 0.15 }),
        ragCell(fmt(s.residualDelta, 2, true), s.residualDelta, { neutralBand: 0.05 }),
        ...matrixGroups.map(g => {
          const c = cellMap.get(`${s.subject}__${g.key}`);
          if (!c || c.suppressed) return cell(`<${settings.suppressionThreshold}`, { halign: 'center', textColor: COLORS.slate500 });
          return ragCell(fmt(c.residual, 2, true), c.residual, { neutralBand: 0.29, halign: 'center' });
        })
      ]);
    runTable(resHead, resBody, { fontSize: 6.8, cellPadding: 1.3 });
  }

  // =========================================================================
  // 4. EQUITY & GROUP GAPS ANALYSIS
  // =========================================================================
  if (numGaps !== null) {
    addSectionHeader(numGaps, 'Equity & Group Gaps Analysis (All Dimensions & Heatmaps)', true);

    const closing = analysis.groupGaps.filter(g => g.gapStatus === 'Closing');
    const widening = analysis.groupGaps.filter(g => g.gapStatus === 'Widening');
    addNarrativeBox([
      `Group gap summary across all demographic dimensions (suppression threshold n < ${settings.suppressionThreshold}).`,
      `${closing.length > 0 ? `Closing gaps: ${closing.map(g => `${g.groupLabel} (${fmt(g.gapA8_A, 1, true)} -> ${fmt(g.gapA8_B, 1, true)})`).join('; ')}. ` : 'No equity gaps narrowed significantly. '}${widening.length > 0 ? `Widening gaps requiring action: ${widening.map(g => `${g.groupLabel} (${fmt(g.gapA8_A, 1, true)} -> ${fmt(g.gapA8_B, 1, true)})`).join('; ')}.` : 'No equity gaps widened.'}`
    ]);

    const dims: Array<{ key: GroupGapRow['dimension']; title: string }> = [
      { key: 'disadvantaged', title: 'Disadvantaged vs Non-Disadvantaged' },
      { key: 'sex', title: 'Sex (Male vs Female)' },
      { key: 'sen', title: 'SEN Status' },
      { key: 'priorAttainment', title: 'Prior Attainment (KS2 Bands)' },
      { key: 'ethnicity', title: 'Ethnicity' }
    ];

    for (const d of dims) {
      const rows = analysis.groupGaps.filter(g => g.dimension === d.key);
      if (rows.length === 0) continue;
      addSubheading(d.title);
      const head: CellInput[][] = [
        [
          cell('Group'),
          cell('n (A/B)', { halign: 'right' }),
          cell('A8 (A -> B)', { halign: 'right' }),
          cell('P8 (B)', { halign: 'right' }),
          cell('E&M 4+', { halign: 'right' }),
          cell('E&M 5+', { halign: 'right' }),
          cell('Att. %', { halign: 'right' }),
          cell('A8 Gap (A -> B)', { halign: 'right' }),
          cell('Trend', { halign: 'center' })
        ]
      ];
      const body: CellInput[][] = rows.map(r => {
        if (r.suppressedB) {
          return [
            cell(r.groupLabel, { fontStyle: 'bold' }),
            cell(`${r.nA}/${r.nB}`, { halign: 'right' }),
            { content: pdfText(suppText), colSpan: 7, styles: { halign: 'center', textColor: COLORS.slate500 } }
          ];
        }
        const trendTone = r.gapStatus === 'Closing' ? 1 : r.gapStatus === 'Widening' ? -1 : r.gapStatus === 'Stable' ? 0 : null;
        return [
          cell(r.groupLabel, { fontStyle: 'bold' }),
          cell(`${r.nA}/${r.nB}`, { halign: 'right' }),
          cell(`${fmt(r.a8A, 1)} -> ${fmt(r.a8B, 1)}`, { halign: 'right' }),
          cell(fmt(r.p8B, 2, true), { halign: 'right' }),
          cell(fmtPct(r.em4B), { halign: 'right' }),
          cell(fmtPct(r.em5B), { halign: 'right' }),
          cell(fmtPct(r.attB), { halign: 'right' }),
          cell(r.isComparator ? 'Comparator' : `${fmt(r.gapA8_A, 1, true)} -> ${fmt(r.gapA8_B, 1, true)}`, { halign: 'right' }),
          trendTone !== null
            ? ragCell(r.gapStatus, trendTone, { neutralBand: 0, halign: 'center' })
            : cell(r.gapStatus, { halign: 'center', textColor: COLORS.slate500 })
        ];
      });
      runTable(head, body, { fontSize: 7.3, cellPadding: 1.4 });
    }

    if (sel.includeCharts) {
      addChartBlock(`Subject x Group Residual Heatmap (${labelB})`, heatmapResPng, heatmapResSvg, 84);
      addChartBlock(`Subject x Group Average Grade Heatmap (${labelB})`, heatmapGradePng, heatmapGradeSvg, 84);
    }
  }

  // =========================================================================
  // 5. PROGRESS, PRIOR ATTAINMENT (KS2) & P8 DISTRIBUTION
  // =========================================================================
  if (numProg !== null) {
    addSectionHeader(numProg, 'Progress, Prior Attainment (KS2) & P8 Distribution', true);

    addNarrativeBox(
      [
        `Mock-Derived Progress 8 Caveat: Progress 8 figures are internal mock estimates based on ${analysis.p8CountB} students with valid KS2 prior attainment scores (${analysis.noKs2ExcludedCountB} student(s) in ${labelB} and ${analysis.noKs2ExcludedCountA} in ${labelA} have no KS2 data and are excluded). These are not validated DfE performance measures.`
      ],
      'amber'
    );

    addSubheading('Estimated Progress 8 by Prior Attainment Band & Subgroup');
    const fmtCell = (c: { p8B: number | null; suppressed: boolean }) =>
      c.suppressed ? cell(suppText, { halign: 'center', textColor: COLORS.slate500 }) : ragCell(fmt(c.p8B, 2, true), c.p8B, { neutralBand: 0.05 });

    runTable(
      [
        [
          cell('Prior KS2 Band'),
          cell('n (B)', { halign: 'right' }),
          cell('P8 (A)', { halign: 'right' }),
          cell('P8 (B)', { halign: 'right' }),
          cell('Disadv P8', { halign: 'right' }),
          cell('Non-Disadv P8', { halign: 'right' }),
          cell('SEN P8', { halign: 'right' }),
          cell('Male P8', { halign: 'right' }),
          cell('Female P8', { halign: 'right' })
        ]
      ],
      analysis.p8ByPriorAndGroup.map(row => [
        cell(`${row.band} KS2`, { fontStyle: 'bold' }),
        cell(String(row.all.n), { halign: 'right' }),
        cell(fmt(row.all.p8A, 2, true), { halign: 'right' }),
        fmtCell(row.all),
        fmtCell(row.disadvantaged),
        fmtCell(row.nonDisadvantaged),
        fmtCell(row.sen),
        fmtCell(row.male),
        fmtCell(row.female)
      ]),
      { fontSize: 7.3, cellPadding: 1.5 }
    );

    if (sel.includeCharts) {
      addChartBlock(`KS2 Average Scaled Score vs Attainment 8 (${labelB})`, ks2ScatterPng, ks2ScatterSvg, 78);
      addChartBlock(`Progress 8 Distribution Histogram (${labelA} vs ${labelB})`, p8HistPng, p8HistSvg, 74);
    }

    // P8 Bin Breakdown Table
    const totalHistA = analysis.p8Histogram.reduce((s, b) => s + b.countA, 0);
    const totalHistB = analysis.p8Histogram.reduce((s, b) => s + b.countB, 0);
    addSubheading('Progress 8 Distribution Breakdown (Counts & Cohort Share)');
    runTable(
      [
        [
          cell('P8 Band'),
          cell(`n (${labelA})`, { halign: 'right' }),
          cell(`% (${labelA})`, { halign: 'right' }),
          cell(`n (${labelB})`, { halign: 'right' }),
          cell(`% (${labelB})`, { halign: 'right' }),
          cell('Student Shift', { halign: 'right' })
        ]
      ],
      analysis.p8Histogram.map(b => [
        cell(b.label, { fontStyle: 'bold' }),
        cell(String(b.countA), { halign: 'right' }),
        cell(totalHistA > 0 ? `${((b.countA / totalHistA) * 100).toFixed(1)}%` : '-', { halign: 'right' }),
        cell(String(b.countB), { fontStyle: 'bold', halign: 'right' }),
        cell(totalHistB > 0 ? `${((b.countB / totalHistB) * 100).toFixed(1)}%` : '-', { halign: 'right' }),
        cell(`${b.countB - b.countA > 0 ? '+' : ''}${b.countB - b.countA}`, { halign: 'right' })
      ]),
      { fontSize: 7.3, cellPadding: 1.4 }
    );
  }

  // =========================================================================
  // 6. STUDENT MOVEMENT & TRANSITION MATRICES
  // =========================================================================
  if (numMove !== null) {
    addSectionHeader(numMove, 'Student Movement & Transition Matrices (Matched Cohort)', true);

    renderTransitionMatrixPdf(analysis.a8TransitionMatrix);
    renderTransitionMatrixPdf(analysis.emTransitionMatrix);

    if (sel.includeStudentLists) {
      renderStudentListPdf(
        'Top 15 Improvers by Attainment 8',
        analysis.biggestImproversByA8.slice(0, 15),
        'Subject Shifts',
        p => `P8 diff ${fmt(p.p8Delta, 2, true)} | ${p.subjectsImproved} up, ${p.subjectsDropped} down`
      );
      renderStudentListPdf(
        'Top 15 Decliners by Attainment 8',
        analysis.biggestDeclinersByA8.slice(0, 15),
        'Subject Shifts',
        p => `P8 diff ${fmt(p.p8Delta, 2, true)} | ${p.subjectsImproved} up, ${p.subjectsDropped} down`
      );
    } else {
      addMutedNote('Individual improver and decliner student lists are hidden (counts-only governance mode). Enable "Include individual student lists" before exporting to include them.');
    }
  }

  // =========================================================================
  // 7. BORDERLINE COHORTS & POTENTIAL HEADLINE LIFT
  // =========================================================================
  if (numBord !== null) {
    addSectionHeader(numBord, 'Borderline Cohorts & Potential Headline Lift', true);

    const bl = analysis.borderlineLists;
    const pctCohort = (n: number) => (totalB > 0 ? `${((n / totalB) * 100).toFixed(1)}%` : '0.0%');
    const liftStr = (n: number, metric: string) =>
      `Converting all raises ${metric} by +${totalB > 0 ? ((n / totalB) * 100).toFixed(1) : '0.0'} pp`;

    addNarrativeBox([
      `High-leverage intervention cohorts in ${labelB}: These four groups represent the fastest levers to shift whole-school headlines and remove acute barriers before final examinations.`
    ]);

    runTable(
      [
        [
          cell('Borderline Cohort'),
          cell('Students', { halign: 'right' }),
          cell('% of Cohort', { halign: 'right' }),
          cell('Potential Whole-School Headline Impact')
        ]
      ],
      [
        [cell('E&M 4+ - One grade away', { fontStyle: 'bold' }), cell(String(bl.em4OneAway.length), { fontStyle: 'bold', halign: 'right' }), cell(pctCohort(bl.em4OneAway.length), { halign: 'right' }), cell(liftStr(bl.em4OneAway.length, 'E&M 4+'))],
        [cell('E&M 5+ - One grade away', { fontStyle: 'bold' }), cell(String(bl.em5OneAway.length), { fontStyle: 'bold', halign: 'right' }), cell(pctCohort(bl.em5OneAway.length), { halign: 'right' }), cell(liftStr(bl.em5OneAway.length, 'E&M 5+'))],
        [cell('EBacc 9-4 - One subject away', { fontStyle: 'bold' }), cell(String(bl.ebacc4OneAway.length), { fontStyle: 'bold', halign: 'right' }), cell(pctCohort(bl.ebacc4OneAway.length), { halign: 'right' }), cell(liftStr(bl.ebacc4OneAway.length, 'EBacc 9-4'))],
        [cell('Multiple U / X grades (2+ entries)', { fontStyle: 'bold' }), ragCell(String(bl.multipleUX.length), bl.multipleUX.length > 0 ? -1 : 1, { neutralBand: 0 }), cell(pctCohort(bl.multipleUX.length), { halign: 'right' }), cell('Urgent audit to separate non-attendance (X) from tiering/access gaps (U)')]
      ],
      { fontSize: 7.7 }
    );

    if (sel.includeStudentLists) {
      renderStudentListPdf(
        'E&M 4+ One Grade Away',
        bl.em4OneAway,
        'Borderline Detail',
        p => p.oneAwayEm4Reason || 'English/Maths at grade 3'
      );
      renderStudentListPdf(
        'E&M 5+ One Grade Away',
        bl.em5OneAway,
        'Borderline Detail',
        p => p.oneAwayEm5Reason || 'English/Maths at grade 4'
      );
      renderStudentListPdf(
        'EBacc 9-4 One Subject Away',
        bl.ebacc4OneAway,
        'Missing Pillar',
        p => p.oneAwayEbacc4Reason || '1 EBacc pillar at grade 3'
      );
      renderStudentListPdf(
        'Multiple U / X Grades (2+ Entries)',
        bl.multipleUX,
        'U / X Breakdown',
        p => p.multipleUXDetail || `${p.b.uCount} U, ${p.b.xCount} X`
      );
    } else {
      addMutedNote('Individual student names are excluded (counts-only governance mode). Tick "Include individual student lists" before exporting to include named or Admission Number action lists.');
    }
  }

  // =========================================================================
  // 8. ATTENDANCE, ATTAINMENT & PERSISTENT ABSENCE DEEP DIVE
  // =========================================================================
  if (numAtt !== null) {
    addSectionHeader(numAtt, 'Attendance, Attainment & Persistent Absence Deep Dive', true);

    const pa = analysis.paOverlap;
    const highBand = analysis.attendanceBands.find(b => b.band.includes('96'));
    const paBand = analysis.attendanceBands.find(b => b.band.includes('<'));
    const attGapMsg =
      highBand && !highBand.suppressedB && paBand && !paBand.suppressedB && highBand.a8B !== null && paBand.a8B !== null
        ? `Students with >=96% attendance averaged Attainment 8 of ${fmt(highBand.a8B, 1)} (${fmtPct(highBand.em4B)} E&M 4+), compared with ${fmt(paBand.a8B, 1)} (${fmtPct(paBand.em4B)} E&M 4+) for persistently absent students (<90%) — a gap of ${(highBand.a8B - paBand.a8B).toFixed(1)} A8 points.`
        : `Compare Attainment 8, P8, and E&M thresholds across attendance bands below (bands with n < ${settings.suppressionThreshold} are suppressed).`;

    addNarrativeBox([
      attGapMsg,
      `Persistent Absence (<90%): Moved from ${fmtPct(pa.paPctA)} (${pa.paCountA} pupils) in ${labelA} to ${fmtPct(pa.paPctB)} (${pa.paCountB} pupils) in ${labelB}. Between snapshots, ${pa.newlyPaIds.length} student(s) newly dropped into PA while ${pa.recoveredFromPaIds.length} recovered above 90%. Among PA students, ${fmtPct(pa.paDisadvantagedPct)} are Disadvantaged and ${fmtPct(pa.paSenPct)} have SEN.`
    ]);

    runTable(
      [
        [
          cell('Attendance Band'),
          cell('n (A/B)', { halign: 'right' }),
          cell('A8 (A -> B)', { halign: 'right' }),
          cell('A8 Diff', { halign: 'right' }),
          cell('P8 (B)', { halign: 'right' }),
          cell('E&M 4+ (B)', { halign: 'right' }),
          cell('E&M 5+ (B)', { halign: 'right' })
        ]
      ],
      analysis.attendanceBands.map(b => {
        if (b.suppressedB) {
          return [
            cell(b.band, { fontStyle: 'bold' }),
            cell(`${b.nA}/${b.nB}`, { halign: 'right' }),
            { content: pdfText(suppText), colSpan: 5, styles: { halign: 'center', textColor: COLORS.slate500 } }
          ];
        }
        const a8Delta = b.a8A !== null && b.a8B !== null ? b.a8B - b.a8A : null;
        return [
          cell(b.band, { fontStyle: 'bold' }),
          cell(`${b.nA}/${b.nB}`, { halign: 'right' }),
          cell(`${fmt(b.a8A, 1)} -> ${fmt(b.a8B, 1)}`, { halign: 'right' }),
          ragCell(fmt(a8Delta, 1, true), a8Delta, { neutralBand: 0.25 }),
          ragCell(fmt(b.p8B, 2, true), b.p8B, { neutralBand: 0.05 }),
          cell(fmtPct(b.em4B), { halign: 'right' }),
          cell(fmtPct(b.em5B), { halign: 'right' })
        ];
      }),
      { fontSize: 7.5 }
    );

    if (sel.includeCharts) {
      addChartBlock(`Attendance % vs Attainment 8 (${labelB})`, attScatterPng, attScatterSvg, 80);
    }
  }

  // =========================================================================
  // 9. TUTOR GROUP COMPARISON
  // =========================================================================
  if (numTutor !== null) {
    addSectionHeader(numTutor, 'Tutor Group Comparison', true);

    const unsuppTutors = analysis.tutorGroups.filter(t => !t.suppressed && t.a8B !== null);
    const topTutor = [...unsuppTutors].sort((a, b) => (b.a8B ?? -1) - (a.a8B ?? -1))[0];
    const lowTutor = [...unsuppTutors].sort((a, b) => (a.a8B ?? 999) - (b.a8B ?? 999))[0];
    addNarrativeBox([
      `Pastoral group overview across ${analysis.tutorGroups.length} tutor groups in ${labelB}. ${topTutor && lowTutor ? `Highest unsuppressed Attainment 8: ${topTutor.tutorGroup} (${fmt(topTutor.a8B, 1)}, attendance ${fmtPct(topTutor.attB)}). Lowest: ${lowTutor.tutorGroup} (${fmt(lowTutor.a8B, 1)}, attendance ${fmtPct(lowTutor.attB)}).` : 'Small tutor groups below the suppression threshold are masked.'}`
    ]);

    runTable(
      [
        [
          cell('Tutor Group'),
          cell('n (B)', { halign: 'right' }),
          cell('A8 (A -> B)', { halign: 'right' }),
          cell('A8 Diff', { halign: 'right' }),
          cell('P8 (B)', { halign: 'right' }),
          cell('E&M 4+ (B)', { halign: 'right' }),
          cell('E&M 5+ (B)', { halign: 'right' }),
          cell('EBacc APS', { halign: 'right' }),
          cell('Att. %', { halign: 'right' }),
          cell('U/X %', { halign: 'right' })
        ]
      ],
      analysis.tutorGroups.map(tg => {
        if (tg.suppressed) {
          return [
            cell(tg.tutorGroup, { fontStyle: 'bold' }),
            cell(String(tg.nB), { halign: 'right' }),
            { content: pdfText(suppText), colSpan: 8, styles: { halign: 'center', textColor: COLORS.slate500 } }
          ];
        }
        return [
          cell(tg.tutorGroup, { fontStyle: 'bold' }),
          cell(String(tg.nB), { halign: 'right' }),
          cell(`${fmt(tg.a8A, 1)} -> ${fmt(tg.a8B, 1)}`, { halign: 'right' }),
          ragCell(fmt(tg.a8Delta, 2, true), tg.a8Delta, { neutralBand: 0.25 }),
          cell(fmt(tg.p8B, 2, true), { halign: 'right' }),
          cell(fmtPct(tg.em4B), { halign: 'right' }),
          cell(fmtPct(tg.em5B), { halign: 'right' }),
          cell(fmt(tg.ebaccApsB, 2), { halign: 'right' }),
          cell(fmtPct(tg.attB), { halign: 'right' }),
          cell(fmtPct(tg.uxPctB), { halign: 'right' })
        ];
      }),
      { fontSize: 7.2, cellPadding: 1.4 }
    );
  }

  // =========================================================================
  // 10. LEADERSHIP LINES OF ENQUIRY & RECOMMENDED NEXT STEPS
  // =========================================================================
  if (numNext !== null) {
    addSectionHeader(numNext, 'Leadership Lines of Enquiry & Recommended Next Steps', true);

    const negFlagged = analysis.subjects.filter(s => s.residualFlagged && (s.residualDelta ?? 0) < 0);
    const posFlagged = analysis.subjects.filter(s => s.residualFlagged && (s.residualDelta ?? 0) > 0);
    const wideningGaps = analysis.groupGaps.filter(g => g.gapStatus === 'Widening');

    addNarrativeBox([
      'These evidence-led lines of enquiry are generated directly from the active cohort and filter state to structure SLT meetings, HoD line management, and pastoral reviews.'
    ]);

    const actions: Array<[string, string]> = [
      [
        '1. Curriculum Line Management',
        negFlagged.length > 0
          ? `Subject residuals fell sharply in ${negFlagged.map(f => `${f.subject} (${fmt(f.residualDelta, 2, true)})`).join(', ')}. Audit mock paper difficulty, tiering, grade boundaries, and teaching consistency.`
          : `No subjects fell past the -${settings.residualFlagThreshold.toFixed(2)} residual flag. Focus department reviews on subjects with persistently negative residuals below -0.30.`
      ],
      [
        '2. Replicating Bright Spots',
        posFlagged.length > 0
          ? `Capture and share what drove positive residual gains in ${posFlagged.map(f => `${f.subject} (${fmt(f.residualDelta, 2, true)})`).join(', ')} across middle leadership meetings.`
          : `Share effective revision and assessment routines from the highest positive-residual departments across the curriculum.`
      ],
      [
        '3. Equity & Inclusion Intervention',
        wideningGaps.length > 0
          ? `Attainment 8 gaps widened for ${wideningGaps.map(g => `${g.groupLabel} vs ${g.comparatorLabel} (${fmt(g.gapA8_A, 1, true)} -> ${fmt(g.gapA8_B, 1, true)})`).join('; ')}. Review Wave 1 teaching, attendance barriers, and targeted tutoring allocation.`
          : `Monitor Disadvantaged and SEN outcomes weekly to sustain closing equity gaps ahead of the next assessment window.`
      ],
      [
        '4. High-Leverage Borderline Conversion',
        `Assign named curriculum and pastoral owners for the ${analysis.borderlineLists.em4OneAway.length} students one grade below E&M 4+, ${analysis.borderlineLists.em5OneAway.length} one grade below E&M 5+, and ${analysis.borderlineLists.ebacc4OneAway.length} one pillar short of EBacc 9-4.`
      ],
      [
        '5. Attendance & PA Alignment',
        `Align pastoral attendance plans with academic catch-up for the ${analysis.paOverlap.paCountB} persistently absent students (${fmtPct(analysis.paOverlap.paDisadvantagedPct)} Disadvantaged, ${fmtPct(analysis.paOverlap.paSenPct)} SEN), prioritising the ${analysis.paOverlap.newlyPaIds.length} students who newly dropped below 90%.`
      ],
      [
        '6. Assessment Completion & U/X Audit',
        `Audit the ${analysis.borderlineLists.multipleUX.length} students with 2+ U/X grades to separate missed mock papers (X) requiring catch-up sittings from curriculum/tiering gaps (U).`
      ]
    ];

    runTable(
      [[cell('Leadership Priority'), cell('Evidence-Led Enquiry & Recommended Action')]],
      actions.map(([p, d]) => [cell(p, { fontStyle: 'bold' }), cell(d)]),
      { fontSize: 7.9, cellPadding: 2.2, columnStyles: { 0: { cellWidth: 52 } } }
    );
  }

  // =========================================================================
  // 11. DATA QUALITY & METHODOLOGY APPENDIX
  // =========================================================================
  if (numDq !== null) {
    addSectionHeader(numDq, 'Data Quality & Methodology Appendix', true);

    const dq = analysis.dataQuality;
    const btecLine = Object.entries(settings.btecPoints)
      .map(([k, v]) => `${k}=${v}`)
      .join(', ');

    addSubheading('Methodology & Calculation Rules');
    runTable(
      [[cell('Rule / Audit Area'), cell('Definition & Active Cohort Detail')]],
      [
        [cell('Cohort matching', { fontStyle: 'bold' }), cell(`Matched strictly by Admission Number (${dq.matchedCount} matched, ${dq.leavers.length} leaver(s) in ${labelA} only, ${dq.joiners.length} joiner(s) in ${labelB} only).`)],
        [cell('Progress 8 caveat', { fontStyle: 'bold' }), cell(`Internal estimates from mock broadsheets, not validated DfE measures. Students without KS2 data (${dq.missingKs2B.length} in B, ${dq.missingKs2A.length} in A) are excluded.`)],
        [cell('Subject residual formula', { fontStyle: 'bold' }), cell(`Student subject grade minus the mean of all their other valid subject grades. Flag threshold: +/-${settings.residualFlagThreshold.toFixed(2)}.`)],
        [cell('Combined Science double award', { fontStyle: 'bold' }), cell('Average points = mean of the two grades (e.g. 6-5 = 5.5); counts as two grades; % 4+ uses the higher grade and % 4-4+ is reported separately.')],
        [cell('BTEC / Tech Award points', { fontStyle: 'bold' }), cell(btecLine)],
        [cell('Grade codes (U, X, Blank)', { fontStyle: 'bold' }), cell('U = entered, ungraded (0 points, included in averages). X = absent/no result (excluded from averages, counted and reported). Blank = not entered.')],
        [cell('Suppression rule', { fontStyle: 'bold' }), cell(`Any subgroup with n < ${settings.suppressionThreshold} is suppressed and displayed as "${suppText}".`)],
        [cell('Single-snapshot subjects', { fontStyle: 'bold' }), cell(dq.singleSnapshotSubjects.length === 0 ? 'None — all subjects present in both snapshots.' : dq.singleSnapshotSubjects.map(x => `${x.subject} (${x.presentIn})`).join(', '))],
        [cell('Unrecognised grade tokens', { fontStyle: 'bold' }), cell(dq.unrecognisedGrades.length === 0 ? '0 — all grade tokens parsed cleanly.' : `${dq.unrecognisedGrades.length} unrecognised token(s) excluded from averages.`)]
      ],
      { fontSize: 7.4, cellPadding: 1.7, columnStyles: { 0: { cellWidth: 48 } } }
    );

    addSubheading('Per-Subject Absent ("X") & Blank Entry Audit');
    runTable(
      [
        [
          cell('Subject'),
          cell('Snapshots', { halign: 'center' }),
          cell('X Count (A)', { halign: 'right' }),
          cell('X Count (B)', { halign: 'right' }),
          cell('Blank (A)', { halign: 'right' }),
          cell('Blank (B)', { halign: 'right' })
        ]
      ],
      [...analysis.subjects]
        .sort((a, b) => a.subject.localeCompare(b.subject))
        .map(s => [
          cell(s.subject, { fontStyle: 'bold' }),
          cell(s.inA && s.inB ? 'A & B' : s.inB ? 'B only' : 'A only', { halign: 'center' }),
          s.a.xCount > 0 ? ragCell(String(s.a.xCount), 0, { neutralBand: 0 }) : cell('0', { halign: 'right' }),
          s.b.xCount > 0 ? ragCell(String(s.b.xCount), 0, { neutralBand: 0 }) : cell('0', { halign: 'right' }),
          cell(String(s.a.blankCount), { halign: 'right' }),
          cell(String(s.b.blankCount), { halign: 'right' })
        ]),
      { fontSize: 7.2, cellPadding: 1.4 }
    );
  }

  // =========================================================================
  // RUNNING HEADERS & PAGE NUMBERS ON EVERY PAGE
  // =========================================================================
  const totalPages = doc.getNumberOfPages();
  for (let p = 1; p <= totalPages; p += 1) {
    doc.setPage(p);
    const curW = doc.internal.pageSize.getWidth();
    const curH = doc.internal.pageSize.getHeight();

    // Running header on all non-cover pages (or all pages if cover disabled)
    if (!sel.coverAndContents || p > 1) {
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.5);
      doc.setTextColor(...COLORS.brandGreen);
      doc.text('DIXONS UNITY ACADEMY  |  SLT Whole-School Broadsheet Report', marginX, 9.5);
      doc.setFont('helvetica', 'normal');
      doc.setTextColor(...COLORS.slate500);
      doc.text(pdfText(`${labelA} -> ${labelB}`), curW - marginX, 9.5, { align: 'right' });
      doc.setDrawColor(...COLORS.slate200);
      doc.setLineWidth(0.3);
      doc.line(marginX, 11.2, curW - marginX, 11.2);
    }

    // Running footer on every page
    doc.setDrawColor(...COLORS.slate200);
    doc.setLineWidth(0.3);
    doc.line(marginX, curH - 11.5, curW - marginX, curH - 11.5);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7.3);
    doc.setTextColor(...COLORS.slate500);
    doc.text(
      pdfText(`Confidential - Contains pupil data | Browser-only export (${ukDateToday})`),
      marginX,
      curH - 7.5
    );
    doc.text(`Page ${p} of ${totalPages}`, curW - marginX, curH - 7.5, { align: 'right' });
  }

  return doc;
}

export async function buildSltPdfBuffer(options: BuildSltPdfOptions): Promise<Buffer> {
  const doc = await buildSltPdfDocument(options);
  const arrayBuffer = doc.output('arraybuffer');
  return Buffer.from(arrayBuffer);
}

export async function exportSltPdf(options: BuildSltPdfOptions): Promise<string> {
  const doc = await buildSltPdfDocument(options);
  const safeA = options.analysis.snapshotALabel.replace(/[^a-z0-9]+/gi, '_').slice(0, 20);
  const safeB = options.analysis.snapshotBLabel.replace(/[^a-z0-9]+/gi, '_').slice(0, 20);
  const fileName = `SLT_Report_${safeA}_vs_${safeB}.pdf`;

  const blob = doc.output('blob');
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    a.remove();
    URL.revokeObjectURL(url);
  }, 1000);

  return fileName;
}
