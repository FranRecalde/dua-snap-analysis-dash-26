/**
 * PowerPoint (.pptx) Export Generator using PptxGenJS
 * Runs completely client-side in the browser.
 * Generates an executive 4:3 presentation adhering strictly to Dixons Unity Academy styling,
 * with Green/Amber/Red RAG shading, minimal slide headings, rich Speaker Notes,
 * and strict OOXML sanitization so PowerPoint opens without repair prompts.
 */

import pptxgen from 'pptxgenjs';
import {
  computeHeadlines, calculateClassBreakdown, calculateDistanceBreakdownByClass,
  getFarthestFromGrade5ByClass,
  calculateStudentGroupsBreakdown
} from './stats.js';
import { calculateMovementMatrix, calculateNewClassProfiles, calculateBalanceFlags } from './movementStats.js';
import { generateSuggestedActions } from './actions.js';
import { generateQlaActions } from './qlaActions.js';
import {
  calculateCohortTierHighlights, calculateClassPaperMatrix, calculateQuestionStats,
  calculateQuestionHeatmap, calculateClassReport, calculateStudentSkillProfiles,
  calculateGrade4sByWeakestPaper
} from './qlaStats.js';
import { createStudentNameRedactor, qlaPrintTiers } from './pdfExport.js';
import { formatDelta } from './snapshotComparison.js';
import { appendTop10IndividualProgressSlidesToPptx } from './individualProgressExport.js';
import {
  PPTX_COLORS,
  PPTX_FOOTER,
  getRagTone,
  makeHeaderCell,
  makeBodyCell,
  makeRagCell,
  makeThresholdRagCell,
  saveSanitizedPptx,
  stripIllegalXmlChars
} from './pptxSanitizer.js';

const COLORS = PPTX_COLORS;
const FONT_TITLE = 'Calibri';
const FONT_BODY = 'Calibri';
const FOOTER = PPTX_FOOTER;

// 4:3 slide geometry: 10.0" wide x 7.5" tall
const SLIDE_LEFT = 0.45;
const SLIDE_WIDTH = 9.1;
const CONTENT_TOP = 0.78;
const FOOTER_Y = 7.05;
const MAX_TABLE_BOTTOM = 6.82; // Safely above confidential footer at 7.05"

function addSafeText(slide, value, x, y, w, h, options = {}) {
  const text = stripIllegalXmlChars(value);
  let size = options.fontSize || 12;
  const minSize = options.minFontSize || 8;
  while (size > minSize) {
    const charsPerLine = Math.max(1, Math.floor(w * 72 / (size * 0.56)));
    const neededLines = text.split('\n').reduce((sum, line) => sum + Math.max(1, Math.ceil(line.length / charsPerLine)), 0);
    if (neededLines * size * 1.25 <= h * 72) break;
    size--;
  }
  slide.addText(text, {
    x, y, w, h,
    fontFace: FONT_BODY,
    valign: 'middle',
    margin: 0,
    fit: 'shrink',
    ...options,
    fontSize: size
  });
}

function cellText(cell) {
  if (cell && typeof cell === 'object' && 'text' in cell) {
    return String(cell.text ?? '');
  }
  return String(cell ?? '');
}

function normalizeTableRow(row, rowIdx, { isHeader = false } = {}) {
  const zebra = rowIdx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
  return row.map((cell, colIdx) => {
    if (cell && typeof cell === 'object' && 'text' in cell) {
      return {
        ...cell,
        text: stripIllegalXmlChars(cell.text),
        options: {
          valign: 'middle',
          ...(cell.options || {})
        }
      };
    }
    if (isHeader) {
      return makeHeaderCell(cell, { align: colIdx === 0 ? 'left' : 'center' });
    }
    return makeBodyCell(cell, { align: colIdx === 0 ? 'left' : 'center', fillColor: zebra });
  });
}

/**
 * Paginates table slides across 4:3 geometry (10" x 7.5") with min 10-12pt font,
 * RAG cell support, minimal slide title, and rich Speaker Notes.
 */
function addPagedTable(pres, title, headers, rows, widths, rowsPerSlide = 14, notesText = '', options = {}) {
  const fontSize = options.fontSize || 10.5;
  const titleFontSize = options.titleFontSize || 18;
  const forceSingleSlide = Boolean(options.forceSingleSlide);
  const cellMargin = options.margin !== undefined ? options.margin : (fontSize >= 15 ? 0.025 : 0.03);
  const maxBodyHeight = MAX_TABLE_BOTTOM - CONTENT_TOP; // ~6.04 inches in 4:3

  // Scale widths cleanly to fill SLIDE_WIDTH (9.1") while preserving ratios
  const rawTotalW = widths.reduce((sum, w) => sum + w, 0) || SLIDE_WIDTH;
  const scaledWidths = widths.map(w => Number(((w / rawTotalW) * SLIDE_WIDTH).toFixed(3)));

  const estimateRowHeight = (row, fs, minH) => Math.max(minH, ...row.map((cell, index) => {
    const colW = scaledWidths[index] || 1;
    const charsPerLine = Math.max(5, Math.floor((colW - cellMargin * 2 - 0.04) * 72 / (fs * 0.54)));
    const lines = Math.max(1, Math.ceil(cellText(cell).length / charsPerLine));
    return Number((lines * (fs * 0.0205) + 0.1).toFixed(3));
  }));

  const minHeaderH = fontSize >= 15 ? 0.50 : 0.36;
  const minBodyH = fontSize >= 15 ? 0.44 : 0.34;
  const headerH = estimateRowHeight(headers, fontSize, minHeaderH);
  const styledHeaderRow = normalizeTableRow(headers, 0, { isHeader: true });

  if (forceSingleSlide && rows.length > 0) {
    // Fit every row cleanly onto ONE single 4:3 slide above the confidential footer
    let fittedFont = fontSize;
    let bodyRowH = Number(((maxBodyHeight - Math.min(headerH, 0.40)) / rows.length).toFixed(3));
    if (bodyRowH < 0.30) {
      fittedFont = Math.min(fittedFont, 9.5);
    }
    const compactHeaderH = Math.min(0.40, estimateRowHeight(headers, fittedFont, 0.34));
    const availableForBody = maxBodyHeight - compactHeaderH;
    const perRowH = Number(Math.min(0.39, availableForBody / rows.length).toFixed(3));
    const heights = [compactHeaderH, ...rows.map(() => perRowH)];
    const totalH = Number(heights.reduce((sum, h) => sum + h, 0).toFixed(3));

    const slide = pres.addSlide();
    setupSlideHeaderAndFooter(slide, title, notesText, { titleFontSize });
    const styledRows = rows.map((r, idx) => normalizeTableRow(r, idx, { isHeader: false }));

    slide.addTable([styledHeaderRow, ...styledRows], {
      x: SLIDE_LEFT,
      y: CONTENT_TOP,
      w: SLIDE_WIDTH,
      h: Math.min(totalH, maxBodyHeight),
      colW: scaledWidths,
      rowH: heights,
      margin: 0.02,
      fontFace: FONT_BODY,
      fontSize: fittedFont,
      color: COLORS.textDark,
      border: { type: 'solid', color: COLORS.borderGray, pt: 0.5 },
      autoPage: false,
      valign: 'middle',
      fill: { color: COLORS.white }
    });
    return;
  }

  const pages = [];
  let pageRows = [];
  let pageHeights = [];
  let usedHeight = headerH;

  for (const row of rows) {
    const height = estimateRowHeight(row, fontSize, minBodyH);
    if (pageRows.length && (pageRows.length >= rowsPerSlide || usedHeight + height > maxBodyHeight)) {
      pages.push({ rows: pageRows, heights: pageHeights });
      pageRows = [];
      pageHeights = [];
      usedHeight = headerH;
    }
    pageRows.push(row);
    pageHeights.push(height);
    usedHeight += height;
  }
  pages.push({ rows: pageRows, heights: pageHeights });

  for (let page = 0; page < pages.length; page++) {
    const slide = pres.addSlide();
    const slideTitle = pages.length > 1 ? `${title} (${page + 1} of ${pages.length})` : title;
    setupSlideHeaderAndFooter(slide, slideTitle, notesText, { titleFontSize });

    const part = pages[page];
    const styledRows = part.rows.map((r, idx) => normalizeTableRow(r, idx, { isHeader: false }));
    const heights = [headerH, ...part.heights];
    const totalH = Number(heights.reduce((sum, height) => sum + height, 0).toFixed(3));

    slide.addTable([styledHeaderRow, ...styledRows], {
      x: SLIDE_LEFT,
      y: CONTENT_TOP,
      w: SLIDE_WIDTH,
      h: Math.min(totalH, maxBodyHeight),
      colW: scaledWidths,
      rowH: heights,
      margin: cellMargin,
      fontFace: FONT_BODY,
      fontSize,
      color: COLORS.textDark,
      border: { type: 'solid', color: COLORS.borderGray, pt: 0.5 },
      autoPage: false,
      valign: 'middle',
      fill: { color: COLORS.white }
    });
  }
}

function fmt(value, digits = 1, suffix = '') {
  return value === null || value === undefined || Number.isNaN(value) ? '–' : `${Number(value).toFixed(digits)}${suffix}`;
}

/**
 * Add minimal single-line header, accent rule, confidential footer, and Speaker Notes to a 4:3 slide.
 */
function setupSlideHeaderAndFooter(slide, title, notesText = '', { titleFontSize = 18 } = {}) {
  const isLargeTitle = titleFontSize >= 24;
  addSafeText(slide, title, SLIDE_LEFT, isLargeTitle ? 0.14 : 0.24, SLIDE_WIDTH, isLargeTitle ? 0.50 : 0.36, {
    fontSize: titleFontSize,
    bold: true,
    color: COLORS.darkGreen
  });

  slide.addShape('line', {
    x: SLIDE_LEFT,
    y: isLargeTitle ? 0.68 : 0.64,
    w: SLIDE_WIDTH,
    h: 0,
    line: { color: COLORS.accentGreen, width: 1.5 }
  });

  slide.addText(FOOTER, {
    x: SLIDE_LEFT,
    y: FOOTER_Y,
    w: SLIDE_WIDTH,
    h: 0.25,
    fontSize: 8.5,
    bold: true,
    color: COLORS.ragRed,
    fontFace: FONT_BODY,
    valign: 'middle'
  });

  if (notesText) {
    slide.addNotes(stripIllegalXmlChars(notesText));
  }
}

/**
 * Export PowerPoint Presentation (4:3, RAG shaded, Speaker Notes enabled)
 */
export function buildPowerPointPresentation({
  filteredRecords = [],
  allRecords = [],
  distanceRecords = filteredRecords,
  classListsData = null,
  comparisonData = null,
  analysisScopeLabel = '',
  loadedDocumentsSummary = '',
  qlaPapers = null,
  qlaAssessmentTitle = '',
  qlaFilters = {},
  qlaQuestionFilters = {},
  qlaActionThresholds = {},
  rawSnapshotRecords = allRecords,
  movementThresholds = {},
  options = {},
  snapshotName = 'Mock Exam Snapshot',
  filtersAppliedStr = 'All classes',
  ukDateToday = ''
}) {
  const pres = new pptxgen();
  pres.layout = 'LAYOUT_4x3';

  const isAnon = !!options.hideNames;
  const headlines = computeHeadlines(filteredRecords);
  const redact = isAnon ? createStudentNameRedactor([
    ...filteredRecords,
    ...allRecords,
    ...(classListsData?.allNewClassStudents || []),
    ...(classListsData?.inNewClassesNoMockResult || []),
    ...(comparisonData?.students || []),
    ...(comparisonData?.baselineOnly || []),
    ...(comparisonData?.currentOnly || []),
    ...(qlaPapers || []).flatMap(paper => paper.students || [])
  ]) : value => String(value ?? '');

  const ragLegendNote =
    'RAG colour key: Green = improved / strong performance, Amber = maintained / watch closely, Red = declined / priority concern.';

  // -------------------------------------------------------------
  // SLIDE 1: Title Slide (4:3)
  // -------------------------------------------------------------
  const titleSlide = pres.addSlide();

  titleSlide.addShape('rect', {
    x: SLIDE_LEFT,
    y: 0.85,
    w: SLIDE_WIDTH,
    h: 0.1,
    fill: { color: COLORS.accentGreen }
  });

  titleSlide.addText('DIXONS UNITY ACADEMY · HEADS OF DEPARTMENT', {
    x: SLIDE_LEFT,
    y: 1.2,
    w: SLIDE_WIDTH,
    h: 0.35,
    fontSize: 12,
    bold: true,
    color: COLORS.accentGreen,
    fontFace: FONT_TITLE,
    valign: 'middle',
    charSpacing: 1.5
  });

  titleSlide.addText('Class Snapshot Dashboard', {
    x: SLIDE_LEFT,
    y: 1.68,
    w: SLIDE_WIDTH,
    h: 0.78,
    fontSize: 36,
    bold: true,
    color: COLORS.darkGreen,
    fontFace: FONT_TITLE,
    valign: 'middle'
  });

  titleSlide.addShape('line', {
    x: SLIDE_LEFT,
    y: 2.6,
    w: SLIDE_WIDTH,
    h: 0,
    line: { color: COLORS.accentGreen, width: 2 }
  });

  titleSlide.addShape('rect', {
    x: SLIDE_LEFT,
    y: 2.95,
    w: SLIDE_WIDTH,
    h: 2.6,
    fill: { color: COLORS.cardBg },
    line: { color: COLORS.borderGray, width: 1 }
  });

  const privacyText = isAnon
    ? 'Student initials and class'
    : 'Standard class and student identifiers';

  addSafeText(titleSlide, analysisScopeLabel ? redact(analysisScopeLabel) : 'Snapshot dataset', SLIDE_LEFT + 0.25, 3.12, SLIDE_WIDTH - 0.5, 0.3,
    { fontSize: 11, bold: true, color: analysisScopeLabel ? COLORS.accentGreen : COLORS.textMuted });
  addSafeText(titleSlide, redact(snapshotName), SLIDE_LEFT + 0.25, 3.48, SLIDE_WIDTH - 0.5, 0.45,
    { fontSize: 18, bold: true, color: COLORS.darkGreen });
  addSafeText(titleSlide, redact(filtersAppliedStr), SLIDE_LEFT + 0.25, 4.02, SLIDE_WIDTH - 0.5, 0.45,
    { fontSize: 12, color: COLORS.textDark });
  if (loadedDocumentsSummary) {
    addSafeText(titleSlide, `Documents: ${redact(loadedDocumentsSummary)}`, SLIDE_LEFT + 0.25, 4.52, SLIDE_WIDTH - 0.5, 0.45,
      { fontSize: 10.5, color: COLORS.textBody });
  }
  addSafeText(titleSlide, `${ukDateToday || 'Today'} · ${privacyText}`, SLIDE_LEFT + 0.25, 5.05, SLIDE_WIDTH - 0.5, 0.3,
    { fontSize: 11, color: COLORS.textMuted });

  titleSlide.addText(FOOTER, {
    x: SLIDE_LEFT,
    y: FOOTER_Y,
    w: SLIDE_WIDTH,
    h: 0.25,
    fontSize: 8.5,
    bold: true,
    color: COLORS.ragRed,
    fontFace: FONT_BODY,
    valign: 'middle'
  });

  titleSlide.addNotes(
    stripIllegalXmlChars(
      `Class Snapshot Dashboard Presentation (4:3 format)\n` +
        `Snapshot: ${redact(snapshotName)}\n` +
        `${analysisScopeLabel ? `Scope: ${redact(analysisScopeLabel)}\n` : ''}` +
        `${loadedDocumentsSummary ? `Documents: ${redact(loadedDocumentsSummary)}\n` : ''}` +
        `Filters: ${redact(filtersAppliedStr)}\n` +
        `${ragLegendNote}`
    )
  );

  // -------------------------------------------------------------
  // SLIDE 2: Headline Summary
  // -------------------------------------------------------------
  if (options.headlines !== false) {
    const summarySlide = pres.addSlide();
    setupSlideHeaderAndFooter(
      summarySlide,
      'Executive Headline Summary',
      `Key mock assessment indicators at a glance for ${redact(snapshotName)}.\n` +
        `Processed ${headlines.total} assessment entries across ${headlines.classesCount} classes (${headlines.studentsCount} students). ` +
        `Cohort average grade: ${headlines.studentsCount ? fmt(headlines.averageScore) : 'N/A'}.`,
      { titleFontSize: 28 }
    );

    const cards = [
      { title: 'Total Assessment Entries', val: String(headlines.total), sub: 'Processed records' },
      { title: 'Classes Evaluated', val: String(headlines.classesCount), sub: 'Distinct teaching classes' },
      { title: 'Students', val: String(headlines.studentsCount), sub: 'Active cohort size' },
      { title: 'Average Grade', val: headlines.studentsCount ? fmt(headlines.averageScore) : '–', sub: 'Cohort mean' }
    ];

    const cardW = 2.12;
    const cardGap = 0.2;
    cards.forEach((card, idx) => {
      const cardX = SLIDE_LEFT + idx * (cardW + cardGap);
      summarySlide.addShape('rect', {
        x: cardX,
        y: 1.85,
        w: cardW,
        h: 2.8,
        fill: { color: COLORS.cardBg },
        line: { color: COLORS.borderGray, width: 1 }
      });

      summarySlide.addText(card.title, {
        x: cardX + 0.1,
        y: 2.08,
        w: cardW - 0.2,
        h: 0.5,
        fontSize: 11,
        bold: true,
        color: COLORS.textMuted,
        fontFace: FONT_TITLE,
        align: 'center',
        valign: 'middle'
      });

      summarySlide.addText(card.val, {
        x: cardX + 0.1,
        y: 2.75,
        w: cardW - 0.2,
        h: 0.85,
        fontSize: 30,
        bold: true,
        color: COLORS.darkGreen,
        fontFace: FONT_TITLE,
        align: 'center',
        valign: 'middle'
      });

      summarySlide.addText(card.sub, {
        x: cardX + 0.1,
        y: 3.9,
        w: cardW - 0.2,
        h: 0.4,
        fontSize: 10,
        color: COLORS.textMuted,
        fontFace: FONT_BODY,
        align: 'center',
        valign: 'middle'
      });
    });
  }

  // -------------------------------------------------------------
  // OVERVIEW & CLASS COMPARISON
  // -------------------------------------------------------------
  if (options.overview !== false && options.classComparison !== false) {
    const classes = calculateClassBreakdown(filteredRecords)
      .sort((a, b) => a.className.localeCompare(b.className, undefined, { numeric: true }));

    addPagedTable(
      pres,
      'Class comparison: attainment',
      ['Class', 'Students', 'Average', 'Median', '5+ %', '4+ %', '7+ %'],
      classes.map((c, idx) => {
        const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
        return [
          makeBodyCell(redact(c.className), { bold: true, fillColor: zebra }),
          makeBodyCell(String(c.students), { align: 'center', fillColor: zebra }),
          makeBodyCell(fmt(c.averageGrade, 2), { bold: true, align: 'center', fillColor: zebra }),
          makeBodyCell(fmt(c.medianGrade), { align: 'center', fillColor: zebra }),
          makeThresholdRagCell(fmt(c.pct5Plus, 1, '%'), c.pct5Plus, { greenMin: 50, amberMin: 30, fallbackFill: zebra }),
          makeThresholdRagCell(fmt(c.pct4Plus, 1, '%'), c.pct4Plus, { greenMin: 65, amberMin: 45, fallbackFill: zebra }),
          makeBodyCell(fmt(c.pct7Plus, 1, '%'), { align: 'center', fillColor: zebra })
        ];
      }),
      [1.60, 1.20, 1.25, 1.15, 1.30, 1.30, 1.30],
      11,
      `Class-by-class attainment summary for ${redact(snapshotName)}.\n` +
        `RAG shading on 5+ % (Green >= 50%, Amber 30–49.9%, Red < 30%) and 4+ % (Green >= 65%, Amber 45–64.9%, Red < 45%).`,
      { titleFontSize: 26, fontSize: 16 }
    );

    addPagedTable(
      pres,
      'Class comparison: progress and groups',
      ['Class', 'U', 'Progress', 'SEN Support %', 'Disadvantaged %', 'Attendance %'],
      classes.map((c, idx) => {
        const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
        return [
          makeBodyCell(redact(c.className), { bold: true, fillColor: zebra }),
          makeRagCell(String(c.uCount), c.uCount > 0 ? -c.uCount : 1, { fallbackFill: zebra }),
          makeRagCell(fmt(c.averageProgress, 2), c.averageProgress, { fallbackFill: zebra }),
          makeBodyCell(fmt(c.pctSENSupport, 1, '%'), { align: 'center', fillColor: zebra }),
          makeBodyCell(fmt(c.pctDisadvantaged, 1, '%'), { align: 'center', fillColor: zebra }),
          makeThresholdRagCell(fmt(c.averageAttendance, 1, '%'), c.averageAttendance, { greenMin: 95, amberMin: 90, fallbackFill: zebra })
        ];
      }),
      [1.55, 0.65, 1.30, 1.85, 2.00, 1.75],
      11,
      `Class progress and contextual profile for ${redact(snapshotName)}.\n` +
        `RAG shading: Progress (> 0 Green, 0 Amber, < 0 Red), U grades (0 Green, > 0 Red), Attendance (>= 95% Green, 90–94.9% Amber, < 90% Red).`,
      { titleFontSize: 26, fontSize: 16 }
    );

    const chartClasses = classes.filter(c => c.averageGrade !== null);
    for (let start = 0; start < Math.max(1, chartClasses.length); start += 10) {
      const part = chartClasses.slice(start, start + 10);
      const slide = pres.addSlide();
      const chartTitle = chartClasses.length > 10
        ? `Average grade by class (${start + 1}–${start + part.length})`
        : 'Average grade by class';
      setupSlideHeaderAndFooter(
        slide,
        chartTitle,
        `Mean GCSE grade by teaching class for ${redact(snapshotName)} (scale 0–9).`
      );
      if (part.length) {
        slide.addChart(pres.ChartType.bar, [{
          name: 'Average grade',
          labels: part.map(c => redact(c.className)),
          values: part.map(c => Number(c.averageGrade.toFixed(2)))
        }], {
          x: 0.65, y: 0.95, w: 8.7, h: 5.75,
          showLegend: false, showValue: true,
          catAxisLabelFontSize: 11, valAxisLabelFontSize: 10,
          valAxisMinVal: 0, valAxisMaxVal: 9,
          chartColors: [COLORS.accentGreen],
          showTitle: false, showBorder: false
        });
      } else {
        addSafeText(slide, 'No results match the active filters.', 1, 2.5, 8, 0.6, { fontSize: 15 });
      }
    }
  }

  // -------------------------------------------------------------
  // SNAPSHOT COMPARISON SLIDES (when 2 snapshots loaded) — RAG SHADED
  // -------------------------------------------------------------
  if (comparisonData && options.comparison !== false) {
    const compLabel = redact(`${comparisonData.meta?.baselineLabel || 'Baseline'} → ${comparisonData.meta?.currentLabel || 'Current'}`);
    const m = comparisonData.cohort?.matched;
    const t = comparisonData.cohort?.thresholds;

    if (m) {
      const compSummarySlide = pres.addSlide();
      setupSlideHeaderAndFooter(
        compSummarySlide,
        'Snapshot comparison: summary',
        `Matched-cohort comparison: ${compLabel}.\n` +
          `Matched students: ${comparisonData.meta?.matchedCount || 0} (${m.bothSatCount} sat both assessments).\n` +
          `Improved: ${m.improvedCount}, Maintained: ${m.maintainedCount}, Declined: ${m.declinedCount}.\n` +
          `${ragLegendNote}`
      );

      const avgRag = m.tooFew ? null : getRagTone(m.deltas?.averageGrade);
      const pct5Rag = m.tooFew ? null : getRagTone(m.deltas?.pct5Plus);
      const splitRag = m.bothSatCount > 0
        ? getRagTone(m.improvedCount - m.declinedCount)
        : null;

      const compCards = [
        {
          title: 'Matched (Sat Both)',
          val: String(m.bothSatCount),
          sub: `of ${comparisonData.meta?.matchedCount || 0} matched`,
          rag: null
        },
        {
          title: 'Avg Grade Change',
          val: m.tooFew ? 'Too few' : formatDelta(m.deltas?.averageGrade, 1),
          sub: m.tooFew ? '<5 matched' : `${fmt(m.baseline?.averageGrade, 1)} → ${fmt(m.current?.averageGrade, 1)} pts`,
          rag: avgRag
        },
        {
          title: '% Grade 5+ Change',
          val: m.tooFew ? 'Too few' : formatDelta(m.deltas?.pct5Plus, 1, ' pp'),
          sub: m.tooFew ? '<5 matched' : `${fmt(m.baseline?.pct5Plus, 1, '%')} → ${fmt(m.current?.pct5Plus, 1, '%')}`,
          rag: pct5Rag
        },
        {
          title: 'Improved / Same / Declined',
          val: `${m.improvedCount} / ${m.maintainedCount} / ${m.declinedCount}`,
          sub: m.bothSatCount > 0 ? `${fmt(m.pctImproved, 1, '%')} improved` : 'No paired results',
          rag: splitRag
        }
      ];

      const cardW = 2.12;
      const cardGap = 0.2;
      compCards.forEach((card, idx) => {
        const cardX = SLIDE_LEFT + idx * (cardW + cardGap);
        compSummarySlide.addShape('rect', {
          x: cardX, y: 0.95, w: cardW, h: 2.25,
          fill: { color: card.rag ? card.rag.fill : COLORS.cardBg },
          line: { color: card.rag ? card.rag.border : COLORS.borderGray, width: 1.25 }
        });
        addSafeText(compSummarySlide, card.title, cardX + 0.08, 1.08, cardW - 0.16, 0.44, {
          fontSize: 10.5, bold: true, color: card.rag ? card.rag.color : COLORS.textMuted, align: 'center'
        });
        addSafeText(compSummarySlide, card.val, cardX + 0.08, 1.62, cardW - 0.16, 0.72, {
          fontSize: 22, bold: true, color: card.rag ? card.rag.color : COLORS.darkGreen, align: 'center'
        });
        addSafeText(compSummarySlide, card.sub, cardX + 0.08, 2.48, cardW - 0.16, 0.5, {
          fontSize: 9.5, color: COLORS.textBody, align: 'center'
        });
      });

      if (t) {
        const crossingRows = [
          [
            makeHeaderCell('Benchmark gained'),
            makeHeaderCell('Students', { align: 'center' }),
            makeHeaderCell('Benchmark lost'),
            makeHeaderCell('Students', { align: 'center' })
          ],
          [
            makeBodyCell('Newly reached 5+', { bold: true }),
            makeRagCell(String(t.newlyReached5Plus), t.newlyReached5Plus > 0 ? 1 : 0),
            makeBodyCell('Dropped below 5', { bold: true }),
            makeRagCell(String(t.droppedBelow5), t.droppedBelow5 > 0 ? -1 : 1)
          ],
          [
            makeBodyCell('Newly reached 4+', { bold: true, fillColor: COLORS.zebraBg }),
            makeRagCell(String(t.newlyReached4Plus), t.newlyReached4Plus > 0 ? 1 : 0),
            makeBodyCell('Dropped below 4', { bold: true, fillColor: COLORS.zebraBg }),
            makeRagCell(String(t.droppedBelow4), t.droppedBelow4 > 0 ? -1 : 1)
          ],
          [
            makeBodyCell('Newly reached 7+', { bold: true }),
            makeRagCell(String(t.newlyReached7Plus), t.newlyReached7Plus > 0 ? 1 : 0),
            makeBodyCell('Dropped below 7', { bold: true }),
            makeRagCell(String(t.droppedBelow7), t.droppedBelow7 > 0 ? -1 : 1)
          ]
        ];
        compSummarySlide.addTable(crossingRows, {
          x: SLIDE_LEFT, y: 3.65, w: SLIDE_WIDTH, h: 2.32,
          colW: [3.35, 1.2, 3.35, 1.2],
          rowH: [0.46, 0.62, 0.62, 0.62],
          margin: 0.04,
          fontFace: FONT_BODY,
          fontSize: 12,
          color: COLORS.textDark,
          border: { type: 'solid', color: COLORS.borderGray, pt: 0.6 },
          fill: { color: COLORS.white },
          valign: 'middle',
          autoPage: false
        });
      }
    }

    const compClasses = comparisonData.classes || [];
    if (compClasses.length > 0) {
      const classRows = compClasses.map((c, idx) => {
        const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
        const netMovement = c.improvedCount - c.declinedCount;
        return [
          makeBodyCell(redact(c.className), { bold: true, fillColor: zebra }),
          makeBodyCell(`${c.bothSatCount}/${c.matchedCount}`, { align: 'center', fillColor: zebra }),
          makeBodyCell(c.tooFew ? 'Too few' : fmt(c.baselineAvgGrade, 1), { align: 'center', fillColor: zebra }),
          makeBodyCell(c.tooFew ? 'Too few' : fmt(c.currentAvgGrade, 1), { align: 'center', fillColor: zebra }),
          c.tooFew
            ? makeBodyCell('Too few', { align: 'center', fillColor: zebra, color: COLORS.textMuted })
            : makeRagCell(formatDelta(c.avgGradeDelta, 1), c.avgGradeDelta, { fallbackFill: zebra }),
          makeBodyCell(c.tooFew ? 'Too few' : fmt(c.baselinePct5Plus, 1, '%'), { align: 'center', fillColor: zebra }),
          makeBodyCell(c.tooFew ? 'Too few' : fmt(c.currentPct5Plus, 1, '%'), { align: 'center', fillColor: zebra }),
          c.tooFew
            ? makeBodyCell('Too few', { align: 'center', fillColor: zebra, color: COLORS.textMuted })
            : makeRagCell(formatDelta(c.pct5PlusDelta, 1, ' pp'), c.pct5PlusDelta, { fallbackFill: zebra }),
          makeRagCell(`${c.improvedCount}/${c.maintainedCount}/${c.declinedCount}`, netMovement, { fallbackFill: zebra })
        ];
      });
      addPagedTable(
        pres,
        'Snapshot comparison: class progress',
        ['Class', 'Sat both', 'Base avg', 'Curr avg', 'Avg Δ', 'Base 5+', 'Curr 5+', '5+ Δ', 'Up/=/Dn'],
        classRows,
        [1.35, 0.90, 0.85, 0.85, 0.95, 0.98, 0.98, 1.12, 1.12],
        10,
        `Class-by-class progress comparison: ${compLabel}.\n` +
          `Only matched students sitting both assessments are included in class averages (groups < 5 marked "Too few").\n` +
          `${ragLegendNote}`,
        { fontSize: 16, margin: 0.02 }
      );
    }

    const compGroupRows = (comparisonData.groups || []).flatMap(cat =>
      (cat.groups || []).map((g, idx) => {
        const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
        return [
          makeBodyCell(`${cat.category}: ${g.name}`, { bold: true, fillColor: zebra }),
          makeBodyCell(`${g.bothSatCount}/${g.matchedCount}`, { align: 'center', fillColor: zebra }),
          makeBodyCell(g.tooFew ? 'Too few' : fmt(g.baselineAvgGrade, 1), { align: 'center', fillColor: zebra }),
          makeBodyCell(g.tooFew ? 'Too few' : fmt(g.currentAvgGrade, 1), { align: 'center', fillColor: zebra }),
          g.tooFew
            ? makeBodyCell('Too few', { align: 'center', fillColor: zebra, color: COLORS.textMuted })
            : makeRagCell(formatDelta(g.avgGradeDelta, 1), g.avgGradeDelta, { fallbackFill: zebra }),
          makeBodyCell(g.tooFew ? 'Too few' : fmt(g.baselinePct5Plus, 1, '%'), { align: 'center', fillColor: zebra }),
          makeBodyCell(g.tooFew ? 'Too few' : fmt(g.currentPct5Plus, 1, '%'), { align: 'center', fillColor: zebra }),
          g.tooFew
            ? makeBodyCell('Too few', { align: 'center', fillColor: zebra, color: COLORS.textMuted })
            : makeRagCell(formatDelta(g.pct5PlusDelta, 1, ' pp'), g.pct5PlusDelta, { fallbackFill: zebra }),
          g.tooFew
            ? makeBodyCell('Too few', { align: 'center', fillColor: zebra, color: COLORS.textMuted })
            : makeThresholdRagCell(fmt(g.pctImproved, 1, '%'), g.pctImproved, { greenMin: 50, amberMin: 30, fallbackFill: zebra })
        ];
      })
    );
    if (compGroupRows.length > 0) {
      // Fit ALL student groups onto ONE single 4:3 slide so teachers can review or divide as needed
      addPagedTable(
        pres,
        'Snapshot comparison: student groups progress',
        ['Group', 'Sat both', 'Base avg', 'Curr avg', 'Avg Δ', 'Base 5+', 'Curr 5+', '5+ Δ', '% Up'],
        compGroupRows,
        [2.65, 0.78, 0.72, 0.72, 0.78, 0.82, 0.82, 0.92, 0.89],
        Math.max(20, compGroupRows.length),
        `Demographic and contextual student groups progress: ${compLabel}.\n` +
          `All student groups combined on one slide so teachers can view at a glance or split as needed.\n` +
          `Avg Δ and 5+ Δ shaded Green (improved), Amber (0 / maintained), Red (declined). % Up shaded Green >= 50%, Amber 30–49.9%, Red < 30%.`,
        { fontSize: 10.5, forceSingleSlide: true }
      );
    }
  }

  // Individual Progress of Students Report (Breakdown + Top 10 Improved, Declined, Reach Grade 5, Drop below Grade 5, Changed Tier — each on ONE 4:3 slide)
  if (
    comparisonData &&
    (options.individualProgress === true ||
      (options.individualProgress !== false && options.comparison !== false))
  ) {
    appendTop10IndividualProgressSlidesToPptx(pres, comparisonData, { hideNames: isAnon });
  }

  // -------------------------------------------------------------
  // DISTANCE FROM GRADE 5
  // -------------------------------------------------------------
  if (options.distance !== false) {
    const distance = calculateDistanceBreakdownByClass(distanceRecords).classes;
    addPagedTable(
      pres,
      'Distance from grade 5: band counts by class',
      ['Class', 'Sat', '5+', '1 away', '2 away', '3+ away'],
      distance.map((c, idx) => {
        const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
        return [
          makeBodyCell(redact(c.className), { bold: true, fillColor: zebra }),
          makeBodyCell(String(c.satCount), { align: 'center', fillColor: zebra }),
          makeRagCell(String(c.countAtOrAbove5), c.countAtOrAbove5 > 0 ? 1 : 0, { fallbackFill: zebra }),
          makeRagCell(String(c.countOneAway), c.countOneAway > 0 ? 0 : 1, { fallbackFill: zebra }),
          makeBodyCell(String(c.countTwoAway), { align: 'center', fillColor: zebra }),
          makeRagCell(String(c.countThreeOrMoreAway), c.countThreeOrMoreAway > 0 ? -1 : 1, { fallbackFill: zebra })
        ];
      }),
      [2.5, 1.1, 1.35, 1.35, 1.35, 1.45],
      13,
      'Student counts only — bands show how far students are from Grade 5 (Strong Pass). Green = 5+, Amber = 1 grade away (Grade 4 borderline), Red = 3+ grades away.',
      { fontSize: 11.5 }
    );

    const farthestByClass = getFarthestFromGrade5ByClass(distanceRecords);
    addPagedTable(
      pres,
      'Farthest from grade 5 by class',
      ['Class', '2+ grades away', '3+ grades away'],
      farthestByClass.map((group, idx) => {
        const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
        const twoPlus = group.students.length;
        const threePlus = group.students.filter(student => student.gap >= 3).length;
        return [
          makeBodyCell(redact(group.className), { bold: true, fillColor: zebra }),
          makeRagCell(String(twoPlus), twoPlus > 0 ? 0 : 1, { fallbackFill: zebra }),
          makeRagCell(String(threePlus), threePlus > 0 ? -1 : 1, { fallbackFill: zebra })
        ];
      }),
      [3.7, 2.7, 2.7],
      13,
      'Student counts only (no individual names). Highlights classes with the largest concentration of students 2+ and 3+ grades below Grade 5.',
      { fontSize: 12 }
    );
  }

  // -------------------------------------------------------------
  // STUDENT GROUP GAPS
  // -------------------------------------------------------------
  if (options.groups !== false && options.studentGroups !== false) {
    const groupCategories = new Set(['SEN Status', 'Disadvantage', 'Gender', 'EAL']);
    const groups = calculateStudentGroupsBreakdown(filteredRecords)
      .filter(category => groupCategories.has(category.category))
      .flatMap(category => category.groups.map(group => ({ category: category.category, ...group })));

    addPagedTable(
      pres,
      'Student group gaps',
      ['Group', 'Students', 'Grade gap', 'Progress gap', '5+ gap'],
      groups.map((group, idx) => {
        const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
        return [
          makeBodyCell(`${group.category}: ${group.name}`, { bold: true, fillColor: zebra }),
          makeBodyCell(String(group.studentsCount), { align: 'center', fillColor: zebra }),
          group.tooFew
            ? makeBodyCell('Too few to compare', { align: 'center', fillColor: zebra, color: COLORS.textMuted })
            : makeRagCell(fmt(group.gradeGap), group.gradeGap, { fallbackFill: zebra }),
          group.tooFew
            ? makeBodyCell('Too few to compare', { align: 'center', fillColor: zebra, color: COLORS.textMuted })
            : makeRagCell(fmt(group.progressGap, 2), group.progressGap, { fallbackFill: zebra }),
          group.tooFew
            ? makeBodyCell('Too few to compare', { align: 'center', fillColor: zebra, color: COLORS.textMuted })
            : makeRagCell(fmt(group.pct5PlusGap, 1, ' pts'), group.pct5PlusGap, { fallbackFill: zebra })
        ];
      }),
      [3.1, 1.0, 1.65, 1.7, 1.65],
      13,
      `Gap relative to the rest of the cohort for ${redact(snapshotName)}.\n${ragLegendNote}`,
      { fontSize: 11.5 }
    );
  }

  // -------------------------------------------------------------
  // MOVEMENT MATRIX & BALANCE FLAGS
  // -------------------------------------------------------------
  if (classListsData && options.movement !== false) {
    const matrix = calculateMovementMatrix(rawSnapshotRecords, classListsData);
    const newClasses = matrix.newClasses;
    for (let firstCol = 0; firstCol < Math.max(1, newClasses.length); firstCol += 5) {
      const columns = newClasses.slice(firstCol, firstCol + 5);
      const rows = matrix.currentClasses.map(current => [
        current,
        ...columns.map(next => String(matrix.grid[current]?.[next]?.length || 0)),
        String(matrix.notInNewByCurrent[current]?.length || 0),
        String(matrix.rowTotals[current] || 0)
      ]);
      rows.push(['New to cohort', ...columns.map(next => String(matrix.newToCohortByNew[next]?.length || 0)), '–', String(matrix.newToCohortRowTotal)]);
      rows.push(['Total', ...columns.map(next => String(matrix.colTotals[next] || 0)), String(matrix.notInNewColTotal), String(matrix.grandTotal)]);
      addPagedTable(
        pres,
        'Movement matrix',
        ['Current class', ...columns, 'No new class', 'Total'],
        rows,
        [1.6, ...columns.map(() => 0.95), 1.35, 1.15],
        12,
        newClasses.length > 5
          ? `Student transitions from current classes to new classes (${firstCol + 1}–${firstCol + columns.length} of ${newClasses.length}).`
          : 'Student transitions from current classes to new classes.',
        { fontSize: 11 }
      );
    }

    const profiles = calculateNewClassProfiles(rawSnapshotRecords, classListsData);
    const flags = calculateBalanceFlags(profiles.classProfiles, profiles.cohortProfile, movementThresholds).flags;
    if (!flags.length) {
      const slide = pres.addSlide();
      setupSlideHeaderAndFooter(slide, 'Class balance flags', 'Automated balance check across new class lists.');
      addSafeText(slide, 'No balance concerns at the current thresholds.', SLIDE_LEFT, 1.5, SLIDE_WIDTH, 0.6, { fontSize: 15, color: COLORS.ragGreen, bold: true });
    }
    for (let start = 0; start < flags.length; start += 3) {
      const slide = pres.addSlide();
      setupSlideHeaderAndFooter(
        slide,
        'Class balance flags',
        flags.length > 3 ? `Flags ${start + 1}–${Math.min(start + 3, flags.length)} of ${flags.length}` : 'Class composition balance checks.'
      );
      flags.slice(start, start + 3).forEach((flag, position) => {
        const y = 0.92 + position * 1.9;
        slide.addShape('rect', {
          x: SLIDE_LEFT, y, w: SLIDE_WIDTH, h: 1.7,
          fill: { color: COLORS.ragAmberBg },
          line: { color: COLORS.ragAmberBorder, width: 1 }
        });
        addSafeText(slide, redact(flag.text), SLIDE_LEFT + 0.16, y + 0.1, SLIDE_WIDTH - 0.32, 0.65,
          { fontSize: 14, bold: true, color: COLORS.ragAmber });
        addSafeText(slide, redact(flag.why), SLIDE_LEFT + 0.16, y + 0.8, SLIDE_WIDTH - 0.32, 0.8,
          { fontSize: 12, color: COLORS.textBody, valign: 'top' });
      });
    }
  }

  // -------------------------------------------------------------
  // QLA SLIDES (4:3, RAG shaded, Speaker Notes)
  // -------------------------------------------------------------
  if (qlaPapers?.length && options.qla !== false) {
    const tiers = qlaPrintTiers(qlaPapers);
    const assessment = qlaAssessmentTitle ? redact(qlaAssessmentTitle) : 'Question level analysis';
    for (const tier of tiers) {
      const tierPapers = qlaPapers.filter(paper => paper.tier === tier);
      if (options.qlaTop !== false) {
        const priorities = generateQlaActions(tierPapers, {
          thresholds: qlaActionThresholds,
          isClassListsLoaded: !!classListsData
        }).topPriorities;
        const priorityCards = priorities.flatMap((action, index) => {
          const why = redact(action.why || '');
          const parts = why ? Array.from({ length: Math.ceil(why.length / 260) }, (_, part) => why.slice(part * 260, (part + 1) * 260)) : [''];
          return parts.map((part, partIndex) => ({ action, index, part, partIndex }));
        });
        if (!priorityCards.length) priorityCards.push({ action: null, part: 'No QLA priorities at the current thresholds.' });
        for (let start = 0; start < priorityCards.length; start += 3) {
          const slide = pres.addSlide();
          setupSlideHeaderAndFooter(slide, `QLA Top 5 priorities: ${tier}`, `${assessment} — ${tier} tier QLA priorities.`);
          priorityCards.slice(start, start + 3).forEach((card, position) => {
            const y = 0.92 + position * 1.9;
            if (!card.action) {
              addSafeText(slide, card.part, SLIDE_LEFT, y, SLIDE_WIDTH, 0.6, { fontSize: 14 });
              return;
            }
            slide.addShape('rect', {
              x: SLIDE_LEFT, y, w: SLIDE_WIDTH, h: 1.7,
              fill: { color: COLORS.cardBg },
              line: { color: COLORS.borderGray, width: 0.75 }
            });
            addSafeText(slide, `${card.index + 1}. ${redact(card.action.title)}${card.partIndex ? ' (continued)' : ''}`,
              SLIDE_LEFT + 0.16, y + 0.1, SLIDE_WIDTH - 0.32, 0.55, { fontSize: 14, bold: true, color: COLORS.darkGreen });
            addSafeText(slide, card.part, SLIDE_LEFT + 0.16, y + 0.7, SLIDE_WIDTH - 0.32, 0.9,
              { fontSize: 12, color: COLORS.textBody, valign: 'top' });
          });
        }
      }

      const matrix = calculateClassPaperMatrix(tierPapers, { ...qlaFilters, tier });
      if (options.qlaPapers !== false) {
        const highlights = calculateCohortTierHighlights(tierPapers, { ...qlaFilters, tier });
        const highlight = highlights[tier.toLowerCase()];
        const highlightSlide = pres.addSlide();
        setupSlideHeaderAndFooter(
          highlightSlide,
          `Strongest and weakest paper: ${tier}`,
          `${assessment} — ${tier} tier paper-level performance summary.`
        );
        for (const [label, paper, y, bg, border, fg] of [
          ['Strongest', highlight.strongest, 1.3, COLORS.ragGreenBg, COLORS.ragGreenBorder, COLORS.ragGreen],
          ['Weakest', highlight.weakest, 3.6, COLORS.ragRedBg, COLORS.ragRedBorder, COLORS.ragRed]
        ]) {
          highlightSlide.addShape('rect', {
            x: SLIDE_LEFT, y, w: SLIDE_WIDTH, h: 1.85,
            fill: { color: bg },
            line: { color: border, width: 1.25 }
          });
          addSafeText(highlightSlide, label, SLIDE_LEFT + 0.25, y + 0.22, SLIDE_WIDTH - 0.5, 0.4,
            { fontSize: 14, bold: true, color: fg });
          addSafeText(highlightSlide, paper ? `${paper.paper} · ${fmt(paper.avgPct, 1, '%')} average · ${paper.n} students` : 'No present students',
            SLIDE_LEFT + 0.25, y + 0.72, SLIDE_WIDTH - 0.5, 0.85, { fontSize: 22, bold: true, color: COLORS.textDark });
        }

        for (let start = 0; start < Math.max(1, matrix.papers.length); start += 4) {
          const columns = matrix.papers.slice(start, start + 4);
          const rows = matrix.rows.map((row, idx) => {
            const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
            return [
              makeBodyCell(row.className, { bold: true, fillColor: zebra }),
              ...columns.map(paper => {
                const cell = row.cells[paper.sheetName];
                if (cell?.tooFew) return makeBodyCell('Too few', { align: 'center', fillColor: zebra, color: COLORS.textMuted });
                return makeThresholdRagCell(fmt(cell?.avgPct, 1, '%'), cell?.avgPct, { greenMin: 70, amberMin: 40, fallbackFill: zebra });
              })
            ];
          });
          rows.unshift([
            makeBodyCell('Cohort', { bold: true, fillColor: COLORS.headerBg, color: COLORS.darkGreen }),
            ...columns.map(paper => makeThresholdRagCell(fmt(paper.cohortAvg, 1, '%'), paper.cohortAvg, { greenMin: 70, amberMin: 40 }))
          ]);
          addPagedTable(
            pres,
            `Class by paper: ${tier}`,
            ['Class', ...columns.map(paper => paper.paper)],
            rows,
            [2.2, ...columns.map(() => 6.9 / Math.max(1, columns.length))],
            12,
            `${assessment} (${tier} tier) — Class average % by paper. Green >= 70%, Amber 40–69.9%, Red < 40%.`,
            { fontSize: 11.5 }
          );
        }
      }

      const questionRows = tierPapers.flatMap(paper => calculateQuestionStats(paper, {
        ...qlaQuestionFilters, className: 'ALL'
      }).questions.filter(question => question.facility !== null).map(question => ({ paper, question })));
      const orderedQuestions = [...questionRows].sort((a, b) => a.question.facility - b.question.facility);

      if (options.qlaQuestions !== false) {
        const best = orderedQuestions.slice(-3).reverse();
        const worst = orderedQuestions.slice(0, 3);
        addPagedTable(
          pres,
          `Best 3 and worst 3 questions: ${tier}`,
          ['Rank', 'Paper', 'Question', 'Topic', 'Facility %'],
          [
            ...best.map((entry, index) => [
              makeRagCell(`Best ${index + 1}`, 1),
              makeBodyCell(entry.paper.paper),
              makeBodyCell(entry.question.label),
              makeBodyCell(entry.question.topic),
              makeThresholdRagCell(fmt(entry.question.facility, 1, '%'), entry.question.facility, { greenMin: 70, amberMin: 40 })
            ]),
            ...worst.map((entry, index) => [
              makeRagCell(`Worst ${index + 1}`, -1),
              makeBodyCell(entry.paper.paper),
              makeBodyCell(entry.question.label),
              makeBodyCell(entry.question.topic),
              makeThresholdRagCell(fmt(entry.question.facility, 1, '%'), entry.question.facility, { greenMin: 70, amberMin: 40 })
            ])
          ],
          [1.2, 1.7, 2.7, 2.2, 1.3],
          10,
          `${assessment} (${tier} tier) — Highest and lowest facility questions across all papers.`,
          { fontSize: 11 }
        );

        const weakest = orderedQuestions.slice(0, 10);
        const heatmaps = new Map(tierPapers.map(paper => [paper.sheetName,
          calculateQuestionHeatmap(paper, qlaQuestionFilters)]));
        const heatmapClasses = [...new Set([...heatmaps.values()].flatMap(heatmap => heatmap.classes.map(item => item.className)))].sort();
        for (let start = 0; start < Math.max(1, heatmapClasses.length); start += 4) {
          const columns = heatmapClasses.slice(start, start + 4);
          const rows = weakest.map(({ paper, question }, idx) => {
            const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
            const heatmap = heatmaps.get(paper.sheetName);
            const row = heatmap.rows.find(item => item.key === question.key);
            return [
              makeBodyCell(`${paper.paper}: ${question.label}`, { fillColor: zebra }),
              makeThresholdRagCell(fmt(question.facility, 1, '%'), question.facility, { greenMin: 70, amberMin: 40, fallbackFill: zebra }),
              ...columns.map(className => {
                const cell = row?.cells[className];
                if (!cell || cell.tooFew) return makeBodyCell('–', { align: 'center', fillColor: zebra, color: COLORS.textMuted });
                return makeThresholdRagCell(fmt(cell.facility, 1, '%'), cell.facility, { greenMin: 70, amberMin: 40, fallbackFill: zebra });
              })
            ];
          });
          addPagedTable(
            pres,
            `10 weakest questions heatmap: ${tier}`,
            ['Paper / question', 'Cohort', ...columns],
            rows,
            [2.8, 1.15, ...columns.map(() => 5.15 / Math.max(1, columns.length))],
            10,
            `${assessment} (${tier} tier) — 10 weakest questions by class. Green >= 70%, Amber 40–69.9%, Red < 40%.`,
            { fontSize: 10.5 }
          );
        }
      }

      if (options.qlaClasses !== false) {
        const approaches = matrix.classes.flatMap(className => calculateClassReport(tierPapers, className)
          .beatingCohort.map(question => ({ className, ...question })))
          .sort((a, b) => b.gap - a.gap);
        addPagedTable(
          pres,
          `Approaches worth sharing: ${tier}`,
          ['Class', 'Paper', 'Question', 'Gap', 'Class %', 'Cohort %'],
          approaches.map((item, idx) => {
            const zebra = idx % 2 === 1 ? COLORS.zebraBg : COLORS.white;
            return [
              makeBodyCell(item.className, { bold: true, fillColor: zebra }),
              makeBodyCell(item.paper, { fillColor: zebra }),
              makeBodyCell(item.label, { fillColor: zebra }),
              makeRagCell(fmt(item.gap, 1, ' pts'), item.gap, { fallbackFill: zebra }),
              makeBodyCell(fmt(item.classFacility, 1, '%'), { align: 'center', fillColor: zebra }),
              makeBodyCell(fmt(item.cohortFacility, 1, '%'), { align: 'center', fillColor: zebra })
            ];
          }),
          [1.3, 1.45, 2.75, 1.2, 1.2, 1.2],
          12,
          `${assessment} (${tier} tier) — Questions where a teaching class outperformed the cohort average.`,
          { fontSize: 11 }
        );
      }

      if (options.qlaStudents !== false) {
        const grade4Groups = calculateGrade4sByWeakestPaper(calculateStudentSkillProfiles(tierPapers))[tier.toLowerCase()];
        addPagedTable(
          pres,
          `Grade 4s by weakest paper: ${tier}`,
          ['Weakest paper', 'Grade 4 students'],
          grade4Groups.length
            ? grade4Groups.map((group, idx) => [
                makeBodyCell(group.weakestPaper, { bold: true, fillColor: idx % 2 === 1 ? COLORS.zebraBg : COLORS.white }),
                makeRagCell(String(group.count), group.count > 0 ? 0 : 1)
              ])
            : [[makeBodyCell('No grade 4 group'), makeBodyCell('0', { align: 'center' })]],
          [6.2, 2.9],
          12,
          `${assessment} (${tier} tier) — Student counts only. Identifies which paper holds back Grade 4 borderline students most.`,
          { fontSize: 12 }
        );
      }
    }
  }

  // -------------------------------------------------------------
  // FINAL SLIDE: SUGGESTED ACTIONS (all fitted onto ONE slide at the end)
  // -------------------------------------------------------------
  if (options.suggested !== false && options.suggestedActions !== false) {
    const actions = generateSuggestedActions(distanceRecords, {
      classListsData, qlaPapers, rawSnapshotRecords, movementThresholds
    }).topPriorities;

    const slide = pres.addSlide();
    const notesLines = [
      `Prioritised department actions generated automatically from ${redact(snapshotName)}.`,
      ...actions.map((a, idx) => `${idx + 1}. [${a.source}] ${redact(a.title)}: ${redact(a.why || '')}`)
    ];
    setupSlideHeaderAndFooter(
      slide,
      'Suggested actions: Top 5',
      notesLines.join('\n')
    );

    if (!actions.length) {
      addSafeText(slide, 'No suggested actions at the current thresholds.', SLIDE_LEFT, 1.4, SLIDE_WIDTH, 0.6, {
        fontSize: 14,
        color: COLORS.textMuted
      });
    } else {
      const count = actions.length;
      const topY = 0.80;
      const availableH = MAX_TABLE_BOTTOM - topY; // 6.02 inches
      const gap = count >= 5 ? 0.08 : 0.12;
      const cardH = Number(((availableH - gap * (count - 1)) / count).toFixed(3));
      const titleH = Math.min(0.36, Number((cardH * 0.34).toFixed(3)));
      const bodyH = Math.max(0.40, Number((cardH - titleH - 0.14).toFixed(3)));
      const titleFont = count <= 3 ? 13 : 12;
      const bodyFont = count <= 3 ? 11.5 : 10.5;

      actions.forEach((action, idx) => {
        const y = Number((topY + idx * (cardH + gap)).toFixed(3));
        slide.addShape('rect', {
          x: SLIDE_LEFT,
          y,
          w: SLIDE_WIDTH,
          h: cardH,
          fill: { color: COLORS.cardBg },
          line: { color: COLORS.borderGray, width: 0.75 }
        });
        addSafeText(
          slide,
          `${idx + 1}. [${action.source}] ${redact(action.title)}`,
          SLIDE_LEFT + 0.14,
          y + 0.05,
          SLIDE_WIDTH - 0.28,
          titleH,
          { fontSize: titleFont, minFontSize: 9.5, bold: true, color: COLORS.darkGreen }
        );
        addSafeText(
          slide,
          redact(action.why || ''),
          SLIDE_LEFT + 0.14,
          y + titleH + 0.07,
          SLIDE_WIDTH - 0.28,
          bodyH,
          { fontSize: bodyFont, minFontSize: 8.5, color: COLORS.textBody, valign: 'top' }
        );
      });
    }
  }

  return pres;
}

export async function exportPowerPointPresentation(data) {
  const pres = buildPowerPointPresentation(data);
  const dateStamp = new Date().toISOString().slice(0, 10);
  const fileName = `class-snapshot-dashboard-${dateStamp}.pptx`;
  await saveSanitizedPptx(pres, fileName);
  return fileName;
}
