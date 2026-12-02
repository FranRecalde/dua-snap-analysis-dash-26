/**
 * Individual Student Progress Report Exporter
 * Supports filtering by Class, Movement (including Changed Tier), SEN, and Disadvantaged,
 * sorting (Biggest gain first, etc.), and exporting to:
 * - Excel (.xlsx) with built-in Excel AutoFilter so teachers can filter right inside Excel
 * - PowerPoint (.pptx) in 4:3 layout with RAG Green/Amber/Red shading, min 12pt font
 *   (all Top 10 on one slide), minimal headings, and rich Speaker Notes
 * - Word (.docx) with British Academy Modern styling
 *
 * Browser-only, in-memory only. No AI, no server calls.
 */

import pptxgen from 'pptxgenjs';
import * as XLSX from 'xlsx';
import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  BorderStyle,
  ShadingType,
  HeadingLevel,
  VerticalAlign
} from 'docx';
import {
  filterComparisonStudents,
  sortComparisonStudents,
  formatDelta
} from './snapshotComparison.js';
import { createStudentNameRedactor } from './pdfExport.js';
import { cleanText, formatUKDate } from './parser.js';
import {
  PPTX_COLORS,
  PPTX_FOOTER,
  makeHeaderCell,
  makeBodyCell,
  makeRagCell,
  saveSanitizedPptx,
  stripIllegalXmlChars
} from './pptxSanitizer.js';
import { styleIndividualProgressXlsxBinary } from './xlsxStyler.js';

export const INDIVIDUAL_PROGRESS_NOTE =
  'If you want to see more, export Individual Student Progress Report.';

export const INDIVIDUAL_PROGRESS_MOVEMENT_LABELS = {
  ALL: 'All matched',
  improved: 'Improved (+)',
  maintained: 'Maintained (0)',
  declined: 'Declined (−)',
  crossed_5_up: 'Reached Grade 5+',
  crossed_5_down: 'Dropped below Grade 5',
  class_changed: 'Changed class',
  tier_changed: 'Changed tier',
  tier_changed_improved: 'Changed tier & improved',
  incomplete: 'Absent in one or both'
};

export const INDIVIDUAL_PROGRESS_SORT_LABELS = {
  'gain-desc': 'Biggest gain first',
  'drop-desc': 'Biggest drop first',
  'current-desc': 'Highest current grade',
  'class-asc': 'Class, then surname',
  'surname-asc': 'Surname A–Z'
};

export const INDIVIDUAL_PROGRESS_SEN_LABELS = {
  ALL: 'All',
  ALL_SEN: 'All SEN',
  'SEN Support': 'SEN Support',
  EHCP: 'EHCP',
  'No SEN': 'No SEN'
};

export const INDIVIDUAL_PROGRESS_DISADVANTAGED_LABELS = {
  ALL: 'All',
  Yes: 'Disadvantaged',
  No: 'Not disadvantaged'
};

// Word (.docx) styling constants matching DESIGN.md ("British Academy Modern")
const FONT_HEADING = 'Montserrat';
const FONT_BODY = 'Inter';
const COLOR_PRIMARY = '23451E';
const COLOR_ACCENT = '3A5D33';
const COLOR_TEXT = '1C2421';
const COLOR_MUTED = '43483F';
const COLOR_HEADER_BG = 'E9EFE9';
const COLOR_SUBTLE_BG = 'F8F9FA';
const COLOR_BORDER = 'B8BABB';

function formatShortTier(tier) {
  if (tier === 'Foundation') return 'F';
  if (tier === 'Higher') return 'H';
  return '';
}

function formatShortTierTransition(st) {
  if (!st?.tierChanged) return '';
  const b = formatShortTier(st.baselineTier);
  const c = formatShortTier(st.currentTier);
  return b && c ? `${b} → ${c}` : st.tierChangeLabel || 'Changed tier';
}

/**
 * Formats notes tags for a student comparison record.
 */
export function formatStudentProgressNotes(student) {
  if (!student) return '—';
  const notes = [];
  if (student.crossedGrade5 === 'up') notes.push('Reached 5+');
  if (student.crossedGrade5 === 'down') notes.push('Dropped below 5');
  if (student.crossedGrade7 === 'up') notes.push('Reached 7+');
  if (student.tierChanged) notes.push(`Tier: ${formatShortTierTransition(student)}`);
  if (student.classChanged) notes.push('Moved class');
  if (!student.bothSat) notes.push('Incomplete pair');
  return notes.length > 0 ? notes.join(', ') : '—';
}

/**
 * Formats movement direction label in British English.
 */
export function formatMovementDirectionLabel(student) {
  if (!student || !student.bothSat) return 'Absent in one or both';
  if (student.movementDirection === 'improved') return 'Improved (+)';
  if (student.movementDirection === 'declined') return 'Declined (−)';
  return 'Maintained (0)';
}

/**
 * Builds the Top 10 Individual Student Progress categories for the main PowerPoint export:
 * - Top 10 Improved
 * - Top 10 Declined
 * - Top 10 Reach Grade 5
 * - Top 10 Drop below Grade 5
 * - Top 10 Changed Tier (sorted biggest gain first so improvements stand out)
 * Plus overall breakdown counts.
 */
export function getTop10IndividualProgressCategories(comparisonData) {
  const students = Array.isArray(comparisonData?.students) ? comparisonData.students : [];

  const improvedAll = sortComparisonStudents(
    filterComparisonStudents(students, { movement: 'improved' }),
    'gain-desc'
  );
  const maintainedAll = sortComparisonStudents(
    filterComparisonStudents(students, { movement: 'maintained' }),
    'current-desc'
  );
  const declinedAll = sortComparisonStudents(
    filterComparisonStudents(students, { movement: 'declined' }),
    'drop-desc'
  );
  const reached5All = sortComparisonStudents(
    filterComparisonStudents(students, { movement: 'crossed_5_up' }),
    'gain-desc'
  );
  const droppedBelow5All = sortComparisonStudents(
    filterComparisonStudents(students, { movement: 'crossed_5_down' }),
    'drop-desc'
  );
  const changedTierAll = sortComparisonStudents(
    filterComparisonStudents(students, { movement: 'tier_changed' }),
    'gain-desc'
  );
  const changedTierImprovedAll = changedTierAll.filter(s => s.movementDirection === 'improved');

  return {
    breakdown: {
      totalMatched: students.length,
      improvedCount: improvedAll.length,
      maintainedCount: maintainedAll.length,
      declinedCount: declinedAll.length,
      reached5Count: reached5All.length,
      droppedBelow5Count: droppedBelow5All.length,
      tierChangedCount: changedTierAll.length,
      tierChangedImprovedCount: changedTierImprovedAll.length
    },
    categories: [
      {
        key: 'top_improved',
        title: 'Top 10 Improved',
        explanation:
          'Matched students with the largest positive grade gain from Baseline to Current. Green shading highlights positive grade and progress gains.',
        totalCount: improvedAll.length,
        students: improvedAll.slice(0, 10)
      },
      {
        key: 'top_declined',
        title: 'Top 10 Declined',
        explanation:
          'Matched students with the largest negative grade drop between snapshots. Red shading highlights priority students for intervention.',
        totalCount: declinedAll.length,
        students: declinedAll.slice(0, 10)
      },
      {
        key: 'top_reached_5',
        title: 'Top 10 Reach Grade 5',
        explanation:
          'Matched students who moved from below Grade 5 at baseline to Grade 5 or above in the current assessment (Strong Pass gained).',
        totalCount: reached5All.length,
        students: reached5All.slice(0, 10)
      },
      {
        key: 'top_dropped_below_5',
        title: 'Top 10 Drop below Grade 5',
        explanation:
          'Matched students who held Grade 5+ at baseline and dropped below Grade 5 in the current assessment (Strong Pass lost).',
        totalCount: droppedBelow5All.length,
        students: droppedBelow5All.slice(0, 10)
      },
      {
        key: 'top_changed_tier',
        title: 'Top 10 Changed Tier',
        explanation:
          `Matched students who moved between Foundation (F) and Higher (H) tiers, ordered by biggest grade gain first (${changedTierImprovedAll.length} of ${changedTierAll.length} improved). Green = improved, Amber = maintained, Red = declined.`,
        totalCount: changedTierAll.length,
        improvedCount: changedTierImprovedAll.length,
        showTierColumn: true,
        students: changedTierAll.slice(0, 10)
      }
    ]
  };
}

/**
 * Builds structured, filtered, and sorted data for the standalone Individual Student Progress Report.
 */
export function buildIndividualProgressReportData(
  comparisonData,
  {
    filters = {},
    sortBy = 'gain-desc',
    hideNames = false,
    ukDateToday = formatUKDate(new Date())
  } = {}
) {
  if (!comparisonData || !Array.isArray(comparisonData.students)) {
    throw new Error('Upload two snapshots (Current data and Older baseline data) to export Individual Student Progress.');
  }

  const normalizedFilters = {
    className: filters.className || 'ALL',
    movement: filters.movement || 'ALL',
    sen: filters.sen || 'ALL',
    disadvantaged: filters.disadvantaged || 'ALL'
  };

  const redact = hideNames
    ? createStudentNameRedactor([
        ...(comparisonData.students || []),
        ...(comparisonData.baselineOnly || []),
        ...(comparisonData.currentOnly || [])
      ])
    : val => String(val ?? '');

  const filtered = filterComparisonStudents(comparisonData.students, normalizedFilters);
  const sorted = sortComparisonStudents(filtered, sortBy);

  const rows = sorted.map((st, idx) => {
    const rawName = `${cleanText(st.surname)}, ${cleanText(st.firstName)}`.replace(/^,\s*|,\s*$/g, '') || `Student ${idx + 1}`;
    const studentName = hideNames ? redact(rawName) : rawName;
    const baselineClass = redact(st.baselineClass || 'Unassigned');
    const currentClass = redact(st.currentClass || 'Unassigned');
    const baselineTier = st.baselineTier || '';
    const currentTier = st.currentTier || '';
    const tierChanged = Boolean(st.tierChanged);
    const tierTransitionShort = formatShortTierTransition(st);
    const sen = st.sen || 'No SEN';
    const disadvantaged = st.disadvantaged === 'Yes' ? 'Yes' : 'No';
    const baselineGrade = String(st.baselineResult ?? 'Not sat');
    const currentGrade = String(st.currentResult ?? 'Not sat');
    const gradeChangeText = st.bothSat ? formatDelta(st.gradeChange, 1) : 'Not sat';
    const progressShiftText = st.progressChange !== null ? formatDelta(st.progressChange, 2) : 'N/A';
    const movementLabel = formatMovementDirectionLabel(st);
    const notesText = formatStudentProgressNotes(st);

    return {
      index: idx + 1,
      studentName,
      baselineClass,
      currentClass,
      classDisplay: st.classChanged ? `${baselineClass} → ${currentClass}` : currentClass,
      baselineTier,
      currentTier,
      tierChanged,
      tierTransitionShort: tierTransitionShort || (currentTier ? formatShortTier(currentTier) : '—'),
      sen,
      disadvantaged,
      baselineGrade,
      currentGrade,
      gradesDisplay: `${baselineGrade} → ${currentGrade}`,
      gradeChange: st.gradeChange,
      gradeChangeText,
      progressChange: st.progressChange,
      progressShiftText,
      movementDirection: st.movementDirection,
      movementLabel,
      crossedGrade5: st.crossedGrade5,
      classChanged: st.classChanged,
      bothSat: st.bothSat,
      notes: notesText,
      notesText
    };
  });

  const improvedCount = sorted.filter(s => s.movementDirection === 'improved').length;
  const maintainedCount = sorted.filter(s => s.movementDirection === 'maintained').length;
  const declinedCount = sorted.filter(s => s.movementDirection === 'declined').length;
  const reached5Count = sorted.filter(s => s.crossedGrade5 === 'up').length;
  const droppedBelow5Count = sorted.filter(s => s.crossedGrade5 === 'down').length;
  const tierChangedCount = sorted.filter(s => s.tierChanged).length;
  const tierChangedImprovedCount = sorted.filter(s => s.tierChanged && s.movementDirection === 'improved').length;

  const filterSummaryParts = [
    `Class: ${normalizedFilters.className === 'ALL' ? 'All classes' : redact(normalizedFilters.className)}`,
    `Movement: ${INDIVIDUAL_PROGRESS_MOVEMENT_LABELS[normalizedFilters.movement] || normalizedFilters.movement}`,
    `SEN: ${INDIVIDUAL_PROGRESS_SEN_LABELS[normalizedFilters.sen] || normalizedFilters.sen}`,
    `Disadvantaged: ${INDIVIDUAL_PROGRESS_DISADVANTAGED_LABELS[normalizedFilters.disadvantaged] || normalizedFilters.disadvantaged}`,
    `Sort: ${INDIVIDUAL_PROGRESS_SORT_LABELS[sortBy] || sortBy}`
  ];

  const baselineLabel = redact(comparisonData.meta?.baselineLabel || 'Older data (Baseline)');
  const currentLabel = redact(comparisonData.meta?.currentLabel || 'Current data');

  const counts = {
    totalMatchedCohort: comparisonData.students.length,
    filteredCount: rows.length,
    improvedCount,
    maintainedCount,
    declinedCount,
    reached5Count,
    droppedBelow5Count,
    tierChangedCount,
    tierChangedImprovedCount
  };

  return {
    baselineLabel,
    currentLabel,
    comparisonLabel: `${baselineLabel} → ${currentLabel}`,
    ukDateToday,
    hideNames: !!hideNames,
    filters: normalizedFilters,
    sortBy,
    filterSummaryText: filterSummaryParts.join(' · '),
    totalMatchedCount: comparisonData.students.length,
    filteredCount: rows.length,
    breakdown: counts,
    counts,
    rows
  };
}

/**
 * Helper used by both the main 4:3 PowerPoint export (Top 10 categories — all 10 on ONE slide)
 * and standalone 4:3 Individual Progress PowerPoint export (up to 12 per slide at min 12pt font).
 * Minimizes headings on the slide and places full context & explanations into Speaker Notes.
 * Applies Green / Amber / Red RAG shading to Grade Change and Progress Shift cells.
 */
export function addIndividualProgressTableSlides(
  pres,
  {
    title,
    notesText = '',
    rows = [],
    includeNote = true,
    noteText = INDIVIDUAL_PROGRESS_NOTE,
    fontSize = 12,
    rowsPerSlide = 10,
    showTierColumn = false
  }
) {
  const safeFontSize = Math.max(12, fontSize);
  const headers = showTierColumn
    ? ['Student', 'Class', 'Tier', 'Grades', 'Change', 'Prog', 'SEN / PP']
    : ['Student', 'Class', 'Grades', 'Change', 'Progress', 'SEN / PP'];

  // 4:3 slide width is 10.0"; usable width 9.1" (x = 0.45" to 9.55")
  const colWidths = showTierColumn
    ? [2.35, 1.65, 0.85, 1.05, 0.95, 0.95, 1.3]
    : [2.65, 1.85, 1.15, 1.0, 1.05, 1.4];

  const totalPages = Math.max(1, Math.ceil(rows.length / rowsPerSlide));

  for (let page = 0; page < totalPages; page++) {
    const slide = pres.addSlide();
    const pageTitle = totalPages > 1 ? `${title} (${page + 1} of ${totalPages})` : title;

    // Minimal single-line heading (explanations live in Speaker Notes)
    slide.addText(stripIllegalXmlChars(pageTitle), {
      x: 0.45,
      y: 0.24,
      w: 9.1,
      h: 0.36,
      fontSize: 18,
      bold: true,
      color: PPTX_COLORS.darkGreen,
      fontFace: 'Calibri',
      valign: 'middle',
      margin: 0
    });

    slide.addShape('line', {
      x: 0.45,
      y: 0.64,
      w: 9.1,
      h: 0,
      line: { color: PPTX_COLORS.accentGreen, width: 1.5 }
    });

    const pageSlice = rows.slice(page * rowsPerSlide, (page + 1) * rowsPerSlide);

    if (pageSlice.length === 0) {
      slide.addText('No matched students in this category for the current selection.', {
        x: 0.45,
        y: 1.35,
        w: 9.1,
        h: 0.55,
        fontSize: Math.max(13, safeFontSize),
        color: PPTX_COLORS.textMuted,
        fontFace: 'Calibri',
        valign: 'middle'
      });
    } else {
      const tableHeaderRow = headers.map((h, i) =>
        makeHeaderCell(h, { align: i >= (showTierColumn ? 2 : 2) && i <= (showTierColumn ? 5 : 4) ? 'center' : 'left' })
      );

      const tableBodyRows = pageSlice.map((r, idx) => {
        const zebra = idx % 2 === 1 ? PPTX_COLORS.zebraBg : PPTX_COLORS.white;
        const senPp = `${r.sen === 'No SEN' ? 'No SEN' : r.sen}${r.disadvantaged === 'Yes' ? ' · PP' : ''}`;
        const changeVal = r.bothSat ? r.gradeChange : null;
        const progVal = r.progressChange;

        const baseCells = [
          makeBodyCell(r.studentName, { bold: true, fillColor: zebra }),
          makeBodyCell(r.classDisplay, { fillColor: zebra })
        ];

        if (showTierColumn) {
          baseCells.push(
            makeBodyCell(r.tierTransitionShort || '—', { bold: true, align: 'center', fillColor: zebra })
          );
        }

        baseCells.push(
          makeBodyCell(r.gradesDisplay, { align: 'center', fillColor: zebra }),
          makeRagCell(r.gradeChangeText, changeVal, { align: 'center', fallbackFill: zebra }),
          makeRagCell(r.progressShiftText, progVal, { align: 'center', fallbackFill: zebra }),
          makeBodyCell(senPp, { fillColor: zebra })
        );

        return baseCells;
      });

      // Fit up to 10–12 rows cleanly inside 4:3 height (y=0.74" to <= 6.32" when note box is shown, or <= 6.80" without note box)
      const maxTableHeight = includeNote ? 5.56 : 6.08;
      const headerH = 0.36;
      const perRowH = Math.min(0.49, Number(((maxTableHeight - headerH) / pageSlice.length).toFixed(3)));
      const rowH = [headerH, ...pageSlice.map(() => perRowH)];
      const totalH = Number(rowH.reduce((acc, h) => acc + h, 0).toFixed(3));

      slide.addTable([tableHeaderRow, ...tableBodyRows], {
        x: 0.45,
        y: 0.74,
        w: 9.1,
        h: totalH,
        colW: colWidths,
        rowH,
        margin: 0.03,
        fontFace: 'Calibri',
        fontSize: safeFontSize,
        color: PPTX_COLORS.textDark,
        border: { type: 'solid', color: PPTX_COLORS.borderGray, pt: 0.6 },
        fill: { color: PPTX_COLORS.white },
        valign: 'middle',
        autoPage: false
      });
    }

    if (includeNote && noteText) {
      slide.addShape('rect', {
        x: 0.45,
        y: 6.46,
        w: 9.1,
        h: 0.4,
        fill: { color: PPTX_COLORS.lightGreenTint },
        line: { color: PPTX_COLORS.accentGreen, width: 0.75 }
      });
      slide.addText(stripIllegalXmlChars(noteText), {
        x: 0.6,
        y: 6.48,
        w: 8.8,
        h: 0.36,
        fontSize: 12,
        bold: true,
        color: PPTX_COLORS.darkGreen,
        fontFace: 'Calibri',
        valign: 'middle',
        margin: 0
      });
    }

    // Standard confidential footer (4:3 height = 7.5")
    slide.addText(PPTX_FOOTER, {
      x: 0.45,
      y: 7.05,
      w: 9.1,
      h: 0.25,
      fontSize: 8.5,
      bold: true,
      color: PPTX_COLORS.ragRed,
      fontFace: 'Calibri',
      valign: 'middle'
    });

    // Detailed explanation and data context in Speaker Notes
    const noteLines = [
      notesText || title,
      'RAG shading key: Green = improved (+), Amber = maintained (0), Red = declined (−).',
      showTierColumn ? 'Tier key: F = Foundation, H = Higher.' : ''
    ].filter(Boolean);
    slide.addNotes(stripIllegalXmlChars(noteLines.join('\n')));
  }
}

/**
 * Adds the Individual Progress of Students Report slides (Breakdown + Top 10 Improved,
 * Top 10 Declined, Top 10 Reach Grade 5, Top 10 Drop below Grade 5, Top 10 Changed Tier)
 * to an existing 4:3 PptxGenJS instance. Each Top 10 category fits on ONE single 4:3 slide at >= 12pt font.
 */
export function appendTop10IndividualProgressSlidesToPptx(pres, comparisonData, { hideNames = false } = {}) {
  if (!comparisonData || !Array.isArray(comparisonData.students)) return;

  const redact = hideNames
    ? createStudentNameRedactor([
        ...(comparisonData.students || []),
        ...(comparisonData.baselineOnly || []),
        ...(comparisonData.currentOnly || [])
      ])
    : val => String(val ?? '');

  const compLabel = redact(
    `${comparisonData.meta?.baselineLabel || 'Baseline'} → ${comparisonData.meta?.currentLabel || 'Current'}`
  );

  const { breakdown, categories } = getTop10IndividualProgressCategories(comparisonData);

  // Slide 0: Individual Progress of Students Report — Category Breakdown Overview (4:3)
  const overviewSlide = pres.addSlide();
  overviewSlide.addText('Individual Progress of Students Report', {
    x: 0.45,
    y: 0.24,
    w: 9.1,
    h: 0.38,
    fontSize: 18,
    bold: true,
    color: PPTX_COLORS.darkGreen,
    fontFace: 'Calibri',
    valign: 'middle',
    margin: 0
  });
  overviewSlide.addShape('line', {
    x: 0.45,
    y: 0.66,
    w: 9.1,
    h: 0,
    line: { color: PPTX_COLORS.accentGreen, width: 1.5 }
  });

  const breakdownRows = [
    [
      makeHeaderCell('Category'),
      makeHeaderCell('Matched Students', { align: 'center' })
    ],
    [
      makeBodyCell('Most Improved (Improved +)', { bold: true }),
      makeRagCell(String(breakdown.improvedCount), breakdown.improvedCount > 0 ? 1 : 0, { align: 'center' })
    ],
    [
      makeBodyCell('Students who maintain (0)', { bold: true, fillColor: PPTX_COLORS.zebraBg }),
      makeRagCell(String(breakdown.maintainedCount), 0, { align: 'center' })
    ],
    [
      makeBodyCell('Students who decline (−)', { bold: true }),
      makeRagCell(String(breakdown.declinedCount), breakdown.declinedCount > 0 ? -1 : 1, { align: 'center' })
    ],
    [
      makeBodyCell('Reach Grade 5 (below 5 → 5+)', { bold: true, fillColor: PPTX_COLORS.zebraBg }),
      makeRagCell(String(breakdown.reached5Count), breakdown.reached5Count > 0 ? 1 : 0, { align: 'center' })
    ],
    [
      makeBodyCell('Drop below Grade 5 (5+ → below 5)', { bold: true }),
      makeRagCell(String(breakdown.droppedBelow5Count), breakdown.droppedBelow5Count > 0 ? -1 : 1, { align: 'center' })
    ],
    [
      makeBodyCell('Changed tier (improved / total)', { bold: true, fillColor: PPTX_COLORS.zebraBg }),
      makeRagCell(
        breakdown.tierChangedCount > 0
          ? `${breakdown.tierChangedImprovedCount} improved of ${breakdown.tierChangedCount}`
          : '0',
        breakdown.tierChangedCount === 0
          ? 0
          : breakdown.tierChangedImprovedCount > 0
            ? 1
            : -1,
        { align: 'center' }
      )
    ]
  ];

  overviewSlide.addTable(breakdownRows, {
    x: 0.45,
    y: 0.9,
    w: 9.1,
    h: 4.5,
    colW: [6.0, 3.1],
    rowH: [0.5, 0.66, 0.66, 0.66, 0.66, 0.66, 0.66],
    margin: 0.05,
    fontFace: 'Calibri',
    fontSize: 15,
    color: PPTX_COLORS.textDark,
    border: { type: 'solid', color: PPTX_COLORS.borderGray, pt: 0.75 },
    fill: { color: PPTX_COLORS.white },
    valign: 'middle',
    autoPage: false
  });

  overviewSlide.addShape('rect', {
    x: 0.45,
    y: 6.46,
    w: 9.1,
    h: 0.4,
    fill: { color: PPTX_COLORS.lightGreenTint },
    line: { color: PPTX_COLORS.accentGreen, width: 0.75 }
  });
  overviewSlide.addText(INDIVIDUAL_PROGRESS_NOTE, {
    x: 0.6,
    y: 6.48,
    w: 8.8,
    h: 0.36,
    fontSize: 12,
    bold: true,
    color: PPTX_COLORS.darkGreen,
    fontFace: 'Calibri',
    valign: 'middle',
    margin: 0
  });
  overviewSlide.addText(PPTX_FOOTER, {
    x: 0.45,
    y: 7.05,
    w: 9.1,
    h: 0.25,
    fontSize: 8.5,
    bold: true,
    color: PPTX_COLORS.ragRed,
    fontFace: 'Calibri',
    valign: 'middle'
  });

  overviewSlide.addNotes(
    stripIllegalXmlChars(
      `Individual Progress of Students Report — Breakdown\n` +
        `Snapshots compared: ${compLabel}\n` +
        `Total matched students: ${breakdown.totalMatched}.\n` +
        `RAG colour shading: Green = positive gain / benchmark gained, Amber = maintained / neutral, Red = decline / benchmark lost.\n` +
        `Following slides show the Top 10 students in each key category on one 4:3 slide per category (minimum 12pt font).`
    )
  );

  // Top 10 Category Slides (each category fits on ONE 4:3 slide at 12pt font)
  for (const cat of categories) {
    const mappedRows = cat.students.map((st, idx) => {
      const rawName =
        `${cleanText(st.surname)}, ${cleanText(st.firstName)}`.replace(/^,\s*|,\s*$/g, '') ||
        `Student ${idx + 1}`;
      const studentName = hideNames ? redact(rawName) : rawName;
      const baselineClass = redact(st.baselineClass || 'Unassigned');
      const currentClass = redact(st.currentClass || 'Unassigned');
      return {
        studentName,
        classDisplay: st.classChanged ? `${baselineClass} → ${currentClass}` : currentClass,
        tierTransitionShort: formatShortTierTransition(st) || '—',
        gradesDisplay: `${st.baselineResult ?? 'Not sat'} → ${st.currentResult ?? 'Not sat'}`,
        bothSat: st.bothSat,
        gradeChange: st.gradeChange,
        gradeChangeText: st.bothSat ? formatDelta(st.gradeChange, 1) : 'Not sat',
        progressChange: st.progressChange,
        progressShiftText: st.progressChange !== null ? formatDelta(st.progressChange, 2) : 'N/A',
        sen: st.sen || 'No SEN',
        disadvantaged: st.disadvantaged === 'Yes' ? 'Yes' : 'No'
      };
    });

    addIndividualProgressTableSlides(pres, {
      title: `Individual Student Progress: ${cat.title}`,
      notesText: `${cat.title} — ${compLabel}\nShowing top ${mappedRows.length} of ${cat.totalCount} matched students.\n${cat.explanation}`,
      rows: mappedRows,
      includeNote: true,
      noteText: INDIVIDUAL_PROGRESS_NOTE,
      fontSize: 12,
      rowsPerSlide: 10,
      showTierColumn: !!cat.showTierColumn
    });
  }
}

/**
 * Builds a standalone 4:3 PowerPoint (.pptx) presentation for the filtered & sorted Individual Student Progress Report.
 * Fits up to 12 students per slide at minimum 12pt font with RAG shading and Speaker Notes.
 */
export function buildIndividualProgressPresentation(reportData) {
  const pres = new pptxgen();
  pres.layout = 'LAYOUT_4x3';

  // Title & Breakdown Summary Slide
  const titleSlide = pres.addSlide();
  titleSlide.addShape('rect', {
    x: 0.45,
    y: 0.4,
    w: 9.1,
    h: 0.08,
    fill: { color: PPTX_COLORS.accentGreen }
  });
  titleSlide.addText('DIXONS UNITY ACADEMY · INDIVIDUAL STUDENT PROGRESS REPORT', {
    x: 0.45,
    y: 0.62,
    w: 9.1,
    h: 0.3,
    fontSize: 11,
    bold: true,
    color: PPTX_COLORS.accentGreen,
    fontFace: 'Calibri',
    valign: 'middle'
  });
  titleSlide.addText('Individual Student Progress', {
    x: 0.45,
    y: 0.96,
    w: 9.1,
    h: 0.55,
    fontSize: 28,
    bold: true,
    color: PPTX_COLORS.darkGreen,
    fontFace: 'Calibri',
    valign: 'middle'
  });

  const summaryRows = [
    [makeHeaderCell('Breakdown Metric'), makeHeaderCell('Students', { align: 'center' })],
    [makeBodyCell('Matched students matching filters', { bold: true }), makeBodyCell(String(reportData.counts.filteredCount), { bold: true, align: 'center' })],
    [makeBodyCell('Most Improved (+)', { fillColor: PPTX_COLORS.zebraBg }), makeRagCell(String(reportData.counts.improvedCount), reportData.counts.improvedCount > 0 ? 1 : 0, { align: 'center' })],
    [makeBodyCell('Maintained (0)'), makeRagCell(String(reportData.counts.maintainedCount), 0, { align: 'center' })],
    [makeBodyCell('Declined (−)', { fillColor: PPTX_COLORS.zebraBg }), makeRagCell(String(reportData.counts.declinedCount), reportData.counts.declinedCount > 0 ? -1 : 1, { align: 'center' })],
    [makeBodyCell('Reached Grade 5+'), makeRagCell(String(reportData.counts.reached5Count), reportData.counts.reached5Count > 0 ? 1 : 0, { align: 'center' })],
    [makeBodyCell('Dropped below Grade 5', { fillColor: PPTX_COLORS.zebraBg }), makeRagCell(String(reportData.counts.droppedBelow5Count), reportData.counts.droppedBelow5Count > 0 ? -1 : 1, { align: 'center' })],
    [
      makeBodyCell('Changed tier (improved / total)'),
      makeRagCell(
        reportData.counts.tierChangedCount > 0
          ? `${reportData.counts.tierChangedImprovedCount} improved of ${reportData.counts.tierChangedCount}`
          : '0',
        reportData.counts.tierChangedCount === 0
          ? 0
          : reportData.counts.tierChangedImprovedCount > 0
            ? 1
            : -1,
        { align: 'center' }
      )
    ]
  ];

  titleSlide.addTable(summaryRows, {
    x: 0.45,
    y: 1.75,
    w: 9.1,
    h: 4.4,
    colW: [6.0, 3.1],
    rowH: [0.46, 0.56, 0.56, 0.56, 0.56, 0.56, 0.56, 0.56],
    margin: 0.04,
    fontFace: 'Calibri',
    fontSize: 13,
    color: PPTX_COLORS.textDark,
    border: { type: 'solid', color: PPTX_COLORS.borderGray, pt: 0.6 },
    fill: { color: PPTX_COLORS.white },
    valign: 'middle',
    autoPage: false
  });

  titleSlide.addText(PPTX_FOOTER, {
    x: 0.45,
    y: 7.05,
    w: 9.1,
    h: 0.25,
    fontSize: 8.5,
    bold: true,
    color: PPTX_COLORS.ragRed,
    fontFace: 'Calibri',
    valign: 'middle'
  });

  titleSlide.addNotes(
    stripIllegalXmlChars(
      `Individual Student Progress Report\n` +
        `Snapshots: ${reportData.comparisonLabel}\n` +
        `Date: ${reportData.ukDateToday}\n` +
        `Active filters: ${reportData.filterSummaryText}\n` +
        `RAG colour shading: Green = improved, Amber = maintained, Red = declined.`
    )
  );

  // Paginated 4:3 slides (up to 12 students per slide at 12pt minimum font)
  addIndividualProgressTableSlides(pres, {
    title: 'Individual Student Progress',
    notesText: `Snapshots: ${reportData.comparisonLabel}\nActive filters: ${reportData.filterSummaryText}`,
    rows: reportData.rows,
    includeNote: false,
    fontSize: 12,
    rowsPerSlide: 12,
    showTierColumn: reportData.rows.some(r => r.tierChanged || r.baselineTier || r.currentTier)
  });

  return pres;
}

/**
 * Builds a Word (.docx) document for the filtered & sorted Individual Student Progress Report
 * styled according to DESIGN.md ("British Academy Modern").
 */
export function buildIndividualProgressWordDocument(reportData) {
  const tableBorders = {
    top: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
    bottom: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
    left: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
    right: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
    insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
    insideVertical: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER }
  };

  const makeCell = (text, { isHeader = false, bold = false, align = AlignmentType.LEFT, shading = null, size = 18 } = {}) => {
    const fill = isHeader ? COLOR_HEADER_BG : shading;
    return new TableCell({
      verticalAlign: VerticalAlign.CENTER,
      shading: fill ? { type: ShadingType.CLEAR, color: 'auto', fill } : undefined,
      margins: { top: 70, bottom: 70, left: 85, right: 85 },
      children: [
        new Paragraph({
          alignment: align,
          spacing: { before: 0, after: 0 },
          children: [
            new TextRun({
              text: String(text ?? ''),
              bold: isHeader || bold,
              font: isHeader ? FONT_HEADING : FONT_BODY,
              size,
              color: isHeader ? COLOR_PRIMARY : COLOR_TEXT
            })
          ]
        })
      ]
    });
  };

  const children = [];

  children.push(
    new Paragraph({
      spacing: { before: 0, after: 40 },
      border: { top: { style: BorderStyle.SINGLE, size: 18, color: COLOR_PRIMARY, space: 8 } },
      children: [
        new TextRun({
          text: 'Individual Student Progress Report',
          bold: true,
          font: FONT_HEADING,
          size: 32,
          color: COLOR_PRIMARY
        })
      ]
    })
  );

  children.push(
    new Paragraph({
      spacing: { before: 20, after: 60 },
      children: [
        new TextRun({
          text: `${reportData.comparisonLabel}  |  Date: ${reportData.ukDateToday}`,
          font: FONT_BODY,
          size: 20,
          color: COLOR_MUTED
        })
      ]
    })
  );

  children.push(
    new Paragraph({
      spacing: { before: 20, after: 140 },
      children: [
        new TextRun({
          text: `Active filters: ${reportData.filterSummaryText}`,
          bold: true,
          font: FONT_BODY,
          size: 19,
          color: COLOR_ACCENT
        })
      ]
    })
  );

  const summaryHeaders = ['Matched', 'Improved (+)', 'Maintained (0)', 'Declined (−)', 'Reached 5+', 'Dropped <5', 'Changed Tier'];
  const summaryValues = [
    String(reportData.counts.filteredCount),
    String(reportData.counts.improvedCount),
    String(reportData.counts.maintainedCount),
    String(reportData.counts.declinedCount),
    String(reportData.counts.reached5Count),
    String(reportData.counts.droppedBelow5Count),
    String(reportData.counts.tierChangedCount)
  ];

  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: tableBorders,
      rows: [
        new TableRow({
          tableHeader: true,
          children: summaryHeaders.map(h => makeCell(h, { isHeader: true, align: AlignmentType.CENTER, size: 17 }))
        }),
        new TableRow({
          children: summaryValues.map(v => makeCell(v, { bold: true, align: AlignmentType.CENTER, size: 19 }))
        })
      ]
    })
  );

  children.push(
    new Paragraph({
      heading: HeadingLevel.HEADING_1,
      spacing: { before: 240, after: 100 },
      children: [
        new TextRun({
          text: `Student Progress List (${reportData.counts.filteredCount} ${reportData.counts.filteredCount === 1 ? 'student' : 'students'})`,
          bold: true,
          font: FONT_HEADING,
          size: 24,
          color: COLOR_PRIMARY
        })
      ]
    })
  );

  const studentHeaders = [
    'Student',
    'Base Class',
    'Curr Class',
    'SEN',
    'PP',
    'Base Grade',
    'Curr Grade',
    'Grade Change',
    'Progress Shift',
    'Notes'
  ];

  const dataRows =
    reportData.rows.length > 0
      ? reportData.rows.map((r, idx) => {
          const zebra = idx % 2 === 1 ? COLOR_SUBTLE_BG : null;
          return new TableRow({
            children: [
              makeCell(r.studentName, { bold: true, shading: zebra }),
              makeCell(r.baselineClass, { shading: zebra }),
              makeCell(r.currentClass, { shading: zebra }),
              makeCell(r.sen, { align: AlignmentType.CENTER, shading: zebra }),
              makeCell(r.disadvantaged, { align: AlignmentType.CENTER, shading: zebra }),
              makeCell(r.baselineGrade, { align: AlignmentType.CENTER, shading: zebra }),
              makeCell(r.currentGrade, { align: AlignmentType.CENTER, shading: zebra }),
              makeCell(r.gradeChangeText, { bold: true, align: AlignmentType.CENTER, shading: zebra }),
              makeCell(r.progressShiftText, { align: AlignmentType.CENTER, shading: zebra }),
              makeCell(r.notesText, { shading: zebra })
            ]
          });
        })
      : [
          new TableRow({
            children: [
              makeCell('No matched students match the selected filters.', { shading: null }),
              ...Array.from({ length: 9 }, () => makeCell('', { shading: null }))
            ]
          })
        ];

  children.push(
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      borders: tableBorders,
      rows: [
        new TableRow({
          tableHeader: true,
          children: studentHeaders.map((h, i) =>
            makeCell(h, {
              isHeader: true,
              align: i >= 3 && i <= 8 ? AlignmentType.CENTER : AlignmentType.LEFT
            })
          )
        }),
        ...dataRows
      ]
    })
  );

  return new Document({
    creator: 'Class Snapshot Dashboard',
    title: 'Individual Student Progress Report',
    description: `Individual Student Progress Report generated in browser on ${reportData.ukDateToday}`,
    sections: [
      {
        properties: {
          page: {
            size: { width: 11906, height: 16838 },
            margin: { top: 850, right: 850, bottom: 850, left: 850 }
          }
        },
        children
      }
    ]
  });
}

/**
 * Builds an interactive, filterable Excel (.xlsx) workbook for Individual Student Progress.
 *
 * Sheet 1 ("Individual Progress"):
 * - Clean table starting at Row 1 with native Excel AutoFilter (!autofilter) enabled on ALL columns
 *   so teachers can immediately filter by Class, Movement, Tier, Tier Changed, SEN, Disadvantaged,
 *   Grade Change, or Progress Shift right inside Microsoft Excel.
 * - Numeric Grade Change and Progress Shift cells for native Excel number sorting & filtering.
 *
 * Sheet 2 ("Summary & Breakdown"):
 * - Snapshot comparison labels, export date, active filters, and category breakdown counts.
 */
export function buildIndividualProgressWorkbook(reportData) {
  const wb = XLSX.utils.book_new();

  const headers = [
    'Student',
    'Baseline Class',
    'Current Class',
    'Class Changed',
    'Baseline Tier',
    'Current Tier',
    'Tier Changed',
    'SEN Status',
    'Disadvantaged',
    'Baseline Grade',
    'Current Grade',
    'Grade Change',
    'Progress Shift',
    'Movement',
    'Notes'
  ];

  const dataRows = reportData.rows.map(r => [
    r.studentName,
    r.baselineClass,
    r.currentClass,
    r.classChanged ? 'Yes' : 'No',
    r.baselineTier || '—',
    r.currentTier || '—',
    r.tierChanged ? 'Yes' : 'No',
    r.sen,
    r.disadvantaged,
    r.baselineGrade,
    r.currentGrade,
    r.bothSat && r.gradeChange !== null ? Number(r.gradeChange) : 'Not sat',
    r.progressChange !== null ? Number(r.progressChange) : 'N/A',
    r.movementLabel,
    r.notesText
  ]);

  const ws = XLSX.utils.aoa_to_sheet([headers, ...dataRows]);

  // Enable Excel AutoFilter across the entire student progress table (Row 1 to last row)
  const lastRowIdx = Math.max(1, dataRows.length);
  ws['!autofilter'] = {
    ref: XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: lastRowIdx, c: headers.length - 1 }
    })
  };

  // Set readable column widths for Excel
  ws['!cols'] = [
    { wch: 24 }, // Student
    { wch: 15 }, // Baseline Class
    { wch: 15 }, // Current Class
    { wch: 14 }, // Class Changed
    { wch: 14 }, // Baseline Tier
    { wch: 14 }, // Current Tier
    { wch: 13 }, // Tier Changed
    { wch: 14 }, // SEN Status
    { wch: 14 }, // Disadvantaged
    { wch: 14 }, // Baseline Grade
    { wch: 14 }, // Current Grade
    { wch: 14 }, // Grade Change
    { wch: 14 }, // Progress Shift
    { wch: 18 }, // Movement
    { wch: 28 }  // Notes
  ];

  XLSX.utils.book_append_sheet(wb, ws, 'Individual Progress');

  // Sheet 2: Summary & Breakdown
  const summaryAoA = [
    ['Individual Student Progress Report — Summary & Breakdown'],
    ['Comparison', reportData.comparisonLabel],
    ['Date Exported', reportData.ukDateToday],
    ['Filters Applied at Export', reportData.filterSummaryText],
    ['Tip', 'Use the filter arrows in Row 1 of the "Individual Progress" sheet to filter by Class, Movement, Tier, SEN, Disadvantaged, or Grade Change directly inside Excel.'],
    [],
    ['Category', 'Students'],
    ['Total Matched Students (Exported)', reportData.counts.filteredCount],
    ['Most Improved (+)', reportData.counts.improvedCount],
    ['Students who maintain (0)', reportData.counts.maintainedCount],
    ['Students who decline (−)', reportData.counts.declinedCount],
    ['Reach Grade 5 (below 5 → 5+)', reportData.counts.reached5Count],
    ['Drop below Grade 5 (5+ → below 5)', reportData.counts.droppedBelow5Count],
    ['Changed tier (total)', reportData.counts.tierChangedCount],
    ['Changed tier & improved', reportData.counts.tierChangedImprovedCount]
  ];
  const summaryWs = XLSX.utils.aoa_to_sheet(summaryAoA);
  summaryWs['!cols'] = [{ wch: 36 }, { wch: 64 }];
  XLSX.utils.book_append_sheet(wb, summaryWs, 'Summary & Breakdown');

  return wb;
}

/**
 * Generates a styled, RAG-shaded Excel (.xlsx) binary with frozen Header Row 1 + Student Column A
 * and native Excel AutoFilter enabled.
 */
export async function buildStyledIndividualProgressExcelBuffer(reportData, outputType = 'uint8array') {
  const wb = buildIndividualProgressWorkbook(reportData);
  const rawBinary = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  return styleIndividualProgressXlsxBinary(rawBinary, reportData, outputType);
}

/**
 * Builds a clean filename for the Individual Student Progress export.
 */
export function buildIndividualProgressFileName(format = 'xlsx', ukDateToday = formatUKDate(new Date())) {
  const ext = format === 'docx' ? 'docx' : format === 'pptx' ? 'pptx' : 'xlsx';
  const cleanDate = cleanText(ukDateToday).replace(/[\\/:*?"<>|]+/g, ' ').trim();
  return `Individual_Student_Progress_${cleanDate}.${ext}`;
}

/**
 * Exports the Individual Student Progress Report in the chosen format ('xlsx' | 'pptx' | 'docx') directly in the browser.
 * Defaults to filterable, RAG-styled Excel (.xlsx) with frozen Header Row 1 and Student Column A.
 */
export async function exportIndividualProgressReport(
  comparisonData,
  {
    format = 'xlsx',
    filters = {},
    sortBy = 'gain-desc',
    hideNames = false,
    ukDateToday = formatUKDate(new Date())
  } = {}
) {
  const reportData = buildIndividualProgressReportData(comparisonData, {
    filters,
    sortBy,
    hideNames,
    ukDateToday
  });
  const fileName = buildIndividualProgressFileName(format, ukDateToday);

  if (format === 'docx') {
    const doc = buildIndividualProgressWordDocument(reportData);
    const blob = await Packer.toBlob(doc);
    const url = URL.createObjectURL(blob);
    try {
      const a = document.createElement('a');
      a.href = url;
      a.download = fileName;
      document.body.appendChild(a);
      a.click();
      document.body.removeChild(a);
    } finally {
      setTimeout(() => URL.revokeObjectURL(url), 1000);
    }
    return { fileName, reportData };
  }

  if (format === 'pptx') {
    const pres = buildIndividualProgressPresentation(reportData);
    await saveSanitizedPptx(pres, fileName);
    return { fileName, reportData };
  }

  // Default: Filterable, RAG-styled Excel Workbook (.xlsx) with frozen Student column + header row
  const blob = await buildStyledIndividualProgressExcelBuffer(reportData, 'blob');
  const url = URL.createObjectURL(blob);
  try {
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } finally {
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
  return { fileName, reportData };
}
