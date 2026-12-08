/**
 * SLT PowerPoint ("SLT Pack") Export Generator using PptxGenJS + shared HoD OOXML Sanitizer.
 * Runs 100% client-side in the browser. Zero pupil data leaves the browser.
 */

import pptxgen from 'pptxgenjs';
import {
  PPTX_COLORS,
  PPTX_FOOTER,
  makeBodyCell as rawMakeBodyCell,
  makeHeaderCell as rawMakeHeaderCell,
  makeRagCell as rawMakeRagCell,
  saveSanitizedPptx,
  stripIllegalXmlChars,
  writeSanitizedPptx
} from '../pptxSanitizer.js';

const makeHeaderCell = (text: unknown, opts?: Record<string, unknown>): pptxgen.TableCell =>
  rawMakeHeaderCell(text as string, opts) as unknown as pptxgen.TableCell;
const makeBodyCell = (text: unknown, opts?: Record<string, unknown>): pptxgen.TableCell =>
  rawMakeBodyCell(text as string, opts) as unknown as pptxgen.TableCell;
const makeRagCell = (text: unknown, numericValue: number | null, opts?: Record<string, unknown>): pptxgen.TableCell =>
  rawMakeRagCell(text as string, numericValue, opts) as unknown as pptxgen.TableCell;
import {
  buildActiveFiltersDescription,
  formatStudentDisplay,
  formatSuppressedLabel
} from './analysis';
import {
  buildAttendanceScatterSvgString,
  buildHeatmapSvgString,
  buildKs2ScatterSvgString,
  buildResidualsSvgString,
  svgStringToPngDataUrl
} from './charts';
import {
  DEFAULT_SLT_PPTX_SELECTION,
  GroupGapRow,
  SltAnalysisResult,
  SltFilters,
  SltPptxSlideSelection,
  SltSettings
} from './types';

const C = PPTX_COLORS;
const FONT = 'Calibri';
const SLIDE_L = 0.45;
const SLIDE_W = 9.1;

function formatUkDateToday(): string {
  return new Date().toLocaleDateString('en-GB', {
    day: 'numeric',
    month: 'long',
    year: 'numeric'
  });
}

function addChrome(slide: pptxgen.Slide, title: string, takeaway: string, notes: string) {
  slide.background = { color: C.white };
  slide.addShape('rect', {
    x: 0,
    y: 0,
    w: 10,
    h: 0.1,
    fill: { color: C.darkGreen }
  });
  slide.addText(stripIllegalXmlChars(title), {
    x: SLIDE_L,
    y: 0.2,
    w: SLIDE_W,
    h: 0.42,
    fontFace: FONT,
    fontSize: 20,
    bold: true,
    color: C.darkGreen,
    margin: 0
  });
  if (takeaway) {
    slide.addText(stripIllegalXmlChars(takeaway), {
      x: SLIDE_L,
      y: 0.62,
      w: SLIDE_W,
      h: 0.36,
      fontFace: FONT,
      fontSize: 10.5,
      color: C.textBody,
      fill: { color: C.lightGreenTint },
      margin: [3, 8, 3, 8],
      valign: 'middle'
    });
  }
  slide.addText(PPTX_FOOTER, {
    x: SLIDE_L,
    y: 7.12,
    w: SLIDE_W,
    h: 0.25,
    fontFace: FONT,
    fontSize: 8.5,
    color: C.textMuted,
    margin: 0
  });
  if (notes) {
    slide.addNotes(stripIllegalXmlChars(notes));
  }
}

function formatNum(v: number | null, dec = 2, signed = false): string {
  if (v === null) return '—';
  const sign = signed && v > 0 ? '+' : '';
  return `${sign}${v.toFixed(dec)}`;
}

function formatPct(v: number | null): string {
  if (v === null) return '—';
  return `${v.toFixed(1)}%`;
}

function describeShift(
  delta: number | null,
  unit: string,
  dec = 2,
  inverse = false,
  neutralThreshold = 0.05
): string {
  if (delta === null) return 'cannot be compared because baseline data is unavailable';
  if (Math.abs(delta) < neutralThreshold) return 'remained broadly steady';
  const dir = delta > 0 ? 'rose' : 'fell';
  const mag = Math.abs(delta).toFixed(dec);
  const qualifier = inverse
    ? delta > 0
      ? ' (a negative trend that needs attention)'
      : ' (an encouraging improvement)'
    : delta > 0
      ? ' (a positive improvement)'
      : ' (a decline that needs review)';
  return `${dir} by ${mag}${unit}${qualifier}`;
}

export interface BuildSltPptxOptions {
  analysis: SltAnalysisResult;
  filters: SltFilters;
  settings: SltSettings;
  selection?: SltPptxSlideSelection;
  anonymise?: boolean;
  ukDateToday?: string;
}

export async function buildSltPowerPointPresentation({
  analysis,
  filters,
  settings,
  selection = DEFAULT_SLT_PPTX_SELECTION,
  anonymise = false,
  ukDateToday = formatUkDateToday()
}: BuildSltPptxOptions): Promise<pptxgen> {
  const pres = new pptxgen();
  pres.layout = 'LAYOUT_4x3';
  pres.author = 'Dixons Unity Academy';
  pres.subject = 'SLT Whole-School Broadsheet Comparison';
  pres.title = `SLT Pack: ${analysis.snapshotALabel} vs ${analysis.snapshotBLabel}`;

  const filterLines = buildActiveFiltersDescription(filters, analysis.hasEalData);
  const suppText = formatSuppressedLabel(settings.suppressionThreshold);
  const labelA = analysis.snapshotALabel;
  const labelB = analysis.snapshotBLabel;
  const totalB = analysis.studentsB.length;

  // Pre-render high-res chart images in browser (gracefully null in Node tests)
  const [resImg, heatmapImg, ks2Img, attImg] = await Promise.all([
    selection.subjectResiduals
      ? svgStringToPngDataUrl(buildResidualsSvgString(analysis.subjects, labelA, labelB))
      : Promise.resolve(null),
    selection.heatmap
      ? svgStringToPngDataUrl(
          buildHeatmapSvgString(
            analysis.subjects.map(s => s.subject),
            analysis.heatmapGroups,
            analysis.heatmapCells,
            'residual'
          )
        )
      : Promise.resolve(null),
    selection.progressScatter
      ? svgStringToPngDataUrl(buildKs2ScatterSvgString(analysis.ks2ScatterB))
      : Promise.resolve(null),
    selection.attendance
      ? svgStringToPngDataUrl(buildAttendanceScatterSvgString(analysis.attendanceScatterB))
      : Promise.resolve(null)
  ]);

  // 1. Title Slide
  if (selection.title) {
    const s = pres.addSlide();
    s.background = { color: C.darkGreen };
    s.addText('DIXONS UNITY ACADEMY', {
      x: 0.7, y: 1.1, w: 8.6, h: 0.4,
      fontFace: FONT, fontSize: 13, bold: true, color: 'A8D5AD', margin: 0
    });
    s.addText('Senior Leadership Team (SLT) Analysis Pack', {
      x: 0.7, y: 1.6, w: 8.6, h: 1.1,
      fontFace: FONT, fontSize: 30, bold: true, color: C.white, margin: 0
    });
    s.addText(`${labelA}  →  ${labelB}`, {
      x: 0.7, y: 2.8, w: 8.6, h: 0.55,
      fontFace: FONT, fontSize: 18, color: 'DCFCE7', margin: 0
    });
    s.addText(
      `Date: ${ukDateToday}\nCohort: ${totalB} students (${filters.cohortScope === 'matched' ? 'Matched cohort' : 'All students in each snapshot'})\nFilters: ${filterLines.join(' · ')}${anonymise ? '\nPrivacy: Student names anonymised (Admission Numbers only)' : ''}`,
      {
        x: 0.7, y: 3.7, w: 8.6, h: 1.8,
        fontFace: FONT, fontSize: 12.5, color: C.white, lineSpacingMultiple: 1.35, margin: 0
      }
    );
    s.addText(PPTX_FOOTER, {
      x: 0.7, y: 6.9, w: 8.6, h: 0.3,
      fontFace: FONT, fontSize: 9, color: 'CBD5E1', margin: 0
    });
    const scopeExpl =
      filters.cohortScope === 'matched'
        ? `It focuses on the matched cohort of ${totalB} students who appear in both assessment snapshots, giving a fair like-for-like view of how results have changed.`
        : `It includes all students present in each snapshot (${analysis.studentsA.length} in ${labelA} and ${totalB} in ${labelB}), including leavers and joiners.`;
    const titleNotes = [
      `What you are seeing: This cover slide introduces the Senior Leadership Team whole-school results pack for Dixons Unity Academy, comparing ${labelA} against ${labelB} (prepared on ${ukDateToday}).`,
      `Cohort and filters: ${scopeExpl} Active filters for this pack: ${filterLines.join('; ')}.${anonymise ? ' Student names are hidden throughout and replaced with Admission Numbers.' : ''}`,
      `How to use this pack: The slides move from whole-school headline results and top wins/concerns, down into individual subjects, fair value-added subject residuals, equity gaps between student groups, progress from primary school, student movement, quick-win borderline cohorts, attendance, and practical next steps for leaders.`
    ].join('\n\n');
    s.addNotes(stripIllegalXmlChars(titleNotes));
  }

  // 2. Headline KPIs
  if (selection.kpis) {
    const s = pres.addSlide();
    const kpiByKey = (key: string) => analysis.kpis.find(k => k.key === key);
    const a8 = kpiByKey('a8');
    const p8 = kpiByKey('p8');
    const em4 = kpiByKey('em4');
    const em5 = kpiByKey('em5');
    const ebaccAps = kpiByKey('ebaccAps');
    const att = kpiByKey('attendance');
    const ux = kpiByKey('uxPct');

    const takeaway = `Headline shift: A8 ${formatNum(a8?.valueB ?? null, 2)} (${formatNum(a8?.delta ?? null, 2, true)}), P8 est. ${formatNum(p8?.valueB ?? null, 2, true)}, E&M 4+ ${formatPct(em4?.valueB ?? null)}.`;

    const kpiNarrative = [
      `What you are seeing: This table shows the school's main headline figures side by side. The middle columns compare ${labelA} with ${labelB}, and the colour-coded Change column highlights improvements in green, broadly unchanged figures in amber, and declines in red.`,
      `Attainment and progress: Average Attainment 8 (a student's combined score across their best eight qualifications, where 10 points equals roughly one grade across all subjects) moved from ${formatNum(a8?.valueA ?? null, 2)} to ${formatNum(a8?.valueB ?? null, 2)} — it ${describeShift(a8?.delta ?? null, ' points', 2)}. Estimated Progress 8 moved from ${formatNum(p8?.valueA ?? null, 2, true)} to ${formatNum(p8?.valueB ?? null, 2, true)} across ${analysis.p8CountB} students with primary school (KS2) scores. Remember that Progress 8 here is an internal mock estimate, not an official DfE measure, and ${analysis.noKs2ExcludedCountB} student(s) without KS2 scores are excluded.`,
      `English, Maths, EBacc and attendance: Students achieving Grade 4 or above in both English and Maths moved from ${formatPct(em4?.valueA ?? null)} to ${formatPct(em4?.valueB ?? null)} (${describeShift(em4?.delta ?? null, ' percentage points', 1)}), while Grade 5 or above moved from ${formatPct(em5?.valueA ?? null)} to ${formatPct(em5?.valueB ?? null)}. Average EBacc points moved from ${formatNum(ebaccAps?.valueA ?? null, 2)} to ${formatNum(ebaccAps?.valueB ?? null, 2)}, whole-school attendance moved from ${formatPct(att?.valueA ?? null)} to ${formatPct(att?.valueB ?? null)}, and the share of students with any U (ungraded) or X (absent) entry moved from ${formatPct(ux?.valueA ?? null)} to ${formatPct(ux?.valueB ?? null)} (${describeShift(ux?.delta ?? null, ' percentage points', 1, true)}).`,
      analysis.apImpact.apCountB > 0
        ? `Alternative Provision / Connect context: ${analysis.apImpact.apCountB} student(s) in this cohort are in AP or Connect provision. Excluding them would shift whole-school Attainment 8 by ${formatNum(analysis.apImpact.a8Diff, 2, true)} points (to ${formatNum(analysis.apImpact.a8ExclApB, 2)}).`
        : `Alternative Provision / Connect context: No AP or Connect students are present in this filtered view.`
    ].join('\n\n');

    addChrome(s, 'Whole-School Headline KPIs', takeaway, kpiNarrative);

    const header = [
      makeHeaderCell('Measure', { align: 'left' }),
      makeHeaderCell(labelA, { align: 'center' }),
      makeHeaderCell(labelB, { align: 'center' }),
      makeHeaderCell('Change (A → B)', { align: 'center' }),
      makeHeaderCell('Notes', { align: 'left' })
    ];

    const fmtVal = (v: number | null, fmt: string) => {
      if (v === null) return '—';
      if (fmt === 'int') return String(Math.round(v));
      if (fmt === 'pct1') return `${v.toFixed(1)}%`;
      if (fmt === 'signed2') return `${v > 0 ? '+' : ''}${v.toFixed(2)}`;
      return v.toFixed(2);
    };

    const rows = analysis.kpis.map((k, idx) => {
      const bg = idx % 2 === 1 ? C.zebraBg : C.white;
      const deltaStr =
        k.delta === null
          ? '—'
          : k.format === 'pct1'
            ? `${k.delta > 0 ? '+' : ''}${k.delta.toFixed(1)} pp`
            : k.format === 'int'
              ? `${k.delta > 0 ? '+' : ''}${Math.round(k.delta)}`
              : `${k.delta > 0 ? '+' : ''}${k.delta.toFixed(2)}`;
      return [
        makeBodyCell(k.label, { bold: true, fillColor: bg }),
        makeBodyCell(fmtVal(k.valueA, k.format), { align: 'center', fillColor: bg }),
        makeBodyCell(fmtVal(k.valueB, k.format), { bold: true, align: 'center', fillColor: bg }),
        k.key === 'cohortSize'
          ? makeBodyCell(deltaStr, { align: 'center', fillColor: bg })
          : makeRagCell(deltaStr, k.delta, { inverse: Boolean(k.inverse), neutralBand: 0.05 }),
        makeBodyCell(k.subtext || '', { fillColor: bg, color: C.textMuted })
      ];
    });

    s.addTable([header, ...rows], {
      x: SLIDE_L,
      y: 1.12,
      w: SLIDE_W,
      colW: [2.2, 1.4, 1.4, 1.4, 2.7],
      rowH: 0.44,
      fontFace: FONT,
      fontSize: 10.5,
      border: { type: 'solid', color: C.borderGray, pt: 0.5 },
      valign: 'middle'
    });
  }

  // 3. Key Messages
  if (selection.keyMessages) {
    const s = pres.addSlide();
    const pos = analysis.keyMessages.positives;
    const neg = analysis.keyMessages.negatives;
    const topPosSummary =
      pos.length > 0
        ? `The standout positive stories are: ${pos
            .slice(0, 3)
            .map(m => `${m.headline} (${m.detail})`)
            .join('; ')}.`
        : 'No major positive movements crossed the highlight threshold under the current filters.';
    const topNegSummary =
      neg.length > 0
        ? `The main areas needing leadership scrutiny are: ${neg
            .slice(0, 3)
            .map(m => `${m.headline} (${m.detail})`)
            .join('; ')}.`
        : 'No major negative shifts crossed the alert threshold under the current filters.';

    const keyMsgNotes = [
      `What you are seeing: This slide automatically scans every whole-school headline, subject grade, subject residual, and student-group gap between ${labelA} and ${labelB}. The green column on the left lists the five biggest improvements to celebrate and learn from; the red column on the right lists the five biggest drops or widening gaps that need attention first.`,
      `Positives to highlight: ${topPosSummary}`,
      `Concerns to prioritise: ${topNegSummary}`,
      `Talking point: Use this slide to set the agenda for the rest of the meeting — the slides that follow unpack the evidence behind each of these headlines.`
    ].join('\n\n');

    addChrome(
      s,
      'Key Messages: Biggest Positive & Negative Shifts',
      'Automated summary of the largest whole-school, subject, residual, and gap movements.',
      keyMsgNotes
    );

    s.addText('Top 5 Positive Changes', {
      x: SLIDE_L, y: 1.15, w: 4.4, h: 0.35,
      fontFace: FONT, fontSize: 13, bold: true, color: C.ragGreen, fill: { color: C.ragGreenBg }, margin: [3, 8, 3, 8]
    });
    const posLines = (pos.length > 0
      ? pos.map((m, i) => `${i + 1}. ${m.headline}\n    ${m.detail}`)
      : ['No significant positive shifts under current filters.']
    ).join('\n\n');
    s.addText(stripIllegalXmlChars(posLines), {
      x: SLIDE_L, y: 1.58, w: 4.4, h: 5.2,
      fontFace: FONT, fontSize: 10.5, color: C.textDark, valign: 'top', margin: [4, 6, 4, 6]
    });

    s.addText('Top 5 Areas of Concern', {
      x: SLIDE_L + 4.7, y: 1.15, w: 4.4, h: 0.35,
      fontFace: FONT, fontSize: 13, bold: true, color: C.ragRed, fill: { color: C.ragRedBg }, margin: [3, 8, 3, 8]
    });
    const negLines = (neg.length > 0
      ? neg.map((m, i) => `${i + 1}. ${m.headline}\n    ${m.detail}`)
      : ['No significant negative shifts under current filters.']
    ).join('\n\n');
    s.addText(stripIllegalXmlChars(negLines), {
      x: SLIDE_L + 4.7, y: 1.58, w: 4.4, h: 5.2,
      fontFace: FONT, fontSize: 10.5, color: C.textDark, valign: 'top', margin: [4, 6, 4, 6]
    });
  }

  // 4. Subject Comparison (Native editable bar chart + summary table)
  if (selection.subjectComparison) {
    const s = pres.addSlide();
    const sortedSubs = [...analysis.subjects]
      .filter(r => r.b.avgPoints !== null)
      .sort((a, b) => (b.b.avgPoints ?? 0) - (a.b.avgPoints ?? 0));
    const topSub = sortedSubs[0];
    const bottomSub = sortedSubs[sortedSubs.length - 1];
    const withDelta = sortedSubs.filter(r => r.avgPointsDelta !== null);
    const biggestRiser = [...withDelta].sort((a, b) => (b.avgPointsDelta ?? -99) - (a.avgPointsDelta ?? -99))[0];
    const biggestFaller = [...withDelta].sort((a, b) => (a.avgPointsDelta ?? 99) - (b.avgPointsDelta ?? 99))[0];
    const highUxSubs = sortedSubs.filter(r => (r.b.pctU ?? 0) + (r.b.pctX ?? 0) >= 10);

    const subNotes = [
      `What you are seeing: The bar chart at the top compares each subject's average grade on the 0 to 9 GCSE point scale (with BTEC and Combined Science converted onto the same scale). Light blue bars show ${labelA} and dark blue bars show ${labelB}, arranged from the highest-scoring subject on the left to the lowest on the right. The table below gives entry counts, latest average grade, grade change, Grade 4+ and 5+ pass rates, and the percentage of U (ungraded) and X (absent) results for the top subjects.`,
      topSub && bottomSub
        ? `Highest and lowest grades: Across ${sortedSubs.length} subjects with valid grades in ${labelB}, ${topSub.subject} achieved the highest average grade at ${formatNum(topSub.b.avgPoints, 2)} (${formatPct(topSub.b.pct4Plus)} at Grade 4+, ${topSub.b.entries} entries), while ${bottomSub.subject} had the lowest average at ${formatNum(bottomSub.b.avgPoints, 2)} (${formatPct(bottomSub.b.pct4Plus)} at Grade 4+, ${bottomSub.b.entries} entries).`
        : `No comparable subject averages are available under the current filters.`,
      biggestRiser && biggestFaller
        ? `Biggest movers: The strongest average grade gain between ${labelA} and ${labelB} was in ${biggestRiser.subject} (${formatNum(biggestRiser.avgPointsDelta, 2, true)} grades, moving to ${formatNum(biggestRiser.b.avgPoints, 2)}). The largest drop was in ${biggestFaller.subject} (${formatNum(biggestFaller.avgPointsDelta, 2, true)} grades, moving to ${formatNum(biggestFaller.b.avgPoints, 2)}).`
        : `Not enough paired subjects were available to calculate grade changes between snapshots.`,
      highUxSubs.length > 0
        ? `U and X watch: ${highUxSubs.length} subject(s) have 10% or more combined U and X entries in ${labelB} — including ${highUxSubs
            .slice(0, 3)
            .map(r => `${r.subject} (${formatPct(r.b.pctU)} U, ${formatPct(r.b.pctX)} X)`)
            .join(', ')}. Remember that U means a student sat the paper and scored zero marks (included in averages), whereas X means the student was absent (excluded from averages).`
        : `U and X watch: No subject reached 10% combined U and X entries in ${labelB}.`
    ].join('\n\n');

    addChrome(
      s,
      'Subject Performance Comparison (A vs B)',
      topSub && bottomSub
        ? `Highest avg grade: ${topSub.subject} (${topSub.b.avgPoints?.toFixed(2)}); lowest: ${bottomSub.subject} (${bottomSub.b.avgPoints?.toFixed(2)}).`
        : 'Subject average points across Snapshot A and Snapshot B.',
      subNotes
    );

    const chartSubs = sortedSubs.slice(0, 14);
    if (chartSubs.length > 0) {
      s.addChart('bar', [
        {
          name: labelA,
          labels: chartSubs.map(r => r.subject.slice(0, 14)),
          values: chartSubs.map(r => Number((r.a.avgPoints ?? 0).toFixed(2)))
        },
        {
          name: labelB,
          labels: chartSubs.map(r => r.subject.slice(0, 14)),
          values: chartSubs.map(r => Number((r.b.avgPoints ?? 0).toFixed(2)))
        }
      ], {
        x: SLIDE_L,
        y: 1.12,
        w: SLIDE_W,
        h: 3.1,
        barDir: 'col',
        barGrouping: 'clustered',
        chartColors: ['56B4E9', '0072B2'],
        valAxisMinVal: 0,
        valAxisMaxVal: 9,
        showLegend: true,
        legendPos: 't',
        catAxisLabelFontSize: 8.5,
        valAxisLabelFontSize: 9
      });
    }

    const tableSubs = sortedSubs.slice(0, 8);
    const hdr = [
      makeHeaderCell('Subject'),
      makeHeaderCell('Entries', { align: 'center' }),
      makeHeaderCell('Avg (B)', { align: 'center' }),
      makeHeaderCell('Δ Grade', { align: 'center' }),
      makeHeaderCell('% 4+', { align: 'center' }),
      makeHeaderCell('% 5+', { align: 'center' }),
      makeHeaderCell('% U / X', { align: 'center' })
    ];
    const body = tableSubs.map((r, i) => {
      const bg = i % 2 === 1 ? C.zebraBg : C.white;
      return [
        makeBodyCell(r.subject, { bold: true, fillColor: bg }),
        makeBodyCell(String(r.b.entries), { align: 'center', fillColor: bg }),
        makeBodyCell(formatNum(r.b.avgPoints), { bold: true, align: 'center', fillColor: bg }),
        makeRagCell(formatNum(r.avgPointsDelta, 2, true), r.avgPointsDelta, { neutralBand: 0.05 }),
        makeBodyCell(formatPct(r.b.pct4Plus), { align: 'center', fillColor: bg }),
        makeBodyCell(formatPct(r.b.pct5Plus), { align: 'center', fillColor: bg }),
        makeBodyCell(`${formatPct(r.b.pctU)} / ${formatPct(r.b.pctX)}`, { align: 'center', fillColor: bg })
      ];
    });
    s.addTable([hdr, ...body], {
      x: SLIDE_L,
      y: 4.32,
      w: SLIDE_W,
      colW: [2.5, 0.9, 1.0, 1.1, 1.0, 1.0, 1.6],
      rowH: 0.28,
      fontFace: FONT,
      fontSize: 9.5,
      border: { type: 'solid', color: C.borderGray, pt: 0.5 },
      valign: 'middle'
    });
  }

  // 5. Subject Residuals
  if (selection.subjectResiduals) {
    const s = pres.addSlide();
    const flagged = analysis.subjects.filter(r => r.residualFlagged);
    const sortedRes = [...analysis.subjects]
      .filter(r => r.b.avgResidual !== null)
      .sort((a, b) => (b.b.avgResidual ?? 0) - (a.b.avgResidual ?? 0));
    const bestRes = sortedRes[0];
    const worstRes = sortedRes[sortedRes.length - 1];

    const resNotes = [
      `What you are seeing: This slide shows subject residuals — the fairest way to judge subject performance across a mixed curriculum. A residual takes each student's grade in a subject and subtracts their own average grade across all their other subjects. Because every student is compared against themselves, it removes the effect of which students opted for the course. A positive figure (to the right of zero) means students did better here than in their other subjects; a negative figure (to the left of zero) means they did worse.`,
      bestRes && worstRes
        ? `Strongest and weakest relative performance in ${labelB}: Students outperformed their other subjects most strongly in ${bestRes.subject} (residual ${formatNum(bestRes.b.avgResidual, 2, true)} grades) and underperformed their other subjects most in ${worstRes.subject} (residual ${formatNum(worstRes.b.avgResidual, 2, true)} grades).`
        : `No subject residuals are available under the current filters.`,
      flagged.length > 0
        ? `Flagged shifts: ${flagged.length} subject(s) shifted by more than ±${settings.residualFlagThreshold.toFixed(2)} grades between ${labelA} and ${labelB}: ${flagged
            .slice(0, 5)
            .map(
              f =>
                `${f.subject} (${formatNum(f.a.avgResidual, 2, true)} to ${formatNum(f.b.avgResidual, 2, true)}, change ${formatNum(f.residualDelta, 2, true)})`
            )
            .join('; ')}.`
        : `Flagged shifts: No subject residual moved by more than ±${settings.residualFlagThreshold.toFixed(2)} grades between snapshots, suggesting stable relative performance across departments.`,
      `How to read this carefully: A sudden drop in residual does not automatically mean weaker teaching — always check mock paper difficulty, grade boundaries, entry tiering, and marking standardisation first.`
    ].join('\n\n');

    addChrome(
      s,
      'Subject Residuals (Key SLT Value-Added Measure)',
      flagged.length > 0
        ? `${flagged.length} subject(s) shifted by > ±${settings.residualFlagThreshold.toFixed(2)}: ${flagged.slice(0, 4).map(f => f.subject).join(', ')}.`
        : `No subject residuals shifted beyond ±${settings.residualFlagThreshold.toFixed(2)} between snapshots.`,
      resNotes
    );

    if (resImg) {
      s.addImage({ data: resImg, x: SLIDE_L, y: 1.1, w: SLIDE_W, h: 5.5, sizing: { type: 'contain', w: SLIDE_W, h: 5.5 } });
    } else {
      const topRes = sortedRes.slice(0, 14);
      const hdr = [
        makeHeaderCell('Subject'),
        makeHeaderCell('Residual (A)', { align: 'center' }),
        makeHeaderCell('Residual (B)', { align: 'center' }),
        makeHeaderCell('Change', { align: 'center' }),
        makeHeaderCell('Flag', { align: 'center' })
      ];
      const rows = topRes.map((r, i) => {
        const bg = i % 2 === 1 ? C.zebraBg : C.white;
        return [
          makeBodyCell(r.subject, { bold: true, fillColor: bg }),
          makeBodyCell(formatNum(r.a.avgResidual, 2, true), { align: 'center', fillColor: bg }),
          makeRagCell(formatNum(r.b.avgResidual, 2, true), r.b.avgResidual, { neutralBand: 0.15 }),
          makeRagCell(formatNum(r.residualDelta, 2, true), r.residualDelta, { neutralBand: 0.05 }),
          makeBodyCell(r.residualFlagged ? 'Flagged' : '—', { align: 'center', fillColor: bg })
        ];
      });
      s.addTable([hdr, ...rows], {
        x: SLIDE_L,
        y: 1.15,
        w: SLIDE_W,
        colW: [3.3, 1.4, 1.4, 1.5, 1.5],
        rowH: 0.36,
        fontFace: FONT,
        fontSize: 10,
        border: { type: 'solid', color: C.borderGray, pt: 0.5 },
        valign: 'middle'
      });
    }
  }

  // 6. One slide per Group Gap (Disadvantaged, Sex, SEN, Prior Attainment)
  const addGroupGapSlide = (dim: GroupGapRow['dimension'], title: string) => {
    const dimRows = analysis.groupGaps.filter(g => g.dimension === dim);
    if (dimRows.length === 0) return;
    const s = pres.addSlide();
    const focal = dimRows.find(r => !r.isComparator && !r.suppressedB);
    const takeaway = focal
      ? `${focal.groupLabel} vs ${focal.comparatorLabel} A8 gap: ${formatNum(focal.gapA8_A, 2, true)} → ${formatNum(focal.gapA8_B, 2, true)} (${focal.gapStatus}).`
      : `Group gap summary for ${title} (suppression threshold n < ${settings.suppressionThreshold}).`;

    const visibleRows = dimRows.filter(r => !r.suppressedB);
    const suppressedRows = dimRows.filter(r => r.suppressedB);
    const rowNarratives = visibleRows.map(r => {
      const base = `${r.groupLabel} (${r.nB} students): Attainment 8 moved from ${formatNum(r.a8A, 1)} to ${formatNum(r.a8B, 1)}, with estimated Progress 8 of ${formatNum(r.p8B, 2, true)}, ${formatPct(r.em4B)} achieving English & Maths 4+, and ${formatPct(r.attB)} average attendance.`;
      if (r.isComparator) {
        return `${base} This group serves as the benchmark comparator on this slide.`;
      }
      return `${base} Compared with ${r.comparatorLabel}, the Attainment 8 gap moved from ${formatNum(r.gapA8_A, 1, true)} to ${formatNum(r.gapA8_B, 1, true)} points — meaning the gap is currently ${r.gapStatus.toLowerCase()}.`;
    });

    const gapNotes = [
      `What you are seeing: This slide compares results across ${title}. The table at the top tracks student numbers, Attainment 8 (moving from ${labelA} to ${labelB}), estimated Progress 8, English & Maths pass rates, and attendance. The final two columns show the Attainment 8 gap compared with the benchmark group and whether that gap is Closing (green), Stable (amber), or Widening (red). The bar chart underneath plots Attainment 8 in ${labelA} (light blue) against ${labelB} (dark blue).`,
      rowNarratives.length > 0
        ? `What the numbers show:\n${rowNarratives.map(line => `- ${line}`).join('\n')}`
        : `All groups on this slide fall below the small-group suppression threshold of ${settings.suppressionThreshold} students.`,
      suppressedRows.length > 0
        ? `Privacy and small groups: ${suppressedRows.map(r => `${r.groupLabel} (n=${r.nB})`).join(', ')} ${suppressedRows.length === 1 ? 'has' : 'have'} fewer than ${settings.suppressionThreshold} students, so averages are hidden to avoid misleading figures and protect student privacy.`
        : `All groups on this slide have at least ${settings.suppressionThreshold} students, so no figures needed to be suppressed.`
    ].join('\n\n');

    addChrome(s, `Group Gaps: ${title}`, takeaway, gapNotes);

    const hdr = [
      makeHeaderCell('Group'),
      makeHeaderCell('n (B)', { align: 'center' }),
      makeHeaderCell('A8 (A→B)', { align: 'center' }),
      makeHeaderCell('P8 (B)', { align: 'center' }),
      makeHeaderCell('E&M 4+', { align: 'center' }),
      makeHeaderCell('E&M 5+', { align: 'center' }),
      makeHeaderCell('Att %', { align: 'center' }),
      makeHeaderCell('Gap (A→B)', { align: 'center' }),
      makeHeaderCell('Trend', { align: 'center' })
    ];

    const body = dimRows.map((r, idx) => {
      const bg = idx % 2 === 1 ? C.zebraBg : C.white;
      if (r.suppressedB) {
        return [
          makeBodyCell(r.groupLabel, { bold: true, fillColor: bg }),
          makeBodyCell(String(r.nB), { align: 'center', fillColor: bg }),
          makeBodyCell(suppText, { align: 'center', fillColor: bg, color: C.textMuted }),
          makeBodyCell('—', { align: 'center', fillColor: bg }),
          makeBodyCell('—', { align: 'center', fillColor: bg }),
          makeBodyCell('—', { align: 'center', fillColor: bg }),
          makeBodyCell('—', { align: 'center', fillColor: bg }),
          makeBodyCell('—', { align: 'center', fillColor: bg }),
          makeBodyCell('Suppressed', { align: 'center', fillColor: bg, color: C.textMuted })
        ];
      }
      const trendScore = r.gapStatus === 'Closing' ? 1 : r.gapStatus === 'Widening' ? -1 : r.gapStatus === 'Stable' ? 0 : null;
      return [
        makeBodyCell(r.groupLabel, { bold: true, fillColor: bg }),
        makeBodyCell(String(r.nB), { align: 'center', fillColor: bg }),
        makeBodyCell(`${formatNum(r.a8A, 1)} → ${formatNum(r.a8B, 1)}`, { align: 'center', fillColor: bg }),
        makeBodyCell(formatNum(r.p8B, 2, true), { align: 'center', fillColor: bg }),
        makeBodyCell(formatPct(r.em4B), { align: 'center', fillColor: bg }),
        makeBodyCell(formatPct(r.em5B), { align: 'center', fillColor: bg }),
        makeBodyCell(formatPct(r.attB), { align: 'center', fillColor: bg }),
        makeBodyCell(`${formatNum(r.gapA8_A, 1, true)} → ${formatNum(r.gapA8_B, 1, true)}`, { align: 'center', fillColor: bg }),
        trendScore !== null
          ? makeRagCell(r.gapStatus, trendScore)
          : makeBodyCell(r.gapStatus, { align: 'center', fillColor: bg, color: C.textMuted })
      ];
    });

    s.addTable([hdr, ...body], {
      x: SLIDE_L,
      y: 1.2,
      w: SLIDE_W,
      colW: [1.55, 0.65, 1.25, 0.85, 0.85, 0.85, 0.85, 1.3, 0.95],
      rowH: 0.48,
      fontFace: FONT,
      fontSize: 10,
      border: { type: 'solid', color: C.borderGray, pt: 0.5 },
      valign: 'middle'
    });

    const chartRows = dimRows.filter(r => !r.suppressedB && r.a8B !== null);
    if (chartRows.length > 0) {
      s.addChart('bar', [
        {
          name: labelA,
          labels: chartRows.map(r => r.groupLabel),
          values: chartRows.map(r => Number((r.a8A ?? 0).toFixed(2)))
        },
        {
          name: labelB,
          labels: chartRows.map(r => r.groupLabel),
          values: chartRows.map(r => Number((r.a8B ?? 0).toFixed(2)))
        }
      ], {
        x: SLIDE_L,
        y: 3.6,
        w: SLIDE_W,
        h: 3.2,
        barDir: 'col',
        barGrouping: 'clustered',
        chartColors: ['56B4E9', '0072B2'],
        showLegend: true,
        legendPos: 't',
        valAxisMinVal: 0
      });
    }
  };

  if (selection.gapDisadvantaged) addGroupGapSlide('disadvantaged', 'Disadvantaged vs Non-Disadvantaged');
  if (selection.gapSex) addGroupGapSlide('sex', 'Sex (Male vs Female)');
  if (selection.gapSen) addGroupGapSlide('sen', 'SEN Status');
  if (selection.gapPriorAttainment) addGroupGapSlide('priorAttainment', 'Prior Attainment Bands');

  // 7. Subject × Group Heatmap
  if (selection.heatmap) {
    const s = pres.addSlide();
    const validCells = analysis.heatmapCells.filter(c => !c.suppressed && c.residual !== null);
    const groupLabelMap = new Map(analysis.heatmapGroups.map(g => [g.key, g.label]));
    const strongestGreens = [...validCells]
      .filter(c => (c.residual ?? 0) >= 0.3)
      .sort((a, b) => (b.residual ?? 0) - (a.residual ?? 0))
      .slice(0, 3);
    const deepestReds = [...validCells]
      .filter(c => (c.residual ?? 0) <= -0.3)
      .sort((a, b) => (a.residual ?? 0) - (b.residual ?? 0))
      .slice(0, 3);

    const heatmapNotes = [
      `What you are seeing: This colour grid crosses every subject (rows) with key student groups (columns) in ${labelB}. Each box shows the subject residual — how much higher or lower that group scored in that subject compared with their own grades in all other subjects. Green boxes (+0.30 or higher) show pockets of real strength; red boxes (−0.30 or lower) show where a specific group is falling behind their usual standard; neutral boxes are close to zero; and grey boxes are hidden because fewer than ${settings.suppressionThreshold} students were in that group.`,
      strongestGreens.length > 0
        ? `Bright spots (green cells): The strongest positive pockets are ${strongestGreens
            .map(c => `${groupLabelMap.get(c.groupKey) || c.groupKey} in ${c.subject} (${formatNum(c.residual, 2, true)} grades, n=${c.n})`)
            .join('; ')}.`
        : `Bright spots: No unsuppressed subject-by-group cell reached +0.30 or above in ${labelB}.`,
      deepestReds.length > 0
        ? `Priority equity pockets (red cells): The sharpest relative dips are ${deepestReds
            .map(c => `${groupLabelMap.get(c.groupKey) || c.groupKey} in ${c.subject} (${formatNum(c.residual, 2, true)} grades, n=${c.n})`)
            .join('; ')}.`
        : `Priority equity pockets: No unsuppressed subject-by-group cell fell to −0.30 or below in ${labelB}.`,
      `How to use this slide: Scan down a column (for example, Disadvantaged or Male) to see whether a group struggles across the board or only in a few specific subjects.`
    ].join('\n\n');

    addChrome(
      s,
      `Subject × Group Residual Heatmap (${labelB})`,
      `Green ≥ +0.30 residual · Red ≤ −0.30 residual · Cells with n < ${settings.suppressionThreshold} are suppressed.`,
      heatmapNotes
    );
    if (heatmapImg) {
      s.addImage({ data: heatmapImg, x: SLIDE_L, y: 1.12, w: SLIDE_W, h: 5.7, sizing: { type: 'contain', w: SLIDE_W, h: 5.7 } });
    } else {
      const grpCols = analysis.heatmapGroups.slice(0, 6);
      const cellMap = new Map(analysis.heatmapCells.map(c => [`${c.subject}__${c.groupKey}`, c]));
      const hdr = [makeHeaderCell('Subject'), ...grpCols.map(g => makeHeaderCell(g.label, { align: 'center' }))];
      const rows = analysis.subjects.slice(0, 12).map((sub, i) => {
        const bg = i % 2 === 1 ? C.zebraBg : C.white;
        return [
          makeBodyCell(sub.subject, { bold: true, fillColor: bg }),
          ...grpCols.map(g => {
            const c = cellMap.get(`${sub.subject}__${g.key}`);
            if (!c || c.suppressed) return makeBodyCell(`<${settings.suppressionThreshold}`, { align: 'center', fillColor: bg, color: C.textMuted });
            return makeRagCell(formatNum(c.residual, 2, true), c.residual, { neutralBand: 0.29 });
          })
        ];
      });
      s.addTable([hdr, ...rows], {
        x: SLIDE_L,
        y: 1.15,
        w: SLIDE_W,
        colW: [2.5, ...grpCols.map(() => Number(((SLIDE_W - 2.5) / grpCols.length).toFixed(2)))],
        rowH: 0.4,
        fontFace: FONT,
        fontSize: 9.5,
        border: { type: 'solid', color: C.borderGray, pt: 0.5 },
        valign: 'middle'
      });
    }
  }

  // 8. Progress Scatter
  if (selection.progressScatter) {
    const s = pres.addSlide();
    const bandLines = analysis.p8ByPriorAndGroup.map(row => {
      if (row.all.suppressed) {
        return `${row.band} prior attainment (n=${row.all.n}): suppressed because the group is below ${settings.suppressionThreshold} students.`;
      }
      const dStr = row.disadvantaged.suppressed ? 'suppressed' : formatNum(row.disadvantaged.p8B, 2, true);
      const ndStr = row.nonDisadvantaged.suppressed ? 'suppressed' : formatNum(row.nonDisadvantaged.p8B, 2, true);
      return `${row.band} prior attainment (${row.all.n} students): estimated P8 moved from ${formatNum(row.all.p8A, 2, true)} to ${formatNum(row.all.p8B, 2, true)} (Disadvantaged: ${dStr}; Non-Disadvantaged: ${ndStr}).`;
    });

    const p8Notes = [
      `What you are seeing: The scatter chart at the top shows every student with a primary school (KS2) score. Each dot is one student: dots further to the right had higher KS2 scores when they joined secondary school, and dots higher up achieved a higher Attainment 8 score in ${labelB}. Colour separates Disadvantaged students from Non-Disadvantaged peers so you can check whether students with the same starting point are reaching the same outcomes. The table underneath breaks down estimated Progress 8 across Low, Middle, and High prior attainment bands.`,
      `What the data shows by starting point:\n${bandLines.map(l => `- ${l}`).join('\n')}`,
      `Important reminder: Progress 8 figures here are internal mock estimates based on ${analysis.p8CountB} students with KS2 scores, not official DfE performance tables. ${analysis.noKs2ExcludedCountB} student(s) have no KS2 score and are excluded from this slide.`
    ].join('\n\n');

    addChrome(
      s,
      'Progress & Prior Attainment (Estimated P8)',
      `Mock-derived P8 estimate (${analysis.p8CountB} students with KS2; ${analysis.noKs2ExcludedCountB} excluded: No KS2).`,
      p8Notes
    );
    if (ks2Img) {
      s.addImage({ data: ks2Img, x: SLIDE_L, y: 1.12, w: SLIDE_W, h: 3.7, sizing: { type: 'contain', w: SLIDE_W, h: 3.7 } });
    }
    const hdr = [
      makeHeaderCell('Prior Band'),
      makeHeaderCell('n (B)', { align: 'center' }),
      makeHeaderCell('P8 (A)', { align: 'center' }),
      makeHeaderCell('P8 (B)', { align: 'center' }),
      makeHeaderCell('Disadv P8', { align: 'center' }),
      makeHeaderCell('Non-Disadv P8', { align: 'center' }),
      makeHeaderCell('SEN P8', { align: 'center' })
    ];
    const body = analysis.p8ByPriorAndGroup.map((row, idx) => {
      const bg = idx % 2 === 1 ? C.zebraBg : C.white;
      const fmtSub = (c: { p8B: number | null; suppressed: boolean }) => (c.suppressed ? suppText : formatNum(c.p8B, 2, true));
      return [
        makeBodyCell(`${row.band} KS2`, { bold: true, fillColor: bg }),
        makeBodyCell(String(row.all.n), { align: 'center', fillColor: bg }),
        makeBodyCell(formatNum(row.all.p8A, 2, true), { align: 'center', fillColor: bg }),
        makeRagCell(row.all.suppressed ? suppText : formatNum(row.all.p8B, 2, true), row.all.suppressed ? null : row.all.p8B, { neutralBand: 0.05 }),
        makeBodyCell(fmtSub(row.disadvantaged), { align: 'center', fillColor: bg }),
        makeBodyCell(fmtSub(row.nonDisadvantaged), { align: 'center', fillColor: bg }),
        makeBodyCell(fmtSub(row.sen), { align: 'center', fillColor: bg })
      ];
    });
    s.addTable([hdr, ...body], {
      x: SLIDE_L,
      y: ks2Img ? 4.95 : 1.3,
      w: SLIDE_W,
      colW: [1.3, 0.8, 1.2, 1.2, 1.5, 1.6, 1.5],
      rowH: 0.42,
      fontFace: FONT,
      fontSize: 10,
      border: { type: 'solid', color: C.borderGray, pt: 0.5 },
      valign: 'middle'
    });
  }

  // 9. Student Movement & Transition Matrix
  if (selection.studentMovement) {
    const s = pres.addSlide();
    const m = analysis.a8TransitionMatrix;
    let movedUp = 0;
    let stayed = 0;
    let movedDown = 0;
    m.cells.forEach((row, r) =>
      row.forEach((cell, c) => {
        if (c > r) movedUp += cell.length;
        else if (c < r) movedDown += cell.length;
        else stayed += cell.length;
      })
    );
    const pctUp = m.total > 0 ? ((movedUp / m.total) * 100).toFixed(1) : '0.0';
    const pctStayed = m.total > 0 ? ((stayed / m.total) * 100).toFixed(1) : '0.0';
    const pctDown = m.total > 0 ? ((movedDown / m.total) * 100).toFixed(1) : '0.0';
    const em = analysis.emTransitionMatrix;
    const em4CountB = (em.colTotals[2] || 0) + (em.colTotals[3] || 0) + (em.colTotals[4] || 0);
    const em5CountB = (em.colTotals[3] || 0) + (em.colTotals[4] || 0);
    const oneEm4B = em.colTotals[1] || 0;

    const moveNotes = [
      `What you are seeing: This grid tracks how individual matched students moved between Attainment 8 score bands from ${labelA} (listed down the left-hand rows) to ${labelB} (listed across the top columns). Green cells above the diagonal show students who climbed into a higher band; amber cells along the diagonal stayed in the same band; and red cells below the diagonal slipped into a lower band.`,
      `Overall movement: Out of ${m.total} matched students, ${movedUp} (${pctUp}%) moved up into a higher Attainment 8 band, ${stayed} (${pctStayed}%) stayed in the same band, and ${movedDown} (${pctDown}%) dropped down a band. ${movedUp >= movedDown ? 'More students moved up than down, showing net positive momentum across the cohort.' : 'More students dropped a band than climbed, so leaders should examine which students slipped and why.'}`,
      `English & Maths headline box: Looking at the summary bar underneath, ${em4CountB} matched students are now achieving Grade 4+ in both English and Maths, ${em5CountB} are at Grade 5+ in both, and ${oneEm4B} have passed one of English or Maths at Grade 4+ — making them a prime target group for focused intervention.`
    ].join('\n\n');

    addChrome(
      s,
      'Student Movement & Attainment 8 Transition Matrix',
      `Matched cohort (${m.total} pupils): ${movedUp} moved up an A8 band, ${stayed} remained in band, ${movedDown} moved down.`,
      moveNotes
    );

    const hdr = [
      makeHeaderCell('A \\ B'),
      ...m.bands.map(b => makeHeaderCell(b, { align: 'center' })),
      makeHeaderCell('Total', { align: 'center' })
    ];
    const body = m.bands.map((rLbl, rIdx) => [
      makeBodyCell(rLbl, { bold: true, fillColor: C.zebraBg }),
      ...m.bands.map((_, cIdx) => {
        const count = m.cells[rIdx][cIdx].length;
        if (count === 0) return makeBodyCell('·', { align: 'center', color: C.textMuted });
        const tone = cIdx > rIdx ? 1 : cIdx < rIdx ? -1 : 0;
        return makeRagCell(String(count), tone);
      }),
      makeBodyCell(String(m.rowTotals[rIdx]), { bold: true, align: 'center', fillColor: C.zebraBg })
    ]);
    s.addTable([hdr, ...body], {
      x: SLIDE_L,
      y: 1.2,
      w: SLIDE_W,
      colW: [1.3, ...m.bands.map(() => 1.1), 1.2],
      rowH: 0.48,
      fontFace: FONT,
      fontSize: 10.5,
      border: { type: 'solid', color: C.borderGray, pt: 0.5 },
      valign: 'middle'
    });

    s.addText(
      `E&M Transition Summary (${em.total} matched pupils): E&M 4+ or better in B = ${em4CountB} · E&M 5+ or better = ${em5CountB} · One of E/M 4+ = ${oneEm4B}.`,
      {
        x: SLIDE_L, y: 5.05, w: SLIDE_W, h: 0.65,
        fontFace: FONT, fontSize: 11, color: C.textBody, fill: { color: C.cardBg }, margin: [6, 10, 6, 10]
      }
    );
  }

  // 10. Borderline Summary (Counts only by default; names only if ticked)
  if (selection.borderlineSummary) {
    const s = pres.addSlide();
    const bl = analysis.borderlineLists;
    const liftPp = (count: number) => (totalB > 0 ? ((count / totalB) * 100).toFixed(1) : '0.0');

    const borderlineNotes = [
      `What you are seeing: This slide spotlights four practical intervention groups in ${labelB} — students who are just one grade or one subject short of a major headline threshold, plus students with two or more U or X grades who need urgent investigation.`,
      `Potential headline impact:\n- E&M 4+ one grade away: ${bl.em4OneAway.length} student(s). Moving all of them up by one grade in their borderline subject would lift whole-school E&M 4+ by up to +${liftPp(bl.em4OneAway.length)} percentage points.\n- E&M 5+ one grade away: ${bl.em5OneAway.length} student(s), worth up to +${liftPp(bl.em5OneAway.length)} percentage points on E&M 5+.\n- EBacc 9–4 one subject away: ${bl.ebacc4OneAway.length} student(s), worth up to +${liftPp(bl.ebacc4OneAway.length)} percentage points on EBacc 9–4.\n- Multiple U or X grades (2+): ${bl.multipleUX.length} student(s), who need a quick check to separate missed mock exams (X) from curriculum or tiering issues (U).`,
      selection.includeBorderlineNames
        ? anonymise
          ? `Privacy setting: Student names are anonymised on this slide (Admission Numbers only). Use the SLT dashboard CSV export or comprehensive PDF report for full working lists.`
          : `Privacy setting: Named student lists were explicitly enabled for this internal briefing (up to 10 shown per group).`
        : `Privacy setting: Counts only are shown on this slide so it is safe for wider leadership or governor briefings. Full named student lists are available in the SLT dashboard CSV export and comprehensive PDF report.`
    ].join('\n\n');

    addChrome(
      s,
      'Borderline Intervention Summary',
      `High-leverage cohorts: ${bl.em4OneAway.length} one grade off E&M 4+ · ${bl.em5OneAway.length} one grade off E&M 5+ · ${bl.ebacc4OneAway.length} one subject off EBacc 9–4.`,
      borderlineNotes
    );

    const hdr = [
      makeHeaderCell('Borderline Cohort'),
      makeHeaderCell('Students', { align: 'center' }),
      makeHeaderCell(selection.includeBorderlineNames ? (anonymise ? 'Admission Numbers (up to 10)' : 'Students (up to 10)') : 'Export Scope')
    ];
    const fmtList = (items: typeof bl.em4OneAway) => {
      if (!selection.includeBorderlineNames) return 'Counts only (use SLT dashboard CSV for named lists)';
      if (items.length === 0) return 'None';
      const names = items.slice(0, 10).map(p => formatStudentDisplay(p.b, anonymise));
      return items.length > 10 ? `${names.join('; ')} (+${items.length - 10} more)` : names.join('; ');
    };
    const rows = [
      [makeBodyCell('E&M 4+ one grade away', { bold: true }), makeBodyCell(String(bl.em4OneAway.length), { bold: true, align: 'center' }), makeBodyCell(fmtList(bl.em4OneAway))],
      [makeBodyCell('E&M 5+ one grade away', { bold: true, fillColor: C.zebraBg }), makeBodyCell(String(bl.em5OneAway.length), { bold: true, align: 'center', fillColor: C.zebraBg }), makeBodyCell(fmtList(bl.em5OneAway), { fillColor: C.zebraBg })],
      [makeBodyCell('EBacc 9–4 one subject away', { bold: true }), makeBodyCell(String(bl.ebacc4OneAway.length), { bold: true, align: 'center' }), makeBodyCell(fmtList(bl.ebacc4OneAway))],
      [makeBodyCell('Multiple U / X grades (2+)', { bold: true, fillColor: C.zebraBg }), makeRagCell(String(bl.multipleUX.length), bl.multipleUX.length > 0 ? -1 : 1), makeBodyCell(fmtList(bl.multipleUX), { fillColor: C.zebraBg })]
    ];
    s.addTable([hdr, ...rows], {
      x: SLIDE_L,
      y: 1.25,
      w: SLIDE_W,
      colW: [2.5, 1.0, 5.6],
      rowH: selection.includeBorderlineNames ? 1.15 : 0.72,
      fontFace: FONT,
      fontSize: 10.5,
      border: { type: 'solid', color: C.borderGray, pt: 0.5 },
      valign: 'middle'
    });
  }

  // 11. Attendance & Attainment
  if (selection.attendance) {
    const s = pres.addSlide();
    const pa = analysis.paOverlap;
    const highBand = analysis.attendanceBands.find(b => b.band.includes('96'));
    const paBand = analysis.attendanceBands.find(b => b.band.includes('<'));
    const attGapSentence =
      highBand && !highBand.suppressedB && paBand && !paBand.suppressedB && highBand.a8B !== null && paBand.a8B !== null
        ? `The link between attendance and outcomes is clear: students with 96%+ attendance (${highBand.nB} students) averaged Attainment 8 of ${formatNum(highBand.a8B, 1)} (${formatPct(highBand.em4B)} E&M 4+), compared with ${formatNum(paBand.a8B, 1)} (${formatPct(paBand.em4B)} E&M 4+) for persistently absent students below 90% (${paBand.nB} students) — a gap of ${(highBand.a8B - paBand.a8B).toFixed(1)} Attainment 8 points.`
        : `Review the table above to compare Attainment 8 and E&M pass rates across the three attendance bands (bands with fewer than ${settings.suppressionThreshold} students are suppressed).`;

    const attNotes = [
      `What you are seeing: The table divides students into three attendance bands — strong attendance (96% and above), moderate attendance (90% to 95.99%), and Persistent Absence (below 90%) — comparing their Attainment 8, estimated Progress 8, and English & Maths pass rates. The scatter plot underneath places each student by attendance percentage (left to right) and Attainment 8 score (bottom to top), with vertical guide lines at 90% and 96%.`,
      attGapSentence,
      `Persistent Absence trend and vulnerable overlap: Persistent Absence (<90%) moved from ${formatPct(pa.paPctA)} in ${labelA} to ${formatPct(pa.paPctB)} in ${labelB} (${pa.paCountB} students). Between snapshots, ${pa.newlyPaIds.length} student(s) dropped into Persistent Absence while ${pa.recoveredFromPaIds.length} improved back above 90%. Among currently persistently absent students, ${formatPct(pa.paDisadvantagedPct)} are Disadvantaged and ${formatPct(pa.paSenPct)} have SEN — showing why pastoral attendance support and academic catch-up must work hand in hand.`
    ].join('\n\n');

    addChrome(
      s,
      'Attendance & Attainment',
      `Persistent Absence (<90%): ${formatPct(pa.paPctB)} (${pa.paCountB} pupils; ${formatPct(pa.paDisadvantagedPct)} Disadvantaged, ${formatPct(pa.paSenPct)} SEN).`,
      attNotes
    );

    const hdr = [
      makeHeaderCell('Attendance Band'),
      makeHeaderCell('n (A/B)', { align: 'center' }),
      makeHeaderCell('A8 (A→B)', { align: 'center' }),
      makeHeaderCell('P8 (B)', { align: 'center' }),
      makeHeaderCell('E&M 4+ (B)', { align: 'center' }),
      makeHeaderCell('E&M 5+ (B)', { align: 'center' })
    ];
    const rows = analysis.attendanceBands.map((b, i) => {
      const bg = i % 2 === 1 ? C.zebraBg : C.white;
      if (b.suppressedB) {
        return [
          makeBodyCell(b.band, { bold: true, fillColor: bg }),
          makeBodyCell(`${b.nA}/${b.nB}`, { align: 'center', fillColor: bg }),
          makeBodyCell(suppText, { align: 'center', fillColor: bg, color: C.textMuted }),
          makeBodyCell('—', { align: 'center', fillColor: bg }),
          makeBodyCell('—', { align: 'center', fillColor: bg }),
          makeBodyCell('—', { align: 'center', fillColor: bg })
        ];
      }
      return [
        makeBodyCell(b.band, { bold: true, fillColor: bg }),
        makeBodyCell(`${b.nA}/${b.nB}`, { align: 'center', fillColor: bg }),
        makeBodyCell(`${formatNum(b.a8A, 1)} → ${formatNum(b.a8B, 1)}`, { align: 'center', fillColor: bg }),
        makeRagCell(formatNum(b.p8B, 2, true), b.p8B, { neutralBand: 0.05 }),
        makeBodyCell(formatPct(b.em4B), { align: 'center', fillColor: bg }),
        makeBodyCell(formatPct(b.em5B), { align: 'center', fillColor: bg })
      ];
    });
    s.addTable([hdr, ...rows], {
      x: SLIDE_L,
      y: 1.15,
      w: SLIDE_W,
      colW: [1.7, 1.1, 1.8, 1.3, 1.6, 1.6],
      rowH: 0.42,
      fontFace: FONT,
      fontSize: 10.5,
      border: { type: 'solid', color: C.borderGray, pt: 0.5 },
      valign: 'middle'
    });

    if (attImg) {
      s.addImage({ data: attImg, x: SLIDE_L, y: 3.1, w: SLIDE_W, h: 3.75, sizing: { type: 'contain', w: SLIDE_W, h: 3.75 } });
    }
  }

  // 12. Data Quality & Methodology
  if (selection.dataQuality) {
    const s = pres.addSlide();
    const dq = analysis.dataQuality;
    const dqNotes = [
      `What you are seeing: This slide sets out the health check on the underlying Bromcom broadsheet files and explains the calculation rules used across the pack, so leaders can be confident in what the data can — and cannot — tell us.`,
      `Cohort coverage: ${dq.matchedCount} students were matched cleanly across both snapshots using their Admission Number. There were ${dq.leavers.length} student(s) only in ${labelA} (leavers) and ${dq.joiners.length} student(s) only in ${labelB} (joiners). ${dq.missingKs2B.length} student(s) in ${labelB} have no primary school KS2 score, so they are automatically excluded from Progress 8 estimates.`,
      `Data flags to note: ${dq.singleSnapshotSubjects.length === 0 ? 'Every subject appeared in both snapshots.' : `${dq.singleSnapshotSubjects.length} subject(s) appeared in only one snapshot (${dq.singleSnapshotSubjects.map(x => x.subject).join(', ')}), so no A-to-B change can be shown for them.`} ${dq.unrecognisedGrades.length === 0 ? 'All grade entries were recognised cleanly.' : `${dq.unrecognisedGrades.length} unrecognised grade value(s) were excluded from averages and flagged in the dashboard.`} Remember that U grades count as 0 points in averages, X grades mean absent and are excluded from averages, and groups smaller than ${settings.suppressionThreshold} students are suppressed.`
    ].join('\n\n');

    addChrome(
      s,
      'Data Quality & Methodology Notes',
      `Matched: ${dq.matchedCount} · Leavers: ${dq.leavers.length} · Joiners: ${dq.joiners.length} · No KS2 in B: ${dq.missingKs2B.length} · Unrecognised grades: ${dq.unrecognisedGrades.length}.`,
      dqNotes
    );
    const btecLine = Object.entries(settings.btecPoints)
      .map(([k, v]) => `${k}=${v}`)
      .join(', ');
    const lines = [
      `• Cohort matching: Matched on Admission Number (${dq.matchedCount} matched, ${dq.leavers.length} in A only, ${dq.joiners.length} in B only).`,
      `• Progress 8 caveat: Internal mock estimate only. ${dq.missingKs2B.length} student(s) in B (${dq.missingKs2A.length} in A) have no KS2 data and are excluded from P8.`,
      `• Subject residual formula: student subject grade minus mean grade across all their other valid subjects. Flag threshold: ±${settings.residualFlagThreshold.toFixed(2)}.`,
      `• Combined Science double award (e.g. 6-5): mean points (5.5), counts as 2 grades; % 4+ uses higher grade; % 4-4+ also reported.`,
      `• BTEC/Tech Award point scale: ${btecLine}.`,
      `• Grade U = 0 points (included in averages). Grade X = absent/no result (excluded from averages, counted and reported).`,
      `• Small-group suppression: groups with n < ${settings.suppressionThreshold} are displayed as "${suppText}".`,
      `• Single-snapshot subjects: ${dq.singleSnapshotSubjects.length === 0 ? 'None' : dq.singleSnapshotSubjects.map(x => `${x.subject} (${x.presentIn})`).join(', ')}.`
    ].join('\n');
    s.addText(stripIllegalXmlChars(lines), {
      x: SLIDE_L, y: 1.18, w: SLIDE_W, h: 5.5,
      fontFace: FONT, fontSize: 11, color: C.textDark, lineSpacingMultiple: 1.35, valign: 'top', margin: [4, 6, 4, 6]
    });
  }

  // 13. Suggested Questions & Next Steps for SLT
  if (selection.suggestedQuestions) {
    const s = pres.addSlide();
    const flagged = analysis.subjects.filter(r => r.residualFlagged && (r.residualDelta ?? 0) < 0);
    const wideningGaps = analysis.groupGaps.filter(g => g.gapStatus === 'Widening');

    const questionsNotes = [
      `What you are seeing: This closing slide turns the evidence from the whole presentation into five practical discussion questions for Senior Leadership Team meetings, Head of Department line management, and pastoral reviews.`,
      `How the questions tie back to today's numbers: Question 1 focuses on curriculum follow-up${flagged.length > 0 ? ` — specifically ${flagged.slice(0, 3).map(f => f.subject).join(', ')} where residuals dropped noticeably` : ' to protect strong subject residuals'}. Question 2 addresses equity${wideningGaps.length > 0 ? `, focusing on widening gaps for ${wideningGaps.slice(0, 2).map(g => g.groupLabel).join(' and ')}` : ' to lock in closing gaps'}. Question 3 turns the borderline counts (${analysis.borderlineLists.em4OneAway.length} near E&M 4+, ${analysis.borderlineLists.em5OneAway.length} near E&M 5+, ${analysis.borderlineLists.ebacc4OneAway.length} near EBacc 9–4) into named action owners. Question 4 links pastoral attendance work to the ${analysis.paOverlap.paCountB} persistently absent students, and Question 5 checks the ${analysis.borderlineLists.multipleUX.length} students with multiple U or X entries.`,
      `Next step for the meeting: Agree a named SLT or HoD lead and a review date for each of the five priorities, and use the comprehensive PDF report for the deeper department and student-level detail.`
    ].join('\n\n');

    addChrome(
      s,
      'Suggested Questions & Next Steps for SLT',
      'Evidence-led lines of enquiry for line management and pastoral reviews.',
      questionsNotes
    );

    const autoQuestions = [
      flagged.length > 0
        ? `1. Curriculum line management: Why did subject residuals fall sharply in ${flagged.slice(0, 3).map(f => `${f.subject} (${formatNum(f.residualDelta, 2, true)})`).join(', ')}? Review paper difficulty, tiering, and teaching consistency.`
        : `1. Curriculum line management: Sustain positive subject residuals and audit marking standardisation across high-variance subjects.`,
      wideningGaps.length > 0
        ? `2. Equity gaps: What immediate intervention will arrest widening Attainment 8 gaps for ${wideningGaps.slice(0, 2).map(g => g.groupLabel).join(' and ')}?`
        : `2. Equity gaps: Monitor Disadvantaged and SEN progress weekly to lock in closing gaps ahead of the next assessment window.`,
      `3. High-leverage borderlines: Assign named HoD/pastoral owners to the ${analysis.borderlineLists.em4OneAway.length} pupils one grade from E&M 4+, ${analysis.borderlineLists.em5OneAway.length} one grade from E&M 5+, and ${analysis.borderlineLists.ebacc4OneAway.length} one subject from EBacc 9–4.`,
      `4. Attendance & PA overlap: ${analysis.paOverlap.paCountB} students are below 90% attendance (${formatPct(analysis.paOverlap.paDisadvantagedPct)} Disadvantaged, ${formatPct(analysis.paOverlap.paSenPct)} SEN). Align pastoral attendance plans with academic catch-up.`,
      `5. Assessment completion: Audit the ${analysis.borderlineLists.multipleUX.length} students with multiple U/X entries to separate non-attendance (X) from tiering/curriculum gaps (U).`
    ].join('\n\n');

    s.addText(stripIllegalXmlChars(autoQuestions), {
      x: SLIDE_L, y: 1.2, w: SLIDE_W, h: 5.5,
      fontFace: FONT, fontSize: 11.5, color: C.textDark, valign: 'top', lineSpacingMultiple: 1.35, margin: [4, 6, 4, 6]
    });
  }

  return pres;
}

export async function exportSltPowerPoint(options: BuildSltPptxOptions): Promise<string> {
  const pres = await buildSltPowerPointPresentation(options);
  const safeA = options.analysis.snapshotALabel.replace(/[^a-z0-9]+/gi, '_').slice(0, 20);
  const safeB = options.analysis.snapshotBLabel.replace(/[^a-z0-9]+/gi, '_').slice(0, 20);
  const fileName = `SLT_Pack_${safeA}_vs_${safeB}.pptx`;
  await saveSanitizedPptx(pres, fileName);
  return fileName;
}

export async function buildSltPowerPointBuffer(options: BuildSltPptxOptions): Promise<Buffer> {
  const pres = await buildSltPowerPointPresentation(options);
  return (await writeSanitizedPptx(pres, 'nodebuffer')) as Buffer;
}
