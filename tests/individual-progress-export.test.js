import { describe, it, expect } from 'vitest';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { Packer } from 'docx';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { parseSnapshotSpreadsheet } from '../src/parser.js';
import { computeSnapshotComparison } from '../src/snapshotComparison.js';
import { buildPowerPointPresentation } from '../src/pptxExport.js';
import {
  PPTX_COLORS,
  writeSanitizedPptx,
  sanitizeChartXml,
  sanitizeSlideXml
} from '../src/pptxSanitizer.js';
import {
  INDIVIDUAL_PROGRESS_NOTE,
  getTop10IndividualProgressCategories,
  buildIndividualProgressReportData,
  buildIndividualProgressPresentation,
  buildIndividualProgressWordDocument,
  buildIndividualProgressWorkbook,
  buildStyledIndividualProgressExcelBuffer
} from '../src/individualProgressExport.js';

const HEADERS = [
  'Last Name',
  'First Name',
  'Admission Number',
  'Year Group',
  'Tutor Group',
  'Sex',
  'Att. %',
  'Disadvantaged',
  'SEN Status',
  'KS2 PAG Band',
  'Ave Scaled Score',
  'KS2 Fine Score',
  'Attainment Level',
  'Subject',
  'Class',
  'Tier',
  'Result',
  'Points',
  'Estimate',
  'Progress'
];

function makeRow({
  surname,
  firstName,
  adm,
  className = '11A/Hi1',
  tier = '',
  result = '5',
  points = 5,
  estimate = 5.0,
  disadvantaged = 'No',
  sen = 'N',
  att = '96%'
}) {
  const prog = estimate > 0 ? Number((points - estimate).toFixed(2)) : 0;
  return [
    surname,
    firstName,
    adm,
    '11',
    '11A',
    'F',
    att,
    disadvantaged,
    sen,
    'Middle',
    '104',
    '4.8',
    'M',
    'History',
    className,
    tier,
    String(result),
    String(points),
    String(estimate),
    String(prog)
  ];
}

function buildInventedComparisonFixture({ includeTierChanges = false } = {}) {
  // 12 improved students (6 of whom cross from <5 to >=5, except i=4 where base=3+1=4),
  // 2 maintained students,
  // 5 declined students (3 of whom drop from >=5 to <5)
  const baselineRows = [HEADERS];
  const currentRows = [HEADERS];

  // 12 improved students (indices 1..12)
  for (let i = 1; i <= 12; i++) {
    const crosses5Up = i <= 6;
    const baseGrade = crosses5Up ? 3 : 5;
    const gain = (i % 4) + 1; // +1 to +4
    const currGrade = Math.min(9, baseGrade + gain);
    const className = i % 2 === 0 ? '11A/Hi1' : '11B/Hi2';
    const sen = i === 1 ? 'K' : i === 2 ? 'E' : 'N';
    const disadvantaged = i <= 4 ? 'Yes' : 'No';
    const baseTier = includeTierChanges && i <= 3 ? 'Foundation' : includeTierChanges ? 'Higher' : '';
    const currTier = includeTierChanges && i <= 3 ? 'Higher' : includeTierChanges ? 'Higher' : '';

    baselineRows.push(
      makeRow({
        surname: `Improver${String(i).padStart(2, '0')}`,
        firstName: `Pupil${i}`,
        adm: `ADM10${String(i).padStart(2, '0')}`,
        className: i === 3 ? '10A/Hi1' : className,
        tier: baseTier,
        result: baseGrade,
        points: baseGrade,
        estimate: 5.0,
        sen,
        disadvantaged
      })
    );
    currentRows.push(
      makeRow({
        surname: `Improver${String(i).padStart(2, '0')}`,
        firstName: `Pupil${i}`,
        adm: `ADM10${String(i).padStart(2, '0')}`,
        className,
        tier: currTier,
        result: currGrade,
        points: currGrade,
        estimate: 5.0,
        sen,
        disadvantaged
      })
    );
  }

  // 2 maintained students
  for (let i = 1; i <= 2; i++) {
    baselineRows.push(
      makeRow({
        surname: `Maintainer${i}`,
        firstName: `Steady${i}`,
        adm: `ADM20${i}`,
        className: '11A/Hi1',
        tier: includeTierChanges ? 'Higher' : '',
        result: 5,
        points: 5,
        estimate: 5.0,
        sen: 'N',
        disadvantaged: 'No'
      })
    );
    currentRows.push(
      makeRow({
        surname: `Maintainer${i}`,
        firstName: `Steady${i}`,
        adm: `ADM20${i}`,
        className: '11A/Hi1',
        tier: includeTierChanges ? 'Higher' : '',
        result: 5,
        points: 5,
        estimate: 5.0,
        sen: 'N',
        disadvantaged: 'No'
      })
    );
  }

  // 5 declined students (3 drop from >=5 to <5)
  for (let i = 1; i <= 5; i++) {
    const drops5Down = i <= 3;
    const baseGrade = drops5Down ? 5 + (i % 2) : 4;
    const currGrade = drops5Down ? 4 - (i % 2) : 2;
    const baseTier = includeTierChanges && i === 1 ? 'Higher' : includeTierChanges ? 'Foundation' : '';
    const currTier = includeTierChanges && i === 1 ? 'Foundation' : includeTierChanges ? 'Foundation' : '';

    baselineRows.push(
      makeRow({
        surname: `Decliner${i}`,
        firstName: `Drop${i}`,
        adm: `ADM30${i}`,
        className: i % 2 === 0 ? '11A/Hi1' : '11B/Hi2',
        tier: baseTier,
        result: baseGrade,
        points: baseGrade,
        estimate: 5.0,
        sen: i === 1 ? 'K' : 'N',
        disadvantaged: i === 2 ? 'Yes' : 'No'
      })
    );
    currentRows.push(
      makeRow({
        surname: `Decliner${i}`,
        firstName: `Drop${i}`,
        adm: `ADM30${i}`,
        className: i % 2 === 0 ? '11A/Hi1' : '11B/Hi2',
        tier: currTier,
        result: currGrade,
        points: currGrade,
        estimate: 5.0,
        sen: i === 1 ? 'K' : 'N',
        disadvantaged: i === 2 ? 'Yes' : 'No'
      })
    );
  }

  const baselineParsed = parseSnapshotSpreadsheet(baselineRows, 'Snapshot - Y10 Mocks History.csv');
  const currentParsed = parseSnapshotSpreadsheet(currentRows, 'Snapshot - Y11 Mock 1 History.csv');

  const comparisonData = computeSnapshotComparison(
    {
      label: baselineParsed.snapshotName,
      fileName: 'Snapshot - Y10 Mocks History.csv',
      records: baselineParsed.records
    },
    {
      label: currentParsed.snapshotName,
      fileName: 'Snapshot - Y11 Mock 1 History.csv',
      records: currentParsed.records
    }
  );

  return { baselineParsed, currentParsed, comparisonData };
}

function collectSlideTexts(slide) {
  const texts = [];
  for (const obj of slide._slideObjects || []) {
    if (Array.isArray(obj.text)) {
      for (const part of obj.text) {
        if (typeof part === 'string') texts.push(part);
        else if (part && typeof part.text === 'string') texts.push(part.text);
      }
    } else if (typeof obj.text === 'string') {
      texts.push(obj.text);
    }
    if (Array.isArray(obj.arrTabRows)) {
      for (const row of obj.arrTabRows) {
        for (const cell of row) {
          if (typeof cell?.text === 'string') texts.push(cell.text);
        }
      }
    }
  }
  return texts.join(' | ');
}

function collectSlideCellFills(slide) {
  const fills = new Set();
  for (const obj of slide._slideObjects || []) {
    if (Array.isArray(obj.arrTabRows)) {
      for (const row of obj.arrTabRows) {
        for (const cell of row) {
          const fillColor = cell?.options?.fill?.color;
          if (fillColor) fills.add(fillColor.toUpperCase());
        }
      }
    }
  }
  return fills;
}

describe('Individual Student Progress exports, 4:3 PPTX, RAG shading, Changed Tier, OOXML sanitizer & filterable Excel', () => {
  it('computes breakdown counts and Top 10 categories (Improved, Declined, Reach Grade 5, Drop below Grade 5)', () => {
    const { comparisonData } = buildInventedComparisonFixture();
    const { breakdown, categories } = getTop10IndividualProgressCategories(comparisonData);

    expect(breakdown.improvedCount).toBe(12);
    expect(breakdown.maintainedCount).toBe(2);
    expect(breakdown.declinedCount).toBe(5);
    expect(breakdown.reached5Count).toBe(5);
    expect(breakdown.droppedBelow5Count).toBe(3);

    expect(categories.map(c => c.title)).toEqual([
      'Top 10 Improved',
      'Top 10 Declined',
      'Top 10 Reach Grade 5',
      'Top 10 Drop below Grade 5',
      'Top 10 Changed Tier'
    ]);

    const topImproved = categories.find(c => c.key === 'top_improved');
    expect(topImproved.totalCount).toBe(12);
    expect(topImproved.students).toHaveLength(10);
    expect(topImproved.students[0].gradeChange).toBeGreaterThanOrEqual(topImproved.students[9].gradeChange);

    const topDeclined = categories.find(c => c.key === 'top_declined');
    expect(topDeclined.totalCount).toBe(5);
    expect(topDeclined.students).toHaveLength(5);
    expect(topDeclined.students[0].gradeChange).toBeLessThanOrEqual(topDeclined.students[4].gradeChange);

    const topReach5 = categories.find(c => c.key === 'top_reached_5');
    expect(topReach5.totalCount).toBe(5);
    expect(topReach5.students).toHaveLength(5);
    expect(topReach5.students.every(s => s.crossedGrade5 === 'up')).toBe(true);

    const topDrop5 = categories.find(c => c.key === 'top_dropped_below_5');
    expect(topDrop5.totalCount).toBe(3);
    expect(topDrop5.students).toHaveLength(3);
    expect(topDrop5.students.every(s => s.crossedGrade5 === 'down')).toBe(true);
  });

  it('detects Changed Tier students (including who improved), filters them, and includes Top 10 Changed Tier in PowerPoint', () => {
    const { currentParsed, comparisonData } = buildInventedComparisonFixture({ includeTierChanges: true });

    expect(comparisonData.meta.tierChangesCount).toBe(4);
    expect(comparisonData.meta.tierChangedImprovedCount).toBe(3);

    // Filter by tier_changed
    const tierChangedReport = buildIndividualProgressReportData(comparisonData, {
      filters: { className: 'ALL', movement: 'tier_changed', sen: 'ALL', disadvantaged: 'ALL' },
      sortBy: 'gain-desc'
    });
    expect(tierChangedReport.filteredCount).toBe(4);
    expect(tierChangedReport.rows.every(r => r.tierChanged && r.tierTransitionShort.includes('→'))).toBe(true);

    // Filter by tier_changed_improved
    const tierImprovedReport = buildIndividualProgressReportData(comparisonData, {
      filters: { className: 'ALL', movement: 'tier_changed_improved', sen: 'ALL', disadvantaged: 'ALL' },
      sortBy: 'gain-desc'
    });
    expect(tierImprovedReport.filteredCount).toBe(3);
    expect(tierImprovedReport.rows.every(r => r.baselineTier === 'Foundation' && r.currentTier === 'Higher')).toBe(true);

    const { breakdown, categories } = getTop10IndividualProgressCategories(comparisonData);
    expect(breakdown.tierChangedCount).toBe(4);
    expect(breakdown.tierChangedImprovedCount).toBe(3);
    expect(categories.some(c => c.key === 'top_changed_tier' && c.title === 'Top 10 Changed Tier')).toBe(true);

    const pres = buildPowerPointPresentation({
      filteredRecords: currentParsed.records,
      allRecords: currentParsed.records,
      distanceRecords: currentParsed.records,
      rawSnapshotRecords: currentParsed.records,
      comparisonData,
      options: {
        headlines: false,
        overview: false,
        comparison: false,
        individualProgress: true,
        suggested: false,
        distance: false,
        groups: false,
        movement: false,
        hideNames: false
      },
      snapshotName: 'Snapshot - Y11 Mock 1 History',
      ukDateToday: '2 December 2026'
    });

    const allSlideTexts = pres.slides.map(collectSlideTexts).join('\n');
    expect(allSlideTexts).toContain('Changed tier');
    expect(allSlideTexts).toContain('Top 10 Changed Tier');
    expect(allSlideTexts).toContain('F → H');
    expect(allSlideTexts).toContain('H → F');
  });

  it('builds 4:3 PowerPoint with all Top 10 students on ONE slide (>=12pt), RAG shading, and speaker notes', async () => {
    const { currentParsed, comparisonData } = buildInventedComparisonFixture();

    const pres = buildPowerPointPresentation({
      filteredRecords: currentParsed.records,
      allRecords: currentParsed.records,
      distanceRecords: currentParsed.records,
      rawSnapshotRecords: currentParsed.records,
      comparisonData,
      options: {
        headlines: true,
        overview: true,
        comparison: true,
        individualProgress: true,
        suggested: false,
        distance: false,
        groups: false,
        movement: false,
        hideNames: false
      },
      snapshotName: 'Snapshot - Y11 Mock 1 History',
      filtersAppliedStr: 'All classes',
      ukDateToday: '2 December 2026'
    });

    // 4:3 slide layout
    expect(pres.layout).toBe('LAYOUT_4x3');

    const allSlideTexts = pres.slides.map(collectSlideTexts);
    const joined = allSlideTexts.join('\n');

    // Breakdown slide checks
    expect(joined).toContain('Individual Progress of Students Report');
    expect(joined).toContain('Most Improved');
    expect(joined).toContain('Students who maintain');
    expect(joined).toContain('Students who decline');
    expect(joined).toContain('Reach Grade 5');
    expect(joined).toContain('Drop below Grade 5');

    // Top 10 Improved must fit ALL 10 students onto ONE single slide (no "(1 of 3)" split!)
    const improvedSlides = pres.slides.filter(s => collectSlideTexts(s).includes('Top 10 Improved'));
    expect(improvedSlides).toHaveLength(1);
    expect(collectSlideTexts(improvedSlides[0])).not.toContain('(1 of');

    const improvedTable = (improvedSlides[0]._slideObjects || []).find(o => o._type === 'table');
    expect(improvedTable).toBeDefined();
    // 1 header row + 10 student rows = 11 rows on a single slide
    expect(improvedTable.arrTabRows).toHaveLength(11);
    expect(improvedTable.options.fontSize).toBeGreaterThanOrEqual(12);

    // Check required note on category slides
    expect(joined).toContain(INDIVIDUAL_PROGRESS_NOTE);
    expect(INDIVIDUAL_PROGRESS_NOTE).toBe('If you want to see more, export Individual Student Progress Report.');

    // Verify RAG shading colours (Green, Amber, Red) across presentation tables
    const allFills = new Set();
    for (const slide of pres.slides) {
      for (const fill of collectSlideCellFills(slide)) {
        allFills.add(fill);
      }
    }
    expect(allFills.has(PPTX_COLORS.ragGreenBg)).toBe(true);
    expect(allFills.has(PPTX_COLORS.ragAmberBg)).toBe(true);
    expect(allFills.has(PPTX_COLORS.ragRedBg)).toBe(true);

    // Verify every table fits safely above the 4:3 footer (y + h <= 6.9 inches)
    const toInches = v => (v > 100 ? v / 914400 : v);
    for (const slide of pres.slides) {
      for (const obj of slide._slideObjects || []) {
        if (obj._type === 'table') {
          const bottom = toInches(obj.options.y || 0) + toInches(obj.options.h || 0);
          expect(bottom).toBeLessThanOrEqual(6.9);
        }
      }
    }

    // Write sanitized PPTX and inspect OOXML zip directly to verify zero repair triggers + speaker notes present
    const pptxBuf = await writeSanitizedPptx(pres, 'nodebuffer');
    const zip = await JSZip.loadAsync(pptxBuf);

    const slideFiles = Object.keys(zip.files).filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k));
    expect(slideFiles.length).toBeGreaterThanOrEqual(7);
    for (const sf of slideFiles) {
      const xml = await zip.file(sf).async('string');
      // Invalid DrawingML anchor="mid" must NEVER appear
      expect(xml).not.toContain('anchor="mid"');
    }

    const chartFiles = Object.keys(zip.files).filter(k => /^ppt\/charts\/chart\d+\.xml$/.test(k));
    expect(chartFiles.length).toBeGreaterThanOrEqual(1);
    for (const cf of chartFiles) {
      const xml = await zip.file(cf).async('string');
      const definedAxes = new Set();
      for (const m of xml.matchAll(/<c:(?:catAx|valAx|dateAx|serAx)[^>]*>[\s\S]*?<c:axId\s+val="(\d+)"\s*\/>/g)) {
        definedAxes.add(m[1]);
      }
      const plotMatch = xml.match(/<c:barChart>([\s\S]*?)<\/c:barChart>/);
      if (plotMatch) {
        for (const m of plotMatch[1].matchAll(/<c:axId\s+val="(\d+)"\s*\/>/g)) {
          // Every referenced axId in barChart must correspond to an actual axis (no orphan 3rd axId!)
          expect(definedAxes.has(m[1])).toBe(true);
        }
      }
    }

    // Verify Speaker Notes were embedded in the .pptx package
    const notesFiles = Object.keys(zip.files).filter(k => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(k));
    expect(notesFiles.length).toBeGreaterThanOrEqual(7);
    const notesContent = (await Promise.all(notesFiles.map(nf => zip.file(nf).async('string')))).join('\n');
    expect(notesContent).toContain('RAG colour key');
    expect(notesContent).toContain('Green = improved');
  });

  it('sanitizes orphan chart axId and invalid anchor="mid" XML directly', () => {
    const brokenChart =
      '<c:chartSpace><c:chart><c:plotArea><c:barChart><c:axId val="100"/><c:axId val="200"/><c:axId val="999"/></c:barChart><c:catAx><c:axId val="100"/></c:catAx><c:valAx><c:axId val="200"/></c:valAx></c:plotArea></c:chart></c:chartSpace>';
    const cleanChart = sanitizeChartXml(brokenChart);
    expect(cleanChart).toContain('<c:axId val="100"/>');
    expect(cleanChart).toContain('<c:axId val="200"/>');
    expect(cleanChart).not.toContain('val="999"');

    const brokenSlide = '<p:sld><a:tcPr anchor="mid"/></p:sld>';
    expect(sanitizeSlideXml(brokenSlide)).toBe('<p:sld><a:tcPr anchor="ctr"/></p:sld>');
  });

  it('filters and sorts students in buildIndividualProgressReportData identically to the Individual Student Progress card', () => {
    const { comparisonData } = buildInventedComparisonFixture();

    const filteredReport = buildIndividualProgressReportData(comparisonData, {
      filters: {
        className: '11 B Hi2',
        movement: 'improved',
        sen: 'ALL_SEN',
        disadvantaged: 'Yes'
      },
      sortBy: 'gain-desc',
      hideNames: false,
      ukDateToday: '2 December 2026'
    });

    expect(filteredReport.filteredCount).toBe(1);
    expect(filteredReport.rows[0].studentName).toBe('Improver01, Pupil1');
    expect(filteredReport.rows[0].currentClass).toBe('11 B Hi2');
    expect(filteredReport.rows[0].sen).toBe('SEN Support');
    expect(filteredReport.rows[0].disadvantaged).toBe('Yes');

    const reach5Report = buildIndividualProgressReportData(comparisonData, {
      filters: { className: 'ALL', movement: 'crossed_5_up', sen: 'ALL', disadvantaged: 'ALL' },
      sortBy: 'gain-desc'
    });
    expect(reach5Report.filteredCount).toBe(5);
    expect(reach5Report.rows.every(r => r.notes.includes('Reached 5+'))).toBe(true);

    const movedClassReport = buildIndividualProgressReportData(comparisonData, {
      filters: { className: 'ALL', movement: 'class_changed', sen: 'ALL', disadvantaged: 'ALL' },
      sortBy: 'surname-asc'
    });
    expect(movedClassReport.filteredCount).toBe(1);
    expect(movedClassReport.rows[0].studentName).toBe('Improver03, Pupil3');
    expect(movedClassReport.rows[0].notes).toContain('Moved class');

    const redactedReport = buildIndividualProgressReportData(comparisonData, {
      filters: { className: 'ALL', movement: 'ALL', sen: 'ALL', disadvantaged: 'ALL' },
      sortBy: 'gain-desc',
      hideNames: true
    });
    expect(redactedReport.rows.some(r => r.studentName.includes('Improver01'))).toBe(false);
  });

  it('builds standalone Individual Progress exports in filterable Excel (.xlsx with AutoFilter), 4:3 PowerPoint (.pptx >=12pt), and Word (.docx)', async () => {
    const { comparisonData } = buildInventedComparisonFixture({ includeTierChanges: true });
    const reportData = buildIndividualProgressReportData(comparisonData, {
      filters: {
        className: 'ALL',
        movement: 'improved',
        sen: 'ALL',
        disadvantaged: 'ALL'
      },
      sortBy: 'gain-desc',
      hideNames: false,
      ukDateToday: '2 December 2026'
    });

    // 1. Filterable Excel Workbook (.xlsx) with AutoFilter on Row 1 and Summary sheet
    const wb = buildIndividualProgressWorkbook(reportData);
    expect(wb.SheetNames).toEqual(['Individual Progress', 'Summary & Breakdown']);
    const dataSheet = wb.Sheets['Individual Progress'];
    expect(dataSheet['!autofilter']).toBeDefined();
    expect(dataSheet['!autofilter'].ref).toBe('A1:O13'); // 1 header + 12 improved students
    expect(dataSheet['A1'].v).toBe('Student');
    expect(dataSheet['L1'].v).toBe('Grade Change');
    expect(dataSheet['M1'].v).toBe('Progress Shift');
    // Numeric values so Excel number filters & sorting work natively
    expect(typeof dataSheet['L2'].v).toBe('number');
    expect(typeof dataSheet['M2'].v).toBe('number');

    // 2. Standalone 4:3 PowerPoint (.pptx) fitting all 12 improved students on ONE single student slide (12 rows per slide at 12pt)
    const pres = buildIndividualProgressPresentation(reportData);
    expect(pres.layout).toBe('LAYOUT_4x3');
    expect(pres.slides).toHaveLength(2); // 1 summary slide + 1 student slide with all 12 students
    const studentTable = (pres.slides[1]._slideObjects || []).find(o => o._type === 'table');
    expect(studentTable.arrTabRows).toHaveLength(13); // 1 header + 12 students
    expect(studentTable.options.fontSize).toBeGreaterThanOrEqual(12);

    const standaloneBuf = await writeSanitizedPptx(pres, 'nodebuffer');
    const standaloneZip = await JSZip.loadAsync(standaloneBuf);
    const sXml = await standaloneZip.file('ppt/slides/slide2.xml').async('string');
    expect(sXml).not.toContain('anchor="mid"');

    // 3. Standalone Word Document (.docx)
    const doc = buildIndividualProgressWordDocument(reportData);
    const buffer = await Packer.toBuffer(doc);
    const zip = await JSZip.loadAsync(buffer);
    const xml = await zip.file('word/document.xml').async('string');
    expect(xml).toContain('Individual Student Progress Report');
    expect(xml).toContain('Improver01, Pupil1');
    expect(xml).toContain('Improved (+)');
    expect(xml).toContain('Reached 5+');
  });

  it('exposes the Excel export button, Changed Tier filters, and 4:3 PowerPoint modal copy in src/template.html', () => {
    const html = readFileSync(resolve(process.cwd(), 'src/template.html'), 'utf-8');
    expect(html).toContain('id="btn-export-individual-progress"');
    expect(html).toContain('id="btn-card-export-individual-progress"');
    expect(html).toContain('Export to Excel (.xlsx)');
    expect(html).toContain('value="tier_changed"');
    expect(html).toContain('value="tier_changed_improved"');
    expect(html).toContain('4:3 PowerPoint presentation (.pptx) with RAG colour shading and speaker notes');
    expect(html).toContain('Excel Workbook (.xlsx — filterable in Excel)');
  });

  it('enforces exact PowerPoint font sizes, merges Student Groups Progress onto 1 slide, and puts Suggested Actions on 1 slide at the very end', () => {
    const { currentParsed, comparisonData } = buildInventedComparisonFixture({ includeTierChanges: true });

    const pres = buildPowerPointPresentation({
      filteredRecords: currentParsed.records,
      allRecords: currentParsed.records,
      distanceRecords: currentParsed.records,
      rawSnapshotRecords: currentParsed.records,
      comparisonData,
      options: {
        headlines: true,
        overview: true,
        comparison: true,
        individualProgress: true,
        suggested: true,
        distance: true,
        groups: true,
        movement: false,
        hideNames: false
      },
      snapshotName: 'Snapshot - Y11 Mock 1 History',
      filtersAppliedStr: 'All classes',
      ukDateToday: '2 December 2026'
    });

    const getTitleObj = slide =>
      (slide._slideObjects || []).find(o => o._type === 'text' && o.options && o.options.bold && o.options.y <= 0.35);

    // Slide 2: Executive Headline Summary title = 28pt
    const slide2 = pres.slides[1];
    expect(collectSlideTexts(slide2)).toContain('Executive Headline Summary');
    expect(getTitleObj(slide2).options.fontSize).toBe(28);

    // Class comparison: attainment — title 26pt, table fontSize 16pt
    const attainmentSlide = pres.slides.find(s => collectSlideTexts(s).includes('Class comparison: attainment'));
    expect(attainmentSlide).toBeDefined();
    expect(getTitleObj(attainmentSlide).options.fontSize).toBe(26);
    const attainmentTable = (attainmentSlide._slideObjects || []).find(o => o._type === 'table');
    expect(attainmentTable.options.fontSize).toBe(16);

    // Class comparison: progress and groups — title 26pt, table fontSize 16pt
    const progressGroupsSlide = pres.slides.find(s => collectSlideTexts(s).includes('Class comparison: progress and groups'));
    expect(progressGroupsSlide).toBeDefined();
    expect(getTitleObj(progressGroupsSlide).options.fontSize).toBe(26);
    const progressGroupsTable = (progressGroupsSlide._slideObjects || []).find(o => o._type === 'table');
    expect(progressGroupsTable.options.fontSize).toBe(16);

    // Snapshot comparison: class progress — table fontSize 16pt
    const compClassSlide = pres.slides.find(s => collectSlideTexts(s).includes('Snapshot comparison: class progress'));
    expect(compClassSlide).toBeDefined();
    const compClassTable = (compClassSlide._slideObjects || []).find(o => o._type === 'table');
    expect(compClassTable.options.fontSize).toBe(16);

    // Snapshot comparison: student groups progress — ALL groups merged onto ONE single slide (no 1 of 2 split)
    const compGroupSlides = pres.slides.filter(s =>
      collectSlideTexts(s).includes('Snapshot comparison: student groups progress')
    );
    expect(compGroupSlides).toHaveLength(1);
    expect(collectSlideTexts(compGroupSlides[0])).not.toContain('(1 of');
    expect(collectSlideTexts(compGroupSlides[0])).toContain('Attendance Band: 95% and above');

    // Suggested actions: MUST be the very last slide AND all fitted onto ONE single slide
    const suggestedSlides = pres.slides.filter(s => collectSlideTexts(s).includes('Suggested actions: Top 5'));
    expect(suggestedSlides).toHaveLength(1);
    const lastSlide = pres.slides[pres.slides.length - 1];
    expect(collectSlideTexts(lastSlide)).toContain('Suggested actions: Top 5');
  });

  it('automatically detects GCSE Spanish Foundation <-> Higher tier changes without a Tier column (and with QLA), while keeping non-tiered History clean', () => {
    // 1. Standard 19-column SISRA Spanish snapshot (NO Tier column at all!)
    const noTierHeaders = HEADERS.filter(h => h !== 'Tier');
    const makeSpanishRow = (surname, firstName, adm, className, result, points) => [
      surname, firstName, adm, '11', '11A', 'F', '95%', 'No', 'N', 'Middle', '104', '4.8', 'M',
      'Spanish', className, String(result), String(points), '5.0', String(points - 5)
    ];

    // Baseline: 10 Sp1 is Higher (grades 6, 5, 4, U, U; zero 1s/2s), 10 Sp4 is Foundation (grades 1, 2, 3, 4, 4)
    const baseSpanish = [
      noTierHeaders,
      makeSpanishRow('Alvarez', 'Nadia', 'SP01', '10 Sp1', 'U', 0),   // Higher -> moves to 11 A Sp2 (Foundation, 4)
      makeSpanishRow('Barker', 'Toby', 'SP02', '10 Sp1', 'U', 0),    // Higher -> stays in 11 A Sp1, QLA says Foundation (4)
      makeSpanishRow('Carter', 'Maya', 'SP03', '10 Sp1', '6', 6),    // Higher -> stays Higher (8)
      makeSpanishRow('Diaz', 'Omar', 'SP04', '10 Sp1', '5', 5),      // Higher -> stays Higher (7)
      makeSpanishRow('Evans', 'Chloe', 'SP05', '10 Sp1', '4', 4),    // Higher -> moves to 11 A Sp2 (Foundation, 5)
      makeSpanishRow('Foster', 'Liam', 'SP06', '10 Sp4', '4', 4),    // Foundation -> moves up to 11 A Sp1 (Higher, 6)
      makeSpanishRow('Grant', 'Zara', 'SP07', '10 Sp4', '2', 2),     // Foundation -> stays Foundation (3)
      makeSpanishRow('Hayes', 'Noah', 'SP08', '10 Sp4', '1', 1),     // Foundation -> stays Foundation (3)
      makeSpanishRow('Iqbal', 'Amina', 'SP09', '10 Sp4', '3', 3),    // Foundation -> stays Foundation (4)
      makeSpanishRow('Jones', 'Freya', 'SP10', '10 Sp4', '3', 3)     // Foundation -> stays Foundation (4)
    ];

    // Current: 11 A Sp1 is Higher (grades 8, 7, 6, 4), 11 A Sp2 is Foundation (all <=5, 7 students)
    const currSpanish = [
      noTierHeaders,
      makeSpanishRow('Alvarez', 'Nadia', 'SP01', '11 A Sp2', '4', 4),
      makeSpanishRow('Barker', 'Toby', 'SP02', '11 A Sp1', '4', 4),
      makeSpanishRow('Carter', 'Maya', 'SP03', '11 A Sp1', '8', 8),
      makeSpanishRow('Diaz', 'Omar', 'SP04', '11 A Sp1', '7', 7),
      makeSpanishRow('Evans', 'Chloe', 'SP05', '11 A Sp2', '5', 5),
      makeSpanishRow('Foster', 'Liam', 'SP06', '11 A Sp1', '6', 6),
      makeSpanishRow('Grant', 'Zara', 'SP07', '11 A Sp2', '3', 3),
      makeSpanishRow('Hayes', 'Noah', 'SP08', '11 A Sp2', '3', 3),
      makeSpanishRow('Iqbal', 'Amina', 'SP09', '11 A Sp2', '4', 4),
      makeSpanishRow('Jones', 'Freya', 'SP10', '11 A Sp2', '4', 4)
    ];

    const baseParsed = parseSnapshotSpreadsheet(baseSpanish, 'Snapshot - Y10 Mocks Spanish.csv');
    const currParsed = parseSnapshotSpreadsheet(currSpanish, 'Snapshot - Y11 Mock 1 Spanish.csv');

    // Optional QLA showing Barker, Toby sat Foundation paper in Mock 1 (even though his class is 11 A Sp1)
    const inventedQlaPapers = [
      {
        tier: 'Foundation',
        paper: 'Reading',
        students: [
          { surname: 'Barker', firstName: 'Toby', nameKey: 'barker toby', status: 'present', total: 38 }
        ]
      },
      {
        tier: 'Higher',
        paper: 'Reading',
        students: [
          { surname: 'Barker', firstName: 'Toby', nameKey: 'barker toby', status: 'absent', total: 0 },
          { surname: 'Carter', firstName: 'Maya', nameKey: 'carter maya', status: 'present', total: 52 }
        ]
      }
    ];

    const comp = computeSnapshotComparison(
      { label: 'Y10 Mocks Spanish', fileName: 'base.csv', records: baseParsed.records },
      { label: 'Y11 Mock 1 Spanish', fileName: 'curr.csv', records: currParsed.records },
      { qlaPapers: inventedQlaPapers }
    );

    const nadia = comp.students.find(s => s.surname === 'Alvarez');
    const toby = comp.students.find(s => s.surname === 'Barker');
    const liam = comp.students.find(s => s.surname === 'Foster');
    const maya = comp.students.find(s => s.surname === 'Carter');

    // Nadia: 10 Sp1 (Higher, U) -> 11 A Sp2 (Foundation, 4) => Higher -> Foundation (+4)
    expect(nadia.baselineTier).toBe('Higher');
    expect(nadia.currentTier).toBe('Foundation');
    expect(nadia.tierChanged).toBe(true);
    expect(nadia.gradeChange).toBe(4);

    // Toby: 10 Sp1 (Higher, U) -> 11 A Sp1 (QLA present Foundation, 4) => Higher -> Foundation (+4)
    expect(toby.baselineTier).toBe('Higher');
    expect(toby.currentTier).toBe('Foundation');
    expect(toby.tierChanged).toBe(true);

    // Liam: 10 Sp4 (Foundation, 4) -> 11 A Sp1 (Higher, 6) => Foundation -> Higher (+2)
    expect(liam.baselineTier).toBe('Foundation');
    expect(liam.currentTier).toBe('Higher');
    expect(liam.tierChanged).toBe(true);

    // Maya stayed Higher
    expect(maya.baselineTier).toBe('Higher');
    expect(maya.currentTier).toBe('Higher');
    expect(maya.tierChanged).toBe(false);

    // PowerPoint Top 10 Changed Tier slide is populated with real students (not empty!)
    const pres = buildPowerPointPresentation({
      filteredRecords: currParsed.records,
      allRecords: currParsed.records,
      distanceRecords: currParsed.records,
      rawSnapshotRecords: currParsed.records,
      comparisonData: comp,
      options: { headlines: false, overview: false, comparison: false, individualProgress: true, suggested: false, distance: false, groups: false }
    });
    const tierSlide = pres.slides.find(s => collectSlideTexts(s).includes('Top 10 Changed Tier'));
    expect(tierSlide).toBeDefined();
    const tierSlideText = collectSlideTexts(tierSlide);
    expect(tierSlideText).toContain('Alvarez, Nadia');
    expect(tierSlideText).toContain('Barker, Toby');
    expect(tierSlideText).toContain('Foster, Liam');
    expect(tierSlideText).toContain('H → F');
    expect(tierSlideText).toContain('F → H');

    // Non-tiered History fixture (with no Tier column) MUST NOT infer false tier changes
    const historyComp = buildInventedComparisonFixture({ includeTierChanges: false }).comparisonData;
    expect(historyComp.meta.tierChangesCount).toBe(0);
  });

  it('produces a RAG-styled Excel (.xlsx) workbook with bold Forest Green headers and frozen Header Row 1 + Student Column A', async () => {
    const { comparisonData } = buildInventedComparisonFixture({ includeTierChanges: true });
    const reportData = buildIndividualProgressReportData(comparisonData, {
      filters: { className: 'ALL', movement: 'ALL', sen: 'ALL', disadvantaged: 'ALL' },
      sortBy: 'gain-desc',
      hideNames: false,
      ukDateToday: '2 December 2026'
    });

    const styledBuf = await buildStyledIndividualProgressExcelBuffer(reportData, 'nodebuffer');
    const zip = await JSZip.loadAsync(styledBuf);

    const stylesXml = await zip.file('xl/styles.xml').async('string');
    // Forest Green header (#23451E), Soft Sage fixed Student col (#E9EFE9), RAG Green/Amber/Red fills
    expect(stylesXml).toContain('FF23451E');
    expect(stylesXml).toContain('FFE9EFE9');
    expect(stylesXml).toContain('FFDCFCE7');
    expect(stylesXml).toContain('FFFEF3C7');
    expect(stylesXml).toContain('FFFEE2E2');
    expect(stylesXml).toContain('+0.0;-0.0;0.0');

    const sheet1Xml = await zip.file('xl/worksheets/sheet1.xml').async('string');
    // Frozen panes locking BOTH Row 1 (headers) AND Column A (Student names)
    expect(sheet1Xml).toContain('xSplit="1" ySplit="1" topLeftCell="B2" activePane="bottomRight" state="frozen"');
    // Native Excel AutoFilter preserved
    expect(sheet1Xml).toContain('<autoFilter ref="A1:O20"/>');
    // Styled header A1 (s="25") and fixed Student cell A2 (s="3")
    expect(sheet1Xml).toContain('<c r="A1" s="25"');
    expect(sheet1Xml).toContain('<c r="A2" s="3"');

    const sheet2Xml = await zip.file('xl/worksheets/sheet2.xml').async('string');
    expect(sheet2Xml).toContain('ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"');
    expect(sheet2Xml).toContain('<c r="A1" s="17"');
  });

  it('exports Combined Science double grades (4-3, 5-4, 5-5, 6-5) as literal strings with accurate double-grade RAG shading in Excel', async () => {
    const baseCsv = [
      'Last Name,First Name,Admission Number,Year Group,Tutor Group,Sex,Att. %,Disadvantaged,SEN Status,KS2 PAG Band,Ave Scaled Score,KS2 Fine Score,Attainment Level,Subject,Class,Result,Points,Estimate,Progress',
      'Patel,Rohan,SC201,10,10A,M,96%,No,N,Middle,103,4.5,M,Science,10 Sc2,4-3,3.50,4.50,-1.00',
      'Bennett,Freya,SC202,10,10A,F,94%,Yes,K,Middle,104,4.8,M,Science,10 Sc1,5-4,4.50,4.80,-0.30'
    ].join('\n');

    const currCsv = [
      'Last Name,First Name,Admission Number,Year Group,Tutor Group,Sex,Att. %,Disadvantaged,SEN Status,KS2 PAG Band,Ave Scaled Score,KS2 Fine Score,Attainment Level,Subject,Class,Result,Points,Estimate,Progress',
      'Patel,Rohan,SC201,11,11A,M,96%,No,N,Middle,103,4.5,M,Science,11 A Sc2,5-5,5.00,4.50,0.50',
      'Bennett,Freya,SC202,11,11A,F,94%,Yes,K,Middle,104,4.8,M,Science,11 A Sc1,5-4,4.50,4.80,-0.30'
    ].join('\n');

    const readCsvRows = text => {
      const wb = XLSX.read(Buffer.from(text, 'utf8'), { type: 'array', raw: true });
      return XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: '' });
    };

    const baseParsed = parseSnapshotSpreadsheet(readCsvRows(baseCsv), 'Snapshot - Y10 Mocks Science.csv');
    const currParsed = parseSnapshotSpreadsheet(readCsvRows(currCsv), 'Snapshot - Y11 Mock 1 Science.csv');

    const comp = computeSnapshotComparison(
      { label: 'Y10 Mocks Science', fileName: 'base.csv', records: baseParsed.records },
      { label: 'Y11 Mock 1 Science', fileName: 'curr.csv', records: currParsed.records }
    );

    const reportData = buildIndividualProgressReportData(comp, {
      filters: { className: 'ALL', movement: 'ALL', sen: 'ALL', disadvantaged: 'ALL' },
      sortBy: 'gain-desc',
      hideNames: false,
      ukDateToday: '2 December 2026'
    });

    const styledBuf = await buildStyledIndividualProgressExcelBuffer(reportData, 'nodebuffer');
    const zip = await JSZip.loadAsync(styledBuf);
    const sheet1Xml = await zip.file('xl/worksheets/sheet1.xml').async('string');

    // Never emit JS Date strings / timestamps in grade cells
    expect(sheet1Xml).not.toMatch(/GMT|00:00|British Summer Time|Greenwich Mean Time/i);

    // Row 2 is Patel, Rohan (+1.5 gain): Baseline "4-3" (3.5 -> Red s="10"), Current "5-5" (5.0 -> Green s="8")
    expect(sheet1Xml).toContain('<c r="J2" s="10" t="str"><v>4-3</v></c>');
    expect(sheet1Xml).toContain('<c r="K2" s="8" t="str"><v>5-5</v></c>');

    // Row 3 is Bennett, Freya (0.0 gain): Baseline "5-4" (4.5 -> Amber s="9"), Current "5-4" (4.5 -> Amber s="9")
    expect(sheet1Xml).toContain('<c r="J3" s="9" t="str"><v>5-4</v></c>');
    expect(sheet1Xml).toContain('<c r="K3" s="9" t="str"><v>5-4</v></c>');
  });
});
