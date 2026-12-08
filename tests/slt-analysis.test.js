import { describe, it, expect } from 'vitest';
import JSZip from 'jszip';
import {
  computeStudentResiduals,
  parseBroadsheetMatrix,
  parseGradeValue,
  parseSupplementaryMatrix
} from '../src/slt/parser.ts';
import {
  buildSafeAiSummaryPayload,
  runSltAnalysis
} from '../src/slt/analysis.ts';
import { buildSltPowerPointBuffer } from '../src/slt/pptxExport.ts';
import {
  buildSltPdfBuffer,
  buildSltPdfDocument,
  buildSltPdfReportHtml
} from '../src/slt/pdfExport.ts';
import { canAccessSection, parseSectionFromHash } from '../src/slt/routes.ts';
import {
  DEFAULT_BTEC_POINTS,
  DEFAULT_SLT_FILTERS,
  DEFAULT_SLT_PPTX_SELECTION,
  DEFAULT_SLT_SETTINGS
} from '../src/slt/types.ts';

// Strictly invented synthetic Bromcom headers (deliberately reordered fixed columns before Total Non GCSE Entries)
const BASE_HEADERS = [
  'Admission Number',
  'Last Name',
  'First Name',
  'Year Group',
  'Tutor Group',
  'Sex',
  'Att. %',
  'Disadvantaged',
  'Ethnicity',
  'SEN Status',
  'KS2 Fine Score',
  'PAG Band',
  'Ave Scaled Score',
  'Attainment 8',
  'Progress 8',
  'EBacc APS',
  'EBacc Entry',
  'EBacc Pass 9-5',
  'EBacc Pass 9-4',
  'E&M 5+',
  'E&M 4+',
  'Total Entries',
  'Total GCSE Entries',
  'Total Non GCSE Entries',
  'English Language',
  'Maths',
  'Combined Science',
  'GSCE Art',
  'BTEC Sport'
];

function makeStudentRow(overrides = {}) {
  const defaults = {
    adm: 'ADM1001',
    last: 'Smith',
    first: 'Alex',
    year: '11',
    tutor: '11A',
    sex: 'F',
    att: '96.5',
    disadv: 'No',
    eth: 'WBRI',
    sen: 'N',
    ks2Fine: '4.5',
    pag: 'Middle',
    scaled: '104',
    a8: '50.0',
    p8: '0.20',
    ebaccAps: '4.5',
    ebaccEntry: 'Yes',
    ebacc95: 'No',
    ebacc94: 'Yes',
    em5: 'Yes',
    em4: 'Yes',
    entries: '8',
    gcseEntries: '7',
    nonGcseEntries: '1',
    eng: '5',
    mat: '5',
    sci: '5-5',
    art: '6',
    sport: 'L2M'
  };
  const r = { ...defaults, ...overrides };
  return [
    r.adm,
    r.last,
    r.first,
    r.year,
    r.tutor,
    r.sex,
    r.att,
    r.disadv,
    r.eth,
    r.sen,
    r.ks2Fine,
    r.pag,
    r.scaled,
    r.a8,
    r.p8,
    r.ebaccAps,
    r.ebaccEntry,
    r.ebacc95,
    r.ebacc94,
    r.em5,
    r.em4,
    r.entries,
    r.gcseEntries,
    r.nonGcseEntries,
    r.eng,
    r.mat,
    r.sci,
    r.art,
    r.sport
  ];
}

function buildSyntheticCohortMatrices() {
  // 10 matched students + 1 leaver (A only) + 1 joiner (B only)
  // 5 Disadvantaged, 5 Non-Disadvantaged (both >= 5 so not suppressed)
  // 2 SEN K (n < 5, suppressed at threshold 5)
  // 1 AP/Connect student ('11 Connect')
  const rowsA = [
    BASE_HEADERS,
    makeStudentRow({ adm: 'ADM01', last: 'Alpha', first: 'Mia', tutor: '11A', sex: 'F', att: '97.0', disadv: 'No', sen: 'N', pag: 'High', scaled: '112', a8: '62', p8: '0.4', em4: 'Yes', em5: 'Yes', eng: '7', mat: '6', sci: '6-5', art: '7', sport: 'L2D' }),
    makeStudentRow({ adm: 'ADM02', last: 'Beta', first: 'Noah', tutor: '11A', sex: 'M', att: '96.2', disadv: 'No', sen: 'N', pag: 'High', scaled: '111', a8: '58', p8: '0.1', em4: 'Yes', em5: 'Yes', eng: '6', mat: '6', sci: '6-6', art: '6', sport: 'L2M' }),
    makeStudentRow({ adm: 'ADM03', last: 'Gamma', first: 'Chloe', tutor: '11A', sex: 'F', att: '94.0', disadv: 'No', sen: 'N', pag: 'Middle', scaled: '105', a8: '52', p8: '0.0', em4: 'Yes', em5: 'Yes', eng: '5', mat: '5', sci: '5-5', art: '6', sport: 'L2M' }),
    makeStudentRow({ adm: 'ADM04', last: 'Delta', first: 'Liam', tutor: '11A', sex: 'M', att: '92.5', disadv: 'No', sen: 'N', pag: 'Middle', scaled: '103', a8: '48', p8: '-0.1', em4: 'Yes', em5: 'No', eng: '5', mat: '4', sci: '4-4', art: '5', sport: 'L2P' }),
    makeStudentRow({ adm: 'ADM05', last: 'Epsilon', first: 'Zara', tutor: '11A', sex: 'F', att: '96.5', disadv: 'No', sen: 'N', pag: 'Middle', scaled: '106', a8: '54', p8: '0.2', em4: 'Yes', em5: 'Yes', eng: '6', mat: '5', sci: '5-4', art: '6', sport: 'L2D*' }),
    makeStudentRow({ adm: 'ADM06', last: 'Zeta', first: 'Omar', tutor: '11B', sex: 'M', att: '91.0', disadv: 'Yes', sen: 'N', pag: 'Middle', scaled: '101', a8: '42', p8: '-0.3', em4: 'Yes', em5: 'No', eng: '4', mat: '4', sci: '4-3', art: '5', sport: 'L2P' }),
    makeStudentRow({ adm: 'ADM07', last: 'Eta', first: 'Priya', tutor: '11B', sex: 'F', att: '93.5', disadv: 'Yes', sen: 'N', pag: 'Low', scaled: '96', a8: '38', p8: '-0.2', em4: 'No', em5: 'No', eng: '4', mat: '3', sci: '4-3', art: '5', sport: 'L1D*' }),
    makeStudentRow({ adm: 'ADM08', last: 'Theta', first: 'Sam', tutor: '11B', sex: 'M', att: '86.0', disadv: 'Yes', sen: 'K', pag: 'Low', scaled: '92', a8: '32', p8: '-0.5', em4: 'No', em5: 'No', eng: '3', mat: '4', sci: '3-3', art: '4', sport: 'L1M' }),
    makeStudentRow({ adm: 'ADM09', last: 'Iota', first: 'Leah', tutor: '11B', sex: 'F', att: '82.0', disadv: 'Yes', sen: 'K', pag: 'Low', scaled: '90', a8: '24', p8: '-0.8', em4: 'No', em5: 'No', eng: 'U', mat: 'X', sci: '2-2', art: '3', sport: 'L1P' }),
    makeStudentRow({ adm: 'ADM10', last: 'Kappa', first: 'Kai', tutor: '11 Connect', sex: 'M', att: '75.0', disadv: 'Yes', sen: 'E', pag: '', scaled: '', a8: '18', p8: '', em4: 'No', em5: 'No', eng: '2', mat: '2', sci: 'U', art: '', sport: 'X' }),
    // Leaver (A only)
    makeStudentRow({ adm: 'ADM_LEAVER', last: 'Lambda', first: 'Ben', tutor: '11B', sex: 'M', att: '90.0', disadv: 'No', sen: 'N', pag: 'Middle', scaled: '102', a8: '40', p8: '-0.2', em4: 'Yes', em5: 'No', eng: '4', mat: '4', sci: '4-4', art: '4', sport: 'L2P' })
  ];

  // Snapshot B adds an extra subject ("Geography") that is NOT in Snapshot A -> flagged "no comparison available"
  const headersB = [...BASE_HEADERS, 'Geography'];
  const rowsB = [
    headersB,
    [...makeStudentRow({ adm: 'ADM01', last: 'Alpha', first: 'Mia', tutor: '11A', sex: 'F', att: '97.5', disadv: 'No', sen: 'N', pag: 'High', scaled: '112', a8: '66', p8: '0.6', em4: 'Yes', em5: 'Yes', eng: '8', mat: '7', sci: '7-6', art: '8', sport: 'L2D*' }), '7'],
    [...makeStudentRow({ adm: 'ADM02', last: 'Beta', first: 'Noah', tutor: '11A', sex: 'M', att: '96.8', disadv: 'No', sen: 'N', pag: 'High', scaled: '111', a8: '60', p8: '0.2', em4: 'Yes', em5: 'Yes', eng: '6', mat: '6', sci: '6-6', art: '7', sport: 'L2D' }), '6'],
    [...makeStudentRow({ adm: 'ADM03', last: 'Gamma', first: 'Chloe', tutor: '11A', sex: 'F', att: '95.0', disadv: 'No', sen: 'N', pag: 'Middle', scaled: '105', a8: '54', p8: '0.1', em4: 'Yes', em5: 'Yes', eng: '6', mat: '5', sci: '5-5', art: '6', sport: 'L2M' }), '5'],
    [...makeStudentRow({ adm: 'ADM04', last: 'Delta', first: 'Liam', tutor: '11A', sex: 'M', att: '93.0', disadv: 'No', sen: 'N', pag: 'Middle', scaled: '103', a8: '50', p8: '0.0', em4: 'Yes', em5: 'No', eng: '5', mat: '4', sci: '5-4', art: '5', sport: 'L2M' }), '5'],
    [...makeStudentRow({ adm: 'ADM05', last: 'Epsilon', first: 'Zara', tutor: '11A', sex: 'F', att: '97.0', disadv: 'No', sen: 'N', pag: 'Middle', scaled: '106', a8: '56', p8: '0.3', em4: 'Yes', em5: 'Yes', eng: '6', mat: '6', sci: '6-5', art: '7', sport: 'L2D*' }), '6'],
    [...makeStudentRow({ adm: 'ADM06', last: 'Zeta', first: 'Omar', tutor: '11B', sex: 'M', att: '92.0', disadv: 'Yes', sen: 'N', pag: 'Middle', scaled: '101', a8: '46', p8: '0.0', em4: 'Yes', em5: 'Yes', eng: '5', mat: '5', sci: '4-4', art: '5', sport: 'L2M' }), '4'],
    [...makeStudentRow({ adm: 'ADM07', last: 'Eta', first: 'Priya', tutor: '11B', sex: 'F', att: '94.0', disadv: 'Yes', sen: 'N', pag: 'Low', scaled: '96', a8: '42', p8: '0.1', em4: 'No', em5: 'No', eng: '4', mat: '3', sci: '4-3', art: '6', sport: 'L2P' }), '4'],
    [...makeStudentRow({ adm: 'ADM08', last: 'Theta', first: 'Sam', tutor: '11B', sex: 'M', att: '87.0', disadv: 'Yes', sen: 'K', pag: 'Low', scaled: '92', a8: '36', p8: '-0.2', em4: 'No', em5: 'No', eng: '4', mat: '3', sci: '4-3', art: '5', sport: 'L1D' }), '3'],
    [...makeStudentRow({ adm: 'ADM09', last: 'Iota', first: 'Leah', tutor: '11B', sex: 'F', att: '80.0', disadv: 'Yes', sen: 'K', pag: 'Low', scaled: '90', a8: '20', p8: '-1.0', em4: 'No', em5: 'No', eng: 'U', mat: 'X', sci: 'U', art: '3', sport: 'L1P' }), 'X'],
    [...makeStudentRow({ adm: 'ADM10', last: 'Kappa', first: 'Kai', tutor: '11 Connect', sex: 'M', att: '72.0', disadv: 'Yes', sen: 'E', pag: '', scaled: '', a8: '16', p8: '', em4: 'No', em5: 'No', eng: '2', mat: '2', sci: 'U', art: '', sport: 'X' }), ''],
    // Joiner (B only)
    [...makeStudentRow({ adm: 'ADM_JOINER', last: 'Mu', first: 'Ruby', tutor: '11A', sex: 'F', att: '98.0', disadv: 'No', sen: 'N', pag: 'High', scaled: '114', a8: '64', p8: '0.5', em4: 'Yes', em5: 'Yes', eng: '7', mat: '7', sci: '7-7', art: '7', sport: 'L2D' }), '7']
  ];

  return { rowsA, rowsB };
}

describe('SLT Grade Parsing', () => {
  it('parses GCSE 9-1 grades accurately', () => {
    const g = parseGradeValue('7', DEFAULT_BTEC_POINTS);
    expect(g.kind).toBe('gcse');
    expect(g.points).toBe(7);
    expect(g.weight).toBe(1);
    expect(g.entered).toBe(true);
    expect(g.countsInAverage).toBe(true);
    expect(g.higherGrade).toBe(7);
  });

  it('parses Combined Science double award (6-5, 4-3) and Excel date-converted pairs', () => {
    const g65 = parseGradeValue('6-5', DEFAULT_SLT_SETTINGS);
    expect(g65.kind).toBe('double');
    expect(g65.points).toBe(5.5);
    expect(g65.weight).toBe(2);
    expect(g65.higherGrade).toBe(6);
    expect(g65.lowerGrade).toBe(5);
    expect(g65.countsInAverage).toBe(true);

    const g43 = parseGradeValue('4-3', DEFAULT_SLT_SETTINGS);
    expect(g43.points).toBe(3.5);
    expect(g43.higherGrade).toBe(4);
    expect(g43.lowerGrade).toBe(3);

    // Excel converts "6-5" to 5 June 2001 Date
    const excelDate = new Date(Date.UTC(2001, 5, 5));
    const recovered = parseGradeValue(excelDate, DEFAULT_SLT_SETTINGS);
    expect(recovered.kind).toBe('double');
    expect(recovered.points).toBe(5.5);
    expect(recovered.higherGrade).toBe(6);
    expect(recovered.lowerGrade).toBe(5);
  });

  it('parses BTEC/Tech Award grades with default and custom editable points', () => {
    expect(parseGradeValue('L1P', DEFAULT_SLT_SETTINGS).points).toBe(1.25);
    expect(parseGradeValue('L1M', DEFAULT_SLT_SETTINGS).points).toBe(1.5);
    expect(parseGradeValue('L1D', DEFAULT_SLT_SETTINGS).points).toBe(1.75);
    expect(parseGradeValue('L1D*', DEFAULT_SLT_SETTINGS).points).toBe(2);
    expect(parseGradeValue('L2P', DEFAULT_SLT_SETTINGS).points).toBe(4);
    expect(parseGradeValue('L2M', DEFAULT_SLT_SETTINGS).points).toBe(5.5);
    expect(parseGradeValue('L2D', DEFAULT_SLT_SETTINGS).points).toBe(7);
    expect(parseGradeValue('L2D*', DEFAULT_SLT_SETTINGS).points).toBe(8.5);

    const customSettings = {
      ...DEFAULT_SLT_SETTINGS,
      btecPoints: { ...DEFAULT_BTEC_POINTS, 'L2D*': 9.0 }
    };
    expect(parseGradeValue('L2D*', customSettings).points).toBe(9.0);
  });

  it('handles U (0 pts), X (absent, excluded from averages), blank (not entered), and unrecognised values', () => {
    const u = parseGradeValue('U', DEFAULT_SLT_SETTINGS);
    expect(u.kind).toBe('ungraded');
    expect(u.points).toBe(0);
    expect(u.isU).toBe(true);
    expect(u.entered).toBe(true);
    expect(u.countsInAverage).toBe(true);

    const x = parseGradeValue('X', DEFAULT_SLT_SETTINGS);
    expect(x.kind).toBe('absent');
    expect(x.points).toBeNull();
    expect(x.isX).toBe(true);
    expect(x.entered).toBe(true);
    expect(x.countsInAverage).toBe(false);

    const blank = parseGradeValue('', DEFAULT_SLT_SETTINGS);
    expect(blank.kind).toBe('blank');
    expect(blank.entered).toBe(false);
    expect(blank.countsInAverage).toBe(false);

    const bad = parseGradeValue('Q*', DEFAULT_SLT_SETTINGS);
    expect(bad.kind).toBe('unrecognised');
    expect(bad.countsInAverage).toBe(false);
  });
});

describe('SLT Broadsheet Parsing & Subject Residuals', () => {
  it('detects headers by name regardless of column order, maps GSCE Art -> Art & Design, and detects AP/Connect and No KS2', () => {
    const { rowsA } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June (Y10 Mocks)', DEFAULT_SLT_SETTINGS);

    expect(snapA.students).toHaveLength(11);
    expect(snapA.subjects).toContain('Art & Design');
    expect(snapA.subjects).not.toContain('GSCE Art');
    expect([...snapA.subjects].sort()).toEqual([
      'Art & Design',
      'BTEC Sport',
      'Combined Science',
      'English Language',
      'Maths'
    ]);

    const connectStudent = snapA.students.find(s => s.admissionNumber === 'ADM10');
    expect(connectStudent?.isApConnect).toBe(true);
    expect(connectStudent?.priorAttainmentBand).toBe('No KS2');
    expect(connectStudent?.attendanceBand).toBe('< 90%');

    const highStudent = snapA.students.find(s => s.admissionNumber === 'ADM01');
    expect(highStudent?.priorAttainmentBand).toBe('High');
    expect(highStudent?.attendanceBand).toBe('≥ 96%');
  });

  it('computes exact subject residuals (grade - mean of other subjects) excluding X/blank and single-subject entries', () => {
    // Student with 3 valid grades: English = 8, Maths = 5, Art = 5; plus History = X (excluded)
    const student = {
      subjects: {
        English: parseGradeValue('8', DEFAULT_SLT_SETTINGS),
        Maths: parseGradeValue('5', DEFAULT_SLT_SETTINGS),
        Art: parseGradeValue('5', DEFAULT_SLT_SETTINGS),
        History: parseGradeValue('X', DEFAULT_SLT_SETTINGS),
        Drama: parseGradeValue('', DEFAULT_SLT_SETTINGS)
      },
      meanSubjectPoints: null,
      residuals: {}
    };
    computeStudentResiduals(student);
    // English: 8 - mean(5, 5) = 8 - 5 = +3.0
    expect(student.residuals.English).toBeCloseTo(3.0, 5);
    // Maths: 5 - mean(8, 5) = 5 - 6.5 = -1.5
    expect(student.residuals.Maths).toBeCloseTo(-1.5, 5);
    // Art: 5 - mean(8, 5) = -1.5
    expect(student.residuals.Art).toBeCloseTo(-1.5, 5);
    // X and blank do not produce residuals
    expect(student.residuals.History).toBeUndefined();
    expect(student.residuals.Drama).toBeUndefined();

    // Single valid subject cannot produce a residual
    const singleStudent = {
      subjects: {
        English: parseGradeValue('6', DEFAULT_BTEC_POINTS),
        Maths: parseGradeValue('X', DEFAULT_BTEC_POINTS)
      },
      meanSubjectPoints: null,
      residuals: {}
    };
    computeStudentResiduals(singleStudent);
    expect(Object.keys(singleStudent.residuals)).toHaveLength(0);
  });
});

describe('SLT Whole-School Matching, Suppression, Group Gaps, Borderlines & AP Impact', () => {
  it('matches students by Admission Number, identifies leavers/joiners, and respects matched vs all scope', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June (Y10 Mocks)', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November (Y11 Mocks 1)', DEFAULT_SLT_SETTINGS);

    const resMatched = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);
    expect(resMatched.dataQuality.matchedCount).toBe(10);
    expect(resMatched.dataQuality.leavers.map(s => s.admissionNumber)).toEqual(['ADM_LEAVER']);
    expect(resMatched.dataQuality.joiners.map(s => s.admissionNumber)).toEqual(['ADM_JOINER']);
    expect(resMatched.studentsA).toHaveLength(10);
    expect(resMatched.studentsB).toHaveLength(10);

    // Geography exists only in Snapshot B -> flagged noComparisonAvailable
    const geog = resMatched.subjects.find(s => s.subject === 'Geography');
    expect(geog?.noComparisonAvailable).toBe(true);

    // All-students scope includes leaver in A (11) and joiner in B (11)
    const resAll = runSltAnalysis(
      snapA,
      snapB,
      null,
      { ...DEFAULT_SLT_FILTERS, cohortScope: 'all' },
      DEFAULT_SLT_SETTINGS
    );
    expect(resAll.studentsA).toHaveLength(11);
    expect(resAll.studentsB).toHaveLength(11);
  });

  it('applies n < 5 suppression and computes group gaps (Closing/Widening) accurately', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November', DEFAULT_SLT_SETTINGS);

    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);

    // Disadvantaged (n=5) and Non-Disadvantaged (n=5) are NOT suppressed
    const disadv = res.groupGaps.find(g => g.dimension === 'disadvantaged' && g.groupLabel === 'Disadvantaged');
    const nonDisadv = res.groupGaps.find(g => g.dimension === 'disadvantaged' && g.groupLabel === 'Non-Disadvantaged');
    expect(disadv?.suppressedB).toBe(false);
    expect(nonDisadv?.suppressedB).toBe(false);
    expect(disadv?.nB).toBe(5);
    expect(nonDisadv?.nB).toBe(5);
    expect(disadv?.gapA8_A).not.toBeNull();
    expect(disadv?.gapA8_B).not.toBeNull();
    expect(['Closing', 'Widening', 'Unchanged']).toContain(disadv?.gapStatus);

    // SEN Support (n=2) and EHCP (n=1) ARE suppressed at default threshold 5
    const senK = res.groupGaps.find(g => g.dimension === 'sen' && g.groupLabel === 'SEN Support');
    expect(senK?.nB).toBe(2);
    expect(senK?.suppressedB).toBe(true);
    expect(senK?.a8B).toBeNull();

    // EAL is absent because no supplementary file loaded
    expect(res.hasEalData).toBe(false);
    expect(res.groupGaps.some(g => g.dimension === 'eal')).toBe(false);

    // Raising suppression threshold to 6 suppresses Disadvantaged (n=5)
    const strictRes = runSltAnalysis(
      snapA,
      snapB,
      null,
      DEFAULT_SLT_FILTERS,
      { ...DEFAULT_SLT_SETTINGS, suppressionThreshold: 6 }
    );
    expect(
      strictRes.groupGaps.find(g => g.dimension === 'disadvantaged' && g.groupLabel === 'Disadvantaged')?.suppressedB
    ).toBe(true);
  });

  it('merges optional supplementary EAL file and reports EAL groups when loaded', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November', DEFAULT_SLT_SETTINGS);

    const suppRows = [
      ['Admission Number', 'EAL', 'Reading Age'],
      ['ADM01', 'No', '15.2'],
      ['ADM02', 'No', '15.0'],
      ['ADM03', 'No', '14.1'],
      ['ADM04', 'No', '13.8'],
      ['ADM05', 'No', '14.6'],
      ['ADM06', 'Yes', '13.0'],
      ['ADM07', 'Yes', '12.5'],
      ['ADM08', 'Yes', '12.1'],
      ['ADM09', 'Yes', '11.8'],
      ['ADM10', 'Yes', '11.2']
    ];
    const supp = parseSupplementaryMatrix(suppRows, 'eal_list.csv');
    const res = runSltAnalysis(snapA, snapB, supp, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);

    expect(res.hasEalData).toBe(true);
    const ealYes = res.groupGaps.find(g => g.dimension === 'eal' && g.groupLabel === 'EAL');
    expect(ealYes?.nB).toBe(5);
    expect(ealYes?.suppressedB).toBe(false);
  });

  it('calculates Combined Science % 4+ (higher grade) separately from % 4-4+ (both grades >= 4)', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November', DEFAULT_SLT_SETTINGS);

    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);
    const sci = res.subjects.find(s => s.subject === 'Combined Science');
    expect(sci?.isDoubleAward).toBe(true);
    // In B (10 matched): ADM07 (4-3) and ADM08 (4-3) count in % 4+ (8/10 = 80%) but NOT in % 4-4+ (6/10 = 60%)
    expect(sci?.b.pct4Plus).toBeCloseTo(80.0, 1);
    expect(sci?.b.pct44Plus).toBeCloseTo(60.0, 1);
  });

  it('computes AP/Connect impact delta and excludes AP/Connect students when toggle is enabled', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November', DEFAULT_SLT_SETTINGS);

    const resIncluded = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);
    expect(resIncluded.apImpact.apCountB).toBe(1);
    expect(resIncluded.apImpact.a8Diff).toBeGreaterThan(0);

    const resExcluded = runSltAnalysis(
      snapA,
      snapB,
      null,
      { ...DEFAULT_SLT_FILTERS, excludeApConnect: true },
      DEFAULT_SLT_SETTINGS
    );
    expect(resExcluded.studentsB).toHaveLength(9);
    expect(resExcluded.studentsB.some(s => s.admissionNumber === 'ADM10')).toBe(false);
  });

  it('builds borderline student lists (E&M 4+ one away, E&M 5+ one away, multiple U/X)', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November', DEFAULT_SLT_SETTINGS);

    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);
    // ADM07 (Eng 4, Mat 3) and ADM08 (Eng 4, Mat 3) are 1 grade away from E&M 4+
    expect(res.borderlineLists.em4OneAway.map(p => p.admissionNumber).sort()).toEqual(['ADM07', 'ADM08']);
    // ADM04 (Eng 5, Mat 4) is 1 grade away from E&M 5+
    expect(res.borderlineLists.em5OneAway.map(p => p.admissionNumber)).toEqual(['ADM04']);
    // ADM09 (U, X, U, X) and ADM10 (U, X) have >= 2 U/X grades
    expect(res.borderlineLists.multipleUX.map(p => p.admissionNumber).sort()).toEqual(['ADM09', 'ADM10']);
  });
});

describe('SLT Privacy, Exports & Role-Ready Routing', () => {
  it('ensures AI commentary payload contains zero student names or admission numbers', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November', DEFAULT_SLT_SETTINGS);
    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);

    const payload = buildSafeAiSummaryPayload(res, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);
    const serialized = JSON.stringify(payload);
    for (const s of res.studentsB) {
      expect(serialized).not.toContain(s.admissionNumber);
      expect(serialized).not.toContain(s.lastName);
      expect(serialized).not.toContain(s.firstName);
    }
  });

  it('generates a sanitized SLT PowerPoint pack with speaker notes and counts-only Borderline slide by default', async () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June (Y10 Mocks)', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November (Y11 Mocks 1)', DEFAULT_SLT_SETTINGS);
    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);

    // Default: includeBorderlineNames = false (counts only)
    const bufCountsOnly = await buildSltPowerPointBuffer({
      analysis: res,
      filters: DEFAULT_SLT_FILTERS,
      settings: DEFAULT_SLT_SETTINGS,
      selection: { ...DEFAULT_SLT_PPTX_SELECTION, includeBorderlineNames: false },
      anonymise: false
    });
    expect(bufCountsOnly.length).toBeGreaterThan(5000);

    const zip1 = await JSZip.loadAsync(bufCountsOnly);
    const slideFiles = Object.keys(zip1.files).filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k));
    const notesFiles = Object.keys(zip1.files).filter(k => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(k));
    expect(slideFiles.length).toBeGreaterThanOrEqual(10);
    expect(notesFiles.length).toBeGreaterThanOrEqual(10);

    let allSlideXml = '';
    for (const sf of slideFiles) {
      allSlideXml += await zip1.file(sf).async('string');
    }
    // Student names must NOT appear when includeBorderlineNames is false
    expect(allSlideXml).not.toContain('Eta, Priya');
    expect(allSlideXml).not.toContain('ADM07');

    // When includeBorderlineNames = true + anonymise = true -> Admission Numbers appear, names do NOT
    const bufAnonNames = await buildSltPowerPointBuffer({
      analysis: res,
      filters: DEFAULT_SLT_FILTERS,
      settings: DEFAULT_SLT_SETTINGS,
      selection: { ...DEFAULT_SLT_PPTX_SELECTION, includeBorderlineNames: true },
      anonymise: true
    });
    const zip2 = await JSZip.loadAsync(bufAnonNames);
    let anonSlideXml = '';
    for (const sf of Object.keys(zip2.files).filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k))) {
      anonSlideXml += await zip2.file(sf).async('string');
    }
    expect(anonSlideXml).toContain('ADM07');
    expect(anonSlideXml).not.toContain('Eta, Priya');
  });

  it('builds SLT PDF report HTML respecting anonymise toggle and including methodology appendix', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November', DEFAULT_SLT_SETTINGS);
    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);

    const html = buildSltPdfReportHtml({
      analysis: res,
      filters: DEFAULT_SLT_FILTERS,
      settings: DEFAULT_SLT_SETTINGS,
      anonymise: true,
      includeBorderlineNames: true
    });

    expect(html).toContain('Whole-School Broadsheet Analysis Report');
    expect(html).toContain('Data Quality &amp; Methodology Appendix');
    expect(html).toContain('Anonymised (Admission Numbers only)');
    expect(html).toContain('ADM07');
    expect(html).not.toContain('Eta, Priya');
    // In-depth sections beyond PowerPoint
    expect(html).toContain('AP / Connect Sensitivity Analysis');
    expect(html).toContain('English &amp; Maths Tier Transition (A → B)');
    expect(html).toContain('Tutor Group Comparison');
    expect(html).toContain('<svg');
  });

  it('respects user-selected PDF sections, chart toggle, and student list toggle', () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November', DEFAULT_SLT_SETTINGS);
    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);

    const html = buildSltPdfReportHtml({
      analysis: res,
      filters: DEFAULT_SLT_FILTERS,
      settings: DEFAULT_SLT_SETTINGS,
      anonymise: false,
      selection: {
        coverAndContents: false,
        executiveSummary: true,
        subjectAnalysis: false,
        subjectResiduals: false,
        groupGaps: false,
        progressPrior: false,
        studentMovement: false,
        borderlines: true,
        attendance: false,
        tutorGroups: false,
        nextSteps: false,
        dataQuality: false,
        includeCharts: false,
        includeStudentLists: false,
        orientation: 'portrait'
      }
    });

    expect(html).toContain('Executive Summary, Headline KPIs &amp; AP/Connect Sensitivity');
    expect(html).toContain('Borderline Cohorts &amp; Potential Headline Lift');
    // Unselected sections must be omitted completely
    expect(html).not.toContain('Tutor Group Comparison');
    expect(html).not.toContain('Data Quality &amp; Methodology Appendix');
    expect(html).not.toContain('Subject Residuals &amp; Cross-Group Residual Matrix');
    // Charts off -> no embedded SVG
    expect(html).not.toContain('<svg');
    // Student lists off -> names omitted
    expect(html).not.toContain('Eta, Priya');
    expect(html).not.toContain('ADM07');
  });

  it('writes plain-English data-driven narrative speaker notes on every SLT PowerPoint slide', async () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June (Y10 Mocks)', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November (Y11 Mocks 1)', DEFAULT_SLT_SETTINGS);
    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);

    const buf = await buildSltPowerPointBuffer({
      analysis: res,
      filters: DEFAULT_SLT_FILTERS,
      settings: DEFAULT_SLT_SETTINGS,
      selection: DEFAULT_SLT_PPTX_SELECTION,
      anonymise: false
    });
    const zip = await JSZip.loadAsync(buf);
    const slideFiles = Object.keys(zip.files).filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k));
    const notesFiles = Object.keys(zip.files).filter(k => /^ppt\/notesSlides\/notesSlide\d+\.xml$/.test(k));
    expect(notesFiles.length).toBe(slideFiles.length);

    let allNotesXml = '';
    for (const nf of notesFiles) {
      const xml = await zip.file(nf).async('string');
      // Every slide must explain in plain language what the viewer is seeing
      expect(xml).toContain('What you are seeing:');
      allNotesXml += xml;
    }

    // Data-driven narrative elements across slides
    expect(allNotesXml).toContain('June (Y10 Mocks)');
    expect(allNotesXml).toContain('November (Y11 Mocks 1)');
    expect(allNotesXml).toContain('Average Attainment 8');
    expect(allNotesXml).toContain('subtracts their own average grade across all their other subjects');
    expect(allNotesXml).toContain('percentage points');
    expect(allNotesXml).toContain('Persistent Absence');
    // AI commentary must not appear
    expect(allNotesXml).not.toContain('AI-Generated Commentary');
  });

  it('generates a valid multi-page binary PDF directly in the browser respecting orientation, section selection, and privacy', async () => {
    const { rowsA, rowsB } = buildSyntheticCohortMatrices();
    const snapA = parseBroadsheetMatrix(rowsA, 'june.csv', 'A', 'June (Y10 Mocks)', DEFAULT_SLT_SETTINGS);
    const snapB = parseBroadsheetMatrix(rowsB, 'nov.csv', 'B', 'November (Y11 Mocks 1)', DEFAULT_SLT_SETTINGS);
    const res = runSltAnalysis(snapA, snapB, null, DEFAULT_SLT_FILTERS, DEFAULT_SLT_SETTINGS);

    // Full comprehensive portrait report
    const fullDoc = await buildSltPdfDocument({
      analysis: res,
      filters: DEFAULT_SLT_FILTERS,
      settings: DEFAULT_SLT_SETTINGS,
      anonymise: true,
      selection: {
        includeStudentLists: true,
        orientation: 'portrait'
      }
    });
    const fullPages = fullDoc.getNumberOfPages();
    expect(fullPages).toBeGreaterThanOrEqual(10);
    expect(fullDoc.internal.pageSize.getHeight()).toBeGreaterThan(fullDoc.internal.pageSize.getWidth());

    const fullBuf = await buildSltPdfBuffer({
      analysis: res,
      filters: DEFAULT_SLT_FILTERS,
      settings: DEFAULT_SLT_SETTINGS,
      anonymise: true,
      selection: { includeStudentLists: true, orientation: 'portrait' }
    });
    expect(fullBuf.subarray(0, 5).toString('ascii')).toBe('%PDF-');
    expect(fullBuf.length).toBeGreaterThan(8000);

    // Custom minimal landscape report (only Executive Summary + Borderlines)
    const miniDoc = await buildSltPdfDocument({
      analysis: res,
      filters: DEFAULT_SLT_FILTERS,
      settings: DEFAULT_SLT_SETTINGS,
      anonymise: false,
      selection: {
        coverAndContents: false,
        executiveSummary: true,
        subjectAnalysis: false,
        subjectResiduals: false,
        groupGaps: false,
        progressPrior: false,
        studentMovement: false,
        borderlines: true,
        attendance: false,
        tutorGroups: false,
        nextSteps: false,
        dataQuality: false,
        includeCharts: false,
        includeStudentLists: false,
        orientation: 'landscape'
      }
    });
    expect(miniDoc.getNumberOfPages()).toBeLessThan(fullPages);
    expect(miniDoc.internal.pageSize.getWidth()).toBeGreaterThan(miniDoc.internal.pageSize.getHeight());
  });

  it('enforces role-ready route helpers correctly', () => {
    expect(canAccessSection('ALL', 'slt')).toBe(true);
    expect(canAccessSection('ALL', 'hod')).toBe(true);
    expect(canAccessSection('HOD', 'slt')).toBe(false);
    expect(canAccessSection('HOD', 'hod')).toBe(true);
    expect(canAccessSection('SLT', 'slt')).toBe(true);
    expect(parseSectionFromHash('#/slt')).toBe('slt');
    expect(parseSectionFromHash('#/hod')).toBe('hod');
    expect(parseSectionFromHash('')).toBe('hub');
  });
});
