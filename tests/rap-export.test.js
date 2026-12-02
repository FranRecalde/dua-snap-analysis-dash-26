import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { Packer } from 'docx';
import { parseSnapshotSpreadsheet } from '../src/parser.js';
import {
  MOCK_SLOTS,
  extractClassSetCode,
  shortRapClassName,
  getDefaultNextAssessment,
  normalizeActionSettings,
  resolveMockSlots,
  computeRapMetrics,
  buildRapData,
  buildRapWordDocument,
  buildRapFileName,
  formatSigned
} from '../src/rapExport.js';

const CSV_HEADER = [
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
  'Result',
  'Points',
  'Estimate',
  'Progress'
];

function makeRow({
  last,
  first,
  adm,
  yg = '11',
  sex = 'F',
  att = '95.0%',
  pp = 'No',
  sen = 'N',
  subject = 'History',
  cls = '11A/Hi1',
  result = '5',
  points = null,
  estimate = 5.0
}) {
  const pts = points !== null ? points : result === 'U' ? 0 : result === '' ? '' : Number(result);
  const prog =
    pts === '' || estimate === 0 || estimate === ''
      ? ''
      : Number((Number(pts) - Number(estimate)).toFixed(2));
  return [
    last,
    first,
    adm,
    yg,
    `${yg}A`,
    sex,
    att,
    pp,
    sen,
    estimate > 0 ? 'M' : 'N',
    estimate > 0 ? '102' : '',
    estimate > 0 ? '4.5' : '',
    estimate > 0 ? 'M' : 'N',
    subject,
    cls,
    result,
    pts,
    estimate,
    prog
  ];
}

function buildInventedHistorySnapshots() {
  // Baseline: Y10 Mocks (10 invented students + 1 who later leaves)
  const baselineMatrix = [
    ['Y10 Mocks - History'],
    CSV_HEADER,
    makeRow({ last: 'Bramwell', first: 'Sienna', adm: 'A101', yg: '10', sex: 'F', att: '96%', pp: 'No', sen: 'N', cls: '10/Hi1 (25/26)', result: '4', estimate: 6.2 }),
    makeRow({ last: 'Keller', first: 'Freya', adm: 'A102', yg: '10', sex: 'F', att: '94%', pp: 'Yes', sen: 'N', cls: '10/Hi1 (25/26)', result: '5', estimate: 5.8 }),
    makeRow({ last: 'Okonkwo', first: 'Toby', adm: 'A103', yg: '10', sex: 'M', att: '86%', pp: 'Yes', sen: 'K', cls: '10/Hi1 (25/26)', result: '4', estimate: 5.5 }),
    makeRow({ last: 'Varga', first: 'Lukas', adm: 'A104', yg: '10', sex: 'M', att: '97%', pp: 'No', sen: 'N', cls: '10/Hi1 (25/26)', result: '6', estimate: 6.0 }),
    makeRow({ last: 'Nolan', first: 'Poppy', adm: 'A105', yg: '10', sex: 'F', att: '92%', pp: 'No', sen: 'N', cls: '10/Hi1 (25/26)', result: '5', estimate: 5.0 }),
    makeRow({ last: 'Mercer', first: 'Callum', adm: 'A106', yg: '10', sex: 'M', att: '76%', pp: 'Yes', sen: 'K', cls: '10/Hi3 (25/26)', result: '3', estimate: 5.4 }),
    makeRow({ last: 'Farooq', first: 'Zainab', adm: 'A107', yg: '10', sex: 'F', att: '74%', pp: 'Yes', sen: 'E', cls: '10/Hi3 (25/26)', result: '3', estimate: 5.1 }),
    makeRow({ last: 'Hargreaves', first: 'Owen', adm: 'A108', yg: '10', sex: 'M', att: '78%', pp: 'No', sen: 'N', cls: '10/Hi3 (25/26)', result: '4', estimate: 5.6 }),
    makeRow({ last: 'Bates', first: 'Chloe', adm: 'A109', yg: '10', sex: 'F', att: '91%', pp: 'No', sen: 'N', cls: '10/Hi3 (25/26)', result: '4', estimate: 0 }),
    makeRow({ last: 'Dixon', first: 'Arjun', adm: 'A110', yg: '10', sex: 'M', att: '95%', pp: 'No', sen: 'N', cls: '10/Hi1 (25/26)', result: '5', estimate: 5.2 }),
    // Student who leaves before Y11 Mock 1
    makeRow({ last: 'Gale', first: 'Hannah', adm: 'A199', yg: '10', sex: 'F', att: '93%', pp: 'No', sen: 'N', cls: '10/Hi1 (25/26)', result: '7', estimate: 6.5 })
  ];

  // Current: Y11 Mock 1 (10 matched + 2 newly joined, including a U grade and an Estimate=0 student)
  const currentMatrix = [
    ['Y11 Mock 1 - History'],
    CSV_HEADER,
    // Grade 4, high estimate 6.2 -> #1 in Table A; Progress -2.2 -> also in Table B ("Both lists")
    makeRow({ last: 'Bramwell', first: 'Sienna', adm: 'A101', yg: '11', sex: 'F', att: '96%', pp: 'No', sen: 'N', cls: '11A/Hi1', result: '4', estimate: 6.2 }),
    // Grade 4, estimate 5.8 -> #2 in Table A
    makeRow({ last: 'Keller', first: 'Freya', adm: 'A102', yg: '11', sex: 'F', att: '94%', pp: 'Yes', sen: 'N', cls: '11A/Hi1', result: '4', estimate: 5.8 }),
    // Grade 4, estimate 5.5, att 86% (< 90% -> Attendance flag) -> #3 in Table A
    makeRow({ last: 'Okonkwo', first: 'Toby', adm: 'A103', yg: '11', sex: 'M', att: '86%', pp: 'Yes', sen: 'K', cls: '11A/Hi1', result: '4', estimate: 5.5 }),
    // Grade 8 (+2 gain from 6 -> named in Q1!)
    makeRow({ last: 'Varga', first: 'Lukas', adm: 'A104', yg: '11', sex: 'M', att: '97%', pp: 'No', sen: 'N', cls: '11A/Hi1', result: '8', estimate: 6.0 }),
    // Grade 6 (stretch to grade 7 in Q5!)
    makeRow({ last: 'Nolan', first: 'Poppy', adm: 'A105', yg: '11', sex: 'F', att: '92%', pp: 'No', sen: 'N', cls: '11A/Hi1', result: '6', estimate: 5.0 }),
    // 11A/Hi3 severely underperforming (U = 0 points, progress -5.4, att 76% < 80%)
    makeRow({ last: 'Mercer', first: 'Callum', adm: 'A106', yg: '11', sex: 'M', att: '76%', pp: 'Yes', sen: 'K', cls: '11A/Hi3', result: 'U', estimate: 5.4 }),
    // 11A/Hi3 (grade 1, progress -4.1, att 74% < 80%)
    makeRow({ last: 'Farooq', first: 'Zainab', adm: 'A107', yg: '11', sex: 'F', att: '74%', pp: 'Yes', sen: 'E', cls: '11A/Hi3', result: '1', estimate: 5.1 }),
    // 11A/Hi3 (grade 2, progress -3.6, att 78% < 80%)
    makeRow({ last: 'Hargreaves', first: 'Owen', adm: 'A108', yg: '11', sex: 'M', att: '78%', pp: 'No', sen: 'N', cls: '11A/Hi3', result: '2', estimate: 5.6 }),
    // Grade 4 with Estimate = 0 -> must go LAST among Grade 4s in Table A, NEVER in Table B!
    makeRow({ last: 'Bates', first: 'Chloe', adm: 'A109', yg: '11', sex: 'F', att: '91%', pp: 'No', sen: 'N', cls: '11A/Hi3', result: '4', estimate: 0 }),
    // Grade 7 (+2 gain from 5 -> named in Q1!)
    makeRow({ last: 'Dixon', first: 'Arjun', adm: 'A110', yg: '11', sex: 'M', att: '95%', pp: 'No', sen: 'N', cls: '11A/Hi1', result: '7', estimate: 5.2 }),
    // Newly joined student 1: Grade 3 with Estimate 5.0 -> appears AFTER Grade 4s (even after Estimate=0 Grade 4) in Table A
    makeRow({ last: 'Pritchard', first: 'Maya', adm: 'A201', yg: '11', sex: 'F', att: '93%', pp: 'No', sen: 'N', cls: '11A/Hi3', result: '3', estimate: 5.0 }),
    // Newly joined student 2: U grade with Estimate = 0 -> U counts as 0 points, NEVER in Table B
    makeRow({ last: 'Quigley', first: 'Sam', adm: 'A202', yg: '11', sex: 'M', att: '88%', pp: 'Yes', sen: 'N', cls: '11A/Hi3', result: 'U', estimate: 0 })
  ];

  const baseline = parseSnapshotSpreadsheet(baselineMatrix, 'Y10_Mocks_History.csv');
  const current = parseSnapshotSpreadsheet(currentMatrix, 'Y11_Mock_1_History.csv');
  return { baseline, current };
}

describe('RAP Word Export calculations, target student sorting, class matching, and suggested actions', () => {
  it('reuses parseSnapshotSpreadsheet, counts U as 0 points, excludes Estimate 0 from Progress, and matches by Admission Number', () => {
    const { baseline, current } = buildInventedHistorySnapshots();
    const rap = buildRapData({
      baselineSnapshot: baseline,
      currentSnapshot: current,
      selectedSubject: 'History',
      ukDateToday: '26 November 2026'
    });

    // Slot detection
    expect(rap.baselineSlot).toBe(MOCK_SLOTS.Y10_MOCK);
    expect(rap.currentSlot).toBe(MOCK_SLOTS.Y11_MOCK_1);
    expect(rap.currentSlotLabel).toBe('Y11 Mock 1');

    // Verify U counted as 0 points in APS:
    // Current points = [4, 4, 4, 8, 6, 0, 1, 2, 4, 7, 3, 0] -> sum = 43, n = 12 -> APS = 3.58
    // 4+ = 7/12 = 58.3%, 5+ = 3/12 = 25.0%, 7+ = 2/12 = 16.7%
    expect(rap.dataSummary.current.satCount).toBe(12);
    expect(rap.dataSummary.current.aps).toBe(3.58);
    expect(rap.dataSummary.current.pct4Plus).toBe(58.3);
    expect(rap.dataSummary.current.pct5Plus).toBe(25.0);
    expect(rap.dataSummary.current.pct7Plus).toBe(16.7);

    // Progress counts only 10 students with Estimate > 0 (excludes A109 and A202)
    expect(rap.dataSummary.current.progressCount).toBe(10);
    // Progress sum = (-2.2)+(-1.8)+(-1.5)+2.0+1.0+(-5.4)+(-4.1)+(-3.6)+1.8+(-2.0) = -15.8 -> -1.58
    expect(rap.dataSummary.current.progress).toBe(-1.58);
    expect(formatSigned(rap.dataSummary.current.progress, 2)).toBe('−1.58');

    // Matched students line: 10 matched, 2 joined (A201, A202), 1 left (A199)
    expect(rap.dataSummary.matchedCount).toBe(10);
    expect(rap.dataSummary.joinedCount).toBe(2);
    expect(rap.dataSummary.leftCount).toBe(1);
    expect(rap.dataSummary.matchedLine).toContain('Matched students only (in both snapshots):');
    expect(rap.dataSummary.matchedLine).toContain('2 students joined and 1 left since the baseline.');
  });

  it('sorts Table A (grade 4 before 3, highest Estimate first, Estimate 0 last, Admission Number tie-breaker) and excludes Estimate 0 from Table B', () => {
    const { baseline, current } = buildInventedHistorySnapshots();
    const rap = buildRapData({
      baselineSnapshot: baseline,
      currentSnapshot: current,
      selectedSubject: 'History',
      ukDateToday: '26 November 2026'
    });

    // Table A order: Grade 4s by Estimate desc (6.2, 5.8, 5.5, then Estimate 0 last), then Grade 3 (5.0)
    expect(rap.tableA.rows.map(r => r.plainName)).toEqual([
      'Sienna Bramwell',
      'Freya Keller',
      'Toby Okonkwo',
      'Chloe Bates',
      'Maya Pritchard'
    ]);
    // Fewer than 10 eligible -> note included
    expect(rap.tableA.note).toMatch(/Only 5 eligible students/i);

    // Attendance < 90% flag on Toby Okonkwo (86%)
    const tobyRow = rap.tableA.rows.find(r => r.plainName === 'Toby Okonkwo');
    expect(tobyRow.attendanceCell).toContain('Attendance');

    // Table B: Estimate 0 students (Chloe Bates, Sam Quigley) MUST NEVER appear
    expect(rap.tableB.rows.some(r => r.plainName === 'Chloe Bates')).toBe(false);
    expect(rap.tableB.rows.some(r => r.plainName === 'Sam Quigley')).toBe(false);
    expect(rap.tableB.rows.every(r => r.estimate !== null && r.estimate > 0)).toBe(true);

    // Table B sorted by Progress most negative first: Callum Mercer (-5.4), Zainab Farooq (-4.1), Owen Hargreaves (-3.6)
    expect(rap.tableB.rows.slice(0, 3).map(r => r.plainName)).toEqual([
      'Callum Mercer',
      'Zainab Farooq',
      'Owen Hargreaves'
    ]);

    // Sienna Bramwell appears in both Table A and Table B -> "Both lists" shown
    const siennaA = rap.tableA.rows.find(r => r.plainName === 'Sienna Bramwell');
    const siennaB = rap.tableB.rows.find(r => r.plainName === 'Sienna Bramwell');
    expect(siennaA.nameCell).toContain('Both lists');
    expect(siennaB.nameCell).toContain('Both lists');
  });

  it('matches classes by set code across years and computes accurate vs baseline APS without empty rows', () => {
    expect(extractClassSetCode('10/Hi1 (25/26)')).toBe('hi1');
    expect(extractClassSetCode('11A/Hi1')).toBe('hi1');
    expect(extractClassSetCode('11A/Hi3')).toBe('hi3');
    expect(extractClassSetCode('10/Hi3 (25/26)')).toBe('hi3');

    const { baseline, current } = buildInventedHistorySnapshots();
    const rap = buildRapData({
      baselineSnapshot: baseline,
      currentSnapshot: current,
      selectedSubject: 'History'
    });

    // Exactly 2 classes present (no empty Group 1..6 rows)
    expect(rap.classRows.map(c => c.className)).toEqual(['11A/Hi1', '11A/Hi3']);

    const hi1 = rap.classRows.find(c => c.className === '11A/Hi1');
    const hi3 = rap.classRows.find(c => c.className === '11A/Hi3');
    expect(hi1.vsBaselineAps).not.toBeNull();
    expect(hi3.vsBaselineAps).not.toBeNull();
    expect(hi1.aps).toBeGreaterThan(hi3.aps);
  });

  it('writes Head of Department action wording following all style rules, no Suggested prefix, no hype words, and no invented initials', () => {
    const { baseline, current } = buildInventedHistorySnapshots();
    const rap = buildRapData({
      baselineSnapshot: baseline,
      currentSnapshot: current,
      selectedSubject: 'History',
      qlaData: null,
      actionSettings: {
        leadInitials: 'HOD',
        otherStaffInitials: 'JRA, ADI',
        startWeek: 3,
        nextAssessment: 'Mock 2'
      }
    });

    const [q1, q2, q3, q4, q5, q6, q7] = rap.suggestedActions;
    const allActionsText = rap.suggestedActions.join('\n');

    // No "Suggested:" label anywhere; no hardcoded "FRC"; bulleted; no banned hype words or "pupils"/"learners"
    expect(allActionsText).not.toContain('Suggested:');
    expect(allActionsText).not.toContain('FRC');
    for (const ans of rap.suggestedActions) {
      expect(ans.startsWith('• ')).toBe(true);
      expect(ans).toContain('Action:');
    }
    const bannedWords = [/\bsignificant\b/i, /\brobust\b/i, /\bimpactful\b/i, /\bcrucial\b/i, /\bleverage\b/i, /\bensure that all\b/i, /\bpupils?\b/i, /\blearners?\b/i, /\bvs\.?\b/i];
    for (const pattern of bannedWords) {
      expect(allActionsText).not.toMatch(pattern);
    }

    // Q1: strongest class, gender & PP gaps with "v" and "percentage points", risers
    expect(q1).toContain('Hi1 is the strongest group');
    expect(q1).toMatch(/v /);
    expect(q1).toContain('percentage points');
    expect(q1).toContain('Lukas Varga');
    expect(q1).toContain('Arjun Dixon');
    expect(q1).toContain('HOD');

    // Q2: QLA absent -> never invents percentages/topics, uses yellow-highlighted [...] gaps
    expect(q2).toContain('No QLA file was loaded');
    expect(q2).toContain('[add QLA %');
    expect(q2).toContain('HOD, JRA, ADI');

    // Q3: flags 11A/Hi3 with APS, 4+, 5+, progress, estimated APS, U count, SEND concentration, SLT drop-in & coaching check-in
    expect(q3).toContain('11A/Hi3:');
    expect(q3).toContain('against an estimated APS of');
    expect(q3).toContain('SLT drop-in to Hi3 first');
    expect(q3).toContain('weekly check-in with the Hi3 class teacher in coaching');

    // Q4: count then confirm, short class lines with 2 d.p. estimates, attendance diagnosis
    expect(q4).toContain('scored two full grades or more below estimate. All are now on their class teacher\'s IP sheet.');
    expect(q4).toContain('Hi3: Callum Mercer (U v 5.40), Zainab Farooq (1 v 5.10), Owen Hargreaves (2 v 5.60)');
    expect(q4).toContain('this is an attendance issue first');

    // Q5: labelled Group A, Group B, Group C + Why these N + Delivered + monitoring verdict
    expect(q5).toContain('Group A: closing the gap to grade 5.');
    expect(q5).toContain('Why these 5:');
    expect(q5).toContain('Delivered: after school, from week 3, twelve weeks.');
    expect(q5).toContain('Group B: furthest below estimate.');
    expect(q5).toContain('led by JRA');
    expect(q5).toContain('Group C: grade 6 to grade 7 stretch.');
    expect(q5).toContain('Poppy Nolan');
    expect(q5).toContain('How I will know the interventions have happened and worked:');
    expect(q5).toContain('The measure is movement on that task, not attendance.');

    // Q6: first-person SLT asks
    expect(q6).toContain('I need pastoral and attendance team support');
    expect(q6).toContain('Please allow for subject specific exam teaching in department meetings');
    expect(q6).toContain('I need clarity on');

    // Q7: Phrase Bank set-placement recommendation using "against"
    expect(q7).toContain('Consider reviewing set placement for 11A/Hi3:');
    expect(q7).toContain('against');
    expect(q7).toContain('11A/Hi1');
  });

  it('never invents staff initials when otherStaffInitials is blank and computes exact Group A projection and high-attendance U diagnosis on an invented 115-student cohort', () => {
    // Invented 115-student cohort matching realistic department scale:
    // 28 students at 5+ (24.3%), 12 students on grade 4 (top 10 in Table A -> converting 10 moves 24.3% to 33.0%),
    // 16 students >= 2 grades below estimate, and 4 U students (3 with attendance >= 89%, 1 with 75%).
    const rows = [];
    let admNum = 1001;
    const addStudent = (opts) => {
      rows.push(
        makeRow({
          last: `Student${admNum}`,
          first: `Test`,
          adm: `H${admNum}`,
          yg: '11',
          ...opts
        })
      );
      admNum++;
    };

    // 28 students at grade 5+ in 11A/Hi1
    for (let i = 0; i < 28; i++) {
      addStudent({ cls: '11A/Hi1', result: i < 8 ? '7' : '5', estimate: 5.2, sex: i % 2 === 0 ? 'F' : 'M', pp: i < 8 ? 'Yes' : 'No', att: '95%' });
    }
    // 12 students on grade 4 in 11A/Hi2 (top 10 go into Table A -> all 10 on grade 4 -> (28+10)/115 = 33.0%)
    for (let i = 0; i < 12; i++) {
      addStudent({ cls: '11A/Hi2', result: '4', estimate: Number((5.6 - i * 0.05).toFixed(2)), sex: i % 2 === 0 ? 'F' : 'M', pp: i < 4 ? 'Yes' : 'No', att: '93%' });
    }
    // 4 students on U in 11A/Hi3: 3 with attendance >= 89% (92%, 91%, 89%) and 1 with 75% (all >= 2 below estimate)
    addStudent({ cls: '11A/Hi3', result: 'U', estimate: 4.5, att: '92%', sen: 'K', pp: 'Yes' });
    addStudent({ cls: '11A/Hi3', result: 'U', estimate: 4.2, att: '91%', sen: 'K', pp: 'Yes' });
    addStudent({ cls: '11A/Hi3', result: 'U', estimate: 3.9, att: '89%', sen: 'E', pp: 'Yes' });
    addStudent({ cls: '11A/Hi3', result: 'U', estimate: 4.1, att: '75%', sen: 'K', pp: 'Yes' });

    // 12 more students scoring 2.0 to 3.0 grades below estimate in 11A/Hi3 (total 16 at <= -2.0)
    for (let i = 0; i < 12; i++) {
      addStudent({ cls: '11A/Hi3', result: '2', estimate: 4.5, att: '91%', sen: i < 4 ? 'K' : 'N', pp: i < 6 ? 'Yes' : 'No' });
    }
    // Remaining 59 students on grade 3 with estimate 3.5 (progress -0.5, not <= -2.0)
    for (let i = 0; i < 59; i++) {
      addStudent({ cls: '11A/Hi2', result: '3', estimate: 3.5, att: '94%', sex: i % 2 === 0 ? 'F' : 'M', pp: i < 20 ? 'Yes' : 'No' });
    }
    expect(rows.length).toBe(115);

    const currSnap = parseSnapshotSpreadsheet([['Y11 Mock 1 - History'], CSV_HEADER, ...rows], 'Y11_Mock_1_History.csv');
    const rap = buildRapData({
      baselineSnapshot: null,
      currentSnapshot: currSnap,
      selectedSubject: 'History',
      actionSettings: {
        leadInitials: 'HOD',
        otherStaffInitials: '', // blank on purpose — must NOT invent initials
        startWeek: 4,
        nextAssessment: 'Mock 2'
      }
    });

    const [, , , q4, q5] = rap.suggestedActions;

    // Exact count-then-confirm and high-attendance U diagnosis
    expect(q4).toContain('16 students scored two full grades or more below estimate. All are now on their class teacher\'s IP sheet.');
    expect(q4).toContain('4 students recorded U. 3 of these have attendance of 89% or above, which does not look like a learning problem. For the low-attendance students this is an attendance issue first.');

    // Exact Group A projection: 28/115 = 24.3% -> (28+10)/115 = 33.0%
    expect(q5).toContain('Converting the 10 on a grade 4 moves 5+ from 24.3% to roughly 33.0%.');
    // Blank otherStaffInitials uses yellow-gap placeholder instead of inventing initials
    expect(q5).toContain('led by [add staff initials]');
    // Start week 4 reflected in Delivered line
    expect(q5).toContain('from week 4, twelve weeks.');
  });

  it('builds a valid A4 portrait .docx matching DESIGN.md (Montserrat, Inter, Forest Green #23451E, Soft Tint #E9EFE9, yellow-highlighted gaps) with blank inactive action sections', async () => {
    const { baseline, current } = buildInventedHistorySnapshots();
    const rap = buildRapData({
      baselineSnapshot: baseline,
      currentSnapshot: current,
      selectedSubject: 'History',
      ukDateToday: '26 November 2026',
      actionSettings: {
        leadInitials: 'HOD',
        otherStaffInitials: 'JRA, ADI',
        startWeek: 3,
        nextAssessment: 'Mock 2'
      }
    });

    const fileName = buildRapFileName(rap.subject, 'Y11 Mock 1', '26 November 2026');
    expect(fileName).toBe('RAP_History_Y11 Mock 1_26 November 2026.docx');

    const doc = buildRapWordDocument(rap);
    const buffer = await Packer.toBuffer(doc);
    expect(Buffer.isBuffer(buffer)).toBe(true);
    expect(buffer.length).toBeGreaterThan(5000);
    // Valid ZIP header ("PK")
    expect(buffer[0]).toBe(0x50);
    expect(buffer[1]).toBe(0x4b);

    // Unpack real word/document.xml from the generated .docx archive
    const zip = await JSZip.loadAsync(buffer);
    const xmlStr = await zip.file('word/document.xml').async('string');

    const idxDataSummary = xmlStr.indexOf('Data Summary');
    const idxTargetStudents = xmlStr.indexOf('Subject Target Students');
    const idxTableA = xmlStr.indexOf('Closest to a grade 5 (currently grade 3 or 4)');
    const idxTableB = xmlStr.indexOf('Furthest below estimate (underperforming)');
    const idxCurrentMockHeading = xmlStr.indexOf('Y11 Mock 1', idxTableB);
    const idxY10Actions = xmlStr.indexOf('Y10 Mock Actions');
    const idxY11M1Actions = xmlStr.indexOf('Y11 Mock 1 Actions');
    const idxY11M2Actions = xmlStr.indexOf('Y11 Mock 2 Actions');

    expect(idxDataSummary).toBeGreaterThan(-1);
    expect(idxTargetStudents).toBeGreaterThan(idxDataSummary);
    expect(idxTableA).toBeGreaterThan(idxTargetStudents);
    expect(idxTableB).toBeGreaterThan(idxTableA);
    expect(idxCurrentMockHeading).toBeGreaterThan(idxTableB);
    expect(idxY10Actions).toBeGreaterThan(idxCurrentMockHeading);
    expect(idxY11M1Actions).toBeGreaterThan(idxY10Actions);
    expect(idxY11M2Actions).toBeGreaterThan(idxY11M1Actions);

    // DESIGN.md style verification: Montserrat headings, Inter body, Forest Green #23451E, Soft Forest Tint #E9EFE9, yellow highlight for [...] gaps, A4 portrait
    expect(xmlStr).toContain('Montserrat');
    expect(xmlStr).toContain('Inter');
    expect(xmlStr).toContain('23451E');
    expect(xmlStr).toContain('E9EFE9');
    expect(xmlStr).toContain('w:highlight w:val="yellow"');
    expect(xmlStr).toContain('11906');
    expect(xmlStr).toContain('16838');
    expect(xmlStr).toContain('Actions for individual students should also be detailed on the Data Analysis workbook.');

    // Action text appears inside Y11 Mock 1 Actions ONLY, NOT Y10 Mock Actions or Y11 Mock 2 Actions
    const y10Slice = xmlStr.slice(idxY10Actions, idxY11M1Actions);
    const y11M1Slice = xmlStr.slice(idxY11M1Actions, idxY11M2Actions);
    const y11M2Slice = xmlStr.slice(idxY11M2Actions);

    expect(xmlStr).not.toContain('Suggested:');
    expect(y10Slice).not.toContain('Action:');
    expect(y11M1Slice).toContain('Action:');
    expect(y11M2Slice).not.toContain('Action:');
  });

  it('resolves mock slots, next assessment defaults, short class names, and exposes all 4 settings hooks in template.html', () => {
    const slots = resolveMockSlots(
      { snapshotName: 'Y11 Mock 1', fileName: 'y11-m1.csv', records: [] },
      { snapshotName: 'Y11 Mock 2', fileName: 'y11-m2.csv', records: [] }
    );
    expect(slots).toEqual({
      baselineSlot: MOCK_SLOTS.Y11_MOCK_1,
      currentSlot: MOCK_SLOTS.Y11_MOCK_2
    });

    expect(getDefaultNextAssessment(MOCK_SLOTS.Y10_MOCK)).toBe('Y11 Mock 1');
    expect(getDefaultNextAssessment(MOCK_SLOTS.Y11_MOCK_1)).toBe('Mock 2');
    expect(getDefaultNextAssessment(MOCK_SLOTS.Y11_MOCK_2)).toBe('GCSE exams');
    expect(shortRapClassName('11A/Hi3')).toBe('Hi3');
    expect(shortRapClassName('10/Hi1 (25/26)')).toBe('Hi1');
    expect(normalizeActionSettings({}, MOCK_SLOTS.Y11_MOCK_1)).toEqual({
      leadInitials: 'HOD',
      otherStaffInitials: '',
      otherStaffList: [],
      startWeek: 3,
      nextAssessment: 'Mock 2'
    });

    const emptyMetrics = computeRapMetrics([]);
    expect(emptyMetrics.aps).toBeNull();

    const html = fs.readFileSync(path.resolve('src/template.html'), 'utf8');
    expect(html).toContain('id="btn-export-rap"');
    expect(html).toContain('Export RAP (Word)');
    expect(html).toContain('id="export-rap-modal"');
    expect(html).toContain('id="rap-opt-subject"');
    expect(html).toContain('id="rap-opt-lead-initials"');
    expect(html).toContain('id="rap-opt-other-staff"');
    expect(html).toContain('id="rap-opt-start-week"');
    expect(html).toContain('id="rap-opt-next-assessment"');
  });
});
