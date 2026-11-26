import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import {
  adaptQlaWorkbookForParser,
  extractInlineMaxMarks
} from '../src/qlaHeaderAdapter.js';
import { parseQlaWorkbook } from '../src/qlaParser.js';
import { processQlaWorkbookData } from '../src/qlaService.js';
import {
  parseAttendanceNumeric,
  toggleTableSortState,
  sortStudentDetailRows,
  sortDistanceClassRows,
  sortStudentGroupRows
} from '../src/tableSort.js';

describe('Multi-format QLA auto-adapter (invented test data only)', () => {
  it('adapts stacked vertical per-student QLA blocks, infers marks, extracts topics, skips templates, and matches snapshot classes', () => {
    const verticalRows = [
      ['Name', 'Bramwell, Oliver', '', '', ''],
      ['Questions', 'Question Title', 'Score', '/', 1],
      ['Q1', 'Describe two features of Roman trade', 4, '/', 1],
      ['Q2', 'Explain why the treaty collapsed', 10, '/', 1],
      ['Q3', 'How useful are Sources A and B', 7, '/', 1],
      ['Q4', 'Evaluate the impact of industrial reform', 15, '/', 1],
      ['', '', '', '', ''],
      ['Name', 'Leave Blank', '', '', ''],
      ['Questions', 'Question Title', 'Score', '/', 1],
      ['Q1', 'Describe two features of Roman trade', 0, '/', 1],
      ['Q2', 'Explain why the treaty collapsed', 0, '/', 1],
      ['', '', '', '', ''],
      ['Name', 'Samira Iqbal', '', '', ''],
      ['Questions', 'Question Title', 'Score', '/', 1],
      ['Q1', 'Describe two features of Roman trade', 3, '/', 1],
      ['Q2', 'Explain why the treaty collapsed', 8, '/', 1],
      ['Q3', 'How useful are Sources A and B', 6, '/', 1],
      ['Q4', 'Evaluate the impact of industrial reform', 12, '/', 1],
      ['', '', '', '', ''],
      // Duplicate student block should be deduplicated cleanly
      ['Name', 'Bramwell, Oliver', '', '', ''],
      ['Questions', 'Question Title', 'Score', '/', 1],
      ['Q1', 'Describe two features of Roman trade', 4, '/', 1],
      ['Q2', 'Explain why the treaty collapsed', 10, '/', 1],
      ['Q3', 'How useful are Sources A and B', 7, '/', 1],
      ['Q4', 'Evaluate the impact of industrial reform', 15, '/', 1],
      ['', '', '', '', ''],
      // Unfilled template / formula error blocks should be skipped
      ['Name', '#REF!', '', '', ''],
      ['Questions', 'Question Title', 'Score', '/', 1],
      ['Q1', 'Describe two features of Roman trade', '', '/', 1],
      ['Name', '0', '', '', ''],
      ['Questions', 'Question Title', 'Score', '/', 1],
      ['Q1', 'Describe two features of Roman trade', 0, '/', 1]
    ];

    const rawSheets = [{ name: 'Mock 2 History', rows: verticalRows }];
    const { sheets: adaptedSheets, sheetReports } = adaptQlaWorkbookForParser(rawSheets);

    expect(sheetReports).toHaveLength(1);
    expect(sheetReports[0].formatType).toBe('vertical_student_blocks');

    // Feed through protected parser untouched
    const parsed = parseQlaWorkbook(adaptedSheets, 'mock2-history.csv');
    expect(parsed.papers).toHaveLength(1);
    const paper = parsed.papers[0];
    expect(paper.students).toHaveLength(2);
    expect(paper.questions).toHaveLength(4);

    // Topics extracted from Question Title column
    expect(paper.questions[0].topic).toBe('Describe two features of Roman trade');
    expect(paper.questions[1].topic).toBe('Explain why the treaty collapsed');
    expect(paper.questions[3].topic).toBe('Evaluate the impact of industrial reform');

    // Broken '/ 1' denominators lifted to realistic max marks (at least observed score)
    expect(paper.questions[0].maxMarks).toBeGreaterThanOrEqual(4);
    expect(paper.questions[1].maxMarks).toBeGreaterThanOrEqual(10);
    expect(paper.questions[2].maxMarks).toBeGreaterThanOrEqual(7);
    expect(paper.questions[3].maxMarks).toBeGreaterThanOrEqual(15);

    // Full service matching against Current data snapshot resolves real classes & demographics
    const snapshotRecords = [
      {
        name: 'Bramwell, Oliver',
        surname: 'Bramwell',
        firstName: 'Oliver',
        className: '11H1',
        activeClass: '11H1',
        disadvantaged: 'No',
        sen: 'No SEN',
        gender: 'Male',
        eal: 'No'
      },
      {
        name: 'Iqbal, Samira',
        surname: 'Iqbal',
        firstName: 'Samira',
        className: '11H2',
        activeClass: '11H2',
        disadvantaged: 'Yes',
        sen: 'SEN Support',
        gender: 'Female',
        eal: 'Yes'
      }
    ];

    const matched = processQlaWorkbookData(rawSheets, 'mock2-history.csv', snapshotRecords);
    expect(matched.diagnostics.topicsDetectedCount).toBe(4);
    expect(matched.diagnostics.totalQuestions).toBe(4);
    expect(matched.diagnostics.unmatchedCount).toBe(0);
    expect(matched.diagnostics.detectedFormats).toContain('vertical_student_blocks');

    const oliver = matched.papers[0].students.find(s => s.name.includes('Bramwell'));
    const samira = matched.papers[0].students.find(s => s.name.includes('Iqbal'));
    expect(oliver.className).toBe('11H1');
    expect(samira.className).toBe('11H2');
    expect(samira.disadvantaged).toBe('Yes');
  });

  it('adapts transposed QLA sheets (questions/topics down rows, students across columns)', () => {
    const transposedRows = [
      ['Question', 'Topic', 'Max Marks', 'Alder, Maya', 'Keane, Declan', 'Patel, Dev'],
      ['Q1', 'Cell structure', 4, 4, 3, 2],
      ['Q2', 'Osmosis experiment', 6, 5, 4, 6],
      ['Q3', 'Enzymes and pH', 8, 7, 5, 6]
    ];

    const rawSheets = [{ name: 'Paper 1 Biology', rows: transposedRows }];
    const { sheets: adaptedSheets, sheetReports } = adaptQlaWorkbookForParser(rawSheets);
    expect(sheetReports[0].formatType).toBe('transposed_matrix');

    const parsed = parseQlaWorkbook(adaptedSheets, 'biology-transposed.xlsx');
    expect(parsed.papers).toHaveLength(1);
    expect(parsed.papers[0].students).toHaveLength(3);
    expect(parsed.papers[0].questions).toHaveLength(3);
    expect(parsed.papers[0].questions[0].topic).toBe('Cell structure');
    expect(parsed.papers[0].questions[1].maxMarks).toBe(6);
    expect(parsed.papers[0].questions[2].topic).toBe('Enzymes and pH');
  });

  it('adapts horizontal sheets with multi-row Question + Topic headers, missing Class, and inline max marks', () => {
    const multiRowHorizontal = [
      ['Pupil', '1', '2', '3', 'Total', 'Grade'],
      ['', 'Quadratic graphs (6 marks)', 'Simultaneous equations [8]', 'Probability trees / 4', '', ''],
      ['Nolan, Hannah', 5, 7, 4, 16, '7'],
      ['Osei, Kofi', 4, 5, 3, 12, '5'],
      ['Varga, Elena', 6, 8, 4, 18, '8']
    ];

    const rawSheets = [{ name: 'Maths Paper 2', rows: multiRowHorizontal }];
    const parsed = processQlaWorkbookData(rawSheets, 'maths-paper2.xlsx', [
      { name: 'Nolan, Hannah', surname: 'Nolan', firstName: 'Hannah', className: '11M1', activeClass: '11M1' },
      { name: 'Osei, Kofi', surname: 'Osei', firstName: 'Kofi', className: '11M1', activeClass: '11M1' },
      { name: 'Varga, Elena', surname: 'Varga', firstName: 'Elena', className: '11M2', activeClass: '11M2' }
    ]);

    expect(parsed.papers).toHaveLength(1);
    const qs = parsed.papers[0].questions;
    expect(qs).toHaveLength(3);
    expect(qs[0].topic).toContain('Quadratic graphs');
    expect(qs[0].maxMarks).toBe(6);
    expect(qs[1].topic).toContain('Simultaneous equations');
    expect(qs[1].maxMarks).toBe(8);
    expect(qs[2].topic).toContain('Probability trees');
    expect(qs[2].maxMarks).toBe(4);
    expect(parsed.diagnostics.unmatchedCount).toBe(0);
    expect(parsed.papers[0].students.find(s => s.name.includes('Nolan')).className).toBe('11M1');
  });

  it('extracts inline max marks from common bracketed and slash patterns', () => {
    expect(extractInlineMaxMarks('Cold War crises (12 marks)')).toBe(12);
    expect(extractInlineMaxMarks('Source utility [8]')).toBe(8);
    expect(extractInlineMaxMarks('Q4a / 16')).toBe(16);
    expect(extractInlineMaxMarks('Plain topic without marks')).toBeNull();
  });

  it('throws a clear British-English format-mismatch message when uploaded file is not a readable QLA', () => {
    const badSheets = [
      {
        name: 'Random Notes',
        rows: [
          ['Shopping List', 'Quantity'],
          ['Apples', 'Six'],
          ['Milk', 'Two cartons']
        ]
      }
    ];

    expect(() => processQlaWorkbookData(badSheets, 'notes.csv', [])).toThrow(
      /does not match a readable QLA data format/i
    );
  });
});

describe('Table sorting utilities (Highest <-> Lowest)', () => {
  it('toggles sort direction starting with desc for numeric metrics and asc for text', () => {
    let state = { key: 'gap', dir: 'desc' };
    state = toggleTableSortState(state, 'gap');
    expect(state).toEqual({ key: 'gap', dir: 'asc' });

    state = toggleTableSortState(state, 'points');
    expect(state).toEqual({ key: 'points', dir: 'desc' });

    state = toggleTableSortState(state, 'name');
    expect(state).toEqual({ key: 'name', dir: 'asc' });
  });

  it('sorts Farthest-from-5 student rows highest-to-lowest and lowest-to-highest with nulls last', () => {
    const rows = [
      { surname: 'Chan', firstName: 'Mei', className: '11H2', points: 4.5, estimate: 6.0, gap: 0.5, attendance: '96.5%' },
      { surname: 'Adams', firstName: 'Ben', className: '11H1', points: 2.0, estimate: 5.0, gap: 3.0, attendance: null },
      { surname: 'Zaidi', firstName: 'Tariq', className: '11H1', points: 3.5, estimate: 5.5, gap: 1.5, attendance: '89%' }
    ];

    expect(parseAttendanceNumeric('96.5%')).toBe(96.5);
    expect(parseAttendanceNumeric(null)).toBeNull();

    const byPointsDesc = sortStudentDetailRows(rows, 'points', 'desc');
    expect(byPointsDesc.map(r => r.surname)).toEqual(['Chan', 'Zaidi', 'Adams']);

    const byPointsAsc = sortStudentDetailRows(rows, 'points', 'asc');
    expect(byPointsAsc.map(r => r.surname)).toEqual(['Adams', 'Zaidi', 'Chan']);

    // Null attendance stays at bottom regardless of asc/desc
    const byAttAsc = sortStudentDetailRows(rows, 'attendance', 'asc');
    expect(byAttAsc.map(r => r.surname)).toEqual(['Zaidi', 'Chan', 'Adams']);
  });

  it('sorts distance-by-class rows and student group rows while keeping tooFew groups at bottom on metric sorts', () => {
    const classes = [
      { className: '11H2', satCount: 20, pctAtOrAbove5: 60, below5Count: 8, averageGapBelow5: 1.2 },
      { className: '11H1', satCount: 25, pctAtOrAbove5: 44, below5Count: 14, averageGapBelow5: 1.8 }
    ];
    expect(sortDistanceClassRows(classes, 'averageGapBelow5', 'desc').map(c => c.className)).toEqual(['11H1', '11H2']);
    expect(sortDistanceClassRows(classes, 'pctAtOrAbove5', 'desc').map(c => c.className)).toEqual(['11H2', '11H1']);

    const categories = [
      {
        category: 'Disadvantage',
        groups: [
          { name: 'Disadvantaged', studentsCount: 22, satCount: 22, averageGrade: 4.2, pct5Plus: 45.5, averageProgress: -0.35, gradeGap: -0.8, tooFew: false },
          { name: 'Non-Disadvantaged', studentsCount: 48, satCount: 48, averageGrade: 5.6, pct5Plus: 72.0, averageProgress: 0.25, gradeGap: 0.8, tooFew: false }
        ]
      },
      {
        category: 'SEN',
        groups: [
          { name: 'EHCP', studentsCount: 2, satCount: 2, averageGrade: null, pct5Plus: null, averageProgress: null, gradeGap: null, tooFew: true }
        ]
      }
    ];

    const byAvgGradeDesc = sortStudentGroupRows(categories, 'averageGrade', 'desc');
    expect(byAvgGradeDesc.map(g => g.name)).toEqual(['Non-Disadvantaged', 'Disadvantaged', 'EHCP']);

    const byAvgGradeAsc = sortStudentGroupRows(categories, 'averageGrade', 'asc');
    expect(byAvgGradeAsc.map(g => g.name)).toEqual(['Disadvantaged', 'Non-Disadvantaged', 'EHCP']);

    const byStrongPassDesc = sortStudentGroupRows(categories, 'pct5Plus', 'desc');
    expect(byStrongPassDesc.map(g => g.name)).toEqual(['Non-Disadvantaged', 'Disadvantaged', 'EHCP']);
  });
});

describe('UI clarity hooks for Current vs Older data, hidden new classes, sortable tables, ignored estimates list, and QLA topics', () => {
  const html = fs.readFileSync(path.resolve('src/template.html'), 'utf8');
  const appJs = fs.readFileSync(path.resolve('src/app.js'), 'utf8');

  it('clearly labels Current data vs Older data (Baseline) and hides the unnecessary new classes panel', () => {
    expect(html).toContain('Current data');
    expect(html).toContain('Older data · Baseline (optional)');
    expect(html).toMatch(/id="panel-new-classes"[^>]*style="display:\s*none;?"/);
  });

  it('includes sortable headers on Farthest from grade 5 and Student groups tables', () => {
    expect(html).toContain('id="table-farthest"');
    expect(html).toContain('data-sort-key="points"');
    expect(html).toContain('data-sort-key="averageGrade"');
    expect(html).toContain('data-sort-key="pct5Plus"');
    expect(html).toContain('id="btn-reset-cohort-groups-sort"');
  });

  it('includes prominent QLA topics overview card and clickable ignored-estimates list', () => {
    expect(html).toContain('id="qla-format-summary-banner"');
    expect(html).toContain('id="qla-topics-overview-card"');
    expect(html).toContain('id="qla-topics-overview-table"');
    expect(appJs).toContain('diag-ignored-missing-estimates-details');
  });
});
