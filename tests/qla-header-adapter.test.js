import { describe, it, expect } from 'vitest';
import {
  findBestStudentHeader,
  adaptQlaSheetForParser,
  adaptQlaWorkbookForParser,
  scoreStudentHeaderText
} from '../src/qlaHeaderAdapter.js';
import { processQlaWorkbookData } from '../src/qlaService.js';

describe('Flexible QLA Student Header Search & Adapter', () => {
  const inventedSnapshot = [
    {
      surname: 'Rivera',
      firstName: 'Carlos',
      nameKey: 'rivera carlos',
      className: '10 Sp1',
      result: '6',
      points: 6,
      sen: 'No SEN',
      disadvantaged: 'No'
    },
    {
      surname: 'Patel',
      firstName: 'Priya',
      nameKey: 'patel priya',
      className: '10 Sp1',
      result: '5',
      points: 5,
      sen: 'SEN Support',
      disadvantaged: 'Yes'
    }
  ];

  it('1. Leaves canonical "Student Name" sheets completely untouched', () => {
    const sheet = {
      name: 'Listening F',
      rows: [
        ['Y10 Assessment'],
        ['', 'Student Name', 'Class', 'Q1 Intro', 'Q2 Details', 'TOTAL MARKS', 'PERCENTAGE'],
        ['', 'Marks per Q', '', 5, 5, 10, ''],
        [1, 'Rivera, Carlos', '10SP1', 4, 5, 9, '90%']
      ]
    };

    const res = adaptQlaSheetForParser(sheet);
    expect(res.adapted).toBe(false);
    expect(res.sheet).toBe(sheet); // Same reference — untouched
    expect(res.detection.isCanonical).toBe(true);
  });

  it('2. Detects and adapts "Pupil Name", "Learner Name", "Candidate Name", and "Full Name" headers', () => {
    const variants = ['Pupil Name', 'Pupil', 'Learner Name', 'Candidate Name', 'Full Name', 'Name (Surname, Forename)'];

    for (const headerLabel of variants) {
      const rows = [
        ['Y10 Mock QLA'],
        ['', headerLabel, 'Class', 'Q1 Free time', 'Q2 Holidays', 'TOTAL MARKS', 'PERCENTAGE'],
        ['', 'Marks per Q', '', 10, 10, 20, ''],
        [1, 'Rivera, Carlos', '10SP1', 8, 9, 17, '85%'],
        [2, 'Patel, Priya', '10SP1', 7, 8, 15, '75%']
      ];

      const result = processQlaWorkbookData(
        [{ name: 'Reading F', rows }],
        'reading.xlsx',
        inventedSnapshot
      );

      expect(result.papers).toHaveLength(1);
      expect(result.papers[0].students).toHaveLength(2);
      expect(result.papers[0].students[0].name).toBe('Rivera, Carlos');
      expect(result.papers[0].students[0].snapshotMatched).toBe(true);
      expect(result.diagnostics.adaptations.length).toBeGreaterThan(0);
    }
  });

  it('3. Prefers the real student "Name" column over decoy headers like "Teacher Name" or "Paper Name"', () => {
    expect(scoreStudentHeaderText('Teacher Name')).toBeLessThan(0);
    expect(scoreStudentHeaderText('Paper Name')).toBeLessThan(0);
    expect(scoreStudentHeaderText('School Name')).toBeLessThan(0);
    expect(scoreStudentHeaderText('Name')).toBeGreaterThan(0);

    const rows = [
      ['Assessment'],
      ['Teacher Name', 'Name', 'Class', 'Q1 Listening', 'TOTAL MARKS'],
      ['', 'Marks per Q', '', 10, 10],
      ['Mr Shaw', 'Rivera, Carlos', '10SP1', 8, 8],
      ['Mr Shaw', 'Patel, Priya', '10SP1', 7, 7]
    ];

    const detection = findBestStudentHeader(rows);
    expect(detection).not.toBeNull();
    expect(detection.nameColIndex).toBe(1);
    expect(detection.originalHeader).toBe('Name');

    const result = processQlaWorkbookData([{ name: 'Listening H', rows }], 'test.xlsx', inventedSnapshot);
    expect(result.papers[0].students).toHaveLength(2);
    expect(result.papers[0].students[0].surname).toBe('Rivera');
  });

  it('4. Detects and combines split "Surname" + "First Name" columns without leaking a name column as a question', () => {
    const rows = [
      ['Writing Assessment'],
      ['Surname', 'First Name', 'Class', 'Q1 Photo', 'Q2 Essay', 'TOTAL MARKS', 'PERCENTAGE'],
      ['Marks per Q', '', '', 8, 12, 20, ''],
      ['Rivera', 'Carlos', '10SP1', 7, 10, 17, '85%'],
      ['Patel', 'Priya', '10SP1', 6, 9, 15, '75%']
    ];

    const detection = findBestStudentHeader(rows);
    expect(detection.mode).toBe('split');
    expect(detection.surnameColIndex).toBe(0);
    expect(detection.firstNameColIndex).toBe(1);

    const result = processQlaWorkbookData([{ name: 'Writing F', rows }], 'writing.xlsx', inventedSnapshot);
    expect(result.papers).toHaveLength(1);
    expect(result.papers[0].questions).toHaveLength(2);
    expect(result.papers[0].questions.map(q => q.qRange)).toEqual(['Q1', 'Q2']);
    expect(result.papers[0].students[0]).toMatchObject({
      name: 'Rivera, Carlos',
      surname: 'Rivera',
      firstName: 'Carlos',
      total: 17,
      snapshotMatched: true
    });
  });

  it('5. Handles reversed split columns ("Forename" before "Last Name") and variant class headers ("Set")', () => {
    const rows = [
      ['Speaking Assessment'],
      ['Forename', 'Last Name', 'Set', 'Q1 Roleplay', 'Q2 Conversation', 'TOTAL MARKS'],
      ['Max marks', '', '', 15, 15, 30],
      ['Carlos', 'Rivera', '10SP1', 12, 13, 25],
      ['Priya', 'Patel', '10SP1', 11, 12, 23]
    ];

    const result = processQlaWorkbookData([{ name: 'Speaking H', rows }], 'speaking.xlsx', inventedSnapshot);
    expect(result.papers).toHaveLength(1);
    expect(result.papers[0].questions).toHaveLength(2);
    expect(result.papers[0].students[0]).toMatchObject({
      name: 'Rivera, Carlos',
      surname: 'Rivera',
      firstName: 'Carlos',
      total: 25,
      snapshotMatched: true
    });
  });

  it('6. Infers an unlabelled or custom-labelled student column using content heuristics', () => {
    const rows = [
      ['Autumn QLA'],
      ['#', 'Y10 Cohort Entry', 'Tutor Group', 'Q1 Vocabulary', 'Q2 Grammar', 'TOTAL MARKS'],
      ['', 'Out of', '', 10, 10, 20],
      [1, 'Rivera, Carlos', '10SP1', 9, 8, 17],
      [2, 'Patel, Priya', '10SP1', 7, 7, 14]
    ];

    const detection = findBestStudentHeader(rows);
    expect(detection).not.toBeNull();
    expect(detection.mode).toBe('inferred');
    expect(detection.nameColIndex).toBe(1);

    const result = processQlaWorkbookData([{ name: 'Reading H', rows }], 'custom.xlsx', inventedSnapshot);
    expect(result.papers).toHaveLength(1);
    expect(result.papers[0].students).toHaveLength(2);
    expect(result.papers[0].students[0].snapshotMatched).toBe(true);
  });

  it('7. Matches "First Surname" (no comma) QLA names to snapshot records via reversed-name fallback', () => {
    const rows = [
      ['Listening Assessment'],
      ['Pupil Name', 'Class', 'Q1', 'TOTAL MARKS'],
      ['Marks per Q', '', 10, 10],
      ['Carlos Rivera', '10SP1', 8, 8],
      ['Priya Patel', '10SP1', 9, 9]
    ];

    const result = processQlaWorkbookData([{ name: 'Listening F', rows }], 'firstlast.xlsx', inventedSnapshot);
    expect(result.papers[0].students).toHaveLength(2);
    expect(result.papers[0].students[0].snapshotMatched).toBe(true);
    expect(result.papers[0].students[0].points).toBe(6);
    expect(result.papers[0].students[1].snapshotMatched).toBe(true);
    expect(result.papers[0].students[1].sen).toBe('SEN Support');
    expect(result.diagnostics.unmatchedCount).toBe(0);
  });

  it('8. Does not falsely adapt non-QLA instruction sheets', () => {
    const guideSheet = {
      name: 'How to fill this in',
      rows: [
        ['What a QLA file needs (Guide)'],
        [''],
        ['1. One sheet per paper.'],
        ['2. A Student Name column.']
      ]
    };

    const { sheets, adaptations } = adaptQlaWorkbookForParser([guideSheet]);
    expect(adaptations).toHaveLength(0);
    expect(sheets[0]).toBe(guideSheet);
  });
});
