import { describe, it, expect } from 'vitest';
import fs from 'fs';
import path from 'path';
import { parseSnapshotSpreadsheet } from '../src/parser.js';
import {
  matchSnapshotStudents,
  computeSnapshotComparison,
  filterComparisonStudents,
  sortComparisonStudents,
  sortComparisonClasses,
  formatDelta
} from '../src/snapshotComparison.js';

function makeSnapshot(title, rows) {
  const matrix = [
    [title],
    [
      'Surname',
      'First name',
      'Admission number',
      'Year group',
      'Sex',
      'Attendance',
      'Disadvantaged',
      'SEN',
      'Attainment level',
      'Class',
      'Result',
      'Points',
      'Estimate',
      'Progress'
    ],
    ...rows
  ];
  const parsed = parseSnapshotSpreadsheet(matrix, `${title}.xlsx`);
  return {
    label: parsed.snapshotName || title,
    fileName: `${title}.xlsx`,
    records: parsed.records
  };
}

describe('Snapshot Comparison Engine', () => {
  const baseline = makeSnapshot('Cycle 1 Mock Snapshot', [
    ['Adams', 'Olivia', 'A101', '10', 'F', '96%', 'No', 'N', 'H', '10/Sp1', '5', '5', '6', '-1'],
    ['Bennett', 'Noah', 'A102', '10', 'M', '92%', 'Yes', 'K', 'M', '10/Sp1', '4', '4', '5', '-1'],
    ['Clarke-Jones', 'Maya', '', '10', 'F', '97%', 'No', 'N', 'H', '10/Sp1', '6', '6', '6', '0'],
    ['Davies', 'Leo', 'A104', '10', 'M', '88%', 'Yes', 'K', 'L', '10/Sp1', 'U', '0', '3', '-3'],
    ['Evans', 'Hannah', 'A105', '10', 'F', '95%', 'No', 'N', 'M', '10/Sp1', '3', '3', '4', '-1'],
    ['Foster', 'Sam', 'A106', '10', 'M', '91%', 'No', 'N', 'M', '10/Sp2', '', '', '5', ''], // Not sat in baseline
    ['Green', 'Chloe', 'A107', '10', 'F', '94%', 'Yes', 'N', 'M', '10/Sp2', '5', '5', '0', '0'], // Missing estimate (0)
    ['Hall', 'Ethan', 'A108', '10', 'M', '90%', 'No', 'N', 'L', '10/Sp2', '2', '2', '3', '-1'] // Baseline only (left)
  ]);

  const current = makeSnapshot('Cycle 2 Mock Snapshot', [
    ['Adams', 'Olivia', 'A101', '10', 'F', '97%', 'No', 'N', 'H', '10/Sp1', '7', '7', '6', '1'], // +2, reached 7+
    ['Bennett', 'Noah', 'A102', '10', 'M', '94%', 'Yes', 'K', 'M', '10/Sp1', '5', '5', '5', '0'], // +1, reached 5+
    ['Clarke Jones', 'Maya', '', '10', 'F', '98%', 'No', 'N', 'H', '10/Sp1', '6', '6', '6', '0'], // 0, matched by nameKey hyphen normalisation
    ['Davies', 'Leo', 'A104', '10', 'M', '89%', 'Yes', 'K', 'L', '10/Sp1', '2', '2', '3', '-1'], // +2 from U(0) -> 2
    ['Evans', 'Hannah', 'A105', '10', 'F', '96%', 'No', 'N', 'M', '10/Sp1', '4', '4', '4', '0'], // +1, reached 4+
    ['Foster', 'Sam', 'A106', '10', 'M', '93%', 'No', 'N', 'M', '10/Sp2', '5', '5', '5', '0'], // Sat current only
    ['Green', 'Chloe', 'A107', '10', 'F', '93%', 'Yes', 'N', 'M', '10/Sp1', '4', '4', '0', '0'], // -1, dropped below 5, moved class 10 Sp2 -> 10 Sp1
    ['Irwin', 'Zara', 'A109', '10', 'F', '98%', 'No', 'N', 'H', '10/Sp2', '8', '8', '7', '1'] // Current only (new joiner)
  ]);

  it('1. Matches pupils by admission number first, then by normalised nameKey (hyphens as spaces)', () => {
    const matchRes = matchSnapshotStudents(baseline.records, current.records);
    expect(matchRes.matchedPairs).toHaveLength(7);
    expect(matchRes.baselineOnly.map(r => r.surname)).toEqual(['Hall']);
    expect(matchRes.currentOnly.map(r => r.surname)).toEqual(['Irwin']);

    const mayaPair = matchRes.matchedPairs.find(p => p.baselineRecord.surname === 'Clarke-Jones');
    expect(mayaPair).toBeDefined();
    expect(mayaPair.matchMethod).toBe('nameKey');

    const oliviaPair = matchRes.matchedPairs.find(p => p.baselineRecord.admissionNumber === 'A101');
    expect(oliviaPair.matchMethod).toBe('admissionNumber');
  });

  it('2. Excludes absent (not sat) pupils from paired grade averages and computes exact matched deltas', () => {
    const comp = computeSnapshotComparison(baseline, current);

    expect(comp.meta.matchedCount).toBe(7);
    expect(comp.meta.bothSatCount).toBe(6); // Foster was Not sat in baseline
    expect(comp.meta.absentOneOrBothCount).toBe(1);
    expect(comp.meta.baselineOnlyCount).toBe(1);
    expect(comp.meta.currentOnlyCount).toBe(1);
    expect(comp.meta.classMovesCount).toBe(1); // Green moved 10 Sp2 -> 10 Sp1

    // Paired points:
    // Baseline: [5, 4, 6, 0, 3, 5] -> sum 23, avg = 3.833 -> 3.8
    // Current:  [7, 5, 6, 2, 4, 4] -> sum 28, avg = 4.667 -> 4.7
    // Delta: 4.7 - 3.8 = +0.9
    expect(comp.cohort.matched.tooFew).toBe(false);
    expect(comp.cohort.matched.baseline.averageGrade).toBe(3.8);
    expect(comp.cohort.matched.current.averageGrade).toBe(4.7);
    expect(comp.cohort.matched.deltas.averageGrade).toBe(0.9);

    // Individual movements: +2, +1, 0, +2, +1, -1 => 4 improved, 1 maintained, 1 declined
    expect(comp.cohort.matched.improvedCount).toBe(4);
    expect(comp.cohort.matched.maintainedCount).toBe(1);
    expect(comp.cohort.matched.declinedCount).toBe(1);
    expect(comp.cohort.matched.pctImproved).toBe(66.7);
  });

  it('3. Tracks threshold crossings (4+, 5+, 7+) and grade change distribution accurately', () => {
    const comp = computeSnapshotComparison(baseline, current);

    expect(comp.cohort.thresholds).toEqual({
      newlyReached4Plus: 1, // Evans: 3 -> 4
      droppedBelow4: 0,
      newlyReached5Plus: 1, // Bennett: 4 -> 5
      droppedBelow5: 1,     // Green: 5 -> 4
      newlyReached7Plus: 1, // Adams: 5 -> 7
      droppedBelow7: 0
    });

    const bucketMap = Object.fromEntries(comp.cohort.changeDistribution.map(b => [b.key, b.count]));
    expect(bucketMap.drop1).toBe(1);
    expect(bucketMap.same).toBe(1);
    expect(bucketMap.gain1).toBe(2);
    expect(bucketMap.gain2).toBe(2);
  });

  it('4. Respects the 5-pupil minimum rule for class and demographic group comparisons', () => {
    const comp = computeSnapshotComparison(baseline, current);

    // Current class 10 Sp1 has 6 matched students who all sat both -> tooFew = false
    const sp1 = comp.classes.find(c => c.className === '10 Sp1');
    expect(sp1).toBeDefined();
    expect(sp1.bothSatCount).toBe(6);
    expect(sp1.tooFew).toBe(false);
    expect(sp1.avgGradeDelta).toBe(0.9);

    // Current class 10 Sp2 has only 1 matched student (Foster, who was absent in baseline) -> bothSatCount 0, tooFew = true
    const sp2 = comp.classes.find(c => c.className === '10 Sp2');
    expect(sp2).toBeDefined();
    expect(sp2.bothSatCount).toBe(0);
    expect(sp2.tooFew).toBe(true);

    // Demographic groups: Disadvantaged has 3 sat both -> tooFew = true
    const disadvCat = comp.groups.find(g => g.category === 'Disadvantage');
    const disadvGroup = disadvCat.groups.find(g => g.name === 'Disadvantaged');
    expect(disadvGroup.bothSatCount).toBe(3);
    expect(disadvGroup.tooFew).toBe(true);
  });

  it('5. Handles missing estimates (0 or blank) by excluding them from progress deltas', () => {
    const comp = computeSnapshotComparison(baseline, current);
    const green = comp.students.find(s => s.surname === 'Green');
    expect(green.baselineProgress).toBeNull();
    expect(green.currentProgress).toBeNull();
    expect(green.progressChange).toBeNull();

    // Progress averages only over the 5 matched students with non-zero estimates
    // Baseline progress: [-1, -1, 0, -3, -1] -> avg -1.20
    // Current progress:  [1, 0, 0, -1, 0]    -> avg 0.00
    expect(comp.cohort.matched.baseline.progressCount).toBe(5);
    expect(comp.cohort.matched.baseline.averageProgress).toBe(-1.2);
    expect(comp.cohort.matched.current.averageProgress).toBe(0);
    expect(comp.cohort.matched.deltas.averageProgress).toBe(1.2);
  });

  it('6. Swapping baseline and current snapshots cleanly inverts all grade deltas and crossings', () => {
    const forward = computeSnapshotComparison(baseline, current);
    const reversed = computeSnapshotComparison(current, baseline);

    expect(reversed.cohort.matched.deltas.averageGrade).toBe(-forward.cohort.matched.deltas.averageGrade);
    expect(reversed.cohort.matched.improvedCount).toBe(forward.cohort.matched.declinedCount);
    expect(reversed.cohort.matched.declinedCount).toBe(forward.cohort.matched.improvedCount);
    expect(reversed.cohort.thresholds.newlyReached5Plus).toBe(forward.cohort.thresholds.droppedBelow5);
    expect(reversed.cohort.thresholds.droppedBelow5).toBe(forward.cohort.thresholds.newlyReached5Plus);
  });

  it('7. Filters and sorts individual student progress and class progress rows accurately', () => {
    const comp = computeSnapshotComparison(baseline, current);

    const improved = filterComparisonStudents(comp.students, { movement: 'improved' });
    expect(improved).toHaveLength(4);

    const crossedUp5 = filterComparisonStudents(comp.students, { movement: 'crossed_5_up' });
    expect(crossedUp5.map(s => s.surname)).toEqual(['Bennett']);

    const movedClass = filterComparisonStudents(comp.students, { movement: 'class_changed' });
    expect(movedClass.map(s => s.surname)).toEqual(['Green']);

    const senOnly = filterComparisonStudents(comp.students, { sen: 'ALL_SEN' });
    expect(senOnly.map(s => s.surname).sort()).toEqual(['Bennett', 'Davies']);

    const sortedByGain = sortComparisonStudents(comp.students, 'gain-desc');
    expect(sortedByGain[0].gradeChange).toBe(2);
    expect(sortedByGain[sortedByGain.length - 1].gradeChange).toBeNull(); // Incomplete at bottom

    const sortedByDrop = sortComparisonStudents(comp.students, 'drop-desc');
    expect(sortedByDrop[0].surname).toBe('Green');
    expect(sortedByDrop[0].gradeChange).toBe(-1);

    const sortedClasses = sortComparisonClasses(comp.classes, 'className', 'asc');
    expect(sortedClasses.map(c => c.className)).toEqual(['10 Sp1', '10 Sp2']);
  });

  it('8. Formats signed deltas consistently', () => {
    expect(formatDelta(0.9, 1)).toBe('+0.9');
    expect(formatDelta(-1.25, 2)).toBe('-1.25');
    expect(formatDelta(0, 1, ' pp')).toBe('0.0 pp');
    expect(formatDelta(null)).toBe('N/A');
  });

  it('9. Includes Snapshot Comparison upload card and analysis section in template.html', () => {
    const templateHtml = fs.readFileSync(path.resolve(__dirname, '../src/template.html'), 'utf-8');
    expect(templateHtml).toContain('id="panel-snapshot-comparison"');
    expect(templateHtml).toContain('id="comparison-file-input"');
    expect(templateHtml).toContain('id="section-snapshot-comparison"');
    expect(templateHtml).toContain('id="btn-swap-comparison-order"');
    expect(templateHtml).toContain('id="snapshot-comparison-class-table"');
    expect(templateHtml).toContain('id="snapshot-comparison-groups-table"');
    expect(templateHtml).toContain('id="snapshot-comparison-students-table"');
  });
});
