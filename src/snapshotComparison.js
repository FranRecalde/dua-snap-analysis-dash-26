/**
 * Snapshot Comparison Engine
 * Compares two mock snapshots from different points in time (Baseline -> Current)
 * to analyse cohort, class, demographic group, and individual pupil progress.
 *
 * Pure, offline, browser-only module (no DOM, no storage, no network).
 */

import { cleanText, buildNameKey, inferTierFromFields, cleanTier, isTieredGcseSubject } from './parser.js';
import { calculateMetrics, parseAttendance } from './stats.js';

export const MIN_GROUP_SIZE_FOR_COMPARISON = 5;

function round1(val) {
  if (val === null || val === undefined || isNaN(val)) return null;
  return Math.round(val * 10) / 10;
}

function round2(val) {
  if (val === null || val === undefined || isNaN(val)) return null;
  return Math.round(val * 100) / 100;
}

/**
 * Format signed delta values (e.g. "+0.4", "-1.2", "0.0", "+6.5 pp")
 */
export function formatDelta(val, decimals = 1, suffix = '') {
  if (val === null || val === undefined || isNaN(val)) return 'N/A';
  const rounded = decimals === 2 ? round2(val) : round1(val);
  const absFixed = Math.abs(rounded).toFixed(decimals);
  if (rounded > 0) return `+${absFixed}${suffix}`;
  if (rounded < 0) return `-${absFixed}${suffix}`;
  return `0.${'0'.repeat(decimals)}${suffix}`;
}

/**
 * Resolve the effective class name for a record (respects activeGrouping when new classes are loaded).
 */
function resolveClassName(record, activeGrouping = 'current') {
  if (activeGrouping === 'new' && record.newClassName) {
    return record.newClassName;
  }
  return record.className || 'Unassigned';
}

function resolveExplicitRecordTier(record) {
  if (!record) return '';
  const direct = cleanTier(record.tier);
  if (direct) return direct;
  return inferTierFromFields({
    rawTier: record.tier,
    subject: record.subject,
    rawClass: record.rawClass || record.className,
    rawResult: record.displayResult || record.result
  });
}

function lookupQlaTier(record, qlaTierMap) {
  if (!record || !qlaTierMap || qlaTierMap.size === 0) return '';
  const key = record.nameKey || buildNameKey(record.surname, record.firstName);
  if (key && qlaTierMap.has(key)) return qlaTierMap.get(key);
  const reversed = buildNameKey(record.firstName, record.surname);
  if (reversed && qlaTierMap.has(reversed)) return qlaTierMap.get(reversed);
  return '';
}

/**
 * Determine whether a snapshot belongs to a tiered GCSE subject (e.g. Spanish, French, Maths, Science).
 * Never returns true for non-tiered subjects such as History, Geography, or English.
 */
function snapshotIsTieredSubject(records = [], label = '') {
  if (isTieredGcseSubject(label, '')) return true;
  if (!Array.isArray(records) || records.length === 0) return false;
  let tieredCount = 0;
  let checkedCount = 0;
  for (const r of records) {
    if (!r) continue;
    if (r.subject || r.className) {
      checkedCount++;
      if (isTieredGcseSubject(r.subject, r.className)) tieredCount++;
    }
  }
  return checkedCount > 0 && tieredCount / checkedCount >= 0.5;
}

/**
 * Infer class-level GCSE tier ('Higher' | 'Foundation') within a single snapshot of a tiered subject
 * when explicit per-student tier columns are absent:
 * - Grades 6–9 are Higher-only (Foundation caps at Grade 5).
 * - Grades 1–2 are Foundation-only (Higher awards 3–9/4–9 and U).
 * - A class with >=1 Higher-only grade and 0 Foundation-only grades is a Higher set (e.g. 10 Sp1, 11 A Sp1).
 * - A class with >=1 Foundation-only grade and 0 Higher-only grades is a Foundation set (e.g. 10 Sp4/5/6).
 * - In a cohort where Higher grades exist, a class of >=5 sat pupils capped at <=5 with 0 Higher-only grades is Foundation (e.g. 11 A Sp2).
 */
export function buildSnapshotClassTierMap(records = [], snapshotLabel = '') {
  const classTierMap = new Map();
  if (!Array.isArray(records) || records.length === 0) return classTierMap;
  if (!snapshotIsTieredSubject(records, snapshotLabel)) return classTierMap;

  const byClass = new Map();
  let snapshotHasHigherGrades = false;

  for (const r of records) {
    if (!r) continue;
    const cls = r.className || 'Unassigned';
    if (!byClass.has(cls)) {
      byClass.set(cls, {
        satCount: 0,
        higherOnlyCount: 0,
        foundationOnlyCount: 0,
        explicitHigher: 0,
        explicitFoundation: 0,
        maxPoints: null
      });
    }
    const stats = byClass.get(cls);
    const explicit = resolveExplicitRecordTier(r);
    if (explicit === 'Higher') stats.explicitHigher++;
    if (explicit === 'Foundation') stats.explicitFoundation++;

    if (isSatRecord(r)) {
      stats.satCount++;
      if (stats.maxPoints === null || r.points > stats.maxPoints) {
        stats.maxPoints = r.points;
      }
      if (r.points >= 6) {
        stats.higherOnlyCount++;
        snapshotHasHigherGrades = true;
      } else if (r.points === 1 || r.points === 2) {
        stats.foundationOnlyCount++;
      }
    }
  }

  for (const [cls, stats] of byClass.entries()) {
    const higherSignal = stats.higherOnlyCount + stats.explicitHigher;
    const foundationSignal = stats.foundationOnlyCount + stats.explicitFoundation;

    if (higherSignal > 0 && foundationSignal === 0) {
      classTierMap.set(cls, 'Higher');
    } else if (foundationSignal > 0 && higherSignal === 0) {
      classTierMap.set(cls, 'Foundation');
    } else if (
      higherSignal === 0 &&
      snapshotHasHigherGrades &&
      stats.satCount >= 5 &&
      stats.maxPoints !== null &&
      stats.maxPoints <= 5
    ) {
      classTierMap.set(cls, 'Foundation');
    }
  }

  return classTierMap;
}

function resolveRecordTier(record, { qlaTierMap = null, classTierMap = null, isTieredSubject = false } = {}) {
  if (!record) return '';
  // 1. Explicit tier column or Subject/Class/Result/Qualification marker
  const explicit = resolveExplicitRecordTier(record);
  if (explicit) return explicit;

  // 2. QLA paper tier (exact per-student tier when QLA is loaded)
  const fromQla = lookupQlaTier(record, qlaTierMap);
  if (fromQla) return fromQla;

  // 3. Mathematical GCSE tier certainty for tiered subjects (grades 6–9 = Higher, grades 1–2 = Foundation)
  if (isTieredSubject && isSatRecord(record)) {
    if (record.points >= 6) return 'Higher';
    if (record.points === 1 || record.points === 2) return 'Foundation';
  }

  // 4. Class-level tier profile for tiered GCSE subjects (e.g. U/3/4/5 in Higher set 10 Sp1 vs Foundation set 11 A Sp2)
  if (isTieredSubject && classTierMap && classTierMap.size > 0) {
    const cls = record.className || 'Unassigned';
    if (classTierMap.has(cls)) return classTierMap.get(cls);
  }

  return '';
}

/**
 * Build a Map<nameKey, 'Foundation' | 'Higher'> from loaded QLA papers so comparison can detect current tiers.
 * Prefers rows where the student was present (or scored marks) over absent rows.
 */
export function buildQlaTierMap(qlaPapers = []) {
  const presentMap = new Map();
  const fallbackMap = new Map();
  if (!Array.isArray(qlaPapers)) return presentMap;

  for (const paper of qlaPapers) {
    const tier = cleanTier(paper?.tier);
    if (!tier || !Array.isArray(paper?.students)) continue;
    for (const st of paper.students) {
      const key = st.nameKey || buildNameKey(st.surname, st.firstName);
      if (!key) continue;
      const isPresent = st.status === 'present' || (typeof st.total === 'number' && st.total > 0);
      if (isPresent) {
        if (!presentMap.has(key)) presentMap.set(key, tier);
      } else if (!fallbackMap.has(key)) {
        fallbackMap.set(key, tier);
      }
    }
  }

  for (const [key, tier] of fallbackMap.entries()) {
    if (!presentMap.has(key)) {
      presentMap.set(key, tier);
    }
  }
  return presentMap;
}

/**
 * Match pupils between Baseline and Current snapshots:
 * Pass 1: Admission number when BOTH snapshots have a non-empty admission number.
 * Pass 2: Name key (lowercase surname + first name, trimmed, hyphens as spaces).
 */
export function matchSnapshotStudents(baselineRecords = [], currentRecords = []) {
  const matchedPairs = [];
  const matchedBaseIndices = new Set();
  const matchedCurrIndices = new Set();

  // Pass 1: Admission number match
  for (let ci = 0; ci < currentRecords.length; ci++) {
    const cr = currentRecords[ci];
    const cAdm = cleanText(cr.admissionNumber);
    if (!cAdm) continue;

    for (let bi = 0; bi < baselineRecords.length; bi++) {
      if (matchedBaseIndices.has(bi)) continue;
      const br = baselineRecords[bi];
      const bAdm = cleanText(br.admissionNumber);
      if (!bAdm) continue;

      if (cAdm === bAdm) {
        matchedBaseIndices.add(bi);
        matchedCurrIndices.add(ci);
        matchedPairs.push({
          baselineRecord: br,
          currentRecord: cr,
          matchMethod: 'admissionNumber'
        });
        break;
      }
    }
  }

  // Pass 2: Name key match
  for (let ci = 0; ci < currentRecords.length; ci++) {
    if (matchedCurrIndices.has(ci)) continue;
    const cr = currentRecords[ci];
    const cKey = cr.nameKey || buildNameKey(cr.surname, cr.firstName);
    if (!cKey) continue;

    for (let bi = 0; bi < baselineRecords.length; bi++) {
      if (matchedBaseIndices.has(bi)) continue;
      const br = baselineRecords[bi];
      const bKey = br.nameKey || buildNameKey(br.surname, br.firstName);
      if (bKey && cKey === bKey) {
        matchedBaseIndices.add(bi);
        matchedCurrIndices.add(ci);
        matchedPairs.push({
          baselineRecord: br,
          currentRecord: cr,
          matchMethod: 'nameKey'
        });
        break;
      }
    }
  }

  const baselineOnly = baselineRecords.filter((_, idx) => !matchedBaseIndices.has(idx));
  const currentOnly = currentRecords.filter((_, idx) => !matchedCurrIndices.has(idx));

  return {
    matchedPairs,
    baselineOnly,
    currentOnly
  };
}

function isSatRecord(r) {
  return Boolean(r && !r.isNotSat && r.points !== null && r.points !== undefined && !isNaN(r.points));
}

function calculateMetricDeltas(baseMetrics, currMetrics) {
  const avgGradeDelta =
    baseMetrics.averageGrade !== null && currMetrics.averageGrade !== null
      ? round1(currMetrics.averageGrade - baseMetrics.averageGrade)
      : null;

  const pct5PlusDelta =
    baseMetrics.satCount > 0 && currMetrics.satCount > 0
      ? round1(currMetrics.pct5Plus - baseMetrics.pct5Plus)
      : null;

  const pct4PlusDelta =
    baseMetrics.satCount > 0 && currMetrics.satCount > 0
      ? round1(currMetrics.pct4Plus - baseMetrics.pct4Plus)
      : null;

  const pct7PlusDelta =
    baseMetrics.satCount > 0 && currMetrics.satCount > 0
      ? round1(currMetrics.pct7Plus - baseMetrics.pct7Plus)
      : null;

  const uCountDelta = currMetrics.uCount - baseMetrics.uCount;

  const avgProgressDelta =
    baseMetrics.averageProgress !== null && currMetrics.averageProgress !== null
      ? round2(currMetrics.averageProgress - baseMetrics.averageProgress)
      : null;

  const avgAttendanceDelta =
    baseMetrics.averageAttendance !== null && currMetrics.averageAttendance !== null
      ? round1(currMetrics.averageAttendance - baseMetrics.averageAttendance)
      : null;

  return {
    averageGrade: avgGradeDelta,
    pct5Plus: pct5PlusDelta,
    pct4Plus: pct4PlusDelta,
    pct7Plus: pct7PlusDelta,
    uCount: uCountDelta,
    averageProgress: avgProgressDelta,
    averageAttendance: avgAttendanceDelta
  };
}

function summariseMatchedStudentList(studentEntries) {
  const matchedCount = studentEntries.length;
  const bothSat = studentEntries.filter(s => s.bothSat);
  const bothSatCount = bothSat.length;
  const tooFew = bothSatCount < MIN_GROUP_SIZE_FOR_COMPARISON;

  const baselineRecords = bothSat.map(s => s.baselineRecord);
  const currentRecords = bothSat.map(s => s.currentRecord);

  const baselineMetrics = calculateMetrics(baselineRecords);
  const currentMetrics = calculateMetrics(currentRecords);
  const deltas = calculateMetricDeltas(baselineMetrics, currentMetrics);

  let improvedCount = 0;
  let maintainedCount = 0;
  let declinedCount = 0;
  let sumGradeChange = 0;

  for (const s of bothSat) {
    sumGradeChange += s.gradeChange;
    if (s.gradeChange > 0) improvedCount++;
    else if (s.gradeChange < 0) declinedCount++;
    else maintainedCount++;
  }

  const meanIndividualGradeChange =
    bothSatCount > 0 ? round2(sumGradeChange / bothSatCount) : null;

  const pctImproved = bothSatCount > 0 ? round1((improvedCount / bothSatCount) * 100) : 0;
  const pctMaintained = bothSatCount > 0 ? round1((maintainedCount / bothSatCount) * 100) : 0;
  const pctDeclined = bothSatCount > 0 ? round1((declinedCount / bothSatCount) * 100) : 0;

  return {
    matchedCount,
    bothSatCount,
    tooFew,
    baseline: baselineMetrics,
    current: currentMetrics,
    deltas,
    meanIndividualGradeChange,
    improvedCount,
    maintainedCount,
    declinedCount,
    pctImproved,
    pctMaintained,
    pctDeclined
  };
}

/**
 * Full comparison between Baseline snapshot (earlier) and Current snapshot (later).
 *
 * @param {{ label: string, fileName: string, records: Array<Object> }} baselineSnapshot
 * @param {{ label: string, fileName: string, records: Array<Object> }} currentSnapshot
 * @param {{ activeGrouping?: 'current' | 'new' }} [options]
 */
export function computeSnapshotComparison(baselineSnapshot, currentSnapshot, options = {}) {
  const activeGrouping = options.activeGrouping || 'current';
  const currentQlaTiers = options.currentQlaTiers instanceof Map
    ? options.currentQlaTiers
    : Array.isArray(options.qlaPapers)
      ? buildQlaTierMap(options.qlaPapers)
      : null;
  const baselineRecords = Array.isArray(baselineSnapshot?.records) ? baselineSnapshot.records : [];
  const currentRecords = Array.isArray(currentSnapshot?.records) ? currentSnapshot.records : [];

  const { matchedPairs, baselineOnly, currentOnly } = matchSnapshotStudents(
    baselineRecords,
    currentRecords
  );

  const baselineIsTiered = snapshotIsTieredSubject(
    baselineRecords,
    baselineSnapshot?.label || baselineSnapshot?.fileName || ''
  );
  const currentIsTiered = snapshotIsTieredSubject(
    currentRecords,
    currentSnapshot?.label || currentSnapshot?.fileName || ''
  );
  const baselineClassTierMap = buildSnapshotClassTierMap(
    baselineRecords,
    baselineSnapshot?.label || baselineSnapshot?.fileName || ''
  );
  const currentClassTierMap = buildSnapshotClassTierMap(
    currentRecords,
    currentSnapshot?.label || currentSnapshot?.fileName || ''
  );

  // Build individual student comparison objects
  const students = matchedPairs.map(({ baselineRecord, currentRecord, matchMethod }) => {
    const baseSat = isSatRecord(baselineRecord);
    const currSat = isSatRecord(currentRecord);
    const bothSat = baseSat && currSat;

    const gradeChange = bothSat
      ? round1(currentRecord.points - baselineRecord.points)
      : null;

    const hasBothProgress =
      baselineRecord.estimate !== null &&
      baselineRecord.progress !== null &&
      !isNaN(baselineRecord.progress) &&
      currentRecord.estimate !== null &&
      currentRecord.progress !== null &&
      !isNaN(currentRecord.progress);

    const progressChange = hasBothProgress
      ? round2(currentRecord.progress - baselineRecord.progress)
      : null;

    const baseAtt = parseAttendance(baselineRecord.attendance);
    const currAtt = parseAttendance(currentRecord.attendance);
    const attendanceChange =
      baseAtt !== null && currAtt !== null ? round1(currAtt - baseAtt) : null;

    let movementDirection = 'incomplete';
    if (bothSat) {
      if (gradeChange > 0) movementDirection = 'improved';
      else if (gradeChange < 0) movementDirection = 'declined';
      else movementDirection = 'maintained';
    }

    const crossedGrade4 = !bothSat
      ? null
      : baselineRecord.points < 4 && currentRecord.points >= 4
        ? 'up'
        : baselineRecord.points >= 4 && currentRecord.points < 4
          ? 'down'
          : null;

    const crossedGrade5 = !bothSat
      ? null
      : baselineRecord.points < 5 && currentRecord.points >= 5
        ? 'up'
        : baselineRecord.points >= 5 && currentRecord.points < 5
          ? 'down'
          : null;

    const crossedGrade7 = !bothSat
      ? null
      : baselineRecord.points < 7 && currentRecord.points >= 7
        ? 'up'
        : baselineRecord.points >= 7 && currentRecord.points < 7
          ? 'down'
          : null;

    const baselineClass = baselineRecord.className || 'Unassigned';
    const currentClass = resolveClassName(currentRecord, activeGrouping);

    let baselineTier = resolveRecordTier(baselineRecord, {
      classTierMap: baselineClassTierMap,
      isTieredSubject: baselineIsTiered
    });
    let currentTier = resolveRecordTier(currentRecord, {
      qlaTierMap: currentQlaTiers,
      classTierMap: currentClassTierMap,
      isTieredSubject: currentIsTiered
    });
    // In GCSE tiered exams, grades 6-9 are Higher-only (Foundation caps at grade 5)
    if (baselineTier === 'Foundation' && !currentTier && currSat && currentRecord.points >= 6) {
      currentTier = 'Higher';
    } else if (currentTier === 'Foundation' && !baselineTier && baseSat && baselineRecord.points >= 6) {
      baselineTier = 'Higher';
    }

    const tierChanged = Boolean(baselineTier && currentTier && baselineTier !== currentTier);
    const tierChangeDirection = !tierChanged
      ? null
      : baselineTier === 'Foundation' && currentTier === 'Higher'
        ? 'up'
        : 'down';
    const tierChangeLabel = tierChanged ? `${baselineTier} → ${currentTier}` : '';

    return {
      studentKey: currentRecord.studentKey || baselineRecord.studentKey,
      nameKey: currentRecord.nameKey || baselineRecord.nameKey,
      surname: currentRecord.surname || baselineRecord.surname,
      firstName: currentRecord.firstName || baselineRecord.firstName,
      admissionNumber: currentRecord.admissionNumber || baselineRecord.admissionNumber,
      sen: currentRecord.sen || baselineRecord.sen || 'No SEN',
      disadvantaged: currentRecord.disadvantaged || baselineRecord.disadvantaged || 'No',
      sex: currentRecord.sex || baselineRecord.sex || '',
      eal: currentRecord.eal ?? baselineRecord.eal ?? null,
      attainmentLevel: currentRecord.attainmentLevel || baselineRecord.attainmentLevel || 'No KS2 data',
      attendance: currentRecord.attendance || baselineRecord.attendance || '',
      baselineClass,
      currentClass,
      className: currentClass,
      classChanged: baselineClass !== currentClass,
      baselineTier,
      currentTier,
      tierChanged,
      tierChangeDirection,
      tierChangeLabel,
      baselineResult: baselineRecord.displayResult || baselineRecord.result || 'Not sat',
      currentResult: currentRecord.displayResult || currentRecord.result || 'Not sat',
      baselinePoints: baseSat ? baselineRecord.points : null,
      currentPoints: currSat ? currentRecord.points : null,
      baselineEstimate: baselineRecord.estimate,
      currentEstimate: currentRecord.estimate,
      baselineProgress: baselineRecord.progress,
      currentProgress: currentRecord.progress,
      gradeChange,
      progressChange,
      attendanceChange,
      baseSat,
      currSat,
      bothSat,
      movementDirection,
      crossedGrade4,
      crossedGrade5,
      crossedGrade7,
      matchMethod,
      baselineRecord,
      currentRecord
    };
  });

  // Overall cohort metrics (all pupils in each snapshot)
  const allBaselineMetrics = calculateMetrics(baselineRecords);
  const allCurrentMetrics = calculateMetrics(currentRecords);
  const allCohortDeltas = calculateMetricDeltas(allBaselineMetrics, allCurrentMetrics);

  // Matched cohort metrics (apples-to-apples over pupils who sat both)
  const matchedSummary = summariseMatchedStudentList(students);

  // Threshold crossings
  const thresholds = {
    newlyReached4Plus: students.filter(s => s.crossedGrade4 === 'up').length,
    droppedBelow4: students.filter(s => s.crossedGrade4 === 'down').length,
    newlyReached5Plus: students.filter(s => s.crossedGrade5 === 'up').length,
    droppedBelow5: students.filter(s => s.crossedGrade5 === 'down').length,
    newlyReached7Plus: students.filter(s => s.crossedGrade7 === 'up').length,
    droppedBelow7: students.filter(s => s.crossedGrade7 === 'down').length
  };

  // Grade change distribution histogram
  const bucketDefs = [
    { key: 'drop3plus', label: '-3 or more', tone: 'decline', test: d => d <= -3 },
    { key: 'drop2', label: '-2 grades', tone: 'decline', test: d => d > -3 && d <= -1.5 },
    { key: 'drop1', label: '-1 grade', tone: 'decline-mild', test: d => d > -1.5 && d < 0 },
    { key: 'same', label: '0 (Same)', tone: 'neutral', test: d => d === 0 },
    { key: 'gain1', label: '+1 grade', tone: 'improve-mild', test: d => d > 0 && d < 1.5 },
    { key: 'gain2', label: '+2 grades', tone: 'improve', test: d => d >= 1.5 && d < 2.5 },
    { key: 'gain3plus', label: '+3 or more', tone: 'improve-strong', test: d => d >= 2.5 }
  ];

  const bothSatStudents = students.filter(s => s.bothSat);
  const changeDistribution = bucketDefs.map(b => {
    const count = bothSatStudents.filter(s => b.test(s.gradeChange)).length;
    const pct = bothSatStudents.length > 0 ? round1((count / bothSatStudents.length) * 100) : 0;
    return {
      key: b.key,
      label: b.label,
      tone: b.tone,
      count,
      pct
    };
  });

  // Class-by-class progress breakdown (grouped by Current class)
  const classMap = new Map();
  for (const s of students) {
    const cls = s.currentClass || 'Unassigned';
    if (!classMap.has(cls)) classMap.set(cls, []);
    classMap.get(cls).push(s);
  }

  const classes = Array.from(classMap.entries())
    .sort(([a], [b]) => a.localeCompare(b, undefined, { numeric: true }))
    .map(([className, classStudents]) => {
      const summary = summariseMatchedStudentList(classStudents);
      return {
        className,
        matchedCount: summary.matchedCount,
        bothSatCount: summary.bothSatCount,
        tooFew: summary.tooFew,
        baselineAvgGrade: summary.baseline.averageGrade,
        currentAvgGrade: summary.current.averageGrade,
        avgGradeDelta: summary.deltas.averageGrade,
        meanIndividualGradeChange: summary.meanIndividualGradeChange,
        baselinePct5Plus: summary.baseline.pct5Plus,
        currentPct5Plus: summary.current.pct5Plus,
        pct5PlusDelta: summary.deltas.pct5Plus,
        baselinePct4Plus: summary.baseline.pct4Plus,
        currentPct4Plus: summary.current.pct4Plus,
        pct4PlusDelta: summary.deltas.pct4Plus,
        baselineAvgProgress: summary.baseline.averageProgress,
        currentAvgProgress: summary.current.averageProgress,
        avgProgressDelta: summary.deltas.averageProgress,
        improvedCount: summary.improvedCount,
        maintainedCount: summary.maintainedCount,
        declinedCount: summary.declinedCount,
        pctImproved: summary.pctImproved,
        pctDeclined: summary.pctDeclined
      };
    });

  // Demographic group progress breakdown
  const hasEHCP = students.some(s => s.sen === 'EHCP');
  const includeEAL = students.some(s => s.eal !== null && s.eal !== undefined);

  const groupCategories = [
    {
      category: 'SEN Status',
      groups: [
        { name: 'SEN Support', filter: s => s.sen === 'SEN Support' },
        { name: 'No SEN', filter: s => s.sen === 'No SEN' },
        ...(hasEHCP ? [{ name: 'EHCP', filter: s => s.sen === 'EHCP' }] : [])
      ]
    },
    ...(includeEAL
      ? [
          {
            category: 'EAL',
            groups: [
              { name: 'EAL', filter: s => s.eal === 'Yes' },
              { name: 'Not EAL', filter: s => s.eal === 'No' || !s.eal }
            ]
          }
        ]
      : []),
    {
      category: 'Disadvantage',
      groups: [
        { name: 'Disadvantaged', filter: s => s.disadvantaged === 'Yes' },
        { name: 'Not disadvantaged', filter: s => s.disadvantaged === 'No' }
      ]
    },
    {
      category: 'Gender',
      groups: [
        {
          name: 'Female',
          filter: s => {
            const v = (s.sex || '').trim().toLowerCase();
            return v === 'female' || v === 'f';
          }
        },
        {
          name: 'Male',
          filter: s => {
            const v = (s.sex || '').trim().toLowerCase();
            return v === 'male' || v === 'm';
          }
        }
      ]
    },
    {
      category: 'Prior Attainment',
      groups: [
        { name: 'High', filter: s => s.attainmentLevel === 'High' },
        { name: 'Middle', filter: s => s.attainmentLevel === 'Middle' },
        { name: 'Low', filter: s => s.attainmentLevel === 'Low' },
        { name: 'No KS2 data', filter: s => s.attainmentLevel === 'No KS2 data' || !s.attainmentLevel }
      ]
    },
    {
      category: 'Attendance Band',
      groups: [
        {
          name: 'Below 90%',
          filter: s => {
            const a = parseAttendance(s.attendance);
            return a !== null && a < 90;
          }
        },
        {
          name: '90 to 95%',
          filter: s => {
            const a = parseAttendance(s.attendance);
            return a !== null && a >= 90 && a < 95;
          }
        },
        {
          name: '95% and above',
          filter: s => {
            const a = parseAttendance(s.attendance);
            return a !== null && a >= 95;
          }
        }
      ]
    }
  ];

  const groups = groupCategories.map(cat => ({
    category: cat.category,
    groups: cat.groups.map(grp => {
      const grpStudents = students.filter(grp.filter);
      const summary = summariseMatchedStudentList(grpStudents);
      return {
        name: grp.name,
        matchedCount: summary.matchedCount,
        bothSatCount: summary.bothSatCount,
        tooFew: summary.tooFew,
        baselineAvgGrade: summary.baseline.averageGrade,
        currentAvgGrade: summary.current.averageGrade,
        avgGradeDelta: summary.deltas.averageGrade,
        baselinePct5Plus: summary.baseline.pct5Plus,
        currentPct5Plus: summary.current.pct5Plus,
        pct5PlusDelta: summary.deltas.pct5Plus,
        baselineAvgProgress: summary.baseline.averageProgress,
        currentAvgProgress: summary.current.averageProgress,
        avgProgressDelta: summary.deltas.averageProgress,
        improvedCount: summary.improvedCount,
        maintainedCount: summary.maintainedCount,
        declinedCount: summary.declinedCount,
        pctImproved: summary.pctImproved
      };
    })
  }));

  return {
    meta: {
      baselineLabel: baselineSnapshot?.label || baselineSnapshot?.fileName || 'Baseline Snapshot',
      baselineFileName: baselineSnapshot?.fileName || '',
      currentLabel: currentSnapshot?.label || currentSnapshot?.fileName || 'Current Snapshot',
      currentFileName: currentSnapshot?.fileName || '',
      baselineTotal: baselineRecords.length,
      currentTotal: currentRecords.length,
      matchedCount: students.length,
      bothSatCount: bothSatStudents.length,
      absentOneOrBothCount: students.length - bothSatStudents.length,
      baselineOnlyCount: baselineOnly.length,
      currentOnlyCount: currentOnly.length,
      classMovesCount: students.filter(s => s.classChanged).length,
      tierChangesCount: students.filter(s => s.tierChanged).length,
      tierChangedImprovedCount: students.filter(s => s.tierChanged && s.movementDirection === 'improved').length
    },
    cohort: {
      all: {
        baseline: allBaselineMetrics,
        current: allCurrentMetrics,
        deltas: allCohortDeltas
      },
      matched: matchedSummary,
      thresholds,
      changeDistribution
    },
    classes,
    groups,
    students,
    baselineOnly,
    currentOnly
  };
}

/**
 * Filter matched student progress entries
 */
export function filterComparisonStudents(students = [], filters = {}) {
  const { className = 'ALL', movement = 'ALL', sen = 'ALL', disadvantaged = 'ALL' } = filters;

  return students.filter(s => {
    if (className && className !== 'ALL') {
      if ((s.currentClass || '').toLowerCase() !== String(className).toLowerCase()) return false;
    }

    if (movement && movement !== 'ALL') {
      if (movement === 'improved' && s.movementDirection !== 'improved') return false;
      if (movement === 'maintained' && s.movementDirection !== 'maintained') return false;
      if (movement === 'declined' && s.movementDirection !== 'declined') return false;
      if (movement === 'incomplete' && s.movementDirection !== 'incomplete') return false;
      if (movement === 'crossed_5_up' && s.crossedGrade5 !== 'up') return false;
      if (movement === 'crossed_5_down' && s.crossedGrade5 !== 'down') return false;
      if (movement === 'class_changed' && !s.classChanged) return false;
      if (movement === 'tier_changed' && !s.tierChanged) return false;
      if (movement === 'tier_changed_improved' && !(s.tierChanged && s.movementDirection === 'improved')) return false;
    }

    if (sen && sen !== 'ALL') {
      const sTarget = String(sen).trim().toLowerCase();
      const rSen = String(s.sen || 'no sen').trim().toLowerCase();
      if (sTarget === 'all_sen' || sTarget === 'all sen') {
        if (rSen === 'no sen' || rSen === '') return false;
      } else if (rSen !== sTarget) {
        return false;
      }
    }

    if (disadvantaged && disadvantaged !== 'ALL') {
      const dTarget = String(disadvantaged).trim().toLowerCase();
      const rDis = String(s.disadvantaged || 'no').trim().toLowerCase();
      if (dTarget === 'yes' && rDis !== 'yes') return false;
      if (dTarget === 'no' && rDis !== 'no') return false;
    }

    return true;
  });
}

/**
 * Sort matched student progress entries
 */
export function sortComparisonStudents(students = [], sortBy = 'gain-desc') {
  const copy = [...students];

  copy.sort((a, b) => {
    if (sortBy === 'gain-desc') {
      if (a.gradeChange === null && b.gradeChange !== null) return 1;
      if (b.gradeChange === null && a.gradeChange !== null) return -1;
      if (a.gradeChange !== b.gradeChange) return b.gradeChange - a.gradeChange;
    } else if (sortBy === 'drop-desc') {
      if (a.gradeChange === null && b.gradeChange !== null) return 1;
      if (b.gradeChange === null && a.gradeChange !== null) return -1;
      if (a.gradeChange !== b.gradeChange) return a.gradeChange - b.gradeChange;
    } else if (sortBy === 'current-desc') {
      if (a.currentPoints === null && b.currentPoints !== null) return 1;
      if (b.currentPoints === null && a.currentPoints !== null) return -1;
      if (a.currentPoints !== b.currentPoints) return b.currentPoints - a.currentPoints;
    } else if (sortBy === 'class-asc') {
      const cDiff = (a.currentClass || '').localeCompare(b.currentClass || '', undefined, { numeric: true });
      if (cDiff !== 0) return cDiff;
    }

    const sDiff = (a.surname || '').localeCompare(b.surname || '');
    if (sDiff !== 0) return sDiff;
    return (a.firstName || '').localeCompare(b.firstName || '');
  });

  return copy;
}

/**
 * Sort class comparison rows
 */
export function sortComparisonClasses(classes = [], sortKey = 'avgGradeDelta', sortDir = 'desc') {
  const copy = [...classes];

  copy.sort((a, b) => {
    if (sortKey === 'className') {
      const cmp = (a.className || '').localeCompare(b.className || '', undefined, { numeric: true });
      return sortDir === 'asc' ? cmp : -cmp;
    }

    const valA = a[sortKey];
    const valB = b[sortKey];

    if (valA === null || valA === undefined) return 1;
    if (valB === null || valB === undefined) return -1;

    return sortDir === 'asc' ? valA - valB : valB - valA;
  });

  return copy;
}
