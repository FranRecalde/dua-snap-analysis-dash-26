/**
 * Pure, strictly typed SLT whole-school analysis engine.
 * All calculations execute in-memory in the browser — zero network calls, zero localStorage writes.
 */

import {
  ApConnectImpact,
  AttendanceBand,
  AttendanceBandRow,
  DataQualityReport,
  DEFAULT_SLT_FILTERS,
  DEFAULT_SLT_SETTINGS,
  GroupGapRow,
  HeatmapCell,
  HistogramBin,
  KeyMessageItem,
  KpiMetric,
  MatchedStudentComparison,
  PaOverlapSummary,
  PriorAttainmentBand,
  ScatterPoint,
  SltAnalysisResult,
  SltFilters,
  SltSettings,
  SltSnapshot,
  SltStudentRecord,
  SubjectComparisonRow,
  SubjectMetricsSnapshot,
  SupplementaryDataset,
  TransitionMatrix,
  TutorGroupRow
} from './types';

function mean(values: Array<number | null | undefined>): number | null {
  const valid = values.filter((v): v is number => typeof v === 'number' && Number.isFinite(v));
  if (valid.length === 0) return null;
  return valid.reduce((a, b) => a + b, 0) / valid.length;
}

function pct(part: number, total: number): number | null {
  if (total <= 0) return null;
  return (part / total) * 100;
}

function round(val: number | null, decimals = 2): number | null {
  if (val === null || !Number.isFinite(val)) return null;
  const f = 10 ** decimals;
  return Math.round(val * f) / f;
}

function delta(a: number | null, b: number | null): number | null {
  if (a === null || b === null) return null;
  return b - a;
}

export function formatStudentDisplay(
  student: Pick<SltStudentRecord, 'admissionNumber' | 'fullName'>,
  anonymise: boolean
): string {
  return anonymise ? `Adm ${student.admissionNumber}` : student.fullName;
}

export function formatSuppressedLabel(threshold: number): string {
  return `suppressed (n<${threshold})`;
}

export function mergeSupplementaryIntoStudents(
  students: SltStudentRecord[],
  supplementary: SupplementaryDataset | null
): SltStudentRecord[] {
  if (!supplementary) return students;
  return students.map(s => {
    const info = supplementary.byAdmissionNumber[s.admissionNumber];
    if (!info) {
      return {
        ...s,
        eal: supplementary.hasEalColumn ? 'No' : null,
        extraFlags: { ...s.extraFlags }
      };
    }
    return {
      ...s,
      eal: info.eal,
      extraFlags: { ...s.extraFlags, ...info.extraFlags }
    };
  });
}

function studentPassesFilters(
  student: SltStudentRecord,
  filters: SltFilters,
  hasEalData: boolean
): boolean {
  if (filters.excludeApConnect && student.isApConnect) return false;
  if (filters.sex !== 'ALL' && student.sex !== filters.sex) return false;
  if (filters.disadvantaged !== 'ALL' && student.disadvantaged !== filters.disadvantaged) return false;
  if (filters.sen !== 'ALL') {
    if (filters.sen === 'ALL_SEN') {
      if (student.senCode === 'N') return false;
    } else if (student.senStatus !== filters.sen && student.senCode !== filters.sen) {
      return false;
    }
  }
  if (hasEalData && filters.eal !== 'ALL') {
    if (student.eal !== filters.eal) return false;
  }
  if (filters.ethnicity !== 'ALL' && student.ethnicityGroup !== filters.ethnicity) return false;
  if (filters.priorAttainment !== 'ALL' && student.priorAttainmentBand !== filters.priorAttainment) return false;
  if (filters.attendanceBand !== 'ALL' && student.attendanceBand !== filters.attendanceBand) return false;
  if (filters.tutorGroup !== 'ALL' && student.tutorGroup !== filters.tutorGroup) return false;
  return true;
}

function computeCohortHeadlineStats(students: SltStudentRecord[]) {
  const n = students.length;
  const a8 = mean(students.map(s => s.attainment8));
  const p8Valid = students.filter(s => s.hasKs2 && s.progress8 !== null);
  const p8 = mean(p8Valid.map(s => s.progress8));
  const noKs2Count = students.filter(s => !s.hasKs2).length;
  const ebaccAps = mean(students.map(s => s.ebaccAps));
  const em4 = pct(students.filter(s => s.em4Plus).length, n);
  const em5 = pct(students.filter(s => s.em5Plus).length, n);
  const ebaccEntry = pct(students.filter(s => s.ebaccEntry).length, n);
  const ebacc94 = pct(students.filter(s => s.ebaccPass94).length, n);
  const ebacc95 = pct(students.filter(s => s.ebaccPass95).length, n);
  const att = mean(students.map(s => s.attendance));
  const uxPct = pct(students.filter(s => s.hasAnyUX).length, n);
  return {
    n,
    a8,
    p8,
    p8Count: p8Valid.length,
    noKs2Count,
    ebaccAps,
    em4,
    em5,
    ebaccEntry,
    ebacc94,
    ebacc95,
    att,
    uxPct
  };
}

function buildKpiMetric(
  key: string,
  label: string,
  valueA: number | null,
  valueB: number | null,
  format: KpiMetric['format'],
  options: { inverse?: boolean; neutralBand?: number; subtext?: string } = {}
): KpiMetric {
  const d = delta(valueA, valueB);
  const band = options.neutralBand ?? 0.05;
  let direction: KpiMetric['direction'] = 'na';
  let rag: KpiMetric['rag'] = 'neutral';

  if (d !== null) {
    if (Math.abs(d) <= band) {
      direction = 'flat';
      rag = 'amber';
    } else if (d > 0) {
      direction = 'up';
      rag = options.inverse ? 'red' : 'green';
    } else {
      direction = 'down';
      rag = options.inverse ? 'green' : 'red';
    }
  }

  return {
    key,
    label,
    valueA,
    valueB,
    delta: d,
    format,
    inverse: options.inverse,
    direction,
    rag,
    subtext: options.subtext
  };
}

function computeSubjectMetricsForCohort(
  students: SltStudentRecord[],
  subject: string
): { metrics: SubjectMetricsSnapshot; studentIds: string[] } {
  let entries = 0;
  let validCount = 0;
  let pointsSum = 0;
  let count4Plus = 0;
  let count44Plus = 0;
  let count5Plus = 0;
  let count7Plus = 0;
  let uCount = 0;
  let xCount = 0;
  let blankCount = 0;
  let isDoubleAward = false;
  let residualSum = 0;
  let residualCount = 0;
  const studentIds: string[] = [];

  for (const s of students) {
    const g = s.subjects[subject];
    if (!g || g.kind === 'blank') {
      blankCount++;
      continue;
    }
    if (g.kind === 'unrecognised') continue;

    entries++;
    studentIds.push(s.admissionNumber);
    if (g.kind === 'double') isDoubleAward = true;
    if (g.isU) uCount++;
    if (g.isX) {
      xCount++;
      continue; // Exclude X from averages
    }

    if (g.countsInAverage && g.points !== null) {
      validCount++;
      pointsSum += g.points;
      const hi = g.higherGrade ?? g.points;
      const lo = g.lowerGrade ?? g.points;
      // % 4+ uses higher grade for Combined Science double award (e.g. 4-3 counts as 4+)
      if (hi >= 4) count4Plus++;
      // % 4-4 or better requires BOTH grades >= 4
      if (lo >= 4) count44Plus++;
      if (hi >= 5) count5Plus++;
      if (hi >= 7) count7Plus++;
    }

    if (subject in s.residuals && Number.isFinite(s.residuals[subject])) {
      residualSum += s.residuals[subject];
      residualCount++;
    }
  }

  const avgPoints = validCount > 0 ? pointsSum / validCount : null;
  const avgResidual = residualCount > 0 ? residualSum / residualCount : null;

  return {
    metrics: {
      entries,
      validCount,
      avgPoints,
      pct4Plus: pct(count4Plus, validCount),
      pct44Plus: isDoubleAward ? pct(count44Plus, validCount) : null,
      pct5Plus: pct(count5Plus, validCount),
      pct7Plus: pct(count7Plus, validCount),
      pctU: pct(uCount, entries),
      pctX: pct(xCount, entries),
      uCount,
      xCount,
      blankCount,
      isDoubleAward,
      avgResidual,
      residualCount
    },
    studentIds
  };
}

function getA8Band(a8: number | null): string {
  if (a8 === null) return 'No A8';
  if (a8 < 20) return '< 20';
  if (a8 < 30) return '20–29.9';
  if (a8 < 40) return '30–39.9';
  if (a8 < 50) return '40–49.9';
  if (a8 < 60) return '50–59.9';
  return '60+';
}

const A8_BANDS = ['< 20', '20–29.9', '30–39.9', '40–49.9', '50–59.9', '60+'];

function findEnglishBestGrade(student: SltStudentRecord): number | null {
  let best: number | null = null;
  for (const [subj, g] of Object.entries(student.subjects)) {
    const lower = subj.toLowerCase();
    if (lower.includes('english') && g.countsInAverage && g.points !== null) {
      if (best === null || g.points > best) best = g.points;
    }
  }
  return best;
}

function findMathsGrade(student: SltStudentRecord): number | null {
  let best: number | null = null;
  for (const [subj, g] of Object.entries(student.subjects)) {
    const lower = subj.toLowerCase();
    if ((lower.includes('math') || lower === 'ma') && g.countsInAverage && g.points !== null) {
      if (best === null || g.points > best) best = g.points;
    }
  }
  return best;
}

function getEmTier(student: SltStudentRecord): string {
  const eng = findEnglishBestGrade(student);
  const mat = findMathsGrade(student);
  if (eng !== null && mat !== null) {
    if (eng >= 7 && mat >= 7) return 'E&M 7+';
    if (eng >= 5 && mat >= 5) return 'E&M 5+';
    if (eng >= 4 && mat >= 4) return 'E&M 4+';
    if (eng >= 4 || mat >= 4) return 'One of E/M 4+';
    return 'Below 4 in both';
  }
  if (student.em5Plus) return 'E&M 5+';
  if (student.em4Plus) return 'E&M 4+';
  return 'Below 4 in both';
}

const EM_TIERS = ['Below 4 in both', 'One of E/M 4+', 'E&M 4+', 'E&M 5+', 'E&M 7+'];

function classifyEbaccPillarGrades(student: SltStudentRecord): {
  pillarsPassed4: number;
  missingPillar: string | null;
  pillarDetail: string;
} {
  let engBest = -1;
  let mathBest = -1;
  let sciPasses = 0;
  let sciBest = -1;
  let humBest = -1;
  let langBest = -1;

  for (const [subj, g] of Object.entries(student.subjects)) {
    if (!g.countsInAverage || g.points === null) continue;
    const s = subj.toLowerCase();
    const hi = g.higherGrade ?? g.points;
    const lo = g.lowerGrade ?? g.points;

    if (s.includes('english')) {
      engBest = Math.max(engBest, hi);
    } else if (s.includes('math')) {
      mathBest = Math.max(mathBest, hi);
    } else if (
      s.includes('science') ||
      s.includes('biology') ||
      s.includes('chemistry') ||
      s.includes('physics') ||
      s.includes('computer')
    ) {
      sciBest = Math.max(sciBest, hi);
      if (g.kind === 'double') {
        if (hi >= 4) sciPasses++;
        if (lo >= 4) sciPasses++;
      } else if (hi >= 4) {
        sciPasses++;
      }
    } else if (s.includes('history') || s.includes('geography')) {
      humBest = Math.max(humBest, hi);
    } else if (
      s.includes('spanish') ||
      s.includes('french') ||
      s.includes('german') ||
      s.includes('urdu') ||
      s.includes('arabic') ||
      s.includes('polish') ||
      s.includes('italian') ||
      s.includes('chinese') ||
      s.includes('mandarin') ||
      s.includes('panjabi') ||
      s.includes('punjabi') ||
      s.includes('mfl')
    ) {
      langBest = Math.max(langBest, hi);
    }
  }

  const pillars: Array<{ name: string; pass: boolean; detail: string }> = [
    { name: 'English', pass: engBest >= 4, detail: engBest >= 0 ? `Eng ${engBest}` : 'Eng —' },
    { name: 'Maths', pass: mathBest >= 4, detail: mathBest >= 0 ? `Mat ${mathBest}` : 'Mat —' },
    { name: 'Sciences (2×4+)', pass: sciPasses >= 2, detail: sciPasses >= 2 ? 'Sci 2×4+' : `Sci ${sciPasses}/2` },
    { name: 'Humanities', pass: humBest >= 4, detail: humBest >= 0 ? `Hum ${humBest}` : 'Hum —' },
    { name: 'Language', pass: langBest >= 4, detail: langBest >= 0 ? `Lang ${langBest}` : 'Lang —' }
  ];

  const failed = pillars.filter(p => !p.pass);
  return {
    pillarsPassed4: pillars.length - failed.length,
    missingPillar: failed.length === 1 ? `${failed[0].name} (${failed[0].detail})` : null,
    pillarDetail: pillars.map(p => p.detail).join(', ')
  };
}

function buildTransitionMatrix(
  title: string,
  bands: string[],
  pairs: MatchedStudentComparison[],
  getBandA: (p: MatchedStudentComparison) => string,
  getBandB: (p: MatchedStudentComparison) => string
): TransitionMatrix {
  const n = bands.length;
  const cells: string[][][] = Array.from({ length: n }, () =>
    Array.from({ length: n }, () => [])
  );
  const rowTotals = Array(n).fill(0);
  const colTotals = Array(n).fill(0);
  let total = 0;

  for (const p of pairs) {
    const r = bands.indexOf(getBandA(p));
    const c = bands.indexOf(getBandB(p));
    if (r === -1 || c === -1) continue;
    cells[r][c].push(p.admissionNumber);
    rowTotals[r]++;
    colTotals[c]++;
    total++;
  }

  return { title, bands, cells, rowTotals, colTotals, total };
}

function evaluateBorderlineFlags(b: SltStudentRecord) {
  const eng = findEnglishBestGrade(b);
  const mat = findMathsGrade(b);

  let oneAwayEm4 = false;
  let oneAwayEm4Reason = '';
  if (!b.em4Plus && eng !== null && mat !== null) {
    if (eng >= 4 && mat === 3) {
      oneAwayEm4 = true;
      oneAwayEm4Reason = `English ${eng}, Maths 3`;
    } else if (mat >= 4 && eng === 3) {
      oneAwayEm4 = true;
      oneAwayEm4Reason = `English 3, Maths ${mat}`;
    }
  }

  let oneAwayEm5 = false;
  let oneAwayEm5Reason = '';
  if (!b.em5Plus && eng !== null && mat !== null) {
    if (eng >= 5 && mat === 4) {
      oneAwayEm5 = true;
      oneAwayEm5Reason = `English ${eng}, Maths 4`;
    } else if (mat >= 5 && eng === 4) {
      oneAwayEm5 = true;
      oneAwayEm5Reason = `English 4, Maths ${mat}`;
    }
  }

  let oneAwayEbacc4 = false;
  let oneAwayEbacc4Reason = '';
  if (!b.ebaccPass94 && b.ebaccEntry) {
    const eb = classifyEbaccPillarGrades(b);
    if (eb.pillarsPassed4 === 4 && eb.missingPillar) {
      oneAwayEbacc4 = true;
      oneAwayEbacc4Reason = `Missing: ${eb.missingPillar}`;
    }
  }

  const uxTotal = b.uCount + b.xCount;
  const multipleUX = uxTotal >= 2;
  const uxSubjects = Object.entries(b.subjects)
    .filter(([, g]) => g.isU || g.isX)
    .map(([subj, g]) => `${subj} (${g.normalised})`);
  const multipleUXDetail = multipleUX ? `${b.uCount}U / ${b.xCount}X: ${uxSubjects.join(', ')}` : '';

  return {
    oneAwayEm4,
    oneAwayEm4Reason,
    oneAwayEm5,
    oneAwayEm5Reason,
    oneAwayEbacc4,
    oneAwayEbacc4Reason,
    multipleUX,
    multipleUXDetail
  };
}

export function runSltAnalysis(
  snapshotA: SltSnapshot,
  snapshotB: SltSnapshot,
  supplementary: SupplementaryDataset | null = null,
  filters: SltFilters = DEFAULT_SLT_FILTERS,
  settings: SltSettings = DEFAULT_SLT_SETTINGS
): SltAnalysisResult {
  const minN = Math.max(1, settings.suppressionThreshold || 5);
  const resThreshold = Math.max(0.05, settings.residualFlagThreshold || 0.3);
  const hasEalData = Boolean(supplementary?.hasEalColumn);

  // Merge supplementary flags (EAL, PP, FSM6, SEND type, etc.)
  const mergedA = mergeSupplementaryIntoStudents(snapshotA.students, supplementary);
  const mergedB = mergeSupplementaryIntoStudents(snapshotB.students, supplementary);

  const mapAAll = new Map<string, SltStudentRecord>();
  mergedA.forEach(s => mapAAll.set(s.admissionNumber, s));
  const mapBAll = new Map<string, SltStudentRecord>();
  mergedB.forEach(s => mapBAll.set(s.admissionNumber, s));

  const matchedIds = new Set<string>();
  const leavers: SltStudentRecord[] = [];
  const joiners: SltStudentRecord[] = [];

  for (const s of mergedA) {
    if (mapBAll.has(s.admissionNumber)) {
      matchedIds.add(s.admissionNumber);
    } else {
      leavers.push(s);
    }
  }
  for (const s of mergedB) {
    if (!mapAAll.has(s.admissionNumber)) {
      joiners.push(s);
    }
  }

  // Distinct filter options from combined snapshots
  const ethnicitySet = new Set<string>();
  const tutorGroupSet = new Set<string>();
  const senSet = new Set<string>();
  for (const s of [...mergedA, ...mergedB]) {
    if (s.ethnicityGroup) ethnicitySet.add(s.ethnicityGroup);
    if (s.tutorGroup) tutorGroupSet.add(s.tutorGroup);
    if (s.senStatus) senSet.add(s.senStatus);
  }

  // Apply cohort scope (matched vs all) + global filters
  const scopedBaseA = filters.cohortScope === 'matched' ? mergedA.filter(s => matchedIds.has(s.admissionNumber)) : mergedA;
  const scopedBaseB = filters.cohortScope === 'matched' ? mergedB.filter(s => matchedIds.has(s.admissionNumber)) : mergedB;

  // For matched scope, filter on Snapshot B demographics so both snapshots have the EXACT same cohort of students!
  let studentsA: SltStudentRecord[];
  let studentsB: SltStudentRecord[];

  if (filters.cohortScope === 'matched') {
    const filteredB = scopedBaseB.filter(s => studentPassesFilters(s, filters, hasEalData));
    const keepIds = new Set(filteredB.map(s => s.admissionNumber));
    studentsB = filteredB;
    studentsA = scopedBaseA.filter(s => keepIds.has(s.admissionNumber));
  } else {
    studentsA = scopedBaseA.filter(s => studentPassesFilters(s, filters, hasEalData));
    studentsB = scopedBaseB.filter(s => studentPassesFilters(s, filters, hasEalData));
  }

  const studentLookupA: Record<string, SltStudentRecord> = {};
  studentsA.forEach(s => { studentLookupA[s.admissionNumber] = s; });
  const studentLookupB: Record<string, SltStudentRecord> = {};
  studentsB.forEach(s => { studentLookupB[s.admissionNumber] = s; });

  // Matched student comparisons within current filtered set
  const matchedPairs: MatchedStudentComparison[] = [];
  for (const b of studentsB) {
    const a = studentLookupA[b.admissionNumber];
    if (!a) continue;

    let subjectsImproved = 0;
    let subjectsMaintained = 0;
    let subjectsDropped = 0;

    for (const [subj, gb] of Object.entries(b.subjects)) {
      const ga = a.subjects[subj];
      if (!ga || !ga.countsInAverage || !gb.countsInAverage || ga.points === null || gb.points === null) continue;
      if (gb.points > ga.points) subjectsImproved++;
      else if (gb.points < ga.points) subjectsDropped++;
      else subjectsMaintained++;
    }

    const flags = evaluateBorderlineFlags(b);
    matchedPairs.push({
      admissionNumber: b.admissionNumber,
      a,
      b,
      a8Delta: delta(a.attainment8, b.attainment8),
      p8Delta: delta(a.progress8, b.progress8),
      attDelta: delta(a.attendance, b.attendance),
      subjectsImproved,
      subjectsMaintained,
      subjectsDropped,
      a8BandA: getA8Band(a.attainment8),
      a8BandB: getA8Band(b.attainment8),
      emTierA: getEmTier(a),
      emTierB: getEmTier(b),
      ...flags
    });
  }

  // AP/Connect impact (computed on the current filters BEFORE AP/Connect exclusion)
  const nonApFilter: SltFilters = { ...filters, excludeApConnect: false };
  const preApB = scopedBaseB.filter(s => studentPassesFilters(s, nonApFilter, hasEalData));
  const preApA =
    filters.cohortScope === 'matched'
      ? scopedBaseA.filter(s => preApB.some(b => b.admissionNumber === s.admissionNumber))
      : scopedBaseA.filter(s => studentPassesFilters(s, nonApFilter, hasEalData));
  const allStatsPreAp = computeCohortHeadlineStats(preApB);
  const exclApStats = computeCohortHeadlineStats(preApB.filter(s => !s.isApConnect));
  const apImpact: ApConnectImpact = {
    apCountA: preApA.filter(s => s.isApConnect).length,
    apCountB: preApB.filter(s => s.isApConnect).length,
    a8AllB: allStatsPreAp.a8,
    a8ExclApB: exclApStats.a8,
    a8Diff: delta(allStatsPreAp.a8, exclApStats.a8),
    p8AllB: allStatsPreAp.p8,
    p8ExclApB: exclApStats.p8,
    p8Diff: delta(allStatsPreAp.p8, exclApStats.p8),
    em4AllB: allStatsPreAp.em4,
    em4ExclApB: exclApStats.em4,
    em4Diff: delta(allStatsPreAp.em4, exclApStats.em4),
    em5AllB: allStatsPreAp.em5,
    em5ExclApB: exclApStats.em5,
    em5Diff: delta(allStatsPreAp.em5, exclApStats.em5),
    attAllB: allStatsPreAp.att,
    attExclApB: exclApStats.att,
    attDiff: delta(allStatsPreAp.att, exclApStats.att)
  };

  // Headline KPIs
  const headA = computeCohortHeadlineStats(studentsA);
  const headB = computeCohortHeadlineStats(studentsB);

  const kpis: KpiMetric[] = [
    buildKpiMetric('cohortSize', 'Cohort size', headA.n, headB.n, 'int', {
      neutralBand: 0,
      subtext: filters.cohortScope === 'matched' ? 'Matched cohort' : 'All students in snapshot'
    }),
    buildKpiMetric('a8', 'Attainment 8', headA.a8, headB.a8, 'dec2', { neutralBand: 0.25 }),
    buildKpiMetric('p8', 'Progress 8 (est.)', headA.p8, headB.p8, 'signed2', {
      neutralBand: 0.03,
      subtext: `${headB.p8Count} with KS2 · ${headB.noKs2Count} excluded (No KS2)`
    }),
    buildKpiMetric('ebaccAps', 'EBacc APS', headA.ebaccAps, headB.ebaccAps, 'dec2', { neutralBand: 0.05 }),
    buildKpiMetric('em4', 'E&M 4+ (%)', headA.em4, headB.em4, 'pct1', { neutralBand: 0.5 }),
    buildKpiMetric('em5', 'E&M 5+ (%)', headA.em5, headB.em5, 'pct1', { neutralBand: 0.5 }),
    buildKpiMetric('ebaccEntry', 'EBacc Entry (%)', headA.ebaccEntry, headB.ebaccEntry, 'pct1', { neutralBand: 0.5 }),
    buildKpiMetric('ebacc94', 'EBacc 9–4 (%)', headA.ebacc94, headB.ebacc94, 'pct1', { neutralBand: 0.5 }),
    buildKpiMetric('ebacc95', 'EBacc 9–5 (%)', headA.ebacc95, headB.ebacc95, 'pct1', { neutralBand: 0.5 }),
    buildKpiMetric('attendance', 'Avg Attendance (%)', headA.att, headB.att, 'pct1', { neutralBand: 0.2 }),
    buildKpiMetric('uxPct', 'Any U or X (%)', headA.uxPct, headB.uxPct, 'pct1', { inverse: true, neutralBand: 0.5 })
  ];

  // Subject Comparison & Subject Residuals
  const allSubjects = Array.from(new Set([...snapshotA.subjects, ...snapshotB.subjects])).sort((a, b) =>
    a.localeCompare(b)
  );
  const subjectsAOnly = new Set(snapshotA.subjects.filter(s => !snapshotB.subjects.includes(s)));
  const subjectsBOnly = new Set(snapshotB.subjects.filter(s => !snapshotA.subjects.includes(s)));

  const heatmapGroups: Array<{ key: string; label: string; predicate: (s: SltStudentRecord) => boolean }> = [
    { key: 'disadv', label: 'Disadvantaged', predicate: s => s.disadvantaged === 'Yes' },
    { key: 'non_disadv', label: 'Non-Disadv.', predicate: s => s.disadvantaged === 'No' },
    { key: 'male', label: 'Male', predicate: s => s.sex === 'M' },
    { key: 'female', label: 'Female', predicate: s => s.sex === 'F' },
    { key: 'sen_k', label: settings.senLabels.K || 'SEN Support', predicate: s => s.senCode === 'K' },
    { key: 'sen_e', label: settings.senLabels.E || 'EHCP', predicate: s => s.senCode === 'E' },
    { key: 'no_sen', label: settings.senLabels.N || 'No SEN', predicate: s => s.senCode === 'N' },
    ...(hasEalData
      ? [
          { key: 'eal_yes', label: 'EAL', predicate: (s: SltStudentRecord) => s.eal === 'Yes' },
          { key: 'eal_no', label: 'Non-EAL', predicate: (s: SltStudentRecord) => s.eal === 'No' }
        ]
      : []),
    { key: 'prior_low', label: 'Low KS2', predicate: s => s.priorAttainmentBand === 'Low' },
    { key: 'prior_mid', label: 'Middle KS2', predicate: s => s.priorAttainmentBand === 'Middle' },
    { key: 'prior_high', label: 'High KS2', predicate: s => s.priorAttainmentBand === 'High' }
  ];

  const subjects: SubjectComparisonRow[] = [];
  const heatmapCells: HeatmapCell[] = [];

  for (const subj of allSubjects) {
    const inA = snapshotA.subjects.includes(subj);
    const inB = snapshotB.subjects.includes(subj);
    const compA = computeSubjectMetricsForCohort(studentsA, subj);
    const compB = computeSubjectMetricsForCohort(studentsB, subj);

    const avgPointsDelta = inA && inB ? delta(compA.metrics.avgPoints, compB.metrics.avgPoints) : null;
    const pct4PlusDelta = inA && inB ? delta(compA.metrics.pct4Plus, compB.metrics.pct4Plus) : null;
    const pct5PlusDelta = inA && inB ? delta(compA.metrics.pct5Plus, compB.metrics.pct5Plus) : null;
    const pct7PlusDelta = inA && inB ? delta(compA.metrics.pct7Plus, compB.metrics.pct7Plus) : null;
    const residualDelta = inA && inB ? delta(compA.metrics.avgResidual, compB.metrics.avgResidual) : null;
    const residualFlagged = residualDelta !== null && Math.abs(residualDelta) > resThreshold;

    const groupResidualsB: SubjectComparisonRow['groupResidualsB'] = {};
    const groupResidualsA: SubjectComparisonRow['groupResidualsA'] = {};

    for (const grp of heatmapGroups) {
      const grpStudentsB = studentsB.filter(grp.predicate);
      const grpCompB = computeSubjectMetricsForCohort(grpStudentsB, subj);
      const suppressedB = grpCompB.metrics.validCount < minN;
      groupResidualsB[grp.key] = {
        n: grpCompB.metrics.residualCount,
        value: grpCompB.metrics.residualCount < minN ? null : grpCompB.metrics.avgResidual,
        suppressed: grpCompB.metrics.residualCount < minN
      };

      const grpStudentsA = studentsA.filter(grp.predicate);
      const grpCompA = computeSubjectMetricsForCohort(grpStudentsA, subj);
      groupResidualsA[grp.key] = {
        n: grpCompA.metrics.residualCount,
        value: grpCompA.metrics.residualCount < minN ? null : grpCompA.metrics.avgResidual,
        suppressed: grpCompA.metrics.residualCount < minN
      };

      heatmapCells.push({
        subject: subj,
        groupKey: grp.key,
        n: grpCompB.metrics.validCount,
        suppressed: suppressedB,
        avgGrade: suppressedB ? null : grpCompB.metrics.avgPoints,
        residual: grpCompB.metrics.residualCount < minN ? null : grpCompB.metrics.avgResidual,
        studentIds: grpCompB.studentIds
      });
    }

    subjects.push({
      subject: subj,
      inA,
      inB,
      noComparisonAvailable: !inA || !inB,
      isDoubleAward: compA.metrics.isDoubleAward || compB.metrics.isDoubleAward,
      a: compA.metrics,
      b: compB.metrics,
      avgPointsDelta,
      pct4PlusDelta,
      pct5PlusDelta,
      pct7PlusDelta,
      residualDelta,
      residualFlagged,
      groupResidualsB,
      groupResidualsA,
      studentIdsB: compB.studentIds,
      studentIdsA: compA.studentIds
    });
  }

  // Group Gaps
  const groupGaps: GroupGapRow[] = [];

  const addGroupDimension = (
    dimension: GroupGapRow['dimension'],
    dimensionLabel: string,
    groups: Array<{ label: string; isComparator: boolean; comparatorLabel: string; pred: (s: SltStudentRecord) => boolean }>
  ) => {
    const comparatorDef = groups.find(g => g.isComparator);
    const compStatsA = comparatorDef ? computeCohortHeadlineStats(studentsA.filter(comparatorDef.pred)) : null;
    const compStatsB = comparatorDef ? computeCohortHeadlineStats(studentsB.filter(comparatorDef.pred)) : null;
    const compSuppA = !compStatsA || compStatsA.n < minN;
    const compSuppB = !compStatsB || compStatsB.n < minN;

    for (const g of groups) {
      const listA = studentsA.filter(g.pred);
      const listB = studentsB.filter(g.pred);
      const stA = computeCohortHeadlineStats(listA);
      const stB = computeCohortHeadlineStats(listB);
      const suppA = stA.n < minN;
      const suppB = stB.n < minN;

      const a8A = suppA ? null : stA.a8;
      const a8B = suppB ? null : stB.a8;
      const p8A = suppA || stA.p8Count < minN ? null : stA.p8;
      const p8B = suppB || stB.p8Count < minN ? null : stB.p8;

      let gapA8_A: number | null = null;
      let gapA8_B: number | null = null;
      let gapP8_A: number | null = null;
      let gapP8_B: number | null = null;
      let gapA8Change: number | null = null;
      let gapStatus: GroupGapRow['gapStatus'] = 'N/A';

      if (g.isComparator) {
        gapStatus = 'Comparator';
      } else if (suppB || compSuppB) {
        gapStatus = 'Suppressed';
      } else {
        if (!suppA && !compSuppA && compStatsA && stA.a8 !== null && compStatsA.a8 !== null) {
          gapA8_A = stA.a8 - compStatsA.a8;
        }
        if (compStatsB && stB.a8 !== null && compStatsB.a8 !== null) {
          gapA8_B = stB.a8 - compStatsB.a8;
        }
        if (p8A !== null && compStatsA && compStatsA.p8Count >= minN && compStatsA.p8 !== null) {
          gapP8_A = p8A - compStatsA.p8;
        }
        if (p8B !== null && compStatsB && compStatsB.p8Count >= minN && compStatsB.p8 !== null) {
          gapP8_B = p8B - compStatsB.p8;
        }
        if (gapA8_A !== null && gapA8_B !== null) {
          // Compare absolute distance from zero to determine closing vs widening
          const absDiff = Math.abs(gapA8_B) - Math.abs(gapA8_A);
          gapA8Change = gapA8_B - gapA8_A;
          if (Math.abs(absDiff) < 0.25) gapStatus = 'Stable';
          else if (absDiff < 0) gapStatus = 'Closing';
          else gapStatus = 'Widening';
        }
      }

      groupGaps.push({
        dimension,
        dimensionLabel,
        groupLabel: g.label,
        comparatorLabel: g.comparatorLabel,
        isComparator: g.isComparator,
        nA: stA.n,
        nB: stB.n,
        suppressedA: suppA,
        suppressedB: suppB,
        a8A,
        a8B,
        a8Delta: delta(a8A, a8B),
        p8A,
        p8B,
        p8Delta: delta(p8A, p8B),
        p8CountB: stB.p8Count,
        em4A: suppA ? null : stA.em4,
        em4B: suppB ? null : stB.em4,
        em5A: suppA ? null : stA.em5,
        em5B: suppB ? null : stB.em5,
        ebaccApsA: suppA ? null : stA.ebaccAps,
        ebaccApsB: suppB ? null : stB.ebaccAps,
        attA: suppA ? null : stA.att,
        attB: suppB ? null : stB.att,
        gapA8_A,
        gapA8_B,
        gapA8Change,
        gapP8_A,
        gapP8_B,
        gapStatus,
        studentIdsB: listB.map(s => s.admissionNumber)
      });
    }
  };

  addGroupDimension('disadvantaged', 'Disadvantaged', [
    { label: 'Disadvantaged', isComparator: false, comparatorLabel: 'Non-Disadvantaged', pred: s => s.disadvantaged === 'Yes' },
    { label: 'Non-Disadvantaged', isComparator: true, comparatorLabel: 'Non-Disadvantaged', pred: s => s.disadvantaged === 'No' }
  ]);

  addGroupDimension('sex', 'Sex', [
    { label: 'Male', isComparator: false, comparatorLabel: 'Female', pred: s => s.sex === 'M' },
    { label: 'Female', isComparator: true, comparatorLabel: 'Female', pred: s => s.sex === 'F' }
  ]);

  const senKLabel = settings.senLabels.K || 'SEN Support';
  const senELabel = settings.senLabels.E || 'EHCP';
  const senNLabel = settings.senLabels.N || 'No SEN';

  addGroupDimension('sen', 'SEN Status', [
    { label: senKLabel, isComparator: false, comparatorLabel: senNLabel, pred: s => s.senCode === 'K' },
    { label: senELabel, isComparator: false, comparatorLabel: senNLabel, pred: s => s.senCode === 'E' },
    { label: senNLabel, isComparator: true, comparatorLabel: senNLabel, pred: s => s.senCode === 'N' }
  ]);

  if (hasEalData) {
    addGroupDimension('eal', 'EAL', [
      { label: 'EAL', isComparator: false, comparatorLabel: 'Non-EAL', pred: s => s.eal === 'Yes' },
      { label: 'Non-EAL', isComparator: true, comparatorLabel: 'Non-EAL', pred: s => s.eal === 'No' }
    ]);
  }

  const distinctEthnicities = Array.from(ethnicitySet).sort((a, b) => a.localeCompare(b));
  if (distinctEthnicities.length > 0) {
    const comparatorEth = distinctEthnicities.includes('White British') ? 'White British' : distinctEthnicities[0];
    addGroupDimension(
      'ethnicity',
      'Ethnicity Group',
      distinctEthnicities.map(eth => ({
        label: eth,
        isComparator: eth === comparatorEth,
        comparatorLabel: comparatorEth,
        pred: (s: SltStudentRecord) => s.ethnicityGroup === eth
      }))
    );
  }

  addGroupDimension('priorAttainment', 'Prior Attainment', [
    { label: 'Low', isComparator: false, comparatorLabel: 'High', pred: s => s.priorAttainmentBand === 'Low' },
    { label: 'Middle', isComparator: false, comparatorLabel: 'High', pred: s => s.priorAttainmentBand === 'Middle' },
    { label: 'High', isComparator: true, comparatorLabel: 'High', pred: s => s.priorAttainmentBand === 'High' },
    { label: 'No KS2', isComparator: false, comparatorLabel: 'High', pred: s => s.priorAttainmentBand === 'No KS2' }
  ]);

  // Auto-generated Key Messages (5 biggest positive, 5 biggest negative)
  const positiveCandidates: KeyMessageItem[] = [];
  const negativeCandidates: KeyMessageItem[] = [];

  for (const kpi of kpis) {
    if (kpi.key === 'cohortSize' || kpi.delta === null || Math.abs(kpi.delta) < 0.05) continue;
    const isGood = kpi.inverse ? kpi.delta < 0 : kpi.delta > 0;
    const formattedDelta =
      kpi.format === 'pct1'
        ? `${kpi.delta > 0 ? '+' : ''}${kpi.delta.toFixed(1)} pp`
        : `${kpi.delta > 0 ? '+' : ''}${kpi.delta.toFixed(2)}`;
    const item: KeyMessageItem = {
      id: `kpi_${kpi.key}`,
      polarity: isGood ? 'positive' : 'negative',
      category: 'Whole-school KPI',
      headline: `${kpi.label} moved by ${formattedDelta}`,
      detail: `Moved from ${kpi.format === 'pct1' ? `${kpi.valueA?.toFixed(1)}%` : kpi.valueA?.toFixed(2)} to ${kpi.format === 'pct1' ? `${kpi.valueB?.toFixed(1)}%` : kpi.valueB?.toFixed(2)}.`,
      magnitude: kpi.format === 'pct1' ? Math.abs(kpi.delta) / 2.5 : kpi.key === 'a8' ? Math.abs(kpi.delta) : Math.abs(kpi.delta) * 10
    };
    if (isGood) positiveCandidates.push(item);
    else negativeCandidates.push(item);
  }

  for (const subj of subjects) {
    if (subj.noComparisonAvailable || subj.b.validCount < minN) continue;
    if (subj.avgPointsDelta !== null && Math.abs(subj.avgPointsDelta) >= 0.15) {
      const isGood = subj.avgPointsDelta > 0;
      const item: KeyMessageItem = {
        id: `subj_pts_${subj.subject}`,
        polarity: isGood ? 'positive' : 'negative',
        category: 'Subject attainment',
        headline: `${subj.subject} average grade ${isGood ? 'rose' : 'fell'} by ${subj.avgPointsDelta > 0 ? '+' : ''}${subj.avgPointsDelta.toFixed(2)}`,
        detail: `${subj.a.avgPoints?.toFixed(2)} → ${subj.b.avgPoints?.toFixed(2)} across ${subj.b.validCount} entries (${subj.b.pct4Plus?.toFixed(1)}% at 4+).`,
        magnitude: Math.abs(subj.avgPointsDelta) * 5,
        drillDownFilter: {
          title: `${subj.subject} — Snapshot B entries`,
          subtitle: `Average grade ${subj.b.avgPoints?.toFixed(2)} (${subj.avgPointsDelta > 0 ? '+' : ''}${subj.avgPointsDelta.toFixed(2)})`,
          admissionNumbers: subj.studentIdsB
        }
      };
      if (isGood) positiveCandidates.push(item);
      else negativeCandidates.push(item);
    }
    if (subj.residualFlagged && subj.residualDelta !== null) {
      const isGood = subj.residualDelta > 0;
      const item: KeyMessageItem = {
        id: `subj_res_${subj.subject}`,
        polarity: isGood ? 'positive' : 'negative',
        category: 'Subject residual',
        headline: `${subj.subject} residual shifted by ${subj.residualDelta > 0 ? '+' : ''}${subj.residualDelta.toFixed(2)}`,
        detail: `Moved from ${subj.a.avgResidual?.toFixed(2)} to ${subj.b.avgResidual?.toFixed(2)} (exceeds ±${resThreshold.toFixed(2)} flag).`,
        magnitude: Math.abs(subj.residualDelta) * 6,
        drillDownFilter: {
          title: `${subj.subject} — Residual shift`,
          subtitle: `Residual ${subj.a.avgResidual?.toFixed(2)} → ${subj.b.avgResidual?.toFixed(2)}`,
          admissionNumbers: subj.studentIdsB
        }
      };
      if (isGood) positiveCandidates.push(item);
      else negativeCandidates.push(item);
    }
  }

  for (const gap of groupGaps) {
    if (gap.isComparator || gap.suppressedB || gap.gapA8_A === null || gap.gapA8_B === null) continue;
    if (gap.gapStatus === 'Closing' || gap.gapStatus === 'Widening') {
      const absDelta = Math.abs(Math.abs(gap.gapA8_B) - Math.abs(gap.gapA8_A));
      const item: KeyMessageItem = {
        id: `gap_${gap.dimension}_${gap.groupLabel}`,
        polarity: gap.gapStatus === 'Closing' ? 'positive' : 'negative',
        category: 'Equity gap',
        headline: `${gap.groupLabel} A8 gap vs ${gap.comparatorLabel} is ${gap.gapStatus.toLowerCase()}`,
        detail: `Gap shifted from ${gap.gapA8_A > 0 ? '+' : ''}${gap.gapA8_A.toFixed(2)} to ${gap.gapA8_B > 0 ? '+' : ''}${gap.gapA8_B.toFixed(2)} (n=${gap.nB}).`,
        magnitude: absDelta * 1.4,
        drillDownFilter: {
          title: `${gap.groupLabel} students`,
          subtitle: `A8 gap ${gap.gapA8_A.toFixed(2)} → ${gap.gapA8_B.toFixed(2)}`,
          admissionNumbers: gap.studentIdsB
        }
      };
      if (gap.gapStatus === 'Closing') positiveCandidates.push(item);
      else negativeCandidates.push(item);
    }
  }

  const positives = positiveCandidates.sort((x, y) => y.magnitude - x.magnitude).slice(0, 5);
  const negatives = negativeCandidates.sort((x, y) => y.magnitude - x.magnitude).slice(0, 5);

  // Scatter points: KS2 Ave Scaled Score vs Attainment 8
  const buildKs2Scatter = (list: SltStudentRecord[], snap: 'A' | 'B'): ScatterPoint[] =>
    list
      .filter(s => s.aveScaledScore !== null && s.attainment8 !== null)
      .map(s => ({
        admissionNumber: s.admissionNumber,
        label: s.fullName,
        x: s.aveScaledScore as number,
        y: s.attainment8 as number,
        snapshot: snap,
        disadvantaged: s.disadvantaged,
        sex: s.sex,
        senStatus: s.senStatus,
        priorAttainmentBand: s.priorAttainmentBand,
        attendanceBand: s.attendanceBand,
        tutorGroup: s.tutorGroup
      }));

  const ks2ScatterA = buildKs2Scatter(studentsA, 'A');
  const ks2ScatterB = buildKs2Scatter(studentsB, 'B');

  // Progress 8 histogram
  const p8BinDefs = [
    { label: '< -1.5', min: -Infinity, max: -1.5 },
    { label: '-1.5 to -1.0', min: -1.5, max: -1.0 },
    { label: '-1.0 to -0.5', min: -1.0, max: -0.5 },
    { label: '-0.5 to 0.0', min: -0.5, max: 0.0 },
    { label: '0.0 to +0.5', min: 0.0, max: 0.5 },
    { label: '+0.5 to +1.0', min: 0.5, max: 1.0 },
    { label: '+1.0 to +1.5', min: 1.0, max: 1.5 },
    { label: '≥ +1.5', min: 1.5, max: Infinity }
  ];

  const p8Histogram: HistogramBin[] = p8BinDefs.map(bin => {
    const inA = studentsA.filter(
      s => s.hasKs2 && s.progress8 !== null && s.progress8 >= bin.min && s.progress8 < bin.max
    );
    const inB = studentsB.filter(
      s => s.hasKs2 && s.progress8 !== null && s.progress8 >= bin.min && s.progress8 < bin.max
    );
    return {
      label: bin.label,
      min: bin.min,
      max: bin.max,
      countA: inA.length,
      countB: inB.length,
      studentIdsA: inA.map(s => s.admissionNumber),
      studentIdsB: inB.map(s => s.admissionNumber)
    };
  });

  // P8 by Prior Attainment Band and Group
  const priorBands: PriorAttainmentBand[] = ['Low', 'Middle', 'High'];
  const p8ByPriorAndGroup = priorBands.map(band => {
    const bandA = studentsA.filter(s => s.priorAttainmentBand === band && s.hasKs2 && s.progress8 !== null);
    const bandB = studentsB.filter(s => s.priorAttainmentBand === band && s.hasKs2 && s.progress8 !== null);
    const calcSub = (list: SltStudentRecord[]) => ({
      n: list.length,
      p8B: list.length < minN ? null : mean(list.map(s => s.progress8)),
      suppressed: list.length < minN
    });
    return {
      band,
      all: {
        n: bandB.length,
        p8B: bandB.length < minN ? null : mean(bandB.map(s => s.progress8)),
        p8A: bandA.length < minN ? null : mean(bandA.map(s => s.progress8)),
        suppressed: bandB.length < minN
      },
      disadvantaged: calcSub(bandB.filter(s => s.disadvantaged === 'Yes')),
      nonDisadvantaged: calcSub(bandB.filter(s => s.disadvantaged === 'No')),
      sen: calcSub(bandB.filter(s => s.senCode !== 'N')),
      male: calcSub(bandB.filter(s => s.sex === 'M')),
      female: calcSub(bandB.filter(s => s.sex === 'F'))
    };
  });

  // Transition Matrices & Movement
  const a8TransitionMatrix = buildTransitionMatrix(
    'Attainment 8 Band Transition (A → B)',
    A8_BANDS,
    matchedPairs,
    p => p.a8BandA,
    p => p.a8BandB
  );
  const emTransitionMatrix = buildTransitionMatrix(
    'English & Maths Tier Transition (A → B)',
    EM_TIERS,
    matchedPairs,
    p => p.emTierA,
    p => p.emTierB
  );

  const pairsWithA8Delta = matchedPairs.filter(p => p.a8Delta !== null);
  const biggestImproversByA8 = [...pairsWithA8Delta]
    .sort((x, y) => (y.a8Delta as number) - (x.a8Delta as number))
    .slice(0, 20);
  const biggestDeclinersByA8 = [...pairsWithA8Delta]
    .sort((x, y) => (x.a8Delta as number) - (y.a8Delta as number))
    .slice(0, 20);
  const biggestDeclinersByDrops = [...matchedPairs]
    .filter(p => p.subjectsDropped > 0)
    .sort((x, y) => y.subjectsDropped - x.subjectsDropped || (x.a8Delta ?? 0) - (y.a8Delta ?? 0))
    .slice(0, 20);

  const borderlineLists = {
    em4OneAway: matchedPairs.filter(p => p.oneAwayEm4).sort((x, y) => (y.b.attainment8 ?? 0) - (x.b.attainment8 ?? 0)),
    em5OneAway: matchedPairs.filter(p => p.oneAwayEm5).sort((x, y) => (y.b.attainment8 ?? 0) - (x.b.attainment8 ?? 0)),
    ebacc4OneAway: matchedPairs.filter(p => p.oneAwayEbacc4).sort((x, y) => (y.b.ebaccAps ?? 0) - (x.b.ebaccAps ?? 0)),
    multipleUX: matchedPairs.filter(p => p.multipleUX).sort((x, y) => (y.b.uCount + y.b.xCount) - (x.b.uCount + x.b.xCount))
  };

  // Attendance & Attainment
  const attBandOrder: AttendanceBand[] = ['≥ 96%', '90–95.99%', '< 90%'];
  const attendanceBands: AttendanceBandRow[] = attBandOrder.map(band => {
    const listA = studentsA.filter(s => s.attendanceBand === band);
    const listB = studentsB.filter(s => s.attendanceBand === band);
    const stA = computeCohortHeadlineStats(listA);
    const stB = computeCohortHeadlineStats(listB);
    const suppA = stA.n < minN;
    const suppB = stB.n < minN;
    const a8A = suppA ? null : stA.a8;
    const a8B = suppB ? null : stB.a8;
    const p8A = suppA || stA.p8Count < minN ? null : stA.p8;
    const p8B = suppB || stB.p8Count < minN ? null : stB.p8;
    return {
      band,
      nA: stA.n,
      nB: stB.n,
      suppressedA: suppA,
      suppressedB: suppB,
      a8A,
      a8B,
      a8Delta: delta(a8A, a8B),
      p8A,
      p8B,
      p8Delta: delta(p8A, p8B),
      em4B: suppB ? null : stB.em4,
      em5B: suppB ? null : stB.em5,
      studentIdsB: listB.map(s => s.admissionNumber)
    };
  });

  const attendanceScatterB: ScatterPoint[] = studentsB
    .filter(s => s.attendance !== null && s.attainment8 !== null)
    .map(s => ({
      admissionNumber: s.admissionNumber,
      label: s.fullName,
      x: s.attendance as number,
      y: s.attainment8 as number,
      snapshot: 'B',
      disadvantaged: s.disadvantaged,
      sex: s.sex,
      senStatus: s.senStatus,
      priorAttainmentBand: s.priorAttainmentBand,
      attendanceBand: s.attendanceBand,
      tutorGroup: s.tutorGroup
    }));

  const paA = studentsA.filter(s => s.attendanceBand === '< 90%');
  const paB = studentsB.filter(s => s.attendanceBand === '< 90%');
  const attKnownA = studentsA.filter(s => s.attendance !== null).length;
  const attKnownB = studentsB.filter(s => s.attendance !== null).length;
  const paPctA = pct(paA.length, attKnownA);
  const paPctB = pct(paB.length, attKnownB);

  const newlyPaIds: string[] = [];
  const recoveredFromPaIds: string[] = [];
  const persistentPaIds: string[] = [];
  for (const p of matchedPairs) {
    const wasPa = p.a.attendanceBand === '< 90%';
    const nowPa = p.b.attendanceBand === '< 90%';
    if (!wasPa && nowPa) newlyPaIds.push(p.admissionNumber);
    else if (wasPa && !nowPa) recoveredFromPaIds.push(p.admissionNumber);
    else if (wasPa && nowPa) persistentPaIds.push(p.admissionNumber);
  }

  const paDisadv = paB.filter(s => s.disadvantaged === 'Yes').length;
  const paSen = paB.filter(s => s.senCode !== 'N').length;
  const paBoth = paB.filter(s => s.disadvantaged === 'Yes' && s.senCode !== 'N').length;

  const paOverlap: PaOverlapSummary = {
    paCountA: paA.length,
    paPctA,
    paCountB: paB.length,
    paPctB,
    paPctDelta: delta(paPctA, paPctB),
    newlyPaIds,
    recoveredFromPaIds,
    persistentPaIds,
    paDisadvantagedCount: paDisadv,
    paDisadvantagedPct: pct(paDisadv, paB.length),
    paSenCount: paSen,
    paSenPct: pct(paSen, paB.length),
    paBothDisadvAndSenCount: paBoth,
    paStudentIdsB: paB.map(s => s.admissionNumber)
  };

  // Tutor Group View (Snapshot B tutor groups, mapped to Snapshot A exact match or matched-student baseline)
  const tgMapB = new Map<string, SltStudentRecord[]>();
  for (const s of studentsB) {
    const key = s.tutorGroup || 'Unassigned';
    if (!tgMapB.has(key)) tgMapB.set(key, []);
    tgMapB.get(key)!.push(s);
  }
  const tgMapA = new Map<string, SltStudentRecord[]>();
  for (const s of studentsA) {
    const key = s.tutorGroup || 'Unassigned';
    if (!tgMapA.has(key)) tgMapA.set(key, []);
    tgMapA.get(key)!.push(s);
  }

  const tutorGroups: TutorGroupRow[] = Array.from(tgMapB.entries())
    .sort(([a], [b]) => a.localeCompare(b, undefined, { numeric: true }))
    .map(([tg, listB]) => {
      const stB = computeCohortHeadlineStats(listB);
      const exactA = tgMapA.get(tg);
      let listAForComp: SltStudentRecord[] = [];
      let mappingType: TutorGroupRow['mappingType'] = 'none';

      if (exactA && exactA.length > 0) {
        listAForComp = exactA;
        mappingType = 'exact';
      } else {
        const baselineMatched = listB
          .map(s => studentLookupA[s.admissionNumber])
          .filter((s): s is SltStudentRecord => Boolean(s));
        if (baselineMatched.length > 0) {
          listAForComp = baselineMatched;
          mappingType = 'matched-baseline';
        }
      }

      const stA = computeCohortHeadlineStats(listAForComp);
      const suppB = stB.n < minN;
      const suppA = stA.n < minN;
      const a8B = suppB ? null : stB.a8;
      const a8A = suppA ? null : stA.a8;
      const p8B = suppB || stB.p8Count < minN ? null : stB.p8;
      const p8A = suppA || stA.p8Count < minN ? null : stA.p8;

      return {
        tutorGroup: tg,
        isApConnect: listB.some(s => s.isApConnect),
        mappingType,
        nB: stB.n,
        nA: stA.n,
        suppressed: suppB,
        a8B,
        a8A,
        a8Delta: delta(a8A, a8B),
        p8B,
        p8A,
        p8Delta: delta(p8A, p8B),
        em4B: suppB ? null : stB.em4,
        em4Delta: suppB || suppA ? null : delta(stA.em4, stB.em4),
        em5B: suppB ? null : stB.em5,
        em5Delta: suppB || suppA ? null : delta(stA.em5, stB.em5),
        ebaccApsB: suppB ? null : stB.ebaccAps,
        attB: suppB ? null : stB.att,
        attDelta: suppB || suppA ? null : delta(stA.att, stB.att),
        uxPctB: suppB ? null : stB.uxPct,
        studentIdsB: listB.map(s => s.admissionNumber)
      };
    });

  // Data Quality Report
  const dataQuality: DataQualityReport = {
    matchedCount: matchedIds.size,
    leavers,
    joiners,
    missingKs2A: mergedA.filter(s => !s.hasKs2),
    missingKs2B: mergedB.filter(s => !s.hasKs2),
    subjectIssues: allSubjects.map(subj => {
      const mA = computeSubjectMetricsForCohort(mergedA, subj).metrics;
      const mB = computeSubjectMetricsForCohort(mergedB, subj).metrics;
      return {
        subject: subj,
        xA: mA.xCount,
        xB: mB.xCount,
        blankA: mA.blankCount,
        blankB: mB.blankCount,
        onlyIn: subjectsAOnly.has(subj) ? 'A' : subjectsBOnly.has(subj) ? 'B' : 'both'
      };
    }),
    singleSnapshotSubjects: [
      ...Array.from(subjectsAOnly).map(subject => ({ subject, presentIn: 'A' as const })),
      ...Array.from(subjectsBOnly).map(subject => ({ subject, presentIn: 'B' as const }))
    ],
    unrecognisedGrades: [...snapshotA.unrecognisedGrades, ...snapshotB.unrecognisedGrades]
  };

  return {
    snapshotALabel: snapshotA.label,
    snapshotBLabel: snapshotB.label,
    hasEalData,
    extraFlagColumns: supplementary?.extraFlagColumns || [],
    filterOptions: {
      ethnicities: Array.from(ethnicitySet).sort((a, b) => a.localeCompare(b)),
      tutorGroups: Array.from(tutorGroupSet).sort((a, b) => a.localeCompare(b, undefined, { numeric: true })),
      senOptions: Array.from(senSet).sort((a, b) => a.localeCompare(b))
    },
    studentsA,
    studentsB,
    matchedPairs,
    studentLookupB,
    studentLookupA,
    kpis,
    noKs2ExcludedCountA: headA.noKs2Count,
    noKs2ExcludedCountB: headB.noKs2Count,
    p8CountA: headA.p8Count,
    p8CountB: headB.p8Count,
    apImpact,
    keyMessages: { positives, negatives },
    subjects,
    groupGaps,
    heatmapGroups: heatmapGroups.map(({ key, label }) => ({ key, label })),
    heatmapCells,
    ks2ScatterA,
    ks2ScatterB,
    p8Histogram,
    p8ByPriorAndGroup,
    a8TransitionMatrix,
    emTransitionMatrix,
    biggestImproversByA8,
    biggestDeclinersByA8,
    biggestDeclinersByDrops,
    borderlineLists,
    attendanceBands,
    attendanceScatterB,
    paOverlap,
    tutorGroups,
    dataQuality
  };
}

/**
 * Builds a strictly aggregated, suppressed summary object safe for sending to Gemini AI.
 * Mathematically guaranteed to contain ZERO student names, ZERO Admission Numbers,
 * ZERO student-level rows, and ZERO unsuppressed small-group figures.
 */
export function buildSafeAiSummaryPayload(
  analysis: SltAnalysisResult,
  filters: SltFilters,
  settings: SltSettings
) {
  const minN = settings.suppressionThreshold;
  return {
    school: 'Dixons Unity Academy',
    snapshotA: analysis.snapshotALabel,
    snapshotB: analysis.snapshotBLabel,
    cohortScope: filters.cohortScope,
    excludeApConnect: filters.excludeApConnect,
    suppressionThreshold: minN,
    progress8Caveat: 'Progress 8 values are internal mock estimates, not validated DfE figures.',
    headlineKpis: analysis.kpis.map(k => ({
      metric: k.label,
      snapshotA: round(k.valueA, 2),
      snapshotB: round(k.valueB, 2),
      change: round(k.delta, 2),
      subtext: k.subtext || ''
    })),
    apConnectImpact: {
      apCountB: analysis.apImpact.apCountB,
      a8ChangeWhenExcluded: round(analysis.apImpact.a8Diff, 2),
      p8ChangeWhenExcluded: round(analysis.apImpact.p8Diff, 2),
      em4ChangeWhenExcludedPctPts: round(analysis.apImpact.em4Diff, 1)
    },
    subjects: analysis.subjects
      .filter(s => s.b.validCount >= minN)
      .map(s => ({
        subject: s.subject,
        entriesB: s.b.entries,
        avgGradeA: s.inA && s.a.validCount >= minN ? round(s.a.avgPoints, 2) : null,
        avgGradeB: round(s.b.avgPoints, 2),
        avgGradeChange: s.inA && s.a.validCount >= minN ? round(s.avgPointsDelta, 2) : null,
        pct4PlusB: round(s.b.pct4Plus, 1),
        pct5PlusB: round(s.b.pct5Plus, 1),
        pct7PlusB: round(s.b.pct7Plus, 1),
        residualA: s.inA && s.a.residualCount >= minN ? round(s.a.avgResidual, 2) : null,
        residualB: s.b.residualCount >= minN ? round(s.b.avgResidual, 2) : null,
        residualChange: s.inA && s.a.residualCount >= minN && s.b.residualCount >= minN ? round(s.residualDelta, 2) : null,
        residualFlagged: s.residualFlagged
      })),
    groupGaps: analysis.groupGaps
      .filter(g => !g.suppressedB)
      .map(g => ({
        dimension: g.dimensionLabel,
        group: g.groupLabel,
        comparator: g.comparatorLabel,
        nB: g.nB,
        a8A: round(g.a8A, 2),
        a8B: round(g.a8B, 2),
        p8B: round(g.p8B, 2),
        em4B: round(g.em4B, 1),
        em5B: round(g.em5B, 1),
        gapA8_A: round(g.gapA8_A, 2),
        gapA8_B: round(g.gapA8_B, 2),
        gapStatus: g.gapStatus
      })),
    attendanceBands: analysis.attendanceBands
      .filter(b => !b.suppressedB)
      .map(b => ({
        band: b.band,
        nB: b.nB,
        a8B: round(b.a8B, 2),
        p8B: round(b.p8B, 2),
        em4B: round(b.em4B, 1)
      })),
    persistentAbsenceSummary: {
      paPctA: round(analysis.paOverlap.paPctA, 1),
      paPctB: round(analysis.paOverlap.paPctB, 1),
      paPctChange: round(analysis.paOverlap.paPctDelta, 1),
      paDisadvantagedSharePct: round(analysis.paOverlap.paDisadvantagedPct, 1),
      paSenSharePct: round(analysis.paOverlap.paSenPct, 1)
    },
    borderlineCounts: {
      em4OneGradeAway: analysis.borderlineLists.em4OneAway.length,
      em5OneGradeAway: analysis.borderlineLists.em5OneAway.length,
      ebacc4OneSubjectAway: analysis.borderlineLists.ebacc4OneAway.length,
      multipleUX: analysis.borderlineLists.multipleUX.length
    },
    dataQualityCounts: {
      matchedStudents: analysis.dataQuality.matchedCount,
      leavers: analysis.dataQuality.leavers.length,
      joiners: analysis.dataQuality.joiners.length,
      noKs2InB: analysis.dataQuality.missingKs2B.length,
      unrecognisedGradeCount: analysis.dataQuality.unrecognisedGrades.length
    }
  };
}

export function buildActiveFiltersDescription(filters: SltFilters, hasEalData: boolean): string[] {
  const parts: string[] = [
    filters.cohortScope === 'matched' ? 'Matched students only' : 'All students in each snapshot'
  ];
  if (filters.excludeApConnect) parts.push('AP / Connect excluded');
  if (filters.sex !== 'ALL') parts.push(`Sex: ${filters.sex}`);
  if (filters.disadvantaged !== 'ALL') parts.push(`Disadvantaged: ${filters.disadvantaged}`);
  if (filters.sen !== 'ALL') parts.push(`SEN: ${filters.sen === 'ALL_SEN' ? 'All SEN (K+E)' : filters.sen}`);
  if (hasEalData && filters.eal !== 'ALL') parts.push(`EAL: ${filters.eal}`);
  if (filters.ethnicity !== 'ALL') parts.push(`Ethnicity: ${filters.ethnicity}`);
  if (filters.priorAttainment !== 'ALL') parts.push(`Prior attainment: ${filters.priorAttainment}`);
  if (filters.attendanceBand !== 'ALL') parts.push(`Attendance: ${filters.attendanceBand}`);
  if (filters.tutorGroup !== 'ALL') parts.push(`Tutor group: ${filters.tutorGroup}`);
  return parts;
}

export function downloadCsvFile(filename: string, headers: string[], rows: Array<Array<string | number | null | undefined>>): void {
  const escapeCell = (val: string | number | null | undefined) => {
    const s = val === null || val === undefined ? '' : String(val);
    if (s.includes(',') || s.includes('"') || s.includes('\n')) {
      return `"${s.replace(/"/g, '""')}"`;
    }
    return s;
  };
  const csv = [headers.map(escapeCell).join(','), ...rows.map(r => r.map(escapeCell).join(','))].join('\r\n');
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
