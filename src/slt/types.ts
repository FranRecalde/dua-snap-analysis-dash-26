/**
 * Strictly typed data models for the SLT Whole-School Broadsheet Analysis module.
 * All pupil data stays strictly in memory (never written to localStorage or sent to any server).
 */

export type PriorAttainmentBand = 'High' | 'Middle' | 'Low' | 'No KS2';
export type AttendanceBand = '≥ 96%' | '90–95.99%' | '< 90%' | 'Unknown';
export type CohortScope = 'matched' | 'all';

export type GradeKind = 'gcse' | 'double' | 'btec' | 'ungraded' | 'absent' | 'blank' | 'unrecognised';

export interface ParsedGrade {
  raw: string;
  normalised: string;
  kind: GradeKind;
  /** Numeric GCSE point equivalent (null for absent 'X', blank, or unrecognised) */
  points: number | null;
  /** Higher grade for Combined Science double award (e.g. 6 for '6-5'); equals points for single grades */
  higherGrade: number | null;
  /** Lower grade for Combined Science double award (e.g. 5 for '6-5'); equals points for single grades */
  lowerGrade: number | null;
  /** Counts as 2 grades for Combined Science double award threshold calculations, 1 otherwise */
  weight: 1 | 2;
  /** True if student was entered (includes U and X; excludes blank) */
  entered: boolean;
  /** True if included in grade averages (GCSE, double, BTEC, U; excludes X, blank, unrecognised) */
  countsInAverage: boolean;
  isU: boolean;
  isX: boolean;
}

export interface SltSettings {
  subjectMap: Record<string, string>;
  btecPoints: Record<string, number>;
  senLabels: {
    K: string;
    E: string;
    N: string;
  };
  residualFlagThreshold: number;
  suppressionThreshold: number;
}

export const DEFAULT_BTEC_POINTS: Record<string, number> = {
  L1P: 1.25,
  L1M: 1.5,
  L1D: 1.75,
  'L1D*': 2,
  L2P: 4,
  L2M: 5.5,
  L2D: 7,
  'L2D*': 8.5
};

export const DEFAULT_SUBJECT_MAP: Record<string, string> = {
  'GSCE Art': 'Art & Design'
};

export const DEFAULT_SLT_SETTINGS: SltSettings = {
  subjectMap: { ...DEFAULT_SUBJECT_MAP },
  btecPoints: { ...DEFAULT_BTEC_POINTS },
  senLabels: {
    K: 'SEN Support',
    E: 'EHCP',
    N: 'No SEN'
  },
  residualFlagThreshold: 0.3,
  suppressionThreshold: 5
};

export interface SupplementaryStudentInfo {
  admissionNumber: string;
  eal: 'Yes' | 'No' | null;
  extraFlags: Record<string, string>;
}

export interface SupplementaryDataset {
  fileName: string;
  hasEalColumn: boolean;
  extraFlagColumns: string[];
  byAdmissionNumber: Record<string, SupplementaryStudentInfo>;
  rowCount: number;
}

export interface UnrecognisedGradeEntry {
  admissionNumber: string;
  studentName: string;
  subject: string;
  rawValue: string;
  snapshot: 'A' | 'B';
}

export interface SltStudentRecord {
  admissionNumber: string;
  lastName: string;
  firstName: string;
  fullName: string;
  yearGroup: string;
  tutorGroup: string;
  sex: 'M' | 'F' | 'Unknown';
  attendance: number | null;
  attendanceBand: AttendanceBand;
  disadvantaged: 'Yes' | 'No';
  ethnicity: string;
  ethnicityGroup: string;
  senRaw: string;
  senStatus: string;
  senCode: 'K' | 'E' | 'N';
  ks2FineScore: number | null;
  pagBandRaw: string;
  aveScaledScore: number | null;
  priorAttainmentBand: PriorAttainmentBand;
  hasKs2: boolean;
  attainment8: number | null;
  progress8: number | null;
  ebaccAps: number | null;
  ebaccEntry: boolean;
  ebaccPass95: boolean;
  ebaccPass94: boolean;
  em5Plus: boolean;
  em4Plus: boolean;
  totalEntries: number | null;
  totalGcseEntries: number | null;
  totalNonGcseEntries: number | null;
  isApConnect: boolean;
  eal: 'Yes' | 'No' | null;
  extraFlags: Record<string, string>;
  subjects: Record<string, ParsedGrade>;
  hasAnyUX: boolean;
  uCount: number;
  xCount: number;
  /** Mean across all valid numeric subjects for this student */
  meanSubjectPoints: number | null;
  /** Subject residuals keyed by normalised subject name */
  residuals: Record<string, number>;
}

export interface SltSnapshot {
  slot: 'A' | 'B';
  label: string;
  fileName: string;
  students: SltStudentRecord[];
  subjects: string[];
  rawSubjectHeaders: string[];
  unrecognisedGrades: UnrecognisedGradeEntry[];
  matchedFixedColumns: string[];
  missingFixedColumns: string[];
  rowsRead: number;
  rowsSkipped: number;
}

export interface SltFilters {
  sex: string;
  disadvantaged: string;
  sen: string;
  eal: string;
  ethnicity: string;
  priorAttainment: string;
  attendanceBand: string;
  tutorGroup: string;
  excludeApConnect: boolean;
  cohortScope: CohortScope;
}

export const DEFAULT_SLT_FILTERS: SltFilters = {
  sex: 'ALL',
  disadvantaged: 'ALL',
  sen: 'ALL',
  eal: 'ALL',
  ethnicity: 'ALL',
  priorAttainment: 'ALL',
  attendanceBand: 'ALL',
  tutorGroup: 'ALL',
  excludeApConnect: false,
  cohortScope: 'matched'
};

export interface KpiMetric {
  key: string;
  label: string;
  valueA: number | null;
  valueB: number | null;
  delta: number | null;
  format: 'int' | 'dec1' | 'dec2' | 'signed2' | 'pct1';
  /** Higher is better unless inverse === true (e.g. % U/X) */
  inverse?: boolean;
  direction: 'up' | 'down' | 'flat' | 'na';
  rag: 'green' | 'amber' | 'red' | 'neutral';
  subtext?: string;
}

export interface KeyMessageItem {
  id: string;
  polarity: 'positive' | 'negative';
  category: string;
  headline: string;
  detail: string;
  magnitude: number;
  drillDownFilter?: {
    title: string;
    subtitle: string;
    admissionNumbers: string[];
  };
}

export interface SubjectMetricsSnapshot {
  entries: number;
  validCount: number;
  avgPoints: number | null;
  pct4Plus: number | null;
  pct44Plus: number | null;
  pct5Plus: number | null;
  pct7Plus: number | null;
  pctU: number | null;
  pctX: number | null;
  uCount: number;
  xCount: number;
  blankCount: number;
  isDoubleAward: boolean;
  avgResidual: number | null;
  residualCount: number;
}

export interface SubjectComparisonRow {
  subject: string;
  inA: boolean;
  inB: boolean;
  noComparisonAvailable: boolean;
  isDoubleAward: boolean;
  a: SubjectMetricsSnapshot;
  b: SubjectMetricsSnapshot;
  avgPointsDelta: number | null;
  pct4PlusDelta: number | null;
  pct5PlusDelta: number | null;
  pct7PlusDelta: number | null;
  residualDelta: number | null;
  residualFlagged: boolean;
  groupResidualsB: Record<string, { n: number; value: number | null; suppressed: boolean }>;
  groupResidualsA: Record<string, { n: number; value: number | null; suppressed: boolean }>;
  studentIdsB: string[];
  studentIdsA: string[];
}

export interface GroupGapRow {
  dimension: 'disadvantaged' | 'sex' | 'sen' | 'eal' | 'ethnicity' | 'priorAttainment';
  dimensionLabel: string;
  groupLabel: string;
  comparatorLabel: string;
  isComparator: boolean;
  nA: number;
  nB: number;
  suppressedA: boolean;
  suppressedB: boolean;
  a8A: number | null;
  a8B: number | null;
  a8Delta: number | null;
  p8A: number | null;
  p8B: number | null;
  p8Delta: number | null;
  p8CountB: number;
  em4A: number | null;
  em4B: number | null;
  em5A: number | null;
  em5B: number | null;
  ebaccApsA: number | null;
  ebaccApsB: number | null;
  attA: number | null;
  attB: number | null;
  /** Gap = group A8 - comparator A8 (negative means group trails comparator) */
  gapA8_A: number | null;
  gapA8_B: number | null;
  gapA8Change: number | null;
  gapP8_A: number | null;
  gapP8_B: number | null;
  gapStatus: 'Closing' | 'Widening' | 'Stable' | 'Comparator' | 'Suppressed' | 'N/A';
  studentIdsB: string[];
}

export interface HeatmapCell {
  subject: string;
  groupKey: string;
  n: number;
  suppressed: boolean;
  avgGrade: number | null;
  residual: number | null;
  studentIds: string[];
}

export interface MatchedStudentComparison {
  admissionNumber: string;
  a: SltStudentRecord;
  b: SltStudentRecord;
  a8Delta: number | null;
  p8Delta: number | null;
  attDelta: number | null;
  subjectsImproved: number;
  subjectsMaintained: number;
  subjectsDropped: number;
  a8BandA: string;
  a8BandB: string;
  emTierA: string;
  emTierB: string;
  oneAwayEm4: boolean;
  oneAwayEm4Reason: string;
  oneAwayEm5: boolean;
  oneAwayEm5Reason: string;
  oneAwayEbacc4: boolean;
  oneAwayEbacc4Reason: string;
  multipleUX: boolean;
  multipleUXDetail: string;
}

export interface TransitionMatrix {
  title: string;
  bands: string[];
  /** cells[rowAIndex][colBIndex] = admissionNumbers */
  cells: string[][][];
  rowTotals: number[];
  colTotals: number[];
  total: number;
}

export interface AttendanceBandRow {
  band: AttendanceBand;
  nA: number;
  nB: number;
  suppressedA: boolean;
  suppressedB: boolean;
  a8A: number | null;
  a8B: number | null;
  a8Delta: number | null;
  p8A: number | null;
  p8B: number | null;
  p8Delta: number | null;
  em4B: number | null;
  em5B: number | null;
  studentIdsB: string[];
}

export interface PaOverlapSummary {
  paCountA: number;
  paPctA: number | null;
  paCountB: number;
  paPctB: number | null;
  paPctDelta: number | null;
  newlyPaIds: string[];
  recoveredFromPaIds: string[];
  persistentPaIds: string[];
  paDisadvantagedCount: number;
  paDisadvantagedPct: number | null;
  paSenCount: number;
  paSenPct: number | null;
  paBothDisadvAndSenCount: number;
  paStudentIdsB: string[];
}

export interface TutorGroupRow {
  tutorGroup: string;
  isApConnect: boolean;
  mappingType: 'exact' | 'matched-baseline' | 'none';
  nB: number;
  nA: number;
  suppressed: boolean;
  a8B: number | null;
  a8A: number | null;
  a8Delta: number | null;
  p8B: number | null;
  p8A: number | null;
  p8Delta: number | null;
  em4B: number | null;
  em4Delta: number | null;
  em5B: number | null;
  em5Delta: number | null;
  ebaccApsB: number | null;
  attB: number | null;
  attDelta: number | null;
  uxPctB: number | null;
  studentIdsB: string[];
}

export interface ScatterPoint {
  admissionNumber: string;
  label: string;
  x: number;
  y: number;
  snapshot: 'A' | 'B';
  disadvantaged: 'Yes' | 'No';
  sex: string;
  senStatus: string;
  priorAttainmentBand: PriorAttainmentBand;
  attendanceBand: AttendanceBand;
  tutorGroup: string;
}

export interface HistogramBin {
  label: string;
  min: number;
  max: number;
  countA: number;
  countB: number;
  studentIdsA: string[];
  studentIdsB: string[];
}

export interface ApConnectImpact {
  apCountA: number;
  apCountB: number;
  a8AllB: number | null;
  a8ExclApB: number | null;
  a8Diff: number | null;
  p8AllB: number | null;
  p8ExclApB: number | null;
  p8Diff: number | null;
  em4AllB: number | null;
  em4ExclApB: number | null;
  em4Diff: number | null;
  em5AllB: number | null;
  em5ExclApB: number | null;
  em5Diff: number | null;
  attAllB: number | null;
  attExclApB: number | null;
  attDiff: number | null;
}

export interface DataQualityReport {
  matchedCount: number;
  leavers: SltStudentRecord[];
  joiners: SltStudentRecord[];
  missingKs2A: SltStudentRecord[];
  missingKs2B: SltStudentRecord[];
  subjectIssues: Array<{
    subject: string;
    xA: number;
    xB: number;
    blankA: number;
    blankB: number;
    onlyIn: 'both' | 'A' | 'B';
  }>;
  singleSnapshotSubjects: Array<{ subject: string; presentIn: 'A' | 'B' }>;
  unrecognisedGrades: UnrecognisedGradeEntry[];
}

export interface SltAnalysisResult {
  snapshotALabel: string;
  snapshotBLabel: string;
  hasEalData: boolean;
  extraFlagColumns: string[];
  filterOptions: {
    ethnicities: string[];
    tutorGroups: string[];
    senOptions: string[];
  };
  studentsA: SltStudentRecord[];
  studentsB: SltStudentRecord[];
  matchedPairs: MatchedStudentComparison[];
  studentLookupB: Record<string, SltStudentRecord>;
  studentLookupA: Record<string, SltStudentRecord>;
  kpis: KpiMetric[];
  noKs2ExcludedCountA: number;
  noKs2ExcludedCountB: number;
  p8CountA: number;
  p8CountB: number;
  apImpact: ApConnectImpact;
  keyMessages: {
    positives: KeyMessageItem[];
    negatives: KeyMessageItem[];
  };
  subjects: SubjectComparisonRow[];
  groupGaps: GroupGapRow[];
  heatmapGroups: Array<{ key: string; label: string }>;
  heatmapCells: HeatmapCell[];
  ks2ScatterA: ScatterPoint[];
  ks2ScatterB: ScatterPoint[];
  p8Histogram: HistogramBin[];
  p8ByPriorAndGroup: Array<{
    band: PriorAttainmentBand;
    all: { n: number; p8B: number | null; p8A: number | null; suppressed: boolean };
    disadvantaged: { n: number; p8B: number | null; suppressed: boolean };
    nonDisadvantaged: { n: number; p8B: number | null; suppressed: boolean };
    sen: { n: number; p8B: number | null; suppressed: boolean };
    male: { n: number; p8B: number | null; suppressed: boolean };
    female: { n: number; p8B: number | null; suppressed: boolean };
  }>;
  a8TransitionMatrix: TransitionMatrix;
  emTransitionMatrix: TransitionMatrix;
  biggestImproversByA8: MatchedStudentComparison[];
  biggestDeclinersByA8: MatchedStudentComparison[];
  biggestDeclinersByDrops: MatchedStudentComparison[];
  borderlineLists: {
    em4OneAway: MatchedStudentComparison[];
    em5OneAway: MatchedStudentComparison[];
    ebacc4OneAway: MatchedStudentComparison[];
    multipleUX: MatchedStudentComparison[];
  };
  attendanceBands: AttendanceBandRow[];
  attendanceScatterB: ScatterPoint[];
  paOverlap: PaOverlapSummary;
  tutorGroups: TutorGroupRow[];
  dataQuality: DataQualityReport;
}

export interface DrillDownContext {
  title: string;
  subtitle: string;
  admissionNumbers: string[];
  snapshot?: 'A' | 'B' | 'both';
}

export interface SltPptxSlideSelection {
  title: boolean;
  kpis: boolean;
  keyMessages: boolean;
  subjectComparison: boolean;
  subjectResiduals: boolean;
  gapDisadvantaged: boolean;
  gapSex: boolean;
  gapSen: boolean;
  gapEal: boolean;
  gapPriorAttainment: boolean;
  heatmap: boolean;
  progressScatter: boolean;
  studentMovement: boolean;
  borderlineSummary: boolean;
  includeBorderlineNames: boolean;
  attendance: boolean;
  dataQuality: boolean;
  suggestedQuestions: boolean;
}

export const DEFAULT_SLT_PPTX_SELECTION: SltPptxSlideSelection = {
  title: true,
  kpis: true,
  keyMessages: true,
  subjectComparison: true,
  subjectResiduals: true,
  gapDisadvantaged: true,
  gapSex: true,
  gapSen: true,
  gapEal: false,
  gapPriorAttainment: true,
  heatmap: true,
  progressScatter: true,
  studentMovement: true,
  borderlineSummary: true,
  includeBorderlineNames: false,
  attendance: true,
  dataQuality: true,
  suggestedQuestions: true
};

export interface SltPdfReportSelection {
  coverAndContents: boolean;
  executiveSummary: boolean;
  subjectAnalysis: boolean;
  subjectResiduals: boolean;
  groupGaps: boolean;
  progressPrior: boolean;
  studentMovement: boolean;
  borderlines: boolean;
  attendance: boolean;
  tutorGroups: boolean;
  nextSteps: boolean;
  dataQuality: boolean;
  includeCharts: boolean;
  includeStudentLists: boolean;
  orientation: 'portrait' | 'landscape';
}

export const DEFAULT_SLT_PDF_SELECTION: SltPdfReportSelection = {
  coverAndContents: true,
  executiveSummary: true,
  subjectAnalysis: true,
  subjectResiduals: true,
  groupGaps: true,
  progressPrior: true,
  studentMovement: true,
  borderlines: true,
  attendance: true,
  tutorGroups: true,
  nextSteps: true,
  dataQuality: true,
  includeCharts: true,
  includeStudentLists: false,
  orientation: 'portrait'
};

