/**
 * Raising Attainment Plan (RAP) Word (.docx) Export Generator
 * Browser-only, in-memory only. Reuses existing snapshot parser and comparison endpoints.
 * No AI at runtime; nothing is sent to any server.
 */

import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  WidthType,
  AlignmentType,
  BorderStyle,
  ShadingType,
  HeadingLevel,
  VerticalAlign,
  HighlightColor
} from 'docx';
import { cleanText, buildNameKey, formatUKDate } from './parser.js';
import { parseAttendance } from './stats.js';

// Word Styling Constants — matched to DESIGN.md ("British Academy Modern")
// Fonts: Montserrat (headings & table headers) + Inter (body & table cells)
const FONT_HEADING = 'Montserrat';
const FONT_BODY = 'Inter';
const BODY_SIZE = 21; // 10.5pt in half-points
const TABLE_SIZE = 18; // 9pt in half-points for wide 9-column A4 tables
const COMPACT_TABLE_SIZE = 19; // 9.5pt for standard tables
const HEADING1_SIZE = 26; // 13pt
const HEADING2_SIZE = 22; // 11pt
const COLOR_PRIMARY = '23451E'; // Heritage Forest Green (primary)
const COLOR_ACCENT = '3A5D33'; // Academic Forest Green (primary-container)
const COLOR_TEXT = '1C2421'; // Deep Slate Charcoal (on-surface / secondary)
const COLOR_MUTED = '43483F'; // On-Surface Variant
const COLOR_HEADER_BG = 'E9EFE9'; // Soft Forest Tint (academic badge / table header)
const COLOR_SUBTLE_BG = 'F8F9FA'; // Surface Stone zebra striping
const COLOR_BORDER = 'B8BABB'; // Calibrated neutral stone border

// A4 Portrait in twips (210mm x 297mm)
const A4_WIDTH_TWIPS = 11906;
const A4_HEIGHT_TWIPS = 16838;
const PAGE_MARGIN_TWIPS = 900; // ~1.59 cm margins -> 10,106 twips usable content width

export const MOCK_SLOTS = {
  Y10_MOCK: 'y10_mock',
  Y11_MOCK_1: 'y11_mock_1',
  Y11_MOCK_2: 'y11_mock_2'
};

export const MOCK_SLOT_LABELS = {
  [MOCK_SLOTS.Y10_MOCK]: 'Y10 Mock',
  [MOCK_SLOTS.Y11_MOCK_1]: 'Y11 Mock 1',
  [MOCK_SLOTS.Y11_MOCK_2]: 'Y11 Mock 2'
};

export const RAP_ACTION_QUESTIONS = [
  '1. Detail any successes from the data including the actions you took that you feel had a significant positive impact.',
  '2. Detail any themes or trends from the QLA and identify actions you will take e.g. adaptation of the long-term plan, adaptation of the homework plan? Does this point to staff gaps in knowledge? How will you address these?',
  '3. Detail any classes that are under-performing and identify actions that you will take to address underperformance.',
  '4. Identify students in each class that are either underperforming, performing poorly in this subject vs other subjects or have made little progress between mocks and ensure class teachers have these students identified on their IP sheet. What actions will you support class teachers to take with these students?',
  '5. Identify which groups of students (e.g. 3 to 4 boundary or Grade 9s) you will target for intervention and state which students will be invited. What will be delivered in the interventions?',
  '6. What do you need from Senior Leaders to support raising attainment in your subject?',
  '7. Are there any group or staffing moves needed?'
];

function round1(val) {
  if (val === null || val === undefined || Number.isNaN(val)) return null;
  return Math.round(val * 10) / 10;
}

function round2(val) {
  if (val === null || val === undefined || Number.isNaN(val)) return null;
  return Math.round(val * 100) / 100;
}

export function formatPct1(val) {
  if (val === null || val === undefined || Number.isNaN(val)) return '';
  return `${round1(val).toFixed(1)}%`;
}

export function formatAps2(val) {
  if (val === null || val === undefined || Number.isNaN(val)) return '';
  return round2(val).toFixed(2);
}

/**
 * Formats signed numbers with explicit + or typographic minus (−) sign (used in tables).
 */
export function formatSigned(val, decimals = 2, suffix = '') {
  if (val === null || val === undefined || Number.isNaN(val)) return '';
  const rounded = decimals === 1 ? round1(val) : round2(val);
  const absStr = Math.abs(rounded).toFixed(decimals);
  if (rounded > 0) return `+${absStr}${suffix}`;
  if (rounded < 0) return `\u2212${absStr}${suffix}`;
  return `0.${'0'.repeat(decimals)}${suffix}`;
}

/**
 * Formats signed numbers with explicit + or ASCII hyphen-minus (-) for RAP action prose.
 */
function formatActionSigned(val, decimals = 2, suffix = '') {
  if (val === null || val === undefined || Number.isNaN(val)) return '';
  const rounded = decimals === 1 ? round1(val) : round2(val);
  const absStr = Math.abs(rounded).toFixed(decimals);
  if (rounded > 0) return `+${absStr}${suffix}`;
  if (rounded < 0) return `-${absStr}${suffix}`;
  return `0.${'0'.repeat(decimals)}${suffix}`;
}

/**
 * Returns the default next assessment name given the current mock slot.
 */
export function getDefaultNextAssessment(currentSlot) {
  if (currentSlot === MOCK_SLOTS.Y10_MOCK) return 'Y11 Mock 1';
  if (currentSlot === MOCK_SLOTS.Y11_MOCK_2) return 'GCSE exams';
  return 'Mock 2';
}

/**
 * Normalises the 4 user-configurable RAP action settings. Never invents staff initials.
 */
export function normalizeActionSettings(actionSettings = {}, currentSlot = MOCK_SLOTS.Y11_MOCK_1) {
  const leadRaw = cleanText(actionSettings?.leadInitials ?? '');
  const leadInitials = leadRaw || 'HOD';

  const rawOther = Array.isArray(actionSettings?.otherStaffInitials)
    ? actionSettings.otherStaffInitials.join(',')
    : String(actionSettings?.otherStaffInitials ?? '');
  const otherStaffList = rawOther
    .split(/[,;]+/)
    .map(s => cleanText(s))
    .filter(Boolean);

  const parsedWeek = Number.parseInt(String(actionSettings?.startWeek ?? ''), 10);
  const startWeek = Number.isFinite(parsedWeek) && parsedWeek >= 1 && parsedWeek <= 52 ? parsedWeek : 3;

  const nextRaw = cleanText(actionSettings?.nextAssessment ?? '');
  const nextAssessment = nextRaw || getDefaultNextAssessment(currentSlot);

  return {
    leadInitials,
    otherStaffInitials: otherStaffList.join(', '),
    otherStaffList,
    startWeek,
    nextAssessment
  };
}

/**
 * Extracts distinct non-empty subjects from one or more snapshots.
 */
export function getAvailableSubjects(currentRecords = [], baselineRecords = []) {
  const seen = new Map();
  for (const r of [...(currentRecords || []), ...(baselineRecords || [])]) {
    const subj = cleanText(r?.subject);
    if (!subj) continue;
    const key = subj.toLowerCase();
    if (!seen.has(key)) seen.set(key, subj);
  }
  return Array.from(seen.values()).sort((a, b) => a.localeCompare(b));
}

/**
 * Filters records for the chosen subject (returns all if no subject is selected or records have no subject field).
 */
export function filterRecordsBySubject(records = [], selectedSubject = '') {
  const list = Array.isArray(records) ? records : [];
  const target = cleanText(selectedSubject).toLowerCase();
  if (!target || target === 'all' || target === 'all subjects') return list;

  const hasAnySubject = list.some(r => cleanText(r?.subject) !== '');
  if (!hasAnySubject) return list;

  return list.filter(r => cleanText(r?.subject).toLowerCase() === target);
}

/**
 * Preserves school class label without academic year suffix (e.g. "11A/Hi3", "10/Hi1").
 */
export function cleanRapClassName(record) {
  const raw = cleanText(record?.rawClass || record?.activeClass || record?.className || '');
  if (!raw) return 'Unassigned';
  return raw.replace(/\s*\([^)]*\)\s*$/, '').trim() || raw;
}

/**
 * Extracts the set code from a class label so baseline and current classes match across years.
 * Example: "10/Hi1 (25/26)" -> "hi1", "11A/Hi1" -> "hi1", "11 Hi2" -> "hi2".
 */
export function extractClassSetCode(classLabel) {
  const cleaned = cleanText(classLabel).replace(/\s*\([^)]*\)\s*$/, '').trim();
  if (!cleaned) return '';

  if (cleaned.includes('/')) {
    const parts = cleaned.split('/').map(p => p.trim()).filter(Boolean);
    if (parts.length > 0) {
      return parts[parts.length - 1].replace(/\s+/g, '').toLowerCase();
    }
  }

  const tokens = cleaned.split(/\s+/).filter(Boolean);
  if (tokens.length > 1) {
    return tokens[tokens.length - 1].replace(/[^a-z0-9]/gi, '').toLowerCase();
  }

  // Fallback for compact labels like "10Hi1" or "11AHi1"
  const stripped = cleaned.replace(/^\d{1,2}[A-Za-z]?(?=[A-Za-z]{2,}\d+)/, '');
  return stripped.replace(/[^a-z0-9]/gi, '').toLowerCase();
}

/**
 * Extracts the short human-readable class code preserving original case.
 * Example: "11A/Hi3" -> "Hi3", "10/Hi1 (25/26)" -> "Hi1".
 */
export function shortRapClassName(classLabel) {
  const cleaned = cleanText(classLabel).replace(/\s*\([^)]*\)\s*$/, '').trim();
  if (!cleaned) return 'Unassigned';

  if (cleaned.includes('/')) {
    const parts = cleaned.split('/').map(p => p.trim()).filter(Boolean);
    if (parts.length > 0) return parts[parts.length - 1];
  }

  const tokens = cleaned.split(/\s+/).filter(Boolean);
  if (tokens.length > 1) {
    return tokens[tokens.length - 1];
  }

  const stripped = cleaned.replace(/^\d{1,2}[A-Za-z]?(?=[A-Za-z]{2,}\d+)/, '');
  return stripped || cleaned;
}

/**
 * Detects which RAP column slot ("y10_mock", "y11_mock_1", "y11_mock_2") a snapshot belongs to
 * from its snapshot name, file name, and dominant year group.
 */
export function detectSingleMockSlot(snapshot) {
  if (!snapshot) return null;
  const combined = `${snapshot.snapshotName || ''} ${snapshot.label || ''} ${snapshot.fileName || ''}`.toLowerCase();

  // Explicit Year 11 Mock 2 / Mock 2 cues
  if (/(?:y|yr|year)\s*11.*?(?:mock|m)\s*2\b/i.test(combined) || /\bmocks?\s*2\b/i.test(combined)) {
    if (/(?:y|yr|year)\s*10\b/i.test(combined) && !/(?:y|yr|year)\s*11\b/i.test(combined)) {
      return MOCK_SLOTS.Y10_MOCK;
    }
    return MOCK_SLOTS.Y11_MOCK_2;
  }

  // Explicit Year 11 Mock 1 cues
  if (/(?:y|yr|year)\s*11.*?(?:mock|m)\s*1\b/i.test(combined)) {
    return MOCK_SLOTS.Y11_MOCK_1;
  }

  // Explicit Year 10 cues
  if (/(?:y|yr|year)\s*10\b/i.test(combined)) {
    return MOCK_SLOTS.Y10_MOCK;
  }

  // Explicit Year 11 without mock number
  if (/(?:y|yr|year)\s*11\b/i.test(combined)) {
    if (/\b2\b/.test(combined) && !/\b1\b/.test(combined)) {
      return MOCK_SLOTS.Y11_MOCK_2;
    }
    return MOCK_SLOTS.Y11_MOCK_1;
  }

  // Inspect dominant year group in records
  const records = Array.isArray(snapshot.records) ? snapshot.records : [];
  let y10Count = 0;
  let y11Count = 0;
  for (const r of records) {
    const yg = cleanText(r?.yearGroup).replace(/\D/g, '');
    if (yg === '10') y10Count++;
    else if (yg === '11') y11Count++;
  }
  if (y10Count > y11Count && y10Count > 0) {
    return MOCK_SLOTS.Y10_MOCK;
  }
  if (y11Count > y10Count && y11Count > 0) {
    return /\bmocks?\s*2\b/i.test(combined) ? MOCK_SLOTS.Y11_MOCK_2 : MOCK_SLOTS.Y11_MOCK_1;
  }

  if (/\bmocks?\s*1\b/i.test(combined)) {
    return MOCK_SLOTS.Y11_MOCK_1;
  }

  return null;
}

/**
 * Resolves non-colliding baseline and current mock slots from snapshot metadata.
 */
export function resolveMockSlots(baselineSnapshot, currentSnapshot, overrides = {}) {
  let baseSlot = overrides.baselineSlot || detectSingleMockSlot(baselineSnapshot);
  let currSlot = overrides.currentSlot || detectSingleMockSlot(currentSnapshot);

  if (!baselineSnapshot) {
    return {
      baselineSlot: null,
      currentSlot: currSlot || MOCK_SLOTS.Y11_MOCK_1
    };
  }

  if (!baseSlot && !currSlot) {
    return {
      baselineSlot: MOCK_SLOTS.Y10_MOCK,
      currentSlot: MOCK_SLOTS.Y11_MOCK_1
    };
  }

  if (!baseSlot) {
    baseSlot = currSlot === MOCK_SLOTS.Y11_MOCK_2 ? MOCK_SLOTS.Y11_MOCK_1 : MOCK_SLOTS.Y10_MOCK;
  }
  if (!currSlot) {
    currSlot = baseSlot === MOCK_SLOTS.Y11_MOCK_1 ? MOCK_SLOTS.Y11_MOCK_2 : MOCK_SLOTS.Y11_MOCK_1;
  }

  // Ensure baseline and current do not collide on the same column
  if (baseSlot === currSlot) {
    if (currSlot === MOCK_SLOTS.Y10_MOCK) {
      currSlot = MOCK_SLOTS.Y11_MOCK_1;
    } else if (currSlot === MOCK_SLOTS.Y11_MOCK_1) {
      baseSlot = MOCK_SLOTS.Y10_MOCK;
    } else {
      baseSlot = MOCK_SLOTS.Y11_MOCK_1;
    }
  }

  return { baselineSlot: baseSlot, currentSlot: currSlot };
}

function isSatRecord(r) {
  return Boolean(r && !r.isNotSat && typeof r.points === 'number' && !Number.isNaN(r.points));
}

function getEffectiveEstimate(r) {
  if (!r || r.isEstimateMissing) return null;
  if (typeof r.estimate === 'number' && !Number.isNaN(r.estimate) && r.estimate > 0) {
    return r.estimate;
  }
  return null;
}

function getEffectiveProgress(r) {
  const est = getEffectiveEstimate(r);
  if (est === null || !isSatRecord(r)) return null;
  if (typeof r.progress === 'number' && !Number.isNaN(r.progress)) {
    return r.progress;
  }
  return r.points - est;
}

/**
 * Computes RAP summary metrics with exact RAP precision:
 * - 4+, 5+, 7+: % of sat students with Points >= grade, to 1 d.p.
 * - APS: mean Points, to 2 d.p.
 * - Progress: mean Progress (only students with Estimate > 0), to 2 d.p.
 */
export function computeRapMetrics(records = []) {
  const list = Array.isArray(records) ? records : [];
  const sat = list.filter(isSatRecord);
  const satCount = sat.length;
  const sendCount = list.filter(isSenKE).length;

  if (satCount === 0) {
    return {
      totalCount: list.length,
      satCount: 0,
      count4Plus: 0,
      count5Plus: 0,
      count7Plus: 0,
      uCount: 0,
      sendCount,
      pct4Plus: null,
      pct5Plus: null,
      pct7Plus: null,
      aps: null,
      estimatedAps: null,
      progress: null,
      progressCount: 0
    };
  }

  const count4 = sat.filter(r => r.points >= 4).length;
  const count5 = sat.filter(r => r.points >= 5).length;
  const count7 = sat.filter(r => r.points >= 7).length;
  const uCount = sat.filter(r => r.isU || String(r.result).toUpperCase() === 'U' || r.points === 0).length;
  const sumPoints = sat.reduce((acc, r) => acc + r.points, 0);

  const estimateValues = sat
    .map(getEffectiveEstimate)
    .filter(v => v !== null && !Number.isNaN(v));
  const estimatedAps =
    estimateValues.length > 0
      ? round2(estimateValues.reduce((acc, v) => acc + v, 0) / estimateValues.length)
      : null;

  const progressValues = sat
    .map(getEffectiveProgress)
    .filter(v => v !== null && !Number.isNaN(v));
  const progressCount = progressValues.length;
  const sumProgress = progressValues.reduce((acc, v) => acc + v, 0);

  return {
    totalCount: list.length,
    satCount,
    count4Plus: count4,
    count5Plus: count5,
    count7Plus: count7,
    uCount,
    sendCount,
    pct4Plus: round1((count4 / satCount) * 100),
    pct5Plus: round1((count5 / satCount) * 100),
    pct7Plus: round1((count7 / satCount) * 100),
    aps: round2(sumPoints / satCount),
    estimatedAps,
    progress: progressCount > 0 ? round2(sumProgress / progressCount) : null,
    progressCount
  };
}

/**
 * Computes Current minus Baseline metric differences.
 */
export function computeRapMetricDiff(baselineMetrics, currentMetrics) {
  if (!baselineMetrics || !currentMetrics || baselineMetrics.satCount === 0 || currentMetrics.satCount === 0) {
    return { pct4Plus: null, pct5Plus: null, pct7Plus: null, aps: null, progress: null };
  }
  return {
    pct4Plus:
      currentMetrics.pct4Plus !== null && baselineMetrics.pct4Plus !== null
        ? round1(currentMetrics.pct4Plus - baselineMetrics.pct4Plus)
        : null,
    pct5Plus:
      currentMetrics.pct5Plus !== null && baselineMetrics.pct5Plus !== null
        ? round1(currentMetrics.pct5Plus - baselineMetrics.pct5Plus)
        : null,
    pct7Plus:
      currentMetrics.pct7Plus !== null && baselineMetrics.pct7Plus !== null
        ? round1(currentMetrics.pct7Plus - baselineMetrics.pct7Plus)
        : null,
    aps:
      currentMetrics.aps !== null && baselineMetrics.aps !== null
        ? round2(currentMetrics.aps - baselineMetrics.aps)
        : null,
    progress:
      currentMetrics.progress !== null && baselineMetrics.progress !== null
        ? round2(currentMetrics.progress - baselineMetrics.progress)
        : null
  };
}

/**
 * Matches students across snapshots strictly by Admission Number (falling back to nameKey
 * only when admission numbers are absent on a record).
 */
export function matchStudentsByAdmissionNumber(baselineRecords = [], currentRecords = []) {
  const baseList = Array.isArray(baselineRecords) ? baselineRecords : [];
  const currList = Array.isArray(currentRecords) ? currentRecords : [];

  const baseByAdm = new Map();
  const baseByName = new Map();
  baseList.forEach((rec, idx) => {
    const adm = cleanText(rec?.admissionNumber);
    if (adm && !baseByAdm.has(adm)) {
      baseByAdm.set(adm, { rec, idx });
    }
    const nk = rec?.nameKey || buildNameKey(rec?.surname, rec?.firstName);
    if (nk && !baseByName.has(nk)) {
      baseByName.set(nk, { rec, idx });
    }
  });

  const matchedBaseIndices = new Set();
  const matchedPairs = [];
  const baselineByCurrentRecord = new Map();
  const joinedRecords = [];

  for (const currRec of currList) {
    const adm = cleanText(currRec?.admissionNumber);
    let hit = null;

    if (adm && baseByAdm.has(adm)) {
      const candidate = baseByAdm.get(adm);
      if (!matchedBaseIndices.has(candidate.idx)) {
        hit = candidate;
      }
    } else if (!adm) {
      const nk = currRec?.nameKey || buildNameKey(currRec?.surname, currRec?.firstName);
      if (nk && baseByName.has(nk)) {
        const candidate = baseByName.get(nk);
        if (!matchedBaseIndices.has(candidate.idx)) {
          hit = candidate;
        }
      }
    }

    if (hit) {
      matchedBaseIndices.add(hit.idx);
      matchedPairs.push({ baselineRecord: hit.rec, currentRecord: currRec });
      baselineByCurrentRecord.set(currRec, hit.rec);
    } else {
      joinedRecords.push(currRec);
    }
  }

  const leftRecords = baseList.filter((_, idx) => !matchedBaseIndices.has(idx));

  return {
    matchedPairs,
    baselineByCurrentRecord,
    joinedRecords,
    leftRecords
  };
}

function formatStudentDisplayName(r, hideNames = false) {
  const first = cleanText(r?.firstName);
  const last = cleanText(r?.surname);
  if (hideNames) {
    const fi = first ? first.charAt(0).toUpperCase() : '';
    const li = last ? last.charAt(0).toUpperCase() : '';
    const adm = cleanText(r?.admissionNumber);
    const initials = `${fi}${li}`.trim() || 'ST';
    return adm ? `${initials} (#${adm.slice(-3)})` : initials;
  }
  return `${first} ${last}`.trim() || cleanText(r?.name) || 'Unnamed student';
}

function formatSenShort(senValue) {
  const s = cleanText(senValue).toLowerCase();
  if (s === 'k' || s.includes('support')) return 'K';
  if (s === 'e' || s.includes('ehcp')) return 'E';
  return 'N';
}

function isSenKE(r) {
  const code = formatSenShort(r?.sen);
  return code === 'K' || code === 'E';
}

function isMale(r) {
  const s = cleanText(r?.sex).toLowerCase();
  return s === 'm' || s === 'male';
}

function isFemale(r) {
  const s = cleanText(r?.sex).toLowerCase();
  return s === 'f' || s === 'female';
}

function getStudentIdentityKey(r) {
  const adm = cleanText(r?.admissionNumber);
  if (adm) return `adm:${adm}`;
  return `name:${r?.nameKey || buildNameKey(r?.surname, r?.firstName)}`;
}

function compareAdmissionNumbers(a, b) {
  const aAdm = cleanText(a?.admissionNumber);
  const bAdm = cleanText(b?.admissionNumber);
  return aAdm.localeCompare(bAdm, undefined, { numeric: true, sensitivity: 'base' });
}

function formatAttendanceCell(r) {
  const num = parseAttendance(r?.attendance);
  if (num === null) return { text: '—', numeric: null, lowAttendance: false };
  const lowAttendance = num < 90;
  return {
    text: `${num.toFixed(1)}%${lowAttendance ? ' (Attendance)' : ''}`,
    numeric: num,
    lowAttendance
  };
}

function formatResultGrade(r) {
  if (!r || r.isNotSat) return '—';
  if (r.isU || String(r.result).toUpperCase() === 'U') return 'U';
  if (r.displayResult) return String(r.displayResult);
  if (r.result !== '' && r.result !== null && r.result !== undefined) return String(r.result);
  if (typeof r.points === 'number') return String(r.points);
  return '—';
}

/**
 * Builds the complete structured RAP analysis data object from Baseline and Current snapshots.
 * Pure, deterministic, zero AI, zero network.
 */
export function buildRapData({
  baselineSnapshot = null,
  currentSnapshot,
  selectedSubject = '',
  qlaData = null,
  mockSlotOverrides = {},
  actionSettings = {},
  hideNames = false,
  ukDateToday = formatUKDate(new Date())
}) {
  if (!currentSnapshot || !Array.isArray(currentSnapshot.records) || currentSnapshot.records.length === 0) {
    throw new Error('Upload a Current data snapshot before exporting a RAP.');
  }

  const availableSubjects = getAvailableSubjects(currentSnapshot.records, baselineSnapshot?.records || []);
  const subjectLabel =
    cleanText(selectedSubject) ||
    (availableSubjects.length === 1 ? availableSubjects[0] : availableSubjects[0] || 'Subject');

  const currRecords = filterRecordsBySubject(currentSnapshot.records, subjectLabel);
  const baseRecords = baselineSnapshot
    ? filterRecordsBySubject(baselineSnapshot.records || [], subjectLabel)
    : [];

  if (currRecords.length === 0) {
    throw new Error(`No student records found for subject "${subjectLabel}" in the current snapshot.`);
  }

  const hasBaseline = baseRecords.length > 0;
  const { baselineSlot, currentSlot } = resolveMockSlots(
    hasBaseline ? { ...baselineSnapshot, records: baseRecords } : null,
    { ...currentSnapshot, records: currRecords },
    mockSlotOverrides
  );

  // 1. Data Summary metrics
  const currentMetrics = computeRapMetrics(currRecords);
  const baselineMetrics = hasBaseline ? computeRapMetrics(baseRecords) : null;
  const overallDiff = hasBaseline ? computeRapMetricDiff(baselineMetrics, currentMetrics) : null;

  // Match students across snapshots by Admission Number
  const { matchedPairs, baselineByCurrentRecord, joinedRecords, leftRecords } = hasBaseline
    ? matchStudentsByAdmissionNumber(baseRecords, currRecords)
    : { matchedPairs: [], baselineByCurrentRecord: new Map(), joinedRecords: [], leftRecords: [] };

  const matchedBaselineMetrics = hasBaseline
    ? computeRapMetrics(matchedPairs.map(p => p.baselineRecord))
    : null;
  const matchedCurrentMetrics = hasBaseline
    ? computeRapMetrics(matchedPairs.map(p => p.currentRecord))
    : null;

  const matchedLine = hasBaseline
    ? `Matched students only (in both snapshots): 4+ ${formatPct1(matchedBaselineMetrics.pct4Plus)} → ${formatPct1(matchedCurrentMetrics.pct4Plus)}, APS ${formatAps2(matchedBaselineMetrics.aps)} → ${formatAps2(matchedCurrentMetrics.aps)}. ${joinedRecords.length} students joined and ${leftRecords.length} left since the baseline.`
    : 'No baseline snapshot uploaded: showing current snapshot figures only.';

  // 2. Subject Target Students
  // Table A: Closest to a grade 5 (currently grade 3 or 4)
  const eligibleA = currRecords.filter(r => isSatRecord(r) && (r.points === 4 || r.points === 3));
  const sortedA = [...eligibleA].sort((a, b) => {
    // Grade 4 before grade 3
    if (b.points !== a.points) return b.points - a.points;
    // Within each grade, highest Estimate first; Estimate 0 / missing goes LAST
    const aEst = getEffectiveEstimate(a);
    const bEst = getEffectiveEstimate(b);
    if (aEst === null && bEst !== null) return 1;
    if (bEst === null && aEst !== null) return -1;
    if (aEst !== null && bEst !== null && bEst !== aEst) return bEst - aEst;
    // Admission Number tie-breaker for deterministic order
    return compareAdmissionNumbers(a, b);
  });
  const topA = sortedA.slice(0, 10);

  // Table B: Furthest below estimate (underperforming) — Estimate > 0 ONLY
  const eligibleB = currRecords.filter(r => getEffectiveEstimate(r) !== null && getEffectiveProgress(r) !== null);
  const sortedB = [...eligibleB].sort((a, b) => {
    const aProg = getEffectiveProgress(a);
    const bProg = getEffectiveProgress(b);
    if (aProg !== bProg) return aProg - bProg; // Most negative first
    if (a.points !== b.points) return a.points - b.points;
    return compareAdmissionNumbers(a, b);
  });
  const topB = sortedB.slice(0, 10);

  const keysInA = new Set(topA.map(getStudentIdentityKey));
  const keysInB = new Set(topB.map(getStudentIdentityKey));
  const keysInBoth = new Set([...keysInA].filter(k => keysInB.has(k)));

  const buildTargetRow = (rec) => {
    const idKey = getStudentIdentityKey(rec);
    const baseRec = baselineByCurrentRecord.get(rec) || null;
    const est = getEffectiveEstimate(rec);
    const prog = getEffectiveProgress(rec);
    const att = formatAttendanceCell(rec);
    const inBothLists = keysInBoth.has(idKey);
    const baseDisplayName = formatStudentDisplayName(rec, hideNames);

    return {
      idKey,
      admissionNumber: cleanText(rec.admissionNumber),
      plainName: baseDisplayName,
      nameCell: inBothLists ? `${baseDisplayName} (Both lists)` : baseDisplayName,
      className: cleanRapClassName(rec),
      currentGrade: formatResultGrade(rec),
      currentPoints: rec.points,
      baselineGrade: baseRec ? formatResultGrade(baseRec) : '—',
      estimate: est,
      estimateCell: est !== null ? est.toFixed(1) : '—',
      gapTo5: isSatRecord(rec) ? Math.max(0, round1(5 - rec.points)) : null,
      progress: prog,
      progressCell: prog !== null ? formatSigned(prog, 2) : '—',
      attendanceNumeric: att.numeric,
      attendanceCell: att.text,
      lowAttendance: att.lowAttendance,
      pp: rec.disadvantaged === 'Yes' ? 'Yes' : 'No',
      sen: formatSenShort(rec.sen),
      inBothLists
    };
  };

  const tableA = {
    title: 'Closest to a grade 5 (currently grade 3 or 4)',
    totalEligible: eligibleA.length,
    rows: topA.map(buildTargetRow),
    note:
      eligibleA.length < 10
        ? `Note: Only ${eligibleA.length} eligible ${eligibleA.length === 1 ? 'student is' : 'students are'} currently on grade 3 or 4.`
        : ''
  };

  const tableB = {
    title: 'Furthest below estimate (underperforming)',
    totalEligible: eligibleB.length,
    rows: topB.map(buildTargetRow),
    note:
      eligibleB.length < 10
        ? `Note: Only ${eligibleB.length} eligible ${eligibleB.length === 1 ? 'student has' : 'students have'} a KS2 estimate above 0.`
        : ''
  };

  // 3. Class Breakdown Table (matching baseline classes by set code)
  const baselineBySetCode = new Map();
  if (hasBaseline) {
    for (const r of baseRecords) {
      const code = extractClassSetCode(cleanRapClassName(r));
      if (!code) continue;
      if (!baselineBySetCode.has(code)) baselineBySetCode.set(code, []);
      baselineBySetCode.get(code).push(r);
    }
  }

  const currentClassMap = new Map();
  for (const r of currRecords) {
    const cls = cleanRapClassName(r);
    if (!currentClassMap.has(cls)) currentClassMap.set(cls, []);
    currentClassMap.get(cls).push(r);
  }

  const classRows = Array.from(currentClassMap.entries())
    .sort(([a], [b]) => a.localeCompare(b, undefined, { numeric: true }))
    .map(([className, recs]) => {
      const currM = computeRapMetrics(recs);
      const setCode = extractClassSetCode(className);
      const matchedBaseRecs = setCode && baselineBySetCode.has(setCode) ? baselineBySetCode.get(setCode) : null;
      const baseM = matchedBaseRecs ? computeRapMetrics(matchedBaseRecs) : null;
      const vsBaselineAps =
        baseM && baseM.aps !== null && currM.aps !== null ? round2(currM.aps - baseM.aps) : null;
      const vsBaselineProgress =
        baseM && baseM.progress !== null && currM.progress !== null
          ? round2(currM.progress - baseM.progress)
          : null;
      const pct4PlusDelta =
        baseM && baseM.pct4Plus !== null && currM.pct4Plus !== null
          ? round1(currM.pct4Plus - baseM.pct4Plus)
          : null;
      const pct5PlusDelta =
        baseM && baseM.pct5Plus !== null && currM.pct5Plus !== null
          ? round1(currM.pct5Plus - baseM.pct5Plus)
          : null;

      return {
        className,
        shortName: shortRapClassName(className),
        setCode,
        totalCount: recs.length,
        satCount: currM.satCount,
        uCount: currM.uCount,
        sendCount: currM.sendCount,
        sendPct: recs.length > 0 ? round1((currM.sendCount / recs.length) * 100) : 0,
        pct4Plus: currM.pct4Plus,
        pct5Plus: currM.pct5Plus,
        pct7Plus: currM.pct7Plus,
        aps: currM.aps,
        estimatedAps: currM.estimatedAps,
        progress: currM.progress,
        baselineAps: baseM ? baseM.aps : null,
        baselineProgress: baseM ? baseM.progress : null,
        baselinePct4Plus: baseM ? baseM.pct4Plus : null,
        baselinePct5Plus: baseM ? baseM.pct5Plus : null,
        vsBaselineAps,
        vsBaselineProgress,
        pct4PlusDelta,
        pct5PlusDelta,
        isHighestSend: false,
        isWeakestAtBaseline: false
      };
    });

  // Mark highest SEND concentration class and weakest baseline class (used only for action prose)
  if (classRows.length >= 2) {
    const maxSendCount = Math.max(...classRows.map(c => c.sendCount));
    if (maxSendCount > 0) {
      const topSendClasses = classRows.filter(c => c.sendCount === maxSendCount);
      if (topSendClasses.length === 1) {
        topSendClasses[0].isHighestSend = true;
      } else {
        const maxSendPct = Math.max(...topSendClasses.map(c => c.sendPct));
        const topPct = topSendClasses.filter(c => c.sendPct === maxSendPct);
        if (topPct.length === 1) topPct[0].isHighestSend = true;
      }
    }
    const withBaseAps = classRows.filter(c => c.baselineAps !== null);
    if (withBaseAps.length >= 2) {
      const minBaseAps = Math.min(...withBaseAps.map(c => c.baselineAps));
      const weakestBase = withBaseAps.filter(c => c.baselineAps === minBaseAps);
      if (weakestBase.length === 1) weakestBase[0].isWeakestAtBaseline = true;
    }
  }

  // Demographic comparison table: PP vs non-PP, SEN (K or E) vs no SEN, M vs F
  const groupSpecs = [
    { key: 'pp', label: 'PP (Disadvantaged)', actionLabel: 'PP', filter: r => r.disadvantaged === 'Yes' },
    { key: 'non_pp', label: 'Non-PP', actionLabel: 'Non-PP', filter: r => r.disadvantaged !== 'Yes' },
    { key: 'sen', label: 'SEN (K or E)', actionLabel: 'SEN', filter: isSenKE },
    { key: 'no_sen', label: 'No SEN', actionLabel: 'No SEN', filter: r => !isSenKE(r) },
    { key: 'male', label: 'Male (M)', actionLabel: 'Boys', filter: isMale },
    { key: 'female', label: 'Female (F)', actionLabel: 'Girls', filter: isFemale }
  ];

  const groupComparisonRows = groupSpecs.map(spec => {
    const currM = computeRapMetrics(currRecords.filter(spec.filter));
    const baseM = hasBaseline ? computeRapMetrics(baseRecords.filter(spec.filter)) : null;
    return {
      key: spec.key,
      label: spec.label,
      actionLabel: spec.actionLabel,
      satCount: currM.satCount,
      pct4Plus: currM.pct4Plus,
      pct5Plus: currM.pct5Plus,
      pct7Plus: currM.pct7Plus,
      aps: currM.aps,
      progress: currM.progress,
      baselineAps: baseM ? baseM.aps : null,
      baselineProgress: baseM ? baseM.progress : null,
      baselinePct4Plus: baseM ? baseM.pct4Plus : null,
      baselinePct5Plus: baseM ? baseM.pct5Plus : null,
      apsDelta: baseM && baseM.aps !== null && currM.aps !== null ? round2(currM.aps - baseM.aps) : null,
      progressDelta:
        baseM && baseM.progress !== null && currM.progress !== null
          ? round2(currM.progress - baseM.progress)
          : null,
      pct4PlusDelta:
        baseM && baseM.pct4Plus !== null && currM.pct4Plus !== null
          ? round1(currM.pct4Plus - baseM.pct4Plus)
          : null,
      pct5PlusDelta:
        baseM && baseM.pct5Plus !== null && currM.pct5Plus !== null
          ? round1(currM.pct5Plus - baseM.pct5Plus)
          : null
    };
  });

  const normalizedSettings = normalizeActionSettings(actionSettings, currentSlot);
  const currentSlotLabel = MOCK_SLOT_LABELS[currentSlot];
  const baselineSlotLabel = baselineSlot ? MOCK_SLOT_LABELS[baselineSlot] : '';

  // 4. Deterministic Suggested Actions (Head of Department style, zero AI, zero network)
  const suggestedActions = generateRapSuggestedActions({
    currentMetrics,
    baselineMetrics,
    overallDiff,
    classRows,
    groupComparisonRows,
    matchedPairs,
    tableA,
    tableB,
    currRecords,
    qlaData,
    hasBaseline,
    currentSlotLabel,
    baselineSlotLabel,
    actionSettings: normalizedSettings,
    hideNames
  });

  const currentSnapshotDisplay =
    cleanText(currentSnapshot.snapshotName) ||
    currentSlotLabel ||
    cleanText(currentSnapshot.fileName) ||
    'Current Mock';
  const baselineSnapshotDisplay = hasBaseline
    ? cleanText(baselineSnapshot.snapshotName) ||
      baselineSlotLabel ||
      cleanText(baselineSnapshot.fileName) ||
      'Baseline Mock'
    : '';

  return {
    subject: subjectLabel,
    ukDateToday,
    currentSlot,
    baselineSlot,
    currentSlotLabel,
    baselineSlotLabel,
    currentSnapshotDisplay,
    baselineSnapshotDisplay,
    hasBaseline,
    actionSettings: normalizedSettings,
    dataSummary: {
      baseline: baselineMetrics,
      current: currentMetrics,
      diff: overallDiff,
      matchedLine,
      matchedCount: matchedPairs.length,
      joinedCount: joinedRecords.length,
      leftCount: leftRecords.length
    },
    tableA,
    tableB,
    classRows,
    groupComparisonRows,
    suggestedActions
  };
}

/**
 * Generates deterministic Head of Department action text for the 7 RAP questions.
 * Direct, evidence-first, British English, bulleted, zero AI, zero network calls.
 */
export function generateRapSuggestedActions({
  currentMetrics,
  overallDiff = null,
  classRows,
  groupComparisonRows,
  matchedPairs,
  tableA,
  tableB,
  currRecords,
  qlaData,
  hasBaseline,
  baselineSlotLabel = 'baseline',
  actionSettings = {},
  hideNames = false
}) {
  const settings = normalizeActionSettings(actionSettings);
  const lead = settings.leadInitials;
  const otherStaff = settings.otherStaffList;
  const startWeek = settings.startWeek;
  const nextAssessment = settings.nextAssessment;
  const allStaffStr = otherStaff.length > 0 ? [lead, ...otherStaff].join(', ') : lead;
  const groupBLead = otherStaff.length > 0 ? otherStaff[0] : '[add staff initials]';
  const groupCLead = otherStaff.length > 1 ? otherStaff[1] : otherStaff[0] || lead;
  const baselineRef = baselineSlotLabel || 'the baseline';

  const byGroupKey = new Map(groupComparisonRows.map(g => [g.key, g]));
  const girls = byGroupKey.get('female');
  const boys = byGroupKey.get('male');
  const pp = byGroupKey.get('pp');
  const nonPp = byGroupKey.get('non_pp');
  const sen = byGroupKey.get('sen');

  // ==========================================
  // Q1: Successes from the data & actions taken
  // ==========================================
  const q1Lines = [];
  const rankedClasses = [...classRows]
    .filter(c => c.aps !== null)
    .sort((a, b) => {
      if (b.aps !== a.aps) return b.aps - a.aps;
      if ((b.pct5Plus ?? -1) !== (a.pct5Plus ?? -1)) return (b.pct5Plus ?? -1) - (a.pct5Plus ?? -1);
      return (b.progress ?? -99) - (a.progress ?? -99);
    });

  const strongestClass = rankedClasses[0] || null;
  if (strongestClass) {
    const progPart =
      strongestClass.progress !== null ? `, progress ${formatActionSigned(strongestClass.progress, 2)}` : '';
    let line = `• ${strongestClass.shortName} is the strongest group (APS ${formatAps2(strongestClass.aps)}, ${formatPct1(strongestClass.pct5Plus)} at 5+${progPart}).`;
    const otherClose = rankedClasses
      .slice(1)
      .filter(c => c.progress !== null && c.progress >= -0.35);
    if (otherClose.length > 0) {
      const closeDesc = otherClose
        .map(c => `${c.shortName} (APS ${formatAps2(c.aps)}, progress ${formatActionSigned(c.progress, 2)})`)
        .join(', ');
      line += ` Close to estimate: ${closeDesc}.`;
    }
    q1Lines.push(line);
  }

  if (hasBaseline) {
    const improvedClasses = classRows.filter(
      c =>
        (c.vsBaselineAps !== null && c.vsBaselineAps > 0) ||
        (c.vsBaselineProgress !== null && c.vsBaselineProgress > 0)
    );
    if (improvedClasses.length > 0) {
      const clsStr = improvedClasses
        .map(c => {
          const bits = [];
          if (c.vsBaselineAps !== null && c.vsBaselineAps > 0) {
            bits.push(
              `APS ${formatAps2(c.baselineAps)} to ${formatAps2(c.aps)} (${formatActionSigned(c.vsBaselineAps, 2)})`
            );
          }
          if (c.vsBaselineProgress !== null && c.vsBaselineProgress > 0) {
            bits.push(
              `progress ${formatActionSigned(c.baselineProgress, 2)} to ${formatActionSigned(c.progress, 2)} (${formatActionSigned(c.vsBaselineProgress, 2)})`
            );
          }
          return `${c.shortName} (${bits.join('; ')})`;
        })
        .join(', ');
      q1Lines.push(`• Outcomes moved forward since ${baselineRef} in ${clsStr}.`);
    }
  }

  // Gender & disadvantaged (PP) comparison using "v" and "percentage points"
  const gapSentences = [];
  if (girls?.satCount > 0 && boys?.satCount > 0 && girls.aps !== null && boys.aps !== null) {
    const apsDiff = round2(girls.aps - boys.aps);
    const pct4Diff =
      girls.pct4Plus !== null && boys.pct4Plus !== null ? round1(girls.pct4Plus - boys.pct4Plus) : null;
    if (Math.abs(apsDiff) < 0.05) {
      gapSentences.push(
        `Girls and boys are broadly level (girls APS ${formatAps2(girls.aps)} v boys ${formatAps2(boys.aps)}${pct4Diff !== null ? `; 4+ ${formatPct1(girls.pct4Plus)} v ${formatPct1(boys.pct4Plus)}, a gap of ${Math.abs(pct4Diff).toFixed(1)} percentage points` : ''}).`
      );
    } else if (apsDiff > 0) {
      gapSentences.push(
        `Girls are ahead of boys (girls APS ${formatAps2(girls.aps)} v boys ${formatAps2(boys.aps)}${pct4Diff !== null ? `; 4+ ${formatPct1(girls.pct4Plus)} v ${formatPct1(boys.pct4Plus)}, ${Math.abs(pct4Diff).toFixed(1)} percentage points ${pct4Diff >= 0 ? 'ahead' : 'behind'}` : ''}).`
      );
    } else {
      gapSentences.push(
        `Boys are ahead of girls (boys APS ${formatAps2(boys.aps)} v girls ${formatAps2(girls.aps)}${pct4Diff !== null ? `; 4+ ${formatPct1(boys.pct4Plus)} v ${formatPct1(girls.pct4Plus)}, ${Math.abs(pct4Diff).toFixed(1)} percentage points ${pct4Diff <= 0 ? 'ahead' : 'behind'}` : ''}).`
      );
    }
  }

  if (pp?.satCount > 0 && nonPp?.satCount > 0 && pp.aps !== null && nonPp.aps !== null) {
    const ppApsDiff = round2(pp.aps - nonPp.aps);
    const pp4Diff =
      pp.pct4Plus !== null && nonPp.pct4Plus !== null ? round1(pp.pct4Plus - nonPp.pct4Plus) : null;
    if (Math.abs(ppApsDiff) <= 0.25) {
      gapSentences.push(
        `The disadvantaged gap is narrow (PP APS ${formatAps2(pp.aps)} v non PP ${formatAps2(nonPp.aps)}${pp4Diff !== null ? `; 4+ ${formatPct1(pp.pct4Plus)} v ${formatPct1(nonPp.pct4Plus)}, ${Math.abs(pp4Diff).toFixed(1)} percentage points` : ''}).`
      );
    } else if (ppApsDiff > 0) {
      gapSentences.push(
        `PP students are ahead of non PP peers (PP APS ${formatAps2(pp.aps)} v non PP ${formatAps2(nonPp.aps)}${pp4Diff !== null ? `; 4+ ${formatPct1(pp.pct4Plus)} v ${formatPct1(nonPp.pct4Plus)}, ${Math.abs(pp4Diff).toFixed(1)} percentage points ahead` : ''}).`
      );
    } else {
      gapSentences.push(
        `PP students trail non PP peers (PP APS ${formatAps2(pp.aps)} v non PP ${formatAps2(nonPp.aps)}${pp4Diff !== null ? `; 4+ ${formatPct1(pp.pct4Plus)} v ${formatPct1(nonPp.pct4Plus)}, ${Math.abs(pp4Diff).toFixed(1)} percentage points behind` : ''}).`
      );
    }
  }

  if (hasBaseline && sen?.satCount > 0 && sen.apsDelta !== null && sen.apsDelta > 0) {
    gapSentences.push(
      `SEN students moved up from ${formatAps2(sen.baselineAps)} to ${formatAps2(sen.aps)} APS (${formatActionSigned(sen.apsDelta, 2)}) since ${baselineRef}.`
    );
  }

  if (gapSentences.length > 0) {
    q1Lines.push(`• ${gapSentences.join(' ')}`);
  }

  if (hasBaseline) {
    const bigRisers = matchedPairs
      .filter(p => isSatRecord(p.baselineRecord) && isSatRecord(p.currentRecord))
      .map(p => ({
        name: formatStudentDisplayName(p.currentRecord, hideNames),
        baseGrade: formatResultGrade(p.baselineRecord),
        currGrade: formatResultGrade(p.currentRecord),
        gain: p.currentRecord.points - p.baselineRecord.points,
        adm: cleanText(p.currentRecord.admissionNumber)
      }))
      .filter(s => s.gain >= 2)
      .sort((a, b) => (b.gain !== a.gain ? b.gain - a.gain : a.adm.localeCompare(b.adm, undefined, { numeric: true })));

    if (bigRisers.length > 0) {
      const riserList = bigRisers
        .map(s => `${s.name} (${s.baseGrade} to ${s.currGrade}, +${s.gain})`)
        .join(', ');
      q1Lines.push(
        `• ${bigRisers.length} ${bigRisers.length === 1 ? 'student' : 'students'} rose by two or more grades since ${baselineRef}: ${riserList}.`
      );
    } else {
      q1Lines.push(
        `• No matched students rose by two or more grades since ${baselineRef}; [add specific teaching routine that held outcomes steady].`
      );
    }
  } else {
    q1Lines.push(
      '• Single snapshot loaded with no baseline comparison; [add specific teaching routines that drove the strongest class results].'
    );
  }

  q1Lines.push(
    `• Action: share the model practice and marking routines from ${strongestClass ? strongestClass.shortName : 'the strongest group'} in department briefing, led by ${lead}, in week ${startWeek} for one half-term. Checked by ${lead} through book looks in week ${startWeek + 3}.`
  );
  const q1 = q1Lines.join('\n');

  // ==========================================
  // Q2: QLA themes or trends (NEVER invent QLA figures)
  // ==========================================
  const q2Lines = [];
  let qlaWeakest = [];
  let qlaStrongest = null;
  if (qlaData && Array.isArray(qlaData.papers) && qlaData.papers.length > 0) {
    const topicScores = [];
    for (const paper of qlaData.papers) {
      for (const q of paper.questions || []) {
        const scores = (paper.students || [])
          .filter(s => s.status === 'present')
          .map(s => s.marks?.[q.key])
          .filter(v => typeof v === 'number' && !Number.isNaN(v));
        if (scores.length > 0 && q.maxMarks > 0) {
          const avgPct = round1((scores.reduce((a, b) => a + b, 0) / (scores.length * q.maxMarks)) * 100);
          topicScores.push({
            label: cleanText(q.topic || q.label || q.key),
            paper: paper.paper,
            avgPct
          });
        }
      }
    }
    topicScores.sort((a, b) => a.avgPct - b.avgPct);
    qlaWeakest = topicScores.slice(0, 3);
    qlaStrongest = topicScores.length > 1 ? topicScores[topicScores.length - 1] : null;
  }

  if (qlaWeakest.length > 0) {
    const weakList = qlaWeakest.map(w => `${w.label} (${w.avgPct.toFixed(1)}%)`).join('; ');
    const spreadNote =
      qlaStrongest && qlaStrongest.avgPct > qlaWeakest[0].avgPct
        ? ` Strongest area was ${qlaStrongest.label} (${qlaStrongest.avgPct.toFixed(1)}%), a spread of ${(qlaStrongest.avgPct - qlaWeakest[0].avgPct).toFixed(1)} percentage points.`
        : '';
    q2Lines.push(`• Weakest QLA tasks across the cohort: ${weakList}.${spreadNote}`);
    q2Lines.push(
      `• Long-term plan and homework are being adapted to put deliberate practice on ${qlaWeakest[0].label}${qlaWeakest[1] ? ` and ${qlaWeakest[1].label}` : ''} into weekly Do Nows and homework ahead of ${nextAssessment}.`
    );
    q2Lines.push(
      `• Staff knowledge check: review class-by-class scores on ${qlaWeakest[0].label} to separate cohort gaps from class-specific gaps; [add any staff CPD needed].`
    );
    q2Lines.push(
      `• Action: reteach ${qlaWeakest[0].label} using live mark-scheme modelling across all classes, led by ${allStaffStr}, from week ${startWeek} for six weeks. Scores recorded on a single tracker held by ${lead} and checked in week ${startWeek + 5}.`
    );
  } else {
    q2Lines.push(
      '• No QLA file was loaded into this export. Add the lowest-scoring exam tasks and facility figures before submitting: [add QLA % for lowest-scoring task] and [add QLA % for second lowest-scoring task].'
    );
    q2Lines.push(
      `• Long-term plan and homework: [add topic or exam task to build into Do Nows and weekly homework] ahead of ${nextAssessment}.`
    );
    q2Lines.push(
      '• Staff subject knowledge: [state whether gaps are cohort-wide or class-specific, and note any staff CPD needed].'
    );
    q2Lines.push(
      `• Action: reteach [add priority QLA task] using live mark-scheme modelling across all classes, led by ${allStaffStr}, from week ${startWeek} for six weeks. Checked by ${lead} via a timed checkpoint in week ${startWeek + 5} logged on the department tracker.`
    );
  }
  const q2 = q2Lines.join('\n');

  // ==========================================
  // Q3: Under-performing classes (same trigger: Progress < -0.5 OR APS > 1.0 below subject average)
  // ==========================================
  const subjectAvgAps = currentMetrics.aps;
  const flaggedClasses = classRows
    .filter(c => {
      const lowProg = c.progress !== null && c.progress < -0.5;
      const lowAps = c.aps !== null && subjectAvgAps !== null && subjectAvgAps - c.aps > 1.0;
      return lowProg || lowAps;
    })
    .sort((a, b) => (a.progress ?? 0) - (b.progress ?? 0));

  const q3Lines = [];
  if (flaggedClasses.length > 0) {
    for (const c of flaggedClasses) {
      let summary = `• ${c.className}: APS ${formatAps2(c.aps)}, ${formatPct1(c.pct4Plus)} at 4+, ${formatPct1(c.pct5Plus)} at 5+`;
      if (c.progress !== null) {
        summary += `, progress ${formatActionSigned(c.progress, 2)}`;
      }
      if (c.estimatedAps !== null) {
        summary += `, against an estimated APS of ${formatAps2(c.estimatedAps)}`;
      }
      summary += '.';
      if (c.uCount > 0) {
        summary += ` ${c.uCount} of the ${c.satCount} students recorded a U.`;
      }
      if (c.isHighestSend && c.sendCount > 0) {
        summary += ` ${c.sendCount} of the ${c.totalCount} students are SEND, the highest concentration in the year group.`;
      }
      if (c.isWeakestAtBaseline && hasBaseline) {
        summary += ` The gap predates ${baselineRef}.`;
      } else if (hasBaseline && c.vsBaselineAps !== null && c.vsBaselineAps < 0) {
        summary += ` APS fell ${Math.abs(c.vsBaselineAps).toFixed(2)} grades since ${baselineRef} (${formatAps2(c.baselineAps)} to ${formatAps2(c.aps)}).`;
      }
      q3Lines.push(summary);

      q3Lines.push(
        `• Action: SLT drop-in to ${c.shortName} first, with feedback focused on ratio, cold-call checks and guided practice, arranged by ${lead} in week ${startWeek} for two weeks. Feedback actions logged by ${lead} and reviewed in week ${startWeek + 2}.`
      );
      q3Lines.push(
        `• Action: weekly check-in with the ${c.shortName} class teacher in coaching against the group tracker, with a book look and shared reteach plan for the lowest-scoring topics, led by ${lead}, from week ${startWeek} to ${nextAssessment}. Checked weekly by ${lead}.`
      );
    }
  } else {
    q3Lines.push(
      `• No class has progress below -0.50 or APS more than 1.00 below the subject average (${formatAps2(subjectAvgAps)}).`
    );
    q3Lines.push(
      `• Action: keep fortnightly book looks and learning walks running across all classes, led by ${lead}, from week ${startWeek} to ${nextAssessment}. Findings logged on the department QA tracker held by ${lead}.`
    );
  }
  const q3 = q3Lines.join('\n');

  // ==========================================
  // Q4: Underperforming students by class + attendance vs learning diagnosis
  // ==========================================
  const q4Lines = [];
  const satWithEst = currRecords.filter(r => isSatRecord(r) && getEffectiveEstimate(r) !== null);
  const twoBelowStudents = satWithEst.filter(r => {
    const prog = getEffectiveProgress(r);
    return prog !== null && prog <= -2.0;
  });
  const underperformingTableB = tableB.rows.filter(r => r.progress !== null && r.progress < 0);
  const allUStudents = currRecords.filter(
    r => isSatRecord(r) && (r.isU || String(r.result).toUpperCase() === 'U' || r.points === 0)
  );
  const uHighAtt = allUStudents.filter(r => {
    const att = parseAttendance(r.attendance);
    return att !== null && att >= 89;
  });
  const uLowAtt = allUStudents.filter(r => {
    const att = parseAttendance(r.attendance);
    return att !== null && att < 90;
  });
  const lowAttTableB = underperformingTableB.filter(r => r.lowAttendance);

  if (underperformingTableB.length > 0 || twoBelowStudents.length > 0) {
    if (twoBelowStudents.length > 0) {
      q4Lines.push(
        `• ${twoBelowStudents.length} ${twoBelowStudents.length === 1 ? 'student' : 'students'} scored two full grades or more below estimate. All are now on their class teacher's IP sheet.`
      );
    } else {
      q4Lines.push(
        `• ${underperformingTableB.length} ${underperformingTableB.length === 1 ? 'student' : 'students'} in Table B are furthest below estimate. All are now on their class teacher's IP sheet.`
      );
    }

    const byShortClass = new Map();
    for (const row of underperformingTableB) {
      const shortCls = shortRapClassName(row.className);
      if (!byShortClass.has(shortCls)) byShortClass.set(shortCls, []);
      byShortClass.get(shortCls).push(row);
    }
    for (const [shortCls, rows] of Array.from(byShortClass.entries()).sort(([a], [b]) =>
      a.localeCompare(b, undefined, { numeric: true })
    )) {
      const studentList = rows
        .map(r => `${r.plainName} (${r.currentGrade} v ${r.estimate !== null ? r.estimate.toFixed(2) : '—'})`)
        .join(', ');
      q4Lines.push(`• ${shortCls}: ${studentList}.`);
    }

    if (allUStudents.length > 0) {
      const hasHave = uHighAtt.length === 1 ? 'has' : 'have';
      if (uHighAtt.length > 0 && uLowAtt.length > 0) {
        q4Lines.push(
          `• ${allUStudents.length} ${allUStudents.length === 1 ? 'student' : 'students'} recorded U. ${uHighAtt.length} of these ${hasHave} attendance of 89% or above, which does not look like a learning problem. For the low-attendance students this is an attendance issue first.`
        );
      } else if (uHighAtt.length > 0) {
        q4Lines.push(
          `• ${allUStudents.length} ${allUStudents.length === 1 ? 'student' : 'students'} recorded U. ${uHighAtt.length} of these ${hasHave} attendance of 89% or above, which does not look like a learning problem.`
        );
      } else if (uLowAtt.length > 0) {
        q4Lines.push(
          `• ${allUStudents.length} ${allUStudents.length === 1 ? 'student' : 'students'} recorded U, all with attendance under 90%: this is an attendance issue first.`
        );
      } else {
        q4Lines.push(
          `• ${allUStudents.length} ${allUStudents.length === 1 ? 'student' : 'students'} recorded U; verify attendance before setting academic catch-up.`
        );
      }
    }

    if (lowAttTableB.length > 0) {
      const lowNames = lowAttTableB
        .map(r => `${r.plainName} (${r.attendanceNumeric.toFixed(1)}%)`)
        .join(', ');
      q4Lines.push(
        `• Attendance under 90% affects ${lowAttTableB.length} Table B ${lowAttTableB.length === 1 ? 'student' : 'students'} (${lowNames}): this is an attendance issue first.`
      );
      q4Lines.push(
        `• Action: submit attendance referrals and issue missed-lesson catch-up packs for low-attendance students, led by class teachers (${allStaffStr}), from week ${startWeek} for six weeks. Attendance and pack completion checked fortnightly by ${lead}.`
      );
    }

    q4Lines.push(
      `• Action: place all listed students on seating-plan priority with cold-call checks, guided starts on extended tasks and a weekly homework check, led by class teachers (${allStaffStr}), from week ${startWeek} to ${nextAssessment}. IP sheets and books checked every two weeks by ${lead}.`
    );
  } else {
    q4Lines.push('• No eligible underperforming students with KS2 estimates above 0 were identified.');
    q4Lines.push(
      `• Action: audit class IP sheets after the next half-term checkpoint, led by ${lead}, in week ${startWeek + 4} for one week. Checked by ${lead} on the department tracker.`
    );
  }
  const q4 = q4Lines.join('\n');

  // ==========================================
  // Q5: Intervention groups (labelled parts + exact projections + monitoring)
  // ==========================================
  const q5Lines = [];
  if (tableA.rows.length > 0) {
    const nA = tableA.rows.length;
    const nOn4 = tableA.rows.filter(r => r.currentPoints === 4).length;
    const nOn3 = tableA.rows.filter(r => r.currentPoints === 3).length;
    const convertCount = nOn4 > 0 ? nOn4 : nA;
    const projectedPct5 =
      currentMetrics.satCount > 0
        ? round1(((currentMetrics.count5Plus + convertCount) / currentMetrics.satCount) * 100)
        : null;
    const namesA = tableA.rows
      .map(r => `${r.plainName} (${shortRapClassName(r.className)}, grade ${r.currentGrade})`)
      .join(', ');

    q5Lines.push(`• Group A: closing the gap to grade 5. ${nA} students led by ${lead}: ${namesA}.`);
    const gradeMix =
      nOn4 > 0 && nOn3 > 0
        ? `${nOn4} are on a grade 4 and ${nOn3} on a grade 3`
        : nOn4 > 0
          ? `all ${nOn4} are on a grade 4`
          : `all ${nOn3} are on a grade 3`;
    const projectionStr =
      projectedPct5 !== null
        ? ` Converting the ${convertCount} ${nOn4 > 0 ? 'on a grade 4' : 'in this group'} moves 5+ from ${formatPct1(currentMetrics.pct5Plus)} to roughly ${formatPct1(projectedPct5)}.`
        : '';
    q5Lines.push(`• Why these ${nA}: ${gradeMix}, ranked by highest KS2 estimate.${projectionStr}`);
    q5Lines.push(
      `• Delivered: after school, from week ${startWeek}, twelve weeks. [add content: the tasks that carry the most marks]. Each session ends with one timed task marked to the mark scheme.`
    );
    q5Lines.push(
      `• Action: run Group A weekly after school, led by ${lead}, from week ${startWeek} for twelve weeks. Scores recorded on a single tracker held by ${lead}, targeting 5+ to move from ${formatPct1(currentMetrics.pct5Plus)} to ${projectedPct5 !== null ? formatPct1(projectedPct5) : '[add target %]'} by ${nextAssessment}.`
    );
  } else {
    q5Lines.push('• Group A: no students are currently on grade 3 or 4 for grade 4 to 5 boundary intervention.');
  }

  if (underperformingTableB.length > 0) {
    const nB = underperformingTableB.length;
    const progValsB = underperformingTableB.map(r => r.progress).filter(v => v !== null && !Number.isNaN(v));
    const avgGapB =
      progValsB.length > 0 ? round2(progValsB.reduce((acc, v) => acc + v, 0) / progValsB.length) : null;
    const standoutB = underperformingTableB[0];
    const namesB = underperformingTableB
      .map(
        r =>
          `${r.plainName} (${shortRapClassName(r.className)}, ${r.currentGrade} v ${r.estimate !== null ? r.estimate.toFixed(2) : '—'})`
      )
      .join(', ');
    const progressWorsened = hasBaseline && overallDiff?.progress !== null && overallDiff.progress < 0;

    q5Lines.push(`• Group B: furthest below estimate. ${nB} students led by ${groupBLead}: ${namesB}.`);
    q5Lines.push(
      `• Why these ${nB}: average progress is ${avgGapB !== null ? formatActionSigned(avgGapB, 2) : 'below estimate'}, led by ${standoutB.plainName} (${standoutB.currentGrade} v ${standoutB.estimate !== null ? standoutB.estimate.toFixed(2) : '—'}).${progressWorsened ? ' So this group is not optional.' : ''}`
    );
    q5Lines.push(
      `• Delivered: small-group reteach and scaffolded exam writing, from week ${startWeek}, twelve weeks. [add content: core knowledge retrieval and guided exam tasks]. Each session ends with one timed task marked to the mark scheme.`
    );
    q5Lines.push(
      `• Action: run Group B weekly, led by ${groupBLead}, from week ${startWeek} for twelve weeks. Tracker reviewed fortnightly by ${lead}, targeting average progress to narrow from ${avgGapB !== null ? formatActionSigned(avgGapB, 2) : '[add start]'} to better than -0.50 by ${nextAssessment}.`
    );
  }

  const grade6Students = currRecords
    .filter(r => isSatRecord(r) && r.points === 6)
    .sort((a, b) => {
      const aEst = getEffectiveEstimate(a);
      const bEst = getEffectiveEstimate(b);
      if (aEst === null && bEst !== null) return 1;
      if (bEst === null && aEst !== null) return -1;
      if (aEst !== null && bEst !== null && bEst !== aEst) return bEst - aEst;
      return compareAdmissionNumbers(a, b);
    });
  if (grade6Students.length > 0) {
    const names6 = grade6Students
      .map(r => `${formatStudentDisplayName(r, hideNames)} (${shortRapClassName(cleanRapClassName(r))})`)
      .join(', ');
    const projectedPct7 =
      currentMetrics.satCount > 0
        ? round1(((currentMetrics.count7Plus + grade6Students.length) / currentMetrics.satCount) * 100)
        : null;
    q5Lines.push(
      `• Group C: grade 6 to grade 7 stretch. ${grade6Students.length} ${grade6Students.length === 1 ? 'student' : 'students'} led by ${groupCLead}: ${names6}.`
    );
    q5Lines.push(
      `• Why these ${grade6Students.length}: currently on a grade 6, one grade below 7+.${projectedPct7 !== null ? ` Converting them moves 7+ from ${formatPct1(currentMetrics.pct7Plus)} to roughly ${formatPct1(projectedPct7)}.` : ''}`
    );
    q5Lines.push(
      `• Delivered: fortnightly top-band judgement and mark-scheme modelling, from week ${startWeek + 1}, ten weeks. [add content: high-tariff evaluative tasks].`
    );
  }

  q5Lines.push(
    `• How I will know the interventions have happened and worked: attendance register and weekly timed-task marks recorded on a single tracker held by ${lead}, reviewed in week ${startWeek + 4} and at ${nextAssessment}. The measure is movement on that task, not attendance.`
  );
  const q5 = q5Lines.join('\n');

  // ==========================================
  // Q6: Senior Leaders support (First person: "I need ...", "Please allow ...")
  // ==========================================
  const q6Lines = [];
  const severeAbsenceTableB = tableB.rows.filter(
    r => r.attendanceNumeric !== null && r.attendanceNumeric < 80
  );
  if (severeAbsenceTableB.length >= 3) {
    const names = severeAbsenceTableB
      .map(r => `${r.plainName} (${r.attendanceNumeric.toFixed(1)}%)`)
      .join(', ');
    q6Lines.push(
      `• I need pastoral and attendance team support for the ${severeAbsenceTableB.length} Table B students with attendance under 80% (${names}): this is an attendance issue first.`
    );
  } else if (lowAttTableB.length > 0) {
    q6Lines.push(
      `• I need joined-up attendance follow-up for the ${lowAttTableB.length} Table B ${lowAttTableB.length === 1 ? 'student' : 'students'} below 90% attendance so catch-up sessions are attended.`
    );
  }

  if (flaggedClasses.length > 0) {
    q6Lines.push(
      `• I need an SLT drop-in to ${flaggedClasses.map(c => c.shortName).join(' and ')} in week ${startWeek} so lesson feedback is agreed early.`
    );
  }

  q6Lines.push(
    `• Please allow for subject specific exam teaching in department meetings from week ${startWeek} to ${nextAssessment} so the team can co-plan mark-scheme modelling.`
  );
  q6Lines.push(
    `• I need clarity on after-school intervention clashes and rooming by week ${startWeek} to avoid issues with student attendance at Group A and Group B.`
  );
  q6Lines.push(
    `• Action: confirm SLT drop-in dates, attendance referrals and protected department meeting time, agreed by ${lead} with line manager in week ${startWeek} for this half-term. Reviewed at line management in week ${startWeek + 4}.`
  );
  const q6 = q6Lines.join('\n');

  // ==========================================
  // Q7: Group or staffing moves needed (same threshold: bestClass.progress - c.progress >= 1.5)
  // ==========================================
  const classesWithProg = classRows.filter(c => c.progress !== null);
  const q7Lines = [];
  let hasTrailing = false;
  if (classesWithProg.length >= 2) {
    const bestClass = classesWithProg.reduce((best, c) => (c.progress > best.progress ? c : best), classesWithProg[0]);
    const trailing = classesWithProg.filter(c => bestClass.progress - c.progress >= 1.5);
    if (trailing.length > 0) {
      hasTrailing = true;
      for (const c of trailing) {
        const gap = round2(bestClass.progress - c.progress);
        q7Lines.push(
          `• Consider reviewing set placement for ${c.className}: progress ${formatActionSigned(c.progress, 2)} against ${formatActionSigned(bestClass.progress, 2)} in ${bestClass.className} (a gap of ${gap.toFixed(2)} grades).`
        );
      }
      q7Lines.push(
        `• Action: complete set-placement and staffing review with SLT line manager, led by ${lead}, in week ${startWeek + 1} for two weeks ahead of ${nextAssessment}. Any agreed moves logged on the timetable by week ${startWeek + 3}.`
      );
    }
  }
  if (!hasTrailing) {
    q7Lines.push('• No moves suggested from this data.');
    q7Lines.push(
      `• Action: review class progress gaps again after ${nextAssessment}, led by ${lead}, in week ${startWeek + 6} for one week. Decision recorded in department meeting minutes.`
    );
  }
  const q7 = q7Lines.join('\n');

  return [q1, q2, q3, q4, q5, q6, q7];
}

/**
 * Builds clean filename: "RAP_[Subject]_[Current snapshot name]_[date].docx"
 */
export function buildRapFileName(subject, currentSnapshotName, ukDateToday) {
  const cleanPart = (str, fallback) =>
    cleanText(str || fallback)
      .replace(/[\\/:*?"<>|]+/g, ' ')
      .replace(/\s+/g, ' ')
      .trim() || fallback;

  const subj = cleanPart(subject, 'Subject');
  const snap = cleanPart(currentSnapshotName, 'Current Mock');
  const dateStr = cleanPart(ukDateToday, formatUKDate(new Date()));
  return `RAP_${subj}_${snap}_${dateStr}.docx`;
}

// ==========================================
// DOCX RENDERING HELPERS (DESIGN.md: British Academy Modern)
// ==========================================

const TABLE_BORDERS = {
  top: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
  left: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
  right: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
  insideHorizontal: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER },
  insideVertical: { style: BorderStyle.SINGLE, size: 4, color: COLOR_BORDER }
};

function makeHeading(text, level = 1) {
  return new Paragraph({
    heading: level === 1 ? HeadingLevel.HEADING_1 : HeadingLevel.HEADING_2,
    spacing: { before: level === 1 ? 260 : 180, after: 100 },
    border:
      level === 1
        ? { bottom: { style: BorderStyle.SINGLE, size: 6, color: COLOR_HEADER_BG, space: 4 } }
        : undefined,
    children: [
      new TextRun({
        text: String(text ?? ''),
        bold: true,
        font: FONT_HEADING,
        size: level === 1 ? HEADING1_SIZE : HEADING2_SIZE,
        color: level === 1 ? COLOR_PRIMARY : COLOR_ACCENT
      })
    ]
  });
}

function makeBodyParagraph(
  text,
  { italic = false, bold = false, color = COLOR_TEXT, size = BODY_SIZE, after = 100 } = {}
) {
  return new Paragraph({
    spacing: { before: 40, after },
    children: [
      new TextRun({
        text: String(text ?? ''),
        italics: italic,
        bold,
        font: FONT_BODY,
        size,
        color
      })
    ]
  });
}

/**
 * Splits a text line into TextRuns so square-bracketed gaps `[...]` are yellow-highlighted,
 * and leading structured labels (Action:, Why these N:, Delivered:, Group A/B/C:, etc.) are bolded.
 */
function makeRichActionRuns(line, { size = COMPACT_TABLE_SIZE } = {}) {
  const str = String(line ?? '');
  const runs = [];

  // Highlight known leading bold labels right after optional bullet "• "
  const labelMatch = str.match(
    /^((?:•\s*)?(?:Action:|Why these \d+:|Delivered:|Group [A-C]:|How I will know the interventions have happened and worked:))(.*)$/
  );

  const pushBracketAware = (segment, isBold = false) => {
    if (!segment) return;
    const parts = segment.split(/(\[[^\]]+\])/g);
    for (const part of parts) {
      if (!part) continue;
      const isGap = part.startsWith('[') && part.endsWith(']');
      runs.push(
        new TextRun({
          text: part,
          bold: isBold || isGap,
          font: FONT_BODY,
          size,
          color: isBold ? COLOR_PRIMARY : COLOR_TEXT,
          highlight: isGap ? HighlightColor.YELLOW : undefined
        })
      );
    }
  };

  if (labelMatch) {
    pushBracketAware(labelMatch[1], true);
    pushBracketAware(labelMatch[2], false);
  } else {
    pushBracketAware(str, false);
  }

  return runs;
}

function makeCell(
  text,
  {
    bold = false,
    isHeader = false,
    align = AlignmentType.LEFT,
    widthPct = null,
    size = COMPACT_TABLE_SIZE,
    shading = null
  } = {}
) {
  const fill = isHeader ? COLOR_HEADER_BG : shading;
  return new TableCell({
    verticalAlign: VerticalAlign.CENTER,
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    shading: fill ? { type: ShadingType.CLEAR, color: 'auto', fill } : undefined,
    margins: { top: 75, bottom: 75, left: 95, right: 95 },
    children: [
      new Paragraph({
        alignment: align,
        spacing: { before: 0, after: 0 },
        children: [
          new TextRun({
            text: String(text ?? ''),
            bold: isHeader || bold,
            font: isHeader ? FONT_HEADING : FONT_BODY,
            size,
            color: isHeader ? COLOR_PRIMARY : COLOR_TEXT
          })
        ]
      })
    ]
  });
}

function makeActionCell(text, { widthPct = null, size = COMPACT_TABLE_SIZE, shading = null } = {}) {
  const raw = String(text ?? '');
  const lines = raw ? raw.split('\n').filter(l => l.trim().length > 0) : [''];
  return new TableCell({
    verticalAlign: VerticalAlign.TOP,
    width: widthPct ? { size: widthPct, type: WidthType.PERCENTAGE } : undefined,
    shading: shading ? { type: ShadingType.CLEAR, color: 'auto', fill: shading } : undefined,
    margins: { top: 80, bottom: 80, left: 100, right: 100 },
    children: lines.map((line, idx) =>
      new Paragraph({
        alignment: AlignmentType.LEFT,
        spacing: { before: idx === 0 ? 0 : 40, after: idx === lines.length - 1 ? 0 : 40 },
        children: makeRichActionRuns(line, { size })
      })
    )
  });
}

function makeStandardTable(
  headers,
  rows,
  { colWidthsPct = null, alignments = null, fontSize = COMPACT_TABLE_SIZE, richActionCol = -1 } = {}
) {
  const headerRow = new TableRow({
    tableHeader: true,
    children: headers.map((h, i) =>
      makeCell(h, {
        isHeader: true,
        align: alignments?.[i] || AlignmentType.LEFT,
        widthPct: colWidthsPct?.[i] || null,
        size: fontSize
      })
    )
  });

  const dataRows = rows.map((row, rowIdx) =>
    new TableRow({
      children: row.map((val, colIdx) => {
        const zebra = rowIdx % 2 === 1 ? COLOR_SUBTLE_BG : null;
        if (colIdx === richActionCol) {
          return makeActionCell(val, {
            widthPct: colWidthsPct?.[colIdx] || null,
            size: fontSize,
            shading: zebra
          });
        }
        return makeCell(val, {
          bold: colIdx === 0 && rows.length > 0 && typeof val === 'string' && val.length > 0 && headers[0] === '',
          align: alignments?.[colIdx] || AlignmentType.LEFT,
          widthPct: colWidthsPct?.[colIdx] || null,
          size: fontSize,
          shading: zebra
        });
      })
    })
  );

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: TABLE_BORDERS,
    rows: [headerRow, ...dataRows]
  });
}

/**
 * Builds the `docx` Document instance from computed RAP data.
 * Exported separately so tests can inspect structure and pack to Node Buffer or Browser Blob.
 */
export function buildRapWordDocument(rapData) {
  const children = [];

  // Title banner — British Academy Modern forest green accent & Montserrat display title
  children.push(
    new Paragraph({
      spacing: { before: 0, after: 40 },
      border: { top: { style: BorderStyle.SINGLE, size: 18, color: COLOR_PRIMARY, space: 8 } },
      children: [
        new TextRun({
          text: `Raising Attainment Plan (RAP) – ${rapData.subject}`,
          bold: true,
          font: FONT_HEADING,
          size: 32,
          color: COLOR_PRIMARY
        })
      ]
    })
  );
  children.push(
    makeBodyParagraph(
      `Current: ${rapData.currentSnapshotDisplay} (${rapData.currentSlotLabel})` +
        (rapData.hasBaseline
          ? `  |  Baseline: ${rapData.baselineSnapshotDisplay} (${rapData.baselineSlotLabel})`
          : '') +
        `  |  Date: ${rapData.ukDateToday}`,
      { color: COLOR_MUTED, size: 19, after: 160 }
    )
  );

  // ==========================================
  // 1. Data Summary
  // ==========================================
  children.push(makeHeading('Data Summary', 1));

  const slotCols = {
    [MOCK_SLOTS.Y10_MOCK]: null,
    [MOCK_SLOTS.Y11_MOCK_1]: null,
    [MOCK_SLOTS.Y11_MOCK_2]: null
  };
  if (rapData.hasBaseline && rapData.baselineSlot) {
    slotCols[rapData.baselineSlot] = rapData.dataSummary.baseline;
  }
  if (rapData.currentSlot) {
    slotCols[rapData.currentSlot] = rapData.dataSummary.current;
  }

  const diffAfterMock1 =
    rapData.hasBaseline && rapData.currentSlot === MOCK_SLOTS.Y11_MOCK_1 ? rapData.dataSummary.diff : null;
  const diffAfterMock2 =
    rapData.hasBaseline && rapData.currentSlot === MOCK_SLOTS.Y11_MOCK_2 ? rapData.dataSummary.diff : null;

  const metricCell = (metricsObj, key) => {
    if (!metricsObj || metricsObj.satCount === 0) return '';
    if (key === 'pct4Plus') return formatPct1(metricsObj.pct4Plus);
    if (key === 'pct5Plus') return formatPct1(metricsObj.pct5Plus);
    if (key === 'pct7Plus') return formatPct1(metricsObj.pct7Plus);
    if (key === 'aps') return formatAps2(metricsObj.aps);
    if (key === 'progress') return formatSigned(metricsObj.progress, 2);
    return '';
  };

  const diffCell = (diffObj, key) => {
    if (!diffObj) return '';
    if (key === 'pct4Plus' || key === 'pct5Plus' || key === 'pct7Plus') {
      return formatSigned(diffObj[key], 1, '%');
    }
    return formatSigned(diffObj[key], 2);
  };

  const summaryRows = [
    { label: '4+', key: 'pct4Plus' },
    { label: '5+', key: 'pct5Plus' },
    { label: '7+', key: 'pct7Plus' },
    { label: 'APS', key: 'aps' },
    { label: 'Progress', key: 'progress' }
  ].map(m => [
    m.label,
    '', // Target left blank and editable
    metricCell(slotCols[MOCK_SLOTS.Y10_MOCK], m.key),
    metricCell(slotCols[MOCK_SLOTS.Y11_MOCK_1], m.key),
    diffCell(diffAfterMock1, m.key),
    metricCell(slotCols[MOCK_SLOTS.Y11_MOCK_2], m.key),
    diffCell(diffAfterMock2, m.key)
  ]);

  children.push(
    makeStandardTable(
      ['', 'Target', 'Y10 Mock', 'Y11 Mock 1', 'Difference', 'Y11 Mock 2', 'Difference'],
      summaryRows,
      {
        colWidthsPct: [14, 12, 15, 15, 14, 15, 15],
        alignments: [
          AlignmentType.LEFT,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER
        ],
        fontSize: COMPACT_TABLE_SIZE
      }
    )
  );

  children.push(makeBodyParagraph(rapData.dataSummary.matchedLine, { italic: true, size: 20, after: 180 }));

  // ==========================================
  // 2. Subject Target Students
  // ==========================================
  children.push(makeHeading('Subject Target Students', 1));

  // Table A
  children.push(makeHeading(rapData.tableA.title, 2));
  const tableARows = rapData.tableA.rows.map(r => [
    r.nameCell,
    r.className,
    r.currentGrade,
    r.baselineGrade,
    r.estimateCell,
    r.gapTo5 !== null ? String(r.gapTo5) : '—',
    r.attendanceCell,
    r.pp,
    r.sen
  ]);
  children.push(
    makeStandardTable(
      ['Name', 'Class', 'Current', 'Baseline', 'Estimate', 'Gap to 5', 'Att %', 'PP', 'SEN'],
      tableARows.length > 0 ? tableARows : [['No eligible students', '', '', '', '', '', '', '', '']],
      {
        colWidthsPct: [24, 12, 8, 9, 9, 9, 15, 7, 7],
        alignments: [
          AlignmentType.LEFT,
          AlignmentType.LEFT,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER
        ],
        fontSize: TABLE_SIZE
      }
    )
  );
  if (rapData.tableA.note) {
    children.push(makeBodyParagraph(rapData.tableA.note, { italic: true, color: COLOR_MUTED, size: 19, after: 120 }));
  }

  // Table B
  children.push(makeHeading(rapData.tableB.title, 2));
  const tableBRows = rapData.tableB.rows.map(r => [
    r.nameCell,
    r.className,
    r.currentGrade,
    r.estimateCell,
    r.progressCell,
    r.baselineGrade,
    r.attendanceCell,
    r.pp,
    r.sen
  ]);
  children.push(
    makeStandardTable(
      ['Name', 'Class', 'Current', 'Estimate', 'Progress', 'Baseline', 'Att %', 'PP', 'SEN'],
      tableBRows.length > 0 ? tableBRows : [['No eligible students', '', '', '', '', '', '', '', '']],
      {
        colWidthsPct: [24, 12, 8, 9, 10, 9, 14, 7, 7],
        alignments: [
          AlignmentType.LEFT,
          AlignmentType.LEFT,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER
        ],
        fontSize: TABLE_SIZE
      }
    )
  );
  if (rapData.tableB.note) {
    children.push(makeBodyParagraph(rapData.tableB.note, { italic: true, color: COLOR_MUTED, size: 19, after: 140 }));
  }

  // ==========================================
  // 3. Class Table (under the heading for the current mock)
  // ==========================================
  children.push(makeHeading(rapData.currentSlotLabel, 1));
  const classTableRows = rapData.classRows.map(c => [
    c.className,
    formatPct1(c.pct4Plus),
    formatPct1(c.pct5Plus),
    formatPct1(c.pct7Plus),
    formatAps2(c.aps),
    formatSigned(c.progress, 2),
    c.vsBaselineAps !== null ? formatSigned(c.vsBaselineAps, 2) : '—'
  ]);
  children.push(
    makeStandardTable(
      ['Class', '4+', '5+', '7+', 'APS', 'Progress', 'vs baseline APS'],
      classTableRows,
      {
        colWidthsPct: [20, 12, 12, 12, 13, 14, 17],
        alignments: [
          AlignmentType.LEFT,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER
        ],
        fontSize: COMPACT_TABLE_SIZE
      }
    )
  );

  // Small demographic group comparison table (PP vs non-PP, SEN K/E vs no SEN, M vs F)
  children.push(makeHeading('Demographic Group Comparison', 2));
  const groupTableRows = rapData.groupComparisonRows.map(g => [
    g.label,
    String(g.satCount),
    formatAps2(g.aps) || '—',
    formatSigned(g.progress, 2) || '—',
    g.apsDelta !== null ? formatSigned(g.apsDelta, 2) : '—',
    g.progressDelta !== null ? formatSigned(g.progressDelta, 2) : '—'
  ]);
  children.push(
    makeStandardTable(
      ['Group', 'Students', 'APS', 'Progress', 'vs baseline APS', 'vs baseline Progress'],
      groupTableRows,
      {
        colWidthsPct: [26, 12, 14, 16, 16, 16],
        alignments: [
          AlignmentType.LEFT,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER,
          AlignmentType.CENTER
        ],
        fontSize: COMPACT_TABLE_SIZE
      }
    )
  );

  // ==========================================
  // 4. Action Sections (3 headings; fill ONLY current snapshot's section)
  // ==========================================
  const actionSections = [
    { slot: MOCK_SLOTS.Y10_MOCK, heading: 'Y10 Mock Actions' },
    { slot: MOCK_SLOTS.Y11_MOCK_1, heading: 'Y11 Mock 1 Actions' },
    { slot: MOCK_SLOTS.Y11_MOCK_2, heading: 'Y11 Mock 2 Actions' }
  ];

  for (const sec of actionSections) {
    children.push(makeHeading(sec.heading, 1));
    children.push(
      makeBodyParagraph('Actions for individual students should also be detailed on the Data Analysis workbook.', {
        italic: true,
        size: BODY_SIZE,
        after: 100
      })
    );

    const isActiveSection = sec.slot === rapData.currentSlot;
    const qaRows = RAP_ACTION_QUESTIONS.map((question, idx) => [
      question,
      isActiveSection ? rapData.suggestedActions[idx] || '' : ''
    ]);

    children.push(
      makeStandardTable(['Prompt', 'Actions'], qaRows, {
        colWidthsPct: [38, 62],
        alignments: [AlignmentType.LEFT, AlignmentType.LEFT],
        fontSize: COMPACT_TABLE_SIZE,
        richActionCol: 1
      })
    );
  }

  return new Document({
    creator: 'Class Snapshot Dashboard',
    title: `Raising Attainment Plan – ${rapData.subject}`,
    description: `Raising Attainment Plan generated in browser on ${rapData.ukDateToday}`,
    styles: {
      default: {
        document: {
          run: {
            font: FONT_BODY,
            size: BODY_SIZE,
            color: COLOR_TEXT
          }
        }
      }
    },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: A4_WIDTH_TWIPS,
              height: A4_HEIGHT_TWIPS
            },
            margin: {
              top: PAGE_MARGIN_TWIPS,
              right: PAGE_MARGIN_TWIPS,
              bottom: PAGE_MARGIN_TWIPS,
              left: PAGE_MARGIN_TWIPS
            }
          }
        },
        children
      }
    ]
  });
}

/**
 * Generates and downloads the RAP .docx file strictly in the browser via Blob URL.
 */
export async function exportRapWordDocument(params) {
  const rapData = buildRapData(params);
  const doc = buildRapWordDocument(rapData);
  const fileName = buildRapFileName(rapData.subject, rapData.currentSnapshotDisplay, rapData.ukDateToday);

  const blob = await Packer.toBlob(doc);
  const url = URL.createObjectURL(blob);
  try {
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } finally {
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  }

  return { fileName, rapData };
}
