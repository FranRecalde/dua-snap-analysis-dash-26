/**
 * Pure Bromcom Result Broadsheet & Supplementary Student List parser for SLT.
 * Runs 100% client-side in the browser. Zero hard-coded column positions.
 */

import * as XLSX from 'xlsx';
import {
  AttendanceBand,
  DEFAULT_SLT_SETTINGS,
  ParsedGrade,
  PriorAttainmentBand,
  SltSettings,
  SltSnapshot,
  SltStudentRecord,
  SupplementaryDataset,
  SupplementaryStudentInfo,
  UnrecognisedGradeEntry
} from './types';

function cleanStr(val: unknown): string {
  if (val === null || val === undefined) return '';
  return String(val).replace(/\s+/g, ' ').trim();
}

function normHeader(val: unknown): string {
  return cleanStr(val)
    .toLowerCase()
    .replace(/[._/()-]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

const FIXED_HEADER_ALIASES: Record<string, string[]> = {
  lastName: ['last name', 'surname', 'legal surname'],
  firstName: ['first name', 'forename', 'legal forename'],
  admissionNumber: ['admission number', 'adm no', 'adno', 'admission no', 'upn'],
  yearGroup: ['year group', 'year', 'yr'],
  tutorGroup: ['tutor group', 'form', 'reg group', 'registration group'],
  sex: ['sex', 'gender'],
  attendance: ['att %', 'att', 'attendance', 'attendance %', 'att pct'],
  disadvantaged: ['disadvantaged', 'pupil premium', 'pp', 'fsm6', 'disadv'],
  ethnicity: ['ethnicity', 'ethnic group', 'ethnic code'],
  senStatus: ['sen status', 'sen', 'send status', 'send'],
  ks2FineScore: ['ks2 fine score', 'ks2 fine', 'fine score'],
  pagBand: ['pag band', 'ks2 pag band', 'ks2 band', 'prior attainment band', 'prior attainment'],
  aveScaledScore: ['ave scaled score', 'average scaled score', 'ks2 ave scaled score', 'scaled score', 'ks2 scaled score'],
  attainment8: ['attainment 8', 'a8', 'att 8', 'attainment8'],
  progress8: ['progress 8', 'p8', 'prog 8', 'progress8'],
  ebaccAps: ['ebacc aps', 'ebacc average point score', 'ebacc points'],
  ebaccEntry: ['ebacc entry', 'ebacc entered', 'ebacc entries'],
  ebaccPass95: ['ebacc pass 9 5', 'ebacc 9 5', 'ebacc 5+', 'ebacc strong pass'],
  ebaccPass94: ['ebacc pass 9 4', 'ebacc 9 4', 'ebacc 4+', 'ebacc standard pass'],
  em5Plus: ['e&m 5+', 'e m 5+', 'em 5+', 'eng & maths 5+', 'english and maths 5+', 'en & ma 5+'],
  em4Plus: ['e&m 4+', 'e m 4+', 'em 4+', 'eng & maths 4+', 'english and maths 4+', 'en & ma 4+'],
  totalEntries: ['total entries', 'entries'],
  totalGcseEntries: ['total gcse entries', 'gcse entries'],
  totalNonGcseEntries: ['total non gcse entries', 'non gcse entries', 'total non-gcse entries']
};

function matchFixedHeader(headerText: string): string | null {
  const exactClean = cleanStr(headerText).toLowerCase();
  const normalized = normHeader(headerText);
  if (!normalized) return null;

  for (const [field, aliases] of Object.entries(FIXED_HEADER_ALIASES)) {
    for (const alias of aliases) {
      if (exactClean === alias || normalized === normHeader(alias)) {
        return field;
      }
    }
  }
  return null;
}

function parseOptionalNumber(val: unknown): number | null {
  if (val === null || val === undefined) return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  const s = cleanStr(val).replace(/%$/, '').replace(/,/g, '');
  if (!s || s === '-' || s === '—' || s.toLowerCase() === 'n/a' || s.toLowerCase() === 'null') {
    return null;
  }
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

function parseAttendancePct(val: unknown): number | null {
  if (val === null || val === undefined) return null;
  const rawStr = cleanStr(val);
  if (!rawStr || rawStr === '-' || rawStr === '—' || rawStr.toLowerCase() === 'n/a') return null;
  const hasPct = rawStr.includes('%');
  const num = parseOptionalNumber(rawStr);
  if (num === null) return null;
  // Excel percentage cells often store 0.945 for 94.5%
  if (!hasPct && num > 0 && num <= 1) {
    return Number((num * 100).toFixed(2));
  }
  if (num < 0 || num > 100.5) return null;
  return Number(Math.min(100, num).toFixed(2));
}

function parseBooleanFlag(val: unknown): boolean {
  if (typeof val === 'boolean') return val;
  if (typeof val === 'number') return val > 0;
  const s = cleanStr(val).toLowerCase();
  return s === 'yes' || s === 'y' || s === 'true' || s === '1' || s === 'pass' || s === 'achieved' || s === 'entered';
}

export function classifyAttendanceBand(att: number | null): AttendanceBand {
  if (att === null || Number.isNaN(att)) return 'Unknown';
  if (att >= 96) return '≥ 96%';
  if (att >= 90) return '90–95.99%';
  return '< 90%';
}

export function derivePriorAttainmentBand(
  pagBandRaw: string,
  aveScaledScore: number | null
): PriorAttainmentBand {
  const pag = cleanStr(pagBandRaw).toLowerCase();
  if (pag && pag !== 'n' && pag !== 'no ks2' && pag !== 'none' && pag !== 'n/a' && pag !== '-') {
    if (pag === 'h' || pag.startsWith('high') || pag === 'higher') return 'High';
    if (pag === 'm' || pag.startsWith('mid')) return 'Middle';
    if (pag === 'l' || pag.startsWith('low') || pag === 'lower') return 'Low';
  }
  if (aveScaledScore !== null && aveScaledScore > 0) {
    if (aveScaledScore >= 110) return 'High';
    if (aveScaledScore >= 100) return 'Middle';
    return 'Low';
  }
  return 'No KS2';
}

export function isApOrConnectTutorGroup(tutorGroup: string): boolean {
  const t = cleanStr(tutorGroup).toLowerCase();
  if (!t) return false;
  return t.includes('connect') || t.includes('altprov') || t.includes('reintegration');
}

export function deriveEthnicityGroup(rawEthnicity: string): string {
  const s = cleanStr(rawEthnicity);
  if (!s) return 'Not recorded';
  const code = s.split(/[\s-]+/)[0].toUpperCase();
  if (code === 'WBRI') return 'White British';
  if (code.startsWith('W')) return 'White Other';
  if (code.startsWith('A') || code.startsWith('CHNE')) return 'Asian';
  if (code.startsWith('B')) return 'Black';
  if (code.startsWith('M')) return 'Mixed';
  if (code === 'OOTH' || code.startsWith('O')) return 'Other';
  if (code === 'REFU' || code === 'NOBT') return 'Not recorded';
  return s;
}

const MONTH_NAME_TO_NUM: Record<string, number> = {
  jan: 1, feb: 2, mar: 3, apr: 4, may: 5, jun: 6,
  jul: 7, aug: 8, sep: 9
};

/**
 * Normalise a BTEC/Tech Award token such as "L2D*", "L2 D*", "L1P", "L2M"
 */
function normaliseBtecToken(str: string): string {
  return str.toUpperCase().replace(/\s+/g, '');
}

/**
 * Pure grade parser handling:
 * - GCSE 9-1 (numeric)
 * - Combined Science double award ("6-5", "4-4", "4-3", etc.) -> mean points, weight 2
 * - BTEC/Tech Awards (L1P..L2D*) via editable settings.btecPoints
 * - "U" -> 0 points, entered
 * - "X" -> entered, absent (excluded from averages, counted and reported)
 * - Blank -> not entered
 * - Anything else -> unrecognised
 */
export function parseGradeValue(
  rawInput: unknown,
  settings: SltSettings = DEFAULT_SLT_SETTINGS
): ParsedGrade {
  const btecLookup: Record<string, number> = {};
  for (const [k, v] of Object.entries(settings.btecPoints || DEFAULT_SLT_SETTINGS.btecPoints)) {
    btecLookup[normaliseBtecToken(k)] = Number(v);
  }

  // Handle accidental Date object (e.g. if an xlsx was previously opened/re-saved in Excel turning 6-5 into 05-Jun)
  if (rawInput instanceof Date && !Number.isNaN(rawInput.getTime())) {
    const m = rawInput.getUTCMonth() + 1;
    const d = rawInput.getUTCDate();
    if (m >= 1 && m <= 9 && d >= 1 && d <= 9 && Math.abs(m - d) <= 1) {
      const hi = Math.max(m, d);
      const lo = Math.min(m, d);
      return {
        raw: `${hi}-${lo}`,
        normalised: `${hi}-${lo}`,
        kind: 'double',
        points: (hi + lo) / 2,
        higherGrade: hi,
        lowerGrade: lo,
        weight: 2,
        entered: true,
        countsInAverage: true,
        isU: false,
        isX: false
      };
    }
  }

  const raw = cleanStr(rawInput);
  if (!raw || raw === '-' || raw === '—') {
    return {
      raw,
      normalised: '',
      kind: 'blank',
      points: null,
      higherGrade: null,
      lowerGrade: null,
      weight: 1,
      entered: false,
      countsInAverage: false,
      isU: false,
      isX: false
    };
  }

  const upper = raw.toUpperCase();

  // Absent / no result
  if (upper === 'X' || upper === 'ABS' || upper === 'ABSENT') {
    return {
      raw,
      normalised: 'X',
      kind: 'absent',
      points: null,
      higherGrade: null,
      lowerGrade: null,
      weight: 1,
      entered: true,
      countsInAverage: false,
      isU: false,
      isX: true
    };
  }

  // Ungraded
  if (upper === 'U' || upper === 'UNGRADED') {
    return {
      raw,
      normalised: 'U',
      kind: 'ungraded',
      points: 0,
      higherGrade: 0,
      lowerGrade: 0,
      weight: 1,
      entered: true,
      countsInAverage: true,
      isU: true,
      isX: false
    };
  }

  // Combined Science double award: e.g. "6-5", "4-4", "4-3", "9-8"
  const doubleMatch = raw.match(/^([1-9])\s*[-–—/]\s*([1-9])$/);
  if (doubleMatch) {
    const g1 = Number(doubleMatch[1]);
    const g2 = Number(doubleMatch[2]);
    const hi = Math.max(g1, g2);
    const lo = Math.min(g1, g2);
    return {
      raw,
      normalised: `${hi}-${lo}`,
      kind: 'double',
      points: (hi + lo) / 2,
      higherGrade: hi,
      lowerGrade: lo,
      weight: 2,
      entered: true,
      countsInAverage: true,
      isU: false,
      isX: false
    };
  }

  // Combined Science double U: "U-U" or "UU"
  if (/^U\s*[-–—/]?\s*U$/i.test(raw)) {
    return {
      raw,
      normalised: 'U',
      kind: 'ungraded',
      points: 0,
      higherGrade: 0,
      lowerGrade: 0,
      weight: 2,
      entered: true,
      countsInAverage: true,
      isU: true,
      isX: false
    };
  }

  // Recover Excel month-string corruption like "05-Jun" or "Jun-05" for double grades
  const monthDayMatch = raw.match(/^0?([1-9])[- ]([A-Za-z]{3})$/) || raw.match(/^([A-Za-z]{3})[- ]0?([1-9])$/);
  if (monthDayMatch) {
    const isNumFirst = /^\d/.test(monthDayMatch[1]);
    const dayNum = Number(isNumFirst ? monthDayMatch[1] : monthDayMatch[2]);
    const monthStr = (isNumFirst ? monthDayMatch[2] : monthDayMatch[1]).toLowerCase();
    const monthNum = MONTH_NAME_TO_NUM[monthStr];
    if (monthNum && dayNum >= 1 && dayNum <= 9 && Math.abs(monthNum - dayNum) <= 1) {
      const hi = Math.max(monthNum, dayNum);
      const lo = Math.min(monthNum, dayNum);
      return {
        raw,
        normalised: `${hi}-${lo}`,
        kind: 'double',
        points: (hi + lo) / 2,
        higherGrade: hi,
        lowerGrade: lo,
        weight: 2,
        entered: true,
        countsInAverage: true,
        isU: false,
        isX: false
      };
    }
  }

  // BTEC / Tech Awards
  const btecKey = normaliseBtecToken(raw);
  if (btecKey in btecLookup) {
    const pts = btecLookup[btecKey];
    return {
      raw,
      normalised: btecKey,
      kind: 'btec',
      points: pts,
      higherGrade: pts,
      lowerGrade: pts,
      weight: 1,
      entered: true,
      countsInAverage: true,
      isU: false,
      isX: false
    };
  }

  // GCSE 9-1 numeric (integers 1..9 or valid decimal 1.0..9.0)
  if (/^[1-9](?:\.0+)?$/.test(raw)) {
    const n = Number(raw);
    return {
      raw,
      normalised: String(n),
      kind: 'gcse',
      points: n,
      higherGrade: n,
      lowerGrade: n,
      weight: 1,
      entered: true,
      countsInAverage: true,
      isU: false,
      isX: false
    };
  }

  // Unrecognised grade token
  return {
    raw,
    normalised: raw,
    kind: 'unrecognised',
    points: null,
    higherGrade: null,
    lowerGrade: null,
    weight: 1,
    entered: true,
    countsInAverage: false,
    isU: false,
    isX: false
  };
}

export function normaliseSubjectName(
  rawSubject: string,
  subjectMap: Record<string, string> = DEFAULT_SLT_SETTINGS.subjectMap
): string {
  const cleaned = cleanStr(rawSubject);
  if (!cleaned) return '';
  if (subjectMap[cleaned]) return cleanStr(subjectMap[cleaned]);
  const lower = cleaned.toLowerCase();
  for (const [src, target] of Object.entries(subjectMap)) {
    if (cleanStr(src).toLowerCase() === lower && cleanStr(target)) {
      return cleanStr(target);
    }
  }
  return cleaned;
}

export function normaliseSen(
  rawSen: unknown,
  senLabels: SltSettings['senLabels'] = DEFAULT_SLT_SETTINGS.senLabels
): { code: 'K' | 'E' | 'N'; label: string } {
  const s = cleanStr(rawSen).toUpperCase();
  if (s === 'K' || s.includes('SUPPORT')) {
    return { code: 'K', label: senLabels.K || 'SEN Support' };
  }
  if (s === 'E' || s.includes('EHCP') || s.includes('STATEMENT')) {
    return { code: 'E', label: senLabels.E || 'EHCP' };
  }
  return { code: 'N', label: senLabels.N || 'No SEN' };
}

function detectBroadsheetHeaderRow(rawRows: unknown[][]): {
  headerIndex: number;
  fixedIndexByField: Record<string, number>;
  subjectColumns: Array<{ colIndex: number; rawHeader: string }>;
} {
  const scanLimit = Math.min(rawRows.length, 15);
  let bestIndex = -1;
  let bestScore = -1;
  let bestFixed: Record<string, number> = {};

  for (let i = 0; i < scanLimit; i++) {
    const row = rawRows[i];
    if (!Array.isArray(row)) continue;
    const fixedMap: Record<string, number> = {};
    for (let c = 0; c < row.length; c++) {
      const matched = matchFixedHeader(cleanStr(row[c]));
      if (matched && !(matched in fixedMap)) {
        fixedMap[matched] = c;
      }
    }
    const score = Object.keys(fixedMap).length;
    if (
      score > bestScore &&
      ('admissionNumber' in fixedMap || ('lastName' in fixedMap && 'firstName' in fixedMap))
    ) {
      bestScore = score;
      bestIndex = i;
      bestFixed = fixedMap;
    }
  }

  if (bestIndex === -1 || bestScore < 3) {
    throw new Error(
      'Could not detect a valid Bromcom Result Broadsheet header row. Expected columns such as Admission Number, Last Name, First Name, Attainment 8, and Total Non GCSE Entries.'
    );
  }

  const headerRow = rawRows[bestIndex];
  const fixedColIndices = new Set(Object.values(bestFixed));

  // Every column AFTER "Total Non GCSE Entries" is treated as a subject column.
  let subjectStartCol = -1;
  if ('totalNonGcseEntries' in bestFixed) {
    subjectStartCol = bestFixed.totalNonGcseEntries + 1;
  } else {
    // Fallback if column is absent: start after the rightmost recognised fixed column
    subjectStartCol = Math.max(...Object.values(bestFixed)) + 1;
  }

  const subjectColumns: Array<{ colIndex: number; rawHeader: string }> = [];
  for (let c = subjectStartCol; c < headerRow.length; c++) {
    if (fixedColIndices.has(c)) continue;
    const rawHeader = cleanStr(headerRow[c]);
    if (!rawHeader) continue;
    subjectColumns.push({ colIndex: c, rawHeader });
  }

  return {
    headerIndex: bestIndex,
    fixedIndexByField: bestFixed,
    subjectColumns
  };
}

/**
 * Compute per-student mean subject grade and subject residuals:
 * residual(student, subject) = grade(student, subject) - mean(all OTHER valid subjects for that student)
 */
export function computeStudentResiduals(student: SltStudentRecord): void {
  const validEntries: Array<[string, number]> = [];
  for (const [subj, grade] of Object.entries(student.subjects)) {
    if (grade.countsInAverage && grade.points !== null) {
      validEntries.push([subj, grade.points]);
    }
  }

  if (validEntries.length === 0) {
    student.meanSubjectPoints = null;
    student.residuals = {};
    return;
  }

  const totalSum = validEntries.reduce((acc, [, pts]) => acc + pts, 0);
  student.meanSubjectPoints = totalSum / validEntries.length;

  const residuals: Record<string, number> = {};
  if (validEntries.length >= 2) {
    for (const [subj, pts] of validEntries) {
      const otherMean = (totalSum - pts) / (validEntries.length - 1);
      residuals[subj] = pts - otherMean;
    }
  }
  student.residuals = residuals;
}

export function parseBroadsheetMatrix(
  rawRows: unknown[][],
  fileName: string,
  slot: 'A' | 'B',
  label: string,
  settings: SltSettings = DEFAULT_SLT_SETTINGS
): SltSnapshot {
  const { headerIndex, fixedIndexByField, subjectColumns } = detectBroadsheetHeaderRow(rawRows);

  const allFixedFields = Object.keys(FIXED_HEADER_ALIASES);
  const matchedFixedColumns = allFixedFields.filter(f => f in fixedIndexByField);
  const missingFixedColumns = allFixedFields.filter(f => !(f in fixedIndexByField));

  const students: SltStudentRecord[] = [];
  const unrecognisedGrades: UnrecognisedGradeEntry[] = [];
  const subjectSet = new Set<string>();
  const rawSubjectHeaders = subjectColumns.map(s => s.rawHeader);

  let rowsRead = 0;
  let rowsSkipped = 0;

  const getCell = (row: unknown[], field: string): unknown => {
    const idx = fixedIndexByField[field];
    return idx === undefined ? '' : row[idx];
  };

  for (let r = headerIndex + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!Array.isArray(row)) continue;

    const adm = cleanStr(getCell(row, 'admissionNumber'));
    const lastName = cleanStr(getCell(row, 'lastName'));
    const firstName = cleanStr(getCell(row, 'firstName'));

    // Skip blank / summary footer rows
    if (!adm && !lastName && !firstName) continue;
    if (
      lastName.toLowerCase() === 'average' ||
      lastName.toLowerCase() === 'cohort' ||
      lastName.toLowerCase() === 'total' ||
      adm.toLowerCase() === 'average' ||
      adm.toLowerCase() === 'total'
    ) {
      rowsSkipped++;
      continue;
    }

    rowsRead++;
    const admissionNumber = adm || `${lastName.toLowerCase()}_${firstName.toLowerCase()}_${r}`;
    const fullName = lastName && firstName ? `${lastName}, ${firstName}` : lastName || firstName || admissionNumber;

    const tutorGroup = cleanStr(getCell(row, 'tutorGroup'));
    const sexRaw = cleanStr(getCell(row, 'sex')).toUpperCase();
    const sex: 'M' | 'F' | 'Unknown' =
      sexRaw === 'M' || sexRaw === 'MALE' || sexRaw === 'BOY'
        ? 'M'
        : sexRaw === 'F' || sexRaw === 'FEMALE' || sexRaw === 'GIRL'
          ? 'F'
          : 'Unknown';

    const attendance = parseAttendancePct(getCell(row, 'attendance'));
    const attendanceBand = classifyAttendanceBand(attendance);
    const disadvantaged: 'Yes' | 'No' = parseBooleanFlag(getCell(row, 'disadvantaged')) ? 'Yes' : 'No';
    const ethnicity = cleanStr(getCell(row, 'ethnicity'));
    const ethnicityGroup = deriveEthnicityGroup(ethnicity);
    const senRaw = cleanStr(getCell(row, 'senStatus'));
    const senNorm = normaliseSen(senRaw, settings.senLabels);

    const ks2FineScore = parseOptionalNumber(getCell(row, 'ks2FineScore'));
    const pagBandRaw = cleanStr(getCell(row, 'pagBand'));
    const aveScaledScore = parseOptionalNumber(getCell(row, 'aveScaledScore'));
    const priorAttainmentBand = derivePriorAttainmentBand(pagBandRaw, aveScaledScore);
    const hasKs2 = priorAttainmentBand !== 'No KS2';

    const attainment8 = parseOptionalNumber(getCell(row, 'attainment8'));
    const rawP8 = parseOptionalNumber(getCell(row, 'progress8'));
    // Students without KS2 data are excluded from Progress 8 measures
    const progress8 = hasKs2 ? rawP8 : null;
    const ebaccAps = parseOptionalNumber(getCell(row, 'ebaccAps'));
    const ebaccEntry = parseBooleanFlag(getCell(row, 'ebaccEntry'));
    const ebaccPass95 = parseBooleanFlag(getCell(row, 'ebaccPass95'));
    const ebaccPass94 = parseBooleanFlag(getCell(row, 'ebaccPass94')) || ebaccPass95;
    const em5Plus = parseBooleanFlag(getCell(row, 'em5Plus'));
    const em4Plus = parseBooleanFlag(getCell(row, 'em4Plus')) || em5Plus;

    const totalEntries = parseOptionalNumber(getCell(row, 'totalEntries'));
    const totalGcseEntries = parseOptionalNumber(getCell(row, 'totalGcseEntries'));
    const totalNonGcseEntries = parseOptionalNumber(getCell(row, 'totalNonGcseEntries'));
    const isApConnect = isApOrConnectTutorGroup(tutorGroup);

    const subjects: Record<string, ParsedGrade> = {};
    let uCount = 0;
    let xCount = 0;

    for (const sc of subjectColumns) {
      const subjName = normaliseSubjectName(sc.rawHeader, settings.subjectMap);
      if (!subjName) continue;
      subjectSet.add(subjName);
      const parsedGrade = parseGradeValue(row[sc.colIndex], settings);
      // If two raw columns map to the same normalised subject name, keep the non-blank entry
      if (!subjects[subjName] || (subjects[subjName].kind === 'blank' && parsedGrade.kind !== 'blank')) {
        subjects[subjName] = parsedGrade;
      }
      if (parsedGrade.isU) uCount++;
      if (parsedGrade.isX) xCount++;
      if (parsedGrade.kind === 'unrecognised') {
        unrecognisedGrades.push({
          admissionNumber,
          studentName: fullName,
          subject: subjName,
          rawValue: parsedGrade.raw,
          snapshot: slot
        });
      }
    }

    const record: SltStudentRecord = {
      admissionNumber,
      lastName,
      firstName,
      fullName,
      yearGroup: cleanStr(getCell(row, 'yearGroup')),
      tutorGroup,
      sex,
      attendance,
      attendanceBand,
      disadvantaged,
      ethnicity,
      ethnicityGroup,
      senRaw,
      senStatus: senNorm.label,
      senCode: senNorm.code,
      ks2FineScore,
      pagBandRaw,
      aveScaledScore,
      priorAttainmentBand,
      hasKs2,
      attainment8,
      progress8,
      ebaccAps,
      ebaccEntry,
      ebaccPass95,
      ebaccPass94,
      em5Plus,
      em4Plus,
      totalEntries,
      totalGcseEntries,
      totalNonGcseEntries,
      isApConnect,
      eal: null,
      extraFlags: {},
      subjects,
      hasAnyUX: uCount > 0 || xCount > 0,
      uCount,
      xCount,
      meanSubjectPoints: null,
      residuals: {}
    };

    computeStudentResiduals(record);
    students.push(record);
  }

  return {
    slot,
    label: cleanStr(label) || fileName.replace(/\.(xlsx|xls|csv)$/i, ''),
    fileName,
    students,
    subjects: Array.from(subjectSet).sort((a, b) => a.localeCompare(b)),
    rawSubjectHeaders,
    unrecognisedGrades,
    matchedFixedColumns,
    missingFixedColumns,
    rowsRead,
    rowsSkipped
  };
}

/**
 * Re-apply edited SLT settings (subject mappings, BTEC points, SEN labels) to raw matrices without re-uploading.
 */
export function parseSupplementaryMatrix(
  rawRows: unknown[][],
  fileName: string
): SupplementaryDataset {
  const scanLimit = Math.min(rawRows.length, 10);
  let headerIdx = -1;
  let admCol = -1;
  let ealCol = -1;

  for (let i = 0; i < scanLimit; i++) {
    const row = rawRows[i];
    if (!Array.isArray(row)) continue;
    for (let c = 0; c < row.length; c++) {
      const h = normHeader(row[c]);
      if (['admission number', 'adm no', 'adno', 'admission no'].includes(h)) {
        headerIdx = i;
        admCol = c;
        break;
      }
    }
    if (headerIdx !== -1) break;
  }

  if (headerIdx === -1 || admCol === -1) {
    throw new Error('Supplementary file must include an "Admission Number" column.');
  }

  const headerRow = rawRows[headerIdx];
  const extraCols: Array<{ index: number; name: string }> = [];

  for (let c = 0; c < headerRow.length; c++) {
    if (c === admCol) continue;
    const rawH = cleanStr(headerRow[c]);
    const h = normHeader(rawH);
    if (!h) continue;
    if (h === 'eal' || h === 'eal flag' || h === 'english as an additional language' || h === 'eal status') {
      ealCol = c;
    } else if (!['last name', 'first name', 'surname', 'forename', 'name', 'student name', 'tutor group', 'year group'].includes(h)) {
      extraCols.push({ index: c, name: rawH });
    }
  }

  const byAdmissionNumber: Record<string, SupplementaryStudentInfo> = {};
  let rowCount = 0;

  for (let r = headerIdx + 1; r < rawRows.length; r++) {
    const row = rawRows[r];
    if (!Array.isArray(row)) continue;
    const adm = cleanStr(row[admCol]);
    if (!adm) continue;
    rowCount++;

    let eal: 'Yes' | 'No' | null = null;
    if (ealCol !== -1) {
      const rawEal = cleanStr(row[ealCol]);
      if (rawEal) {
        eal = parseBooleanFlag(rawEal) || rawEal.toUpperCase() === 'EAL' ? 'Yes' : 'No';
      } else {
        eal = 'No';
      }
    }

    const extraFlags: Record<string, string> = {};
    for (const col of extraCols) {
      const val = cleanStr(row[col.index]);
      if (val) extraFlags[col.name] = val;
    }

    byAdmissionNumber[adm] = {
      admissionNumber: adm,
      eal,
      extraFlags
    };
  }

  return {
    fileName,
    hasEalColumn: ealCol !== -1,
    extraFlagColumns: extraCols.map(c => c.name),
    byAdmissionNumber,
    rowCount
  };
}

export async function readSpreadsheetFileToMatrix(file: File): Promise<unknown[][]> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', raw: true });
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const matrix = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' }) as unknown[][];
  if (!matrix || matrix.length === 0) {
    throw new Error(`The file "${file.name}" appears to be empty.`);
  }
  return matrix;
}
