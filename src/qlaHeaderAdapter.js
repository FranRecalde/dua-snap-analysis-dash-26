/**
 * QLA Header & Format Adapter
 * Automatically detects and adapts a wide variety of real-world QLA spreadsheet
 * and CSV layouts into the canonical structure expected by qlaParser.js without
 * modifying qlaParser.js.
 *
 * Supported layouts:
 * 1. Canonical horizontal QLA sheets (left untouched)
 * 2. Flexible horizontal QLA sheets (variant student/class/max-marks headers,
 *    split Surname + First Name, multi-row Question + Topic headers, unprefixed
 *    question columns, inline max marks like "(8)" or "[12 marks]", missing
 *    Class / Marks per Q / TOTAL MARKS columns, or undersized max marks)
 * 3. Stacked per-student vertical QLA reports (repeated blocks with Name +
 *    Questions / Question Title / Score / / Max rows, skipping template placeholders
 *    like "Leave Blank", "0", "#REF!", and inferring max marks if denominators are "/ 1")
 * 4. Transposed QLA matrices (Questions/Topics down rows, Students across columns)
 *
 * Pure, offline, browser-only module (no DOM, no storage, no network).
 */

import { cleanText } from './parser.js';

const CANONICAL_STUDENT_HEADERS = new Set(['studentname', 'studentnames', 'student']);
const CANONICAL_CLASS_HEADERS = new Set(['class', 'classname', 'teachinggroup']);

const EXCLUDED_NAME_PATTERNS = [
  /teacher/i,
  /staff/i,
  /tutor/i,
  /class/i,
  /group/i,
  /set/i,
  /paper/i,
  /sheet/i,
  /exam/i,
  /assessment/i,
  /subject/i,
  /school/i,
  /academy/i,
  /topic/i,
  /question/i,
  /section/i,
  /skill/i,
  /tier/i,
  /file/i,
  /parent/i,
  /carer/i
];

const SURNAME_EXACT = new Set([
  'surname',
  'legalsurname',
  'lastname',
  'familyname',
  'secondname',
  'studentsurname',
  'pupilsurname'
]);

const FIRSTNAME_EXACT = new Set([
  'firstname',
  'forename',
  'givenname',
  'preferredname',
  'preferredfirstname',
  'legalforename',
  'legalfirstname',
  'studentfirstname',
  'pupilfirstname'
]);

const CLASS_SYNONYMS = new Set([
  'class',
  'classname',
  'teachinggroup',
  'teachingset',
  'classcode',
  'set',
  'group',
  'form',
  'tutorgroup',
  'reggroup',
  'registrationgroup',
  'cohortgroup',
  'classgroup',
  'tg'
]);

const MAX_MARKS_PATTERNS = [
  'marksperq',
  'marksperquestion',
  'maxmarks',
  'maximummarks',
  'maxmark',
  'maximummark',
  'marksavailable',
  'availablemarks',
  'totalavailable',
  'possiblemarks',
  'outof',
  'maxscore',
  'fullmarks',
  'max'
];

const TRAILING_METADATA_HEADERS = new Set([
  'totalmarks',
  'total',
  'totalscore',
  'sum',
  'overall',
  'percentage',
  'percent',
  'pct',
  'grade',
  'mockgrade',
  'gcsegrade',
  'target',
  'targetgrade',
  'estimate',
  'progress',
  'rank',
  'position',
  'rag',
  'band',
  'comment',
  'comments',
  'feedback',
  'notes',
  'clipnumber',
  'clip',
  'teacher',
  'staff'
]);

const EXCEL_ERROR_RE = /^#(REF|N\/A|VALUE|NAME\?|DIV\/0|NUM|NULL)!?$/i;

const PLACEHOLDER_TEXT_PATTERNS = [
  /^insert\s+/i,
  /^enter\s+/i,
  /^leave\s*blank$/i,
  /^blank$/i,
  /^type\s+/i,
  /^placeholder$/i,
  /^n\/a$/i,
  /^none$/i,
  /^-+$/
];

function normAlpha(val) {
  return cleanText(val).toLowerCase().replace(/[^a-z]/g, '');
}

function isExcelError(val) {
  return EXCEL_ERROR_RE.test(cleanText(val));
}

function isPlaceholderText(val) {
  const t = cleanText(val);
  if (!t || t === '0') return true;
  if (isExcelError(t)) return true;
  return PLACEHOLDER_TEXT_PATTERNS.some(re => re.test(t));
}

function isCanonicalStudentHeader(val) {
  return CANONICAL_STUDENT_HEADERS.has(normAlpha(val));
}

function isCanonicalClassHeader(val) {
  return CANONICAL_CLASS_HEADERS.has(normAlpha(val));
}

function isClassSynonymHeader(val) {
  const norm = normAlpha(val);
  if (!norm) return false;
  if (CLASS_SYNONYMS.has(norm)) return true;
  const text = cleanText(val).toLowerCase();
  return /^(class|set|group|teaching\s*group|tutor\s*group|form)\b/.test(text);
}

function isMaxMarksLabel(val) {
  const norm = normAlpha(val);
  if (!norm) return false;
  return MAX_MARKS_PATTERNS.some(p => {
    if (p === 'max') return norm === 'max' || norm === 'maxpts';
    return norm === p || norm.includes(p);
  });
}

function isCanonicalMaxMarksLabel(val) {
  const norm = normAlpha(val);
  return norm.includes('marksperq') || norm.includes('marksperquestion') || norm === 'maxmarks';
}

function isTotalOrPctHeader(val) {
  const norm = normAlpha(val);
  return norm === 'totalmarks' || norm === 'total' || norm === 'totalscore' ||
    norm === 'percentage' || norm === 'percent' || norm === 'pct';
}

function isTrailingMetadataHeader(val) {
  const norm = normAlpha(val);
  if (!norm) return false;
  return TRAILING_METADATA_HEADERS.has(norm);
}

function isSectionLabel(text) {
  return /^Section\s+[A-Za-z0-9]/i.test(cleanText(text));
}

function isQuestionLabel(val) {
  const text = cleanText(val);
  if (!text) return false;
  return /^Q\s*\d+/i.test(text) || /^Question\s*\d+/i.test(text);
}

/**
 * Extracts an explicit max mark embedded inside a question label or title.
 * Examples: "Q1 Homestead Act (4)" -> 4, "Essay [16 marks]" -> 16, "Q3 / 8" -> 8.
 * Avoids mistaking historical years like (1862) or (1848-9) for max marks!
 */
export function extractInlineMaxMarks(text) {
  const clean = cleanText(text);
  if (!clean) return null;

  // Explicit "marks" / "pts" / "m" annotation: "(8 marks)", "[12m]", "16 marks"
  const explicitMarks = clean.match(/[\(\[\s](\d{1,3})\s*(?:marks?|pts?|points?|m)\b[\)\]]?/i);
  if (explicitMarks) {
    const n = Number(explicitMarks[1]);
    if (n >= 1 && n <= 200) return n;
  }

  // Slash notation at end: "Q1 Topic / 8" or "Q1 (out of 10)"
  const outOfMatch = clean.match(/(?:\/|out\s+of)\s*(\d{1,3})\s*$/i);
  if (outOfMatch) {
    const n = Number(outOfMatch[1]);
    if (n >= 1 && n <= 200) return n;
  }

  // Trailing parenthesised/bracketed small integer (<= 60 so years like (1862) are never matched)
  const trailingParens = clean.match(/[\(\[]\s*(\d{1,2})\s*[\)\]]\s*$/);
  if (trailingParens) {
    const n = Number(trailingParens[1]);
    if (n >= 1 && n <= 60) return n;
  }

  return null;
}

/**
 * Formats a canonical question label starting with "Q<num>" plus topic so qlaParser.js
 * extracts both qRange and topic cleanly.
 */
function buildCanonicalQuestionLabel(qNumRaw, titleRaw, fallbackIndex) {
  const rawNum = cleanText(qNumRaw);
  const rawTitle = cleanText(titleRaw);

  // If title already starts with Q<num>, keep it cleaned
  if (rawTitle && /^Q\s*\d+/i.test(rawTitle)) {
    return rawTitle.replace(/^q\s*(\d+)/i, 'Q$1');
  }

  // Convert "Question 3" -> "Q3"
  if (rawTitle && /^Question\s*(\d+[a-zA-Z]?)\b/i.test(rawTitle)) {
    return rawTitle.replace(/^Question\s*(\d+[a-zA-Z]?)\b[\s:\-–—]*/i, (_, n) => `Q${n} `).trim();
  }

  let qPrefix = '';
  if (rawNum) {
    const stripped = rawNum.replace(/^questions?\s*/i, '').replace(/^q\s*/i, '').trim();
    if (/^\d+(?:\s*[-–—]\s*\d+)?[a-zA-Z]?$/.test(stripped)) {
      qPrefix = `Q${stripped.replace(/\s+/g, '')}`;
    }
  }
  if (!qPrefix) {
    qPrefix = `Q${fallbackIndex}`;
  }

  if (!rawTitle || isPlaceholderText(rawTitle)) {
    return qPrefix;
  }
  return `${qPrefix} ${rawTitle}`;
}

/**
 * Heuristic check for whether a cell value looks like a student name rather than
 * a class code, score, percentage, or status flag.
 */
function classifyNameCell(val) {
  const text = cleanText(val);
  if (!text) return 'empty';
  if (isExcelError(text) || isPlaceholderText(text)) return 'other';
  if (isMaxMarksLabel(text)) return 'max_marks';
  if (/^(total|average|mean|median|cohort|summary|marks|percentage|percent|grade|class|set|section\b)/i.test(text)) {
    return 'summary';
  }
  if (/^\d+(\.\d+)?%?$/.test(text)) return 'numeric';
  if (/^[A-Za-z]$/.test(text)) return 'single_letter'; // e.g. 'A' for absent
  // Typical UK class codes like 10SP1, 11/Ma2, 9X1, 10X/Sp1
  if (/^\d{1,2}\s*[\/\-_]?\s*[A-Za-z]{1,4}\d{1,2}[A-Za-z]?$/.test(text)) return 'class_code';
  if (/^[A-Za-z][A-Za-z'\-\s]+,\s*[A-Za-z][A-Za-z'\-\s]+$/.test(text)) return 'surname_comma_first';
  if (/^[A-Za-z][A-Za-z'\-]+(\s+[A-Za-z][A-Za-z'\-]+){1,4}$/.test(text)) return 'multi_word_name';
  if (/^[A-Za-z][A-Za-z'\-]{1,}$/.test(text)) return 'single_word_name';
  return 'other';
}

function isValidStudentNameValue(val) {
  const kind = classifyNameCell(val);
  return kind === 'surname_comma_first' || kind === 'multi_word_name' || kind === 'single_word_name';
}

/**
 * Scores a header text string for how strongly it indicates a student name column.
 */
export function scoreStudentHeaderText(rawHeader) {
  const text = cleanText(rawHeader);
  if (!text) return 0;

  // Reject prose sentences or numbered guide lines (e.g. "2. A Student Name column.")
  if (/^\d+\.\s+/.test(text) || /\.\s*$/.test(text) || text.split(/\s+/).length > 5) {
    return -100;
  }

  // Reject headers that explicitly refer to non-student entities
  for (const re of EXCLUDED_NAME_PATTERNS) {
    if (re.test(text)) return -100;
  }

  const norm = normAlpha(text);
  if (!norm) return 0;

  if (CANONICAL_STUDENT_HEADERS.has(norm)) return 100;

  if (
    norm === 'pupilname' ||
    norm === 'pupilnames' ||
    norm === 'pupil' ||
    norm === 'pupils' ||
    norm === 'studentfullname' ||
    norm === 'pupilfullname' ||
    norm === 'learnername' ||
    norm === 'learner' ||
    norm === 'learners' ||
    norm === 'candidatename' ||
    norm === 'candidate' ||
    norm === 'candidates' ||
    norm === 'fullname' ||
    norm === 'legalname' ||
    norm === 'students'
  ) {
    return 92;
  }

  // Phrases like "Name (Surname, Forename)", "Student (Last, First)", "Name of pupil"
  if (
    /\b(student|pupil|learner|candidate)\b/i.test(text) &&
    !/\b(id|number|no|code|ref|email|dob|year|age|att|sen|pp|eal)\b/i.test(text)
  ) {
    return 86;
  }

  if (norm === 'name' || norm === 'names' || /^name\s*[\(\[]/i.test(text)) {
    return 72;
  }

  return 0;
}

/**
 * Parses a single score cell in vertical/transposed sheets.
 * Supports numeric values, "3/4", "A"/"Abs"/"Absent", blank, or Excel errors.
 */
function parseFlexibleScoreCell(val) {
  const text = cleanText(val);
  if (!text) return { kind: 'blank', score: null, inlineMax: null };
  if (isExcelError(text)) return { kind: 'error', score: null, inlineMax: null };
  if (/^(a|abs|absent|dns|n\/a|ns|-)$/i.test(text)) {
    return { kind: 'absent', score: null, inlineMax: null };
  }
  // Inline fraction e.g. "3/4" or "11 / 12"
  const fracMatch = text.match(/^(\d+(?:\.\d+)?)\s*\/\s*(\d+(?:\.\d+)?)$/);
  if (fracMatch) {
    const score = Number(fracMatch[1]);
    const inlineMax = Number(fracMatch[2]);
    if (Number.isFinite(score) && score >= 0) {
      return { kind: 'number', score, inlineMax: Number.isFinite(inlineMax) && inlineMax > 0 ? inlineMax : null };
    }
  }
  const num = Number(text);
  if (Number.isFinite(num) && num >= 0) {
    return { kind: 'number', score: num, inlineMax: null };
  }
  return { kind: 'invalid', score: null, inlineMax: null };
}

/**
 * ---------------------------------------------------------------------------
 * FORMAT 1: Stacked Per-Student Vertical QLA Detector & Converter
 * ---------------------------------------------------------------------------
 * Handles sheets where each student has a vertical block:
 *   Subject / Paper (optional)
 *   Name: "SURNAME, Firstname"
 *   Teacher / Class (optional)
 *   Questions | Question Title | Score | / | Max | Clip Number (optional)
 *   1         | Explain ...    | 3     | / | 1   | 0
 *   ...
 *   Total     | #REF!          | /     | 41
 */
function findVerticalTableHeader(rows, startRow, endRow) {
  const limit = Math.min(rows.length, endRow);
  for (let r = startRow; r < limit; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;

    let qNumCol = -1;
    let titleCol = -1;
    let scoreCol = -1;
    let maxCol = -1;

    for (let c = 0; c < row.length; c++) {
      const raw = cleanText(row[c]);
      const norm = normAlpha(raw);
      if (!norm) continue;

      if (qNumCol === -1 && (
        norm === 'questions' || norm === 'question' || norm === 'q' ||
        norm === 'qno' || norm === 'qnum' || norm === 'questionno' ||
        norm === 'questionnumber' || norm === 'item' || raw === '#'
      )) {
        qNumCol = c;
      } else if (titleCol === -1 && (
        norm === 'questiontitle' || norm === 'topic' || norm === 'topics' ||
        norm === 'skill' || norm === 'description' || norm === 'questiondescription' ||
        norm === 'title' || norm === 'content' || norm === 'theme' ||
        norm === 'objective' || norm === 'criterion' || norm === 'area'
      )) {
        titleCol = c;
      } else if (scoreCol === -1 && (
        norm === 'score' || norm === 'mark' || norm === 'marks' ||
        norm === 'studentscore' || norm === 'studentmark' || norm === 'achieved' ||
        norm === 'awarded' || norm === 'result' || norm === 'points' || norm === 'rawscore'
      )) {
        scoreCol = c;
      } else if (maxCol === -1 && isMaxMarksLabel(raw)) {
        maxCol = c;
      }
    }

    const matchedCols = (qNumCol !== -1 ? 1 : 0) + (titleCol !== -1 ? 1 : 0) + (scoreCol !== -1 ? 1 : 0);
    if (matchedCols >= 2 && scoreCol !== -1) {
      return { headerRowIndex: r, qNumCol, titleCol, scoreCol, maxCol };
    }
  }
  return null;
}

function findStudentNameInBlockRow(row) {
  if (!Array.isArray(row)) return null;
  const maxCheck = Math.min(row.length, 6);
  for (let c = 0; c < maxCheck; c++) {
    const raw = cleanText(row[c]);
    const norm = normAlpha(raw);
    if (!norm) continue;
    // Match "Name", "Student", "Student Name", "Pupil", "Pupil Name", "Learner"
    if (
      norm === 'name' ||
      norm === 'student' ||
      norm === 'studentname' ||
      norm === 'pupil' ||
      norm === 'pupilname' ||
      norm === 'learner' ||
      norm === 'learnername' ||
      norm === 'candidate' ||
      norm === 'candidatename'
    ) {
      // Look for the first non-empty value in the next 1..3 cells
      for (let vCol = c + 1; vCol < Math.min(row.length, c + 4); vCol++) {
        const candidate = cleanText(row[vCol]);
        if (candidate !== '') {
          return { labelCol: c, valueCol: vCol, rawName: candidate };
        }
      }
      return { labelCol: c, valueCol: c + 1, rawName: '' };
    }
  }
  return null;
}

export function detectAndConvertVerticalStudentBlocks(sheet) {
  if (!sheet || !Array.isArray(sheet.rows) || sheet.rows.length < 5) return null;
  const rows = sheet.rows;

  // Locate candidate student block starts by scanning for "Name" / "Student Name" rows
  // that are followed within 1..8 rows by a vertical Questions/Title/Score table header.
  const blockAnchors = [];
  for (let r = 0; r < rows.length; r++) {
    const nameMatch = findStudentNameInBlockRow(rows[r]);
    if (!nameMatch) continue;
    const tableHeader = findVerticalTableHeader(rows, r + 1, r + 9);
    if (tableHeader) {
      blockAnchors.push({
        nameRowIndex: r,
        rawName: nameMatch.rawName,
        tableHeader
      });
      // Advance past the table header to avoid double-matching
      r = tableHeader.headerRowIndex;
    }
  }

  if (blockAnchors.length === 0) return null;

  let detectedSubject = '';
  let detectedPaper = '';

  const questionOrder = [];
  const questionCatalog = new Map(); // qId -> { qId, qNum, title, declaredMax, observedMax, hasRealContent }
  const studentBlocks = [];
  let skippedPlaceholderBlocks = 0;
  let skippedPlaceholderQuestions = 0;

  for (let b = 0; b < blockAnchors.length; b++) {
    const anchor = blockAnchors[b];
    const nextAnchorRow = b + 1 < blockAnchors.length ? blockAnchors[b + 1].nameRowIndex : rows.length;

    // Inspect up to 4 rows above nameRowIndex for Subject / Paper / Class metadata
    let blockClass = '';
    const metaStart = Math.max(0, anchor.nameRowIndex - 3);
    const metaEnd = anchor.tableHeader.headerRowIndex;
    for (let mr = metaStart; mr < metaEnd; mr++) {
      const mRow = rows[mr];
      if (!Array.isArray(mRow)) continue;
      for (let mc = 0; mc < Math.min(mRow.length, 6); mc++) {
        const label = cleanText(mRow[mc]);
        const norm = normAlpha(label);
        const nextVal = cleanText(mRow[mc + 1]);
        if (!detectedSubject && norm === 'subject' && nextVal && !isPlaceholderText(nextVal)) {
          detectedSubject = nextVal;
        }
        if (!detectedPaper && norm === 'paper' && nextVal && !isPlaceholderText(nextVal)) {
          detectedPaper = nextVal;
        }
        if (!blockClass && isClassSynonymHeader(label) && nextVal && !isPlaceholderText(nextVal)) {
          blockClass = nextVal;
        }
      }
      // Single-cell subject banner above Paper row (skip placeholder "Insert Subject Name")
      if (!detectedSubject && mr < anchor.nameRowIndex) {
        const firstNonEmpty = mRow.map(cleanText).find(Boolean) || '';
        if (
          firstNonEmpty &&
          !isPlaceholderText(firstNonEmpty) &&
          !/^(paper|name|teacher|class|date|score|questions)$/i.test(firstNonEmpty) &&
          mRow.filter(cell => cleanText(cell) !== '').length === 1
        ) {
          detectedSubject = firstNonEmpty;
        }
      }
    }

    const rawName = cleanText(anchor.rawName);
    if (!rawName || !isValidStudentNameValue(rawName)) {
      skippedPlaceholderBlocks++;
      continue;
    }

    const { headerRowIndex, qNumCol, titleCol, scoreCol, maxCol } = anchor.tableHeader;
    const studentMarks = new Map(); // qId -> { kind, score }
    let validNumericCount = 0;
    let nonZeroCount = 0;
    let explicitAbsentCount = 0;
    let consecutiveEmpty = 0;

    for (let r = headerRowIndex + 1; r < nextAnchorRow; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) {
        consecutiveEmpty++;
        if (consecutiveEmpty >= 4) break;
        continue;
      }

      const rowNonEmpty = row.some(cell => cleanText(cell) !== '');
      if (!rowNonEmpty) {
        consecutiveEmpty++;
        if (consecutiveEmpty >= 4) break;
        continue;
      }
      consecutiveEmpty = 0;

      const rawQNum = qNumCol !== -1 ? cleanText(row[qNumCol]) : '';
      const rawTitle = titleCol !== -1 ? cleanText(row[titleCol]) : '';
      const rawScore = row[scoreCol];

      // Stop if we hit a Total / Summary row or a new metadata row
      const checkTotalText = `${rawQNum} ${rawTitle}`.trim();
      if (/^(total|grand\s*total|overall|percentage|percent|grade|summary)\b/i.test(rawTitle) ||
          /^(total|grand\s*total|overall|percentage|percent|grade|summary)\b/i.test(rawQNum) ||
          /^(insert\s+subject|paper|teacher)$/i.test(cleanText(row[0]))) {
        break;
      }

      // Skip placeholder/empty template question rows ("Leave Blank", "0", blank)
      const titleIsPlaceholder = !rawTitle || isPlaceholderText(rawTitle);
      const numIsPlaceholder = !rawQNum || isPlaceholderText(rawQNum);
      if (titleIsPlaceholder && (titleCol !== -1 || numIsPlaceholder)) {
        skippedPlaceholderQuestions++;
        continue;
      }

      // Determine declared max mark from: explicit maxCol, column after '/' separator, inline fraction, or title
      let declaredMax = null;
      const parsedScore = parseFlexibleScoreCell(rawScore);
      if (parsedScore.inlineMax) {
        declaredMax = parsedScore.inlineMax;
      }
      if (declaredMax === null && maxCol !== -1) {
        const mNum = Number(cleanText(row[maxCol]));
        if (Number.isFinite(mNum) && mNum > 0) declaredMax = mNum;
      }
      if (declaredMax === null) {
        // Check adjacent cells after scoreCol for "/" then max number (e.g., Score | / | 1)
        const next1 = cleanText(row[scoreCol + 1]);
        const next2 = cleanText(row[scoreCol + 2]);
        if (next1 === '/' && next2 !== '') {
          const mNum = Number(next2);
          if (Number.isFinite(mNum) && mNum > 0) declaredMax = mNum;
        }
      }
      const inlineTitleMax = extractInlineMaxMarks(rawTitle);
      if (inlineTitleMax && (!declaredMax || inlineTitleMax > declaredMax)) {
        declaredMax = inlineTitleMax;
      }

      const qIndexFallback = questionOrder.length + 1;
      const qId = `${rawQNum || qIndexFallback}::${rawTitle.toLowerCase()}`;

      if (!questionCatalog.has(qId)) {
        questionOrder.push(qId);
        questionCatalog.set(qId, {
          qId,
          qNum: rawQNum || String(qIndexFallback),
          title: rawTitle,
          declaredMax: declaredMax || 0,
          inlineTitleMax: inlineTitleMax || 0,
          observedMax: 0,
          hasAnyValidScore: false
        });
      }

      const qMeta = questionCatalog.get(qId);
      if (declaredMax && declaredMax > qMeta.declaredMax) {
        qMeta.declaredMax = declaredMax;
      }

      if (parsedScore.kind === 'number') {
        studentMarks.set(qId, { kind: 'number', score: parsedScore.score });
        validNumericCount++;
        if (parsedScore.score > 0) nonZeroCount++;
        qMeta.hasAnyValidScore = true;
        if (parsedScore.score > qMeta.observedMax) {
          qMeta.observedMax = parsedScore.score;
        }
      } else if (parsedScore.kind === 'absent') {
        studentMarks.set(qId, { kind: 'absent', score: null });
        explicitAbsentCount++;
      } else if (parsedScore.kind === 'blank' || parsedScore.kind === 'error') {
        studentMarks.set(qId, { kind: 'blank', score: null });
      }
    }

    if (studentMarks.size > 0) {
      studentBlocks.push({
        name: rawName,
        className: blockClass,
        marks: studentMarks,
        validNumericCount,
        nonZeroCount,
        explicitAbsentCount
      });
    }
  }

  // Keep only questions with a real title (or valid scores)
  const activeQuestions = questionOrder
    .map(qId => questionCatalog.get(qId))
    .filter(q => q && (q.title || q.hasAnyValidScore));

  if (studentBlocks.length === 0 || activeQuestions.length === 0) {
    return null;
  }

  // Deduplicate repeated student blocks (keep the one with higher non-zero count, then later block)
  const dedupedByName = new Map();
  let duplicateStudentCount = 0;
  for (const sb of studentBlocks) {
    const key = sb.name.toLowerCase().replace(/[^a-z0-9]/g, '');
    if (dedupedByName.has(key)) {
      duplicateStudentCount++;
      const existing = dedupedByName.get(key);
      if (sb.nonZeroCount >= existing.nonZeroCount) {
        dedupedByName.set(key, sb);
      }
    } else {
      dedupedByName.set(key, sb);
    }
  }
  const uniqueStudents = Array.from(dedupedByName.values());

  // Finalise maxMarks for each question — handle placeholder "/ 1" denominators!
  let inferredMaxCount = 0;
  const finalQuestions = activeQuestions.map((q, idx) => {
    let maxMarks = q.declaredMax || 0;
    const observed = q.observedMax || 0;
    if (maxMarks <= 0 || observed > maxMarks) {
      maxMarks = Math.max(q.inlineTitleMax || 0, maxMarks, observed, 1);
      inferredMaxCount++;
    }
    const label = buildCanonicalQuestionLabel(q.qNum, q.title, idx + 1);
    return {
      ...q,
      label,
      maxMarks
    };
  });

  const totalMax = finalQuestions.reduce((sum, q) => sum + q.maxMarks, 0);

  // Build canonical horizontal sheet for qlaParser.js
  const titleParts = [detectedSubject, detectedPaper].filter(Boolean);
  const assessmentTitle = titleParts.length > 0
    ? titleParts.join(' — ')
    : (cleanText(sheet.name) && cleanText(sheet.name).toLowerCase() !== 'sheet1'
        ? cleanText(sheet.name)
        : 'Question Level Analysis');

  const canonicalRows = [];
  canonicalRows.push([assessmentTitle]);
  canonicalRows.push([
    '',
    'Student Name',
    'Class',
    ...finalQuestions.map(q => q.label),
    'TOTAL MARKS',
    'PERCENTAGE'
  ]);
  canonicalRows.push([
    '',
    'Marks per Q',
    '',
    ...finalQuestions.map(q => q.maxMarks),
    totalMax,
    ''
  ]);

  uniqueStudents.forEach((st, idx) => {
    const allAbsentOrBlank = st.validNumericCount === 0;
    let total = 0;
    const scoreCells = finalQuestions.map(q => {
      if (allAbsentOrBlank) return 'A';
      const entry = st.marks.get(q.qId);
      if (!entry || entry.kind === 'absent') return 'A';
      if (entry.kind === 'blank') return '';
      total += entry.score;
      return entry.score;
    });

    const pct = totalMax > 0 && !allAbsentOrBlank
      ? `${((total / totalMax) * 100).toFixed(1)}%`
      : '0.0%';

    canonicalRows.push([
      idx + 1,
      st.name,
      st.className || '',
      ...scoreCells,
      allAbsentOrBlank ? 0 : total,
      pct
    ]);
  });

  const notes = [
    `[${sheet.name}] Auto-adapted stacked per-student vertical QLA format (${uniqueStudents.length} students, ${finalQuestions.length} questions/topics).`
  ];
  if (inferredMaxCount > 0) {
    notes.push(
      `[${sheet.name}] Inferred maximum marks from highest observed student scores for ${inferredMaxCount} ${inferredMaxCount === 1 ? 'question' : 'questions'} because the sheet's denominator column was "/ 1" or missing.`
    );
  }
  if (duplicateStudentCount > 0) {
    notes.push(
      `[${sheet.name}] Merged ${duplicateStudentCount} duplicate student ${duplicateStudentCount === 1 ? 'entry' : 'entries'} (kept highest-scoring record).`
    );
  }
  if (skippedPlaceholderBlocks > 0) {
    notes.push(
      `[${sheet.name}] Skipped ${skippedPlaceholderBlocks} blank/template student ${skippedPlaceholderBlocks === 1 ? 'block' : 'blocks'}.`
    );
  }

  return {
    sheet: {
      ...sheet,
      rows: canonicalRows
    },
    adapted: true,
    formatType: 'vertical_student_blocks',
    detection: {
      mode: 'vertical_blocks',
      studentsCount: uniqueStudents.length,
      questionsCount: finalQuestions.length,
      inferredMaxCount,
      isCanonical: false
    },
    notes
  };
}

/**
 * ---------------------------------------------------------------------------
 * FORMAT 2: Transposed QLA Matrix Detector & Converter
 * ---------------------------------------------------------------------------
 * Handles sheets where Questions/Topics run down column 0/1 and Student Names
 * run across a header row near the top.
 */
export function detectAndConvertTransposedSheet(sheet) {
  if (!sheet || !Array.isArray(sheet.rows) || sheet.rows.length < 3) return null;
  const rows = sheet.rows;
  const maxScan = Math.min(rows.length, 6);

  for (let r = 0; r < maxScan; r++) {
    const row = rows[r];
    if (!Array.isArray(row) || row.length < 4) continue;

    // Look for a question/topic header in col 0..2
    let qCol = -1;
    let topicCol = -1;
    let maxMarksCol = -1;

    for (let c = 0; c < Math.min(row.length, 5); c++) {
      const norm = normAlpha(row[c]);
      if (qCol === -1 && (norm === 'question' || norm === 'questions' || norm === 'q' || norm === 'qno' || norm === 'item')) {
        qCol = c;
      } else if (topicCol === -1 && (norm === 'topic' || norm === 'questiontitle' || norm === 'title' || norm === 'skill' || norm === 'description')) {
        topicCol = c;
      } else if (maxMarksCol === -1 && isMaxMarksLabel(row[c])) {
        maxMarksCol = c;
      }
    }

    if (qCol === -1 && topicCol === -1) continue;

    // Count student-name-like headers across the remaining columns
    const startStudentCol = Math.max(qCol, topicCol, maxMarksCol) + 1;
    const studentCols = [];
    for (let c = startStudentCol; c < row.length; c++) {
      const header = cleanText(row[c]);
      if (!header || isTrailingMetadataHeader(header) || isMaxMarksLabel(header)) continue;
      if (isValidStudentNameValue(header)) {
        studentCols.push({ colIndex: c, name: header });
      }
    }

    if (studentCols.length < 2) continue;

    // Parse question rows below row r
    const questions = [];
    let inferredMaxCount = 0;

    for (let qr = r + 1; qr < rows.length; qr++) {
      const qRow = rows[qr];
      if (!Array.isArray(qRow)) continue;
      const rawQ = qCol !== -1 ? cleanText(qRow[qCol]) : '';
      const rawTopic = topicCol !== -1 ? cleanText(qRow[topicCol]) : '';
      if (!rawQ && !rawTopic) continue;
      if (/^(total|average|mean|percentage|percent|grade|summary)\b/i.test(rawQ || rawTopic)) continue;
      if (isPlaceholderText(rawQ) && isPlaceholderText(rawTopic)) continue;

      const scores = studentCols.map(sc => parseFlexibleScoreCell(qRow[sc.colIndex]));
      const numericScores = scores.filter(s => s.kind === 'number').map(s => s.score);
      if (numericScores.length === 0 && !scores.some(s => s.kind === 'absent')) continue;

      const observedMax = numericScores.length > 0 ? Math.max(...numericScores) : 0;
      let declaredMax = 0;
      if (maxMarksCol !== -1) {
        const mNum = Number(cleanText(qRow[maxMarksCol]));
        if (Number.isFinite(mNum) && mNum > 0) declaredMax = mNum;
      }
      const inlineMax = extractInlineMaxMarks(rawTopic || rawQ) || 0;
      let maxMarks = Math.max(declaredMax, inlineMax);
      if (maxMarks <= 0 || observedMax > maxMarks) {
        maxMarks = Math.max(maxMarks, observedMax, 1);
        inferredMaxCount++;
      }

      const label = buildCanonicalQuestionLabel(rawQ, rawTopic || rawQ, questions.length + 1);
      questions.push({ label, maxMarks, scores });
    }

    if (questions.length < 1) continue;

    const totalMax = questions.reduce((sum, q) => sum + q.maxMarks, 0);
    const title = cleanText(sheet.name) && cleanText(sheet.name).toLowerCase() !== 'sheet1'
      ? cleanText(sheet.name)
      : 'Question Level Analysis';

    const canonicalRows = [
      [title],
      ['', 'Student Name', 'Class', ...questions.map(q => q.label), 'TOTAL MARKS', 'PERCENTAGE'],
      ['', 'Marks per Q', '', ...questions.map(q => q.maxMarks), totalMax, '']
    ];

    studentCols.forEach((sc, sIdx) => {
      const stuScores = questions.map(q => q.scores[sIdx]);
      const anyNumeric = stuScores.some(s => s.kind === 'number');
      let total = 0;
      const cells = stuScores.map(s => {
        if (!anyNumeric || s.kind === 'absent') return 'A';
        if (s.kind === 'number') {
          total += s.score;
          return s.score;
        }
        return '';
      });
      const pct = totalMax > 0 && anyNumeric ? `${((total / totalMax) * 100).toFixed(1)}%` : '0.0%';
      canonicalRows.push([sIdx + 1, sc.name, '', ...cells, anyNumeric ? total : 0, pct]);
    });

    const notes = [
      `[${sheet.name}] Auto-transposed question-by-student matrix (${studentCols.length} students, ${questions.length} questions/topics).`
    ];
    if (inferredMaxCount > 0) {
      notes.push(`[${sheet.name}] Inferred maximum marks from highest observed scores for ${inferredMaxCount} ${inferredMaxCount === 1 ? 'question' : 'questions'}.`);
    }

    return {
      sheet: { ...sheet, rows: canonicalRows },
      adapted: true,
      formatType: 'transposed_matrix',
      detection: {
        mode: 'transposed',
        studentsCount: studentCols.length,
        questionsCount: questions.length,
        inferredMaxCount,
        isCanonical: false
      },
      notes
    };
  }

  return null;
}

/**
 * ---------------------------------------------------------------------------
 * FORMAT 3: Horizontal QLA Sheet Scoring & Flexible Normaliser
 * ---------------------------------------------------------------------------
 */

function scoreColumnContent(rows, headerRowIndex, colIndex) {
  let surnameCommaFirst = 0;
  let multiWordNames = 0;
  let singleWordNames = 0;
  let numericOrCode = 0;
  let hasMaxMarksInCol = false;
  let inspected = 0;

  const maxInspectRow = Math.min(rows.length, headerRowIndex + 30);
  for (let r = headerRowIndex + 1; r < maxInspectRow; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;
    const kind = classifyNameCell(row[colIndex]);
    if (kind === 'empty') continue;

    if (kind === 'max_marks') {
      hasMaxMarksInCol = true;
      continue;
    }
    if (kind === 'summary') continue;

    inspected++;
    if (kind === 'surname_comma_first') surnameCommaFirst++;
    else if (kind === 'multi_word_name') multiWordNames++;
    else if (kind === 'single_word_name') singleWordNames++;
    else if (kind === 'numeric' || kind === 'class_code' || kind === 'single_letter') numericOrCode++;
  }

  let score = 0;
  if (hasMaxMarksInCol) score += 28;

  const totalNameLike = surnameCommaFirst + multiWordNames + singleWordNames;
  if (inspected > 0) {
    const nameRatio = totalNameLike / inspected;
    if (surnameCommaFirst > 0) score += 22;
    if (multiWordNames > 0) score += 14;
    if (nameRatio >= 0.7 && totalNameLike >= 1) score += 18;
    else if (nameRatio >= 0.5 && totalNameLike >= 1) score += 8;
    if (numericOrCode > totalNameLike) score -= 45;
  }

  return {
    score,
    hasMaxMarksInCol,
    totalNameLike,
    surnameCommaFirst,
    multiWordNames,
    singleWordNames,
    inspected
  };
}

/**
 * Counts how many columns to the right contain numeric mark data in rows below headerRowIndex.
 */
function countNumericDataColumns(rows, headerRowIndex) {
  const row = rows[headerRowIndex];
  if (!Array.isArray(row)) return 0;
  let maxCols = row.length;
  for (let r = headerRowIndex + 1; r < Math.min(rows.length, headerRowIndex + 8); r++) {
    if (Array.isArray(rows[r]) && rows[r].length > maxCols) maxCols = rows[r].length;
  }

  let numericCols = 0;
  for (let c = 1; c < maxCols; c++) {
    let nums = 0;
    for (let r = headerRowIndex + 1; r < Math.min(rows.length, headerRowIndex + 12); r++) {
      const cell = cleanText(rows[r]?.[c]);
      if (cell !== '' && Number.isFinite(Number(cell))) nums++;
    }
    if (nums >= 2) numericCols++;
  }
  return numericCols;
}

function scoreRowContext(rows, rowIndex) {
  let score = 0;
  const row = rows[rowIndex];
  if (!Array.isArray(row)) return 0;

  const nextRow = Array.isArray(rows[rowIndex + 1]) ? rows[rowIndex + 1] : [];
  const nextNextRow = Array.isArray(rows[rowIndex + 2]) ? rows[rowIndex + 2] : [];

  const combinedHeaderRows = [row, nextRow, nextNextRow];
  let hasClass = false;
  let hasQuestion = false;
  let hasTotalOrPct = false;
  let hasMaxRowBelow = false;

  for (const r of combinedHeaderRows) {
    for (const cell of r) {
      if (isClassSynonymHeader(cell)) hasClass = true;
      if (isQuestionLabel(cell)) hasQuestion = true;
      if (isTotalOrPctHeader(cell)) hasTotalOrPct = true;
    }
  }

  const scanLimit = Math.min(rows.length, rowIndex + 6);
  for (let r = rowIndex + 1; r < scanLimit; r++) {
    const candidateRow = rows[r];
    if (!Array.isArray(candidateRow)) continue;
    if (candidateRow.some(cell => isMaxMarksLabel(cell))) {
      hasMaxRowBelow = true;
      break;
    }
  }

  if (hasClass) score += 16;
  if (hasQuestion) score += 18;
  if (hasTotalOrPct) score += 12;
  if (hasMaxRowBelow) score += 20;

  // Support flexible horizontal QLA sheets that lack "Q" prefixes or "Marks per Q" row
  // but clearly have multiple numeric score columns across student rows.
  if (score === 0) {
    const numericCols = countNumericDataColumns(rows, rowIndex);
    if (numericCols >= 2) {
      score += 14;
    }
  }

  return score;
}

/**
 * Finds the best max-marks row below headerRowIndex, returning row index and column index
 * where the max-marks label was located.
 */
export function findBestMaxMarksRow(rows, headerRowIndex, preferredColIndex = -1) {
  const maxScan = Math.min(rows.length, headerRowIndex + 10);

  // First pass: check preferred column directly
  if (preferredColIndex >= 0) {
    for (let r = headerRowIndex + 1; r < maxScan; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      if (isMaxMarksLabel(row[preferredColIndex])) {
        return {
          maxMarksRowIndex: r,
          labelColIndex: preferredColIndex,
          isCanonicalLabel: isCanonicalMaxMarksLabel(row[preferredColIndex])
        };
      }
    }
  }

  // Second pass: check any early column (e.g. col 0..preferred+2) for a max-marks label
  for (let r = headerRowIndex + 1; r < maxScan; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;
    const maxColCheck = Math.min(row.length, Math.max(4, preferredColIndex + 3));
    for (let c = 0; c < maxColCheck; c++) {
      if (isMaxMarksLabel(row[c])) {
        const hasNumbersRight = row.slice(c + 1).some(cell => {
          const t = cleanText(cell);
          const n = Number(t);
          return t !== '' && Number.isFinite(n) && n > 0;
        });
        if (hasNumbersRight) {
          return {
            maxMarksRowIndex: r,
            labelColIndex: c,
            isCanonicalLabel: isCanonicalMaxMarksLabel(row[c])
          };
        }
      }
    }
  }

  return null;
}

/**
 * Finds the most appropriate class column on headerRowIndex (or returns -1 if none).
 */
export function findBestClassHeader(rows, headerRowIndex, excludedCols = new Set()) {
  const row = rows[headerRowIndex];
  if (!Array.isArray(row)) return { colIndex: -1, originalHeader: '', isCanonical: false };

  let bestIdx = -1;
  let bestScore = -1;
  let bestHeader = '';
  let bestCanonical = false;

  for (let c = 0; c < row.length; c++) {
    if (excludedCols.has(c)) continue;
    const text = cleanText(row[c]);
    if (!text) continue;

    if (isCanonicalClassHeader(text)) {
      return { colIndex: c, originalHeader: text, isCanonical: true };
    }
    if (isClassSynonymHeader(text)) {
      const score = normAlpha(text) === 'set' || normAlpha(text) === 'group' ? 75 : 85;
      if (score > bestScore) {
        bestScore = score;
        bestIdx = c;
        bestHeader = text;
        bestCanonical = false;
      }
    }
  }

  return { colIndex: bestIdx, originalHeader: bestHeader, isCanonical: bestCanonical };
}

/**
 * Searches a QLA sheet's rows for the most appropriate student header column
 * (or split Surname + First Name column pair).
 */
export function findBestStudentHeader(rows) {
  if (!Array.isArray(rows) || rows.length === 0) return null;

  const maxHeaderScan = Math.min(rows.length, 15);
  let bestCandidate = null;

  for (let r = 0; r < maxHeaderScan; r++) {
    const row = rows[r];
    if (!Array.isArray(row)) continue;

    const rowContextScore = scoreRowContext(rows, r);
    if (rowContextScore === 0) continue;

    // 1. Check for split Surname + First Name columns on the same row
    let surnameCol = -1;
    let firstNameCol = -1;
    for (let c = 0; c < row.length; c++) {
      const norm = normAlpha(row[c]);
      if (surnameCol === -1 && SURNAME_EXACT.has(norm)) surnameCol = c;
      if (firstNameCol === -1 && FIRSTNAME_EXACT.has(norm)) firstNameCol = c;
    }

    if (surnameCol !== -1 && firstNameCol !== -1) {
      const surnameContent = scoreColumnContent(rows, r, surnameCol);
      const firstContent = scoreColumnContent(rows, r, firstNameCol);
      const totalScore =
        95 +
        rowContextScore +
        Math.max(surnameContent.score, firstContent.score) +
        (surnameContent.totalNameLike > 0 && firstContent.totalNameLike > 0 ? 15 : 0);

      if (!bestCandidate || totalScore > bestCandidate.score) {
        bestCandidate = {
          mode: 'split',
          headerRowIndex: r,
          nameColIndex: Math.min(surnameCol, firstNameCol),
          surnameColIndex: surnameCol,
          firstNameColIndex: firstNameCol,
          originalHeader: `${cleanText(row[surnameCol])} + ${cleanText(row[firstNameCol])}`,
          isCanonical: false,
          score: totalScore
        };
      }
    }

    // 2. Check every cell as a single student-name header candidate
    for (let c = 0; c < row.length; c++) {
      const headerText = cleanText(row[c]);
      const headerScore = scoreStudentHeaderText(headerText);
      if (headerScore < 0) continue;

      const content = scoreColumnContent(rows, r, c);

      if (headerScore > 0) {
        const totalScore = headerScore + rowContextScore + content.score;
        if (!bestCandidate || totalScore > bestCandidate.score) {
          bestCandidate = {
            mode: 'single',
            headerRowIndex: r,
            nameColIndex: c,
            originalHeader: headerText,
            isCanonical: isCanonicalStudentHeader(headerText),
            score: totalScore
          };
        }
      } else if (rowContextScore >= 30) {
        if (isClassSynonymHeader(headerText) || isQuestionLabel(headerText) || isTotalOrPctHeader(headerText)) {
          continue;
        }
        const strongNameEvidence =
          content.hasMaxMarksInCol ||
          content.surnameCommaFirst >= 1 ||
          (content.multiWordNames >= 2 && content.score >= 25);

        if (strongNameEvidence) {
          const totalScore = 45 + rowContextScore + content.score;
          if (!bestCandidate || totalScore > bestCandidate.score) {
            bestCandidate = {
              mode: 'inferred',
              headerRowIndex: r,
              nameColIndex: c,
              originalHeader: headerText || `(Column ${c + 1})`,
              isCanonical: false,
              score: totalScore
            };
          }
        }
      }
    }
  }

  if (!bestCandidate || bestCandidate.score < 80) {
    return null;
  }

  return bestCandidate;
}

/**
 * Inspects horizontal question columns between startCol and endCol for:
 * - multi-row Question + Topic headers that qlaParser.js would overwrite
 * - missing Q prefixes on question headers
 * - missing or undersized max marks
 */
function inspectHorizontalEnhancements(rows, headerRowIndex, nameColIndex, classColIndex, maxMarksInfo) {
  const startCol = classColIndex !== -1 ? classColIndex + 1 : nameColIndex + 1;
  const maxMarksRowIndex = maxMarksInfo ? maxMarksInfo.maxMarksRowIndex : -1;
  const headerScanEnd = maxMarksRowIndex !== -1 ? maxMarksRowIndex : headerRowIndex + 1;

  // Locate first TOTAL MARKS / PERCENTAGE / trailing metadata column
  let totalCol = -1;
  let firstTrailingMetaCol = -1;
  const rowWidth = Math.max(
    ...rows.slice(headerRowIndex, Math.min(rows.length, headerScanEnd + 2)).map(r => (Array.isArray(r) ? r.length : 0)),
    0
  );

  for (let c = startCol; c < rowWidth; c++) {
    for (let r = headerRowIndex; r <= Math.min(rows.length - 1, Math.max(headerRowIndex, maxMarksRowIndex)); r++) {
      const cell = rows[r]?.[c];
      if (totalCol === -1 && isTotalOrPctHeader(cell)) {
        totalCol = c;
      }
      if (firstTrailingMetaCol === -1 && isTrailingMetadataHeader(cell)) {
        firstTrailingMetaCol = c;
      }
    }
  }

  const endCol = totalCol !== -1 ? totalCol : (firstTrailingMetaCol !== -1 ? firstTrailingMetaCol : rowWidth);

  // Check if there are multi-row non-section headers (e.g. row A = "Q1", row B = "Homestead Act")
  let hasMultiRowTopics = false;
  let hasUnprefixedQuestions = false;
  let hasUndersizedMax = false;

  if (endCol > startCol) {
    for (let c = startCol; c < endCol; c++) {
      const nonSectionLabels = [];
      for (let r = headerRowIndex; r < headerScanEnd; r++) {
        const text = cleanText(rows[r]?.[c]);
        if (text && !isSectionLabel(text) && !isMaxMarksLabel(text)) {
          nonSectionLabels.push(text);
        }
      }
      if (nonSectionLabels.length >= 2) {
        hasMultiRowTopics = true;
      }
      if (nonSectionLabels.length >= 1) {
        const lastLabel = nonSectionLabels[nonSectionLabels.length - 1];
        if (!/^Q\s*\d+/i.test(lastLabel)) {
          hasUnprefixedQuestions = true;
        }
      }
    }

    // Check if existing maxMarks row has invalid/undersized max marks (e.g. "/ 1" or 0)
    if (maxMarksRowIndex !== -1) {
      const mmRow = rows[maxMarksRowIndex] || [];
      let undersizedCols = 0;
      for (let c = startCol; c < endCol; c++) {
        const declared = Number(cleanText(mmRow[c]));
        let observedMax = 0;
        for (let r = maxMarksRowIndex + 1; r < rows.length; r++) {
          const rName = cleanText(rows[r]?.[nameColIndex]);
          if (!rName || !/[a-zA-Z]/.test(rName)) continue;
          const val = Number(cleanText(rows[r]?.[c]));
          if (Number.isFinite(val) && val > observedMax) observedMax = val;
        }
        if ((!Number.isFinite(declared) || declared <= 0) && observedMax > 0) {
          undersizedCols++;
        } else if (Number.isFinite(declared) && declared === 1 && observedMax > 1) {
          undersizedCols++;
        }
      }
      if (undersizedCols > 0) hasUndersizedMax = true;
    }
  }

  return {
    startCol,
    endCol,
    totalCol,
    firstTrailingMetaCol,
    needsClassCol: classColIndex === -1,
    needsMaxMarksRow: maxMarksInfo === null,
    needsTotalCol: totalCol === -1 && firstTrailingMetaCol !== -1,
    hasMultiRowTopics,
    hasUnprefixedQuestions,
    hasUndersizedMax
  };
}

/**
 * Adapts a single QLA sheet so that non-standard formats (vertical student blocks,
 * transposed matrices, non-standard headers, split names, multi-row topic headings,
 * missing Class / Marks per Q rows) are normalised into the exact format parseQlaWorkbook expects.
 *
 * Already-canonical sheets are returned untouched (adapted: false, same object reference).
 */
export function adaptQlaSheetForParser(sheet) {
  if (!sheet || !Array.isArray(sheet.rows) || sheet.rows.length === 0) {
    return { sheet, adapted: false, formatType: 'empty', detection: null, notes: [] };
  }

  const rows = sheet.rows;

  // 1. Try Stacked Per-Student Vertical QLA Blocks FIRST (because "Name" sits in row metadata)
  const verticalAdapted = detectAndConvertVerticalStudentBlocks(sheet);
  if (verticalAdapted) {
    return verticalAdapted;
  }

  // 2. Try Horizontal QLA Detection
  const detection = findBestStudentHeader(rows);

  // 3. If not horizontal, try Transposed QLA Matrix (Questions down rows, Students across columns)
  if (!detection) {
    const transposedAdapted = detectAndConvertTransposedSheet(sheet);
    if (transposedAdapted) {
      return transposedAdapted;
    }
    return { sheet, adapted: false, formatType: 'unrecognised', detection: null, notes: [] };
  }

  const excludedForClass = new Set([detection.nameColIndex]);
  if (detection.mode === 'split') {
    excludedForClass.add(detection.surnameColIndex);
    excludedForClass.add(detection.firstNameColIndex);
  }

  const classInfo = findBestClassHeader(rows, detection.headerRowIndex, excludedForClass);
  const maxMarksInfo = findBestMaxMarksRow(rows, detection.headerRowIndex, detection.nameColIndex);
  const enhancements = inspectHorizontalEnhancements(
    rows,
    detection.headerRowIndex,
    detection.nameColIndex,
    classInfo.colIndex,
    maxMarksInfo
  );

  const needsStudentAdapt = !detection.isCanonical;
  const needsClassAdapt = classInfo.colIndex !== -1 && !classInfo.isCanonical;
  const needsMaxMarksAdapt =
    maxMarksInfo !== null &&
    (maxMarksInfo.labelColIndex !== detection.nameColIndex || !maxMarksInfo.isCanonicalLabel);

  const needsStructuralAdapt =
    enhancements.needsMaxMarksRow ||
    enhancements.needsClassCol ||
    enhancements.needsTotalCol ||
    enhancements.hasMultiRowTopics ||
    enhancements.hasUnprefixedQuestions ||
    enhancements.hasUndersizedMax;

  if (!needsStudentAdapt && !needsClassAdapt && !needsMaxMarksAdapt && !needsStructuralAdapt) {
    return {
      sheet,
      adapted: false,
      formatType: 'canonical_horizontal',
      detection,
      notes: []
    };
  }

  // Deep-clone rows so we never mutate caller input
  const clonedRows = rows.map(row => (Array.isArray(row) ? [...row] : row));
  const notes = [];

  let nameCol = detection.nameColIndex;
  let classCol = classInfo.colIndex;
  let maxMarksRowIdx = maxMarksInfo ? maxMarksInfo.maxMarksRowIndex : -1;

  if (detection.mode === 'split') {
    const keepCol = Math.min(detection.surnameColIndex, detection.firstNameColIndex);
    const dropCol = Math.max(detection.surnameColIndex, detection.firstNameColIndex);
    nameCol = keepCol;

    for (let r = 0; r < clonedRows.length; r++) {
      const row = clonedRows[r];
      if (!Array.isArray(row)) continue;

      if (r === detection.headerRowIndex) {
        row[keepCol] = 'Student Name';
      } else if (r === maxMarksRowIdx) {
        row[keepCol] = 'Marks per Q';
      } else if (r > (maxMarksRowIdx !== -1 ? maxMarksRowIdx : detection.headerRowIndex)) {
        const sVal = cleanText(row[detection.surnameColIndex]);
        const fVal = cleanText(row[detection.firstNameColIndex]);
        if (sVal && fVal) {
          row[keepCol] = `${sVal}, ${fVal}`;
        } else {
          row[keepCol] = sVal || fVal || '';
        }
      }

      if (dropCol < row.length) {
        row.splice(dropCol, 1);
      }
    }

    if (classCol > dropCol) classCol -= 1;
    if (needsClassAdapt && classCol >= 0) {
      clonedRows[detection.headerRowIndex][classCol] = 'Class';
      notes.push(`[${sheet.name}] Adapted class column "${classInfo.originalHeader}" to "Class".`);
    }

    notes.push(
      `[${sheet.name}] Combined split student columns (${detection.originalHeader}) into "Student Name".`
    );
  } else {
    if (needsStudentAdapt) {
      clonedRows[detection.headerRowIndex][nameCol] = 'Student Name';
      notes.push(
        `[${sheet.name}] Adapted student header "${detection.originalHeader}" to "Student Name".`
      );
    }

    if (needsClassAdapt && classCol >= 0) {
      clonedRows[detection.headerRowIndex][classCol] = 'Class';
      notes.push(`[${sheet.name}] Adapted class header "${classInfo.originalHeader}" to "Class".`);
    }

    if (needsMaxMarksAdapt && maxMarksInfo) {
      const mmRow = clonedRows[maxMarksRowIdx];
      if (Array.isArray(mmRow)) {
        mmRow[nameCol] = 'Marks per Q';
      }
      notes.push(`[${sheet.name}] Aligned maximum marks row with student column.`);
    }
  }

  // Synthesise missing Class column right after Student Name so qlaParser.js never misaligns questions
  if (classCol === -1) {
    const insertIdx = nameCol + 1;
    for (let r = 0; r < clonedRows.length; r++) {
      const row = clonedRows[r];
      if (!Array.isArray(row)) continue;
      while (row.length < insertIdx) row.push('');
      row.splice(insertIdx, 0, r === detection.headerRowIndex ? 'Class' : '');
    }
    classCol = insertIdx;
    notes.push(`[${sheet.name}] Added blank "Class" column (classes matched automatically from Current data snapshot).`);
  }

  // Re-evaluate question column range after any split/class column adjustments
  const startCol = classCol + 1;
  const headerScanEnd = maxMarksRowIdx !== -1 ? maxMarksRowIdx : detection.headerRowIndex + 1;
  const width = Math.max(...clonedRows.map(r => (Array.isArray(r) ? r.length : 0)), 0);

  let totalCol = -1;
  let trailingMetaCol = -1;
  for (let c = startCol; c < width; c++) {
    for (let r = detection.headerRowIndex; r <= Math.min(clonedRows.length - 1, Math.max(detection.headerRowIndex, maxMarksRowIdx)); r++) {
      const cell = clonedRows[r]?.[c];
      if (totalCol === -1 && isTotalOrPctHeader(cell)) totalCol = c;
      if (trailingMetaCol === -1 && isTrailingMetadataHeader(cell)) trailingMetaCol = c;
    }
  }

  // If there is trailing metadata (e.g., Grade, Comment) without TOTAL MARKS, insert TOTAL MARKS before it
  if (totalCol === -1 && trailingMetaCol !== -1) {
    for (let r = 0; r < clonedRows.length; r++) {
      const row = clonedRows[r];
      if (!Array.isArray(row)) continue;
      while (row.length < trailingMetaCol) row.push('');
      row.splice(trailingMetaCol, 0, r === detection.headerRowIndex ? 'TOTAL MARKS' : '');
    }
    totalCol = trailingMetaCol;
    notes.push(`[${sheet.name}] Separated trailing non-question columns from question marks.`);
  }

  // Determine endCol of question columns
  let endCol = totalCol !== -1 ? totalCol : width;
  // Trim trailing completely empty columns
  while (endCol > startCol) {
    let anyVal = false;
    for (let r = detection.headerRowIndex; r < clonedRows.length; r++) {
      if (cleanText(clonedRows[r]?.[endCol - 1]) !== '') {
        anyVal = true;
        break;
      }
    }
    if (!anyVal) endCol--;
    else break;
  }

  // Merge multi-row Question + Topic headings and normalise unprefixed question headings
  let mergedTopicsCount = 0;
  let prefixedQuestionsCount = 0;
  const inlineMaxByCol = new Map();

  if (endCol > startCol) {
    // Check if there is a separate Topic row immediately below headerRowIndex (when maxMarksRowIdx === -1)
    let effectiveHeaderEnd = headerScanEnd;
    if (maxMarksRowIdx === -1 && detection.headerRowIndex + 1 < clonedRows.length) {
      const nextRow = clonedRows[detection.headerRowIndex + 1] || [];
      const nextNameCell = cleanText(nextRow[nameCol]);
      const nextHasNonNumericHeaders = (() => {
        let textCells = 0;
        let numCells = 0;
        for (let c = startCol; c < endCol; c++) {
          const val = cleanText(nextRow[c]);
          if (!val) continue;
          if (Number.isFinite(Number(val))) numCells++;
          else textCells++;
        }
        return textCells >= 2 && numCells === 0 && !isValidStudentNameValue(nextNameCell);
      })();
      if (nextHasNonNumericHeaders) {
        effectiveHeaderEnd = detection.headerRowIndex + 2;
      }
    }

    const labelTargetRow = Math.max(detection.headerRowIndex, effectiveHeaderEnd - 1);

    for (let c = startCol; c < endCol; c++) {
      const parts = [];
      for (let r = detection.headerRowIndex; r < effectiveHeaderEnd; r++) {
        const text = cleanText(clonedRows[r]?.[c]);
        if (text && !isSectionLabel(text) && !isMaxMarksLabel(text)) {
          parts.push(text);
        }
      }

      const inlineMax = parts.map(extractInlineMaxMarks).find(Boolean);
      if (inlineMax) inlineMaxByCol.set(c, inlineMax);

      if (parts.length >= 2) {
        // Combine question number/ref + topic text so qlaParser.js keeps both
        const qRefPart = parts.find(p => /^(?:Q\s*)?\d+[a-zA-Z]?$/i.test(p) || /^Question\s*\d+/i.test(p));
        const topicParts = parts.filter(p => p !== qRefPart);
        const combined = buildCanonicalQuestionLabel(
          qRefPart || String(c - startCol + 1),
          topicParts.join(' - '),
          c - startCol + 1
        );
        clonedRows[labelTargetRow][c] = combined;
        mergedTopicsCount++;
      } else if (parts.length === 1) {
        const single = parts[0];
        if (!/^Q\s*\d+/i.test(single)) {
          const normalised = /^\d+[a-zA-Z]?$/.test(single)
            ? `Q${single}`
            : buildCanonicalQuestionLabel(String(c - startCol + 1), single, c - startCol + 1);
          clonedRows[labelTargetRow][c] = normalised;
          prefixedQuestionsCount++;
        }
      }
    }

    if (mergedTopicsCount > 0) {
      notes.push(`[${sheet.name}] Combined multi-row question and topic headings for ${mergedTopicsCount} ${mergedTopicsCount === 1 ? 'column' : 'columns'}.`);
    }
    if (prefixedQuestionsCount > 0) {
      notes.push(`[${sheet.name}] Normalised ${prefixedQuestionsCount} question/topic column ${prefixedQuestionsCount === 1 ? 'heading' : 'headings'}.`);
    }

    // Synthesise missing "Marks per Q" row OR fix placeholder "/ 1" / missing max marks
    if (maxMarksRowIdx === -1) {
      const insertAt = effectiveHeaderEnd;
      const newMaxRow = new Array(Math.max(endCol + 1, nameCol + 1)).fill('');
      newMaxRow[nameCol] = 'Marks per Q';

      let inferredCount = 0;
      let totalMaxSum = 0;
      for (let c = startCol; c < endCol; c++) {
        let observedMax = 0;
        for (let r = insertAt; r < clonedRows.length; r++) {
          const rName = cleanText(clonedRows[r]?.[nameCol]);
          if (!rName || !/[a-zA-Z]/.test(rName)) continue;
          const parsed = parseFlexibleScoreCell(clonedRows[r]?.[c]);
          if (parsed.kind === 'number') {
            if (parsed.score > observedMax) observedMax = parsed.score;
            if (parsed.inlineMax && parsed.inlineMax > observedMax) {
              inlineMaxByCol.set(c, Math.max(inlineMaxByCol.get(c) || 0, parsed.inlineMax));
            }
            // Normalise "3/4" cells into pure numeric scores for qlaParser.js
            if (parsed.inlineMax) clonedRows[r][c] = parsed.score;
          }
        }
        const explicit = inlineMaxByCol.get(c) || 0;
        let maxMark = explicit;
        if (maxMark <= 0 || observedMax > maxMark) {
          maxMark = Math.max(explicit, observedMax, 1);
          inferredCount++;
        }
        newMaxRow[c] = maxMark;
        totalMaxSum += maxMark;
      }
      if (totalCol !== -1) {
        newMaxRow[totalCol] = totalMaxSum;
      }

      clonedRows.splice(insertAt, 0, newMaxRow);
      maxMarksRowIdx = insertAt;
      notes.push(
        inferredCount > 0
          ? `[${sheet.name}] Generated missing "Marks per Q" row (inferred maximum marks from highest observed scores for ${inferredCount} ${inferredCount === 1 ? 'question' : 'questions'}).`
          : `[${sheet.name}] Generated "Marks per Q" row from inline question mark totals.`
      );
    } else {
      // Check for placeholder "/ 1" or 0 max marks where observed scores exceed declared max
      const mmRow = clonedRows[maxMarksRowIdx];
      let liftedCount = 0;
      let totalMaxSum = 0;
      for (let c = startCol; c < endCol; c++) {
        const declared = Number(cleanText(mmRow[c]));
        let observedMax = 0;
        for (let r = maxMarksRowIdx + 1; r < clonedRows.length; r++) {
          const rName = cleanText(clonedRows[r]?.[nameCol]);
          if (!rName || !/[a-zA-Z]/.test(rName)) continue;
          const parsed = parseFlexibleScoreCell(clonedRows[r]?.[c]);
          if (parsed.kind === 'number' && parsed.score > observedMax) {
            observedMax = parsed.score;
          }
        }
        let finalMax = Number.isFinite(declared) && declared > 0 ? declared : 0;
        if (finalMax === 0 || (finalMax === 1 && observedMax > 1)) {
          finalMax = Math.max(inlineMaxByCol.get(c) || 0, observedMax, 1);
          mmRow[c] = finalMax;
          liftedCount++;
        }
        totalMaxSum += finalMax;
      }
      if (liftedCount > 0) {
        if (totalCol !== -1) mmRow[totalCol] = totalMaxSum;
        notes.push(
          `[${sheet.name}] Adjusted missing/placeholder maximum marks for ${liftedCount} ${liftedCount === 1 ? 'question' : 'questions'} using highest observed scores.`
        );
      }
    }
  }

  return {
    sheet: {
      ...sheet,
      rows: clonedRows
    },
    adapted: true,
    formatType: 'adapted_horizontal',
    detection,
    notes
  };
}

/**
 * Adapts all sheets in a QLA workbook prior to calling parseQlaWorkbook.
 *
 * @param {Array<{ name: string, rows: any[][] }>} sheets
 * @returns {{
 *   sheets: Array<{ name: string, rows: any[][] }>,
 *   adaptations: string[],
 *   sheetReports: Array<{ name: string, formatType: string, adapted: boolean, notes: string[] }>
 * }}
 */
export function adaptQlaWorkbookForParser(sheets) {
  if (!Array.isArray(sheets)) {
    return { sheets: [], adaptations: [], sheetReports: [] };
  }

  const adaptedSheets = [];
  const adaptations = [];
  const sheetReports = [];

  for (const sheet of sheets) {
    const result = adaptQlaSheetForParser(sheet);
    adaptedSheets.push(result.sheet);
    if (result.notes.length > 0) {
      adaptations.push(...result.notes);
    }
    sheetReports.push({
      name: sheet?.name || 'Sheet',
      formatType: result.formatType || 'unknown',
      adapted: result.adapted,
      notes: result.notes
    });
  }

  return {
    sheets: adaptedSheets,
    adaptations,
    sheetReports
  };
}
