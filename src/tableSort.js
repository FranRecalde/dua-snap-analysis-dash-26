/**
 * Pure table sorting utilities for Distance from Grade 5 and Student Groups tables.
 * Browser-only, in-memory only.
 */

/**
 * Parses an attendance value such as "95%", "95.2%", or 95 into a finite number, or null.
 */
export function parseAttendanceNumeric(val) {
  if (val === null || val === undefined || val === '') return null;
  if (typeof val === 'number') return Number.isFinite(val) ? val : null;
  const cleaned = String(val).replace(/%/g, '').trim();
  if (!cleaned) return null;
  const num = Number(cleaned);
  return Number.isFinite(num) ? num : null;
}

/**
 * Compares two values with nulls/undefined always placed last regardless of sort direction.
 */
function compareNullable(a, b, dir, isString = false) {
  const aMissing = a === null || a === undefined || a === '' || (typeof a === 'number' && Number.isNaN(a));
  const bMissing = b === null || b === undefined || b === '' || (typeof b === 'number' && Number.isNaN(b));
  if (aMissing && bMissing) return 0;
  if (aMissing) return 1;
  if (bMissing) return -1;

  const mult = dir === 'asc' ? 1 : -1;
  if (isString) {
    return String(a).localeCompare(String(b), undefined, { numeric: true, sensitivity: 'base' }) * mult;
  }
  return (Number(a) - Number(b)) * mult;
}

/**
 * Toggles a table sort state when a column header is clicked.
 * Numeric columns default to descending (highest to lowest) on first click;
 * text columns default to ascending (A-Z) on first click.
 */
export function toggleTableSortState(current, clickedKey, {
  textKeys = ['name', 'className', 'sen', 'disadvantaged'],
  allowResetOnThirdClick = false
} = {}) {
  if (!clickedKey) return current;
  const defaultDir = textKeys.includes(clickedKey) ? 'asc' : 'desc';

  if (current && current.key === clickedKey) {
    if (allowResetOnThirdClick && current.dir !== defaultDir) {
      return { key: null, dir: 'desc' };
    }
    return {
      key: clickedKey,
      dir: current.dir === 'desc' ? 'asc' : 'desc'
    };
  }

  return {
    key: clickedKey,
    dir: defaultDir
  };
}

/**
 * Sorts student detail rows (e.g. "Farthest from grade 5" and "Estimate 5+ shortfall").
 */
export function sortStudentDetailRows(rows = [], sortKey = 'gap', sortDir = 'desc', options = {}) {
  const list = Array.isArray(rows) ? [...rows] : [];
  const getDisplayName = typeof options.getDisplayName === 'function'
    ? options.getDisplayName
    : (s) => `${s.surname || ''}, ${s.firstName || ''}`.trim();

  const numericKeys = new Set(['points', 'result', 'estimate', 'gap', 'shortfall', 'attendance']);
  const isString = !numericKeys.has(sortKey);

  const getValue = (s, idx) => {
    switch (sortKey) {
      case 'name':
        return getDisplayName(s, idx);
      case 'className':
        return s.activeClass || s.className || '';
      case 'result':
      case 'points':
        return typeof s.points === 'number' ? s.points : null;
      case 'estimate':
        return typeof s.estimate === 'number' ? s.estimate : null;
      case 'gap':
        return typeof s.gap === 'number' ? s.gap : null;
      case 'shortfall':
        return typeof s.shortfall === 'number' ? s.shortfall : null;
      case 'sen':
        return s.sen || '';
      case 'disadvantaged':
        return s.disadvantaged || '';
      case 'attendance':
        return parseAttendanceNumeric(s.attendance);
      default:
        return s[sortKey];
    }
  };

  return list
    .map((item, idx) => ({ item, idx, val: getValue(item, idx) }))
    .sort((a, b) => {
      const cmp = compareNullable(a.val, b.val, sortDir, isString);
      if (cmp !== 0) return cmp;
      // Stable tie-breakers: larger gap first, then surname A-Z
      const gapDiff = (b.item.gap ?? 0) - (a.item.gap ?? 0);
      if (gapDiff !== 0) return gapDiff;
      return `${a.item.surname || ''} ${a.item.firstName || ''}`.localeCompare(
        `${b.item.surname || ''} ${b.item.firstName || ''}`,
        undefined,
        { sensitivity: 'base' }
      );
    })
    .map(entry => entry.item);
}

/**
 * Sorts Distance by Class summary rows (keeping Cohort Total separate).
 */
export function sortDistanceClassRows(classes = [], sortKey = null, sortDir = 'desc') {
  const list = Array.isArray(classes) ? [...classes] : [];
  if (!sortKey) return list;

  const isString = sortKey === 'className';
  const getValue = (c) => {
    switch (sortKey) {
      case 'className':
        return c.className || '';
      case 'satCount':
        return c.satCount ?? 0;
      case 'pctAtOrAbove5':
        return c.pctAtOrAbove5 ?? null;
      case 'pctOneAway':
        return c.pctOneAway ?? null;
      case 'pctTwoAway':
        return c.pctTwoAway ?? null;
      case 'pctThreeOrMoreAway':
        return c.pctThreeOrMoreAway ?? null;
      case 'averageGapBelow5':
        return c.below5Count > 0 ? c.averageGapBelow5 : 0;
      default:
        return c[sortKey] ?? null;
    }
  };

  return list.sort((a, b) => {
    const cmp = compareNullable(getValue(a), getValue(b), sortDir, isString);
    if (cmp !== 0) return cmp;
    return String(a.className || '').localeCompare(String(b.className || ''), undefined, { numeric: true });
  });
}

/**
 * Flattens and sorts Student Group breakdown categories when a sort column is active.
 * Groups flagged as `tooFew` are placed at the bottom when sorting by metric columns
 * (Average Grade, % 5+, Average Progress, Gap vs Rest), while sorting by Students or Group
 * includes all groups naturally.
 */
export function sortStudentGroupRows(categories = [], sortKey = null, sortDir = 'desc') {
  const flat = [];
  for (const cat of categories || []) {
    for (const group of cat.groups || []) {
      flat.push({
        ...group,
        category: cat.category
      });
    }
  }

  if (!sortKey) return flat;

  const metricKeys = new Set(['averageGrade', 'pct5Plus', 'averageProgress', 'gradeGap']);
  const isString = sortKey === 'name';

  const getValue = (g) => {
    if (metricKeys.has(sortKey) && g.tooFew) return null;
    switch (sortKey) {
      case 'name':
        return g.name || '';
      case 'studentsCount':
        return g.studentsCount ?? 0;
      case 'averageGrade':
        return typeof g.averageGrade === 'number' ? g.averageGrade : null;
      case 'pct5Plus':
        return g.satCount > 0 && typeof g.pct5Plus === 'number' ? g.pct5Plus : null;
      case 'averageProgress':
        return typeof g.averageProgress === 'number' ? g.averageProgress : null;
      case 'gradeGap':
        return typeof g.gradeGap === 'number' ? g.gradeGap : null;
      default:
        return g[sortKey] ?? null;
    }
  };

  return flat.sort((a, b) => {
    const cmp = compareNullable(getValue(a), getValue(b), sortDir, isString);
    if (cmp !== 0) return cmp;
    return String(a.name || '').localeCompare(String(b.name || ''), undefined, { sensitivity: 'base' });
  });
}
