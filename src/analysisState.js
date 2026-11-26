/**
 * Pure workspace scope, loaded-document summary, and Card Deck helpers.
 * Browser-only, in-memory only. British English labels throughout.
 */

export const ANALYSIS_MODES = {
  ALL: 'all',
  SNAPSHOT_1: 'snapshot1',
  SNAPSHOT_2: 'snapshot2',
  COMPARISON: 'comparison',
  QLA: 'qla'
};

function snapshotTitle(snapshot, fallback) {
  if (!snapshot) return fallback;
  return snapshot.snapshotName || snapshot.fileName || fallback;
}

/**
 * Build an explicit summary of all loaded documents, what mode is active,
 * and per-section data source labels so the user always knows whether they are
 * viewing one snapshot, comparing two snapshots, or combining with QLA.
 */
export function buildAnalysisScopeSummary({
  primarySnapshot = null,
  comparisonSnapshot = null,
  qlaData = null,
  classListsData = null,
  activeMode = ANALYSIS_MODES.ALL,
  comparisonOrderSwapped = false
} = {}) {
  const hasPrimary = !!(primarySnapshot && Array.isArray(primarySnapshot.records) && primarySnapshot.records.length > 0);
  const hasComparison = !!(comparisonSnapshot && Array.isArray(comparisonSnapshot.records) && comparisonSnapshot.records.length > 0);
  const hasQla = !!(qlaData && Array.isArray(qlaData.papers) && qlaData.papers.length > 0);
  const hasClassLists = !!(classListsData && Array.isArray(classListsData.allNewClassStudents) && classListsData.allNewClassStudents.length > 0);

  const snap1Title = snapshotTitle(primarySnapshot, 'Current data');
  const snap2Title = snapshotTitle(comparisonSnapshot, 'Older data (Baseline)');
  const qlaTitle = qlaData?.assessmentTitle || qlaData?.fileName || 'QLA';

  // Comparison direction matches getComparisonEndpoints() in app.js:
  // default (not swapped): Older data (Baseline) -> Current data
  const baselineLabel = hasComparison
    ? (comparisonOrderSwapped ? snap1Title : snap2Title)
    : '';
  const currentLabel = hasComparison
    ? (comparisonOrderSwapped ? snap2Title : snap1Title)
    : '';

  const loadedDocuments = [];
  if (hasPrimary) {
    loadedDocuments.push({
      key: 'snapshot1',
      kind: 'Current data',
      title: snap1Title,
      fileName: primarySnapshot.fileName || snap1Title,
      detail: `${primarySnapshot.records.length} records`
    });
  }
  if (hasComparison) {
    loadedDocuments.push({
      key: 'snapshot2',
      kind: 'Older data (Baseline)',
      title: snap2Title,
      fileName: comparisonSnapshot.fileName || snap2Title,
      detail: `${comparisonSnapshot.records.length} records`
    });
  }
  if (hasQla) {
    const paperCount = qlaData.papers.length;
    loadedDocuments.push({
      key: 'qla',
      kind: 'QLA',
      title: qlaTitle,
      fileName: qlaData.fileName || qlaTitle,
      detail: `${paperCount} ${paperCount === 1 ? 'paper' : 'papers'}`
    });
  }
  if (hasClassLists) {
    const classCount = new Set(classListsData.allNewClassStudents.map(s => s.newClassName).filter(Boolean)).size;
    loadedDocuments.push({
      key: 'classLists',
      kind: 'New class lists',
      title: `${classCount} Year 11 ${classCount === 1 ? 'class' : 'classes'}`,
      fileName: '',
      detail: `${classListsData.matchedCount || 0} matched`
    });
  }

  // Resolve effective activeMode safely against what is actually loaded
  let effectiveMode = activeMode || ANALYSIS_MODES.ALL;
  if (!hasPrimary) {
    effectiveMode = ANALYSIS_MODES.ALL;
  } else if ((effectiveMode === ANALYSIS_MODES.SNAPSHOT_2 || effectiveMode === ANALYSIS_MODES.COMPARISON) && !hasComparison) {
    effectiveMode = ANALYSIS_MODES.ALL;
  } else if (effectiveMode === ANALYSIS_MODES.QLA && !hasQla) {
    effectiveMode = ANALYSIS_MODES.ALL;
  }

  const activeSingleSnapshot = (effectiveMode === ANALYSIS_MODES.SNAPSHOT_2 && hasComparison)
    ? 'snapshot2'
    : 'snapshot1';
  const activeSnapTag = activeSingleSnapshot === 'snapshot2' ? 'Older data (Baseline)' : 'Current data';
  const activeSingleTitle = activeSingleSnapshot === 'snapshot2' ? snap2Title : snap1Title;

  // Core document count across the 3 primary analysis documents: Current data, Older data (Baseline), QLA
  const coreDocumentCount = (hasPrimary ? 1 : 0) + (hasComparison ? 1 : 0) + (hasQla ? 1 : 0);

  let scopeCategory = 'empty';
  let scopeHeadline = 'No snapshot uploaded yet';
  let scopeShortBadge = 'No files';

  if (hasPrimary && hasComparison && hasQla) {
    scopeCategory = 'all-three';
    scopeShortBadge = 'All 3 documents (Baseline vs Current + QLA)';
    scopeHeadline = `All 3 documents active: Baseline (${baselineLabel}) → Current (${currentLabel}) + QLA (${qlaTitle})`;
  } else if (hasPrimary && hasComparison) {
    scopeCategory = 'two-snapshots';
    scopeShortBadge = 'Comparing 2 snapshots (Baseline → Current)';
    scopeHeadline = `Comparing 2 snapshots: Baseline (${baselineLabel}) → Current (${currentLabel})`;
  } else if (hasPrimary && hasQla) {
    scopeCategory = 'snapshot-qla';
    scopeShortBadge = '2 documents (Current data + QLA)';
    scopeHeadline = `Current data + QLA active: ${snap1Title} & ${qlaTitle}`;
  } else if (hasPrimary) {
    scopeCategory = 'single';
    scopeShortBadge = '1 snapshot only (Current data)';
    scopeHeadline = `Single snapshot analysis (Current data): ${snap1Title}`;
  }

  let activeViewLabel = scopeHeadline;
  if (!hasPrimary) {
    activeViewLabel = 'Upload your Current data snapshot above to begin analysis.';
  } else if (effectiveMode === ANALYSIS_MODES.SNAPSHOT_1) {
    activeViewLabel = `Viewing Current data only · ${snap1Title}`;
  } else if (effectiveMode === ANALYSIS_MODES.SNAPSHOT_2) {
    activeViewLabel = `Viewing Older data (Baseline) only · ${snap2Title}`;
  } else if (effectiveMode === ANALYSIS_MODES.COMPARISON) {
    activeViewLabel = `Viewing Snapshot Comparison (Baseline → Current) · ${baselineLabel} → ${currentLabel}`;
  } else if (effectiveMode === ANALYSIS_MODES.QLA) {
    activeViewLabel = `Viewing QLA Analysis · ${qlaTitle} (matched with ${activeSnapTag}: ${activeSingleTitle})`;
  } else {
    activeViewLabel = `Viewing all loaded analyses · ${scopeHeadline}`;
  }

  const cardSourceLabels = {
    overview: `Based on 1 file · ${activeSnapTag}: ${activeSingleTitle}`,
    comparison: hasComparison
      ? `Comparing 2 snapshots · Baseline (${baselineLabel}) → Current (${currentLabel})`
      : 'Requires Current data + Older data (Baseline)',
    distance: `Based on 1 file · ${activeSnapTag}: ${activeSingleTitle}`,
    groups: `Based on 1 file · ${activeSnapTag}: ${activeSingleTitle}`,
    movement: `Current data (${snap1Title}) + Year 11 Class Lists`,
    qla: hasQla
      ? `QLA (${qlaTitle}) + ${activeSnapTag} (${activeSingleTitle})${hasComparison ? ' · 3 documents loaded' : ''}`
      : 'Requires QLA file'
  };

  const loadedDocumentsSummary = loadedDocuments
    .map(doc => `${doc.kind}: ${doc.title}`)
    .join(' · ');

  return {
    hasPrimary,
    hasComparison,
    hasQla,
    hasClassLists,
    coreDocumentCount,
    loadedDocuments,
    loadedDocumentsSummary,
    effectiveMode,
    activeSingleSnapshot,
    activeSnapTag,
    activeSingleTitle,
    snap1Title,
    snap2Title,
    qlaTitle,
    baselineLabel,
    currentLabel,
    scopeCategory,
    scopeShortBadge,
    scopeHeadline,
    activeViewLabel,
    cardSourceLabels
  };
}

/**
 * Determine the ordered list of analysis cards available in the Card Deck
 * for the currently loaded documents and selected analysis mode.
 */
export function getDeckCards({
  hasPrimary = false,
  hasComparison = false,
  hasClassLists = false,
  hasQla = false,
  activeMode = ANALYSIS_MODES.ALL,
  cardSourceLabels = {}
} = {}) {
  if (!hasPrimary) return [];

  const allCards = [
    {
      key: 'overview',
      id: 'section-overview',
      title: 'Overview and class comparison',
      shortTitle: 'Overview',
      category: 'single',
      sourceLabel: cardSourceLabels.overview || 'Single snapshot'
    },
    ...(hasComparison ? [{
      key: 'comparison',
      id: 'section-snapshot-comparison',
      title: 'Snapshot comparison',
      shortTitle: 'Comparison (1 vs 2)',
      category: 'comparison',
      sourceLabel: cardSourceLabels.comparison || 'Comparing 2 snapshots'
    }] : []),
    {
      key: 'distance',
      id: 'section-distance-grade-5',
      title: 'Distance from grade 5',
      shortTitle: 'Distance from 5',
      category: 'single',
      sourceLabel: cardSourceLabels.distance || 'Single snapshot'
    },
    {
      key: 'groups',
      id: 'section-student-groups',
      title: 'Student groups',
      shortTitle: 'Student groups',
      category: 'single',
      sourceLabel: cardSourceLabels.groups || 'Single snapshot'
    },
    ...(hasClassLists ? [{
      key: 'movement',
      id: 'section-movement-balance',
      title: 'Movement and class balance',
      shortTitle: 'Movement & balance',
      category: 'movement',
      sourceLabel: cardSourceLabels.movement || 'Snapshot + Class Lists'
    }] : []),
    ...(hasQla ? [{
      key: 'qla',
      id: 'section-qla-insights',
      title: 'QLA analysis',
      shortTitle: 'QLA Analysis',
      category: 'qla',
      sourceLabel: cardSourceLabels.qla || 'Snapshot + QLA'
    }] : [])
  ];

  if (activeMode === ANALYSIS_MODES.COMPARISON && hasComparison) {
    return allCards.filter(card => card.key === 'comparison');
  }
  if (activeMode === ANALYSIS_MODES.QLA && hasQla) {
    return allCards.filter(card => card.key === 'qla');
  }
  if (activeMode === ANALYSIS_MODES.SNAPSHOT_1) {
    return allCards.filter(card => card.category === 'single' || card.category === 'movement');
  }
  if (activeMode === ANALYSIS_MODES.SNAPSHOT_2 && hasComparison) {
    return allCards.filter(card => card.category === 'single');
  }

  return allCards;
}

/**
 * Sync the user's current deck order against the available card keys.
 */
export function syncDeckOrder(currentOrder = [], availableKeys = []) {
  const validSet = new Set(availableKeys);
  const kept = currentOrder.filter(key => validSet.has(key));
  const keptSet = new Set(kept);
  for (const key of availableKeys) {
    if (!keptSet.has(key)) kept.push(key);
  }
  return kept;
}

/**
 * Charades-style deck cycle: take the front card and send it to the back.
 */
export function rotateDeckNext(order = []) {
  if (order.length <= 1) return [...order];
  return [...order.slice(1), order[0]];
}

/**
 * Reverse cycle: pull the back card to the front.
 */
export function rotateDeckPrev(order = []) {
  if (order.length <= 1) return [...order];
  return [order[order.length - 1], ...order.slice(0, -1)];
}

/**
 * Rotate the deck so a specific card key is at the front (index 0).
 */
export function bringCardToFront(order = [], targetKey) {
  const idx = order.indexOf(targetKey);
  if (idx <= 0) return [...order];
  return [...order.slice(idx), ...order.slice(0, idx)];
}
