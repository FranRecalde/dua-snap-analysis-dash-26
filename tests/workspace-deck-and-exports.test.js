import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import {
  ANALYSIS_MODES,
  buildAnalysisScopeSummary,
  getDeckCards,
  syncDeckOrder,
  rotateDeckNext,
  rotateDeckPrev,
  bringCardToFront
} from '../src/analysisState.js';
import {
  selectedPdfSections,
  setPdfSectionVisibility
} from '../src/pdfExport.js';
import { computeSnapshotComparison } from '../src/snapshotComparison.js';
import { buildPowerPointPresentation } from '../src/pptxExport.js';

function makeStudent(idx, overrides = {}) {
  const names = [
    ['Patel', 'Amira'],
    ['Bennett', 'Callum'],
    ['Kowalski', 'Zofia'],
    ['Okafor', 'Toby'],
    ['Hughes', 'Freya'],
    ['Begum', 'Nadia'],
    ['Davies', 'Owen']
  ];
  const [surname, firstName] = names[idx % names.length];
  const points = overrides.points ?? 5;
  const estimate = overrides.estimate ?? 5;
  return {
    admissionNumber: `ADM-${100 + idx}`,
    surname,
    firstName,
    name: `${surname}, ${firstName}`,
    className: overrides.className || '10H1',
    result: String(points),
    displayResult: String(points),
    points,
    estimate,
    hasResult: true,
    hasEstimate: true,
    progress: Number((points - estimate).toFixed(2)),
    senStatus: overrides.senStatus || 'No SEN',
    disadvantaged: overrides.disadvantaged || 'No',
    gender: idx % 2 === 0 ? 'Female' : 'Male',
    eal: 'No',
    attendance: 95,
    ...overrides
  };
}

function slideText(slide) {
  return (slide._slideObjects || []).flatMap(obj => {
    if (Array.isArray(obj.text)) return obj.text.map(part => part.text || '');
    if (typeof obj.text === 'string') return [obj.text];
    if (Array.isArray(obj.arrTabRows)) {
      return obj.arrTabRows.flat().map(cell => cell?.text ?? '');
    }
    return [];
  }).join(' ');
}

describe('Analysis scope summary & document clarity', () => {
  const snap1 = {
    fileName: 'mocks-spring.csv',
    snapshotName: 'Spring Mocks 2026',
    records: [makeStudent(0), makeStudent(1)]
  };
  const snap2 = {
    fileName: 'mocks-autumn.csv',
    snapshotName: 'Autumn Mocks 2025',
    records: [makeStudent(0, { points: 4 }), makeStudent(1, { points: 4 })]
  };
  const qla = {
    fileName: 'history-qla.xlsx',
    assessmentTitle: 'Y10 History Paper 1',
    papers: [{ sheetName: 'Paper 1H', paper: 'Paper 1', tier: 'Higher', students: [] }]
  };

  it('clearly labels a single snapshot loaded', () => {
    const scope = buildAnalysisScopeSummary({ primarySnapshot: snap1 });
    expect(scope.scopeCategory).toBe('single');
    expect(scope.coreDocumentCount).toBe(1);
    expect(scope.scopeShortBadge).toContain('1 snapshot only');
    expect(scope.cardSourceLabels.overview).toContain('Current data: Spring Mocks 2026');
    expect(scope.loadedDocuments).toHaveLength(1);
  });

  it('clearly labels 2 snapshots and supports switching to Current data, Older data (Baseline), or Comparison', () => {
    const compScope = buildAnalysisScopeSummary({
      primarySnapshot: snap1,
      comparisonSnapshot: snap2,
      activeMode: ANALYSIS_MODES.COMPARISON
    });
    expect(compScope.scopeCategory).toBe('two-snapshots');
    expect(compScope.coreDocumentCount).toBe(2);
    expect(compScope.baselineLabel).toBe('Autumn Mocks 2025');
    expect(compScope.currentLabel).toBe('Spring Mocks 2026');
    expect(compScope.activeViewLabel).toContain('Snapshot Comparison');
    expect(compScope.activeViewLabel).toContain('Autumn Mocks 2025 → Spring Mocks 2026');

    const snap2Scope = buildAnalysisScopeSummary({
      primarySnapshot: snap1,
      comparisonSnapshot: snap2,
      activeMode: ANALYSIS_MODES.SNAPSHOT_2
    });
    expect(snap2Scope.activeSingleSnapshot).toBe('snapshot2');
    expect(snap2Scope.activeSingleTitle).toBe('Autumn Mocks 2025');
    expect(snap2Scope.activeViewLabel).toContain('Older data (Baseline) only');
    expect(snap2Scope.cardSourceLabels.overview).toContain('Older data (Baseline): Autumn Mocks 2025');
  });

  it('clearly labels Snapshot + QLA (2 documents) and all 3 documents (2 snapshots + QLA)', () => {
    const twoDoc = buildAnalysisScopeSummary({
      primarySnapshot: snap1,
      qlaData: qla,
      activeMode: ANALYSIS_MODES.QLA
    });
    expect(twoDoc.scopeCategory).toBe('snapshot-qla');
    expect(twoDoc.coreDocumentCount).toBe(2);
    expect(twoDoc.activeViewLabel).toContain('QLA Analysis');
    expect(twoDoc.activeViewLabel).toContain('Y10 History Paper 1');

    const threeDoc = buildAnalysisScopeSummary({
      primarySnapshot: snap1,
      comparisonSnapshot: snap2,
      qlaData: qla,
      activeMode: ANALYSIS_MODES.ALL
    });
    expect(threeDoc.scopeCategory).toBe('all-three');
    expect(threeDoc.coreDocumentCount).toBe(3);
    expect(threeDoc.scopeShortBadge).toContain('All 3 documents');
    expect(threeDoc.loadedDocumentsSummary).toContain('Current data: Spring Mocks 2026');
    expect(threeDoc.loadedDocumentsSummary).toContain('Older data (Baseline): Autumn Mocks 2025');
    expect(threeDoc.loadedDocumentsSummary).toContain('QLA: Y10 History Paper 1');
  });
});

describe('Charades Card Deck ordering & cycling', () => {
  it('returns the appropriate cards for each analysis mode', () => {
    const all = getDeckCards({ hasPrimary: true, hasComparison: true, hasQla: true, activeMode: ANALYSIS_MODES.ALL });
    expect(all.map(c => c.key)).toEqual(['overview', 'comparison', 'distance', 'groups', 'qla']);

    const compOnly = getDeckCards({ hasPrimary: true, hasComparison: true, hasQla: true, activeMode: ANALYSIS_MODES.COMPARISON });
    expect(compOnly.map(c => c.key)).toEqual(['comparison']);

    const qlaOnly = getDeckCards({ hasPrimary: true, hasComparison: true, hasQla: true, activeMode: ANALYSIS_MODES.QLA });
    expect(qlaOnly.map(c => c.key)).toEqual(['qla']);

    const snap2Only = getDeckCards({ hasPrimary: true, hasComparison: true, hasClassLists: true, activeMode: ANALYSIS_MODES.SNAPSHOT_2 });
    expect(snap2Only.map(c => c.key)).toEqual(['overview', 'distance', 'groups']);
  });

  it('cycles front card to back (next), back card to front (prev), and brings target card to front', () => {
    const start = ['overview', 'comparison', 'distance', 'groups', 'qla'];
    const afterNext = rotateDeckNext(start);
    expect(afterNext).toEqual(['comparison', 'distance', 'groups', 'qla', 'overview']);

    const afterPrev = rotateDeckPrev(afterNext);
    expect(afterPrev).toEqual(start);

    const jumped = bringCardToFront(start, 'qla');
    expect(jumped[0]).toBe('qla');
    expect(jumped).toEqual(['qla', 'overview', 'comparison', 'distance', 'groups']);

    const synced = syncDeckOrder(['comparison', 'overview', 'qla'], ['overview', 'distance', 'groups', 'qla']);
    expect(synced).toEqual(['overview', 'qla', 'distance', 'groups']);
  });
});

describe('PDF and PowerPoint exports reflect Snapshot Comparison and scope labelling', () => {
  it('includes Snapshot comparison in selectedPdfSections only when hasComparison is true', () => {
    const opts = { overview: true, comparison: true, distance: true, groups: true };
    const withoutComp = selectedPdfSections(opts, false, false, false);
    expect(withoutComp.map(s => s.key)).not.toContain('comparison');

    const withComp = selectedPdfSections(opts, false, false, true);
    expect(withComp.map(s => s.key)).toContain('comparison');

    const hiddenMap = new Map();
    const fakeDoc = {
      getElementById: id => ({
        classList: {
          toggle: (cls, force) => hiddenMap.set(`${id}:${cls}`, force),
          remove: cls => hiddenMap.delete(`${id}:${cls}`)
        }
      })
    };
    const res = setPdfSectionVisibility(fakeDoc, opts, false, false, true);
    expect(res.selected.map(s => s.key)).toContain('comparison');
    expect(hiddenMap.get('section-snapshot-comparison:pdf-export-hidden')).toBe(false);
    res.restore();
  });

  it('generates PowerPoint Snapshot Comparison slides, labels analysis scope on Slide 1, redacts names, and respects footer bounds', async () => {
    const baselineRecords = Array.from({ length: 6 }, (_, i) => makeStudent(i, { points: 4, className: '10H1' }));
    const currentRecords = Array.from({ length: 6 }, (_, i) => makeStudent(i, { points: i < 4 ? 6 : 4, className: '10H1' }));

    const comparisonData = computeSnapshotComparison(
      { label: 'Autumn Mocks 2025', fileName: 'autumn.csv', records: baselineRecords },
      { label: 'Spring Mocks 2026', fileName: 'spring.csv', records: currentRecords }
    );

    const pres = buildPowerPointPresentation({
      filteredRecords: currentRecords,
      allRecords: currentRecords,
      comparisonData,
      analysisScopeLabel: 'Comparing 2 snapshots · Autumn Mocks 2025 → Spring Mocks 2026',
      loadedDocumentsSummary: 'Current data: Spring Mocks 2026 · Older data (Baseline): Autumn Mocks 2025',
      snapshotName: 'Spring Mocks 2026',
      ukDateToday: '23 September 2026',
      options: {
        headlines: true,
        overview: true,
        comparison: true,
        suggested: false,
        distance: false,
        groups: false,
        hideNames: true
      }
    });

    const slides = pres._slides || [];
    expect(slides.length).toBeGreaterThanOrEqual(4);

    // Slide 1 clearly states scope and loaded documents
    const firstSlideText = slideText(slides[0]);
    expect(firstSlideText).toContain('Comparing 2 snapshots');
    expect(firstSlideText).toContain('Autumn Mocks 2025');
    expect(firstSlideText).toContain('Spring Mocks 2026');

    // Comparison slides generated
    const allSlideTexts = slides.map(slideText);
    expect(allSlideTexts.some(t => t.includes('Snapshot comparison: summary'))).toBe(true);
    expect(allSlideTexts.some(t => t.includes('Snapshot comparison: class progress'))).toBe(true);
    expect(allSlideTexts.some(t => t.includes('Snapshot comparison: student groups progress'))).toBe(true);

    // No raw student full names leaked when hideNames is true
    for (const text of allSlideTexts) {
      expect(text).not.toContain('Patel, Amira');
      expect(text).not.toContain('Bennett, Callum');
    }

    // All tables stay safely above confidential footer (y + h <= 6.9 inches in 4:3 layout)
    const toInches = v => (v > 100 ? v / 914400 : v);
    for (const slide of slides) {
      for (const obj of slide._slideObjects || []) {
        if (obj._type === 'table' && obj.options) {
          const bottomInches = toInches(obj.options.y || 0) + toInches(obj.options.h || 0);
          expect(bottomInches).toBeLessThanOrEqual(6.9);
        }
      }
    }

    const buffer = await pres.write({ outputType: 'nodebuffer' });
    expect(buffer.length).toBeGreaterThan(1000);
  });
});

describe('Template and CSS workspace clarity, green upload shading, and Card Deck hooks', () => {
  const html = fs.readFileSync(path.resolve('src/template.html'), 'utf8');
  const css = fs.readFileSync(path.resolve('src/styles.css'), 'utf8');

  it('places the Analysis Mode Bar directly above Data Diagnostics and provides Redo controls', () => {
    const modeBarIndex = html.indexOf('id="analysis-mode-bar"');
    const diagnosticsIndex = html.indexOf('id="diagnostics-panel"');
    expect(modeBarIndex).toBeGreaterThan(-1);
    expect(diagnosticsIndex).toBeGreaterThan(modeBarIndex);

    expect(html).toContain('id="btn-redo-all"');
    expect(html).toContain('id="btn-redo-all-header"');
    expect(html).toContain('id="btn-redo-from-primary"');
    expect(html).toContain('id="btn-redo-toolbar"');
    expect(html).toContain('id="header-loaded-files-strip"');
  });

  it('includes Card Deck stage, charades animation keyframes, green upload shading, and export comparison toggles', () => {
    expect(html).toContain('id="deck-controls-bar"');
    expect(html).toContain('id="dashboard-deck-stage"');
    expect(html).toContain('id="deck-peek-next"');
    expect(html).toContain('id="pdf-comparison-option"');
    expect(html).toContain('id="pptx-comparison-option"');
    expect(html).toContain('id="print-cover-scope"');
    expect(html).toContain('id="print-cover-documents"');

    expect(css).toContain('.dropzone-container.upload-card-loaded');
    expect(css).toContain('@keyframes cardSendToBack');
    expect(css).toContain('@keyframes cardPullFromBack');
    expect(css).toContain('@media (prefers-reduced-motion: reduce)');
  });
});
