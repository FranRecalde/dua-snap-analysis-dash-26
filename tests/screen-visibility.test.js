import { describe, it, expect } from 'vitest';
import fs from 'fs';
import path from 'path';

describe('Screen Visibility and Contrast Fixes Across App', () => {
  const stylesCss = fs.readFileSync(path.resolve(__dirname, '../src/styles.css'), 'utf-8');
  const templateHtml = fs.readFileSync(path.resolve(__dirname, '../src/template.html'), 'utf-8');
  const appJs = fs.readFileSync(path.resolve(__dirname, '../src/app.js'), 'utf-8');

  it('ensures .highlight-highest-gap uses accessible rgba background and dark mode variant instead of hardcoded solid light pink', () => {
    // Should not have the old unreadable solid #fff1f2 !important
    expect(stylesCss).not.toContain('background-color: #fff1f2 !important;');
    // Should contain accessible semi-transparent tint
    expect(stylesCss).toContain('.highlight-highest-gap');
    expect(stylesCss).toMatch(/\.highlight-highest-gap\s*\{[^}]*background-color:\s*rgba\(239,\s*68,\s*68,\s*0\.08\)\s*!important/);
    // Should contain dark mode override for high contrast in dark mode
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.highlight-highest-gap\s*\{[^}]*background-color:\s*rgba\(248,\s*113,\s*113,\s*0\.18\)\s*!important/);
  });

  it('ensures .highest-gap-badge and .small-group-badge have complete light and dark mode styles', () => {
    expect(stylesCss).toContain('.highest-gap-badge');
    expect(stylesCss).toContain('.small-group-badge');
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.highest-gap-badge\s*\{/);
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.small-group-badge/);
  });

  it('ensures distance bands have dark mode variants for readability', () => {
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.band-three-plus-away\s*\{/);
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.band-two-away\s*\{/);
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.band-one-away\s*\{/);
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.band-at-above-5\s*\{/);
  });

  it('ensures gap badges and QLA alert elements support dark mode and improved contrast', () => {
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.badge-gap-high/);
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.qla-heatmap-flagged/);
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.qla-flag-item\.danger/);
    expect(stylesCss).toMatch(/@media\s*\(prefers-color-scheme:\s*dark\)[^}]*\{[\s\S]*?\.qla-gap-neg/);
  });

  it('replaces hardcoded inline alert backgrounds in template.html and app.js with CSS classes', () => {
    // template.html should not have hardcoded inline background: #fef2f2 for export errors
    expect(templateHtml).not.toContain('background: #fef2f2');
    expect(templateHtml).toContain('class="export-modal-error"');

    // app.js should not have hardcoded inline background: #fee2e2 for missed papers
    expect(appJs).not.toContain('background: #fee2e2');
    expect(appJs).toContain('class="qla-missed-paper-tag"');
  });
});
