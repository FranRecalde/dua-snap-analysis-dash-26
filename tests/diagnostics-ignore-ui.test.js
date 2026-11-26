import { describe, it, expect } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';

describe('Diagnostics and PowerPoint Customisation UI Structure', () => {
  const templatePath = path.resolve(__dirname, '../src/template.html');
  const templateHtml = fs.readFileSync(templatePath, 'utf8');

  it('contains the Hide Diagnostics toggle button in the diagnostics header', () => {
    expect(templateHtml).toContain('id="btn-toggle-diagnostics"');
    expect(templateHtml).toContain('Hide diagnostics');
  });

  it('contains the full menu of PowerPoint slide selection checkboxes', () => {
    const requiredCheckboxIds = [
      'pptx-opt-headlines',
      'pptx-opt-overview',
      'pptx-opt-suggested',
      'pptx-opt-distance',
      'pptx-opt-groups',
      'pptx-opt-movement',
      'pptx-opt-qlaTop',
      'pptx-opt-qlaPapers',
      'pptx-opt-qlaQuestions',
      'pptx-opt-qlaClasses',
      'pptx-opt-qlaStudents'
    ];

    for (const id of requiredCheckboxIds) {
      expect(templateHtml).toContain(`id="${id}"`);
    }
  });

  it('contains Select all and Select none buttons for PowerPoint slides', () => {
    expect(templateHtml).toContain('id="btn-pptx-select-all"');
    expect(templateHtml).toContain('id="btn-pptx-select-none"');
  });
});
