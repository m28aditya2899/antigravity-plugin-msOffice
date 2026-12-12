import { describe, expect, it } from 'vitest';
import { buildOfficeCraftGuidance } from '../office-guidance.js';

describe('buildOfficeCraftGuidance', () => {
  it('builds Office-native guidance for Word with editorial standards and zero em dashes', () => {
    const out = buildOfficeCraftGuidance(['word']);
    expect(out).toContain('<office_craft_standards>');
    expect(out).toContain('EDITORIAL & COPYWRITING STANDARDS');
    expect(out).toContain('WORD DOCUMENT CRAFT');
    expect(out).not.toContain('EXCEL SPREADSHEET CRAFT');
    expect(out).not.toContain('POWERPOINT DESIGN CRAFT');
    expect(out).not.toMatch(/openpyxl|python-docx|pptxgenjs/i);
    expect(out).not.toContain('\u2014');
  });

  it('builds Excel formula and formatting standards without external script references', () => {
    const out = buildOfficeCraftGuidance(['excel']);
    expect(out).toContain('EXCEL SPREADSHEET CRAFT');
    expect(out).toContain('IFERROR');
    expect(out).toContain('numberFormat');
    expect(out).not.toMatch(/openpyxl|recalc\.py|LibreOffice/i);
    expect(out).not.toContain('\u2014');
  });

  it('builds PowerPoint visual design standards cleanly', () => {
    const out = buildOfficeCraftGuidance(['powerpoint']);
    expect(out).toContain('POWERPOINT DESIGN CRAFT');
    expect(out).toContain('ppt_update_notes');
    expect(out).not.toMatch(/pptxgenjs/i);
    expect(out).not.toContain('\u2014');
  });

  it('deduplicates repeated hosts across Cross-Office Hub sessions', () => {
    const out = buildOfficeCraftGuidance(['excel', 'powerpoint', 'excel']);
    expect(out.match(/EXCEL SPREADSHEET CRAFT:/g)).toHaveLength(1);
    expect(out.match(/POWERPOINT DESIGN CRAFT:/g)).toHaveLength(1);
    expect(out).not.toContain('WORD DOCUMENT CRAFT:');
  });
});
