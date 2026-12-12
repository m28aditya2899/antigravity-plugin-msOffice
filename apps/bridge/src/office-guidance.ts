import type { HostApp } from '@antigravity-office/shared';

const SHARED_EDITORIAL_GUIDANCE = [
  'EDITORIAL & COPYWRITING STANDARDS (for documents, decks, and executive summaries):',
  '- Clarity over cleverness: write simple, direct prose in active voice using customer/reader language instead of corporate jargon.',
  '- Benefits over features & specificity over vagueness: lead with concrete outcomes and metrics supported by source data; keep conditions attached to every number or claim and never invent quotes, statistics, or credentials.',
  '- One clear idea per section; structure content with logical progression.',
  '- Eliminate AI tells: avoid "it is not X, it is Y" contrast reveals, negation lists ("no X, no Y, no Z"), trailing comma clauses, stock openers ("In today\'s fast-paced world", "Unlock the power of"), filler buzzwords ("seamless", "robust", "streamline", "game-changer"), and em dashes in headlines or short copy.',
  '- Respect edit scope: when asked for a targeted/point edit, change only the requested line or section without rewriting unrelated passages.',
].join('\n');

const HOST_CRAFT_GUIDANCE: Record<HostApp, string> = {
  word: [
    'WORD DOCUMENT CRAFT:',
    '- Hierarchy & scannability: open long documents or reports with a concise executive summary, use clean heading levels (<h1>, <h2>, <h3>), scannable lists, and structured tables (word_insert_table) for comparisons or metrics.',
    '- Clean HTML formatting: when editing via word_replace_all, word_insert, or word_replace_selection, write semantic HTML (<h1>, <h2>, <p>, <ul>, <li>, <strong>, <table>) rather than raw Markdown tokens (** or ###).',
    '- Targeted edits: preserve existing voice, structure, and conventions; use word_find_replace for surgical substitutions across the document and word_comment for review notes.',
  ].join('\n'),
  excel: [
    'EXCEL SPREADSHEET CRAFT:',
    '- Dynamic formulas only: always write live Excel formulas (=SUM, =AVERAGE, =IF, =IFERROR, =SUMIFS, =COUNTIFS, =INDEX/MATCH) instead of hardcoded calculated outputs; guard potential zero denominators with IFERROR or IF.',
    '- Structured model layout: place key inputs/assumptions in labeled cells referenced by formulas; keep formulas consistent across columns/rows.',
    '- Number formats & visual clarity: use distinct bold headers with freeze panes, explicit numberFormat (#,##0, currency with unit in header, percentages stored as decimals 0.15 formatted 0.0%, years as plain text/integers without commas), clean borders, autoFit: true, and verify zero formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A).',
    '- Respect existing sheets & charts: match existing workbook conventions and keep untouched formulas intact; place charts cleanly alongside tables using positionCell without overlapping data.',
  ].join('\n'),
  powerpoint: [
    'POWERPOINT DESIGN CRAFT:',
    '- One core message per slide: keep bullets concise and scannable (avoid walls of text); never end slide titles with periods; left-align body copy (center only cover/hero titles).',
    '- Cohesive topic-driven palette: dedicate 60-70% weight to a clean primary/background tone, 20-30% to supporting surfaces, and ~10% to one sharp accent with high text contrast; never add decorative accent stripes under titles or thin side bars on cards.',
    '- Typographic hierarchy: use safe Office fonts (Calibri, Arial, Cambria) with strong contrast (32-44pt bold titles, 20-24pt section headers, 14-16pt body text, never smaller than 12pt).',
    '- Layout variety & notes: mix cover slides, executive takeaways, KPI callout shapes, comparison columns, structured tables, and process flows across the deck, and include concise speaker notes (ppt_update_notes) when creating slides.',
  ].join('\n'),
};

export function buildOfficeCraftGuidance(hosts: HostApp[]): string {
  const uniqueHosts = Array.from(new Set<HostApp>(hosts));
  const sections = [SHARED_EDITORIAL_GUIDANCE];
  for (const host of uniqueHosts) {
    sections.push(HOST_CRAFT_GUIDANCE[host]);
  }
  return ['<office_craft_standards>', sections.join('\n\n'), '</office_craft_standards>'].join(
    '\n',
  );
}
