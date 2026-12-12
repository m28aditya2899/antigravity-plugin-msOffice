import { describe, expect, it } from 'vitest';
import { extractOfficeActions } from '../services/office/actionParser.js';

describe('extractOfficeActions', () => {
  it('extracts Excel formula write batch and strips raw block', () => {
    const raw = [
      'Saya sudah menghitung kolom A dan B, serta menuliskan rumusnya ke C2.',
      '```office-action',
      JSON.stringify({
        actionType: 'excel_write_batch',
        summary: 'Tulis rumus SUM di C2',
        targetRef: 'Sheet1!C2',
        writes: [
          {
            sheetName: 'Sheet1',
            rangeAddress: 'C2:C2',
            formulas: [['=SUM(A2:B2)']],
          },
        ],
      }),
      '```',
    ].join('\n');

    const { cleanedText, proposals } = extractOfficeActions(raw, 'excel', 'direct');
    expect(cleanedText).toBe(
      'Saya sudah menghitung kolom A dan B, serta menuliskan rumusnya ke C2.',
    );
    expect(proposals).toHaveLength(1);
    expect(proposals[0].actionType).toBe('excel_write_batch');
    expect(proposals[0].targetRef).toBe('Sheet1!C2');
    expect(proposals[0].payload.writes).toHaveLength(1);
  });

  it('extracts Word and PowerPoint actions and ignores malformed JSON safely', () => {
    const raw = [
      '```office-action',
      '{ invalid json',
      '```',
      '```office-action',
      JSON.stringify({
        actionType: 'word_replace_all',
        summary: 'Perbarui isi dokumen',
        content: 'Dokumen baru yang rapi.',
      }),
      '```',
    ].join('\n');

    const { cleanedText, proposals } = extractOfficeActions(raw, 'word', 'track_changes');
    expect(proposals).toHaveLength(1);
    expect(proposals[0].actionType).toBe('word_replace_all');
    expect(proposals[0].applyMode).toBe('track_changes');
    expect(cleanedText).toContain('invalid json');
  });

  it('executes fallback json fences only when they contain valid actionType and preserves normal json', () => {
    const raw = [
      'Berikut contoh datanya:',
      '```json',
      '{"foo": "bar"}',
      '```',
      'Rumus langsung ditulis ke C2.',
      '```json',
      '{"actionType":"excel_write_batch","summary":"Tulis C2","targetRef":"Sheet1!C2","writes":[{"sheetName":"Sheet1","rangeAddress":"C2","formulas":[["=SUM(A2:B3)"]]}]}',
      '```',
    ].join('\n');

    const { cleanedText, proposals } = extractOfficeActions(raw, 'excel', 'direct');
    expect(proposals).toHaveLength(1);
    expect(proposals[0].actionType).toBe('excel_write_batch');
    expect(cleanedText).toContain('"foo": "bar"');
    expect(cleanedText).not.toContain('excel_write_batch');
  });

  it('parses multi-step array Power Tools across Excel and Word', () => {
    const raw = [
      'Sheet Ringkasan, tabel, dan grafik sudah dibuat.',
      '```office-action',
      JSON.stringify([
        {
          actionType: 'excel_manage_sheet',
          summary: 'Tambah sheet Ringkasan',
          operation: 'add',
          sheetName: 'Ringkasan',
        },
        {
          actionType: 'excel_create_table',
          summary: 'Buat tabel Ringkasan',
          sheetName: 'Ringkasan',
          rangeAddress: 'A1:B4',
        },
        {
          actionType: 'excel_create_chart',
          summary: 'Buat grafik kolom',
          sheetName: 'Ringkasan',
          dataRange: 'A1:B4',
          chartType: 'ColumnClustered',
        },
      ]),
      '```',
    ].join('\n');

    const { cleanedText, proposals } = extractOfficeActions(raw, 'excel', 'direct');
    expect(cleanedText).toBe('Sheet Ringkasan, tabel, dan grafik sudah dibuat.');
    expect(proposals.map((p) => p.actionType)).toEqual([
      'excel_manage_sheet',
      'excel_create_table',
      'excel_create_chart',
    ]);
  });

  it('enriches proposals with targetPeerId metadata for cross-file routing', () => {
    const raw = [
      'Analisa sudah dikirim ke Word.',
      '```office-action',
      JSON.stringify({
        actionType: 'word_replace_all',
        targetPeerId: 'peer-word-1',
        summary: 'Tulis laporan analisa',
        html: '<h1>Laporan</h1>',
      }),
      '```',
    ].join('\n');

    const { proposals } = extractOfficeActions(raw, 'excel', 'direct', [
      {
        peerId: 'peer-word-1',
        hostApp: 'word',
        documentTitle: 'Laporan.docx',
        connectedAt: '2026-12-10T00:00:00Z',
        hasCachedSnapshot: true,
      },
    ]);

    expect(proposals).toHaveLength(1);
    expect(proposals[0].targetPeerId).toBe('peer-word-1');
    expect(proposals[0].targetHostApp).toBe('word');
    expect(proposals[0].targetDocumentTitle).toBe('Laporan.docx');
    expect(proposals[0].targetRef).toBe('WORD • Laporan.docx');
  });
});
