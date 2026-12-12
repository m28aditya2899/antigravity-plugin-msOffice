import { describe, expect, it } from 'vitest';
import { extractFileNameFromUrl } from '../services/office/index.js';
import { BrowserMockAdapter } from '../services/office/mockAdapter.js';

describe('Office host mock adapters (Word, Excel, PowerPoint)', () => {
  it('supports Word full-document edit, Track Changes log, and rollback', async () => {
    const word = new BrowserMockAdapter('word');
    const initial = await word.readContext('full_document');
    expect(initial.content).toContain('Laporan Kinerja');

    await word.applyProposal(
      {
        proposalId: 'p1',
        hostApp: 'word',
        applyMode: 'track_changes',
        actionType: 'word_replace_all',
        summary: 'Revisi seluruh laporan',
        targetRef: 'Seluruh Dokumen',
        diffPreview: 'Laporan Revisi Final',
        payload: { content: 'Laporan Revisi Final' },
        status: 'pending',
      },
      'track_changes',
    );

    const updated = await word.readContext('full_document');
    expect(updated.content).toBe('Laporan Revisi Final');
    expect(word.getMockState().wordTrackChangesLog).toHaveLength(1);

    const rolledBack = await word.rollback();
    expect(rolledBack).toBe(true);
    expect((await word.readContext('full_document')).content).toContain('Laporan Kinerja');
  });

  it('supports Excel batch write, sheet creation, and rollback', async () => {
    const excel = new BrowserMockAdapter('excel');
    await excel.applyProposal({
      proposalId: 'e1',
      hostApp: 'excel',
      applyMode: 'direct',
      actionType: 'excel_manage_sheet',
      summary: 'Tambah sheet RingkasanEksekutif',
      targetRef: 'RingkasanEksekutif',
      diffPreview: '',
      payload: { operation: 'add', sheetName: 'RingkasanEksekutif' },
      status: 'pending',
    });

    expect(excel.getMockState().excelSheets.RingkasanEksekutif).toBeDefined();

    await excel.applyProposal({
      proposalId: 'e2',
      hostApp: 'excel',
      applyMode: 'direct',
      actionType: 'excel_write_batch',
      summary: 'Tulis ringkasan',
      targetRef: 'RingkasanEksekutif!A1:B2',
      diffPreview: '',
      payload: {
        writes: [
          {
            sheetName: 'RingkasanEksekutif',
            rangeAddress: 'A1:B2',
            values: [
              ['Metrik', 'Nilai'],
              ['Total', '=SUM(Ringkasan!B2:B4)'],
            ],
          },
        ],
      },
      status: 'pending',
    });

    expect(excel.getMockState().excelSheets.RingkasanEksekutif[1][1]).toBe('=SUM(Ringkasan!B2:B4)');
    await excel.rollback();
    expect(excel.getMockState().excelSheets.RingkasanEksekutif).toEqual([['Header']]);
  });

  it('supports PowerPoint slide creation and speaker notes update', async () => {
    const ppt = new BrowserMockAdapter('powerpoint');
    const before = await ppt.readContext('deck');
    expect(before.addressOrSectionRef).toContain('2 slide');

    await ppt.applyProposal({
      proposalId: 'ppt1',
      hostApp: 'powerpoint',
      applyMode: 'direct',
      actionType: 'ppt_create_slide',
      summary: 'Tambah slide kesimpulan',
      targetRef: 'Deck',
      diffPreview: '',
      payload: {
        slides: [{ slideIndex: 3, title: 'Kesimpulan', bodyParagraphs: ['Siap diluncurkan'] }],
      },
      status: 'pending',
    });

    expect(ppt.getMockState().pptSlides).toHaveLength(3);
    await ppt.applyProposal({
      proposalId: 'ppt2',
      hostApp: 'powerpoint',
      applyMode: 'direct',
      actionType: 'ppt_update_notes',
      summary: 'Update notes slide 3',
      targetRef: 'Slide 3',
      diffPreview: '',
      payload: { slideIndex: 3, notes: 'Tekankan ROI bagi tim.' },
      status: 'pending',
    });
    expect(ppt.getMockState().pptSlides[2].notes).toBe('Tekankan ROI bagi tim.');
  });

  it('supports Word find-replace, table insert, and Excel sheet copy', async () => {
    const word = new BrowserMockAdapter('word');
    await word.applyProposal({
      proposalId: 'w-fr',
      hostApp: 'word',
      applyMode: 'direct',
      actionType: 'word_find_replace',
      summary: 'Ganti Kuartal IV',
      targetRef: 'Dokumen',
      diffPreview: '',
      payload: { replacements: [{ find: 'Kuartal IV', replace: 'Tahun 2026' }] },
      status: 'pending',
    });
    expect((await word.readContext('full_document')).content).toContain('Tahun 2026');

    await word.applyProposal({
      proposalId: 'w-tbl',
      hostApp: 'word',
      applyMode: 'direct',
      actionType: 'word_insert_table',
      summary: 'Sisipkan tabel ringkasan',
      targetRef: 'Dokumen',
      diffPreview: '',
      payload: { rows: [['Item', 'Total'], ['Penjualan', '150M']] },
      status: 'pending',
    });
    expect((await word.readContext('full_document')).content).toContain('Penjualan | 150M');

    const excel = new BrowserMockAdapter('excel');
    await excel.applyProposal({
      proposalId: 'ex-copy',
      hostApp: 'excel',
      applyMode: 'direct',
      actionType: 'excel_manage_sheet',
      summary: 'Duplikat sheet Ringkasan',
      targetRef: 'Ringkasan',
      diffPreview: '',
      payload: { operation: 'copy', sheetName: 'Ringkasan', newName: 'Ringkasan_Backup' },
      status: 'pending',
    });
    expect(excel.getMockState().excelSheets.Ringkasan_Backup).toBeDefined();
  });

  it('extracts decoded filenames from Windows paths and OneDrive/SharePoint URLs', () => {
    expect(extractFileNameFromUrl('C:\\Users\\LENOVO\\Documents\\Laporan%20Q4.docx')).toBe(
      'Laporan Q4.docx',
    );
    expect(
      extractFileNameFromUrl('https://contoso.sharepoint.com/sites/docs/Penjualan_2026.xlsx?web=1'),
    ).toBe('Penjualan_2026.xlsx');
    expect(extractFileNameFromUrl('')).toBeNull();
  });
});
