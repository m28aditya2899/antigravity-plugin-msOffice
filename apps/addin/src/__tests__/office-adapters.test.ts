import { afterEach, describe, expect, it } from 'vitest';
import {
  ComWebViewOfficeAdapter,
  isComWebViewHost,
  resolveComDocumentTitle,
  subscribeComSelectionChange,
} from '../services/office/comWebViewAdapter.js';
import { extractFileNameFromUrl, initializeOfficeHost } from '../services/office/index.js';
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

describe('ComWebViewOfficeAdapter (Native Office COM + WebView2)', () => {
  const globalWithWindow = globalThis as { window?: unknown };
  const originalWindow = globalWithWindow.window;

  afterEach(() => {
    if (originalWindow === undefined) {
      delete globalWithWindow.window;
    } else {
      globalWithWindow.window = originalWindow;
    }
  });

  function installMockWebView(
    hostApp: 'word' | 'excel' | 'powerpoint',
    handler: (method: string, params: Record<string, unknown>) => unknown,
  ) {
    const listeners = new Set<(ev: { data: unknown }) => void>();
    const webview = {
      postMessage: (raw: unknown) => {
        const req = JSON.parse(String(raw)) as {
          id: string;
          method: string;
          params?: Record<string, unknown>;
        };
        queueMicrotask(() => {
          try {
            const result = handler(req.method, req.params ?? {});
            const response = { type: 'rpc.response', id: req.id, ok: true, result };
            for (const listener of listeners) {
              listener({ data: response });
            }
          } catch (err) {
            const response = {
              type: 'rpc.response',
              id: req.id,
              ok: false,
              error: err instanceof Error ? err.message : String(err),
            };
            for (const listener of listeners) {
              listener({ data: response });
            }
          }
        });
      },
      addEventListener: (_type: 'message', listener: (ev: { data: unknown }) => void) => {
        listeners.add(listener);
      },
      removeEventListener: (_type: 'message', listener: (ev: { data: unknown }) => void) => {
        listeners.delete(listener);
      },
    };

    globalWithWindow.window = {
      __ANTIGRAVITY_COM_HOST__: { hostApp, isDarkTheme: true, version: '1.0.0' },
      location: { search: `?com=1&host=${hostApp}` },
      chrome: { webview },
    };

    return {
      emitEvent: (event: string) => {
        for (const listener of listeners) {
          listener({ data: JSON.stringify({ type: 'event', event }) });
        }
      },
    };
  }

  it('detects COM host immediately in initializeOfficeHost and round-trips RPC calls', async () => {
    const mock = installMockWebView('excel', (method, params) => {
      if (method === 'office.readContext') {
        return {
          hostApp: 'excel',
          scope: params.scope,
          addressOrSectionRef: 'Sheet1!A1:B2 | Workbook (1 sheet)',
          content: '=== SHEET: Sheet1 ===\nRow 1: A1="Sales"',
          tokenEstimate: 12,
        };
      }
      if (method === 'office.getSelectionLabel') {
        return { hostApp: 'excel', address: 'Sheet1!B2:D5' };
      }
      if (method === 'office.getDocumentTitle') {
        return { hostApp: 'excel', title: 'Laporan_2026.xlsx' };
      }
      if (method === 'office.applyProposal') {
        return { applied: true };
      }
      if (method === 'office.rollback') {
        return true;
      }
      return null;
    });

    expect(isComWebViewHost()).toBe(true);
    const host = await initializeOfficeHost();
    expect(host.isOfficeHost).toBe(true);
    expect(host.hostApp).toBe('excel');
    expect(host.isDarkTheme).toBe(true);
    expect(host.adapter).toBeInstanceOf(ComWebViewOfficeAdapter);

    const snap = await host.adapter.readContext('workbook');
    expect(snap.content).toContain('Sales');
    expect(await host.adapter.getSelectionLabel()).toBe('B2:D5 selected');
    expect(await resolveComDocumentTitle('excel', 'id')).toBe('Laporan_2026.xlsx');

    await host.adapter.applyProposal({
      proposalId: 'p-com-1',
      hostApp: 'excel',
      applyMode: 'direct',
      actionType: 'excel_write_batch',
      summary: 'Update A1',
      targetRef: 'A1',
      diffPreview: '',
      payload: { writes: [{ rangeAddress: 'A1', values: [['Updated']] }] },
      status: 'pending',
    });
    expect(await host.adapter.rollback()).toBe(true);

    let selectionEvents = 0;
    const unsub = subscribeComSelectionChange(() => {
      selectionEvents += 1;
    });
    mock.emitEvent('selectionChanged');
    expect(selectionEvents).toBe(1);
    unsub();
    mock.emitEvent('selectionChanged');
    expect(selectionEvents).toBe(1);
  });
});
