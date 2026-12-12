import type {
  ApplyMode,
  ContextScope,
  ExcelCellBatchWrite,
  HostApp,
  OfficeContextSnapshot,
  PendingEditProposal,
  PowerPointSlideEdit,
} from '@antigravity-office/shared';
import { estimateTokens } from '@antigravity-office/shared';
import type { OfficeAdapter } from './index.js';

export class BrowserMockAdapter implements OfficeAdapter {
  hostApp: HostApp;
  private wordBody =
    'Laporan Kinerja Kuartal IV\n\nPendapatan kuartal ini meningkat 18% dibanding kuartal sebelumnya berkat efisiensi operasional dan ekspansi pelanggan enterprise.';
  private wordComments: string[] = [];
  private wordTrackChangesLog: string[] = [];
  private excelSheets: Record<string, unknown[][]> = {
    Ringkasan: [
      ['Bulan', 'Pendapatan', 'Biaya', 'Laba'],
      ['Oktober', 120000000, 75000000, '=B2-C2'],
      ['November', 135000000, 80000000, '=B3-C3'],
      ['Desember', 150000000, 82000000, '=B4-C4'],
    ],
  };
  private pptSlides: Array<{ index: number; title: string; body: string[]; notes: string }> = [
    {
      index: 1,
      title: 'Strategi Produk 2027',
      body: ['Fokus otomatisasi AI lokal', 'Integrasi Microsoft Office Windows'],
      notes: 'Buka presentasi dengan sorotan efisiensi kerja tanpa API key terpisah.',
    },
    {
      index: 2,
      title: 'Roadmap Peluncuran',
      body: ['Q1: Word, Excel, PowerPoint', 'Q2: Outlook & Custom Skills'],
      notes: 'Jelaskan fase 1 dan fase 2 secara ringkas.',
    },
  ];
  private backupData: unknown = null;

  constructor(hostApp: HostApp = 'word') {
    this.hostApp = hostApp;
  }

  async getSelectionLabel(): Promise<string | null> {
    if (this.hostApp === 'excel') {
      return 'A1:D4 selected';
    }
    if (this.hostApp === 'powerpoint') {
      return 'Slide 1 dipilih';
    }
    return 'Paragraf aktif dipilih';
  }

  getMockState() {
    return {
      wordBody: this.wordBody,
      wordComments: [...this.wordComments],
      wordTrackChangesLog: [...this.wordTrackChangesLog],
      excelSheets: structuredClone(this.excelSheets),
      pptSlides: structuredClone(this.pptSlides),
    };
  }

  async readContext(scope: ContextScope): Promise<OfficeContextSnapshot> {
    if (this.hostApp === 'word') {
      const content =
        scope === 'selection' ? this.wordBody.split('\n\n')[1] ?? this.wordBody : this.wordBody;
      return {
        hostApp: 'word',
        scope,
        documentTitle: 'Simulasi-Dokumen.docx',
        addressOrSectionRef: scope === 'selection' ? 'Seleksi Simulasi' : 'Seluruh Dokumen Simulasi',
        content,
        tokenEstimate: estimateTokens(content),
      };
    }

    if (this.hostApp === 'excel') {
      const content = JSON.stringify(
        scope === 'selection'
          ? { sheetName: 'Ringkasan', address: 'A1:D4', values: this.excelSheets.Ringkasan }
          : { sheets: this.excelSheets },
        null,
        2,
      );
      return {
        hostApp: 'excel',
        scope: scope === 'selection' ? 'selection' : 'workbook',
        documentTitle: 'Simulasi-Keuangan.xlsx',
        addressOrSectionRef:
          scope === 'selection' ? 'Ringkasan!A1:D4' : `Workbook (${Object.keys(this.excelSheets).length} sheet)`,
        content,
        tokenEstimate: estimateTokens(content),
      };
    }

    const content = JSON.stringify({ slides: this.pptSlides }, null, 2);
    return {
      hostApp: 'powerpoint',
      scope: scope === 'selection' ? 'selection' : 'deck',
      documentTitle: 'Simulasi-Deck.pptx',
      addressOrSectionRef: `Presentasi (${this.pptSlides.length} slide)`,
      content,
      tokenEstimate: estimateTokens(content),
    };
  }

  async captureSnapshot(): Promise<unknown> {
    this.backupData = structuredClone({
      wordBody: this.wordBody,
      excelSheets: this.excelSheets,
      pptSlides: this.pptSlides,
    });
    return this.backupData;
  }

  async rollback(): Promise<boolean> {
    if (!this.backupData) {
      return false;
    }
    const snap = this.backupData as {
      wordBody: string;
      excelSheets: Record<string, unknown[][]>;
      pptSlides: Array<{ index: number; title: string; body: string[]; notes: string }>;
    };
    this.wordBody = snap.wordBody;
    this.excelSheets = structuredClone(snap.excelSheets);
    this.pptSlides = structuredClone(snap.pptSlides);
    return true;
  }

  async applyProposal(proposal: PendingEditProposal, modeOverride?: ApplyMode): Promise<void> {
    await this.captureSnapshot();
    const effectiveMode = modeOverride ?? proposal.applyMode;

    if (this.hostApp === 'word') {
      const text = String(proposal.payload.content ?? proposal.payload.html ?? '');
      if (proposal.actionType === 'word_comment') {
        this.wordComments.push(String(proposal.payload.commentText ?? text));
      } else if (proposal.actionType === 'word_find_replace') {
        const pairs = Array.isArray(proposal.payload.replacements)
          ? (proposal.payload.replacements as Array<{ find: string; replace: string }>)
          : [];
        for (const p of pairs) {
          if (p.find) {
            this.wordBody = this.wordBody.split(p.find).join(p.replace ?? '');
          }
        }
      } else if (proposal.actionType === 'word_insert_table') {
        const rows = Array.isArray(proposal.payload.rows)
          ? (proposal.payload.rows as unknown[][])
          : [];
        const tableStr = rows.map((r) => (Array.isArray(r) ? r.join(' | ') : String(r))).join('\n');
        this.wordBody = `${this.wordBody}\n\n${tableStr}`;
      } else if (proposal.actionType === 'word_header_footer') {
        this.wordComments.push(`Header/Footer: ${text}`);
      } else if (proposal.actionType === 'word_insert') {
        this.wordBody = `${this.wordBody}\n\n${text}`;
      } else {
        this.wordBody = text;
      }
      if (effectiveMode === 'track_changes') {
        this.wordTrackChangesLog.push(`TrackChanges: ${proposal.summary}`);
      }
      return;
    }

    if (this.hostApp === 'excel') {
      if (proposal.actionType === 'excel_manage_sheet') {
        const op = String(proposal.payload.operation ?? '');
        const sheetName = String(proposal.payload.sheetName ?? 'SheetBaru');
        if (op === 'add') {
          this.excelSheets[sheetName] = [['Header']];
        } else if (op === 'copy') {
          const newName = String(proposal.payload.newName ?? `${sheetName}_Copy`);
          this.excelSheets[newName] = structuredClone(this.excelSheets[sheetName] ?? [['Header']]);
        } else if (op === 'rename') {
          const newName = String(proposal.payload.newName ?? sheetName);
          if (this.excelSheets[sheetName]) {
            this.excelSheets[newName] = this.excelSheets[sheetName];
            delete this.excelSheets[sheetName];
          }
        } else if (op === 'delete') {
          delete this.excelSheets[sheetName];
        }
        return;
      }

      if (
        proposal.actionType === 'excel_create_table' ||
        proposal.actionType === 'excel_create_chart' ||
        proposal.actionType === 'excel_sort_range' ||
        proposal.actionType === 'excel_conditional_format'
      ) {
        return;
      }

      if (proposal.actionType === 'excel_clear_or_delete') {
        const sheetName = String(
          proposal.payload.sheetName ?? Object.keys(this.excelSheets)[0] ?? 'Ringkasan',
        );
        this.excelSheets[sheetName] = [];
        return;
      }

      const writes = Array.isArray(proposal.payload.writes)
        ? (proposal.payload.writes as ExcelCellBatchWrite[])
        : [];
      for (const write of writes) {
        const target = write.sheetName ?? Object.keys(this.excelSheets)[0] ?? 'Sheet1';
        this.excelSheets[target] = write.values ?? write.formulas ?? this.excelSheets[target] ?? [];
      }
      return;
    }

    const edits = Array.isArray(proposal.payload.slides)
      ? (proposal.payload.slides as PowerPointSlideEdit[])
      : [];

    if (proposal.actionType === 'ppt_create_slide') {
      for (const edit of edits) {
        this.pptSlides.push({
          index: this.pptSlides.length + 1,
          title: edit.title ?? `Slide ${this.pptSlides.length + 1}`,
          body: edit.bodyParagraphs ?? [],
          notes: edit.notes ?? '',
        });
      }
      return;
    }

    if (proposal.actionType === 'ppt_update_notes') {
      const idx = Number(proposal.payload.slideIndex ?? 1) - 1;
      if (this.pptSlides[idx]) {
        this.pptSlides[idx].notes = String(proposal.payload.notes ?? '');
      }
      return;
    }

    for (const edit of edits) {
      const slide = this.pptSlides[edit.slideIndex - 1];
      if (slide) {
        if (edit.title !== undefined) {
          slide.title = edit.title;
        }
        if (edit.bodyParagraphs !== undefined) {
          slide.body = edit.bodyParagraphs;
        }
        if (edit.notes !== undefined) {
          slide.notes = edit.notes;
        }
      }
    }
  }
}
