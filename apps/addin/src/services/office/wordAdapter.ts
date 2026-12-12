import type {
  ApplyMode,
  ContextScope,
  OfficeContextSnapshot,
  PendingEditProposal,
} from '@antigravity-office/shared';
import { estimateTokens } from '@antigravity-office/shared';
import type { OfficeAdapter } from './index.js';

export class WordOfficeAdapter implements OfficeAdapter {
  readonly hostApp = 'word' as const;
  private lastOoxmlSnapshot: string | null = null;

  async getSelectionLabel(): Promise<string | null> {
    try {
      return await Word.run(async (context) => {
        const range = context.document.getSelection();
        range.load('text');
        await context.sync();
        const text = (range.text ?? '').trim();
        if (!text) {
          return null;
        }
        const words = text.split(/\s+/).filter(Boolean).length;
        return `${words} kata dipilih`;
      });
    } catch {
      return null;
    }
  }

  async readContext(_scope: ContextScope): Promise<OfficeContextSnapshot> {
    return Word.run(async (context) => {
      const selection = context.document.getSelection();
      const body = context.document.body;
      const paragraphs = body.paragraphs;
      selection.load('text');
      body.load('text');
      paragraphs.load('items/text,items/style');
      await context.sync();

      const selectedText = (selection.text ?? '').trim();
      const outline = paragraphs.items
        .filter((p) => String(p.style ?? '').toLowerCase().includes('heading'))
        .map((p) => `[${p.style}] ${p.text}`)
        .join('\n');

      const sections: string[] = [];
      if (selectedText) {
        sections.push(`=== SELEKSI AKTIF ===\n${selectedText}`);
      }
      if (outline) {
        sections.push(`=== OUTLINE ===\n${outline}`);
      }
      sections.push(`=== ISI DOKUMEN ===\n${body.text ?? ''}`);

      const combined = sections.join('\n\n');
      return {
        hostApp: 'word',
        scope: 'full_document',
        addressOrSectionRef: `Seluruh Dokumen (${paragraphs.items.length} paragraf)`,
        content: combined,
        tokenEstimate: estimateTokens(combined),
      };
    });
  }

  async captureSnapshot(): Promise<string> {
    return Word.run(async (context) => {
      const body = context.document.body;
      const ooxml = body.getOoxml();
      await context.sync();
      this.lastOoxmlSnapshot = ooxml.value;
      return ooxml.value;
    });
  }

  async rollback(): Promise<boolean> {
    if (!this.lastOoxmlSnapshot) {
      return false;
    }
    const ooxml = this.lastOoxmlSnapshot;
    await Word.run(async (context) => {
      context.document.body.insertOoxml(ooxml, Word.InsertLocation.replace);
      await context.sync();
    });
    return true;
  }

  async applyProposal(proposal: PendingEditProposal, modeOverride?: ApplyMode): Promise<void> {
    const effectiveMode = modeOverride ?? proposal.applyMode;
    await this.captureSnapshot();

    await Word.run(async (context) => {
      const docAny = context.document as unknown as {
        changeTrackingMode?: string;
        load?: (prop: string) => void;
      };
      let prevTrackingMode: string | undefined;
      const supportsTracking =
        Office.context.requirements.isSetSupported('WordApi', '1.5') &&
        'changeTrackingMode' in context.document;

      if (effectiveMode === 'track_changes' && supportsTracking) {
        docAny.load?.('changeTrackingMode');
        await context.sync();
        prevTrackingMode = docAny.changeTrackingMode;
        docAny.changeTrackingMode = 'TrackAll';
      }

      const html = typeof proposal.payload.html === 'string' ? proposal.payload.html : undefined;
      const content = String(proposal.payload.content ?? '');

      if (proposal.actionType === 'word_comment') {
        const range = context.document.getSelection();
        range.insertComment(String(proposal.payload.commentText ?? content));
      } else if (proposal.actionType === 'word_insert_table') {
        const rawRows = Array.isArray(proposal.payload.rows)
          ? (proposal.payload.rows as unknown[][])
          : [];
        if (rawRows.length > 0) {
          const colCount = Math.max(...rawRows.map((r) => (Array.isArray(r) ? r.length : 1)), 1);
          const normalized = rawRows.map((r) => {
            const arr = Array.isArray(r) ? r.map((v) => String(v ?? '')) : [String(r ?? '')];
            while (arr.length < colCount) arr.push('');
            return arr;
          });
          const loc =
            proposal.payload.location === 'start'
              ? Word.InsertLocation.start
              : Word.InsertLocation.end;
          const table = context.document.body.insertTable(
            normalized.length,
            colCount,
            loc,
            normalized,
          );
          table.styleBuiltIn = Word.BuiltInStyleName.gridTable4_Accent1;
        }
      } else if (proposal.actionType === 'word_find_replace') {
        const pairs = Array.isArray(proposal.payload.replacements)
          ? (proposal.payload.replacements as Array<{
              find: string;
              replace: string;
              matchCase?: boolean;
              matchWholeWord?: boolean;
            }>)
          : [];
        for (const pair of pairs) {
          if (!pair.find) continue;
          const results = context.document.body.search(pair.find, {
            matchCase: Boolean(pair.matchCase),
            matchWholeWord: Boolean(pair.matchWholeWord),
          });
          results.load('items');
          await context.sync();
          for (const item of results.items) {
            item.insertText(pair.replace ?? '', Word.InsertLocation.replace);
          }
        }
      } else if (proposal.actionType === 'word_header_footer') {
        const target = proposal.payload.target === 'footer' ? 'footer' : 'header';
        const sections = context.document.sections;
        sections.load('items');
        await context.sync();
        const firstSection = sections.items[0];
        if (firstSection) {
          const hf =
            target === 'footer'
              ? firstSection.getFooter(Word.HeaderFooterType.primary)
              : firstSection.getHeader(Word.HeaderFooterType.primary);
          if (html) {
            hf.insertHtml(html, Word.InsertLocation.replace);
          } else {
            hf.insertText(content, Word.InsertLocation.replace);
          }
        }
      } else if (proposal.actionType === 'word_insert') {
        const range = context.document.getSelection();
        if (html) {
          range.insertHtml(html, Word.InsertLocation.after);
        } else {
          range.insertText(content, Word.InsertLocation.after);
        }
      } else if (proposal.actionType === 'word_replace_all') {
        if (html) {
          context.document.body.insertHtml(html, Word.InsertLocation.replace);
        } else {
          context.document.body.insertText(content, Word.InsertLocation.replace);
        }
      } else {
        const range = context.document.getSelection();
        if (html) {
          range.insertHtml(html, Word.InsertLocation.replace);
        } else {
          range.insertText(content, Word.InsertLocation.replace);
        }
      }

      await context.sync();

      if (effectiveMode === 'track_changes' && supportsTracking && prevTrackingMode !== undefined) {
        docAny.changeTrackingMode = prevTrackingMode;
        await context.sync();
      }
    });
  }
}
