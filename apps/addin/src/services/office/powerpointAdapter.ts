import type {
  ContextScope,
  OfficeContextSnapshot,
  PendingEditProposal,
  PowerPointSlideEdit,
} from '@antigravity-office/shared';
import { estimateTokens } from '@antigravity-office/shared';
import type { OfficeAdapter } from './index.js';

interface SlideSnapshot {
  slideIndex: number;
  texts: string[];
}

export class PowerPointOfficeAdapter implements OfficeAdapter {
  readonly hostApp = 'powerpoint' as const;
  private lastSnapshot: SlideSnapshot[] = [];

  async getSelectionLabel(): Promise<string | null> {
    try {
      return await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load('items/id');
        await context.sync();
        return `${slides.items.length} slide aktif`;
      });
    } catch {
      return 'Deck aktif';
    }
  }

  async readContext(scope: ContextScope): Promise<OfficeContextSnapshot> {
    return PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      await context.sync();

      const slideInfos: Array<{ index: number; id: string; texts: string[] }> = [];
      for (let i = 0; i < slides.items.length; i += 1) {
        const slide = slides.items[i];
        slide.shapes.load('items/id');
        await context.sync();

        const texts: string[] = [];
        for (const shape of slide.shapes.items) {
          const shapeAny = shape as unknown as {
            textFrame?: {
              hasText?: boolean;
              textRange?: { text?: string; load: (p: string) => void };
              load: (p: string) => void;
            };
          };
          if (shapeAny.textFrame) {
            try {
              shapeAny.textFrame.load('hasText');
              await context.sync();
              if (shapeAny.textFrame.hasText && shapeAny.textFrame.textRange) {
                shapeAny.textFrame.textRange.load('text');
                await context.sync();
                if (shapeAny.textFrame.textRange.text) {
                  texts.push(shapeAny.textFrame.textRange.text);
                }
              }
            } catch {
              // ignore non-text shapes
            }
          }
        }
        slideInfos.push({ index: i + 1, id: slide.id, texts });
      }

      const content = JSON.stringify(
        {
          scope,
          slideCount: slideInfos.length,
          slides: slideInfos,
        },
        null,
        2,
      );

      return {
        hostApp: 'powerpoint',
        scope: scope === 'selection' ? 'selection' : 'deck',
        addressOrSectionRef: `Presentasi (${slideInfos.length} slide)`,
        content,
        tokenEstimate: estimateTokens(content),
      };
    });
  }

  async captureSnapshot(): Promise<unknown> {
    const ctx = await this.readContext('deck');
    const parsed = JSON.parse(ctx.content) as {
      slides: Array<{ index: number; texts: string[] }>;
    };
    this.lastSnapshot = parsed.slides.map((s) => ({
      slideIndex: s.index,
      texts: s.texts,
    }));
    return this.lastSnapshot;
  }

  async rollback(): Promise<boolean> {
    if (this.lastSnapshot.length === 0) {
      return false;
    }
    const snapshot = this.lastSnapshot;
    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      await context.sync();
      for (const entry of snapshot) {
        const slide = slides.items[entry.slideIndex - 1];
        if (!slide) {
          continue;
        }
        await writeTextsToSlide(context, slide, entry.texts[0] ?? '', entry.texts.slice(1));
      }
      await context.sync();
    });
    return true;
  }

  async applyProposal(proposal: PendingEditProposal): Promise<void> {
    await this.captureSnapshot();

    const edits = Array.isArray(proposal.payload.slides)
      ? (proposal.payload.slides as PowerPointSlideEdit[])
      : [];

    await PowerPoint.run(async (context) => {
      const slides = context.presentation.slides;
      slides.load('items/id');
      await context.sync();

      if (proposal.actionType === 'ppt_create_slide') {
        const itemsToCreate = edits.length > 0 ? edits : [{ slideIndex: slides.items.length + 1 }];
        for (const item of itemsToCreate) {
          slides.add();
          await context.sync();
          slides.load('items/id');
          await context.sync();
          const newSlide = slides.items[slides.items.length - 1];
          if (newSlide) {
            await applyFullSlideEdit(context, newSlide, item);
          }
        }
        return;
      }

      if (proposal.actionType === 'ppt_delete_slide') {
        const targetIdx = Number(proposal.payload.slideIndex ?? edits[0]?.slideIndex ?? 1) - 1;
        const target = slides.items[targetIdx];
        if (target) {
          target.delete();
          await context.sync();
        }
        return;
      }

      if (proposal.actionType === 'ppt_add_shapes') {
        const targetIdx = Number(proposal.payload.slideIndex ?? 1) - 1;
        const slide = slides.items[targetIdx];
        if (slide) {
          await applyFullSlideEdit(context, slide, {
            slideIndex: targetIdx + 1,
            shapes: Array.isArray(proposal.payload.shapes)
              ? (proposal.payload.shapes as PowerPointSlideEdit['shapes'])
              : undefined,
            table: proposal.payload.table as PowerPointSlideEdit['table'],
          });
        }
        await context.sync();
        return;
      }

      if (proposal.actionType === 'ppt_update_notes') {
        const targetIdx = Number(proposal.payload.slideIndex ?? 1) - 1;
        const slide = slides.items[targetIdx] as unknown as {
          notesSlide?: { textFrame?: { textRange?: { text: string } } };
        };
        if (slide?.notesSlide?.textFrame?.textRange) {
          slide.notesSlide.textFrame.textRange.text = String(proposal.payload.notes ?? '');
          await context.sync();
        }
        return;
      }

      for (const edit of edits) {
        const slide = slides.items[edit.slideIndex - 1];
        if (!slide) {
          continue;
        }
        await applyFullSlideEdit(context, slide, edit);
      }
      await context.sync();
    });
  }
}

async function applyFullSlideEdit(
  context: PowerPoint.RequestContext,
  slide: PowerPoint.Slide,
  edit: PowerPointSlideEdit,
): Promise<void> {
  if (edit.title !== undefined || edit.bodyParagraphs !== undefined) {
    await writeTextsToSlide(
      context,
      slide,
      edit.title ?? '',
      edit.bodyParagraphs ?? [],
      edit,
    );
  }

  if (Array.isArray(edit.shapes)) {
    const shapesAny = slide.shapes as unknown as {
      addGeometricShape?: (type: string, opts?: Record<string, unknown>) => PowerPoint.Shape;
      addTextBox: (text: string, opts?: Record<string, unknown>) => PowerPoint.Shape;
    };
    for (const sp of edit.shapes) {
      let shape: PowerPoint.Shape;
      if (sp.type !== 'textbox' && shapesAny.addGeometricShape) {
        const geomType = sp.type === 'roundRectangle' ? 'RoundRectangle' : 'Rectangle';
        shape = shapesAny.addGeometricShape(geomType, {
          left: sp.left,
          top: sp.top,
          width: sp.width,
          height: sp.height,
        });
      } else {
        shape = slide.shapes.addTextBox(sp.text ?? '', {
          left: sp.left,
          top: sp.top,
          width: sp.width,
          height: sp.height,
        });
      }

      const shapeAny = shape as unknown as {
        fill?: { setSolidColor?: (c: string) => void };
        textFrame?: {
          textRange?: {
            text: string;
            font?: { color?: string; size?: number; bold?: boolean };
          };
        };
      };
      if (sp.text && shapeAny.textFrame?.textRange) {
        shapeAny.textFrame.textRange.text = sp.text;
      }
      if (sp.fillColor && shapeAny.fill?.setSolidColor) {
        try {
          shapeAny.fill.setSolidColor(sp.fillColor);
        } catch {
          // ignore on older runtime
        }
      }
      if (shapeAny.textFrame?.textRange?.font) {
        if (sp.fontColor) shapeAny.textFrame.textRange.font.color = sp.fontColor;
        if (sp.fontSize) shapeAny.textFrame.textRange.font.size = sp.fontSize;
        if (sp.bold !== undefined) shapeAny.textFrame.textRange.font.bold = sp.bold;
      }
    }
  }

  if (edit.table && Array.isArray(edit.table.rows) && edit.table.rows.length > 0) {
    const rows = edit.table.rows;
    const colCount = Math.max(...rows.map((r) => r.length), 1);
    const shapesAny = slide.shapes as unknown as {
      addTable?: (
        rowCount: number,
        columnCount: number,
        options?: {
          values?: string[][];
          left?: number;
          top?: number;
          width?: number;
          height?: number;
        },
      ) => PowerPoint.Shape;
    };
    if (shapesAny.addTable) {
      const normalized = rows.map((r) => {
        const arr = [...r];
        while (arr.length < colCount) arr.push('');
        return arr;
      });
      shapesAny.addTable(normalized.length, colCount, {
        values: normalized,
        left: edit.table.left ?? 48,
        top: edit.table.top ?? 120,
        width: edit.table.width ?? 620,
        height: edit.table.height ?? Math.min(320, normalized.length * 36),
      });
    } else {
      const fallback = rows.map((r) => r.join('  |  ')).join('\n');
      slide.shapes.addTextBox(fallback, {
        left: edit.table.left ?? 48,
        top: edit.table.top ?? 120,
        width: edit.table.width ?? 620,
        height: edit.table.height ?? 240,
      });
    }
  }
}

async function writeTextsToSlide(
  context: PowerPoint.RequestContext,
  slide: PowerPoint.Slide,
  title: string,
  bodyParagraphs: string[],
  style?: PowerPointSlideEdit,
): Promise<void> {
  slide.shapes.load('items/id');
  await context.sync();

  const textShapes: Array<{
    textFrame: {
      textRange: { text: string; font?: { color?: string; size?: number } };
    };
  }> = [];

  for (const shape of slide.shapes.items) {
    const shapeAny = shape as unknown as {
      textFrame?: {
        hasText?: boolean;
        textRange?: { text: string; font?: { color?: string; size?: number } };
        load: (p: string) => void;
      };
    };
    if (shapeAny.textFrame?.textRange) {
      textShapes.push({ textFrame: { textRange: shapeAny.textFrame.textRange } });
    }
  }

  if (textShapes.length === 0) {
    const added = slide.shapes.addTextBox(
      [title, ...bodyParagraphs].filter(Boolean).join('\n'),
    );
    added.left = 48;
    added.top = 48;
    added.width = 620;
    added.height = 360;
    return;
  }

  if (title && textShapes[0]) {
    textShapes[0].textFrame.textRange.text = title;
    if (textShapes[0].textFrame.textRange.font) {
      if (style?.titleColor) textShapes[0].textFrame.textRange.font.color = style.titleColor;
      if (style?.titleFontSize) textShapes[0].textFrame.textRange.font.size = style.titleFontSize;
    }
  }
  const bodyShape = bodyParagraphs.length > 0 ? textShapes[1] ?? (!title ? textShapes[0] : undefined) : undefined;
  if (bodyShape) {
    bodyShape.textFrame.textRange.text = bodyParagraphs.join('\n');
    if (bodyShape.textFrame.textRange.font) {
      if (style?.bodyColor) bodyShape.textFrame.textRange.font.color = style.bodyColor;
      if (style?.bodyFontSize) bodyShape.textFrame.textRange.font.size = style.bodyFontSize;
    }
  }
}
