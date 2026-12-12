import type {
  AppLanguage,
  ApplyMode,
  ContextScope,
  HostApp,
  OfficeContextSnapshot,
  PendingEditProposal,
} from '@antigravity-office/shared';
import {
  ComWebViewOfficeAdapter,
  getComHostMeta,
  isComWebViewHost,
  resolveComDocumentTitle,
  subscribeComSelectionChange,
} from './comWebViewAdapter.js';
import { ExcelOfficeAdapter } from './excelAdapter.js';
import { BrowserMockAdapter } from './mockAdapter.js';
import { PowerPointOfficeAdapter } from './powerpointAdapter.js';
import { WordOfficeAdapter } from './wordAdapter.js';

export interface OfficeAdapter {
  readonly hostApp: HostApp;
  readContext(scope: ContextScope): Promise<OfficeContextSnapshot>;
  getSelectionLabel(): Promise<string | null>;
  captureSnapshot(args?: unknown): Promise<unknown>;
  rollback(): Promise<boolean>;
  applyProposal(proposal: PendingEditProposal, modeOverride?: ApplyMode): Promise<void>;
}

const CONVERSATION_SETTING_KEY = 'antigravity_conversation_id';

export async function initializeOfficeHost(): Promise<{
  isOfficeHost: boolean;
  hostApp: HostApp;
  adapter: OfficeAdapter;
  isDarkTheme: boolean;
}> {
  if (isComWebViewHost()) {
    const meta = getComHostMeta();
    return {
      isOfficeHost: true,
      hostApp: meta.hostApp,
      adapter: new ComWebViewOfficeAdapter(meta.hostApp),
      isDarkTheme: meta.isDarkTheme,
    };
  }

  const officeGlobal = (window as unknown as { Office?: typeof Office }).Office;
  if (!officeGlobal?.onReady) {
    return {
      isOfficeHost: false,
      hostApp: 'word',
      adapter: new BrowserMockAdapter('word'),
      isDarkTheme: false,
    };
  }

  return new Promise((resolve) => {
    const timer = window.setTimeout(() => {
      resolve({
        isOfficeHost: false,
        hostApp: 'word',
        adapter: new BrowserMockAdapter('word'),
        isDarkTheme: false,
      });
    }, 1500);

    officeGlobal.onReady((info) => {
      window.clearTimeout(timer);
      const isDark = detectOfficeDarkTheme(officeGlobal);

      if (info?.host === officeGlobal.HostType.Word) {
        resolve({
          isOfficeHost: true,
          hostApp: 'word',
          adapter: new WordOfficeAdapter(),
          isDarkTheme: isDark,
        });
        return;
      }
      if (info?.host === officeGlobal.HostType.Excel) {
        resolve({
          isOfficeHost: true,
          hostApp: 'excel',
          adapter: new ExcelOfficeAdapter(),
          isDarkTheme: isDark,
        });
        return;
      }
      if (info?.host === officeGlobal.HostType.PowerPoint) {
        resolve({
          isOfficeHost: true,
          hostApp: 'powerpoint',
          adapter: new PowerPointOfficeAdapter(),
          isDarkTheme: isDark,
        });
        return;
      }

      resolve({
        isOfficeHost: false,
        hostApp: 'word',
        adapter: new BrowserMockAdapter('word'),
        isDarkTheme: isDark,
      });
    });
  });
}

function detectOfficeDarkTheme(officeGlobal: typeof Office): boolean {
  try {
    const bg = officeGlobal.context?.officeTheme?.bodyBackgroundColor;
    if (!bg) {
      return window.matchMedia?.('(prefers-color-scheme: dark)').matches ?? false;
    }
    const hex = bg.replace('#', '');
    if (hex.length !== 6) {
      return false;
    }
    const r = parseInt(hex.slice(0, 2), 16);
    const g = parseInt(hex.slice(2, 4), 16);
    const b = parseInt(hex.slice(4, 6), 16);
    const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
    return luminance < 0.5;
  } catch {
    return false;
  }
}

export function extractFileNameFromUrl(rawUrl: string | undefined | null): string | null {
  if (typeof rawUrl !== 'string') {
    return null;
  }
  const trimmed = rawUrl.trim();
  if (!trimmed) {
    return null;
  }
  const withoutQuery = trimmed.split('?')[0].split('#')[0].replace(/\\/g, '/');
  const base = withoutQuery.split('/').pop()?.trim();
  if (!base) {
    return null;
  }
  try {
    return decodeURIComponent(base);
  } catch {
    return base;
  }
}

export function getDocumentTitle(hostApp: HostApp, lang: AppLanguage = 'en'): string {
  try {
    const url = (window as unknown as { Office?: typeof Office }).Office?.context?.document?.url;
    const fileName = extractFileNameFromUrl(url);
    if (fileName) {
      return fileName;
    }
  } catch {
    // ignore
  }
  const suffix = lang === 'id' ? 'Belum Disimpan' : 'Unsaved';
  if (hostApp === 'excel') return `Excel (${suffix})`;
  if (hostApp === 'powerpoint') return `PowerPoint (${suffix})`;
  return `Word (${suffix})`;
}

function getFileUrlAsync(): Promise<string | null> {
  return new Promise((resolve) => {
    try {
      const doc = (window as unknown as { Office?: typeof Office }).Office?.context?.document;
      if (!doc?.getFilePropertiesAsync) {
        resolve(null);
        return;
      }
      const timer = window.setTimeout(() => resolve(null), 1800);
      doc.getFilePropertiesAsync((result) => {
        window.clearTimeout(timer);
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          resolve(extractFileNameFromUrl(result.value?.url));
        } else {
          resolve(null);
        }
      });
    } catch {
      resolve(null);
    }
  });
}

function shortenLabel(raw: string, maxLen = 30): string {
  const clean = raw.replace(/\s+/g, ' ').trim();
  if (clean.length <= maxLen) {
    return clean;
  }
  return `${clean.slice(0, maxLen - 1)}…`;
}

export async function resolveDocumentTitle(
  hostApp: HostApp,
  lang: AppLanguage = 'en',
): Promise<string> {
  if (isComWebViewHost()) {
    return resolveComDocumentTitle(hostApp, lang);
  }

  const fromProps = await getFileUrlAsync();
  if (fromProps) {
    return fromProps;
  }

  try {
    const url = (window as unknown as { Office?: typeof Office }).Office?.context?.document?.url;
    const fromUrl = extractFileNameFromUrl(url);
    if (fromUrl) {
      return fromUrl;
    }
  } catch {
    // ignore
  }

  try {
    if (hostApp === 'excel' && typeof Excel !== 'undefined' && Excel.run) {
      const name = await Excel.run(async (context) => {
        const wb = context.workbook;
        const activeSheet = wb.worksheets.getActiveWorksheet();
        wb.load('name');
        activeSheet.load('name');
        await context.sync();
        if (wb.name && wb.name.trim()) {
          return wb.name.trim();
        }
        return activeSheet.name ? `Excel • ${activeSheet.name}` : null;
      });
      if (name) {
        return name;
      }
    }

    if (hostApp === 'word' && typeof Word !== 'undefined' && Word.run) {
      const title = await Word.run(async (context) => {
        const props = context.document.properties;
        const paras = context.document.body.paragraphs;
        props.load('title');
        paras.load('items/text');
        await context.sync();
        if (props.title && props.title.trim()) {
          return shortenLabel(props.title);
        }
        const firstLine = paras.items.map((p) => p.text?.trim()).find(Boolean);
        return firstLine ? `Word • ${shortenLabel(firstLine, 24)}` : null;
      });
      if (title) {
        return title;
      }
    }

    if (hostApp === 'powerpoint' && typeof PowerPoint !== 'undefined' && PowerPoint.run) {
      const title = await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load('items/id');
        await context.sync();
        const firstSlide = slides.items[0];
        if (!firstSlide) {
          return null;
        }
        firstSlide.shapes.load('items/id');
        await context.sync();
        for (const shape of firstSlide.shapes.items) {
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
                const txt = shapeAny.textFrame.textRange.text?.trim();
                if (txt) {
                  return `PPT • ${shortenLabel(txt, 24)}`;
                }
              }
            } catch {
              // ignore
            }
          }
        }
        return slides.items.length > 0
          ? lang === 'id'
            ? `Presentasi (${slides.items.length} slide)`
            : `Presentation (${slides.items.length} slides)`
          : null;
      });
      if (title) {
        return title;
      }
    }
  } catch {
    // ignore
  }

  return getDocumentTitle(hostApp, lang);
}

export function getStablePeerId(): string {
  const key = 'antigravity_office_peer_id';
  try {
    const existing = sessionStorage.getItem(key);
    if (existing) {
      return existing;
    }
    const created = crypto.randomUUID();
    sessionStorage.setItem(key, created);
    return created;
  } catch {
    return crypto.randomUUID();
  }
}

export function subscribeSelectionChange(handler: () => void): () => void {
  if (isComWebViewHost()) {
    return subscribeComSelectionChange(handler);
  }

  const doc = (window as unknown as { Office?: typeof Office }).Office?.context?.document;
  if (!doc?.addHandlerAsync) {
    return () => {};
  }
  try {
    doc.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handler);
    return () => {
      try {
        doc.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler });
      } catch {
        // ignore
      }
    };
  } catch {
    return () => {};
  }
}

export function loadSavedDocumentConversationId(hostApp: HostApp): string | undefined {
  try {
    const settings = (window as unknown as { Office?: typeof Office }).Office?.context?.document
      ?.settings;
    if (settings) {
      const val = settings.get(CONVERSATION_SETTING_KEY);
      if (typeof val === 'string' && val) {
        return val;
      }
    }
  } catch {
    // ignore
  }
  return localStorage.getItem(`${CONVERSATION_SETTING_KEY}:${hostApp}`) ?? undefined;
}

export function saveDocumentConversationId(hostApp: HostApp, conversationId: string): void {
  try {
    localStorage.setItem(`${CONVERSATION_SETTING_KEY}:${hostApp}`, conversationId);
    const settings = (window as unknown as { Office?: typeof Office }).Office?.context?.document
      ?.settings;
    if (settings) {
      settings.set(CONVERSATION_SETTING_KEY, conversationId);
      settings.saveAsync();
    }
  } catch {
    // ignore
  }
}
