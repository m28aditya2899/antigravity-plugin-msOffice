import type {
  AppLanguage,
  ApplyMode,
  ContextScope,
  HostApp,
  OfficeContextSnapshot,
  PendingEditProposal,
} from '@antigravity-office/shared';
import type { OfficeAdapter } from './index.js';

export interface ComHostMeta {
  hostApp: HostApp;
  isDarkTheme: boolean;
  version?: string;
}

interface WebView2Bridge {
  postMessage: (message: unknown) => void;
  addEventListener: (type: 'message', listener: (event: MessageEvent) => void) => void;
  removeEventListener: (type: 'message', listener: (event: MessageEvent) => void) => void;
}

interface ComWindowShape {
  __ANTIGRAVITY_COM_HOST__?: Partial<ComHostMeta>;
  chrome?: {
    webview?: WebView2Bridge;
  };
  location?: {
    search?: string;
  };
  matchMedia?: (query: string) => { matches: boolean };
}

interface ComRpcResponseMessage {
  type?: string;
  id?: string;
  ok?: boolean;
  result?: unknown;
  error?: string;
}

function getComWindow(): ComWindowShape | undefined {
  return (globalThis as { window?: ComWindowShape }).window;
}

function normalizeHostApp(raw: unknown): HostApp {
  if (raw === 'excel' || raw === 'powerpoint' || raw === 'word') {
    return raw;
  }
  return 'word';
}

function parseComEventData(raw: unknown): Record<string, unknown> | null {
  if (typeof raw === 'string') {
    try {
      const parsed = JSON.parse(raw) as unknown;
      return parsed && typeof parsed === 'object' ? (parsed as Record<string, unknown>) : null;
    } catch {
      return null;
    }
  }
  if (raw && typeof raw === 'object') {
    return raw as Record<string, unknown>;
  }
  return null;
}

export function isComWebViewHost(): boolean {
  const win = getComWindow();
  if (!win) {
    return false;
  }
  if (!win.chrome?.webview) {
    return false;
  }
  const hasMeta = Boolean(win.__ANTIGRAVITY_COM_HOST__);
  const hasQueryFlag =
    typeof win.location?.search === 'string' && /[?&]com=1\b/.test(win.location.search);
  return hasMeta || hasQueryFlag;
}

export function getComHostMeta(): ComHostMeta {
  const win = getComWindow();
  const meta = win?.__ANTIGRAVITY_COM_HOST__;
  const search = win?.location?.search ?? '';
  const queryHost = search ? new URLSearchParams(search).get('host') : null;
  const hostApp = normalizeHostApp(meta?.hostApp ?? queryHost);
  const isDarkTheme =
    typeof meta?.isDarkTheme === 'boolean'
      ? meta.isDarkTheme
      : (win?.matchMedia?.('(prefers-color-scheme: dark)').matches ?? true);
  return {
    hostApp,
    isDarkTheme,
    version: typeof meta?.version === 'string' ? meta.version : undefined,
  };
}

export function callComHost<T = unknown>(
  method: string,
  params: Record<string, unknown> = {},
  timeoutMs = 30_000,
): Promise<T> {
  const win = getComWindow();
  const webview = win?.chrome?.webview;
  if (!webview) {
    return Promise.reject(new Error('WebView2 COM host bridge is unavailable.'));
  }

  const id = crypto.randomUUID();
  return new Promise<T>((resolve, reject) => {
    let settled = false;

    const cleanup = () => {
      globalThis.clearTimeout(timer);
      webview.removeEventListener('message', onMessage);
    };

    const onMessage = (event: MessageEvent) => {
      const parsed = parseComEventData(event.data) as ComRpcResponseMessage | null;
      if (!parsed || parsed.id !== id) {
        return;
      }
      if (settled) {
        return;
      }
      settled = true;
      cleanup();
      if (parsed.ok) {
        resolve(parsed.result as T);
      } else {
        reject(new Error(parsed.error || `COM host call failed (${method}).`));
      }
    };

    const timer = globalThis.setTimeout(() => {
      if (settled) {
        return;
      }
      settled = true;
      cleanup();
      reject(new Error(`COM host call timed out (${method}).`));
    }, timeoutMs);

    webview.addEventListener('message', onMessage);
    try {
      webview.postMessage(JSON.stringify({ id, method, params }));
    } catch (err) {
      if (!settled) {
        settled = true;
        cleanup();
        reject(err instanceof Error ? err : new Error(String(err)));
      }
    }
  });
}

export async function resolveComDocumentTitle(
  hostApp: HostApp,
  lang: AppLanguage = 'en',
): Promise<string> {
  try {
    const res = await callComHost<{ title?: string | null }>('office.getDocumentTitle');
    if (res && typeof res.title === 'string' && res.title.trim()) {
      return res.title.trim();
    }
  } catch {
    // fall back to localized unsaved label
  }
  const suffix = lang === 'id' ? 'Belum Disimpan' : 'Unsaved';
  if (hostApp === 'excel') return `Excel (${suffix})`;
  if (hostApp === 'powerpoint') return `PowerPoint (${suffix})`;
  return `Word (${suffix})`;
}

export function subscribeComSelectionChange(handler: () => void): () => void {
  const webview = getComWindow()?.chrome?.webview;
  if (!webview) {
    return () => {};
  }

  const onMessage = (event: MessageEvent) => {
    const parsed = parseComEventData(event.data);
    if (parsed && parsed.type === 'event' && parsed.event === 'selectionChanged') {
      handler();
    }
  };

  webview.addEventListener('message', onMessage);
  return () => {
    webview.removeEventListener('message', onMessage);
  };
}

export class ComWebViewOfficeAdapter implements OfficeAdapter {
  readonly hostApp: HostApp;

  constructor(hostApp: HostApp) {
    this.hostApp = hostApp;
  }

  async readContext(scope: ContextScope): Promise<OfficeContextSnapshot> {
    return callComHost<OfficeContextSnapshot>('office.readContext', { scope });
  }

  async getSelectionLabel(): Promise<string | null> {
    try {
      const res = await callComHost<{
        hostApp?: HostApp;
        wordCount?: number;
        address?: string;
        slideCount?: number;
      }>('office.getSelectionLabel');
      if (!res) {
        return null;
      }
      if (this.hostApp === 'excel') {
        const addr = typeof res.address === 'string' ? res.address.trim() : '';
        if (!addr) return null;
        const shortAddr = addr.includes('!') ? addr.split('!').slice(1).join('!') : addr;
        return shortAddr ? `${shortAddr} selected` : null;
      }
      if (this.hostApp === 'powerpoint') {
        return typeof res.slideCount === 'number'
          ? `${res.slideCount} slide aktif`
          : 'Deck aktif';
      }
      return typeof res.wordCount === 'number' && res.wordCount > 0
        ? `${res.wordCount} kata dipilih`
        : null;
    } catch {
      return null;
    }
  }

  async captureSnapshot(args?: unknown): Promise<unknown> {
    return callComHost('office.captureSnapshot', { args: args ?? null });
  }

  async rollback(): Promise<boolean> {
    return callComHost<boolean>('office.rollback');
  }

  async applyProposal(proposal: PendingEditProposal, modeOverride?: ApplyMode): Promise<void> {
    await callComHost('office.applyProposal', {
      proposal,
      modeOverride: modeOverride ?? proposal.applyMode,
    });
  }
}
