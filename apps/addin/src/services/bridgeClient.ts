import type {
  AppLanguage,
  AuthStatusResponse,
  ClientWsMessage,
  ConversationSummary,
  HealthResponse,
  ModelInfo,
  ServerWsMessage,
  UsageResponse,
} from '@antigravity-office/shared';

function resolveDefaultBridgeUrl(): string {
  const params = new URLSearchParams(window.location.search);
  const override = params.get('bridge');
  if (override) {
    return override.replace(/\/$/, '');
  }
  if (window.location.port === '3791') {
    return window.location.origin;
  }
  return 'https://127.0.0.1:3791';
}

export class BridgeClient {
  private readonly baseUrl: string;
  private pairingToken: string | null = null;
  private ws: WebSocket | null = null;
  private listeners = new Set<(msg: ServerWsMessage) => void>();
  private reconnectTimer: number | null = null;
  private reconnectAttempts = 0;

  constructor(baseUrl = resolveDefaultBridgeUrl()) {
    this.baseUrl = baseUrl;
    const meta = document.querySelector('meta[name="antigravity-bridge-token"]');
    const content = meta?.getAttribute('content');
    if (content) {
      this.pairingToken = content;
    }
  }

  getBaseUrl(): string {
    return this.baseUrl;
  }

  private async ensureToken(): Promise<string> {
    if (this.pairingToken) {
      return this.pairingToken;
    }
    const res = await fetch(`${this.baseUrl}/auth/pair`, {
      method: 'POST',
    });
    if (!res.ok) {
      throw new Error(`Unable to pair with Antigravity background service (HTTP ${res.status}).`);
    }
    const data = (await res.json()) as { token: string };
    this.pairingToken = data.token;
    return data.token;
  }

  private async authedFetch<T>(path: string, init?: RequestInit): Promise<T> {
    const token = await this.ensureToken();
    const res = await fetch(`${this.baseUrl}${path}`, {
      ...init,
      headers: {
        'Content-Type': 'application/json',
        Authorization: `Bearer ${token}`,
        ...(init?.headers ?? {}),
      },
    });
    const body = (await res.json()) as T & { error?: string };
    if (!res.ok) {
      throw new Error(body.error ?? `Request failed (${res.status})`);
    }
    return body;
  }

  async getHealth(): Promise<HealthResponse> {
    const res = await fetch(`${this.baseUrl}/health`);
    if (!res.ok) {
      throw new Error(`Background service is not responding (HTTP ${res.status}).`);
    }
    return (await res.json()) as HealthResponse;
  }

  getAuthStatus(): Promise<AuthStatusResponse> {
    return this.authedFetch<AuthStatusResponse>('/auth/status');
  }

  triggerLogin(): Promise<{ ok: boolean; message: string }> {
    return this.authedFetch<{ ok: boolean; message: string }>('/auth/login', {
      method: 'POST',
    });
  }

  setLanguage(language: AppLanguage): Promise<{ ok: boolean; language: AppLanguage }> {
    return this.authedFetch<{ ok: boolean; language: AppLanguage }>('/preferences', {
      method: 'POST',
      body: JSON.stringify({ language }),
    });
  }

  async getModels(): Promise<ModelInfo[]> {
    const res = await this.authedFetch<{ models: ModelInfo[] }>('/models');
    return res.models;
  }

  getUsage(): Promise<UsageResponse> {
    return this.authedFetch<UsageResponse>('/usage');
  }

  async getConversations(): Promise<ConversationSummary[]> {
    const res = await this.authedFetch<{ conversations: ConversationSummary[] }>(
      '/conversations',
    );
    return res.conversations;
  }

  onMessage(listener: (msg: ServerWsMessage) => void): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  async connectWs(onOpen?: () => void): Promise<void> {
    const token = await this.ensureToken();
    const wsUrl =
      this.baseUrl.replace(/^http/, 'ws') +
      `/ws/session?token=${encodeURIComponent(token)}`;

    if (this.ws && (this.ws.readyState === WebSocket.OPEN || this.ws.readyState === WebSocket.CONNECTING)) {
      return;
    }

    await new Promise<void>((resolve, reject) => {
      const ws = new WebSocket(wsUrl);
      this.ws = ws;

      ws.onopen = () => {
        this.reconnectAttempts = 0;
        onOpen?.();
        resolve();
      };

      ws.onerror = () => {
        reject(new Error('Unable to connect to the Antigravity background service.'));
      };

      ws.onmessage = (event) => {
        try {
          const parsed = JSON.parse(String(event.data)) as ServerWsMessage;
          for (const listener of this.listeners) {
            listener(parsed);
          }
        } catch {
          // ignore invalid message
        }
      };

      ws.onclose = () => {
        this.ws = null;
        if (this.reconnectAttempts < 4) {
          const delay = Math.min(8000, 1000 * 2 ** this.reconnectAttempts);
          this.reconnectAttempts += 1;
          this.reconnectTimer = window.setTimeout(() => {
            void this.connectWs(onOpen).catch(() => {});
          }, delay);
        }
      };
    });
  }

  sendWs(msg: ClientWsMessage): void {
    if (!this.ws || this.ws.readyState !== WebSocket.OPEN) {
      throw new Error('Connection to the Antigravity background service is not open.');
    }
    this.ws.send(JSON.stringify(msg));
  }

  disconnect(): void {
    if (this.reconnectTimer !== null) {
      clearTimeout(this.reconnectTimer);
      this.reconnectTimer = null;
    }
    this.reconnectAttempts = 99;
    this.ws?.close();
    this.ws = null;
  }
}
