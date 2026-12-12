import { spawn } from 'node:child_process';
import { EventEmitter } from 'node:events';
import readline from 'node:readline';
import type { Readable, Writable } from 'node:stream';
import type { AcpConfigOption, ModelInfo, PermissionOption, TierInfo } from '@antigravity-office/shared';
import { resolveAgyExecutable } from './agy-cli.js';

export interface AcpTransport {
  stdin: Writable;
  stdout: Readable;
  kill: () => void;
}

export interface AcpMcpServerEntry {
  name: string;
  command: string;
  args: string[];
  env?: Array<{ name: string; value: string }>;
}

export interface AcpInitializeResult {
  protocolVersion: number;
  agentInfo?: { name?: string; version?: string };
  authMethods?: Array<{ id: string; name: string; description?: string }>;
}

export interface AcpNewSessionResult {
  sessionId: string;
  models: ModelInfo[];
  currentModelId?: string;
  configOptions: AcpConfigOption[];
  tier?: TierInfo;
}

export interface AcpPermissionEvent {
  requestId: string;
  title: string;
  toolName: string;
  argsSummary: string;
  options: PermissionOption[];
}

export interface AcpClientOptions {
  cwd: string;
  sandbox?: boolean;
  includeDefaultCustomizations?: boolean;
  transportFactory?: () => AcpTransport;
}

interface PendingRpc {
  resolve: (value: unknown) => void;
  reject: (err: Error) => void;
}

export class AcpClient extends EventEmitter {
  private readonly options: AcpClientOptions;
  private transport: AcpTransport | null = null;
  private rl: readline.Interface | null = null;
  private nextId = 1;
  private readonly pendingRequests = new Map<number, PendingRpc>();
  private readonly pendingPermissions = new Map<string, number | string>();
  private disposed = false;

  constructor(options: AcpClientOptions) {
    super();
    this.options = options;
  }

  private ensureStarted(): AcpTransport {
    if (this.disposed) {
      throw new Error('AcpClient sudah dihentikan.');
    }
    if (this.transport) {
      return this.transport;
    }

    const transport = this.options.transportFactory
      ? this.options.transportFactory()
      : this.spawnDefaultTransport();

    this.transport = transport;
    this.rl = readline.createInterface({
      input: transport.stdout,
      crlfDelay: Infinity,
    });

    this.rl.on('line', (line) => {
      const trimmed = line.trim();
      if (!trimmed) {
        return;
      }
      try {
        const msg = JSON.parse(trimmed) as Record<string, unknown>;
        this.handleIncomingMessage(msg);
      } catch {
        // Ignore malformed non-JSON lines on stdout
      }
    });

    return transport;
  }

  private spawnDefaultTransport(): AcpTransport {
    const agy = resolveAgyExecutable();
    if (!agy) {
      throw new Error('Antigravity CLI (agy) tidak ditemukan.');
    }

    const args = ['acp', '--stdio'];
    if (this.options.sandbox ?? true) {
      args.push('--sandbox');
    }
    args.push(
      `--include-default-customizations=${this.options.includeDefaultCustomizations ? 'true' : 'false'}`,
    );

    const child = spawn(agy, args, {
      cwd: this.options.cwd,
      stdio: ['pipe', 'pipe', 'pipe'],
      windowsHide: true,
    });

    child.on('exit', (code) => {
      for (const pending of this.pendingRequests.values()) {
        pending.reject(new Error(`Proses agy acp berhenti (kode ${code ?? -1}).`));
      }
      this.pendingRequests.clear();
      this.emit('exit', code);
    });

    return {
      stdin: child.stdin,
      stdout: child.stdout,
      kill: () => {
        try {
          child.kill();
        } catch {
          // ignore
        }
      },
    };
  }

  private sendRequest(method: string, params: Record<string, unknown>): Promise<unknown> {
    const transport = this.ensureStarted();
    const id = this.nextId++;
    const payload = JSON.stringify({ jsonrpc: '2.0', id, method, params });

    return new Promise((resolve, reject) => {
      this.pendingRequests.set(id, { resolve, reject });
      transport.stdin.write(`${payload}\n`, (err) => {
        if (err) {
          this.pendingRequests.delete(id);
          reject(err);
        }
      });
    });
  }

  private sendNotification(method: string, params: Record<string, unknown>): void {
    const transport = this.ensureStarted();
    const payload = JSON.stringify({ jsonrpc: '2.0', method, params });
    transport.stdin.write(`${payload}\n`);
  }

  private sendResponse(id: number | string, result: unknown): void {
    const transport = this.ensureStarted();
    const payload = JSON.stringify({ jsonrpc: '2.0', id, result });
    transport.stdin.write(`${payload}\n`);
  }

  private handleIncomingMessage(msg: Record<string, unknown>): void {
    const hasId = typeof msg.id === 'number' || typeof msg.id === 'string';
    const method = typeof msg.method === 'string' ? msg.method : undefined;

    // Response to our outbound request
    if (hasId && !method && typeof msg.id === 'number') {
      const pending = this.pendingRequests.get(msg.id);
      if (!pending) {
        return;
      }
      this.pendingRequests.delete(msg.id);
      if (msg.error && typeof msg.error === 'object') {
        const errObj = msg.error as { message?: string };
        pending.reject(new Error(errObj.message ?? 'ACP RPC error'));
      } else {
        pending.resolve(msg.result);
      }
      return;
    }

    // Server-initiated request (e.g. session/request_permission)
    if (hasId && method) {
      const params = (msg.params ?? {}) as Record<string, unknown>;
      if (method === 'session/request_permission') {
        const requestId = `perm_${String(msg.id)}`;
        this.pendingPermissions.set(requestId, msg.id as number | string);
        const toolCall = (params.toolCall ?? {}) as Record<string, unknown>;
        const rawOptions = Array.isArray(params.options) ? params.options : [];
        const options: PermissionOption[] = rawOptions
          .filter((o): o is Record<string, unknown> => Boolean(o && typeof o === 'object'))
          .map((o) => ({
            optionId: String(o.optionId ?? ''),
            name: String(o.name ?? o.optionId ?? 'Option'),
            kind: typeof o.kind === 'string' ? o.kind : undefined,
          }));

        const event: AcpPermissionEvent = {
          requestId,
          title: String(toolCall.title ?? params.title ?? 'Permintaan Izin Tool'),
          toolName: String(toolCall.kind ?? toolCall.toolName ?? 'tool'),
          argsSummary: JSON.stringify(toolCall.rawInput ?? params.rawInput ?? {}),
          options,
        };
        this.emit('permission_request', event);
      } else {
        this.sendResponse(msg.id as number | string, {});
      }
      return;
    }

    // Notification
    if (method === 'session/update') {
      this.handleSessionUpdate((msg.params ?? {}) as Record<string, unknown>);
    }
  }

  private handleSessionUpdate(params: Record<string, unknown>): void {
    const update = (params.update ?? params) as Record<string, unknown>;
    const kind = String(update.sessionUpdate ?? update.type ?? '');

    if (kind === 'agent_thought_chunk' || kind === 'thought_chunk') {
      const text = extractChunkText(update);
      if (text) {
        this.emit('thought', text);
      }
      return;
    }

    if (kind === 'agent_message_chunk' || kind === 'message_chunk') {
      const text = extractChunkText(update);
      if (text) {
        this.emit('text', text);
      }
      return;
    }

    if (kind === 'tool_call' || kind === 'tool_call_update') {
      this.emit('tool_call', {
        toolCallId: String(update.toolCallId ?? ''),
        title: String(update.title ?? update.name ?? 'Office Tool'),
        status: String(update.status ?? 'running'),
        kind: typeof update.kind === 'string' ? update.kind : undefined,
      });
    }
  }

  async initialize(): Promise<AcpInitializeResult> {
    const res = (await this.sendRequest('initialize', {
      protocolVersion: 1,
      clientCapabilities: {},
      clientInfo: {
        name: 'antigravity-office-bridge',
        version: '1.0.0',
      },
    })) as AcpInitializeResult;
    return res;
  }

  async newSession(input: {
    cwd?: string;
    mcpServers?: AcpMcpServerEntry[];
    systemPromptAppend?: string;
  }): Promise<AcpNewSessionResult> {
    const params: Record<string, unknown> = {
      cwd: input.cwd ?? this.options.cwd,
      mcpServers: input.mcpServers ?? [],
    };
    if (input.systemPromptAppend) {
      params._meta = {
        antigravity: {
          systemPrompt: {
            append: input.systemPromptAppend,
          },
        },
      };
    }

    const res = (await this.sendRequest('session/new', params)) as Record<string, unknown>;
    return parseSessionResult(res);
  }

  async loadOrResumeSession(input: {
    sessionId: string;
    cwd?: string;
    mcpServers?: AcpMcpServerEntry[];
  }): Promise<AcpNewSessionResult> {
    try {
      const res = (await this.sendRequest('session/resume', {
        sessionId: input.sessionId,
        cwd: input.cwd ?? this.options.cwd,
        mcpServers: input.mcpServers ?? [],
      })) as Record<string, unknown>;
      return parseSessionResult({ ...res, sessionId: res.sessionId ?? input.sessionId });
    } catch {
      const res = (await this.sendRequest('session/load', {
        sessionId: input.sessionId,
        cwd: input.cwd ?? this.options.cwd,
        mcpServers: input.mcpServers ?? [],
      })) as Record<string, unknown>;
      return parseSessionResult({ ...res, sessionId: res.sessionId ?? input.sessionId });
    }
  }

  async setConfigOption(sessionId: string, configId: string, value: string): Promise<void> {
    await this.sendRequest('session/set_config_option', {
      sessionId,
      configId,
      value,
    });
  }

  async prompt(sessionId: string, text: string): Promise<{ stopReason?: string }> {
    const res = (await this.sendRequest('session/prompt', {
      sessionId,
      prompt: [{ type: 'text', text }],
    })) as { stopReason?: string } | undefined;
    return res ?? {};
  }

  cancel(sessionId: string): void {
    this.sendNotification('session/cancel', { sessionId });
  }

  respondPermission(requestId: string, optionId: string, approved: boolean): void {
    const rpcId = this.pendingPermissions.get(requestId);
    if (rpcId === undefined) {
      return;
    }
    this.pendingPermissions.delete(requestId);
    this.sendResponse(rpcId, {
      outcome: approved
        ? { outcome: 'selected', optionId }
        : { outcome: 'cancelled' },
    });
  }

  dispose(): void {
    if (this.disposed) {
      return;
    }
    this.disposed = true;
    this.rl?.close();
    this.rl = null;
    try {
      this.transport?.stdin.end();
    } catch {
      // ignore
    }
    this.transport?.kill();
    this.transport = null;
  }
}

function extractChunkText(update: Record<string, unknown>): string {
  const content = update.content;
  if (typeof content === 'string') {
    return content;
  }
  if (content && typeof content === 'object') {
    const c = content as Record<string, unknown>;
    if (typeof c.text === 'string') {
      return c.text;
    }
  }
  if (typeof update.text === 'string') {
    return update.text;
  }
  return '';
}

function parseSessionResult(res: Record<string, unknown>): AcpNewSessionResult {
  const modelsObj = (res.models ?? {}) as Record<string, unknown>;
  const rawModels = Array.isArray(modelsObj.availableModels) ? modelsObj.availableModels : [];
  const models: ModelInfo[] = rawModels
    .filter((m): m is Record<string, unknown> => Boolean(m && typeof m === 'object'))
    .map((m) => ({
      modelId: String(m.modelId ?? ''),
      name: String(m.name ?? m.modelId ?? ''),
    }));

  const rawConfigs = Array.isArray(res.configOptions) ? res.configOptions : [];
  const configOptions: AcpConfigOption[] = rawConfigs
    .filter((c): c is Record<string, unknown> => Boolean(c && typeof c === 'object'))
    .map((c) => ({
      id: String(c.id ?? ''),
      name: String(c.name ?? ''),
      category: String(c.category ?? ''),
      type: String(c.type ?? 'select'),
      currentValue: String(c.currentValue ?? ''),
      options: Array.isArray(c.options)
        ? c.options
            .filter((o): o is Record<string, unknown> => Boolean(o && typeof o === 'object'))
            .map((o) => ({
              value: String(o.value ?? ''),
              name: String(o.name ?? o.value ?? ''),
              description: typeof o.description === 'string' ? o.description : undefined,
            }))
        : [],
    }));

  const meta = (res._meta ?? {}) as Record<string, unknown>;
  const agyMeta = (meta.antigravity ?? {}) as Record<string, unknown>;
  const rawTier = agyMeta.tier as Record<string, unknown> | undefined;
  const tier: TierInfo | undefined = rawTier
    ? {
        id: String(rawTier.id ?? ''),
        name: String(rawTier.name ?? ''),
        upgradeUri: typeof rawTier.upgradeUri === 'string' ? rawTier.upgradeUri : undefined,
      }
    : undefined;

  return {
    sessionId: String(res.sessionId ?? ''),
    models,
    currentModelId:
      typeof modelsObj.currentModelId === 'string' ? modelsObj.currentModelId : undefined,
    configOptions,
    tier,
  };
}
