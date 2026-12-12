import { execFile, spawn } from 'node:child_process';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import type {
  AuthStatusResponse,
  ConversationSummary,
  ModelInfo,
  UsageGroup,
  UsageResponse,
} from '@antigravity-office/shared';

const execFileAsync = promisify(execFile);

export function resolveAgyExecutable(): string | null {
  const localAppData =
    process.env.LOCALAPPDATA ?? path.join(os.homedir(), 'AppData', 'Local');
  const standardWinPath = path.join(localAppData, 'agy', 'bin', 'agy.exe');
  if (fs.existsSync(standardWinPath)) {
    return standardWinPath;
  }

  const pathDirs = (process.env.PATH ?? '').split(path.delimiter).filter(Boolean);
  for (const dir of pathDirs) {
    for (const candidate of ['agy.exe', 'agy']) {
      const full = path.join(dir, candidate);
      if (fs.existsSync(full)) {
        return full;
      }
    }
  }
  return null;
}

export function parseAgyModelsOutput(stdout: string): ModelInfo[] {
  const models: ModelInfo[] = [];
  for (const rawLine of stdout.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (!line || line.startsWith('Fetching available models')) {
      continue;
    }
    const parts = line.split(/\t+/);
    if (parts.length >= 2) {
      models.push({
        modelId: parts[0].trim(),
        name: parts.slice(1).join(' ').trim(),
      });
    } else {
      const spaceIdx = line.search(/\s+/);
      if (spaceIdx > 0) {
        models.push({
          modelId: line.slice(0, spaceIdx).trim(),
          name: line.slice(spaceIdx).trim(),
        });
      }
    }
  }
  return models;
}

interface RawUsageJson {
  status?: string;
  response?: string;
  command?: {
    data?: {
      groups?: Array<{
        name?: string;
        description?: string;
        buckets?: Array<{
          id?: string;
          name?: string;
          description?: string;
          window?: string;
          remaining_fraction?: number;
          reset_time?: string;
        }>;
      }>;
    };
  };
}

export function parseAgyUsageOutput(stdout: string): UsageResponse {
  const trimmed = stdout.trim();
  const parsed = JSON.parse(trimmed) as RawUsageJson;
  const rawGroups = parsed.command?.data?.groups ?? [];
  const groups: UsageGroup[] = rawGroups.map((g) => ({
    name: g.name ?? 'Unknown',
    description: g.description,
    buckets: (g.buckets ?? []).map((b) => ({
      id: b.id ?? '',
      name: b.name ?? '',
      description: b.description,
      window: b.window ?? 'unknown',
      remainingFraction: typeof b.remaining_fraction === 'number' ? b.remaining_fraction : 0,
      resetTime: b.reset_time ?? '',
    })),
  }));

  return {
    status: parsed.status ?? 'UNKNOWN',
    rawSummary: parsed.response ?? '',
    groups,
  };
}

export function parseAgyConversationsOutput(stdout: string): ConversationSummary[] {
  const items: ConversationSummary[] = [];
  for (const rawLine of stdout.split(/\r?\n/)) {
    const line = rawLine.trim();
    if (
      !line ||
      line.startsWith('ID') ||
      line.startsWith('---') ||
      line.startsWith('No ')
    ) {
      continue;
    }
    const parts = line.split(/\t+|\s{2,}/).map((p) => p.trim()).filter(Boolean);
    if (parts.length >= 2) {
      items.push({
        id: parts[0],
        title: parts[1],
        updatedAt: parts[2],
        sizeLabel: parts[3],
      });
    }
  }
  return items;
}

async function runAgyCommand(args: string[], timeoutMs = 15_000): Promise<string> {
  const agy = resolveAgyExecutable();
  if (!agy) {
    throw new Error('Antigravity CLI (agy) tidak ditemukan di sistem.');
  }
  const { stdout } = await execFileAsync(agy, args, {
    timeout: timeoutMs,
    windowsHide: true,
    maxBuffer: 4 * 1024 * 1024,
  });
  return stdout;
}

export async function getAgyModels(): Promise<ModelInfo[]> {
  const stdout = await runAgyCommand(['models']);
  return parseAgyModelsOutput(stdout);
}

export async function getAgyUsage(): Promise<UsageResponse> {
  const stdout = await runAgyCommand(['usage', '--json']);
  return parseAgyUsageOutput(stdout);
}

export async function getAgyConversations(limit = 20): Promise<ConversationSummary[]> {
  const stdout = await runAgyCommand([
    'conversations',
    'list',
    '--limit',
    String(limit),
    '--sort',
    'age',
  ]);
  return parseAgyConversationsOutput(stdout);
}

export async function checkAgyAuthStatus(): Promise<AuthStatusResponse> {
  const agy = resolveAgyExecutable();
  if (!agy) {
    return {
      authenticated: false,
      agyFound: false,
      reason: 'Antigravity CLI (agy) belum terpasang.',
    };
  }

  try {
    const usage = await getAgyUsage();
    const ok = usage.status === 'SUCCESS';
    return {
      authenticated: ok,
      agyFound: true,
      reason: ok ? undefined : `Status sesi: ${usage.status}`,
      usage,
    };
  } catch (err) {
    return {
      authenticated: false,
      agyFound: true,
      reason: err instanceof Error ? err.message : 'Sesi Google belum login.',
    };
  }
}

export function triggerAgyInteractiveLogin(): Promise<{ ok: boolean; message: string }> {
  const agy = resolveAgyExecutable();
  if (!agy) {
    return Promise.resolve({
      ok: false,
      message: 'Antigravity CLI (agy) tidak ditemukan.',
    });
  }

  return new Promise((resolve) => {
    const child = spawn(agy, ['login'], {
      stdio: ['ignore', 'pipe', 'pipe'],
      windowsHide: true,
    });
    let output = '';
    child.stdout.on('data', (chunk) => {
      output += chunk.toString('utf8');
    });
    child.stderr.on('data', (chunk) => {
      output += chunk.toString('utf8');
    });
    child.on('error', (err) => {
      resolve({ ok: false, message: err.message });
    });
    child.on('close', (code) => {
      if (code === 0) {
        resolve({ ok: true, message: 'Login Google berhasil.' });
      } else {
        resolve({
          ok: false,
          message: output.trim() || `Proses login keluar dengan kode ${code ?? -1}.`,
        });
      }
    });
  });
}
