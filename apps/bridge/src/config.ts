import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import type { AppLanguage } from '@antigravity-office/shared';

export interface BridgeConfig {
  port: number;
  pairingToken: string;
  defaultSandbox: boolean;
  includeDefaultCustomizations: boolean;
  allowedOrigins: string[];
}

export const DEFAULT_ALLOWED_ORIGINS = [
  'https://localhost:3000',
  'https://127.0.0.1:3000',
  'http://localhost:3000',
  'http://127.0.0.1:3000',
  'https://localhost:3791',
  'https://127.0.0.1:3791',
  'http://localhost:3791',
  'http://127.0.0.1:3791',
];

export function getConfigDir(): string {
  if (process.env.ANTIGRAVITY_OFFICE_CONFIG_DIR) {
    return process.env.ANTIGRAVITY_OFFICE_CONFIG_DIR;
  }
  const localAppData =
    process.env.LOCALAPPDATA ?? path.join(os.homedir(), 'AppData', 'Local');
  return path.join(localAppData, 'AntigravityOffice');
}

export function loadOrCreateBridgeConfig(configDir = getConfigDir()): BridgeConfig {
  fs.mkdirSync(configDir, { recursive: true });
  const configPath = path.join(configDir, 'config.json');

  const envPort = process.env.ANTIGRAVITY_OFFICE_PORT
    ? Number(process.env.ANTIGRAVITY_OFFICE_PORT)
    : undefined;

  if (fs.existsSync(configPath)) {
    const parsed = JSON.parse(fs.readFileSync(configPath, 'utf8')) as Partial<BridgeConfig>;
    const merged: BridgeConfig = {
      port: envPort ?? parsed.port ?? 3791,
      pairingToken: parsed.pairingToken || crypto.randomBytes(32).toString('hex'),
      defaultSandbox: parsed.defaultSandbox ?? true,
      includeDefaultCustomizations: parsed.includeDefaultCustomizations ?? false,
      allowedOrigins:
        Array.isArray(parsed.allowedOrigins) && parsed.allowedOrigins.length > 0
          ? parsed.allowedOrigins
          : [...DEFAULT_ALLOWED_ORIGINS],
    };
    if (!parsed.pairingToken) {
      fs.writeFileSync(configPath, JSON.stringify(merged, null, 2), 'utf8');
    }
    return merged;
  }

  const created: BridgeConfig = {
    port: envPort ?? 3791,
    pairingToken: crypto.randomBytes(32).toString('hex'),
    defaultSandbox: true,
    includeDefaultCustomizations: false,
    allowedOrigins: [...DEFAULT_ALLOWED_ORIGINS],
  };

  fs.writeFileSync(configPath, JSON.stringify(created, null, 2), 'utf8');
  return created;
}

export function verifyPairingToken(provided: string | undefined, expected: string): boolean {
  if (!provided) {
    return false;
  }
  const a = Buffer.from(provided, 'utf8');
  const b = Buffer.from(expected, 'utf8');
  if (a.length !== b.length) {
    return false;
  }
  return crypto.timingSafeEqual(a, b);
}

export function loadUserLanguage(configDir = getConfigDir()): AppLanguage {
  const settingsPath = path.join(configDir, 'settings.json');
  try {
    if (!fs.existsSync(settingsPath)) {
      return 'en';
    }
    const parsed = JSON.parse(fs.readFileSync(settingsPath, 'utf8')) as {
      language?: unknown;
    };
    return parsed.language === 'id' ? 'id' : 'en';
  } catch {
    return 'en';
  }
}

export function saveUserLanguage(
  language: AppLanguage,
  configDir = getConfigDir(),
): AppLanguage {
  const normalized: AppLanguage = language === 'id' ? 'id' : 'en';
  fs.mkdirSync(configDir, { recursive: true });
  const settingsPath = path.join(configDir, 'settings.json');
  let existing: Record<string, unknown> = {};
  try {
    if (fs.existsSync(settingsPath)) {
      existing = JSON.parse(fs.readFileSync(settingsPath, 'utf8')) as Record<string, unknown>;
    }
  } catch {
    existing = {};
  }
  existing.language = normalized;
  fs.writeFileSync(settingsPath, JSON.stringify(existing, null, 2), 'utf8');
  return normalized;
}
