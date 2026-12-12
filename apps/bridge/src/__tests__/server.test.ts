import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { afterEach, describe, expect, it } from 'vitest';
import { loadOrCreateBridgeConfig } from '../config.js';
import { startBridgeServer, type RunningBridge } from '../server.js';
import { SnapshotStore } from '../snapshot-store.js';

describe('Local Bridge server & security gates', () => {
  let bridge: RunningBridge | null = null;
  let tempDir: string | null = null;

  afterEach(async () => {
    if (bridge) {
      await bridge.close();
      bridge = null;
    }
    if (tempDir) {
      fs.rmSync(tempDir, { recursive: true, force: true });
      tempDir = null;
    }
  });

  it('enforces pairing token, strict Origin, and serves health/models', async () => {
    tempDir = fs.mkdtempSync(path.join(os.tmpdir(), 'agy-office-test-'));
    const config = loadOrCreateBridgeConfig(tempDir);

    bridge = await startBridgeServer({
      config,
      port: 0,
      allowHttp: true,
      deps: {
        resolveAgy: () => 'C:\\agy\\agy.exe',
        checkAuthStatus: async () => ({ authenticated: true, agyFound: true }),
        getModels: async () => [{ modelId: 'gemini-4-neon-high', name: 'Gemini 4 Neon (High)' }],
        getUsage: async () => ({ status: 'SUCCESS', rawSummary: '84%', groups: [] }),
        getConversations: async () => [],
      },
    });

    const base = `http://127.0.0.1:${bridge.port}`;

    // 1. Public health check
    const healthRes = await fetch(`${base}/health`);
    expect(healthRes.status).toBe(200);
    const healthJson = (await healthRes.json()) as { ok: boolean; officeOnlyMode: boolean };
    expect(healthJson.ok).toBe(true);
    expect(healthJson.officeOnlyMode).toBe(true);

    // 2. Unauthorized request rejected
    const unauthRes = await fetch(`${base}/models`);
    expect(unauthRes.status).toBe(401);

    // 3. Disallowed Origin rejected
    const evilOriginRes = await fetch(`${base}/models`, {
      headers: {
        Origin: 'https://evil.example.com',
        Authorization: `Bearer ${config.pairingToken}`,
      },
    });
    expect(evilOriginRes.status).toBe(403);

    // 4. Valid pairing token + allowed Origin succeeds
    const validRes = await fetch(`${base}/models`, {
      headers: {
        Origin: 'https://localhost:3000',
        Authorization: `Bearer ${config.pairingToken}`,
      },
    });
    expect(validRes.status).toBe(200);
    const modelsJson = (await validRes.json()) as { models: Array<{ modelId: string }> };
    expect(modelsJson.models[0].modelId).toBe('gemini-4-neon-high');
  });

  it('saves and retrieves rollback snapshots cleanly', () => {
    const store = new SnapshotStore(2);
    const s1 = store.save({
      sessionId: 'sess-1',
      hostApp: 'word',
      summary: 'Before full edit',
      data: '<w:document/>',
    });
    expect(store.get(s1.snapshotId)?.summary).toBe('Before full edit');
    store.save({ sessionId: 'sess-1', hostApp: 'word', summary: 'Snap 2', data: '2' });
    store.save({ sessionId: 'sess-1', hostApp: 'word', summary: 'Snap 3', data: '3' });
    expect(store.get(s1.snapshotId)).toBeUndefined();
  });
});
