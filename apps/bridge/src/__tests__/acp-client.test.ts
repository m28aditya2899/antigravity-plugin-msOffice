import { PassThrough } from 'node:stream';
import readline from 'node:readline';
import { describe, expect, it } from 'vitest';
import { AcpClient, type AcpPermissionEvent } from '../acp-client.js';

function createMockAcpClient() {
  const clientToServer = new PassThrough();
  const serverToClient = new PassThrough();
  const receivedPermissionResponses: Array<Record<string, unknown>> = [];

  const rl = readline.createInterface({ input: clientToServer, crlfDelay: Infinity });
  rl.on('line', (line) => {
    const msg = JSON.parse(line) as { id?: number | string; method?: string; params?: Record<string, unknown>; result?: unknown };
    if (msg.method === 'initialize') {
      serverToClient.write(
        `${JSON.stringify({
          jsonrpc: '2.0',
          id: msg.id,
          result: {
            protocolVersion: 1,
            agentInfo: { name: 'Mock ACP', version: '1.0.0' },
          },
        })}\n`,
      );
    } else if (msg.method === 'session/new') {
      serverToClient.write(
        `${JSON.stringify({
          jsonrpc: '2.0',
          id: msg.id,
          result: {
            sessionId: 'sess-mock-1',
            models: {
              currentModelId: 'gemini-4-neon-high',
              availableModels: [{ modelId: 'gemini-4-neon-high', name: 'Gemini 4 Neon (High)' }],
            },
            configOptions: [],
            _meta: { antigravity: { tier: { id: 'g1-ultra-tier', name: 'Google AI Ultra' } } },
          },
        })}\n`,
      );
    } else if (msg.method === 'session/prompt') {
      serverToClient.write(
        `${JSON.stringify({
          jsonrpc: '2.0',
          method: 'session/update',
          params: {
            update: { sessionUpdate: 'agent_thought_chunk', content: { text: 'Analysing... ' } },
          },
        })}\n`,
      );
      serverToClient.write(
        `${JSON.stringify({
          jsonrpc: '2.0',
          method: 'session/update',
          params: {
            update: { sessionUpdate: 'agent_message_chunk', content: { text: 'Ringkasan selesai.' } },
          },
        })}\n`,
      );
      serverToClient.write(
        `${JSON.stringify({
          jsonrpc: '2.0',
          id: 99,
          method: 'session/request_permission',
          params: {
            toolCall: { title: 'Run shell', kind: 'execute', rawInput: { cmd: 'whoami' } },
            options: [{ optionId: 'allow_once', name: 'Allow once' }],
          },
        })}\n`,
      );
      setTimeout(() => {
        serverToClient.write(
          `${JSON.stringify({
            jsonrpc: '2.0',
            id: msg.id,
            result: { stopReason: 'end_turn' },
          })}\n`,
        );
      }, 30);
    } else if (!msg.method && msg.id === 99) {
      receivedPermissionResponses.push(msg as Record<string, unknown>);
    }
  });

  const client = new AcpClient({
    cwd: process.cwd(),
    transportFactory: () => ({
      stdin: clientToServer,
      stdout: serverToClient,
      kill: () => {
        rl.close();
        clientToServer.end();
        serverToClient.end();
      },
    }),
  });

  return { client, receivedPermissionResponses };
}

describe('AcpClient JSON-RPC protocol', () => {
  it('handles initialize, session/new, streaming updates, and permission approval', async () => {
    const { client, receivedPermissionResponses } = createMockAcpClient();
    const thoughts: string[] = [];
    const texts: string[] = [];
    const perms: AcpPermissionEvent[] = [];

    client.on('thought', (d: string) => thoughts.push(d));
    client.on('text', (d: string) => texts.push(d));
    client.on('permission_request', (ev: AcpPermissionEvent) => {
      perms.push(ev);
      client.respondPermission(ev.requestId, 'allow_once', true);
    });

    const initRes = await client.initialize();
    expect(initRes.protocolVersion).toBe(1);

    const session = await client.newSession({ systemPromptAppend: 'Office only' });
    expect(session.sessionId).toBe('sess-mock-1');
    expect(session.tier?.name).toBe('Google AI Ultra');

    const done = await client.prompt(session.sessionId, 'Ringkas dokumen');
    expect(done.stopReason).toBe('end_turn');
    expect(thoughts.join('')).toBe('Analysing... ');
    expect(texts.join('')).toBe('Ringkasan selesai.');
    expect(perms).toHaveLength(1);
    expect(receivedPermissionResponses).toHaveLength(1);
    expect(receivedPermissionResponses[0].result).toEqual({
      outcome: { outcome: 'selected', optionId: 'allow_once' },
    });

    client.dispose();
  });
});
