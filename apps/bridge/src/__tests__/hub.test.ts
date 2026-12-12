import { describe, expect, it } from 'vitest';
import type { OfficeContextSnapshot, PendingEditProposal, ServerWsMessage } from '@antigravity-office/shared';
import { OfficeHub, type HubSocket } from '../hub.js';

function createMockSocket() {
  const sent: ServerWsMessage[] = [];
  const socket: HubSocket = {
    readyState: 1,
    OPEN: 1,
    send(data: string) {
      sent.push(JSON.parse(data) as ServerWsMessage);
    },
  };
  return { socket, sent };
}

describe('OfficeHub cross-file routing', () => {
  it('registers peers, deduplicates reconnects, and broadcasts excluding self', () => {
    const hub = new OfficeHub();
    const excelSock = createMockSocket();
    const wordSock = createMockSocket();

    hub.registerPeer({
      peerId: 'peer-xl',
      hostApp: 'excel',
      documentTitle: 'Laporan.xlsx',
      socket: excelSock.socket,
    });
    hub.registerPeer({
      peerId: 'peer-wd',
      hostApp: 'word',
      documentTitle: 'Analisis.docx',
      socket: wordSock.socket,
    });

    const lastExcelPeers = excelSock.sent.filter((m) => m.type === 'hub.peers').pop();
    expect(lastExcelPeers?.type === 'hub.peers' && lastExcelPeers.peers).toHaveLength(1);
    if (lastExcelPeers?.type === 'hub.peers') {
      expect(lastExcelPeers.peers[0].peerId).toBe('peer-wd');
    }

    // Reconnect same peerId updates without creating duplicate
    const excelSock2 = createMockSocket();
    hub.registerPeer({
      peerId: 'peer-xl',
      hostApp: 'excel',
      documentTitle: 'Laporan.xlsx',
      socket: excelSock2.socket,
    });
    expect(hub.listPeers()).toHaveLength(2);

    hub.unregisterSocket(wordSock.socket);
    expect(hub.listPeers()).toHaveLength(1);
  });

  it('reads live peer context and falls back to warm cache when peer RPC fails', async () => {
    const hub = new OfficeHub();
    const excelSock = createMockSocket();
    hub.registerPeer({
      peerId: 'peer-xl',
      hostApp: 'excel',
      documentTitle: 'Data.xlsx',
      socket: excelSock.socket,
    });

    const liveSnapshot: OfficeContextSnapshot = {
      hostApp: 'excel',
      scope: 'workbook',
      content: 'Row 1: A1=100 | B1=200',
      tokenEstimate: 10,
    };

    // 1. Live read succeeds & populates cache
    const readPromise1 = hub.readPeerContext('peer-xl', 1000);
    const req1 = excelSock.sent.find((m) => m.type === 'hub.read_peer_context');
    expect(req1?.type).toBe('hub.read_peer_context');
    if (req1?.type === 'hub.read_peer_context') {
      hub.resolvePeerContextResponse(req1.rpcId, { ok: true, snapshot: liveSnapshot });
    }
    const res1 = await readPromise1;
    expect(res1?.fromCache).toBe(false);
    expect(res1?.snapshot.content).toContain('A1=100');

    // 2. Peer RPC fails (e.g. Excel Cell Edit Mode) -> falls back to warm cache!
    const readPromise2 = hub.readPeerContext('peer-xl', 1000);
    const req2 = excelSock.sent.filter((m) => m.type === 'hub.read_peer_context').pop();
    if (req2?.type === 'hub.read_peer_context') {
      hub.resolvePeerContextResponse(req2.rpcId, { ok: false });
    }
    const res2 = await readPromise2;
    expect(res2?.fromCache).toBe(true);
    expect(res2?.snapshot.content).toContain('A1=100');
  });

  it('dispatches remote proposal and remote rollback cleanly', async () => {
    const hub = new OfficeHub();
    const wordSock = createMockSocket();
    hub.registerPeer({
      peerId: 'peer-wd',
      hostApp: 'word',
      documentTitle: 'Ringkasan.docx',
      socket: wordSock.socket,
    });

    const proposal: PendingEditProposal = {
      proposalId: 'prop-1',
      hostApp: 'word',
      applyMode: 'direct',
      actionType: 'word_replace_all',
      summary: 'Tulis analisa dari Excel',
      targetRef: 'Ringkasan.docx',
      targetPeerId: 'peer-wd',
      diffPreview: 'Analisa',
      payload: { content: 'Analisa lengkap' },
      status: 'pending',
    };

    const actionPromise = hub.dispatchRemoteProposal(
      'peer-wd',
      'Data.xlsx',
      'excel',
      proposal,
      'direct',
    );
    const actionMsg = wordSock.sent.find((m) => m.type === 'hub.remote_action');
    expect(actionMsg?.type).toBe('hub.remote_action');
    if (actionMsg?.type === 'hub.remote_action') {
      hub.resolveRemoteActionResult(actionMsg.rpcId, { ok: true });
    }
    const actionRes = await actionPromise;
    expect(actionRes.ok).toBe(true);
    expect(actionRes.targetTitle).toBe('Ringkasan.docx');
    const activityPhases = wordSock.sent
      .filter((m): m is Extract<ServerWsMessage, { type: 'hub.activity' }> => m.type === 'hub.activity')
      .map((m) => m.phase);
    expect(activityPhases).toEqual(['applying', 'done']);

    const rbPromise = hub.dispatchRemoteRollback('peer-wd', 'prop-1');
    const rbMsg = wordSock.sent.find((m) => m.type === 'hub.remote_rollback');
    expect(rbMsg?.type).toBe('hub.remote_rollback');
    if (rbMsg?.type === 'hub.remote_rollback') {
      hub.resolveRemoteActionResult(rbMsg.rpcId, { ok: true });
    }
    const rbRes = await rbPromise;
    expect(rbRes.ok).toBe(true);
  });

  it('updates peer filename and broadcasts updated title to connected peers', () => {
    const hub = new OfficeHub();
    const excelSock = createMockSocket();
    const wordSock = createMockSocket();

    hub.registerPeer({
      peerId: 'peer-xl',
      hostApp: 'excel',
      documentTitle: 'Book1.xlsx',
      socket: excelSock.socket,
    });
    hub.registerPeer({
      peerId: 'peer-wd',
      hostApp: 'word',
      documentTitle: 'Word (Belum Disimpan)',
      socket: wordSock.socket,
    });

    hub.updatePeerTitle('peer-wd', 'Laporan_Final.docx');
    const lastExcelPeers = excelSock.sent.filter((m) => m.type === 'hub.peers').pop();
    expect(lastExcelPeers?.type === 'hub.peers' && lastExcelPeers.peers[0].documentTitle).toBe(
      'Laporan_Final.docx',
    );
  });
});
