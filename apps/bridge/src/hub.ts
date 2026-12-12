import crypto from 'node:crypto';
import type {
  ApplyMode,
  HostApp,
  HubPeerInfo,
  OfficeContextSnapshot,
  PendingEditProposal,
  ServerWsMessage,
} from '@antigravity-office/shared';

export interface HubSocket {
  readonly readyState: number;
  readonly OPEN: number;
  send(data: string): void;
}

interface RegisteredPeer {
  peerId: string;
  hostApp: HostApp;
  documentTitle: string;
  connectedAt: string;
  socket: HubSocket;
  cachedSnapshot?: OfficeContextSnapshot;
}

interface PendingReadRpc {
  peerId: string;
  timer: ReturnType<typeof setTimeout>;
  resolve: (snapshot: OfficeContextSnapshot | null) => void;
}

interface PendingActionRpc {
  peerId: string;
  timer: ReturnType<typeof setTimeout>;
  resolve: (result: { ok: boolean; error?: string; targetTitle?: string }) => void;
}

export class OfficeHub {
  private readonly peers = new Map<string, RegisteredPeer>();
  private readonly pendingReads = new Map<string, PendingReadRpc>();
  private readonly pendingActions = new Map<string, PendingActionRpc>();

  private sendTo(socket: HubSocket, msg: ServerWsMessage): void {
    if (socket.readyState === socket.OPEN) {
      socket.send(JSON.stringify(msg));
    }
  }

  private toPeerInfo(peer: RegisteredPeer): HubPeerInfo {
    return {
      peerId: peer.peerId,
      hostApp: peer.hostApp,
      documentTitle: peer.documentTitle,
      connectedAt: peer.connectedAt,
      hasCachedSnapshot: Boolean(peer.cachedSnapshot),
    };
  }

  registerPeer(input: {
    peerId: string;
    hostApp: HostApp;
    documentTitle: string;
    socket: HubSocket;
  }): void {
    const existing = this.peers.get(input.peerId);
    this.peers.set(input.peerId, {
      peerId: input.peerId,
      hostApp: input.hostApp,
      documentTitle: input.documentTitle,
      connectedAt: existing?.connectedAt ?? new Date().toISOString(),
      socket: input.socket,
      cachedSnapshot: existing?.cachedSnapshot,
    });
    this.broadcastPeers();
  }

  unregisterSocket(socket: HubSocket): void {
    let removedPeerId: string | null = null;
    for (const [id, peer] of this.peers.entries()) {
      if (peer.socket === socket) {
        this.peers.delete(id);
        removedPeerId = id;
        break;
      }
    }
    if (!removedPeerId) {
      return;
    }

    for (const [rpcId, pending] of this.pendingReads.entries()) {
      if (pending.peerId === removedPeerId) {
        clearTimeout(pending.timer);
        this.pendingReads.delete(rpcId);
        pending.resolve(null);
      }
    }

    for (const [rpcId, pending] of this.pendingActions.entries()) {
      if (pending.peerId === removedPeerId) {
        clearTimeout(pending.timer);
        this.pendingActions.delete(rpcId);
        pending.resolve({ ok: false, error: 'Koneksi dokumen tujuan terputus.' });
      }
    }

    this.broadcastPeers();
  }

  updateSnapshot(peerId: string, snapshot: OfficeContextSnapshot): void {
    const peer = this.peers.get(peerId);
    if (peer) {
      peer.cachedSnapshot = snapshot;
    }
  }

  updatePeerTitle(peerId: string, documentTitle: string): void {
    const trimmed = documentTitle.trim();
    if (!trimmed) {
      return;
    }
    const peer = this.peers.get(peerId);
    if (peer && peer.documentTitle !== trimmed) {
      peer.documentTitle = trimmed;
      this.broadcastPeers();
    }
  }

  listPeers(excludePeerId?: string): HubPeerInfo[] {
    const out: HubPeerInfo[] = [];
    for (const peer of this.peers.values()) {
      if (excludePeerId && peer.peerId === excludePeerId) {
        continue;
      }
      out.push(this.toPeerInfo(peer));
    }
    return out;
  }

  getPeerInfo(peerId: string): HubPeerInfo | undefined {
    const peer = this.peers.get(peerId);
    return peer ? this.toPeerInfo(peer) : undefined;
  }

  broadcastPeers(): void {
    for (const peer of this.peers.values()) {
      this.sendTo(peer.socket, {
        type: 'hub.peers',
        peers: this.listPeers(peer.peerId),
      });
    }
  }

  async readPeerContext(
    peerId: string,
    timeoutMs = 8000,
  ): Promise<{ peer: HubPeerInfo; snapshot: OfficeContextSnapshot; fromCache: boolean } | null> {
    const peer = this.peers.get(peerId);
    if (!peer) {
      return null;
    }

    const rpcId = crypto.randomUUID();
    const liveSnapshot = await new Promise<OfficeContextSnapshot | null>((resolve) => {
      const timer = setTimeout(() => {
        this.pendingReads.delete(rpcId);
        resolve(null);
      }, timeoutMs);

      this.pendingReads.set(rpcId, {
        peerId,
        timer,
        resolve,
      });

      this.sendTo(peer.socket, {
        type: 'hub.read_peer_context',
        rpcId,
      });
    });

    if (liveSnapshot) {
      peer.cachedSnapshot = liveSnapshot;
      return { peer: this.toPeerInfo(peer), snapshot: liveSnapshot, fromCache: false };
    }

    if (peer.cachedSnapshot) {
      return { peer: this.toPeerInfo(peer), snapshot: peer.cachedSnapshot, fromCache: true };
    }

    return null;
  }

  resolvePeerContextResponse(
    rpcId: string,
    payload: { ok: boolean; snapshot?: OfficeContextSnapshot },
  ): void {
    const pending = this.pendingReads.get(rpcId);
    if (!pending) {
      return;
    }
    clearTimeout(pending.timer);
    this.pendingReads.delete(rpcId);
    pending.resolve(payload.ok && payload.snapshot ? payload.snapshot : null);
  }

  notifyActivity(
    targetPeerId: string,
    payload: {
      fromTitle: string;
      fromHostApp: HostApp;
      phase: 'reading' | 'generating' | 'applying' | 'done' | 'error';
      message: string;
    },
  ): void {
    const peer = this.peers.get(targetPeerId);
    if (!peer) {
      return;
    }
    this.sendTo(peer.socket, {
      type: 'hub.activity',
      ...payload,
    });
  }

  async dispatchRemoteProposal(
    targetPeerId: string,
    fromTitle: string,
    fromHostApp: HostApp,
    proposal: PendingEditProposal,
    applyMode: ApplyMode,
    timeoutMs = 25000,
  ): Promise<{ ok: boolean; error?: string; targetTitle?: string }> {
    const peer = this.peers.get(targetPeerId);
    if (!peer) {
      return {
        ok: false,
        error:
          'File tujuan tidak tersambung. Buka file Office tersebut dan aktifkan panel Antigravity di sana.',
      };
    }

    this.notifyActivity(targetPeerId, {
      fromTitle,
      fromHostApp,
      phase: 'applying',
      message: `Menerapkan: ${proposal.summary}`,
    });

    const rpcId = crypto.randomUUID();
    const res = await new Promise<{ ok: boolean; error?: string; targetTitle?: string }>(
      (resolve) => {
        const timer = setTimeout(() => {
          this.pendingActions.delete(rpcId);
          resolve({
            ok: false,
            error: `Timeout menunggu ${peer.documentTitle} mengeksekusi aksi (pastikan sel Excel tidak sedang mode ketik).`,
            targetTitle: peer.documentTitle,
          });
        }, timeoutMs);

        this.pendingActions.set(rpcId, {
          peerId: targetPeerId,
          timer,
          resolve: (r) => resolve({ ...r, targetTitle: peer.documentTitle }),
        });

        this.sendTo(peer.socket, {
          type: 'hub.remote_action',
          rpcId,
          fromTitle,
          proposal,
          applyMode,
        });
      },
    );

    this.notifyActivity(targetPeerId, {
      fromTitle,
      fromHostApp,
      phase: res.ok ? 'done' : 'error',
      message: res.ok
        ? `Selesai diterapkan dari ${fromTitle}`
        : res.error ?? 'Gagal menerapkan perubahan.',
    });

    return res;
  }

  async dispatchRemoteRollback(
    targetPeerId: string,
    proposalId: string,
    timeoutMs = 15000,
  ): Promise<{ ok: boolean; error?: string; targetTitle?: string }> {
    const peer = this.peers.get(targetPeerId);
    if (!peer) {
      return { ok: false, error: 'File tujuan sudah ditutup atau tidak tersambung.' };
    }

    const rpcId = crypto.randomUUID();
    return new Promise((resolve) => {
      const timer = setTimeout(() => {
        this.pendingActions.delete(rpcId);
        resolve({
          ok: false,
          error: `Timeout membatalkan perubahan di ${peer.documentTitle}.`,
          targetTitle: peer.documentTitle,
        });
      }, timeoutMs);

      this.pendingActions.set(rpcId, {
        peerId: targetPeerId,
        timer,
        resolve: (res) => resolve({ ...res, targetTitle: peer.documentTitle }),
      });

      this.sendTo(peer.socket, {
        type: 'hub.remote_rollback',
        rpcId,
        proposalId,
      });
    });
  }

  resolveRemoteActionResult(
    rpcId: string,
    result: { ok: boolean; error?: string },
  ): void {
    const pending = this.pendingActions.get(rpcId);
    if (!pending) {
      return;
    }
    clearTimeout(pending.timer);
    this.pendingActions.delete(rpcId);
    pending.resolve(result);
  }
}
