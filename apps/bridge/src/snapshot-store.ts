import crypto from 'node:crypto';
import type { DocumentBackupSnapshot, HostApp } from '@antigravity-office/shared';

export class SnapshotStore {
  private readonly maxEntries: number;
  private readonly store = new Map<string, DocumentBackupSnapshot>();

  constructor(maxEntries = 20) {
    this.maxEntries = maxEntries;
  }

  save(input: {
    sessionId: string;
    hostApp: HostApp;
    summary: string;
    data: unknown;
  }): DocumentBackupSnapshot {
    const snapshot: DocumentBackupSnapshot = {
      snapshotId: crypto.randomUUID(),
      sessionId: input.sessionId,
      hostApp: input.hostApp,
      capturedAt: new Date().toISOString(),
      summary: input.summary,
      data: input.data,
    };

    if (this.store.size >= this.maxEntries) {
      const oldestKey = this.store.keys().next().value;
      if (oldestKey) {
        this.store.delete(oldestKey);
      }
    }

    this.store.set(snapshot.snapshotId, snapshot);
    return snapshot;
  }

  get(snapshotId: string): DocumentBackupSnapshot | undefined {
    return this.store.get(snapshotId);
  }

  listBySession(sessionId: string): DocumentBackupSnapshot[] {
    return Array.from(this.store.values()).filter((s) => s.sessionId === sessionId);
  }

  clearSession(sessionId: string): void {
    for (const [id, snap] of this.store.entries()) {
      if (snap.sessionId === sessionId) {
        this.store.delete(id);
      }
    }
  }
}
