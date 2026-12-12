import type {
  ApplyMode,
  HostApp,
  HubPeerInfo,
  OfficeContextSnapshot,
  OfficeRpcRequest,
  OfficeRpcResponse,
  PendingEditProposal,
} from './office.js';

export type AppLanguage = 'en' | 'id';

export interface HealthResponse {
  ok: boolean;
  version: string;
  protocolVersion: number;
  port: number;
  tlsEnabled: boolean;
  agyFound: boolean;
  agyPath?: string;
  officeOnlyMode: boolean;
  sandboxEnabled: boolean;
  language?: AppLanguage;
}

export interface UsageBucket {
  id: string;
  name: string;
  description?: string;
  window: 'weekly' | '5h' | string;
  remainingFraction: number;
  resetTime: string;
}

export interface UsageGroup {
  name: string;
  description?: string;
  buckets: UsageBucket[];
}

export interface UsageResponse {
  status: string;
  rawSummary: string;
  groups: UsageGroup[];
}

export interface AuthStatusResponse {
  authenticated: boolean;
  agyFound: boolean;
  reason?: string;
  usage?: UsageResponse;
}

export interface ModelInfo {
  modelId: string;
  name: string;
}

export interface TierInfo {
  id: string;
  name: string;
  upgradeUri?: string;
}

export interface ConversationSummary {
  id: string;
  title: string;
  updatedAt?: string;
  sizeLabel?: string;
}

export interface ConfigOptionValue {
  value: string;
  name: string;
  description?: string;
}

export interface AcpConfigOption {
  id: string;
  name: string;
  category: string;
  type: string;
  currentValue: string;
  options: ConfigOptionValue[];
}

export type ClientWsMessage =
  | {
      type: 'session.init';
      hostApp: HostApp;
      applyMode: ApplyMode;
      peerId?: string;
      conversationId?: string;
      documentTitle?: string;
      model?: string;
      effort?: string;
    }
  | {
      type: 'session.prompt';
      prompt: string;
      applyMode: ApplyMode;
      context?: OfficeContextSnapshot;
      linkedPeerIds?: string[];
    }
  | {
      type: 'session.set_config';
      configId: string;
      value: string;
    }
  | {
      type: 'session.cancel';
    }
  | {
      type: 'proposal.decision';
      proposalId: string;
      decision: 'apply' | 'reject' | 'rollback';
    }
  | {
      type: 'permission.decision';
      requestId: string;
      optionId: string;
      approved: boolean;
    }
  | {
      type: 'office_rpc.response';
      response: OfficeRpcResponse;
    }
  | {
      type: 'hub.snapshot_update';
      snapshot: OfficeContextSnapshot;
    }
  | {
      type: 'hub.peer_context_response';
      rpcId: string;
      ok: boolean;
      snapshot?: OfficeContextSnapshot;
      error?: string;
    }
  | {
      type: 'hub.execute_remote_proposal';
      rpcId: string;
      targetPeerId: string;
      proposal: PendingEditProposal;
      applyMode: ApplyMode;
    }
  | {
      type: 'hub.rollback_remote';
      rpcId: string;
      targetPeerId: string;
      proposalId: string;
    }
  | {
      type: 'hub.remote_action_result';
      rpcId: string;
      ok: boolean;
      error?: string;
    }
  | {
      type: 'hub.update_peer_meta';
      documentTitle: string;
    };

export interface PermissionOption {
  optionId: string;
  name: string;
  kind?: string;
}

export type ServerWsMessage =
  | {
      type: 'session.ready';
      sessionId: string;
      models: ModelInfo[];
      currentModelId?: string;
      configOptions: AcpConfigOption[];
      tier?: TierInfo;
    }
  | {
      type: 'stream.thought';
      delta: string;
    }
  | {
      type: 'stream.text';
      delta: string;
    }
  | {
      type: 'stream.done';
      stopReason?: string;
    }
  | {
      type: 'stream.error';
      message: string;
    }
  | {
      type: 'tool.call';
      toolCallId: string;
      title: string;
      status: string;
      kind?: string;
    }
  | {
      type: 'permission.request';
      requestId: string;
      title: string;
      toolName: string;
      argsSummary: string;
      options: PermissionOption[];
    }
  | {
      type: 'proposal.created';
      proposal: PendingEditProposal;
    }
  | {
      type: 'office_rpc.request';
      request: OfficeRpcRequest;
    }
  | {
      type: 'hub.peers';
      peers: HubPeerInfo[];
    }
  | {
      type: 'hub.read_peer_context';
      rpcId: string;
    }
  | {
      type: 'hub.remote_action';
      rpcId: string;
      fromTitle: string;
      proposal: PendingEditProposal;
      applyMode: ApplyMode;
    }
  | {
      type: 'hub.remote_rollback';
      rpcId: string;
      proposalId: string;
    }
  | {
      type: 'hub.remote_action_result';
      rpcId: string;
      ok: boolean;
      error?: string;
      targetTitle?: string;
    }
  | {
      type: 'hub.activity';
      fromTitle: string;
      fromHostApp: HostApp;
      phase: 'reading' | 'generating' | 'applying' | 'done' | 'error';
      message: string;
    };
