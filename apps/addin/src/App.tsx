import { useCallback, useEffect, useRef, useState } from 'react';
import { FluentProvider, webDarkTheme, webLightTheme } from '@fluentui/react-components';
import type {
  AppLanguage,
  ApplyMode,
  AuthStatusResponse,
  ContextScope,
  EditActionType,
  HealthResponse,
  HostApp,
  HubPeerInfo,
  ModelInfo,
  OfficeRpcRequest,
  PendingEditProposal,
  ServerWsMessage,
  TierInfo,
  UsageResponse,
} from '@antigravity-office/shared';
import { BootSplash } from './components/BootSplash.js';
import { ChatStream, type ChatMessageItem, type PermissionRequestItem } from './components/ChatStream.js';
import { ComposerBar } from './components/ComposerBar.js';
import { HealthGate } from './components/HealthGate.js';
import { WelcomeCanvas } from './components/WelcomeCanvas.js';
import { getStrings, loadStoredLanguage, saveStoredLanguage } from './i18n.js';
import { BridgeClient } from './services/bridgeClient.js';
import { extractOfficeActions } from './services/office/actionParser.js';
import {
  getDocumentTitle,
  getStablePeerId,
  initializeOfficeHost,
  loadSavedDocumentConversationId,
  resolveDocumentTitle,
  saveDocumentConversationId,
  subscribeSelectionChange,
  type OfficeAdapter,
} from './services/office/index.js';
import { BrowserMockAdapter } from './services/office/mockAdapter.js';

function createProposalFromRpc(
  req: OfficeRpcRequest,
  hostApp: HostApp,
  applyMode: ApplyMode,
  lang: AppLanguage,
): PendingEditProposal {
  const tApp = getStrings(lang).app;
  const params = req.params;
  const summary = String(params.summary ?? `Update (${req.method})`);
  let actionType: EditActionType = 'word_replace_selection';
  let targetRef = hostApp.toUpperCase();
  let diffPreview = JSON.stringify(params, null, 2);

  if (req.method === 'word.apply_edit') {
    actionType = (params.actionType as EditActionType) ?? 'word_replace_selection';
    targetRef = actionType === 'word_replace_all' ? tApp.wordDocTarget : tApp.wordSelectionTarget;
    diffPreview = String(params.content ?? '');
  } else if (req.method === 'word.add_comment') {
    actionType = 'word_comment';
    targetRef = tApp.wordCommentTarget;
    diffPreview = String(params.commentText ?? '');
  } else if (req.method === 'excel.write_batch') {
    actionType = 'excel_write_batch';
    targetRef = tApp.excelBatchTarget;
  } else if (req.method === 'excel.manage_sheet') {
    actionType = 'excel_manage_sheet';
    targetRef = tApp.excelSheetPrefix(String(params.sheetName ?? ''));
  } else if (req.method === 'ppt.edit_slides') {
    actionType = (params.actionType as EditActionType) ?? 'ppt_edit_slides';
    targetRef = tApp.pptDeckTarget;
  } else if (req.method === 'ppt.update_notes') {
    actionType = 'ppt_update_notes';
    targetRef = tApp.pptNotesTarget(String(params.slideIndex ?? 1));
    diffPreview = String(params.notes ?? '');
  }

  return {
    proposalId: req.rpcId,
    hostApp,
    applyMode,
    actionType,
    summary,
    targetRef,
    diffPreview,
    payload: params,
    status: 'pending',
  };
}

function getFullScopeForHost(host: HostApp): ContextScope {
  if (host === 'excel') {
    return 'workbook';
  }
  if (host === 'powerpoint') {
    return 'deck';
  }
  return 'full_document';
}

function dedupeBaseModels(raw: ModelInfo[]): ModelInfo[] {
  const seen = new Map<string, ModelInfo>();
  for (const m of raw) {
    const baseId = m.modelId.replace(/-(low|medium|high|xhigh)$/i, '');
    const baseName = m.name.replace(/\s*\((Low|Medium|High|XHigh)\)\s*$/i, '').trim();
    if (!seen.has(baseId)) {
      seen.set(baseId, { modelId: baseId, name: baseName || baseId });
    }
  }
  return Array.from(seen.values());
}

export function App() {
  const bridgeRef = useRef<BridgeClient | null>(null);
  if (!bridgeRef.current) {
    bridgeRef.current = new BridgeClient();
  }
  const bridge = bridgeRef.current;

  const adapterRef = useRef<OfficeAdapter>(new BrowserMockAdapter('word'));
  const [isOfficeHost, setIsOfficeHost] = useState(false);
  const [hostApp, setHostApp] = useState<HostApp>('word');
  const [isDarkTheme, setIsDarkTheme] = useState(true);
  const [lang, setLang] = useState<AppLanguage>(() => loadStoredLanguage());

  const [healthLoading, setHealthLoading] = useState(true);
  const [loginBusy, setLoginBusy] = useState(false);
  const [bootPhase, setBootPhase] = useState<'connecting' | 'auth' | 'session' | 'ready' | 'error'>(
    'connecting',
  );
  const [health, setHealth] = useState<HealthResponse | null>(null);
  const [auth, setAuth] = useState<AuthStatusResponse | null>(null);
  const [healthError, setHealthError] = useState<string | null>(null);

  const [models, setModels] = useState<ModelInfo[]>([]);
  const [selectedModel, setSelectedModel] = useState('gemini-4-neon');
  const [effort, setEffort] = useState('high');
  const [tier, setTier] = useState<TierInfo | undefined>(undefined);
  const [usage, setUsage] = useState<UsageResponse | undefined>(undefined);

  const [applyMode, setApplyMode] = useState<ApplyMode>('direct');
  const [selectionLabel, setSelectionLabel] = useState<string | null>(null);
  const [selectionDismissed, setSelectionDismissed] = useState(false);
  const [sessionReady, setSessionReady] = useState(false);

  const [input, setInput] = useState('');
  const [streaming, setStreaming] = useState(false);
  const [messages, setMessages] = useState<ChatMessageItem[]>([]);
  const [proposals, setProposals] = useState<PendingEditProposal[]>([]);
  const [permissions, setPermissions] = useState<PermissionRequestItem[]>([]);
  const [hubPeers, setHubPeers] = useState<HubPeerInfo[]>([]);
  const [linkedPeerIds, setLinkedPeerIds] = useState<string[]>([]);
  const [remoteActivity, setRemoteActivity] = useState<{
    fromTitle: string;
    fromHostApp: HostApp;
    phase: 'reading' | 'generating' | 'applying' | 'done' | 'error';
    message: string;
  } | null>(null);
  const remoteActivityTimerRef = useRef<number | null>(null);

  const applyModeRef = useRef(applyMode);
  applyModeRef.current = applyMode;
  const hostAppRef = useRef(hostApp);
  hostAppRef.current = hostApp;
  const langRef = useRef(lang);
  langRef.current = lang;
  const latestAssistantTextRef = useRef('');
  const sessionReadyRef = useRef(sessionReady);
  sessionReadyRef.current = sessionReady;
  const selfPeerIdRef = useRef<string>(getStablePeerId());
  const documentTitleRef = useRef<string>(getStrings(lang).app.unsavedTitle.word);
  const hubPeersRef = useRef<HubPeerInfo[]>([]);
  hubPeersRef.current = hubPeers;
  const pendingRemoteCallsRef = useRef(
    new Map<string, { resolve: (res: { ok: boolean; error?: string; targetTitle?: string }) => void }>(),
  );

  const refreshSelectionLabel = useCallback(async () => {
    const label = await adapterRef.current.getSelectionLabel().catch(() => null);
    setSelectionLabel(label);
    if (label) {
      setSelectionDismissed(false);
    }
  }, []);

  const handleOfficeRpcRequest = useCallback(
    async (req: OfficeRpcRequest) => {
      const adapter = adapterRef.current;
      try {
        if (
          req.method === 'word.read_document' ||
          req.method === 'excel.read_workbook' ||
          req.method === 'ppt.read_deck'
        ) {
          const requestedScope = (req.params.scope as ContextScope) ?? 'selection';
          const snapshot = await adapter.readContext(requestedScope);
          bridge.sendWs({
            type: 'office_rpc.response',
            response: { rpcId: req.rpcId, ok: true, result: snapshot },
          });
          return;
        }

        const proposal = createProposalFromRpc(
          req,
          hostAppRef.current,
          applyModeRef.current,
          langRef.current,
        );
        if (applyModeRef.current === 'direct' || applyModeRef.current === 'track_changes') {
          await adapter.applyProposal(proposal, applyModeRef.current);
          proposal.status = 'applied';
          setProposals((prev) => [...prev, proposal]);
          bridge.sendWs({
            type: 'office_rpc.response',
            response: {
              rpcId: req.rpcId,
              ok: true,
              result: { applied: true, mode: applyModeRef.current },
            },
          });
        } else {
          setProposals((prev) => [...prev, proposal]);
          bridge.sendWs({
            type: 'office_rpc.response',
            response: {
              rpcId: req.rpcId,
              ok: true,
              result: {
                queuedForPreview: true,
                proposalId: proposal.proposalId,
                message: 'Queued for user approval.',
              },
            },
          });
        }
      } catch (err) {
        bridge.sendWs({
          type: 'office_rpc.response',
          response: {
            rpcId: req.rpcId,
            ok: false,
            error: err instanceof Error ? err.message : 'Unable to run Office action.',
          },
        });
      }
    },
    [bridge],
  );

  const handleServerMessage = useCallback(
    (msg: ServerWsMessage) => {
      if (msg.type === 'session.ready') {
        setSessionReady(true);
        setBootPhase('ready');
        const modelConfig = msg.configOptions?.find((c) => c.id === 'model');
        if (modelConfig && modelConfig.options.length > 0) {
          setModels(
            modelConfig.options.map((o) => ({ modelId: o.value, name: o.name })),
          );
          if (modelConfig.currentValue) {
            setSelectedModel(modelConfig.currentValue);
          }
        } else if (msg.models.length > 0) {
          setModels(dedupeBaseModels(msg.models));
          if (msg.currentModelId) {
            setSelectedModel(
              msg.currentModelId.replace(/-(low|medium|high|xhigh)$/i, ''),
            );
          }
        }
        const thoughtConfig = msg.configOptions?.find((c) => c.id === 'thought_level');
        if (thoughtConfig?.currentValue) {
          setEffort(thoughtConfig.currentValue);
        }
        if (msg.tier) {
          setTier(msg.tier);
        }
        saveDocumentConversationId(hostAppRef.current, msg.sessionId);
        void adapterRef.current
          .readContext(getFullScopeForHost(hostAppRef.current))
          .then((snapshot) => {
            bridge.sendWs({ type: 'hub.snapshot_update', snapshot });
          })
          .catch(() => {});
        return;
      }

      if (msg.type === 'hub.peers') {
        setHubPeers(msg.peers);
        setLinkedPeerIds((prev) => prev.filter((id) => msg.peers.some((p) => p.peerId === id)));
        return;
      }

      if (msg.type === 'hub.read_peer_context') {
        void (async () => {
          try {
            const snapshot = await adapterRef.current.readContext(
              getFullScopeForHost(hostAppRef.current),
            );
            bridge.sendWs({
              type: 'hub.peer_context_response',
              rpcId: msg.rpcId,
              ok: true,
              snapshot,
            });
          } catch (err) {
            bridge.sendWs({
              type: 'hub.peer_context_response',
              rpcId: msg.rpcId,
              ok: false,
              error: err instanceof Error ? err.message : 'Unable to read document.',
            });
          }
        })();
        return;
      }

      if (msg.type === 'hub.remote_action') {
        void (async () => {
          try {
            await adapterRef.current.applyProposal(msg.proposal, msg.applyMode);
            const suffix = getStrings(langRef.current).app.remoteSummarySuffix(msg.fromTitle);
            setProposals((prev) => [
              ...prev,
              {
                ...msg.proposal,
                summary: `${msg.proposal.summary} ${suffix}`,
                status: 'applied',
              },
            ]);
            bridge.sendWs({
              type: 'hub.remote_action_result',
              rpcId: msg.rpcId,
              ok: true,
            });
            void refreshSelectionLabel();
          } catch (err) {
            bridge.sendWs({
              type: 'hub.remote_action_result',
              rpcId: msg.rpcId,
              ok: false,
              error: err instanceof Error ? err.message : 'Unable to apply remote action.',
            });
          }
        })();
        return;
      }

      if (msg.type === 'hub.remote_rollback') {
        void (async () => {
          try {
            const ok = await adapterRef.current.rollback();
            if (ok) {
              setProposals((prev) =>
                prev.map((p) =>
                  p.proposalId === msg.proposalId ? { ...p, status: 'rolled_back' } : p,
                ),
              );
            }
            bridge.sendWs({
              type: 'hub.remote_action_result',
              rpcId: msg.rpcId,
              ok,
              error: ok ? undefined : 'Undo snapshot is unavailable.',
            });
          } catch (err) {
            bridge.sendWs({
              type: 'hub.remote_action_result',
              rpcId: msg.rpcId,
              ok: false,
              error: err instanceof Error ? err.message : 'Unable to undo change.',
            });
          }
        })();
        return;
      }

      if (msg.type === 'hub.remote_action_result') {
        const pending = pendingRemoteCallsRef.current.get(msg.rpcId);
        if (pending) {
          pendingRemoteCallsRef.current.delete(msg.rpcId);
          pending.resolve({ ok: msg.ok, error: msg.error, targetTitle: msg.targetTitle });
        }
        return;
      }

      if (msg.type === 'hub.activity') {
        if (remoteActivityTimerRef.current !== null) {
          clearTimeout(remoteActivityTimerRef.current);
          remoteActivityTimerRef.current = null;
        }
        if (msg.phase === 'done') {
          setRemoteActivity({
            fromTitle: msg.fromTitle,
            fromHostApp: msg.fromHostApp,
            phase: 'done',
            message: msg.message,
          });
          remoteActivityTimerRef.current = window.setTimeout(() => {
            setRemoteActivity(null);
            remoteActivityTimerRef.current = null;
          }, 1200);
        } else if (msg.phase === 'error') {
          setRemoteActivity({
            fromTitle: msg.fromTitle,
            fromHostApp: msg.fromHostApp,
            phase: 'error',
            message: msg.message,
          });
          remoteActivityTimerRef.current = window.setTimeout(() => {
            setRemoteActivity(null);
            remoteActivityTimerRef.current = null;
          }, 4000);
        } else {
          setRemoteActivity({
            fromTitle: msg.fromTitle,
            fromHostApp: msg.fromHostApp,
            phase: msg.phase,
            message: msg.message,
          });
        }
        return;
      }

      if (msg.type === 'stream.thought') {
        setMessages((prev) => {
          const last = prev[prev.length - 1];
          if (last && last.role === 'assistant') {
            return [
              ...prev.slice(0, -1),
              { ...last, thought: `${last.thought ?? ''}${msg.delta}` },
            ];
          }
          return [
            ...prev,
            { id: crypto.randomUUID(), role: 'assistant', text: '', thought: msg.delta },
          ];
        });
        return;
      }

      if (msg.type === 'stream.text') {
        latestAssistantTextRef.current += msg.delta;
        setMessages((prev) => {
          const last = prev[prev.length - 1];
          if (last && last.role === 'assistant') {
            return [...prev.slice(0, -1), { ...last, text: `${last.text}${msg.delta}` }];
          }
          return [...prev, { id: crypto.randomUUID(), role: 'assistant', text: msg.delta }];
        });
        return;
      }

      if (msg.type === 'tool.call') {
        setMessages((prev) => {
          const last = prev[prev.length - 1];
          const tc = { toolCallId: msg.toolCallId, title: msg.title, status: msg.status };
          if (last && last.role === 'assistant') {
            const existing = last.toolCalls ?? [];
            const idx = existing.findIndex((t) => t.toolCallId === msg.toolCallId);
            const nextTools =
              idx >= 0
                ? existing.map((t, i) => (i === idx ? tc : t))
                : [...existing, tc];
            return [...prev.slice(0, -1), { ...last, toolCalls: nextTools }];
          }
          return [
            ...prev,
            { id: crypto.randomUUID(), role: 'assistant', text: '', toolCalls: [tc] },
          ];
        });
        return;
      }

      if (msg.type === 'permission.request') {
        setPermissions((prev) => [...prev, msg]);
        return;
      }

      if (msg.type === 'office_rpc.request') {
        void handleOfficeRpcRequest(msg.request);
        return;
      }

      if (msg.type === 'stream.done') {
        setStreaming(false);
        const fullText = latestAssistantTextRef.current;
        latestAssistantTextRef.current = '';
        if (fullText) {
          const { cleanedText, proposals: parsedProposals } = extractOfficeActions(
            fullText,
            hostAppRef.current,
            applyModeRef.current,
            hubPeersRef.current,
          );
          if (parsedProposals.length > 0) {
            setMessages((prev) => {
              const last = prev[prev.length - 1];
              if (last && last.role === 'assistant') {
                return [...prev.slice(0, -1), { ...last, text: cleanedText }];
              }
              return prev;
            });

            void (async () => {
              for (const prop of parsedProposals) {
                const isRemote =
                  Boolean(prop.targetPeerId) && prop.targetPeerId !== selfPeerIdRef.current;

                if (
                  applyModeRef.current === 'direct' ||
                  applyModeRef.current === 'track_changes'
                ) {
                  try {
                    if (isRemote && prop.targetPeerId) {
                      const rpcId = crypto.randomUUID();
                      const res = await new Promise<{
                        ok: boolean;
                        error?: string;
                        targetTitle?: string;
                      }>((resolve) => {
                        pendingRemoteCallsRef.current.set(rpcId, { resolve });
                        bridge.sendWs({
                          type: 'hub.execute_remote_proposal',
                          rpcId,
                          targetPeerId: prop.targetPeerId!,
                          proposal: prop,
                          applyMode: applyModeRef.current,
                        });
                      });
                      if (!res.ok) {
                        throw new Error(
                          res.error ?? getStrings(langRef.current).app.applyLinkedError,
                        );
                      }
                    } else {
                      await adapterRef.current.applyProposal(prop, applyModeRef.current);
                    }
                    prop.status = 'applied';
                  } catch (err) {
                    const errText = err instanceof Error ? err.message : String(err);
                    setMessages((prev) => [
                      ...prev,
                      {
                        id: crypto.randomUUID(),
                        role: 'system',
                        text: getStrings(langRef.current).app.applyErrorPrefix(
                          prop.summary,
                          errText,
                        ),
                      },
                    ]);
                  }
                }
                setProposals((prev) => [...prev, prop]);
              }
              void refreshSelectionLabel();
            })();
          }
        }
        return;
      }

      if (msg.type === 'stream.error') {
        setStreaming(false);
        if (!sessionReadyRef.current) {
          setHealthError(msg.message);
          setBootPhase('error');
          return;
        }
        setMessages((prev) => [
          ...prev,
          { id: crypto.randomUUID(), role: 'system', text: `Error: ${msg.message}` },
        ]);
      }
    },
    [handleOfficeRpcRequest],
  );

  const checkHealthAndConnect = useCallback(
    async (activeHost: HostApp) => {
      setHealthLoading(true);
      setHealthError(null);
      setBootPhase('connecting');
      try {
        const h = await bridge.getHealth();
        setHealth(h);
        if (h.language === 'en' || h.language === 'id') {
          setLang(h.language);
          saveStoredLanguage(h.language);
        }
        if (!h.agyFound) {
          setAuth({ authenticated: false, agyFound: false });
          setBootPhase('error');
          return;
        }

        setBootPhase('auth');
        const a = await bridge.getAuthStatus();
        setAuth(a);
        if (a.usage) {
          setUsage(a.usage);
        }
        if (!a.authenticated) {
          setBootPhase('error');
          return;
        }

        setBootPhase('session');
        await bridge.connectWs(() => {
          const savedConvId = loadSavedDocumentConversationId(activeHost);
          bridge.sendWs({
            type: 'session.init',
            hostApp: activeHost,
            applyMode: applyModeRef.current,
            peerId: selfPeerIdRef.current,
            documentTitle: documentTitleRef.current,
            conversationId: savedConvId,
            model: selectedModel,
            effort,
          });
        });
      } catch (err) {
        setHealthError(
          err instanceof Error ? err.message : getStrings(langRef.current).app.connectError,
        );
        setBootPhase('error');
      } finally {
        setHealthLoading(false);
      }
    },
    [bridge, effort, selectedModel],
  );

  useEffect(() => {
    document.documentElement.lang = lang;
  }, [lang]);

  useEffect(() => {
    const unsubWs = bridge.onMessage(handleServerMessage);
    let unsubSelection = () => {};

    const syncDocumentTitle = async () => {
      const resolved = await resolveDocumentTitle(hostAppRef.current, langRef.current);
      if (resolved && resolved !== documentTitleRef.current) {
        documentTitleRef.current = resolved;
        if (sessionReadyRef.current) {
          try {
            bridge.sendWs({ type: 'hub.update_peer_meta', documentTitle: resolved });
          } catch {
            // ignore
          }
        }
      }
    };

    const handleFocus = () => {
      void syncDocumentTitle();
    };
    window.addEventListener('focus', handleFocus);
    const titleTimer = window.setInterval(() => {
      void syncDocumentTitle();
    }, 10_000);

    void initializeOfficeHost().then(async (info) => {
      adapterRef.current = info.adapter;
      setIsOfficeHost(info.isOfficeHost);
      setHostApp(info.hostApp);
      setIsDarkTheme(info.isDarkTheme);
      documentTitleRef.current = await resolveDocumentTitle(info.hostApp, langRef.current);
      void refreshSelectionLabel();
      unsubSelection = subscribeSelectionChange(() => {
        void refreshSelectionLabel();
        void syncDocumentTitle();
      });
      void checkHealthAndConnect(info.hostApp);
    });

    return () => {
      window.removeEventListener('focus', handleFocus);
      clearInterval(titleTimer);
      unsubWs();
      unsubSelection();
      bridge.disconnect();
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const handleChangeLang = (nextLang: AppLanguage) => {
    const saved = saveStoredLanguage(nextLang);
    setLang(saved);
    void bridge.setLanguage(saved).catch(() => {});
  };

  const handleLogin = async () => {
    setLoginBusy(true);
    setHealthError(null);
    try {
      const res = await bridge.triggerLogin();
      if (!res.ok) {
        setHealthError(res.message);
      }
      await checkHealthAndConnect(hostApp);
    } catch (err) {
      setHealthError(
        err instanceof Error ? err.message : getStrings(langRef.current).app.signInError,
      );
    } finally {
      setLoginBusy(false);
    }
  };

  const handleSendPrompt = async (promptText: string) => {
    const trimmed = promptText.trim();
    if (!trimmed || streaming) {
      return;
    }
    setInput('');
    setStreaming(true);
    latestAssistantTextRef.current = '';
    setMessages((prev) => [
      ...prev,
      { id: crypto.randomUUID(), role: 'user', text: trimmed },
      { id: crypto.randomUUID(), role: 'assistant', text: '' },
    ]);

    try {
      const context = await adapterRef.current.readContext(getFullScopeForHost(hostApp));
      const focusHint =
        selectionLabel && !selectionDismissed
          ? `[Fokus kursor pengguna saat ini: ${selectionLabel}]\n`
          : '';
      bridge.sendWs({
        type: 'session.prompt',
        prompt: `${focusHint}${trimmed}`,
        applyMode,
        context,
        linkedPeerIds,
      });
    } catch (err) {
      setStreaming(false);
      setMessages((prev) => [
        ...prev,
        {
          id: crypto.randomUUID(),
          role: 'system',
          text: err instanceof Error ? err.message : getStrings(langRef.current).app.readContextError,
        },
      ]);
    }
  };

  const handleCycleApplyMode = () => {
    setApplyMode((prev) => {
      if (hostApp === 'word') {
        if (prev === 'direct') return 'track_changes';
        if (prev === 'track_changes') return 'preview';
        return 'direct';
      }
      return prev === 'direct' ? 'preview' : 'direct';
    });
  };

  const handleNewChat = () => {
    setMessages([]);
    setProposals([]);
    setPermissions([]);
    setStreaming(false);
    if (sessionReady) {
      bridge.sendWs({
        type: 'session.init',
        hostApp,
        applyMode,
        peerId: selfPeerIdRef.current,
        documentTitle: documentTitleRef.current,
        model: selectedModel,
        effort,
      });
    }
  };

  const handleSwitchMockHost = (nextHost: HostApp) => {
    adapterRef.current = new BrowserMockAdapter(nextHost);
    documentTitleRef.current = getDocumentTitle(nextHost, lang);
    setHostApp(nextHost);
    if (nextHost !== 'word' && applyMode === 'track_changes') {
      setApplyMode('direct');
    }
    void refreshSelectionLabel();
    if (sessionReady) {
      bridge.sendWs({
        type: 'session.init',
        hostApp: nextHost,
        applyMode,
        peerId: selfPeerIdRef.current,
        documentTitle: documentTitleRef.current,
        model: selectedModel,
        effort,
      });
    }
  };

  const t = getStrings(lang);
  const visibleSelection = selectionDismissed ? null : selectionLabel;
  const bootLabel =
    bootPhase === 'connecting'
      ? t.boot.connecting
      : bootPhase === 'auth'
        ? t.boot.auth
        : t.boot.session;

  return (
    <FluentProvider theme={isDarkTheme ? webDarkTheme : webLightTheme}>
      <div className="pane-shell" data-theme={isDarkTheme ? 'dark' : 'light'}>
        {!isOfficeHost ? (
          <div className="mock-host-bar">
            <span>{t.app.previewBar}</span>
            {(['word', 'excel', 'powerpoint'] as HostApp[]).map((h) => (
              <button
                key={h}
                type="button"
                className={`mock-host-btn ${hostApp === h ? 'active' : ''}`}
                onClick={() => handleSwitchMockHost(h)}
              >
                {t.app.simHostLabel[h]}
              </button>
            ))}
          </div>
        ) : null}

        {bootPhase === 'error' ? (
          <HealthGate
            lang={lang}
            onChangeLang={handleChangeLang}
            loading={healthLoading}
            loginBusy={loginBusy}
            health={health}
            auth={auth}
            error={healthError}
            onRetry={() => void checkHealthAndConnect(hostApp)}
            onLogin={() => void handleLogin()}
          />
        ) : bootPhase !== 'ready' ? (
          <BootSplash label={bootLabel} />
        ) : (
          <div className="chat-ready-enter">
            <main className="pane-main">
              {messages.length === 0 && proposals.length === 0 ? (
                <WelcomeCanvas
                  lang={lang}
                  hostApp={hostApp}
                  disabled={!sessionReady || streaming}
                  tier={tier}
                  usage={usage}
                  onSelectSkill={(p) => void handleSendPrompt(p)}
                />
              ) : (
                <ChatStream
                  lang={lang}
                  messages={messages}
                  proposals={proposals}
                  permissions={permissions}
                  onApplyProposal={async (prop) => {
                    const isRemote =
                      Boolean(prop.targetPeerId) && prop.targetPeerId !== selfPeerIdRef.current;
                    try {
                      if (isRemote && prop.targetPeerId) {
                        const rpcId = crypto.randomUUID();
                        const res = await new Promise<{ ok: boolean; error?: string }>((resolve) => {
                          pendingRemoteCallsRef.current.set(rpcId, { resolve });
                          bridge.sendWs({
                            type: 'hub.execute_remote_proposal',
                            rpcId,
                            targetPeerId: prop.targetPeerId!,
                            proposal: prop,
                            applyMode,
                          });
                        });
                        if (!res.ok) {
                          throw new Error(res.error ?? t.app.applyLinkedError);
                        }
                      } else {
                        await adapterRef.current.applyProposal(prop, applyMode);
                      }
                      setProposals((prev) =>
                        prev.map((p) =>
                          p.proposalId === prop.proposalId ? { ...p, status: 'applied' } : p,
                        ),
                      );
                      void refreshSelectionLabel();
                    } catch (err) {
                      const errText = err instanceof Error ? err.message : String(err);
                      setMessages((prev) => [
                        ...prev,
                        {
                          id: crypto.randomUUID(),
                          role: 'system',
                          text: t.app.applyErrorPrefix(prop.summary, errText),
                        },
                      ]);
                    }
                  }}
                  onRejectProposal={(proposalId) => {
                    setProposals((prev) =>
                      prev.map((p) =>
                        p.proposalId === proposalId ? { ...p, status: 'rejected' } : p,
                      ),
                    );
                  }}
                  onRollbackProposal={async (prop) => {
                    const isRemote =
                      Boolean(prop.targetPeerId) && prop.targetPeerId !== selfPeerIdRef.current;
                    let ok = false;
                    if (isRemote && prop.targetPeerId) {
                      const rpcId = crypto.randomUUID();
                      const res = await new Promise<{ ok: boolean; error?: string }>((resolve) => {
                        pendingRemoteCallsRef.current.set(rpcId, { resolve });
                        bridge.sendWs({
                          type: 'hub.rollback_remote',
                          rpcId,
                          targetPeerId: prop.targetPeerId!,
                          proposalId: prop.proposalId,
                        });
                      });
                      ok = res.ok;
                    } else {
                      ok = await adapterRef.current.rollback();
                    }
                    if (ok) {
                      setProposals((prev) =>
                        prev.map((p) =>
                          p.proposalId === prop.proposalId ? { ...p, status: 'rolled_back' } : p,
                        ),
                      );
                    }
                  }}
                  onDecidePermission={(requestId, optionId, approved) => {
                    setPermissions((prev) =>
                      prev.map((p) =>
                        p.requestId === requestId
                          ? { ...p, resolved: approved ? 'approved' : 'denied' }
                          : p,
                      ),
                    );
                    bridge.sendWs({ type: 'permission.decision', requestId, optionId, approved });
                  }}
                />
              )}
            </main>

            {remoteActivity ? (
              <div className={`hub-activity-banner phase-${remoteActivity.phase}`} role="status">
                <div className="hub-activity-top">
                  <span className="hub-activity-dot" />
                  <span className={`host-tag host-${remoteActivity.fromHostApp}`}>
                    {remoteActivity.fromHostApp === 'excel'
                      ? 'XL'
                      : remoteActivity.fromHostApp === 'word'
                        ? 'WD'
                        : 'PP'}
                  </span>
                  <span className="hub-activity-title">{remoteActivity.fromTitle}</span>
                </div>
                <div className="hub-activity-msg">{remoteActivity.message}</div>
                {remoteActivity.phase !== 'done' && remoteActivity.phase !== 'error' ? (
                  <div className="hub-activity-progress">
                    <div className="hub-activity-progress-fill" />
                  </div>
                ) : null}
              </div>
            ) : null}

            <ComposerBar
              lang={lang}
              onChangeLang={handleChangeLang}
              hostApp={hostApp}
              value={input}
              onChange={setInput}
              onSend={() => void handleSendPrompt(input)}
              onStop={() => {
                bridge.sendWs({ type: 'session.cancel' });
                setStreaming(false);
              }}
              streaming={streaming}
              disabled={!sessionReady}
              selectionLabel={visibleSelection}
              onClearSelection={() => setSelectionDismissed(true)}
              applyMode={applyMode}
              onCycleApplyMode={handleCycleApplyMode}
              onNewChat={handleNewChat}
              models={models}
              selectedModel={selectedModel}
              onSelectModel={(modelId) => {
                setSelectedModel(modelId);
                if (sessionReady) {
                  bridge.sendWs({ type: 'session.set_config', configId: 'model', value: modelId });
                }
              }}
              effort={effort}
              onSelectEffort={(nextEffort) => {
                setEffort(nextEffort);
                if (sessionReady) {
                  bridge.sendWs({
                    type: 'session.set_config',
                    configId: 'thought_level',
                    value: nextEffort,
                  });
                }
              }}
              onRefreshStatus={() => void checkHealthAndConnect(hostApp)}
              hubPeers={hubPeers}
              linkedPeerIds={linkedPeerIds}
              onToggleLinkPeer={(peerId) => {
                setLinkedPeerIds((prev) =>
                  prev.includes(peerId)
                    ? prev.filter((id) => id !== peerId)
                    : [...prev, peerId],
                );
              }}
            />
          </div>
        )}
      </div>
    </FluentProvider>
  );
}
