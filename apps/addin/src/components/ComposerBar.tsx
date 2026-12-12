import { useEffect, useRef, useState } from 'react';
import { Tooltip } from '@fluentui/react-components';
import {
  AddRegular,
  ArrowSyncRegular,
  ArrowUpRegular,
  CheckmarkRegular,
  ChevronUpRegular,
  DismissRegular,
  FastForwardRegular,
  LinkRegular,
  StopRegular,
} from '@fluentui/react-icons';
import type {
  AppLanguage,
  ApplyMode,
  HostApp,
  HubPeerInfo,
  ModelInfo,
} from '@antigravity-office/shared';
import { getStrings } from '../i18n.js';

interface ComposerBarProps {
  lang: AppLanguage;
  onChangeLang: (lang: AppLanguage) => void;
  hostApp: HostApp;
  value: string;
  onChange: (val: string) => void;
  onSend: () => void;
  onStop: () => void;
  streaming: boolean;
  disabled: boolean;
  selectionLabel: string | null;
  onClearSelection: () => void;
  applyMode: ApplyMode;
  onCycleApplyMode: () => void;
  onNewChat: () => void;
  models: ModelInfo[];
  selectedModel: string;
  onSelectModel: (modelId: string) => void;
  effort: string;
  onSelectEffort: (effort: string) => void;
  onRefreshStatus: () => void;
  hubPeers: HubPeerInfo[];
  linkedPeerIds: string[];
  onToggleLinkPeer: (peerId: string) => void;
}

const EFFORT_OPTIONS = [
  { value: 'low', short: 'Low' },
  { value: 'medium', short: 'Med' },
  { value: 'high', short: 'High' },
  { value: 'xhigh', short: 'Extra' },
];

const LANGUAGE_OPTIONS: Array<{ value: AppLanguage; label: string }> = [
  { value: 'en', label: 'English' },
  { value: 'id', label: 'Bahasa Indonesia' },
];

const HOST_SHORT: Record<HostApp, string> = {
  excel: 'XL',
  word: 'WD',
  powerpoint: 'PP',
};

const HOST_FULL_NAME: Record<HostApp, string> = {
  excel: 'Excel',
  word: 'Word',
  powerpoint: 'PowerPoint',
};

function formatCompactModelName(models: ModelInfo[], selectedModel: string): string {
  const found = models.find((m) => m.modelId === selectedModel)?.name ?? selectedModel;
  return found.replace(/\s*\([^)]*\)\s*$/, '').trim() || 'Gemini 4 Neon';
}

export function ComposerBar(props: ComposerBarProps) {
  const t = getStrings(props.lang).composer;
  const [pickerOpen, setPickerOpen] = useState(false);
  const [hubOpen, setHubOpen] = useState(false);
  const pickerRef = useRef<HTMLDivElement | null>(null);
  const hubRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    if (!pickerOpen && !hubOpen) {
      return;
    }
    const handleMouseDown = (e: MouseEvent) => {
      const target = e.target as Node;
      if (pickerOpen && pickerRef.current && !pickerRef.current.contains(target)) {
        setPickerOpen(false);
      }
      if (hubOpen && hubRef.current && !hubRef.current.contains(target)) {
        setHubOpen(false);
      }
    };
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setPickerOpen(false);
        setHubOpen(false);
      }
    };
    document.addEventListener('mousedown', handleMouseDown);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleMouseDown);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, [pickerOpen, hubOpen]);

  const modeTooltip =
    props.applyMode === 'direct'
      ? t.modeDirect
      : props.applyMode === 'track_changes'
        ? t.modeTrackChanges
        : t.modePreview;

  const isAutoApply = props.applyMode === 'direct' || props.applyMode === 'track_changes';
  const effortLabel = EFFORT_OPTIONS.find((e) => e.value === props.effort)?.short ?? props.effort;
  const linkedPeers = props.hubPeers.filter((p) => props.linkedPeerIds.includes(p.peerId));

  return (
    <div className="composer-dock">
      <div className="disclaimer-line">{t.disclaimer}</div>

      {linkedPeers.length > 0 ? (
        <div className="linked-peers-row">
          {linkedPeers.map((peer) => (
            <div
              key={peer.peerId}
              className="linked-peer-chip"
              title={`${HOST_FULL_NAME[peer.hostApp]}: ${peer.documentTitle}`}
            >
              <span className={`host-tag host-${peer.hostApp}`}>{HOST_SHORT[peer.hostApp]}</span>
              <span className="linked-peer-title">{peer.documentTitle}</span>
              <button
                type="button"
                className="selection-pill-clear"
                onClick={() => props.onToggleLinkPeer(peer.peerId)}
                aria-label={t.removeLinkedFile(peer.documentTitle)}
                title={t.disconnectFileTitle}
              >
                <DismissRegular fontSize={12} />
              </button>
            </div>
          ))}
        </div>
      ) : null}

      {props.selectionLabel ? (
        <div className="selection-pill">
          <span
            style={{
              overflow: 'hidden',
              textOverflow: 'ellipsis',
              whiteSpace: 'nowrap',
            }}
          >
            {props.selectionLabel}
          </span>
          <button
            type="button"
            className="selection-pill-clear"
            onClick={props.onClearSelection}
            aria-label={t.useFullDocAria}
            title={t.ignoreSelectionTitle}
          >
            <DismissRegular fontSize={14} />
          </button>
        </div>
      ) : null}

      <div className="composer-box">
        <textarea
          className="composer-input"
          aria-label={t.inputAria}
          rows={1}
          placeholder={t.inputPlaceholder}
          value={props.value}
          disabled={props.disabled}
          onChange={(e) => {
            props.onChange(e.target.value);
            e.target.style.height = 'auto';
            e.target.style.height = `${Math.min(e.target.scrollHeight, 130)}px`;
          }}
          onKeyDown={(e) => {
            if (e.key === 'Enter' && !e.shiftKey) {
              e.preventDefault();
              if (!props.streaming && !props.disabled && props.value.trim()) {
                props.onSend();
              }
            }
          }}
        />

        {props.streaming ? (
          <button
            type="button"
            className="send-btn"
            onClick={props.onStop}
            aria-label={t.stopAria}
            title={t.stopTitle}
          >
            <StopRegular fontSize={16} />
          </button>
        ) : (
          <button
            type="button"
            className="send-btn"
            disabled={props.disabled || !props.value.trim()}
            onClick={props.onSend}
            aria-label={t.sendAria}
            title={t.sendTitle}
          >
            <ArrowUpRegular fontSize={16} />
          </button>
        )}
      </div>

      <div className="bottom-bar">
        <div className="bottom-left">
          <Tooltip content={t.newChat} relationship="label">
            <button
              type="button"
              className="icon-btn"
              onClick={props.onNewChat}
              aria-label={t.newChat}
            >
              <AddRegular fontSize={17} />
            </button>
          </Tooltip>

          <Tooltip content={modeTooltip} relationship="label">
            <button
              type="button"
              className={`icon-btn ${isAutoApply ? 'active' : ''}`}
              onClick={props.onCycleApplyMode}
              aria-label={t.changeApplyModeAria}
              aria-pressed={isAutoApply}
            >
              <FastForwardRegular fontSize={17} />
            </button>
          </Tooltip>

          <div className="hub-picker-anchor" ref={hubRef}>
            {hubOpen ? (
              <div className="hub-popover" role="dialog" aria-label={t.hubDialogAria}>
                <div className="popover-section-label">{t.hubTitle}</div>
                {props.hubPeers.length === 0 ? (
                  <div className="hub-empty-tip">{t.hubEmptyTip}</div>
                ) : (
                  <div className="model-popover-list">
                    {props.hubPeers.map((peer) => {
                      const linked = props.linkedPeerIds.includes(peer.peerId);
                      return (
                        <button
                          key={peer.peerId}
                          type="button"
                          className={`model-row ${linked ? 'active' : ''}`}
                          onClick={() => props.onToggleLinkPeer(peer.peerId)}
                          title={`${HOST_FULL_NAME[peer.hostApp]}: ${peer.documentTitle}`}
                        >
                          <span style={{ display: 'inline-flex', alignItems: 'center', gap: 6, minWidth: 0 }}>
                            <span className={`host-tag host-${peer.hostApp}`}>
                              {HOST_SHORT[peer.hostApp]}
                            </span>
                            <span className="model-row-name">{peer.documentTitle}</span>
                          </span>
                          {linked ? <CheckmarkRegular fontSize={13} /> : null}
                        </button>
                      );
                    })}
                  </div>
                )}
              </div>
            ) : null}

            <Tooltip
              content={
                linkedPeers.length > 0
                  ? t.hubConnectedTooltip(linkedPeers.length)
                  : t.hubConnectTooltip
              }
              relationship="label"
            >
              <button
                type="button"
                className={`icon-btn ${linkedPeers.length > 0 ? 'active' : ''}`}
                onClick={() => {
                  setPickerOpen(false);
                  setHubOpen((v) => !v);
                }}
                aria-label={t.hubConnectAria}
                aria-expanded={hubOpen}
                style={{ position: 'relative' }}
              >
                <LinkRegular fontSize={17} />
                {props.hubPeers.length > 0 ? (
                  <span className="hub-count-dot">{props.hubPeers.length}</span>
                ) : null}
              </button>
            </Tooltip>
          </div>

          <Tooltip content={t.langToggleTitle} relationship="label">
            <button
              type="button"
              className="lang-pill-btn"
              onClick={() => props.onChangeLang(props.lang === 'en' ? 'id' : 'en')}
              aria-label={t.langToggleTitle}
            >
              {props.lang.toUpperCase()}
            </button>
          </Tooltip>
        </div>

        <div className="model-picker-anchor" ref={pickerRef}>
          {pickerOpen ? (
            <div className="model-popover" role="dialog" aria-label={t.modelDialogAria}>
              <div className="popover-section-label">{t.modelLabel}</div>
              <div className="model-popover-list">
                {props.models.map((m) => {
                  const active = m.modelId === props.selectedModel;
                  return (
                    <button
                      key={m.modelId}
                      type="button"
                      className={`model-row ${active ? 'active' : ''}`}
                      onClick={() => {
                        props.onSelectModel(m.modelId);
                        setPickerOpen(false);
                      }}
                    >
                      <span className="model-row-name">{m.name}</span>
                      {active ? <CheckmarkRegular fontSize={13} /> : null}
                    </button>
                  );
                })}
              </div>

              <div className="popover-divider" />
              <div className="popover-section-label">{t.reasoningLabel}</div>
              <div className="effort-segment">
                {EFFORT_OPTIONS.map((opt) => (
                  <button
                    key={opt.value}
                    type="button"
                    className={`effort-btn ${props.effort === opt.value ? 'active' : ''}`}
                    onClick={() => props.onSelectEffort(opt.value)}
                  >
                    {opt.short}
                  </button>
                ))}
              </div>

              <div className="popover-divider" />
              <div className="popover-section-label">{t.languageLabel}</div>
              <div className="lang-segment" role="group" aria-label={t.languageLabel}>
                {LANGUAGE_OPTIONS.map((opt) => (
                  <button
                    key={opt.value}
                    type="button"
                    className={`effort-btn ${props.lang === opt.value ? 'active' : ''}`}
                    aria-pressed={props.lang === opt.value}
                    onClick={() => props.onChangeLang(opt.value)}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>

              <div className="popover-divider" />
              <button
                type="button"
                className="popover-footer-btn"
                onClick={() => {
                  setPickerOpen(false);
                  props.onRefreshStatus();
                }}
              >
                <ArrowSyncRegular fontSize={14} />
                <span>{t.refreshConnection}</span>
              </button>
            </div>
          ) : null}

          <button
            type="button"
            className="model-trigger"
            onClick={() => {
              setHubOpen(false);
              setPickerOpen((v) => !v);
            }}
            aria-expanded={pickerOpen}
            title={t.modelTriggerTitle}
          >
            <span>{formatCompactModelName(props.models, props.selectedModel)}</span>
            <span className="model-effort-muted">{effortLabel}</span>
            <ChevronUpRegular
              fontSize={12}
              style={{
                color: 'var(--ag-muted)',
                transform: pickerOpen ? 'rotate(180deg)' : 'none',
                transition: 'transform 0.14s ease',
              }}
            />
          </button>
        </div>
      </div>
    </div>
  );
}
