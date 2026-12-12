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
import type { ApplyMode, HostApp, HubPeerInfo, ModelInfo } from '@antigravity-office/shared';

interface ComposerBarProps {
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
      ? 'Edit Langsung: Aktif (klik untuk ganti ke Preview Diff)'
      : props.applyMode === 'track_changes'
        ? 'Track Changes Word: Aktif (klik untuk ganti ke Preview Diff)'
        : 'Preview Diff: Aktif (klik untuk ganti ke Edit Langsung)';

  const isAutoApply = props.applyMode === 'direct' || props.applyMode === 'track_changes';
  const effortLabel = EFFORT_OPTIONS.find((e) => e.value === props.effort)?.short ?? props.effort;
  const linkedPeers = props.hubPeers.filter((p) => props.linkedPeerIds.includes(p.peerId));

  return (
    <div className="composer-dock">
      <div className="disclaimer-line">Antigravity adalah AI dan dapat membuat kesalahan.</div>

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
                aria-label={`Lepas koneksi ${peer.documentTitle}`}
                title="Putuskan koneksi file ini"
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
            aria-label="Gunakan konteks seluruh dokumen"
            title="Abaikan seleksi"
          >
            <DismissRegular fontSize={14} />
          </button>
        </div>
      ) : null}

      <div className="composer-box">
        <textarea
          className="composer-input"
          aria-label="Tulis pesan untuk Antigravity"
          rows={1}
          placeholder="Tanya Antigravity untuk membantu..."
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
            aria-label="Hentikan"
            title="Hentikan respons"
          >
            <StopRegular fontSize={16} />
          </button>
        ) : (
          <button
            type="button"
            className="send-btn"
            disabled={props.disabled || !props.value.trim()}
            onClick={props.onSend}
            aria-label="Kirim"
            title="Kirim (Enter)"
          >
            <ArrowUpRegular fontSize={16} />
          </button>
        )}
      </div>

      <div className="bottom-bar">
        <div className="bottom-left">
          <Tooltip content="Percakapan baru" relationship="label">
            <button
              type="button"
              className="icon-btn"
              onClick={props.onNewChat}
              aria-label="Percakapan baru"
            >
              <AddRegular fontSize={17} />
            </button>
          </Tooltip>

          <Tooltip content={modeTooltip} relationship="label">
            <button
              type="button"
              className={`icon-btn ${isAutoApply ? 'active' : ''}`}
              onClick={props.onCycleApplyMode}
              aria-label="Ubah mode penerapan edit"
              aria-pressed={isAutoApply}
            >
              <FastForwardRegular fontSize={17} />
            </button>
          </Tooltip>

          <div className="hub-picker-anchor" ref={hubRef}>
            {hubOpen ? (
              <div className="hub-popover" role="dialog" aria-label="Hub Antar File Office">
                <div className="popover-section-label">Hub antar file Office</div>
                {props.hubPeers.length === 0 ? (
                  <div className="hub-empty-tip">
                    Buka file Word, Excel, atau PowerPoint lain dan jalankan panel Antigravity di
                    sana untuk menghubungkannya ke sesi ini.
                  </div>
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
                  ? `${linkedPeers.length} file Office terhubung`
                  : 'Hubungkan file Word / Excel / PowerPoint lain'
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
                aria-label="Hubungkan file Office lain"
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
        </div>

        <div className="model-picker-anchor" ref={pickerRef}>
          {pickerOpen ? (
            <div className="model-popover" role="dialog" aria-label="Pilih Model dan Effort">
              <div className="popover-section-label">Model</div>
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
              <div className="popover-section-label">Tingkat penalaran</div>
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
              <button
                type="button"
                className="popover-footer-btn"
                onClick={() => {
                  setPickerOpen(false);
                  props.onRefreshStatus();
                }}
              >
                <ArrowSyncRegular fontSize={14} />
                <span>Periksa ulang Bridge & Kuota</span>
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
            title="Pilih Model & Effort"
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
