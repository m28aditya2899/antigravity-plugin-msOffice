import { Fragment, useEffect, useRef, useState, type ReactNode } from 'react';
import { Badge, Button, Text } from '@fluentui/react-components';
import {
  ArrowUndoRegular,
  CheckmarkRegular,
  ChevronDownRegular,
  ChevronRightRegular,
  DismissRegular,
  ShieldLockRegular,
} from '@fluentui/react-icons';
import type { AppLanguage, PendingEditProposal, PermissionOption } from '@antigravity-office/shared';
import { getStrings } from '../i18n.js';

export interface ChatMessageItem {
  id: string;
  role: 'user' | 'assistant' | 'system';
  text: string;
  thought?: string;
  toolCalls?: Array<{ toolCallId: string; title: string; status: string }>;
}

export interface PermissionRequestItem {
  requestId: string;
  title: string;
  toolName: string;
  argsSummary: string;
  options: PermissionOption[];
  resolved?: 'approved' | 'denied';
}

interface ChatStreamProps {
  lang: AppLanguage;
  messages: ChatMessageItem[];
  proposals: PendingEditProposal[];
  permissions: PermissionRequestItem[];
  onApplyProposal: (proposal: PendingEditProposal) => void;
  onRejectProposal: (proposalId: string) => void;
  onRollbackProposal: (proposal: PendingEditProposal) => void;
  onDecidePermission: (requestId: string, optionId: string, approved: boolean) => void;
}

function renderInlineMarkdown(line: string, keyPrefix = ''): ReactNode[] {
  const parts = line.split(/(\*\*[^*]+\*\*|`[^`]+`)/g);
  return parts.map((part, idx) => {
    const key = `${keyPrefix}${idx}`;
    if (part.startsWith('`') && part.endsWith('`') && part.length >= 2) {
      return <code key={key}>{part.slice(1, -1)}</code>;
    }
    if (part.startsWith('**') && part.endsWith('**') && part.length >= 4) {
      return <strong key={key}>{renderInlineMarkdown(part.slice(2, -2), `${key}-b-`)}</strong>;
    }
    return part;
  });
}

function stripStreamingActionBlocks(raw: string): { display: string; executing: boolean } {
  let executing = false;
  let cleaned = raw.replace(/```office-action[\s\S]*?```/gi, '');
  const unclosedOfficeIdx = cleaned.search(/```office-action\b/i);
  if (unclosedOfficeIdx >= 0) {
    cleaned = cleaned.slice(0, unclosedOfficeIdx);
    executing = true;
  } else {
    const unclosedActionJson = cleaned.search(/```json\s*\r?\n\s*\{[\s\S]*"actionType"\s*:/i);
    if (unclosedActionJson >= 0) {
      cleaned = cleaned.slice(0, unclosedActionJson);
      executing = true;
    }
  }
  return { display: cleaned.trim(), executing };
}

function AssistantProse({ text, lang }: { text: string; lang: AppLanguage }) {
  const t = getStrings(lang).chat;
  if (!text) {
    return <span style={{ color: 'var(--ag-muted)' }}>{t.processing}</span>;
  }

  const { display, executing } = stripStreamingActionBlocks(text);
  if (!display && executing) {
    return <span style={{ color: 'var(--ag-muted)' }}>{t.applyingInOffice}</span>;
  }

  const segments = display.split(/(```[\s\S]*?```)/g);
  return (
    <div className="chat-prose">
      {segments.map((seg, sIdx) => {
        if (seg.startsWith('```') && seg.endsWith('```')) {
          const inner = seg.slice(3, -3).replace(/^[a-zA-Z0-9_-]+\r?\n/, '');
          return (
            <pre key={sIdx} className="chat-code-block">
              {inner}
            </pre>
          );
        }

        const lines = seg.split(/\r?\n/);
        return (
          <Fragment key={sIdx}>
            {lines.map((line, lIdx) => {
              const trimmed = line.trim();
              if (!trimmed) {
                return null;
              }
              if (trimmed.startsWith('- ') || trimmed.startsWith('* ')) {
                return (
                  <ul key={lIdx}>
                    <li>{renderInlineMarkdown(trimmed.slice(2))}</li>
                  </ul>
                );
              }
              return <p key={lIdx}>{renderInlineMarkdown(line)}</p>;
            })}
          </Fragment>
        );
      })}
      {executing ? (
        <p style={{ color: 'var(--ag-muted)', fontSize: '12px' }}>
          {t.applyingInOffice}
        </p>
      ) : null}
    </div>
  );
}

function ThoughtSection({ thought, label }: { thought: string; label: string }) {
  const [open, setOpen] = useState(false);
  return (
    <div>
      <button type="button" className="thought-toggle" onClick={() => setOpen((v) => !v)}>
        {open ? <ChevronDownRegular fontSize={14} /> : <ChevronRightRegular fontSize={14} />}
        <span>{label}</span>
      </button>
      {open ? <pre className="thought-box">{thought}</pre> : null}
    </div>
  );
}

export function ChatStream(props: ChatStreamProps) {
  const t = getStrings(props.lang).chat;
  const endRef = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    endRef.current?.scrollIntoView({ behavior: 'smooth', block: 'end' });
  }, [props.messages, props.proposals, props.permissions]);

  return (
    <div className="chat-list">
      {props.messages.map((msg) => {
        if (msg.role === 'user') {
          return (
            <div key={msg.id} className="chat-msg-user">
              {msg.text}
            </div>
          );
        }
        if (msg.role === 'system') {
          return (
            <div key={msg.id} className="chat-msg-system">
              {msg.text}
            </div>
          );
        }
        return (
          <div key={msg.id} className="chat-msg-assistant">
            {msg.thought ? <ThoughtSection thought={msg.thought} label={t.reasoning} /> : null}
            {msg.toolCalls && msg.toolCalls.length > 0 ? (
              <div className="tool-pill-row">
                {msg.toolCalls.map((tc) => (
                  <span key={tc.toolCallId} className="tool-pill">
                    {tc.title} • {tc.status}
                  </span>
                ))}
              </div>
            ) : null}
            <AssistantProse text={msg.text} lang={props.lang} />
          </div>
        );
      })}

      {props.permissions.map((perm) => (
        <div
          key={perm.requestId}
          className="action-card"
          style={{ borderLeft: '3px solid var(--ag-error)' }}
        >
          <div style={{ display: 'flex', alignItems: 'center', gap: '6px' }}>
            <ShieldLockRegular style={{ color: 'var(--ag-error)' }} />
            <Text weight="semibold" size={200}>
              {t.permissionTitle(perm.title)}
            </Text>
          </div>
          <pre className="diff-box">{perm.argsSummary}</pre>
          {!perm.resolved ? (
            <div style={{ display: 'flex', gap: '6px' }}>
              <Button
                size="small"
                appearance="primary"
                icon={<CheckmarkRegular />}
                onClick={() =>
                  props.onDecidePermission(
                    perm.requestId,
                    perm.options[0]?.optionId ?? 'allow',
                    true,
                  )
                }
              >
                {t.allow}
              </Button>
              <Button
                size="small"
                appearance="secondary"
                icon={<DismissRegular />}
                onClick={() => props.onDecidePermission(perm.requestId, 'deny', false)}
              >
                {t.deny}
              </Button>
            </div>
          ) : (
            <Badge appearance="tint" color={perm.resolved === 'approved' ? 'success' : 'danger'}>
              {perm.resolved === 'approved' ? t.allowed : t.denied}
            </Badge>
          )}
        </div>
      ))}

      {props.proposals.map((prop) => {
        const trimmedPreview = prop.diffPreview.trim();
        const isRawJsonPreview =
          trimmedPreview.startsWith('{') || trimmedPreview.startsWith('[');
        const showTextPreview =
          prop.status === 'pending' && Boolean(trimmedPreview) && !isRawJsonPreview;

        return (
          <div
            key={prop.proposalId}
            className="action-card"
            style={{
              borderLeft: '3px solid var(--ag-accent)',
              padding: '8px 10px',
              gap: '6px',
            }}
          >
            <div
              style={{
                display: 'flex',
                justifyContent: 'space-between',
                alignItems: 'center',
                gap: 8,
              }}
            >
              <div style={{ minWidth: 0 }}>
                <Text weight="semibold" size={200} style={{ display: 'block' }}>
                  {prop.summary}
                </Text>
                <Text size={100} style={{ color: 'var(--ag-muted)' }}>
                  {prop.targetRef}
                </Text>
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexShrink: 0 }}>
                <Badge
                  appearance="tint"
                  color={
                    prop.status === 'applied'
                      ? 'success'
                      : prop.status === 'rejected'
                        ? 'danger'
                        : prop.status === 'rolled_back'
                          ? 'warning'
                          : 'brand'
                  }
                >
                  {prop.status === 'applied'
                    ? t.statusApplied
                    : prop.status === 'rolled_back'
                      ? t.statusUndone
                      : prop.status === 'rejected'
                        ? t.statusDeclined
                        : t.statusPreview}
                </Badge>

                {prop.status === 'applied' ? (
                  <Button
                    size="small"
                    appearance="subtle"
                    icon={<ArrowUndoRegular />}
                    onClick={() => props.onRollbackProposal(prop)}
                    title={t.undoTitle}
                  >
                    {t.undoBtn}
                  </Button>
                ) : null}
              </div>
            </div>

            {showTextPreview ? <pre className="diff-box">{prop.diffPreview}</pre> : null}

            {prop.status === 'pending' ? (
              <div style={{ display: 'flex', gap: '6px', flexWrap: 'wrap' }}>
                <Button
                  size="small"
                  appearance="primary"
                  icon={<CheckmarkRegular />}
                  onClick={() => props.onApplyProposal(prop)}
                >
                  {t.applyBtn}
                </Button>
                <Button
                  size="small"
                  appearance="secondary"
                  icon={<DismissRegular />}
                  onClick={() => props.onRejectProposal(prop.proposalId)}
                >
                  {t.declineBtn}
                </Button>
              </div>
            ) : null}
          </div>
        );
      })}

      <div ref={endRef} />
    </div>
  );
}
