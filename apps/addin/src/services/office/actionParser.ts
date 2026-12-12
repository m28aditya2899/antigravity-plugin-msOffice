import type {
  ApplyMode,
  EditActionType,
  HostApp,
  HubPeerInfo,
  PendingEditProposal,
} from '@antigravity-office/shared';

interface RawOfficeAction {
  actionType?: string;
  targetPeerId?: string;
  summary?: string;
  targetRef?: string;
  content?: string;
  html?: string;
  commentText?: string;
  location?: string;
  rows?: unknown[][];
  replacements?: unknown[];
  target?: string;
  operation?: string;
  sheetName?: string;
  newName?: string;
  freezeRows?: number;
  freezeColumns?: number;
  rangeAddress?: string;
  dataRange?: string;
  chartType?: string;
  title?: string;
  positionCell?: string;
  tableName?: string;
  style?: string;
  hasHeaders?: boolean;
  mode?: string;
  columnIndex?: number;
  ascending?: boolean;
  ruleType?: string;
  operator?: string;
  formula1?: string;
  formula2?: string;
  fillColor?: string;
  fontColor?: string;
  writes?: unknown[];
  slides?: unknown[];
  shapes?: unknown[];
  table?: unknown;
  slideIndex?: number;
  notes?: string;
}

const ALLOWED_ACTIONS = new Set<EditActionType>([
  'word_insert',
  'word_replace_selection',
  'word_replace_all',
  'word_track_changes',
  'word_comment',
  'word_insert_table',
  'word_find_replace',
  'word_header_footer',
  'excel_write_batch',
  'excel_format_range',
  'excel_manage_sheet',
  'excel_create_table',
  'excel_create_chart',
  'excel_clear_or_delete',
  'excel_sort_range',
  'excel_conditional_format',
  'ppt_create_slide',
  'ppt_edit_slides',
  'ppt_delete_slide',
  'ppt_reorder_slides',
  'ppt_update_notes',
  'ppt_add_shapes',
]);

function buildDiffPreview(raw: RawOfficeAction, actionType: EditActionType): string {
  if (actionType.startsWith('word_')) {
    return String(raw.commentText ?? raw.content ?? raw.html ?? raw.summary ?? '');
  }
  if (actionType === 'ppt_update_notes') {
    return String(raw.notes ?? '');
  }
  return JSON.stringify(raw, null, 2);
}

export function extractOfficeActions(
  text: string,
  hostApp: HostApp,
  applyMode: ApplyMode,
  linkedPeers: HubPeerInfo[] = [],
): { cleanedText: string; proposals: PendingEditProposal[] } {
  const proposals: PendingEditProposal[] = [];
  const pattern = /```(?:office-action|json)\s*\r?\n([\s\S]*?)```/gi;

  const cleaned = text
    .replace(pattern, (fullMatch, jsonBody: string) => {
      try {
        const parsed = JSON.parse(jsonBody.trim()) as RawOfficeAction | RawOfficeAction[];
        const items = Array.isArray(parsed) ? parsed : [parsed];
        let parsedAny = false;

        for (const item of items) {
          if (!item || typeof item !== 'object') {
            continue;
          }
          const actionType = item.actionType as EditActionType;
          if (!ALLOWED_ACTIONS.has(actionType)) {
            continue;
          }
          parsedAny = true;

          const { summary, targetRef, targetPeerId, actionType: _at, ...rest } = item;
          const matchedPeer = targetPeerId
            ? linkedPeers.find((p) => p.peerId === targetPeerId)
            : undefined;
          const resolvedHost = matchedPeer?.hostApp ?? hostApp;
          const defaultRef = matchedPeer
            ? `${matchedPeer.hostApp.toUpperCase()} • ${matchedPeer.documentTitle}`
            : hostApp.toUpperCase();

          proposals.push({
            proposalId: crypto.randomUUID(),
            hostApp: resolvedHost,
            applyMode,
            actionType,
            summary: summary?.trim() || `Aksi ${actionType}`,
            targetRef:
              matchedPeer && targetRef?.trim()
                ? `${matchedPeer.documentTitle} (${targetRef.trim()})`
                : targetRef?.trim() || defaultRef,
            targetPeerId: matchedPeer?.peerId ?? targetPeerId,
            targetHostApp: matchedPeer?.hostApp,
            targetDocumentTitle: matchedPeer?.documentTitle,
            diffPreview: buildDiffPreview(item, actionType),
            payload: rest as Record<string, unknown>,
            status: 'pending',
          });
        }

        return parsedAny ? '' : fullMatch;
      } catch {
        return fullMatch;
      }
    })
    .replace(/\n{3,}/g, '\n\n')
    .trim();

  const fallbackText =
    cleaned ||
    (proposals.length > 0
      ? proposals.map((p) => `• ${p.summary}`).join('\n')
      : '');

  return { cleanedText: fallbackText, proposals };
}
