export type HostApp = 'word' | 'excel' | 'powerpoint';

export type ApplyMode = 'preview' | 'direct' | 'track_changes';

export type ContextScope = 'selection' | 'full_document' | 'workbook' | 'deck';

export interface OfficeContextSnapshot {
  hostApp: HostApp;
  scope: ContextScope;
  documentTitle?: string;
  addressOrSectionRef?: string;
  content: string;
  truncated?: boolean;
  tokenEstimate: number;
  metadata?: Record<string, unknown>;
}

export type EditActionType =
  | 'word_insert'
  | 'word_replace_selection'
  | 'word_replace_all'
  | 'word_track_changes'
  | 'word_comment'
  | 'word_insert_table'
  | 'word_find_replace'
  | 'word_header_footer'
  | 'excel_write_batch'
  | 'excel_format_range'
  | 'excel_manage_sheet'
  | 'excel_create_table'
  | 'excel_create_chart'
  | 'excel_clear_or_delete'
  | 'excel_sort_range'
  | 'excel_conditional_format'
  | 'ppt_create_slide'
  | 'ppt_edit_slides'
  | 'ppt_delete_slide'
  | 'ppt_reorder_slides'
  | 'ppt_update_notes'
  | 'ppt_add_shapes';

export interface ExcelCellBatchWrite {
  sheetName?: string;
  rangeAddress: string;
  values?: unknown[][];
  formulas?: (string | null)[][];
  numberFormat?: string[][];
  bold?: boolean;
  italic?: boolean;
  fontSize?: number;
  fontName?: string;
  fillColor?: string;
  fontColor?: string;
  horizontalAlignment?: 'Left' | 'Center' | 'Right';
  verticalAlignment?: 'Top' | 'Center' | 'Bottom';
  wrapText?: boolean;
  borders?: boolean;
  merge?: boolean;
  autoFit?: boolean;
}

export interface PowerPointShapeSpec {
  type: 'textbox' | 'rectangle' | 'roundRectangle';
  text?: string;
  left: number;
  top: number;
  width: number;
  height: number;
  fillColor?: string;
  fontColor?: string;
  fontSize?: number;
  bold?: boolean;
}

export interface PowerPointTableSpec {
  rows: string[][];
  left?: number;
  top?: number;
  width?: number;
  height?: number;
}

export interface PowerPointSlideEdit {
  slideIndex: number;
  title?: string;
  bodyParagraphs?: string[];
  notes?: string;
  backgroundColor?: string;
  titleColor?: string;
  bodyColor?: string;
  titleFontSize?: number;
  bodyFontSize?: number;
  shapes?: PowerPointShapeSpec[];
  table?: PowerPointTableSpec;
}

export interface HubPeerInfo {
  peerId: string;
  hostApp: HostApp;
  documentTitle: string;
  connectedAt: string;
  hasCachedSnapshot: boolean;
}

export interface PendingEditProposal {
  proposalId: string;
  hostApp: HostApp;
  applyMode: ApplyMode;
  actionType: EditActionType;
  summary: string;
  targetRef: string;
  targetPeerId?: string;
  targetHostApp?: HostApp;
  targetDocumentTitle?: string;
  diffPreview: string;
  payload: Record<string, unknown>;
  status: 'pending' | 'applied' | 'rolled_back' | 'rejected';
  snapshotId?: string;
}

export interface DocumentBackupSnapshot {
  snapshotId: string;
  sessionId: string;
  hostApp: HostApp;
  capturedAt: string;
  summary: string;
  data: unknown;
}

export type OfficeRpcMethod =
  | 'word.read_document'
  | 'word.apply_edit'
  | 'word.add_comment'
  | 'excel.read_workbook'
  | 'excel.write_batch'
  | 'excel.manage_sheet'
  | 'ppt.read_deck'
  | 'ppt.edit_slides'
  | 'ppt.update_notes';

export interface OfficeRpcRequest {
  rpcId: string;
  method: OfficeRpcMethod;
  params: Record<string, unknown>;
}

export interface OfficeRpcResponse {
  rpcId: string;
  ok: boolean;
  result?: unknown;
  error?: string;
  proposal?: PendingEditProposal;
}
