export type HostId = 'mock' | 'office' | 'wps';
export type DocumentKind = 'text' | 'sheet';
export type Capability =
  | 'selection.read'
  | 'text.resize'
  | 'text.bold'
  | 'text.documentRead'
  | 'text.documentStyleRead'
  | 'text.documentStyles'
  | 'paragraph.center'
  | 'paragraph.spacing'
  | 'paragraph.indent'
  | 'sheet.autofit'
  | 'sheet.wrap'
  | 'sheet.header'
  | 'sheet.print'
  | 'document.saveCopy'
  | 'document.exportPdf'
  | 'document.notice'
  | 'selection.locate'
  | 'history.undo';
export type CellValue = string | number | boolean | Date | null;
export type CellType = 'empty' | 'number' | 'text' | 'boolean' | 'date' | 'error' | 'unknown';
export type ExportScope = 'document' | 'selection' | 'activeSheet';
export type PdfExportMode = 'direct' | 'printCopy';

/** Extra native reads are opt-in so ordinary selection and sum keep their existing path. */
export interface SelectionReadOptions {
  includeCellTypes?: boolean;
  includeSheetLayout?: boolean;
  includePrintSettings?: boolean;
  includeDocumentParagraphs?: boolean;
  /** Report only. Unreadable styles must be identified and excluded from suggestions. */
  includeDocumentStylePreview?: boolean;
  /** Read-only body text; does not request style metadata or grant style writes. */
  includeDocumentTextParagraphs?: boolean;
}

/** Native units are retained verbatim for conflict-safe restoration. */
export interface SheetLayoutSnapshot {
  columnWidths: number[];
  widthUnit: 'points' | 'characters';
  wrapText: boolean[][];
  headerBold: boolean[];
  merged: boolean;
  protected: boolean;
  firstRow: number;
  firstColumn: number;
  sheetName: string;
}

export interface PrintSettingsSnapshot {
  available: boolean;
  reason?: string;
  printArea: string;
  orientation: string;
  zoom: number | false;
  fitWide: number;
  fitTall: number;
  /** A measured content width, not an invented page-count estimate. */
  contentWidthPoints?: number;
}

export interface NoticeFields {
  title: string;
  time: string;
  location: string;
  body: string;
  contact: string;
}

export type BidAssociationStatus = 'found' | 'missing' | 'manual-review';

export interface BidEvidenceMaterial {
  id: string;
  fileName: string;
  text: string;
}

export interface BidRequirementAssociation {
  requirementId: string;
  status: BidAssociationStatus;
  responseText: string;
  materialIds: string[];
  note: string;
}

export interface DuplicateOptions {
  keyColumns: number[];
  requiredColumns: number[];
  trimWhitespace: boolean;
  ignoreCase: boolean;
  hasHeader: boolean;
}

/** Row/column are zero-based offsets inside the original inspected range. */
export interface ReportFinding {
  id: string;
  label: string;
  description: string;
  row: number;
  column: number;
  /** Text-document finding metadata; offsets are UTF-16 code units within one paragraph. */
  sourceExcerpt?: string;
  category?: string;
  status?: string;
  startOffset?: number;
  endOffset?: number;
}

export interface ParagraphSnapshot {
  text: string;
  alignment: string;
  /** Office.js uses 12 for single spacing, 18 for 1.5, etc. */
  lineSpacing: number;
  /** Only explicit multiple spacing is currently safe to restore through this API. */
  spacingMode: 'multiple' | 'unsupported';
  firstLineIndent: number;
  /** Native hosts may explicitly reject an indent whose original units cannot be restored. */
  firstLineIndentRestorable?: boolean;
  leftIndent: number;
  rightIndent: number;
  isListItem: boolean;
}

export type BuiltInParagraphStyle =
  'Normal' | 'Title' | 'Subtitle' | 'Heading1' | 'Heading2' | 'Heading3' | 'Other';

/** Effective values for manual review only. They do not identify direct overrides. */
export interface HeadingFormatObservation {
  pageBreakBefore?: boolean;
  alignment?: 'left' | 'center' | 'right' | 'justify';
  spaceAfter?: number;
  fontSize?: number | 'mixed';
  bold?: boolean | 'mixed';
}

/** Lightweight, serializable paragraph data used by explicit whole-document tasks. */
export interface DocumentParagraphSnapshot {
  index: number;
  text: string;
  style: BuiltInParagraphStyle;
  styleUnavailable?: true;
  /** Native Writer includes a separate row terminator in its paragraph collection. */
  tableRowEnd?: true;
  headingFormat?: HeadingFormatObservation;
  isListItem: boolean;
  inTable: boolean;
}

/** Body-text provenance for read-only tasks, independent of native style/list setters. */
export interface DocumentTextParagraphSnapshot {
  index: number;
  text: string;
  inTable: boolean;
  /** Preserve the native entry and offset, but distinguish a verified row terminator. */
  tableRowEnd?: true;
}

/** Target styles proven writable by the provider's same paragraph read. */
export interface DocumentStyleWriteEligibility {
  index: number;
  styles: ('Heading1' | 'Heading2' | 'Heading3')[];
}

/** Fixed DEV-only parser stages; never include XML names, values or native messages. */
export const documentStyleReadRejectionReasons = [
  'xml-document',
  'package-parts',
  'package-root',
  'package-element',
  'package-name-missing',
  'package-name-duplicate',
  'package-webextension-count',
  'package-name-webextension-numbered',
  'package-name-theme-numbered',
  'package-name-other',
  'package-content-type',
  'package-data-shape',
  'package-required-document',
  'package-required-styles',
  'package-required-root-relationships',
  'package-required-document-relationships',
  'package-document-root',
  'package-styles-root',
  'relationships',
  'note-separators',
  'webextension',
  'webextension-parts',
  'webextension-taskpanes-root',
  'webextension-taskpanes-attributes',
  'webextension-taskpane-count',
  'webextension-taskpane-attributes',
  'webextension-reference-shape',
  'webextension-reference-id',
  'webextension-reference-attributes',
  'webextension-relationship',
  'webextension-root',
  'webextension-attributes',
  'webextension-child-count',
  'webextension-snapshot-count',
  'webextension-snapshot-attributes',
  'webextension-snapshot-content',
  'webextension-source-count',
  'webextension-source-attributes',
  'webextension-source-content',
  'webextension-alternate-references-count',
  'webextension-alternate-references-attributes',
  'webextension-alternate-references-content',
  'webextension-bindings-count',
  'webextension-bindings-attributes',
  'webextension-bindings-content',
  'webextension-properties-count',
  'webextension-properties-attributes',
  'webextension-property-shape',
  'webextension-property-attributes',
  'support-roots',
  'document-settings',
  'body-structure',
  'body-first-paragraph',
  'body-child-count',
  'body-boundary-element',
  'body-boundary-content',
  'body-boundary-attribute-count',
  'body-boundary-attribute-value',
  'body-boundary-attribute-names',
  'body-boundary-text-id',
  'body-boundary-session-ids',
  'body-terminal-section',
  'paragraph-structure',
  'expected-text',
  'style-definitions',
  'expected-style',
  'style-closure',
  'fingerprint',
  'unexpected',
] as const;
export type DocumentStyleReadRejectionReason = (typeof documentStyleReadRejectionReasons)[number];

export interface HostInfo {
  id: HostId;
  label: string;
  kind: DocumentKind;
  capabilities: readonly Capability[];
  notice?: string;
}

/** 只传普通数据。Office/WPS 的代理对象不得越过适配层。 */
export interface SelectionSnapshot {
  documentId: string;
  documentName: string;
  kind: DocumentKind;
  targetId: string;
  targetLabel: string;
  revision: string;
  text?: string;
  fontSize?: number;
  bold?: boolean;
  paragraphs?: ParagraphSnapshot[];
  documentParagraphs?: DocumentParagraphSnapshot[];
  /** Populated only by an explicit read-only whole-document request. */
  documentTextParagraphs?: DocumentTextParagraphSnapshot[];
  /** Missing entries or styles never grant write permission; included in selectionKey. */
  documentStyleWriteEligibility?: DocumentStyleWriteEligibility[];
  /** DEV-only diagnostics from the same native read; excluded from revision and selectionKey. */
  documentStyleReadDiagnostics?: { index: number; reason: DocumentStyleReadRejectionReason }[];
  values?: CellValue[][];
  /** Native cell types distinguish spreadsheet errors from text or numeric error codes. */
  cellTypes?: CellType[][];
  /** All cells in a contiguous range, including hidden and filtered rows. */
  rowScope?: 'all';
  sheetLayout?: SheetLayoutSnapshot;
  printSettings?: PrintSettingsSnapshot;
}

export type TextActionPlan =
  | { type: 'text.resize'; size: number }
  | { type: 'text.bold'; bold: boolean }
  | {
      type: 'text.documentStyles';
      assignments: { paragraphIndex: number; style: 'Heading1' | 'Heading2' | 'Heading3' }[];
    }
  | { type: 'paragraph.center' }
  | { type: 'paragraph.spacing'; multiple: number }
  | { type: 'paragraph.indent'; points: number };

export type ExtendedActionPlan =
  | { type: 'sheet.autofit' }
  | { type: 'sheet.wrap' }
  | { type: 'sheet.header' }
  | { type: 'sheet.print' }
  | { type: 'document.saveCopy'; fileName: string; folder?: string }
  | {
      type: 'document.exportPdf';
      fileName: string;
      folder?: string;
      scope?: ExportScope;
      /** Explicit opt-in: only the WPS sheet adapter may execute printCopy. */
      mode?: PdfExportMode;
    }
  | { type: 'document.notice'; fields: NoticeFields };

export type ActionPlan =
  | { type: 'report'; message: string; findings?: ReportFinding[]; outcome?: 'guidance' }
  | TextActionPlan
  | ExtendedActionPlan;

export function isExtendedPlan(plan: ActionPlan): plan is ExtendedActionPlan {
  return plan.type.startsWith('sheet.') || plan.type.startsWith('document.');
}

/** Explicit, safely parsed parameters supplied by the user for a feature. */
export interface FeatureParameters {
  fontSize?: number;
  bold?: boolean;
  lineSpacingMultiple?: number;
  firstLineIndentPoints?: number;
  duplicates?: DuplicateOptions;
  notice?: NoticeFields;
  fileName?: string;
  folder?: string;
  exportScope?: ExportScope;
  pdfExportMode?: PdfExportMode;
  bidMaterials?: BidEvidenceMaterial[];
  bidAssociations?: BidRequirementAssociation[];
}

export interface ChangeReceipt {
  token: string;
  message: string;
  canUndo: boolean;
  outcome?: 'completed' | 'guidance' | 'cancelled' | 'download';
  location?: string;
  actions?: ResultAction[];
}

/** Bounded in-memory recovery. Native ranges and original values stay in the adapter. */
export const MAX_UNDO_STEPS = 5;

export interface UndoEntry {
  readonly id: string;
  readonly featureId: string;
  readonly title: string;
  readonly target: string;
  readonly scope: string;
  readonly time: number;
  readonly steps: number;
}

export interface FileBackup {
  readonly name: string;
  readonly bytes: Uint8Array;
}

/** Opaque host-owned identifiers; the UI never opens caller-supplied paths. */
export interface ResultAction {
  id: string;
  label: string;
}

/** DEV-only observations, not a document preservation proof or write permission. */
export interface WordBodyOoxmlDiagnosticSummary {
  source: 'Body.getOoxml';
  status:
    | 'parsed'
    | 'empty'
    | 'xml-limit'
    | 'invalid-xml'
    | 'structure-limit'
    | 'unsupported-package'
    | 'parser-unavailable';
  xmlLength: number;
  nodeCount: number | null;
  tableCount: number | null;
  rowExceptionCount: number | null;
  rowCellMarginCount: number | null;
  firstTable: {
    directRowCount: number;
    firstRow: {
      exceptionCount: number;
      cellMarginCount: number;
      top: WordBodyOoxmlMarginDiagnostic;
      bottom: WordBodyOoxmlMarginDiagnostic;
    } | null;
  } | null;
}

export interface WordBodyOoxmlMarginDiagnostic {
  count: number;
  width: number | null;
  type: 'dxa' | 'nil' | 'auto' | 'pct' | 'other' | 'absent' | 'ambiguous';
}

/** Raw content stays outside snapshots and is only offered as an explicit local download. */
export interface WordBodyOoxmlDiagnosticCapture {
  capturedAt: string;
  summary: WordBodyOoxmlDiagnosticSummary;
  /** Null when the native return exceeds the diagnostic character budget. */
  rawOoxml: string | null;
}

/** Fixed diagnostic labels only; never retain native error messages, paths or stacks. */
export interface ExcelContextDiagnosticFailure {
  stage:
    | 'binding-before-identity'
    | 'binding-before-url'
    | 'validate-binding'
    | 'api-support-check'
    | 'excel-run'
    | 'get-selected-range'
    | 'get-bound-worksheet'
    | 'get-active-window'
    | 'get-active-cell'
    | 'get-active-worksheet'
    | 'load-selected-range'
    | 'load-bound-worksheet'
    | 'load-active-window'
    | 'load-active-cell'
    | 'load-active-worksheet'
    | 'sync'
    | 'read-selected-address'
    | 'read-bound-worksheet-id'
    | 'read-bound-worksheet-name'
    | 'read-selected-row-count'
    | 'read-selected-column-count'
    | 'read-active-window-name'
    | 'read-active-window-index'
    | 'read-active-cell-address'
    | 'read-active-worksheet-id'
    | 'read-active-worksheet-name'
    | 'excel-run-completion'
    | 'binding-after-identity'
    | 'compare-bound-identity'
    | 'binding-after-url'
    | 'validate-observation';
  name:
    | 'Error'
    | 'TypeError'
    | 'RangeError'
    | 'ReferenceError'
    | 'SyntaxError'
    | 'URIError'
    | 'EvalError'
    | 'AggregateError'
    | 'RichApi.Error'
    | 'OfficeExtension.Error'
    | 'unknown';
  code:
    | 'InvalidArgument'
    | 'InvalidObjectPath'
    | 'InactiveWorkbook'
    | 'ItemNotFound'
    | 'PropertyNotLoaded'
    | 'AccessDenied'
    | 'GeneralException'
    | 'InvalidOperation'
    | 'ApiNotFound'
    | 'NotImplemented'
    | 'Conflict'
    | 'DirtySupportingFormula'
    | 'EmptyChartSeries'
    | 'FilteredRangeConflict'
    | 'FormulaLengthExceedsLimit'
    | 'InsertDeleteConflict'
    | 'InvalidBinding'
    | 'InvalidReference'
    | 'InvalidSelection'
    | 'ItemAlreadyExists'
    | 'MergedRangeConflict'
    | 'NonBlankCellOffSheet'
    | 'OpenWorkbookLinksBlocked'
    | 'OperationCellsExceedLimit'
    | 'PivotTableRangeConflict'
    | 'PowerQueryRefreshResourceChallenge'
    | 'RangeExceedsLimit'
    | 'RangeImageExceedsLimit'
    | 'RefreshWorkbookLinksBlocked'
    | 'RequestAborted'
    | 'ResponsePayloadSizeLimitExceeded'
    | 'UnsupportedFeature'
    | 'UnsupportedFillType'
    | 'UnsupportedOperation'
    | 'UnsupportedSheet'
    | 'InvalidOperationInCellEditMode'
    | 'unknown';
}

/** DEV-only observations; window names/indices never establish workbook identity. */
export interface ExcelContextDiagnosticCapture {
  startedAt: string;
  completedAt: string;
  status: 'captured' | 'unavailable';
  reason:
    | 'unsupported-api'
    | 'api-support-unavailable'
    | 'native-read-failed'
    | 'invalid-native-return'
    | 'bound-identity-changed'
    | null;
  apiSet: { name: 'ExcelApiDesktop'; version: '1.1'; supported: boolean | null };
  bound: {
    adapterSessionId: string;
    documentId: string;
    documentName: string;
    officeDocumentUrl: string;
  } | null;
  boundSelection: {
    address: string;
    worksheetId: string;
    worksheetName: string;
    rowCount: number;
    columnCount: number;
  } | null;
  applicationActiveWindow: {
    name: string;
    index: number;
    activeCellAddress: string;
    activeWorksheetId: string;
    activeWorksheetName: string;
  } | null;
  failure?: ExcelContextDiagnosticFailure;
  globalActiveWorkbookIdentityVerified: false;
  countsAsStalePass: false;
}

/** Display only. A pane refresh cannot supply the snapshot needed to run a task. */
export type SelectionSummary = Pick<SelectionSnapshot, 'documentName' | 'targetId'>;

export interface HostAdapter {
  readonly info: HostInfo;
  readSelectionSummary?(): Promise<SelectionSummary>;
  readSelection(options?: SelectionReadOptions): Promise<SelectionSnapshot>;
  /** Names absent from the text host's font list. Undefined means the list could not be checked. */
  readonly checkTemplateFonts?: (
    names: readonly string[],
    signal: AbortSignal,
  ) => Promise<readonly string[] | undefined>;
  /** DEV Office Word only; independent of prepare, snapshots, write and undo state. */
  captureWordBodyOoxmlDiagnostic?(): Promise<WordBodyOoxmlDiagnosticCapture>;
  /** DEV Office Excel only; reads context metadata without preparing or clearing a report. */
  captureExcelContextDiagnostic?(): Promise<ExcelContextDiagnosticCapture>;
  /** 原生适配器必须在写入前再次核对目标和快照，拒绝过期任务。 */
  apply(
    plan: Exclude<ActionPlan, { type: 'report' }>,
    expected: SelectionSnapshot,
  ): Promise<ChangeReceipt>;
  undo(receipt: ChangeReceipt): Promise<void>;
  /** Retain only a matching newest-first prefix. Older single-receipt adapters may omit this. */
  retainUndo?(tokens: readonly string[]): number;
  readonly canBackupFile?: boolean;
  captureFileBackup?(expected: SelectionSnapshot): Promise<FileBackup>;
  locate?(selection: SelectionSnapshot, row: number, column: number): Promise<void>;
  openResult?(actionId: string): Promise<void>;
  dispose(): void;
}

export interface FeatureDefinition {
  id: string;
  title: string;
  description: string;
  icon: 'text' | 'sum' | 'inspect';
  kinds: readonly DocumentKind[];
  requires: readonly Capability[];
  phrases: readonly string[];
  readOptions?: SelectionReadOptions;
  /** A parameterized button focuses the request field instead of inventing a value. */
  inputPrompt?: { prefix: string; message: string };
  form?: 'duplicates' | 'notice' | 'save' | 'bid-associations';
  prepare(
    selection: SelectionSnapshot,
    parameters?: FeatureParameters,
  ): {
    summary: string;
    plan: ActionPlan;
    confirmLabel?: string;
    previewDetails?: PreviewDetail[];
  };
}

export interface PreparedTask {
  id: string;
  title: string;
  target: string;
  summary: string;
  previewDetails?: PreviewDetail[];
  changesDocument: boolean;
  confirmLabel?: string;
}

export interface PreviewDetail {
  id: string;
  label: string;
  description: string;
}

export interface TaskResult {
  message: string;
  canUndo: boolean;
  outcome?: ChangeReceipt['outcome'];
  location?: string;
  findings?: ReportFinding[];
  actions?: ResultAction[];
}

export interface ActivityEntry {
  id: string;
  featureId: string;
  title: string;
  status: 'completed' | 'restored';
  time: number;
}
