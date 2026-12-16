import type {
  ActionPlan,
  BuiltInParagraphStyle,
  CellType,
  CellValue,
  ChangeReceipt,
  DocumentKind,
  ExcelContextDiagnosticCapture,
  HostAdapter,
  HostInfo,
  SelectionReadOptions,
  SelectionSnapshot,
  TextActionPlan,
  WordBodyOoxmlDiagnosticCapture,
} from '../../core/contracts';
import { isExtendedPlan } from '../../core/contracts';
import { headingSelectionDiagnostic } from '../../core/document-style-diagnostic';
import { HelperError, UndoReadbackMismatch } from '../../core/errors';
import {
  MAX_SELECTION_CELLS,
  MAX_DOCUMENT_PARAGRAPHS,
  MAX_DOCUMENT_TEXT,
  MAX_SELECTION_PARAGRAPHS,
  assertSameSelection,
  assertSelectionLimit,
} from '../../core/selection';
import { excelSelectionReadUnavailable } from '../../core/selection-read-failure';
import { projectTextPlan, textPlanMessage, validateTextSelection } from '../../core/text-format';
import { explicitMultipleSpacing, hasSupportedSpacingContext } from './spacing';
import {
  inspectHeadingOoxml,
  headingOoxmlRejectionReason,
  fingerprintHeadingContext,
  replaceHeadingStyle,
  replaceHeadingStyleForWrite,
  type HeadingOoxmlState,
  type HeadingStyleOrigin,
  type SafeHeadingStyle,
} from './heading-ooxml';
import { OfficeTasks, officeTaskCapabilities } from './tasks';
import { UndoStack } from '../shared/undo-stack';
import { createBodyOoxmlDiagnosticCapture } from './body-ooxml-diagnostic';
import { captureExcelContextDiagnostic } from './excel-context-diagnostic';
import { bidBoundaryObserver } from '../../dev/bid-boundary';
import { WordTemplateDiagnosticSession } from './template-diagnostic-session';
import { unlistedWordFonts } from './template-fonts';
import type {
  WordTemplateDiagnosticCapture,
  WordTemplateReadPair,
} from '../../dev/word-template-diagnostic';

interface WordTarget {
  id: string;
  range: Word.Range;
}
interface WordChange {
  token: string;
  target: WordTarget;
  before: SelectionSnapshot;
  plan: Exclude<TextActionPlan, { type: 'text.documentStyles' }>;
  after: SelectionSnapshot;
}
interface WordDocumentStyleChange {
  token: string;
  before: SelectionSnapshot;
  after: SelectionSnapshot;
  plan: Extract<TextActionPlan, { type: 'text.documentStyles' }>;
  origins: { paragraphIndex: number; origin: HeadingStyleOrigin; fingerprint: string }[];
}
type WordChangeState = WordChange | WordDocumentStyleChange;

type HeadingWritePhase =
  'write-pre-read' | 'write-compare' | 'insert-queue' | 'insert-sync' | 'readback' | 'final-assert';
interface HeadingWriteProgress {
  phase: HeadingWritePhase;
  paragraphIndex: number | null;
  insertQueued: boolean;
  insertSyncCompleted: boolean;
}

// Temporary DEV-only failure metadata. Never serialize native error messages,
// document content, XML, paths, stacks, or arbitrary native error properties.
function headingDiagnosticProperty(value: unknown, property: string): unknown {
  try {
    return value !== null && (typeof value === 'object' || typeof value === 'function')
      ? Reflect.get(value, property)
      : undefined;
  } catch {
    return undefined;
  }
}

function headingDiagnosticValue(value: unknown, allowed: readonly string[]): string {
  if (typeof value === 'string')
    return allowed.includes(value)
      ? value
      : `redacted(string,length=${Math.min(value.length, 9999)}${value.length > 9999 ? '+' : ''})`;
  return value === undefined ? 'absent' : value === null ? 'null' : typeof value;
}

function headingWriteDiagnostic(progress: HeadingWriteProgress, error: unknown): string {
  const code = headingDiagnosticValue(headingDiagnosticProperty(error, 'code'), [
    'InvalidArgument',
    'InvalidObjectPath',
    'GeneralException',
    'NotImplemented',
    'InvalidOperation',
    'AccessDenied',
    'ItemNotFound',
    'UnsupportedOperation',
    'NotSupported',
    'ApiNotFound',
    'STALE_SELECTION',
    'UNAVAILABLE',
    'INVALID_PLAN',
  ]);
  const errorLocation = headingDiagnosticValue(
    headingDiagnosticProperty(headingDiagnosticProperty(error, 'debugInfo'), 'errorLocation'),
    [
      'Range.insertOoxml',
      'Range.getOoxml',
      'Range.insertText',
      'RequestContext.sync',
      'context.sync',
      'Paragraph.getRange',
      'ParagraphCollection.items',
      'Document.changeTrackingMode',
    ],
  );
  return ` [DEV heading-write phase=${progress.phase} paragraphIndex=${progress.paragraphIndex} insertQueued=${progress.insertQueued} insertSyncCompleted=${progress.insertSyncCompleted} code=${code} errorLocation=${errorLocation}]`;
}

function headingFinalDiagnostic(
  projected: SelectionSnapshot,
  actual: SelectionSnapshot,
  assignments: Extract<TextActionPlan, { type: 'text.documentStyles' }>['assignments'],
  beforeXml: Map<number, HeadingOoxmlState>,
  afterXml: Map<number, HeadingOoxmlState>,
  afterContexts: Map<number, string>,
): string {
  const expectedParagraphs = projected.documentParagraphs ?? [];
  const actualParagraphs = actual.documentParagraphs ?? [];
  let firstField = 'none';
  let firstParagraphIndex: number | null = null;
  // These are field names from selectionKey, never field values. The actual
  // assertion below remains authoritative; diagnostics cannot admit a write.
  for (const field of [
    'documentId',
    'kind',
    'targetId',
    'text',
    'fontSize',
    'bold',
    'paragraphs',
    'documentParagraphs',
    'documentStyleWriteEligibility',
    'values',
    'cellTypes',
    'rowScope',
    'sheetLayout',
    'printSettings',
  ] as const) {
    if (JSON.stringify(projected[field]) === JSON.stringify(actual[field])) continue;
    firstField = field;
    if (field === 'documentParagraphs') {
      if (expectedParagraphs.length !== actualParagraphs.length) {
        firstField = 'documentParagraphs.length';
        firstParagraphIndex = Math.min(expectedParagraphs.length, actualParagraphs.length);
      } else {
        for (let index = 0; index < expectedParagraphs.length; index++) {
          const expected = expectedParagraphs[index]!;
          const current = actualParagraphs[index]!;
          const changed = (['index', 'text', 'style', 'isListItem', 'inTable'] as const).find(
            (key) => expected[key] !== current[key],
          );
          if (changed) {
            firstField = `documentParagraphs.${changed}`;
            firstParagraphIndex = index;
            break;
          }
        }
      }
    }
    break;
  }
  const equalParagraphField = (field: 'text' | 'isListItem' | 'inTable') =>
    expectedParagraphs.length === actualParagraphs.length &&
    expectedParagraphs.every(
      (paragraph, index) => paragraph[field] === actualParagraphs[index]![field],
    );
  const safeStyle = (style: unknown) =>
    style === undefined
      ? 'absent'
      : typeof style === 'string' &&
          ['Normal', 'Title', 'Subtitle', 'Heading1', 'Heading2', 'Heading3', 'Other'].includes(
            style,
          )
        ? style
        : 'Other';
  const targets = assignments.slice(0, 3).map(({ paragraphIndex, style }) => {
    const previous = beforeXml.get(paragraphIndex);
    const current = afterXml.get(paragraphIndex);
    return {
      index: paragraphIndex,
      expected: safeStyle(style),
      actual: safeStyle(actualParagraphs[paragraphIndex]?.style),
      readback: current ? 'writable' : afterContexts.has(paragraphIndex) ? 'context' : 'unproven',
      originMatchesPlanned:
        previous && current
          ? current.origin.styleId === previous.styleIds[style] &&
            current.origin.hadParagraphProperties
          : null,
      originUnchanged:
        previous && current
          ? JSON.stringify(current.origin) === JSON.stringify(previous.origin)
          : null,
    };
  });
  // Only enums, bounded paragraph indices/counts and booleans leave this helper.
  return ` [DEV heading-final ${JSON.stringify({
    firstField,
    firstParagraphIndex,
    documentIdEqual: projected.documentId === actual.documentId,
    expectedCount: expectedParagraphs.length,
    actualCount: actualParagraphs.length,
    textEqual: equalParagraphField('text'),
    listEqual: equalParagraphField('isListItem'),
    tableEqual: equalParagraphField('inTable'),
    targets,
    omittedTargets: Math.max(0, assignments.length - targets.length),
  })}]`;
}

function builtInParagraphStyle(style: string): BuiltInParagraphStyle {
  const value = style.replace(/[\s_-]/gu, '').toLocaleLowerCase();
  if (value === 'normal') return 'Normal';
  if (value === 'title') return 'Title';
  if (value === 'subtitle') return 'Subtitle';
  if (value === 'heading1') return 'Heading1';
  if (value === 'heading2') return 'Heading2';
  if (value === 'heading3') return 'Heading3';
  return 'Other';
}

function readCellTypes(value: unknown): CellType[][] | undefined {
  if (!Array.isArray(value) || value.some((row) => !Array.isArray(row))) return undefined;
  return value.map((row: unknown[]) =>
    row.map((type): CellType => {
      switch (type) {
        case 'Empty':
          return 'empty';
        case 'String':
          return 'text';
        case 'Integer':
        case 'Double':
          return 'number';
        case 'Boolean':
          return 'boolean';
        case 'Date':
          return 'date';
        case 'Error':
          return 'error';
        default:
          return 'unknown';
      }
    }),
  );
}

export class OfficeAdapter implements HostAdapter {
  readonly info: HostInfo;
  readonly checkTemplateFonts?: HostAdapter['checkTemplateFonts'];
  private readonly sessionId = crypto.randomUUID();
  private selection?: WordTarget;
  private readonly changes = new UndoStack<WordChangeState>((change) => this.releaseChange(change));
  private get change() {
    return this.changes.current;
  }
  private disposed = false;
  private readonly tasks: OfficeTasks;
  private templateDiagnostic?: WordTemplateDiagnosticSession;

  constructor(kind: DocumentKind, canWrite = false) {
    if (kind === 'text') {
      this.checkTemplateFonts = (names, signal) =>
        unlistedWordFonts(names, () => !this.disposed && !signal.aborted);
    }
    this.info = {
      id: 'office',
      label: kind === 'text' ? 'Microsoft Word' : 'Microsoft Excel',
      kind,
      capabilities: [
        'selection.read',
        ...(canWrite && kind === 'text'
          ? ([
              'text.resize',
              'text.bold',
              'text.documentRead',
              'text.documentStyles',
              'paragraph.center',
              'paragraph.spacing',
              'paragraph.indent',
              'history.undo',
            ] as const)
          : []),
        ...officeTaskCapabilities(kind),
      ],
      notice:
        kind === 'text'
          ? canWrite
            ? '先在文档中选中文字。段落功能会处理所在的完整段落，每次最多20段。可恢复本次会话最近5次格式修改。'
            : '当前 Office 版本支持读取；文字格式修改需要 WordApi 1.3。'
          : '选中要计算的单元格，合计或平均值会显示在助手里。',
    };
    this.tasks = new OfficeTasks(
      kind,
      () => this.documentIdentity(),
      async (expected) => {
        assertSameSelection(expected, await this.readSelection());
      },
    );
  }

  async captureWordBodyOoxmlDiagnostic(): Promise<WordBodyOoxmlDiagnosticCapture> {
    this.ensureActive();
    if (!import.meta.env.DEV || this.info.id !== 'office' || this.info.kind !== 'text')
      throw new HelperError('UNAVAILABLE', '只读正文 OOXML 诊断仅供开发模式下的 Word 验收使用。');
    try {
      return await Word.run(async (context) => {
        const result = context.document.body.getOoxml();
        await context.sync();
        if (typeof result.value !== 'string') throw new Error();
        return createBodyOoxmlDiagnosticCapture(result.value);
      });
    } catch {
      throw new HelperError('UNAVAILABLE', '只读正文 OOXML 采集未完成，本次采集未执行写入。');
    }
  }

  async captureExcelContextDiagnostic(): Promise<ExcelContextDiagnosticCapture> {
    this.ensureActive();
    if (!import.meta.env.DEV || this.info.id !== 'office' || this.info.kind !== 'sheet')
      throw new HelperError(
        'UNAVAILABLE',
        '只读 Excel 上下文诊断仅供开发模式下的 Excel 验收使用。',
      );
    return captureExcelContextDiagnostic(this.sessionId, () => this.documentIdentity());
  }

  async captureWordTemplateReadDiagnostic(
    signal?: AbortSignal,
    pair?: WordTemplateReadPair,
  ): Promise<WordTemplateDiagnosticCapture> {
    this.ensureActive();
    if (!import.meta.env.DEV || this.info.id !== 'office' || this.info.kind !== 'text')
      throw new HelperError('UNAVAILABLE', '模板只读采集仅供开发模式下的 Word 验收使用。');
    this.templateDiagnostic ??= new WordTemplateDiagnosticSession(
      this.sessionId,
      () => this.documentIdentity().documentId,
    );
    return this.templateDiagnostic.capture(signal, pair);
  }

  async readSelection(options: SelectionReadOptions = {}): Promise<SelectionSnapshot> {
    this.ensureActive();
    if (this.info.kind === 'text') {
      if (options.includeDocumentParagraphs || options.includeDocumentTextParagraphs) {
        if (!this.info.capabilities.includes('text.documentRead'))
          throw new HelperError('UNAVAILABLE', '当前 Word 版本暂不支持安全读取全文正文。');
        if (options.includeDocumentTextParagraphs && !options.includeDocumentParagraphs)
          return Word.run((context) =>
            import.meta.env.DEV
              ? this.documentTextSnapshot(context, options)
              : this.documentTextSnapshot(context),
          );
        const snapshot = await Word.run((context) => this.documentStyleSnapshot(context));
        if (!options.includeDocumentTextParagraphs) return snapshot;
        const documentTextParagraphs = snapshot.documentParagraphs!.map(
          ({ index, text, inTable }) => ({ index, text, inTable }),
        );
        return { ...snapshot, documentTextParagraphs };
      }
      if (!this.info.capabilities.includes('text.resize')) {
        return Word.run((context) =>
          this.snapshot(context, {
            id: 'readonly-current-selection',
            range: context.document.getSelection(),
          }),
        );
      }
      const read = async (context: Word.RequestContext) => {
        const current = context.document.getSelection();
        let same = false;
        if (this.selection && this.info.capabilities.includes('text.resize')) {
          const comparison = current.compareLocationWith(this.selection.range);
          await context.sync();
          same = comparison.value === Word.LocationRelation.equal;
        }
        if (!same) {
          this.selection?.range.untrack();
          current.track();
          this.selection = { id: crypto.randomUUID(), range: current };
        }
        return this.snapshot(context, this.selection!);
      };
      return this.selection ? Word.run(this.selection.range, read) : Word.run(read);
    }
    return Excel.run(async (context) => {
      const range = context.workbook.getSelectedRange();
      const sheet = context.workbook.worksheets.getActiveWorksheet();
      range.load(['address', 'rowCount', 'columnCount']);
      sheet.load('id');
      await context.sync();
      if (range.rowCount * range.columnCount > MAX_SELECTION_CELLS)
        throw new HelperError(
          'SELECTION_TOO_LARGE',
          '请只选中要计算的部分，最多支持 5,000 个单元格。',
        );
      range.load(options.includeCellTypes ? ['values', 'valueTypes'] : 'values');
      await context.sync();
      const snapshot: SelectionSnapshot = {
        ...this.documentIdentity(),
        kind: 'sheet',
        targetId: `${sheet.id}:${range.address}`,
        targetLabel: range.address,
        revision: JSON.stringify(range.values),
        values: range.values as CellValue[][],
        ...(options.includeCellTypes
          ? { cellTypes: readCellTypes(range.valueTypes), rowScope: 'all' as const }
          : {}),
      };
      return this.tasks.capture(context, range, sheet.id, snapshot, options);
    }).catch((error: unknown) => {
      // This Excel.run is read-only, including optional tracked read handles.
      // Apply/write failures can never enter this classification boundary.
      throw excelSelectionReadUnavailable(error) ?? error;
    });
  }

  async apply(
    plan: Exclude<ActionPlan, { type: 'report' }>,
    expected: SelectionSnapshot,
  ): Promise<ChangeReceipt> {
    this.ensureActive();
    if (isExtendedPlan(plan)) {
      if (!this.info.capabilities.includes(plan.type))
        throw new HelperError('UNAVAILABLE', '当前 Office 版本不支持这个操作，请使用原生界面。');
      return this.tasks.apply(plan, expected);
    }
    if (plan.type === 'text.documentStyles') return this.applyDocumentStyles(plan, expected);
    if (!this.info.capabilities.includes(plan.type) || !this.selection)
      throw new HelperError('UNAVAILABLE', '当前版本暂不能执行这个格式操作。');
    validateTextSelection(plan, expected);
    const target = this.selection;
    return Word.run(target.range, async (context) => {
      const comparison = context.document.getSelection().compareLocationWith(target.range);
      await context.sync();
      if (comparison.value !== Word.LocationRelation.equal)
        throw new HelperError('STALE_SELECTION', '选中的位置变了，请重新预览。');
      const state = await this.readTextState(context, target);
      assertSameSelection(expected, state.snapshot);
      const undoTarget = {
        id: target.id,
        range: target.range.getRange(Word.RangeLocation.whole).track(),
      };
      try {
        this.writeFormat(target.range, state.paragraphs, plan);
        await context.sync();
        const after = await this.snapshot(context, undoTarget);
        const projected = projectTextPlan(expected, plan);
        if (plan.type === 'paragraph.spacing' || plan.type === 'paragraph.indent') {
          const property = plan.type === 'paragraph.spacing' ? 'lineSpacing' : 'firstLineIndent';
          for (const [index, paragraph] of (projected.paragraphs ?? []).entries()) {
            const actual = after.paragraphs?.[index]?.[property];
            // Word serializes these native numeric properties at single precision.
            // Only this operation's written property may differ by less than 0.001 pt.
            if (
              Number.isFinite(paragraph[property]) &&
              typeof actual === 'number' &&
              Number.isFinite(actual) &&
              Math.abs(paragraph[property] - actual) < 0.001
            )
              paragraph[property] = actual;
          }
        }
        assertSameSelection({ ...projected, revision: after.revision }, after);
        const token = crypto.randomUUID();
        this.changes.push({
          token,
          target: undoTarget,
          before: state.snapshot,
          plan: structuredClone(plan),
          after,
        });
        return { token, message: textPlanMessage(plan), canUndo: true };
      } catch {
        this.changes.clear();
        undoTarget.range.untrack();
        await context.sync().catch(() => undefined);
        throw new HelperError(
          'INVALID_PLAN',
          '格式可能已修改，但未能完成结果检查，请查看文档并使用 Word 的撤销。',
        );
      }
    });
  }

  retainUndo(tokens: readonly string[]) {
    return this.info.kind === 'sheet' ? this.tasks.retainUndo(tokens) : this.changes.retain(tokens);
  }

  get canBackupFile() {
    return this.tasks.canBackupFile;
  }

  captureFileBackup(expected: SelectionSnapshot) {
    return this.tasks.captureFileBackup(expected);
  }

  async undo(receipt: ChangeReceipt): Promise<void> {
    this.ensureActive();
    if (this.tasks.owns(receipt)) return this.tasks.undo(receipt);
    const change = this.change;
    if (!change || change.token !== receipt.token)
      throw new HelperError('EXPIRED_TASK', '这次修改已无法从助手中恢复。');
    if (!('target' in change)) {
      await Word.run(async (context) => {
        const current = await this.documentStyleState(context);
        try {
          assertSameSelection(change.after, current.snapshot);
        } catch (error) {
          if (
            import.meta.env.DEV &&
            error instanceof HelperError &&
            error.code === 'STALE_SELECTION'
          ) {
            throw new HelperError(
              error.code,
              error.message +
                headingSelectionDiagnostic(change.after, current.snapshot, 'before-undo-assert'),
            );
          }
          throw error;
        }
        const prepared = change.origins.map(({ paragraphIndex, origin, fingerprint }) => {
          const state = current.xml.get(paragraphIndex);
          if (!state || state.fingerprint !== fingerprint)
            throw new HelperError('STALE_SELECTION', '标题段落的格式或结构已改变，无法安全恢复。');
          const replacement = replaceHeadingStyle(state.xml, origin);
          // Prove every target has a strictly recognized native merge carrier
          // before any undo write; the writer must re-prove its fresh package.
          replaceHeadingStyleForWrite(state.xml, origin);
          return { paragraphIndex, state, replacement };
        });
        try {
          for (const target of prepared)
            await this.writeHeadingOoxml(
              context,
              target.paragraphIndex,
              target.state,
              target.replacement,
            );
          const restored = await this.documentStyleState(context);
          assertSameSelection(change.before, restored.snapshot);
        } catch {
          this.changes.clear();
          throw new HelperError(
            'INVALID_PLAN',
            '标题恢复可能已部分执行，读回核对未通过。请检查全文，并使用 Word 原生撤销。',
          );
        }
      });
      this.changes.pop();
      return;
    }
    let started = false;
    try {
      await Word.run(change.target.range, async (context) => {
        const state = await this.readTextState(context, change.target);
        assertSameSelection(change.after, state.snapshot);
        // Preflight conflicts are retryable. A partial write must never be replayed.
        started = true;
        this.writeFormat(change.target.range, state.paragraphs, change.plan, change.before);
        await context.sync();
        const restored = await this.snapshot(context, change.target);
        assertSameSelection({ ...change.before, revision: restored.revision }, restored);
      });
    } catch (error) {
      if (!started) throw error;
      this.changes.clear();
      const message = '格式恢复可能已部分执行，未能核实结果。请检查文档，必要时使用 Word 的撤销。';
      if (error instanceof HelperError && error.code === 'STALE_SELECTION')
        throw new UndoReadbackMismatch(message);
      throw new HelperError('INVALID_PLAN', message);
    }
    this.changes.pop();
  }

  dispose(): void {
    this.disposed = true;
    this.templateDiagnostic?.dispose();
    this.tasks.dispose();
    if (this.selection) this.release(this.selection.range);
    this.changes.clear();
    this.selection = undefined;
  }

  async locate(snapshot: SelectionSnapshot, row: number, column: number): Promise<void> {
    this.ensureActive();
    if (this.info.kind !== 'sheet')
      throw new HelperError('UNAVAILABLE', '请在原始 Excel 表格中定位检查结果。');
    return this.tasks.locate(snapshot, row, column);
  }

  async openResult(actionId: string): Promise<void> {
    this.ensureActive();
    return this.tasks.openResult(actionId);
  }

  private async snapshot(
    context: Word.RequestContext,
    target: WordTarget,
  ): Promise<SelectionSnapshot> {
    return (await this.readTextState(context, target)).snapshot;
  }

  private documentTextSnapshot(
    context: Word.RequestContext,
    options?: SelectionReadOptions,
  ): Promise<SelectionSnapshot>;
  private async documentTextSnapshot(context: Word.RequestContext): Promise<SelectionSnapshot> {
    // BID needs text and its body/table scope, not style eligibility or XML
    // serialization. Keep this path independent of every formatting read.
    const collection = context.document.body.paragraphs;
    collection.load('items');
    await context.sync();
    if (collection.items.length > MAX_DOCUMENT_PARAGRAPHS)
      throw new HelperError('SELECTION_TOO_LARGE', '全文段落超出本次安全检查上限。');
    for (let start = 0; start < collection.items.length; start += 100) {
      for (const paragraph of collection.items.slice(start, start + 100))
        paragraph.load(['text', 'tableNestingLevel']);
      await context.sync();
    }
    if (!import.meta.env.DEV) {
      let textLength = 0;
      const documentTextParagraphs = collection.items.map((paragraph, index) => {
        const text = paragraph.text;
        textLength += text.length;
        const tableNestingLevel = paragraph.tableNestingLevel;
        return { index, text, inTable: tableNestingLevel > 0 };
      });
      if (textLength > MAX_DOCUMENT_TEXT)
        throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
      const snapshot: SelectionSnapshot = {
        ...this.documentIdentity(),
        kind: 'text',
        targetId: 'document-body',
        targetLabel: `全文（${documentTextParagraphs.length} 个段落）`,
        revision: JSON.stringify({ textParagraphs: documentTextParagraphs }),
        documentTextParagraphs,
      };
      assertSelectionLimit(snapshot);
      return snapshot;
    }
    const observe = bidBoundaryObserver(arguments[1] as SelectionReadOptions | undefined);
    const nativeParagraphs: { order: number; text: string; tableNestingLevel: number }[] = [];
    let textLength = 0;
    const documentTextParagraphs = collection.items.map((paragraph, index) => {
      const text = paragraph.text;
      textLength += text.length;
      const tableNestingLevel = paragraph.tableNestingLevel;
      if (import.meta.env.DEV && observe)
        nativeParagraphs.push({ order: index, text, tableNestingLevel });
      return { index, text, inTable: tableNestingLevel > 0 };
    });
    if (textLength > MAX_DOCUMENT_TEXT)
      throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
    const snapshot: SelectionSnapshot = {
      ...this.documentIdentity(),
      kind: 'text',
      targetId: 'document-body',
      targetLabel: `全文（${documentTextParagraphs.length} 个段落）`,
      revision: JSON.stringify({ textParagraphs: documentTextParagraphs }),
      documentTextParagraphs,
    };
    assertSelectionLimit(snapshot);
    try {
      if (
        import.meta.env.DEV &&
        nativeParagraphs.every(({ tableNestingLevel }) => Number.isFinite(tableNestingLevel))
      )
        observe?.({
          host: 'office',
          sessionId: this.sessionId,
          documentUrl: snapshot.documentId.slice(this.sessionId.length + 1),
          paragraphCount: documentTextParagraphs.length,
          paragraphs: nativeParagraphs,
        });
    } catch {
      // A DEV observation must not change the successful product read.
    }
    return snapshot;
  }

  private async documentStyleSnapshot(context: Word.RequestContext): Promise<SelectionSnapshot> {
    // A style preview can still describe paragraphs whose XML is not writable;
    // strict preservation is required before apply and undo.
    return (await this.documentStyleState(context, false)).snapshot;
  }

  private async documentStyleState(
    context: Word.RequestContext,
    requirePreservation = true,
  ): Promise<{
    snapshot: SelectionSnapshot;
    xml: Map<number, HeadingOoxmlState>;
    contexts: Map<number, string>;
  }> {
    const collection = context.document.body.paragraphs;
    collection.load('items');
    if (requirePreservation) context.document.load('changeTrackingMode');
    await context.sync();
    if (requirePreservation && context.document.changeTrackingMode !== 'Off')
      throw new HelperError(
        'UNAVAILABLE',
        '全文标题操作暂不支持开启修订的文档，请保留原修订设置并使用 Word 原生样式功能。',
      );
    if (requirePreservation) {
      // Paragraph XML does not cover table properties, and Body.getOoxml can
      // already omit row exceptions. Require an empty native table collection
      // until complete table preservation can be proved for apply and undo.
      let hasTables: boolean;
      try {
        const tables = context.document.body.tables;
        tables.load('items');
        await context.sync();
        const items = tables.items;
        if (!Array.isArray(items)) throw new Error('Incomplete table collection');
        hasTables = items.length > 0;
      } catch {
        throw new HelperError(
          'UNAVAILABLE',
          '无法可靠读取全文表格状态，暂不能应用或恢复全文标题样式。',
        );
      }
      if (hasTables)
        throw new HelperError(
          'UNAVAILABLE',
          '全文标题操作暂不支持包含表格的文档，请使用 Word 原生样式功能。',
        );
    }
    if (collection.items.length > MAX_DOCUMENT_PARAGRAPHS)
      throw new HelperError('SELECTION_TOO_LARGE', '全文段落超出本次安全检查上限。');
    for (let start = 0; start < collection.items.length; start += 100) {
      for (const paragraph of collection.items.slice(start, start + 100))
        paragraph.load(['text', 'styleBuiltIn', 'isListItem', 'tableNestingLevel']);
      await context.sync();
    }
    let textLength = 0;
    const documentParagraphs = collection.items.map((paragraph, index) => {
      const text = paragraph.text;
      textLength += text.length;
      return {
        index,
        text,
        style: builtInParagraphStyle(paragraph.styleBuiltIn),
        isListItem: paragraph.isListItem,
        inTable: paragraph.tableNestingLevel > 0,
      };
    });
    if (textLength > MAX_DOCUMENT_TEXT)
      throw new HelperError('SELECTION_TOO_LARGE', '全文字符数超出本次安全检查上限。');
    const xml = new Map<number, HeadingOoxmlState>();
    const contexts = new Map<number, string>();
    const documentStyleReadDiagnostics: NonNullable<
      SelectionSnapshot['documentStyleReadDiagnostics']
    > = [];
    let xmlLength = 0;
    // Include eligible Normal and existing headings in the preview revision so
    // format-only edits are detected before apply and before undo. Read-only
    // callers can still extract complex paragraphs. Only assigned targets must
    // be writable; unrelated complex paragraphs receive a read-only full proof.
    const candidates = documentParagraphs.filter(
      (paragraph) =>
        paragraph.text.trim() &&
        !paragraph.isListItem &&
        !paragraph.inTable &&
        ['Normal', 'Heading1', 'Heading2', 'Heading3'].includes(paragraph.style),
    );
    try {
      for (let start = 0; start < candidates.length; start += 20) {
        const pending = candidates.slice(start, start + 20).map((paragraph) => ({
          paragraph,
          result: collection.items[paragraph.index]!.getRange(Word.RangeLocation.whole).getOoxml(),
        }));
        await context.sync();
        for (const { paragraph, result } of pending) {
          xmlLength += result.value.length;
          if (xmlLength > 16_000_000)
            throw new HelperError(
              'SELECTION_TOO_LARGE',
              '标题段落 XML 超出本次安全核验上限，尚未开始写入。',
            );
          try {
            xml.set(
              paragraph.index,
              inspectHeadingOoxml(
                result.value,
                paragraph.text,
                paragraph.style as SafeHeadingStyle,
              ),
            );
          } catch (error) {
            if (import.meta.env.DEV)
              documentStyleReadDiagnostics.push({
                index: paragraph.index,
                reason: headingOoxmlRejectionReason(error),
              });
            try {
              contexts.set(paragraph.index, fingerprintHeadingContext(result.value));
            } catch {
              if (requirePreservation) throw error;
              // A write cannot match a preview with incomplete XML proofs.
            }
          }
        }
      }
    } catch (error) {
      if (requirePreservation) {
        if (error instanceof HelperError) throw error;
        throw new HelperError('UNAVAILABLE', '无法完整读取标题段落 XML，本组尚未写入。');
      }
      // Native XML availability is not a prerequisite for read-only BID text.
      // A later strict write cannot match this incomplete preview revision.
      xml.clear();
      contexts.clear();
      documentStyleReadDiagnostics.length = 0;
    }
    const snapshot: SelectionSnapshot = {
      ...this.documentIdentity(),
      kind: 'text',
      targetId: 'document-body',
      targetLabel: `全文（${documentParagraphs.length} 个段落）`,
      revision: JSON.stringify({
        paragraphs: documentParagraphs,
        structures: [...xml].map(([index, state]) => [index, state.origin, state.fingerprint]),
        contexts: [...contexts],
      }),
      documentParagraphs,
      documentStyleWriteEligibility: [...xml].map(([index, state]) => ({
        index,
        styles: (['Heading1', 'Heading2', 'Heading3'] as const).filter(
          (style) => !!state.styleIds[style],
        ),
      })),
      ...(import.meta.env.DEV && documentStyleReadDiagnostics.length
        ? { documentStyleReadDiagnostics }
        : {}),
    };
    assertSelectionLimit(snapshot);
    return { snapshot, xml, contexts };
  }

  private async writeHeadingOoxml(
    context: Word.RequestContext,
    paragraphIndex: number,
    expected: HeadingOoxmlState,
    replacement: string,
    reportProgress?: (progress: HeadingWriteProgress) => void,
  ): Promise<void> {
    reportProgress?.({
      phase: 'write-pre-read',
      paragraphIndex,
      insertQueued: false,
      insertSyncCompleted: false,
    });
    // Reacquire after each replacement; never reuse a paragraph proxy whose
    // collection may have been invalidated by an earlier insertion.
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load('items');
    context.document.load('changeTrackingMode');
    await context.sync();
    const paragraph = paragraphs.items[paragraphIndex];
    if (!paragraph || context.document.changeTrackingMode !== 'Off')
      throw new HelperError('STALE_SELECTION', '段落或修订状态已改变，请重新检查全文。');
    const range = paragraph.getRange(Word.RangeLocation.whole);
    const result = range.getOoxml();
    await context.sync();
    reportProgress?.({
      phase: 'write-compare',
      paragraphIndex,
      insertQueued: false,
      insertSyncCompleted: false,
    });
    const current = inspectHeadingOoxml(result.value);
    if (
      current.fingerprint !== expected.fingerprint ||
      JSON.stringify(current.origin) !== JSON.stringify(expected.origin)
    )
      throw new HelperError('STALE_SELECTION', '标题段落的格式或结构已改变，请重新检查全文。');
    // Transform the just-read package, not an old paragraph/body snapshot.
    const planned = inspectHeadingOoxml(replacement);
    const replacementXml = replaceHeadingStyleForWrite(current.xml, planned.origin);
    reportProgress?.({
      phase: 'insert-queue',
      paragraphIndex,
      insertQueued: false,
      insertSyncCompleted: false,
    });
    range.insertOoxml(replacementXml, Word.InsertLocation.replace);
    reportProgress?.({
      phase: 'insert-sync',
      paragraphIndex,
      insertQueued: true,
      insertSyncCompleted: false,
    });
    await context.sync();
    reportProgress?.({
      phase: 'insert-sync',
      paragraphIndex,
      insertQueued: true,
      insertSyncCompleted: true,
    });
  }

  private async applyDocumentStyles(
    plan: Extract<TextActionPlan, { type: 'text.documentStyles' }>,
    expected: SelectionSnapshot,
  ): Promise<ChangeReceipt> {
    if (!this.info.capabilities.includes('text.documentStyles'))
      throw new HelperError('UNAVAILABLE', '当前 Word 版本暂不支持全文标题样式。');
    validateTextSelection(plan, expected);
    return Word.run(async (context) => {
      const beforeState = await this.documentStyleState(context);
      const before = beforeState.snapshot;
      try {
        assertSameSelection(expected, before);
      } catch (error) {
        if (import.meta.env.DEV && error instanceof HelperError && error.code === 'STALE_SELECTION')
          throw new HelperError(
            error.code,
            error.message + headingSelectionDiagnostic(expected, before, 'adapter-before-apply'),
          );
        throw error;
      }
      const prepared = plan.assignments.map(({ paragraphIndex, style }) => {
        const state = beforeState.xml.get(paragraphIndex);
        const styleId = state?.styleIds[style];
        if (!state || !styleId)
          throw new HelperError(
            'UNAVAILABLE',
            '当前文档没有可验证的目标内置标题定义，本组尚未写入。',
          );
        const replacement = replaceHeadingStyle(state.xml, {
          styleId,
          hadParagraphProperties: true,
        });
        const planned = inspectHeadingOoxml(replacement);
        if (planned.fingerprint !== state.fingerprint)
          throw new HelperError('UNAVAILABLE', '目标标题 XML 无法证明仅改变样式，本组尚未写入。');
        // Check the whole group before its first write. This insertion-only
        // form is never fed back into the single-paragraph planning reader.
        replaceHeadingStyleForWrite(state.xml, planned.origin);
        return { paragraphIndex, state, replacement };
      });
      let progress: HeadingWriteProgress = {
        phase: 'write-pre-read',
        paragraphIndex: null,
        insertQueued: false,
        insertSyncCompleted: false,
      };
      const reportProgress = import.meta.env.DEV
        ? (current: HeadingWriteProgress) => {
            progress = current;
          }
        : undefined;
      let finalDiagnostic = '';
      try {
        for (const target of prepared)
          await this.writeHeadingOoxml(
            context,
            target.paragraphIndex,
            target.state,
            target.replacement,
            reportProgress,
          );
        reportProgress?.({ ...progress, phase: 'readback', paragraphIndex: null });
        const afterState = await this.documentStyleState(context);
        const after = afterState.snapshot;
        reportProgress?.({ ...progress, phase: 'final-assert', paragraphIndex: null });
        const projected = projectTextPlan(before, plan);
        if (import.meta.env.DEV) {
          try {
            finalDiagnostic = headingFinalDiagnostic(
              projected,
              after,
              plan.assignments,
              beforeState.xml,
              afterState.xml,
              afterState.contexts,
            );
          } catch {
            finalDiagnostic = ' [DEV heading-final unavailable]';
          }
        }
        assertSameSelection({ ...projected, revision: after.revision }, after);
        const assigned = new Set(prepared.map(({ paragraphIndex }) => paragraphIndex));
        if (afterState.xml.size !== beforeState.xml.size)
          throw new HelperError('INVALID_PLAN', '标题应用后的安全段落范围保留核验失败。');
        if (JSON.stringify([...afterState.contexts]) !== JSON.stringify([...beforeState.contexts]))
          throw new HelperError('INVALID_PLAN', '标题应用后的其他复杂正文结构保留核验失败。');
        for (const [paragraphIndex, state] of beforeState.xml) {
          reportProgress?.({ ...progress, phase: 'final-assert', paragraphIndex });
          const actual = afterState.xml.get(paragraphIndex);
          if (
            actual?.fingerprint !== state.fingerprint ||
            (!assigned.has(paragraphIndex) &&
              JSON.stringify(actual.origin) !== JSON.stringify(state.origin))
          )
            throw new HelperError('INVALID_PLAN', '标题应用后的分页、直接格式或结构保留核验失败。');
        }
        const token = crypto.randomUUID();
        this.changes.push({
          token,
          before,
          after,
          plan: structuredClone(plan),
          origins: prepared.map(({ paragraphIndex, state }) => ({
            paragraphIndex,
            origin: state.origin,
            fingerprint: state.fingerprint,
          })),
        });
        return {
          token,
          message: textPlanMessage(plan),
          canUndo: true,
        };
      } catch (error) {
        this.changes.clear();
        throw new HelperError(
          'INVALID_PLAN',
          '标题样式可能已部分修改，读回核对未通过。请检查全文，并使用 Word 原生撤销。' +
            (import.meta.env.DEV ? headingWriteDiagnostic(progress, error) + finalDiagnostic : ''),
        );
      }
    });
  }

  private async readTextState(context: Word.RequestContext, target: WordTarget) {
    target.range.load('text');
    target.range.font.load('size');
    const writable = this.info.capabilities.includes('text.resize');
    if (writable) target.range.font.load('bold');
    await context.sync();
    const size = target.range.font.size;
    const snapshot: SelectionSnapshot = {
      ...this.documentIdentity(),
      kind: 'text',
      targetId: target.id,
      targetLabel: '当前选中文字',
      revision: JSON.stringify([target.range.text, size]),
      text: target.range.text,
      fontSize: size > 0 ? size : undefined,
    };
    assertSelectionLimit(snapshot);
    let paragraphs: Word.Paragraph[] = [];
    if (!snapshot.text?.trim()) return { snapshot, paragraphs };
    if (writable) {
      snapshot.bold =
        typeof target.range.font.bold === 'boolean' ? target.range.font.bold : undefined;
      // Rebuild paragraph item paths on each read of the tracked selection.
      const collection = target.range.getRange(Word.RangeLocation.whole).paragraphs;
      collection.load('items');
      await context.sync();
      if (collection.items.length > MAX_SELECTION_PARAGRAPHS)
        throw new HelperError('SELECTION_TOO_LARGE', '请缩小范围，每次最多处理20个完整段落。');
      paragraphs = collection.items;
      for (const p of paragraphs)
        p.load([
          'text',
          'alignment',
          'lineSpacing',
          'firstLineIndent',
          'leftIndent',
          'rightIndent',
          'isListItem',
        ]);
      const xml = target.range.getOoxml();
      // A partial selection may omit pPr. Prove the native properties from the
      // same complete paragraphs we will write, without expanding the selection.
      const paragraphXml = paragraphs.map((p) => p.getRange(Word.RangeLocation.whole).getOoxml());
      await context.sync();
      const supportedContext = hasSupportedSpacingContext(xml.value);
      const spacing = paragraphs.map(
        (p, i) =>
          supportedContext &&
          explicitMultipleSpacing(paragraphXml[i]!.value, [p.lineSpacing])[0] === true,
      );
      snapshot.paragraphs = paragraphs.map((p, i) => ({
        text: p.text,
        alignment: p.alignment,
        lineSpacing: p.lineSpacing,
        spacingMode: spacing[i] ? ('multiple' as const) : ('unsupported' as const),
        firstLineIndent: p.firstLineIndent,
        leftIndent: p.leftIndent,
        rightIndent: p.rightIndent,
        isListItem: p.isListItem,
      }));
      snapshot.revision = JSON.stringify([
        snapshot.text,
        snapshot.fontSize,
        snapshot.bold,
        snapshot.paragraphs,
      ]);
      assertSelectionLimit(snapshot);
    }
    return { snapshot, paragraphs };
  }

  /** Only the requested native property is written, including during recovery. */
  private writeFormat(
    range: Word.Range,
    paragraphs: Word.Paragraph[],
    plan: TextActionPlan,
    restore?: SelectionSnapshot,
  ) {
    if (plan.type === 'text.resize') range.font.size = restore?.fontSize ?? plan.size;
    else if (plan.type === 'text.bold') range.font.bold = restore?.bold ?? plan.bold;
    else
      paragraphs.forEach((paragraph, index) => {
        const before = restore?.paragraphs?.[index];
        if (plan.type === 'paragraph.center')
          paragraph.alignment = (before?.alignment ?? 'Centered') as Word.Alignment;
        else if (plan.type === 'paragraph.spacing')
          paragraph.lineSpacing = before?.lineSpacing ?? plan.multiple * 12;
        else if (plan.type === 'paragraph.indent')
          paragraph.firstLineIndent = before?.firstLineIndent ?? plan.points;
      });
  }
  private documentIdentity() {
    const url = Office.context.document.url || '';
    let path = url;
    try {
      const parsed = new URL(url);
      if (['http:', 'https:', 'file:'].includes(parsed.protocol)) path = parsed.pathname;
    } catch {
      /* Native paths and unsaved documents need not be URLs. */
    }
    let name = path.split(/[\\/]/).pop() || '当前文档';
    try {
      name = decodeURIComponent(name);
    } catch {
      /* 保留宿主返回的名称。 */
    }
    return { documentId: `${this.sessionId}:${url}`, documentName: name };
  }
  private ensureActive() {
    if (this.disposed) throw new HelperError('EXPIRED_TASK', '请重新打开助手。');
  }
  private release(range: Word.Range) {
    void Word.run(range, async (context) => {
      range.untrack();
      await context.sync();
    }).catch(() => undefined);
  }
  private releaseChange(change: WordChangeState) {
    if ('target' in change) this.release(change.target.range);
  }
}

export async function connectOffice(): Promise<OfficeAdapter> {
  if (typeof Office === 'undefined')
    throw new HelperError(
      'HOST_CONNECTION',
      'Office 连接组件没有加载，请从 Word 或 Excel 的加载项入口打开。',
    );
  const info = await withTimeout(Office.onReady(), 12000);
  const kind =
    info.host === Office.HostType.Word
      ? 'text'
      : info.host === Office.HostType.Excel
        ? 'sheet'
        : undefined;
  if (!kind) throw new HelperError('HOST_CONNECTION', '请从 Word 或 Excel 内打开这个助手。');
  if (!Office.context.requirements.isSetSupported(kind === 'text' ? 'WordApi' : 'ExcelApi', '1.1'))
    throw new HelperError('UNAVAILABLE', '当前 Office 版本缺少所需接口，暂时无法连接。');
  return new OfficeAdapter(
    kind,
    kind === 'text' && Office.context.requirements.isSetSupported('WordApi', '1.3'),
  );
}

export function withTimeout<T>(promise: PromiseLike<T>, delay: number): Promise<T> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(
      () =>
        reject(
          new HelperError('HOST_CONNECTION', '连接 Office 超时，请确认已从办公软件内打开助手。'),
        ),
      delay,
    );
    Promise.resolve(promise).then(
      (value) => {
        clearTimeout(timer);
        resolve(value);
      },
      (error) => {
        clearTimeout(timer);
        reject(error);
      },
    );
  });
}
