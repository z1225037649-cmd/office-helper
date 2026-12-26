import type {
  ActionPlan,
  CellValue,
  ChangeReceipt,
  DocumentKind,
  HostAdapter,
  SelectionReadOptions,
  SelectionSnapshot,
  SelectionSummary,
  TextActionPlan,
} from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { isExtendedPlan, isSheetFinancePlan, MAX_UNDO_STEPS } from '../../core/contracts';
import { readWpsSheetWrite, WpsSheetFinance } from './sheet-finance';
import { assertSameSelection, assertSelectionLimit } from '../../core/selection';
import { ReadOnlyAdapter } from '../shared/read-only-adapter';
import { UndoStack } from '../shared/undo-stack';
import { getWpsApplication, type WpsApplication, type WpsDocument, type WpsRange } from './bridge';
import { validateResize } from '../shared/resize';
import { textPlanMessage, validateTextSelection } from '../../core/text-format';
import { readWpsSheetDetails } from './sheet-details';
import { captureSheetContext, checkSheetContext } from './sheet-context';
import { captureWriterContext, checkWriterContext } from './writer-context';
import { unlistedWriterFonts } from './template-fonts';
import { readWpsDocumentText } from './document-read';
import { bidBoundaryObserver } from '../../dev/bid-boundary';
import { readWpsPrintSettings, readWpsSheetLayout, readWpsValues, WpsTasks } from './tasks';
import {
  projectedParagraphRevision,
  readWpsParagraphs,
  restoreWpsParagraphs,
  writeWpsParagraphs,
  type WpsParagraphState,
} from './paragraphs';
import {
  isWpsNormalStyle,
  nativeWpsStyle,
  readWpsDocumentStylePreview,
  readWpsDocumentStyles,
  requireWpsDocumentStylePreservation,
  type WpsDocumentStyleState,
} from './document-styles';

// WPS desktop uses msoTrue (-1), msoFalse (0), and a separate mixed/unknown value.
function readBold(font: { Bold?: number | boolean } | undefined): boolean | undefined {
  try {
    const value = font?.Bold;
    if (value === true || value === -1) return true;
    if (value === false || value === 0) return false;
  } catch {
    // An older bridge may not expose Bold; resizing remains available.
  }
  return undefined;
}

function readSize(value: number | undefined): number | undefined {
  return value && value > 0 && value <= 1638 ? value : undefined;
}

function readStoryType(range: WpsRange | undefined): number | undefined {
  try {
    const storyType = range?.StoryType;
    return Number.isInteger(storyType) ? storyType : undefined;
  } catch {
    // Older bridges may not expose StoryType; existing character tools remain available.
    return undefined;
  }
}

export class WpsAdapter extends ReadOnlyAdapter {
  readonly checkTemplateFonts?: HostAdapter['checkTemplateFonts'];
  private readonly sessionId = crypto.randomUUID();
  private disposed = false;
  private readonly tasks: WpsTasks;
  private readonly finance: WpsSheetFinance;
  private sheetUndoTokens: string[] = [];
  private sheetUndoRetained = false;
  private readonly changes = new UndoStack<{
    token: string;
    range: WpsRange;
    documentId: string;
    storyType?: number;
    type: TextActionPlan['type'];
    beforeText?: string;
    beforeSize?: number;
    beforeBold?: boolean;
    afterText: string;
    afterSize?: number;
    afterBold?: boolean;
    beforeParagraphs?: WpsParagraphState;
    afterParagraphRevision?: string;
  }>();
  private documentStyleChange?: {
    token: string;
    documentId: string;
    before: SelectionSnapshot;
    after: SelectionSnapshot;
    plan: Extract<TextActionPlan, { type: 'text.documentStyles' }>;
    state: WpsDocumentStyleState;
  };
  constructor(
    kind: DocumentKind,
    private readonly getApplication: () => WpsApplication = () => getWpsApplication(kind),
  ) {
    super({
      id: 'wps',
      label: kind === 'text' ? 'WPS 文字' : 'WPS 表格',
      kind,
      capabilities: [
        'selection.read',
        'document.saveCopy',
        'document.exportPdf',
        'history.undo',
        ...(kind === 'text'
          ? ([
              'text.resize',
              'text.bold',
              'text.cleanPunctuation',
              // Validate the active document on each requested read. A temporary bridge
              // failure or an oversized document must not permanently disable BID.
              'text.documentRead',
              'text.documentStyleRead',
              'paragraph.center',
              'paragraph.spacing',
              'paragraph.indent',
              'document.notice',
            ] as const)
          : ([
              'sheet.autofit',
              'sheet.header',
              'sheet.print',
              'sheet.writeFormula',
              'sheet.cleanValues',
              'sheet.cleanDates',
              'selection.locate',
            ] as const)),
      ],
      notice:
        kind === 'text'
          ? '先选中文字。支持字号、加粗、普通正文居中、倍数行距和首行缩进。段落操作处理所在完整段落，每次最多20段。可恢复本次会话最近5次格式修改。'
          : '支持连续选区的计算、定位、列宽、表头与页面设置。自动换行请使用 WPS 原生功能并核对行高。需要当前版本提供完整接口；打印须在 WPS 原生预览中确认。保存副本在接口完整且文件读回核验通过时报告完成；表格 PDF 的整簿导出须完整核对全部工作表（含图表表）且全部可见；局部导出仅处理当前选区或当前工作表，并须确认只选中原工作表。表格 PDF 导出均忽略原打印区域；条件不足时提供原生指引，输出后请核对实际文件。',
    });
    if (kind === 'text') {
      this.checkTemplateFonts = (names, signal) =>
        unlistedWriterFonts(names, this.getApplication, () => !this.disposed && !signal.aborted);
    }
    this.tasks = new WpsTasks({
      kind,
      application: () => this.getApplication(),
      documentId: (app) => this.documentIdentity(app),
      readSelection: (options) => this.readSelection(options),
      invalidateText: () => {
        this.changes.clear();
        this.documentStyleChange = undefined;
      },
    });
    this.finance = new WpsSheetFinance({
      application: () => this.getApplication(),
      documentId: (app) => this.documentIdentity(app),
      readSelection: () => this.readSelection({ includeSheetWriteState: true }),
    });
  }

  get canBackupFile() {
    return !this.disposed && this.tasks.canBackupFile;
  }

  captureFileBackup(expected: SelectionSnapshot) {
    this.ensureActive();
    return this.tasks.captureFileBackup(expected);
  }

  async readSelectionSummary(): Promise<SelectionSummary> {
    this.ensureActive();
    if (this.info.kind !== 'sheet') throw new HelperError('UNAVAILABLE', '请打开 WPS 表格。');
    const context = captureSheetContext(this.getApplication(), this.getApplication);
    checkSheetContext(context, this.getApplication);
    return {
      documentName: context.documentName,
      targetId: `${context.sheetName}!${context.address}`,
    };
  }

  async startWriterHeadingCheck() {
    this.ensureActive();
    if (!import.meta.env.DEV || this.info.kind !== 'text')
      throw new HelperError('UNAVAILABLE', '仅支持开发版 WPS 文字。');
    const { captureWriterHeadingBaseline } = await import('../../dev/wps-heading-check');
    return captureWriterHeadingBaseline(() => {
      this.ensureActive();
      return this.getApplication();
    });
  }

  async readSelection(options?: SelectionReadOptions): Promise<SelectionSnapshot> {
    this.ensureActive();
    const app = this.getApplication();
    if (this.info.kind === 'text') {
      const context = captureWriterContext(app);
      const { document: doc, name, fullName, windowId } = context;
      const selection = app.Selection;
      if (!selection)
        throw new HelperError('EMPTY_SELECTION', '请先打开文件，并选中要处理的内容。');
      const base = {
        documentId: `${this.sessionId}:${windowId ?? ''}:${fullName || name || ''}`,
        documentName: name,
        kind: this.info.kind,
      };
      if (options?.includeDocumentParagraphs || options?.includeDocumentStylePreview) {
        const { paragraphs, revision } = options.includeDocumentParagraphs
          ? readWpsDocumentStyles(app, doc)
          : readWpsDocumentStylePreview(app, doc);
        checkWriterContext(context, this.getApplication);
        return {
          ...base,
          targetId: 'document-body',
          targetLabel: `全文（${paragraphs.filter((p) => !p.tableRowEnd).length} 个段落）`,
          revision,
          documentParagraphs: paragraphs,
          ...(options.includeDocumentTextParagraphs
            ? {
                documentTextParagraphs: paragraphs.map(({ index, text, inTable, tableRowEnd }) => ({
                  index,
                  text,
                  inTable,
                  ...(tableRowEnd ? { tableRowEnd } : {}),
                })),
              }
            : {}),
        };
      }
      if (options?.includeDocumentTextParagraphs) {
        const state = import.meta.env.DEV
          ? (() => {
              const observe = bidBoundaryObserver(options);
              return readWpsDocumentText(
                app,
                doc,
                observe ? (native) => observe({ ...native, sessionId: this.sessionId }) : undefined,
              );
            })()
          : readWpsDocumentText(app, doc);
        checkWriterContext(context, this.getApplication);
        return {
          ...base,
          targetId: 'document-body',
          targetLabel: `全文（${state.paragraphs.filter((p) => !p.tableRowEnd).length} 个段落）`,
          revision: state.revision,
          documentTextParagraphs: state.paragraphs,
        };
      }
      // A collapsed WPS selection may still return the character to its right.
      const hasTextRange =
        Number.isInteger(selection.Start) &&
        Number.isInteger(selection.End) &&
        selection.Start! < selection.End!;
      const text = hasTextRange ? String(selection.Text ?? '') : '';
      const size = readSize(selection.Font?.Size);
      const bold = readBold(selection.Font);
      const range = hasTextRange ? selection.Range : undefined;
      const storyType = readStoryType(range);
      const paragraphs = hasTextRange ? readWpsParagraphs(range, app) : undefined;
      const snapshot: SelectionSnapshot = {
        ...base,
        targetId: `${selection.Start}:${selection.End}`,
        targetLabel: '当前选中文字',
        revision: JSON.stringify([text, size, bold, paragraphs?.revision, storyType]),
        text,
        fontSize: size,
        bold,
        ...(paragraphs ? { paragraphs: paragraphs.snapshots } : {}),
      };
      assertSelectionLimit(snapshot);
      // Some older bridges return a fresh name-only object even for a collapsed cursor.
      // Without a range this read can still display the selection, but apply requires a duplicate.
      checkWriterContext(context, this.getApplication, range ? 'document' : 'selection-summary');
      return snapshot;
    }
    const context = captureSheetContext(app, this.getApplication, true);
    const { selection, address, documentName, sheetName, windowId, workbookId } = context;
    const { rows, columns } = context.size!;
    const values: CellValue[][] = readWpsValues(selection, rows, columns);
    // Explicit layout requests keep their strict safety checks. A print-only feature must
    // still be able to return native guidance when the desktop bridge lacks those checks.
    let sheetLayout = options?.includeSheetLayout ? readWpsSheetLayout(app, selection) : undefined;
    let printSettings = options?.includePrintSettings
      ? readWpsPrintSettings(app, selection)
      : undefined;
    if (printSettings?.available && !sheetLayout) {
      try {
        sheetLayout = readWpsSheetLayout(app, selection);
      } catch (error) {
        printSettings = {
          ...printSettings,
          available: false,
          reason:
            error instanceof HelperError
              ? error.message
              : 'WPS 选区版式读取失败，无法安全设置或恢复打印参数。',
        };
      }
    }
    const details = options?.includeCellTypes ? readWpsSheetDetails(selection, app, values) : {};
    const sheetWrite = options?.includeSheetWriteState
      ? readWpsSheetWrite(app, selection, values)
      : undefined;
    checkSheetContext(context, this.getApplication);
    return {
      documentId: `${this.sessionId}:${windowId ?? ''}:${workbookId}`,
      documentName,
      kind: 'sheet',
      targetId: `${sheetName}!${address}`,
      targetLabel: address,
      ...(context.sheetInstanceId ? { sheetInstanceId: context.sheetInstanceId } : {}),
      revision: JSON.stringify(values),
      values,
      ...details,
      ...(sheetLayout ? { sheetLayout } : {}),
      ...(printSettings ? { printSettings } : {}),
      ...(sheetWrite ? { sheetWrite } : {}),
    };
  }

  override async apply(
    plan: Exclude<ActionPlan, { type: 'report' }>,
    expected: SelectionSnapshot,
  ): Promise<ChangeReceipt> {
    this.ensureActive();
    if (isSheetFinancePlan(plan))
      return this.rememberSheetChange(await this.finance.apply(plan, expected));
    if (!isExtendedPlan(plan) && plan.type === 'text.documentStyles')
      return this.applyDocumentStyles(plan, expected);
    if (isExtendedPlan(plan)) {
      const receipt = await this.tasks.apply(plan, expected);
      return this.info.kind === 'sheet' ? this.rememberSheetChange(receipt) : receipt;
    }
    if (this.info.kind !== 'text') throw new HelperError('UNAVAILABLE', '表格暂时只支持读取。');
    if (plan.type === 'text.resize') validateResize(plan, expected);
    else validateTextSelection(plan, expected);
    assertSameSelection(expected, await this.readSelection());
    const app = this.getApplication();
    const doc = app.ActiveDocument;
    const range = app.Selection?.Range?.Duplicate;
    if (!doc || !range)
      throw new HelperError('UNAVAILABLE', '当前 WPS 未提供稳定的文字选区，暂时无法修改。');
    this.checkTextWriteTarget(range, expected.documentId);
    const storyType = readStoryType(range);
    const beforeParagraphs = readWpsParagraphs(range, app);
    if (plan.type.startsWith('paragraph.') && !beforeParagraphs)
      throw new HelperError(
        'UNAVAILABLE',
        '当前版本只能处理可准确读取的普通正文段落，暂不支持表格、列表或其他文字区域。',
      );
    if (
      `${range.Start}:${range.End}` !== expected.targetId ||
      range.Text !== expected.text ||
      readSize(range.Font.Size) !== expected.fontSize ||
      readBold(range.Font) !== expected.bold ||
      JSON.stringify([
        range.Text,
        readSize(range.Font.Size),
        readBold(range.Font),
        beforeParagraphs?.revision,
        storyType,
      ]) !== expected.revision
    )
      throw new HelperError('STALE_SELECTION', '选中的内容变了，请重新预览。');
    this.checkTextWriteTarget(range, expected.documentId);
    this.documentStyleChange = undefined;
    this.tasks.clear();
    let afterText: string;
    let afterSize: number | undefined;
    let afterBold: boolean | undefined;
    let afterParagraphs: WpsParagraphState | undefined;
    try {
      if (plan.type === 'text.resize') range.Font.Size = plan.size;
      else if (plan.type === 'text.bold') range.Font.Bold = plan.bold ? -1 : 0;
      else if (plan.type === 'text.cleanPunctuation') range.Text = plan.afterText;
      else writeWpsParagraphs(beforeParagraphs!, plan);
      afterText = range.Text;
      afterSize = readSize(range.Font.Size);
      afterBold = readBold(range.Font);
      afterParagraphs = readWpsParagraphs(range, app);
      const expectedAfterText =
        plan.type === 'text.cleanPunctuation' ? plan.afterText : expected.text;
      if (
        readStoryType(range) !== storyType ||
        afterText !== expectedAfterText ||
        afterSize !== (plan.type === 'text.resize' ? plan.size : expected.fontSize) ||
        afterBold !== (plan.type === 'text.bold' ? plan.bold : expected.bold) ||
        (beforeParagraphs && !afterParagraphs) ||
        (plan.type.startsWith('paragraph.') &&
          beforeParagraphs &&
          afterParagraphs?.revision !== projectedParagraphRevision(beforeParagraphs, plan))
      )
        throw new Error('WPS format read-back mismatch');
    } catch {
      this.changes.clear();
      throw new HelperError(
        'INVALID_PLAN',
        '格式可能已修改，但结果检查未完成，请查看文档并使用 WPS 的撤销。',
      );
    }
    const token = crypto.randomUUID();
    this.changes.push({
      token,
      range,
      documentId: expected.documentId,
      storyType,
      type: plan.type,
      beforeText: expected.text,
      beforeSize: expected.fontSize,
      beforeBold: expected.bold,
      afterText,
      afterSize,
      afterBold,
      beforeParagraphs,
      afterParagraphRevision: afterParagraphs?.revision,
    });
    return { token, message: textPlanMessage(plan), canUndo: true };
  }

  retainUndo(tokens: readonly string[]) {
    if (this.info.kind !== 'sheet') return this.changes.retain(tokens);
    let count = 0;
    while (
      count < this.sheetUndoTokens.length &&
      this.sheetUndoTokens[count] === tokens[count] &&
      (this.finance.owns({ token: tokens[count]! }) || this.tasks.hasUndoToken(tokens[count]!))
    )
      count++;
    this.sheetUndoTokens = this.sheetUndoTokens.slice(0, count);
    this.finance.retainUndo(this.sheetUndoTokens.filter((token) => this.finance.owns({ token })));
    this.tasks.retainUndo(this.sheetUndoTokens.filter((token) => this.tasks.hasUndoToken(token)));
    this.sheetUndoRetained = count > 0;
    return count;
  }

  private rememberSheetChange(receipt: ChangeReceipt) {
    if (!receipt.canUndo) return receipt;
    this.sheetUndoTokens = [
      receipt.token,
      ...(this.sheetUndoRetained ? this.sheetUndoTokens : []),
    ].slice(0, MAX_UNDO_STEPS);
    this.retainUndo(this.sheetUndoTokens);
    // Direct callers keep single-step semantics. The runner explicitly retains history.
    this.sheetUndoRetained = false;
    return receipt;
  }

  override async undo(receipt: ChangeReceipt): Promise<void> {
    this.ensureActive();
    if (this.info.kind === 'sheet') {
      if (this.sheetUndoTokens[0] !== receipt.token)
        throw new HelperError('EXPIRED_TASK', '请先撤回最近一次表格修改。');
      if (this.finance.owns(receipt)) await this.finance.undo(receipt);
      else await this.tasks.undo(receipt);
      this.sheetUndoTokens.shift();
      this.sheetUndoRetained = this.sheetUndoTokens.length > 0;
      return;
    }
    if (this.tasks.owns(receipt)) return this.tasks.undo(receipt);
    const documentChange = this.documentStyleChange;
    if (documentChange?.token === receipt.token) {
      const app = this.getApplication();
      const doc = app.ActiveDocument;
      if (
        !doc ||
        this.documentIdentity(app) !== documentChange.documentId ||
        doc.ReadOnly ||
        (doc.ProtectionType !== undefined && doc.ProtectionType !== -1)
      )
        throw new HelperError('UNAVAILABLE', '文档已关闭、只读或受保护，无法恢复样式。');
      const current = await this.readSelection({ includeDocumentParagraphs: true });
      assertSameSelection(documentChange.after, current);
      // Never restore with an unverified Style setter, including retained old receipts.
      requireWpsDocumentStylePreservation();
    }
    const change = this.changes.current;
    if (!change || change.token !== receipt.token)
      throw new HelperError('EXPIRED_TASK', '这次修改已无法从助手中恢复。');
    const app = this.getApplication();
    this.checkTextWriteTarget(change.range, change.documentId);
    if (
      readStoryType(change.range) !== change.storyType ||
      change.range.Text !== change.afterText ||
      readSize(change.range.Font.Size) !== change.afterSize ||
      readBold(change.range.Font) !== change.afterBold ||
      readWpsParagraphs(change.range, app)?.revision !== change.afterParagraphRevision
    )
      throw new HelperError('STALE_SELECTION', '这段文字后来又被修改了，不能覆盖新的修改。');
    this.checkTextWriteTarget(change.range, change.documentId);
    try {
      if (change.type === 'text.resize') change.range.Font.Size = change.beforeSize!;
      else if (change.type === 'text.bold') change.range.Font.Bold = change.beforeBold ? -1 : 0;
      else if (change.type === 'text.cleanPunctuation') change.range.Text = change.beforeText!;
      else restoreWpsParagraphs(change.beforeParagraphs!, change.type);
      const expectedBeforeText =
        change.type === 'text.cleanPunctuation' ? change.beforeText : change.afterText;
      if (
        readStoryType(change.range) !== change.storyType ||
        change.range.Text !== expectedBeforeText ||
        readSize(change.range.Font.Size) !== change.beforeSize ||
        readBold(change.range.Font) !== change.beforeBold ||
        readWpsParagraphs(change.range, app)?.revision !== change.beforeParagraphs?.revision
      )
        throw new Error('WPS restore read-back mismatch');
    } catch {
      this.changes.clear();
      throw new HelperError('INVALID_PLAN', '恢复结果需要检查，请查看文档并使用 WPS 的撤销。');
    }
    this.changes.pop();
  }

  // Reading native formatting can change the active window or protection state.
  // Undo checks the retained range even after the user moves the selection.
  private checkTextWriteTarget(range: WpsRange, documentId: string): void {
    const owner = range.Document;
    const doc = this.getApplication().ActiveDocument;
    if (!doc || (owner.FullName || owner.Name) !== (doc.FullName || doc.Name))
      throw new HelperError('STALE_SELECTION', '当前文件变了，请回到原文档再试。');
    for (const target of new Set([doc, owner])) {
      const protection = target.ProtectionType;
      if (target.ReadOnly || (protection !== undefined && protection !== -1))
        throw new HelperError('UNAVAILABLE', '文档处于只读或保护状态，无法修改格式。');
    }
    if (this.documentIdentity(this.getApplication()) !== documentId)
      throw new HelperError('STALE_SELECTION', '当前文件变了，请回到原文档再试。');
    this.ensureActive();
  }

  override dispose(): void {
    this.disposed = true;
    this.changes.clear();
    this.documentStyleChange = undefined;
    this.tasks.dispose();
    this.finance.clear();
    this.sheetUndoTokens = [];
    this.sheetUndoRetained = false;
  }
  async locate(selection: SelectionSnapshot, row: number, column: number): Promise<void> {
    this.ensureActive();
    await this.tasks.locate(selection, row, column);
  }
  async openResult(actionId: string): Promise<void> {
    this.ensureActive();
    await this.tasks.openResult(actionId);
  }
  private ensureActive() {
    if (this.disposed) throw new HelperError('EXPIRED_TASK', '请重新打开助手。');
  }

  private async applyDocumentStyles(
    plan: Extract<TextActionPlan, { type: 'text.documentStyles' }>,
    expected: SelectionSnapshot,
  ): Promise<ChangeReceipt> {
    if (!this.info.capabilities.includes('text.documentStyles'))
      requireWpsDocumentStylePreservation();
    validateTextSelection(plan, expected);
    assertSameSelection(expected, await this.readSelection({ includeDocumentParagraphs: true }));
    const app = this.getApplication();
    const doc = app.ActiveDocument;
    if (
      !doc ||
      this.documentIdentity(app) !== expected.documentId ||
      doc.ReadOnly ||
      (doc.ProtectionType !== undefined && doc.ProtectionType !== -1)
    )
      throw new HelperError('UNAVAILABLE', '文档已关闭、只读或受保护，无法修改全文样式。');
    const state = readWpsDocumentStyles(app, doc);
    const before: SelectionSnapshot = {
      ...this.documentIdentityFields(app, doc),
      kind: 'text',
      targetId: 'document-body',
      targetLabel: `全文（${state.paragraphs.length} 个段落）`,
      revision: state.revision,
      documentParagraphs: state.paragraphs,
    };
    assertSameSelection(expected, before);
    // Validate the whole group before any mutation or clearing another action's receipt.
    for (const { paragraphIndex, style } of plan.assignments) {
      const target = state.targets[paragraphIndex];
      if (!target || !isWpsNormalStyle(app, target.nativeStyle))
        throw new HelperError('STALE_SELECTION', '标题段落样式已改变，请重新预览。');
      nativeWpsStyle(app, style);
    }
    requireWpsDocumentStylePreservation();
  }

  private documentIdentityFields(app: WpsApplication, doc: WpsDocument) {
    return {
      documentId: this.documentIdentity(app),
      documentName: doc.Name,
    };
  }
  private documentIdentity(app: WpsApplication) {
    const doc = this.info.kind === 'text' ? app.ActiveDocument : app.ActiveWorkbook;
    return `${this.sessionId}:${app.ActiveWindow?.Hwnd ?? ''}:${doc?.FullName || doc?.Name || ''}`;
  }
}
