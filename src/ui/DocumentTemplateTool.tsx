import { useEffect, useRef, useState } from 'react';
import type { HostAdapter } from '../core/contracts';
import {
  applyDocxTemplate,
  cancelDocxTemplate,
  docxTemplateLimits,
  inspectDocxTemplateSource,
  prepareDocxTemplate,
  restoreDocxTemplate,
  verifyDocxTemplateOutput,
  type DocxTemplateBinding,
  type DocxTemplateInspection,
  type DocxTemplateLocation,
  type DocxTemplatePlan,
  type DocxTemplateReceipt,
} from '../features/document-template/docx';
import { genericReportRequestProfile } from '../features/document-template/generic-profile';

export interface DocxTemplateToolFile {
  name: string;
  size: number;
  arrayBuffer(): Promise<ArrayBuffer>;
}

interface TemplateToolApi {
  inspect: typeof inspectDocxTemplateSource;
  prepare: typeof prepareDocxTemplate;
  cancel: typeof cancelDocxTemplate;
  apply: typeof applyDocxTemplate;
  verify: typeof verifyDocxTemplateOutput;
  restore: typeof restoreDocxTemplate;
  digest: (bytes: Uint8Array) => Promise<string>;
}

export interface DocumentTemplateToolView {
  busy: boolean;
  sourceName?: string;
  inspection?: DocxTemplateInspection;
  roles: Readonly<Record<string, string>>;
  plan?: DocxTemplatePlan;
  output?: DocxTemplateReceipt;
  savedOutputVerified: boolean;
  restoredReady: boolean;
  status: string;
  error: string;
}

export const documentTemplateRoleLabels: Readonly<Record<string, string>> = {
  preserve: '保留原样',
  title: '标题',
  'level1-heading': '一级标题',
  'level2-heading': '二级标题',
  body: '正文',
  'document-section': '采用模板节设置',
};

export function documentTemplateLocationKey(
  location: Pick<DocxTemplateLocation, 'kind' | 'index'>,
) {
  return `${location.kind}:${location.index}`;
}

function allowedRoles(location: DocxTemplateLocation): string[] {
  if (!location.writable) return ['preserve'];
  return location.kind === 'paragraph'
    ? ['preserve', 'title', 'level1-heading', 'level2-heading', 'body']
    : ['preserve', 'document-section'];
}

/** Every location is explicitly bound to its inspected XML hash, including preserve. */
export function documentTemplateBindings(
  inspection: DocxTemplateInspection,
  choices: Readonly<Record<string, string>>,
): DocxTemplateBinding[] {
  const locations = [...inspection.paragraphs, ...inspection.sections];
  const keys = new Set(locations.map(documentTemplateLocationKey));
  if (Object.keys(choices).some((key) => !keys.has(key))) throw new Error('未识别的绑定位置。');
  return locations.map((location) => {
    const role = choices[documentTemplateLocationKey(location)];
    if (!role || !allowedRoles(location).includes(role))
      throw new Error('请逐项明确选择角色或保留原样。');
    return {
      kind: location.kind,
      index: location.index,
      expectedSha256: location.sha256,
      role,
    };
  });
}

async function digestBytes(bytes: Uint8Array): Promise<string> {
  if (!globalThis.crypto?.subtle) throw new Error('SHA-256不可用。');
  const result = await crypto.subtle.digest('SHA-256', new Uint8Array(bytes).buffer);
  return Array.from(new Uint8Array(result), (byte) => byte.toString(16).padStart(2, '0')).join('');
}

const defaultApi: TemplateToolApi = {
  inspect: inspectDocxTemplateSource,
  prepare: prepareDocxTemplate,
  cancel: cancelDocxTemplate,
  apply: applyDocxTemplate,
  verify: verifyDocxTemplateOutput,
  restore: restoreDocxTemplate,
  digest: digestBytes,
};

function emptyView(): DocumentTemplateToolView {
  return {
    busy: false,
    sourceName: undefined,
    inspection: undefined,
    roles: {},
    plan: undefined,
    output: undefined,
    savedOutputVerified: false,
    restoredReady: false,
    status: '',
    error: '',
  };
}

function outputName(sourceName: string, restored: boolean): string {
  const stem =
    sourceName
      .replace(/^.*[\\/]/u, '')
      .replace(/\.docx$/iu, '')
      .replace(/[<>:"|?*\u0000-\u001f]/gu, '_')
      .slice(0, 100) || '文档';
  return `${stem}.${restored ? '原始字节恢复' : '模板副本'}.docx`;
}

/**
 * File-only session. It never invokes a host, overwrites a source, auto-downloads,
 * clones a sealed plan/receipt, or publishes a result after disposal.
 */
export class DocumentTemplateToolSession {
  private view = emptyView();
  private original?: Uint8Array;
  private outputBytes?: Uint8Array;
  private savedOutput?: Uint8Array;
  private restoredBytes?: Uint8Array;
  private generation = 0;
  private disposed = false;
  private readonly listeners = new Set<(view: DocumentTemplateToolView) => void>();

  constructor(private readonly api: TemplateToolApi = defaultApi) {}

  get snapshot(): DocumentTemplateToolView {
    return this.view;
  }

  subscribe(listener: (view: DocumentTemplateToolView) => void): () => void {
    this.listeners.add(listener);
    return () => this.listeners.delete(listener);
  }

  private publish(patch: Partial<DocumentTemplateToolView>): void {
    if (this.disposed) return;
    this.view = { ...this.view, ...patch };
    for (const listener of this.listeners) listener(this.view);
  }

  private current(generation: number): boolean {
    return !this.disposed && generation === this.generation;
  }

  private start(): number | undefined {
    if (this.disposed || this.view.busy) return;
    this.publish({ busy: true, error: '', status: '' });
    return this.generation;
  }

  private finish(generation: number): void {
    if (this.current(generation)) this.publish({ busy: false });
  }

  private discardPlan(): void {
    if (!this.view.plan) return;
    try {
      this.api.cancel(this.view.plan);
    } catch {
      // A rejected/cancelled plan cannot authorize another output.
    }
  }

  private async readFile(file: DocxTemplateToolFile): Promise<Uint8Array> {
    if (!/\.docx$/iu.test(file.name) || !file.size || file.size > docxTemplateLimits.fileBytes)
      throw new Error('只支持非空、至多10 MB的DOCX。');
    const bytes = new Uint8Array(await file.arrayBuffer());
    if (!bytes.length || bytes.length !== file.size || bytes.length > docxTemplateLimits.fileBytes)
      throw new Error('文件字节长度不匹配。');
    return bytes;
  }

  async load(file: DocxTemplateToolFile): Promise<boolean> {
    if (this.disposed || this.view.busy) return false;
    this.discardPlan();
    this.generation++;
    this.original = this.outputBytes = this.savedOutput = this.restoredBytes = undefined;
    this.view = emptyView();
    const generation = this.start();
    if (generation === undefined) return false;
    try {
      const bytes = await this.readFile(file);
      if (!this.current(generation)) return false;
      const inspection = await this.api.inspect(bytes);
      if (!this.current(generation)) return false;
      this.original = new Uint8Array(bytes);
      this.publish({
        sourceName: file.name,
        inspection,
        roles: {},
        status: '源文件已只读检查。每一项均未选择，请逐项确认角色或保留原样。',
      });
      return true;
    } catch {
      if (this.current(generation))
        this.publish({
          error: '无法安全读取此DOCX。请使用未加密、无宏且至多10 MB的受支持文件；源文件未被覆盖。',
        });
      return false;
    } finally {
      this.finish(generation);
    }
  }

  choose(location: DocxTemplateLocation, role: string): boolean {
    if (this.disposed || this.view.busy || this.view.plan || this.view.output) return false;
    const actual = [
      ...(this.view.inspection?.paragraphs ?? []),
      ...(this.view.inspection?.sections ?? []),
    ].find((item) => documentTemplateLocationKey(item) === documentTemplateLocationKey(location));
    if (!actual || actual.sha256 !== location.sha256 || !allowedRoles(actual).includes(role)) {
      this.publish({ error: '角色或位置无效，请重新检查源文件。' });
      return false;
    }
    this.publish({
      roles: { ...this.view.roles, [documentTemplateLocationKey(actual)]: role },
      error: '',
      status: '',
    });
    return true;
  }

  async prepare(): Promise<boolean> {
    if (!this.original || !this.view.inspection || this.view.plan || this.view.output) return false;
    const generation = this.start();
    if (generation === undefined) return false;
    try {
      const bindings = documentTemplateBindings(this.view.inspection, this.view.roles);
      const plan = await this.api.prepare(
        new Uint8Array(this.original),
        genericReportRequestProfile,
        bindings,
      );
      if (!this.current(generation)) {
        try {
          this.api.cancel(plan);
        } catch {
          /* no retained authorization */
        }
        return false;
      }
      if (plan.sourceSha256 !== this.view.inspection.sourceSha256) {
        try {
          this.api.cancel(plan);
        } catch {
          /* no retained authorization */
        }
        throw new Error('预览原件不匹配。');
      }
      this.publish({ plan, status: '预览已准备，尚未生成文件。请核对全部直接XML属性变更。' });
      return true;
    } catch {
      if (this.current(generation))
        this.publish({ error: '预览未生成。请确认每个段落和节都已逐项选择有效角色或保留原样。' });
      return false;
    } finally {
      this.finish(generation);
    }
  }

  cancel(): boolean {
    if (this.disposed || this.view.busy || !this.view.plan || this.view.output) return false;
    this.discardPlan();
    this.publish({ plan: undefined, error: '', status: '已取消预览，没有生成文件。' });
    return true;
  }

  async apply(): Promise<boolean> {
    if (!this.original || !this.view.plan || this.view.output) return false;
    const generation = this.start();
    if (generation === undefined) return false;
    const plan = this.view.plan;
    try {
      const output = await this.api.apply(new Uint8Array(this.original), plan);
      if (!this.current(generation)) return false;
      await this.api.verify(plan, new Uint8Array(this.original), output.bytes);
      if (!this.current(generation)) return false;
      const afterSha256 = await this.api.digest(output.bytes);
      if (!this.current(generation)) return false;
      if (
        afterSha256 !== output.receipt.afterSha256 ||
        output.receipt.sourceSha256 !== plan.sourceSha256
      )
        throw new Error('输出SHA不符。');
      this.outputBytes = new Uint8Array(output.bytes);
      this.publish({
        output: output.receipt,
        status: '独立副本已在内存生成并完成SHA与包内容检查，可点击下载。原生排版尚未验收。',
      });
      return true;
    } catch {
      if (this.current(generation)) {
        this.discardPlan();
        this.outputBytes = this.savedOutput = this.restoredBytes = undefined;
        this.publish({
          plan: undefined,
          output: undefined,
          error: '生成或验证未完成，没有可下载的部分文件。请重新预览。',
        });
      }
      return false;
    } finally {
      this.finish(generation);
    }
  }

  async verifySavedOutput(file: DocxTemplateToolFile): Promise<boolean> {
    if (!this.original || !this.view.plan || !this.view.output || !this.outputBytes) return false;
    const generation = this.start();
    if (generation === undefined) return false;
    this.savedOutput = this.restoredBytes = undefined;
    this.publish({ savedOutputVerified: false, restoredReady: false });
    const { plan, output } = this.view;
    try {
      const bytes = await this.readFile(file);
      if (!this.current(generation)) return false;
      if ((await this.api.digest(bytes)) !== output.afterSha256)
        throw new Error('副本存在后续更改。');
      if (!this.current(generation)) return false;
      await this.api.verify(plan, new Uint8Array(this.original), bytes);
      if (!this.current(generation)) return false;
      this.savedOutput = new Uint8Array(bytes);
      this.publish({
        savedOutputVerified: true,
        status: '上传副本与本次输出SHA完全一致，包内容检查完成。可恢复并另行下载原始字节。',
      });
      return true;
    } catch {
      if (this.current(generation))
        this.publish({
          error: '副本SHA或包内容不匹配，不能恢复。请上传本会话生成且没有后续修改的独立副本。',
        });
      return false;
    } finally {
      this.finish(generation);
    }
  }

  async restore(): Promise<boolean> {
    if (
      !this.original ||
      !this.savedOutput ||
      !this.view.output ||
      !this.view.savedOutputVerified ||
      this.view.restoredReady
    )
      return false;
    const generation = this.start();
    if (generation === undefined) return false;
    try {
      const restored = await this.api.restore(new Uint8Array(this.savedOutput), this.view.output);
      if (!this.current(generation)) return false;
      const sha256 = await this.api.digest(restored);
      if (!this.current(generation)) return false;
      if (
        sha256 !== this.view.output.sourceSha256 ||
        restored.length !== this.original.length ||
        !restored.every((byte, index) => byte === this.original![index])
      )
        throw new Error('恢复字节不符。');
      this.restoredBytes = new Uint8Array(restored);
      this.publish({ restoredReady: true, status: '恢复结果与上传原件逐字节一致，可另行下载。' });
      return true;
    } catch {
      if (this.current(generation)) {
        this.savedOutput = this.restoredBytes = undefined;
        this.publish({
          savedOutputVerified: false,
          restoredReady: false,
          error: '原始字节恢复未通过检查，没有生成恢复下载。',
        });
      }
      return false;
    } finally {
      this.finish(generation);
    }
  }

  download(restored = false): { name: string; bytes: Uint8Array } | undefined {
    if (this.disposed || this.view.busy || !this.view.sourceName) return;
    const bytes = restored ? this.restoredBytes : this.outputBytes;
    if (!bytes || (restored ? !this.view.restoredReady : !this.view.output)) return;
    return { name: outputName(this.view.sourceName, restored), bytes: new Uint8Array(bytes) };
  }

  clear(): boolean {
    if (this.disposed || this.view.busy) return false;
    this.discardPlan();
    this.generation++;
    this.original = this.outputBytes = this.savedOutput = this.restoredBytes = undefined;
    this.publish(emptyView());
    return true;
  }

  dispose(): void {
    this.discardPlan();
    this.generation++;
    this.disposed = true;
    this.original = this.outputBytes = this.savedOutput = this.restoredBytes = undefined;
    this.listeners.clear();
    this.view = emptyView();
  }
}

/** An explicit browser download; no saved path or completed disk write is claimed. */
export function downloadDocumentTemplateFile(file: { name: string; bytes: Uint8Array }): void {
  const url = URL.createObjectURL(
    new Blob([new Uint8Array(file.bytes).buffer], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    }),
  );
  const anchor = document.createElement('a');
  try {
    anchor.href = url;
    anchor.download = file.name;
    document.body.appendChild(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}

const pageSize = 20;

type FontChecker = HostAdapter['checkTemplateFonts'];
type FontHost = 'Word' | 'WPS 文字';

function TemplateFonts({
  plan,
  checkFonts,
  fontHost,
  busy,
}: {
  plan: DocxTemplatePlan;
  checkFonts?: FontChecker;
  fontHost: FontHost;
  busy: boolean;
}) {
  const names = [
    ...new Set(
      plan.changes.flatMap(({ property, target }) =>
        property === 'fontEastAsia' && typeof target === 'string' ? [target] : [],
      ),
    ),
  ];
  const request = useRef<AbortController | null>(null);
  const [result, setResult] = useState<{
    plan: DocxTemplatePlan;
    checkFonts: FontChecker;
    message: string;
    pending: boolean;
  }>();
  useEffect(() => {
    return () => {
      request.current?.abort();
      request.current = null;
    };
  }, [plan, checkFonts]);
  if (!names.length) return null;
  const label = fontHost === 'Word' ? 'Word 字体' : 'WPS 文字字体';
  const current = result?.plan === plan && result.checkFonts === checkFonts ? result : undefined;
  const check = async () => {
    if (!checkFonts || request.current || busy) return;
    const controller = new AbortController();
    request.current = controller;
    setResult({ plan, checkFonts, message: `正在核对 ${label}…`, pending: true });
    let message = `无法确认 ${label}，请在目标电脑的字体列表中逐项核对。`;
    try {
      const missing = await checkFonts(names, controller.signal);
      if (missing) {
        message = missing.length
          ? `${label}列表中未找到${missing.join('、')}。这些字体可能被替换，请在打印预览中核对换行和分页。`
          : `${label}列表中有全部同名字体。请在打印预览中核对实际字形和分页。`;
      }
    } catch {
      // A host read failure cannot establish that a font is missing.
    }
    if (request.current !== controller) return;
    request.current = null;
    setResult({ plan, checkFonts, message, pending: false });
  };
  return (
    <section aria-label="模板字体" style={{ overflowWrap: 'anywhere' }}>
      <p>所选段落需要的中文字体有{names.join('、')}。缺少字体时，换行和分页可能改变。</p>
      {checkFonts ? (
        <button
          className="secondary-button"
          disabled={busy}
          onClick={() => {
            if (!current?.pending) return void check();
            request.current?.abort();
            request.current = null;
            setResult(undefined);
          }}
        >
          {current?.pending ? '取消字体核对' : `核对 ${label}`}
        </button>
      ) : (
        <p>请在目标电脑的 Word 或 WPS 字体列表中逐项核对，再查看打印预览。</p>
      )}
      {current && <p role="status">{current.message}</p>}
    </section>
  );
}

export function DocumentTemplateTool({
  busy,
  onBusyChange,
  checkFonts,
  fontHost = 'Word',
  session: suppliedSession,
}: {
  busy: boolean;
  onBusyChange: (busy: boolean) => void;
  checkFonts?: FontChecker;
  fontHost?: FontHost;
  session?: DocumentTemplateToolSession;
}) {
  const [session] = useState(() => suppliedSession ?? new DocumentTemplateToolSession());
  const [view, setView] = useState(session.snapshot);
  const [page, setPage] = useState(0);
  const [changePage, setChangePage] = useState(0);
  const [downloadError, setDownloadError] = useState('');
  useEffect(() => {
    let previousBusy = session.snapshot.busy;
    return session.subscribe((next) => {
      setView(next);
      if (next.busy !== previousBusy) onBusyChange(next.busy);
      previousBusy = next.busy;
    });
  }, [session, onBusyChange]);
  useEffect(
    () => () => {
      const pending = session.snapshot.busy;
      session.dispose();
      if (pending) onBusyChange(false);
    },
    [session, onBusyChange],
  );
  useEffect(() => {
    setPage(0);
    setDownloadError('');
  }, [view.inspection?.sourceSha256]);
  useEffect(() => {
    setChangePage(0);
  }, [view.plan]);
  const blocked = busy || view.busy;
  const locations = [...(view.inspection?.paragraphs ?? []), ...(view.inspection?.sections ?? [])];
  const selectedCount = locations.filter(
    (location) => !!view.roles[documentTemplateLocationKey(location)],
  ).length;
  const allChosen = locations.length > 0 && selectedCount === locations.length;
  const download = (restored: boolean) => {
    if (blocked) return;
    const file = session.download(restored);
    if (!file) return;
    try {
      downloadDocumentTemplateFile(file);
      setDownloadError('');
    } catch {
      setDownloadError('浏览器未能启动下载，请检查下载权限后重试。');
    }
  };
  return (
    <details className="activity">
      <summary>DOCX文件：通用模板副本</summary>
      <p>
        本地文件工具可离线处理上传的DOCX，不调用当前文档接口。逐段、逐节选择角色，预览后生成独立下载，不覆盖上传原件。
      </p>
      <p>
        基线：通用中文报告／请示项目选择，非单位批准或国家标准认证。字体安装、替代字体、分页和Word／WPS原生循环尚未验收。
      </p>
      <p>运行环境需支持XML解析、SHA-256及有界raw-DEFLATE流解压；不支持时拒绝处理。</p>
      <label>
        上传DOCX源文件（至多10 MB）
        <input
          type="file"
          accept=".docx"
          disabled={blocked}
          onChange={(event) => {
            const file = event.currentTarget.files?.[0];
            event.currentTarget.value = '';
            if (file && !blocked) void session.load(file);
          }}
        />
      </label>
      {view.inspection && (
        <>
          <p>
            源文件：{view.sourceName}；{view.inspection.sourceBytes}字节
          </p>
          <p style={{ overflowWrap: 'anywhere' }}>源SHA-256：{view.inspection.sourceSha256}</p>
          <p>
            已明确选择{selectedCount}／{locations.length}
            项。没有默认角色；受保护项目也需逐项选择保留原样。序号是XML位置，不是Word页码。
          </p>
          <ol start={page * pageSize + 1}>
            {locations.slice(page * pageSize, (page + 1) * pageSize).map((location) => {
              const key = documentTemplateLocationKey(location);
              return (
                <li key={key}>
                  <p>
                    {location.kind === 'paragraph' ? '段落' : '节'} {location.index + 1}：
                    {location.text ? location.text.slice(0, 1000) : '（无文字）'}
                    {location.text.length > 1000 ? '（仅显示前1000字符；绑定使用完整XML哈希）' : ''}
                  </p>
                  {!location.writable && (
                    <p>仅可保留：{location.reason ?? '当前范围不支持安全修改'}</p>
                  )}
                  <label>
                    {location.kind === 'paragraph' ? '段落' : '节'}
                    {location.index + 1}的明确角色
                    <select
                      value={view.roles[key] ?? ''}
                      disabled={blocked || !!view.plan || !!view.output}
                      onChange={(event) => session.choose(location, event.currentTarget.value)}
                    >
                      <option value="" disabled>
                        请选择角色或保留原样
                      </option>
                      {allowedRoles(location).map((role) => (
                        <option key={role} value={role}>
                          {documentTemplateRoleLabels[role]}
                        </option>
                      ))}
                    </select>
                  </label>
                  <details>
                    <summary>位置与原XML哈希</summary>
                    <p style={{ overflowWrap: 'anywhere' }}>{location.path}</p>
                    <p style={{ overflowWrap: 'anywhere' }}>{location.sha256}</p>
                  </details>
                </li>
              );
            })}
          </ol>
          {locations.length > pageSize && (
            <p>
              <button
                className="secondary-button"
                disabled={blocked || page === 0}
                onClick={() => setPage((value) => value - 1)}
              >
                上一组
              </button>
              第{page + 1}／{Math.ceil(locations.length / pageSize)}组
              <button
                className="secondary-button"
                disabled={blocked || (page + 1) * pageSize >= locations.length}
                onClick={() => setPage((value) => value + 1)}
              >
                下一组
              </button>
            </p>
          )}
          {!view.plan && !view.output && (
            <button
              className="secondary-button"
              disabled={blocked || !allChosen}
              onClick={() => void session.prepare()}
            >
              生成格式预览
            </button>
          )}
        </>
      )}
      {view.plan && (
        <section aria-label="DOCX模板格式预览">
          <h3>格式预览</h3>
          <p>
            {view.plan.templateId} v{view.plan.templateVersion}；{view.plan.changes.length}
            项直接XML属性，{view.plan.changedXmlSpans}
            处授权XML片段。原始值为直接XML表示，不推断继承后的实际格式。
          </p>
          <p style={{ overflowWrap: 'anywhere' }}>模板SHA-256：{view.plan.templateSha256}</p>
          {view.plan.changes.length === 0 && (
            <p>没有待应用的直接XML变更；独立输出将保持原始文件字节。</p>
          )}
          <ol start={changePage * pageSize + 1}>
            {view.plan.changes
              .slice(changePage * pageSize, (changePage + 1) * pageSize)
              .map((change, index) => (
                <li key={`${change.kind}:${change.index}:${change.property}:${index}`}>
                  <p>
                    {change.kind === 'paragraph' ? '段落' : '节'} {change.index + 1}，
                    {documentTemplateRoleLabels[change.role] ?? change.role}，{change.property}
                  </p>
                  <p style={{ overflowWrap: 'anywhere' }}>
                    原直接值：{change.before.length ? change.before.join('；') : '无直接值'}；目标：
                    {JSON.stringify(change.target)}
                  </p>
                </li>
              ))}
          </ol>
          {view.plan.changes.length > pageSize && (
            <p>
              <button
                className="secondary-button"
                disabled={blocked || changePage === 0}
                onClick={() => setChangePage((value) => value - 1)}
              >
                上组变更
              </button>
              第{changePage + 1}／{Math.ceil(view.plan.changes.length / pageSize)}组
              <button
                className="secondary-button"
                disabled={blocked || (changePage + 1) * pageSize >= view.plan.changes.length}
                onClick={() => setChangePage((value) => value + 1)}
              >
                下组变更
              </button>
            </p>
          )}
          {view.plan.unresolvedFields.length > 0 && (
            <ul>
              {view.plan.unresolvedFields.map((item) => (
                <li key={item}>{item}</li>
              ))}
            </ul>
          )}
          {!view.output && (
            <TemplateFonts
              plan={view.plan}
              busy={blocked}
              checkFonts={checkFonts}
              fontHost={fontHost}
            />
          )}
          {!view.output && (
            <p>
              <button
                className="secondary-button"
                disabled={blocked}
                onClick={() => session.cancel()}
              >
                取消本次预览
              </button>
              <button
                className="secondary-button"
                disabled={blocked}
                onClick={() => void session.apply()}
              >
                确认生成独立副本
              </button>
            </p>
          )}
        </section>
      )}
      {view.output && (
        <section aria-label="独立DOCX副本与恢复">
          <h3>独立副本与原始字节恢复</h3>
          <p style={{ overflowWrap: 'anywhere' }}>输出SHA-256：{view.output.afterSha256}</p>
          <p>
            已检查{view.output.unchangedPartCount}
            个非目标部件的完整解压字节。包和SHA检查不代表原生格式验收通过。请下载后用Word或WPS核对排版。
          </p>
          <button className="secondary-button" disabled={blocked} onClick={() => download(false)}>
            下载独立模板副本
          </button>
          <label>
            上传已下载的副本，核验SHA与包内容
            <input
              type="file"
              accept=".docx"
              disabled={blocked}
              onChange={(event) => {
                const file = event.currentTarget.files?.[0];
                event.currentTarget.value = '';
                if (file && !blocked) void session.verifySavedOutput(file);
              }}
            />
          </label>
          <p>
            恢复仅接受本会话输出SHA精确匹配的文件；有后续修改时拒绝。刷新或清空会结束本会话恢复能力。恢复通过后另行下载，不覆盖磁盘文件。
          </p>
          <button
            className="secondary-button"
            disabled={blocked || !view.savedOutputVerified || view.restoredReady}
            onClick={() => void session.restore()}
          >
            核验后恢复原始字节
          </button>
          <button
            className="secondary-button"
            disabled={blocked || !view.restoredReady}
            onClick={() => download(true)}
          >
            下载原始字节恢复副本
          </button>
        </section>
      )}
      {view.busy && <p role="status">正在本地处理，请等待完成…</p>}
      {view.status && <p role="status">{view.status}</p>}
      {(view.error || downloadError) && (
        <p className="error-card" role="alert">
          {view.error || downloadError}
        </p>
      )}
      {view.inspection && (
        <button className="secondary-button" disabled={blocked} onClick={() => session.clear()}>
          清空本会话文件与恢复凭据
        </button>
      )}
    </details>
  );
}
