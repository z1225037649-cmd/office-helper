import { StampFavorite } from './StampFavorite';
import { edgeStampPosition, stampSlice, thumbnailPages } from '../features/file-tools/pdf-preview';
import {
  batchOutputs,
  processQueue,
  type BatchItem,
  type BatchAction,
} from '../features/file-tools/batch-queue';
import { PresetControls } from './PresetControls';
import {
  captureOverlays,
  overlayDefaults,
  pdfPresetLibrary,
  type PdfOverlaySettings,
} from '../features/file-tools/pdf-presets';
import { stampPageNumbers } from '../features/file-tools/layout';
import { useEffect, useLayoutEffect, useRef, useState, type PointerEvent } from 'react';
import {
  maskKinds,
  maskSensitive,
  pageNumbers,
  renamedFile,
  type MaskKind,
} from '../features/file-tools/layout';
import {
  LocalReader,
  openPdfDocument,
  readLocalFile,
  supportedFiles,
  type OcrMode,
  type ReadPage,
} from '../features/file-tools/reader';
import {
  arrangePdf,
  convertPdf,
  packageFiles,
  pagesToXlsx,
  type OutputFile,
} from '../features/file-tools/outputs';
import { backupFiles, downloadFile } from '../services/local-files';
import { NativeOfficeUnavailableError } from '../services/native-office';
import {
  editPdf,
  preparePdfPreview,
  prepareStampPng,
  validatePngBytes,
  type PdfEditOptions,
} from '../features/file-tools/pdf-edit';
import { canvasBlob, renderPdfPage } from '../features/file-tools/pdf-render';
import './pdf-edit.css';

const operations = {
  read: '提取文字、图片转表格与脱敏',
  arrange: 'PDF 合并、提取、排序与拆分',
  pdfEdit: 'PDF 盖章、水印、打码与调整',
  convert: '批量转 PDF',
  rename: '批量重命名副本',
  search: '搜索文件夹中的文字',
};
type Operation = keyof typeof operations;
const accept = '.pdf,.txt,.csv,.tsv,.xlsx,.docx,.png,.jpg,.jpeg,.bmp,.webp';
const pageHint = '全部页，或填 3,1-2';

function PageEditor({
  initial,
  working,
  setWorking,
}: {
  initial: ReadPage[];
  working: boolean;
  setWorking: (value: boolean) => void;
}) {
  const [pages, setPages] = useState(() =>
    initial.map((page) => ({ ...page, text: page.text.replace(/\r\n?/gu, '\n') })),
  );
  const [current, setCurrent] = useState(0);
  const [kinds, setKinds] = useState<MaskKind[]>(maskKinds);
  const [full, setFull] = useState(false);
  const [message, setMessage] = useState('');
  const editor = useRef<HTMLTextAreaElement>(null);
  const page = pages[current]!;
  function edit(text: string) {
    setPages(pages.map((value, i) => (i === current ? { ...value, text } : value)));
    setMessage('');
  }
  function mask(scope: 'all' | 'selection') {
    if (!kinds.length) return setMessage('请至少勾选一种号码。');
    let count = 0;
    try {
      const next = pages.map((value, i) => {
        if (i !== current && scope === 'selection') return value;
        const label =
          scope === 'all' && value.label
            ? maskSensitive(value.label, kinds, 0, value.label.length, full)
            : { text: value.label, count: 0 };
        const result = !value.text
          ? { text: '', count: 0 }
          : scope === 'all'
            ? maskSensitive(value.text, kinds, 0, value.text.length, full)
            : maskSensitive(
                value.text,
                kinds,
                editor.current!.selectionStart,
                editor.current!.selectionEnd,
                full,
              );
        count += result.count + label.count;
        return { ...value, label: label.text, text: result.text };
      });
      setPages(next);
      setMessage(`已遮盖 ${count} 处完整号码。请检查所有页面后再导出。`);
    } catch (reason) {
      setMessage(reason instanceof Error ? reason.message : '请先选中文字。');
    }
  }
  async function save(excel: boolean) {
    setWorking(true);
    try {
      const text = pages
        .map((p) => (pages.length === 1 ? p.text : `【${p.label}】\n${p.text}`))
        .join('\n\n');
      if (excel) downloadFile('提取表格.xlsx', await pagesToXlsx(pages));
      else
        downloadFile(
          '提取文字.txt',
          new Blob(['\ufeff', text], { type: 'text/plain;charset=utf-8' }),
        );
    } catch (reason) {
      setMessage(reason instanceof Error ? reason.message : '无法导出，请检查内容。');
    } finally {
      setWorking(false);
    }
  }
  return (
    <fieldset disabled={working}>
      <legend>核对文字和表格</legend>
      {pages.length > 1 && (
        <label>
          当前页面
          <select value={current} onChange={(e) => setCurrent(Number(e.target.value))}>
            {pages.map((p, i) => (
              <option value={i} key={i}>
                {p.label}
              </option>
            ))}
          </select>
        </label>
      )}
      {page.confidence !== undefined && (
        <p>本地 OCR 置信度 {page.confidence}%，请核对数字与分列。</p>
      )}
      <p>每行对应一行数据，制表符分列。导出包含所有页，每页一张工作表。</p>
      {page.table && (
        <p>
          提取可见单元格，按文字导出。格内换行显示为 {'\\n'}，制表符显示为 {'\\t'}，反斜杠显示为{' '}
          {'\\\\'}。下载 Excel 时还原。
        </p>
      )}
      <textarea
        ref={editor}
        aria-label="可编辑的识别内容"
        rows={9}
        wrap="off"
        value={page.text}
        onChange={(e) => edit(e.target.value)}
      />
      <button
        className="secondary-button"
        onClick={() => {
          const field = editor.current!;
          field.setRangeText('\t', field.selectionStart, field.selectionEnd, 'end');
          edit(field.value);
          field.focus();
        }}
      >
        在光标处插入分列符
      </button>
      <details>
        <summary>遮盖敏感号码</summary>
        <p>在上面选中一段文字，或处理全部页面。遮盖仅作用于导出的文字和表格。</p>
        {maskKinds.map((kind) => (
          <label className="tool-option" key={kind}>
            <input
              type="checkbox"
              checked={kinds.includes(kind)}
              onChange={(e) =>
                setKinds(e.target.checked ? [...kinds, kind] : kinds.filter((k) => k !== kind))
              }
            />
            {kind}
          </label>
        ))}
        <label className="tool-option">
          <input type="checkbox" checked={full} onChange={(e) => setFull(e.target.checked)} />
          遮盖全部数字
        </label>
        <div className="preview-buttons">
          <button className="secondary-button" onClick={() => mask('selection')}>
            遮盖选中范围
          </button>
          <button className="secondary-button" onClick={() => mask('all')}>
            遮盖所有页
          </button>
        </div>
      </details>
      {message && <p role="status">{message}</p>}
      <div className="preview-buttons">
        <button className="primary-button" onClick={() => void save(true)}>
          下载 Excel
        </button>
        <button className="secondary-button" onClick={() => void save(false)}>
          下载 TXT
        </button>
      </div>
    </fieldset>
  );
}

interface Input {
  file: File;
  pages: string;
}
function FileOperation({
  op,
  busy,
  working,
  setWorking,
}: {
  op: Operation;
  busy: boolean;
  working: boolean;
  setWorking: (value: boolean) => void;
}) {
  const [inputs, setInputs] = useState<Input[]>([]);
  const [mode, setMode] = useState<OcrMode>('auto');
  const [split, setSplit] = useState(false);
  const [repeatHeader, setRepeatHeader] = useState(false);
  const [originalLayout, setOriginalLayout] = useState(false);
  const [canUseBuiltin, setCanUseBuiltin] = useState(false);
  const [rule, setRule] = useState('{日期}-{编号}-{原名}');
  const [query, setQuery] = useState('');
  const [status, setStatus] = useState('');
  const [error, setError] = useState('');
  const [pages, setPages] = useState<ReadPage[]>();
  const [details, setDetails] = useState<string[]>([]);
  const [output, setOutput] = useState<OutputFile>();
  const cancelled = useRef(false);
  const running = useRef(false);
  const batch = op === 'convert' || op === 'rename';
  const [queue, setQueue] = useState<BatchItem[]>([]);
  const successes = batchOutputs(queue);
  const failed = queue.filter((item) => item.state === 'failed').length;
  const pending = queue.filter((item) => item.state === 'pending').length;
  const active = queue.some((item) => item.state === 'running');
  const started = queue.length > pending;
  const search = op === 'search';
  const arrange = op === 'arrange';
  const read = op === 'read';
  const limit = search ? 300 : read ? 1 : 30;
  function reset() {
    if (batch) setQueue(inputs.map(() => ({ state: 'pending' })));
    setError('');
    setCanUseBuiltin(false);
    setStatus('');
    setDetails([]);
    setOutput(undefined);
    setPages(undefined);
  }
  function select(files: File[]) {
    if (!files.length) return;
    reset();
    setInputs([]);
    setQueue([]);
    const selected = batch
      ? files
      : files.filter((file) => supportedFiles.test(file.name) && !file.name.startsWith('~$'));
    if (arrange && selected.some((file) => !/\.pdf$/iu.test(file.name)))
      return setError('页面整理仅支持 PDF 文件。');
    if (!selected.length) return setError('没有找到支持的文档或图片。');
    if (!batch && !search && selected.length !== files.length)
      return setError('所选文件中含有不支持的格式。');
    if (selected.length > limit) return setError(`一次最多处理 ${limit} 份文件，请分批选择。`);
    if (!search && selected.reduce((sum, file) => sum + file.size, 0) > 100 * 1024 * 1024)
      return setError('所选文件合计超过 100 MB，请分批处理。');
    if (batch) setQueue(selected.map(() => ({ state: 'pending' })));
    setInputs(selected.map((file) => ({ file, pages: '' })));
  }
  async function searchFiles(reader: LocalReader) {
    const result: string[] = [];
    let found = 0;
    let skipped = 0;
    for (const [index, { file }] of inputs.entries()) {
      if (cancelled.current) break;
      setStatus(`${index + 1}/${inputs.length} · ${file.name}`);
      const path = file.webkitRelativePath || file.name;
      try {
        const content = await reader.read(file, '', mode);
        if (!content.some((p) => p.text.trim())) throw new Error('未提取到可检索文字');
        for (const page of content) {
          const at = page.text.toLocaleLowerCase().indexOf(query.trim().toLocaleLowerCase());
          if (at < 0) continue;
          found++;
          if (found <= 300)
            result.push(
              `${path} · ${page.label} · 第 ${page.text.slice(0, at).split('\n').length} 行\n${page.text.slice(Math.max(0, at - 32), at + query.trim().length + 50)}`,
            );
        }
      } catch (reason) {
        skipped++;
        result.push(`${path} · ${reason instanceof Error ? reason.message : '读取失败'}`);
      }
    }
    setStatus(
      `命中 ${found} 个页面或工作表，${skipped} 份文件未读出。${found > 300 ? '仅显示前 300 条命中。' : ''}`,
    );
    setDetails(result);
  }

  async function processBatch(reader: LocalReader, action: BatchAction) {
    const next = await processQueue(
      queue,
      action,
      async (index, used) => {
        const { file } = inputs[index]!;
        setStatus(`${index + 1}/${inputs.length} · ${file.name}`);
        if (!supportedFiles.test(file.name) || file.name.startsWith('~$'))
          throw new Error('不支持该文件格式或临时文件。');
        if (op === 'rename') {
          const text = rule.includes('{内容}')
            ? ((await reader.read(file, /\.pdf$/iu.test(file.name) ? '1' : ''))[0]?.text ?? '')
            : '';
          return { name: renamedFile(file, rule, index, text, used), blob: file };
        }
        if (/\.pdf$/iu.test(file.name)) throw new Error('请选用文档、表格、文字或图片转换为 PDF。');
        return convertPdf(file, used, repeatHeader, action !== 'builtin' && originalLayout);
      },
      setQueue,
      () => cancelled.current,
    );
    const failures = next.filter((item) => item.state === 'failed');
    if (failures.length) {
      setError(failures.length === 1 ? failures[0]!.message : '部分文件处理失败，请查看逐项原因。');
      setCanUseBuiltin(op === 'convert' && failures.some((item) => item.builtin));
    }
    setStatus('');
  }

  async function downloadBatch() {
    if (busy || working || running.current) return;
    running.current = true;
    setWorking(true);
    setStatus('正在打包成功项…');
    try {
      const archive = await packageFiles(
        successes,
        op === 'rename' ? '重命名副本.zip' : '转换结果.zip',
      );
      downloadFile(archive.name, archive.blob);
      setStatus('');
    } catch (reason) {
      setStatus(reason instanceof Error ? reason.message : '打包失败，请逐项下载。');
    } finally {
      running.current = false;
      setWorking(false);
    }
  }
  async function run(action: BatchAction = 'pending') {
    if (busy || working || running.current) return;
    running.current = true;
    if (!batch) reset();
    else {
      setError('');
      setCanUseBuiltin(false);
    }
    setWorking(true);
    cancelled.current = false;
    setStatus('正在本机处理…');
    const reader = new LocalReader(setStatus);
    try {
      if (!search && !started)
        backupFiles(
          inputs
            .map((input) => input.file)
            .filter(
              (file) =>
                supportedFiles.test(file.name) &&
                !file.name.startsWith('~$') &&
                !(op === 'convert' && /\.pdf$/iu.test(file.name)),
            ),
        );
      if (read) {
        const first = inputs[0]!;
        const content = await readLocalFile(first.file, first.pages, mode, setStatus);
        if (!content.some((page) => page.text.trim()))
          throw new Error('没有读到文字。扫描件请选“每页识别”，或换用清晰图片。');
        setPages(content);
        setStatus(`已读取 ${content.length} 页或工作表。`);
      } else if (arrange) {
        const planned = await arrangePdf(inputs, split);
        setOutput(planned.output);
        setStatus(`共 ${planned.count} 页，${split ? '逐页输出并打包' : '已按指定顺序合并'}。`);
      } else if (search) await searchFiles(reader);
      else await processBatch(reader, action);
      if (cancelled.current) setStatus('处理已停止。');
    } catch (reason) {
      setStatus('');
      setError(reason instanceof Error ? reason.message : '无法处理所选文件。');
      setCanUseBuiltin(op === 'convert' && reason instanceof NativeOfficeUnavailableError);
    } finally {
      try {
        await reader.close();
      } finally {
        running.current = false;
        setWorking(false);
      }
    }
  }
  return (
    <>
      <fieldset disabled={busy || working}>
        {op === 'convert' && (
          <>
            <label className="tool-option">
              <input
                type="checkbox"
                checked={originalLayout}
                onChange={(event) => {
                  reset();
                  setOriginalLayout(event.target.checked);
                }}
              />
              使用本机 WPS 文字 / WPS 表格保留原版式
            </label>
            <p>
              {originalLayout
                ? '在本机用 WPS 文字和 WPS 表格导出 DOCX 和 XLSX，保留插图、图表和打印布局。表格按工作簿的打印区域导出。其他格式使用本地排版。'
                : '使用助手内置工具转换，无需调用本机 WPS。DOCX 正文、可见表格和文本会重新排版，可搜索和复制文字。Word 普通表格最多保留 8 列的行列结构，复杂表格按段落排列。图片单独成页。'}
            </p>
          </>
        )}
        {search && <p>搜索 DOCX、TXT、CSV、TSV、XLSX、PDF 和图片。最多 300 份，逐份在本机读取。</p>}
        <label>
          {search ? '选择文件夹' : '选择本机文件'}
          <input
            type="file"
            multiple={!read}
            accept={arrange ? '.pdf' : op === 'convert' ? accept.replace('.pdf,', '') : accept}
            {...(search ? { webkitdirectory: '' } : {})}
            onChange={(event) => {
              select(Array.from(event.currentTarget.files ?? []));
              event.currentTarget.value = '';
            }}
          />
        </label>
        {search && (
          <label>
            查找内容
            <input
              value={query}
              maxLength={150}
              onChange={(e) => {
                reset();
                setQuery(e.target.value);
              }}
            />
          </label>
        )}
        {!!inputs.length &&
          (batch ? (
            <p>
              本次选择 {inputs.length}{' '}
              份文件。更换文件、修改参数或切换工具会清空本次结果，请先下载。
            </p>
          ) : search ? (
            <p>已选择 {inputs.length} 份可检索文件</p>
          ) : (
            <ol className="tool-list">
              {inputs.map(({ file, pages }, i) => (
                <li key={i}>
                  {file.name}
                  {(arrange || read) && /\.pdf$/iu.test(file.name) && (
                    <label>
                      页码与顺序
                      <input
                        placeholder={pageHint}
                        value={pages}
                        onChange={(e) => {
                          reset();
                          setInputs(
                            inputs.map((item, n) =>
                              n === i ? { file, pages: e.target.value } : item,
                            ),
                          );
                        }}
                      />
                    </label>
                  )}
                  {arrange && i > 0 && (
                    <button
                      className="secondary-button"
                      onClick={() => {
                        reset();
                        const next = [...inputs];
                        next.splice(i - 1, 0, ...next.splice(i, 1));
                        setInputs(next);
                      }}
                    >
                      上移
                    </button>
                  )}
                </li>
              ))}
            </ol>
          ))}
        {op === 'convert' &&
          inputs.some(
            ({ file }) =>
              /\.(?:csv|tsv)$/iu.test(file.name) ||
              (!originalLayout && /\.(?:docx|xlsx)$/iu.test(file.name)),
          ) && (
            <label className="tool-option">
              <input
                type="checkbox"
                checked={repeatHeader}
                onChange={(e) => {
                  reset();
                  setRepeatHeader(e.target.checked);
                }}
              />
              表格跨页时重复首行表头
            </label>
          )}
        {arrange && (
          <label className="tool-option">
            <input
              type="checkbox"
              checked={split}
              onChange={(e) => {
                reset();
                setSplit(e.target.checked);
              }}
            />
            每页单独保存，打包成 ZIP
          </label>
        )}
        {(read || search) && (
          <label>
            本地中英文识别
            <select
              value={mode}
              onChange={(e) => {
                reset();
                setMode(e.target.value as OcrMode);
              }}
            >
              <option value="auto">识别图片和没有文字的 PDF 页</option>
              <option value="always">图片和 PDF 每页识别</option>
              <option value="off">只读已有文字</option>
            </select>
          </label>
        )}
        {op === 'rename' && (
          <label>
            命名规则
            <input
              maxLength={120}
              value={rule}
              onChange={(e) => {
                reset();
                setRule(e.target.value);
              }}
            />
            <small>
              可用 {'{原名} {日期} {编号} {内容}'}
              。日期取修改日期，内容取首行。保留扩展名，重名自动加序号。
            </small>
          </label>
        )}
        {(!batch || !started || pending > 0) && (
          <button
            className="primary-button"
            disabled={!inputs.length || (search && !query.trim())}
            onClick={() => void run()}
          >
            {search ? '开始搜索' : read ? '读取并核对' : started ? '继续未处理项' : '生成预览'}
          </button>
        )}
        {batch && failed > 0 && (
          <button className="secondary-button" onClick={() => void run('failed')}>
            仅重试失败项
          </button>
        )}
      </fieldset>
      {working && inputs.length > 1 && !arrange && (!batch || active) && (
        <button
          className="secondary-button"
          onClick={() => {
            cancelled.current = true;
            setStatus('将在当前文件读取后停止…');
          }}
        >
          停止后续处理
        </button>
      )}
      {error && (
        <div role="alert" className="error-card native-office-fallback">
          <p>{error}</p>
          {canUseBuiltin && (
            <>
              <p>
                仅重试 WPS
                不可用的失败项。内置转换会重新排版，插图、图表和打印布局可能变化，请核对生成结果。
              </p>
              <button
                type="button"
                className="secondary-button"
                disabled={busy || working}
                onClick={() => {
                  if (queue.length === 1) setOriginalLayout(false);
                  void run('builtin');
                }}
              >
                改用内置 DOCX/PDF 工具生成预览
              </button>
            </>
          )}
        </div>
      )}
      {status && <p role="status">{status}</p>}
      {batch && queue.length > 0 && (
        <section aria-label="文件处理队列">
          <p role="status">
            共 {queue.length} 份 · 成功 {successes.length} · 失败 {failed} · 待处理 {pending}
            {active ? ' · 处理中 1' : ''}
          </p>
          {successes.length > 1 && (
            <button
              className="primary-button"
              disabled={busy || working}
              onClick={() => void downloadBatch()}
            >
              打包下载成功项（{successes.length}）
            </button>
          )}
          <ol className="tool-list">
            {queue.map((item, index) => (
              <li key={index}>
                {index + 1}. {inputs[index]!.file.name} ·{' '}
                {item.state === 'done' ? (
                  <>
                    成功{' '}
                    <button
                      className="secondary-button"
                      disabled={busy || working}
                      onClick={() => downloadFile(item.output.name, item.output.blob)}
                    >
                      下载 {item.output.name}
                    </button>
                  </>
                ) : item.state === 'failed' ? (
                  <>
                    失败：{item.message}{' '}
                    <button
                      className="secondary-button"
                      disabled={working || busy}
                      aria-label={`重试第 ${index + 1} 项`}
                      onClick={() => void run(index)}
                    >
                      重试
                    </button>
                  </>
                ) : item.state === 'running' ? (
                  '处理中'
                ) : (
                  '待处理'
                )}
              </li>
            ))}
          </ol>
        </section>
      )}
      {!!details.length && (
        <ol className="tool-list">
          {details.map((text, index) => (
            <li key={index}>{text}</li>
          ))}
        </ol>
      )}
      {pages && <PageEditor initial={pages} working={working || busy} setWorking={setWorking} />}
      {output && (
        <button
          className="primary-button"
          disabled={working || busy}
          onClick={() => downloadFile(output.name, output.blob)}
        >
          下载 {output.name}
        </button>
      )}
    </>
  );
}

type Redaction = NonNullable<PdfEditOptions['redactions']>[number];
type PageRotation = NonNullable<PdfEditOptions['rotations']>[number];
interface PdfUiSettings extends PdfOverlaySettings {
  compress: boolean;
  dpi: 96 | 150 | 200;
  jpegQuality: number;
}
const pdfDefaults: PdfUiSettings = {
  ...overlayDefaults,
  compress: false,
  dpi: 150,
  jpegQuality: 0.8,
};
const clampRatio = (value: number) => Math.min(1, Math.max(0, value));
const fileSize = (bytes: number) =>
  bytes < 1024 * 1024
    ? (bytes / 1024).toFixed(1) + ' KB'
    : (bytes / 1024 / 1024).toFixed(2) + ' MB';

const stampRequests = new Set<() => Promise<void>>();
let processingStamp = false;
function scheduleStampPreparation(prepare: () => Promise<void>) {
  stampRequests.add(prepare);
  if (!processingStamp) {
    processingStamp = true;
    void (async () => {
      try {
        // Serialize across panel remounts too; cleanup removes superseded queued requests.
        while (stampRequests.size) {
          const next = stampRequests.values().next().value;
          if (!next) break;
          stampRequests.delete(next);
          await next();
        }
      } finally {
        processingStamp = false;
      }
    })();
  }
  return () => {
    stampRequests.delete(prepare);
  };
}

interface PageView {
  url: string;
  widthPt: number;
  heightPt: number;
  page: number;
}
interface StampView {
  bytes: Uint8Array;
  url: string;
  width: number;
  height: number;
}

function previewStamp(
  page: PageView,
  image: StampView,
  settings: PdfUiSettings,
  order: readonly number[],
) {
  const index = order.indexOf(page.page);
  if (index < 0) return;
  const full = (settings.stampWidth * 72) / 25.4;
  const aspect = image.height / image.width;
  const cross = settings.stampMode === 'crossPage';
  const part = cross ? stampSlice(image.width, index, order.length) : stampSlice(image.width, 0, 1);
  const box = cross
    ? edgeStampPosition(
        page.widthPt,
        page.heightPt,
        full,
        part.ratio,
        aspect,
        settings.stampEdge,
        settings.stampY,
      )
    : {
        x: page.widthPt * settings.stampX - full / 2,
        y: page.heightPt * (1 - settings.stampY) - (full * aspect) / 2,
        width: full,
        height: full * aspect,
      };
  return {
    frame: {
      left: (100 * box.x) / page.widthPt + '%',
      top: 100 * (1 - (box.y + box.height) / page.heightPt) + '%',
      width: (100 * box.width) / page.widthPt + '%',
      height: (100 * box.height) / page.heightPt + '%',
      opacity: settings.stampOpacity,
    },
    image: {
      width: 100 / part.ratio + '%',
      maxWidth: 'none',
      height: '100%',
      transform: 'translateX(' + (-100 * part.start) / image.width + '%)',
    },
  };
}

function PdfEditPanel({
  busy,
  working,
  setWorking,
}: {
  busy: boolean;
  working: boolean;
  setWorking: (value: boolean) => void;
}) {
  const [file, setFile] = useState<File>();
  const [settings, setSettings] = useState<PdfUiSettings>(pdfDefaults);
  const [rotations, setRotations] = useState<PageRotation[]>([]);
  const [normalize, setNormalize] = useState(false);
  const [rotationSpec, setRotationSpec] = useState('');
  const [rotationAngle, setRotationAngle] = useState<90 | 180 | 270>(90);
  const [current, setCurrent] = useState(1);
  const [total, setTotal] = useState(0);
  const [previewBytes, setPreviewBytes] = useState<Uint8Array>();
  const [preview, setPreview] = useState<PageView>();
  const [thumbnails, setThumbnails] = useState<PageView[]>([]);
  const [thumbnailError, setThumbnailError] = useState('');
  const [overview, setOverview] = useState(false);
  const renderChain = useRef(Promise.resolve());
  const [preparing, setPreparing] = useState(false);
  const [rendering, setRendering] = useState(false);
  const [stampFile, setStampFile] = useState<File>();
  const [stampImage, setStampImage] = useState<StampView>();
  const [stampLoading, setStampLoading] = useState(false);
  const [redactions, setRedactions] = useState<Redaction[]>([]);
  const [draft, setDraft] = useState<Redaction>();
  const [interaction, setInteraction] = useState<'stamp' | 'redact'>('stamp');
  const [output, setOutput] = useState<OutputFile>();
  const [showResult, setShowResult] = useState(false);
  const [status, setStatus] = useState('');
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');
  const overlay = useRef<HTMLCanvasElement>(null);
  const sheet = useRef<HTMLDivElement>(null);
  const drag = useRef<
    { kind: 'stamp' | 'redact'; x: number; y: number; pointer: number } | undefined
  >(undefined);
  const running = useRef(false);
  const disabled = busy || working;
  const loading = preparing || rendering;

  function invalidate() {
    setOutput(undefined);
    setShowResult(false);
    setStatus('');
    setError('');
  }
  function update(next: Partial<PdfUiSettings>) {
    invalidate();
    setSettings((previous) => ({ ...previous, ...next }));
  }
  function geometryChanged() {
    invalidate();
    setPreview(undefined);
    setPreviewBytes(undefined);
    setDraft(undefined);
    drag.current = undefined;
    if (redactions.length) {
      setRedactions([]);
      setNotice('页面方向或尺寸已改变，原涂黑框已清空。请在新预览上重新框选。');
    }
  }
  function chooseFile(next?: File) {
    if (!next) return;
    invalidate();
    setFile(undefined);
    setPreviewBytes(undefined);
    setPreview(undefined);
    setTotal(0);
    setCurrent(1);
    setRotations([]);
    setNormalize(false);
    setRotationSpec('');
    setRedactions([]);
    setDraft(undefined);
    setSettings(pdfDefaults);
    setStampFile(undefined);
    setNotice('');
    if (!/\.pdf$/iu.test(next.name)) return setError('请选择一份 PDF 文件。');
    if (next.size > 40 * 1024 * 1024) return setError('单个 PDF 最多 40 MB。');
    setFile(next);
  }

  useEffect(() => {
    let active = true;
    setPreviewBytes(undefined);
    setPreview(undefined);
    setPreparing(!!file);
    if (file)
      void preparePdfPreview(file, { rotations, normalizeToA4: normalize })
        .then((bytes) => {
          if (active) setPreviewBytes(bytes);
        })
        .catch((reason: unknown) => {
          if (active) setError(reason instanceof Error ? reason.message : 'PDF 预览无法生成。');
        })
        .finally(() => {
          if (active) setPreparing(false);
        });
    return () => {
      active = false;
    };
  }, [file, rotations, normalize]);

  useLayoutEffect(() => {
    let active = true;
    const urls: string[] = [];
    setPreview(undefined);
    setThumbnails([]);
    setThumbnailError('');
    setRendering(!!previewBytes);
    if (previewBytes)
      renderChain.current = renderChain.current
        .then(async () => {
          if (!active) return;
          const bytes =
            showResult && output ? new Uint8Array(await output.blob.arrayBuffer()) : previewBytes;
          if (!active) return;
          const pdf = await openPdfDocument(bytes);
          try {
            if (!active) return;
            setTotal(pdf.numPages);
            const focus = Math.min(current, pdf.numPages);
            async function render(page: number, small: boolean) {
              const rendered = await renderPdfPage(
                pdf,
                page,
                small ? { dpi: 48, maxDimension: 240 } : { dpi: 110, maxDimension: 1600 },
              );
              try {
                if (!active) return;
                const blob = await canvasBlob(rendered.canvas);
                if (!active) return;
                const url = URL.createObjectURL(blob);
                urls.push(url);
                return { page, url, widthPt: rendered.widthPt, heightPt: rendered.heightPt };
              } finally {
                rendered.dispose();
              }
            }
            const main = await render(focus, false);
            if (!active || !main) return;
            setPreview(main);
            if (overview && pdf.numPages > 1) {
              const views: PageView[] = [];
              for (const page of thumbnailPages(focus, pdf.numPages)) {
                if (!active) return;
                const view = page === focus ? main : await render(page, true);
                if (view) views.push(view);
              }
              if (active) setThumbnails(views);
            }
          } finally {
            await pdf.destroy();
          }
        })
        .catch((reason: unknown) => {
          if (active) {
            const message = reason instanceof Error ? reason.message : '页面无法预览。';
            if (urls.length) setThumbnailError(message);
            else setError(message);
          }
        })
        .finally(() => {
          if (active) setRendering(false);
        });
    return () => {
      active = false;
      for (const url of urls) URL.revokeObjectURL(url);
    };
  }, [previewBytes, current, showResult, output, overview]);

  useEffect(() => {
    let active = true;
    let url: string | undefined;
    let cancel: (() => void) | undefined;
    setStampImage(undefined);
    setStampLoading(settings.stamp && !!stampFile);
    if (settings.stamp && stampFile) {
      cancel = scheduleStampPreparation(async () => {
        try {
          const bytes = await prepareStampPng(
            stampFile,
            settings.removeWhite,
            settings.whiteStrength,
          );
          if (!active) return;
          url = URL.createObjectURL(
            new Blob([new Uint8Array(bytes).buffer], { type: 'image/png' }),
          );
          setStampImage({ bytes, url, ...validatePngBytes(bytes) });
        } catch (reason: unknown) {
          if (active) setError(reason instanceof Error ? reason.message : '印章图片无法读取。');
        } finally {
          if (active) setStampLoading(false);
        }
      });
    }
    return () => {
      active = false;
      cancel?.();
      if (url) URL.revokeObjectURL(url);
    };
  }, [stampFile, settings.stamp, settings.removeWhite, settings.whiteStrength]);

  useLayoutEffect(() => {
    const canvas = overlay.current;
    if (!canvas || !preview || showResult) return;
    const scale = Math.min(2, 1600 / Math.max(preview.widthPt, preview.heightPt));
    canvas.width = Math.ceil(preview.widthPt * scale);
    canvas.height = Math.ceil(preview.heightPt * scale);
    const context = canvas.getContext('2d');
    if (!context) return;
    context.scale(scale, scale);
    for (const region of [...redactions, ...(draft ? [draft] : [])]) {
      if (region.page !== current) continue;
      context.fillStyle = '#000';
      context.fillRect(
        region.xRatio * preview.widthPt,
        region.yRatio * preview.heightPt,
        region.wRatio * preview.widthPt,
        region.hRatio * preview.heightPt,
      );
    }
    if (settings.watermark && settings.watermarkText.trim()) {
      context.save();
      context.globalAlpha = settings.watermarkOpacity;
      context.fillStyle = '#6b7280';
      context.font = settings.watermarkSize + 'px Microsoft YaHei, sans-serif';
      context.textAlign = 'center';
      context.textBaseline = 'middle';
      context.translate(preview.widthPt / 2, preview.heightPt / 2);
      context.rotate((-settings.watermarkAngle * Math.PI) / 180);
      const text = settings.watermarkText.trim();
      if (settings.tiled) {
        const extent = Math.hypot(preview.widthPt, preview.heightPt) / 2;
        const dx = Math.max(180, context.measureText(text).width + 70);
        const dy = Math.max(110, settings.watermarkSize * 4);
        const rows = Math.ceil(extent / dy);
        const columns = Math.ceil(extent / dx);
        for (let row = -rows; row <= rows; row++)
          for (let column = -columns; column <= columns; column++)
            context.fillText(text, column * dx, row * dy);
      } else context.fillText(text, 0, 0);
      context.restore();
    }
    if (settings.pageNumber && !(settings.skipFirst && current === 1)) {
      context.fillStyle = '#333';
      context.font = settings.numberSize + 'px Microsoft YaHei, sans-serif';
      context.textAlign = settings.numberPosition === 'bottom-center' ? 'center' : 'right';
      context.textBaseline = 'middle';
      const text =
        '第 ' +
        current +
        ' 页' +
        (settings.numberFormat === 'page-of-total' ? ' / 共 ' + total + ' 页' : '');
      context.fillText(
        text,
        settings.numberPosition === 'bottom-center' ? preview.widthPt / 2 : preview.widthPt - 20,
        preview.heightPt - 16 - settings.numberSize * 0.8,
      );
    }
    return () => {
      canvas.width = 0;
      canvas.height = 0;
    };
  }, [preview, current, total, settings, redactions, draft, showResult]);

  let stampOrder: number[] = [];
  let stampPageError = '';
  const stampSpec = settings.stampPages.trim() === '全部' ? '' : settings.stampPages;
  if (settings.stamp && total) {
    try {
      stampOrder = stampPageNumbers(stampSpec, total, settings.stampMode);
      if (settings.stampMode === 'crossPage' && stampImage)
        stampSlice(stampImage.width, 0, stampOrder.length);
    } catch (reason) {
      stampOrder = [];
      stampPageError = reason instanceof Error ? reason.message : '请检查盖章页码。';
    }
  }
  const stampHere = stampOrder.includes(current);
  const placement =
    preview && stampImage ? previewStamp(preview, stampImage, settings, stampOrder) : undefined;
  function rotate(spec: string, angle: 90 | 180 | 270) {
    try {
      const selected = new Set(pageNumbers(spec, total));
      const next = new Map(rotations.map((item) => [item.page, item.angle]));
      for (const page of selected) {
        const value = ((next.get(page) ?? 0) + angle) % 360;
        if (value) next.set(page, value as 90 | 180 | 270);
        else next.delete(page);
      }
      geometryChanged();
      setRotations([...next].map(([page, value]) => ({ page, angle: value })));
    } catch (reason) {
      setError(reason instanceof Error ? reason.message : '请检查旋转页码。');
    }
  }
  function point(event: PointerEvent<HTMLElement>) {
    const bounds = sheet.current!.getBoundingClientRect();
    return {
      x: clampRatio((event.clientX - bounds.left) / bounds.width),
      y: clampRatio((event.clientY - bounds.top) / bounds.height),
    };
  }
  function beginPointer(event: PointerEvent<HTMLElement>, stampDrag = false) {
    if (disabled || loading || showResult || !preview || event.button !== 0) return;
    const p = point(event);
    if (interaction === 'redact' && !stampDrag) {
      drag.current = { kind: 'redact', ...p, pointer: event.pointerId };
      setDraft({ page: current, xRatio: p.x, yRatio: p.y, wRatio: 0, hRatio: 0 });
    } else if (settings.stamp && stampImage && stampHere) {
      drag.current = {
        kind: 'stamp',
        x: stampDrag ? p.x - settings.stampX : 0,
        y: stampDrag ? p.y - settings.stampY : 0,
        pointer: event.pointerId,
      };
      if (!stampDrag) update({ stampX: p.x, stampY: p.y });
    } else return;
    event.preventDefault();
    event.stopPropagation();
    sheet.current!.setPointerCapture(event.pointerId);
  }
  function movePointer(event: PointerEvent<HTMLDivElement>) {
    const active = drag.current;
    if (!active || active.pointer !== event.pointerId || disabled) return;
    const p = point(event);
    if (active.kind === 'stamp')
      update({ stampX: clampRatio(p.x - active.x), stampY: clampRatio(p.y - active.y) });
    else
      setDraft({
        page: current,
        xRatio: Math.min(active.x, p.x),
        yRatio: Math.min(active.y, p.y),
        wRatio: Math.abs(p.x - active.x),
        hRatio: Math.abs(p.y - active.y),
      });
  }
  function endPointer(event: PointerEvent<HTMLDivElement>, cancel = false) {
    const active = drag.current;
    if (!active || active.pointer !== event.pointerId) return;
    if (active.kind === 'redact' && !cancel) {
      const p = point(event);
      const region = {
        page: current,
        xRatio: Math.min(active.x, p.x),
        yRatio: Math.min(active.y, p.y),
        wRatio: Math.abs(p.x - active.x),
        hRatio: Math.abs(p.y - active.y),
      };
      if (region.wRatio > 0.002 && region.hRatio > 0.002) {
        invalidate();
        setRedactions((previous) => [...previous, region]);
      }
    }
    drag.current = undefined;
    setDraft(undefined);
    if (sheet.current?.hasPointerCapture(event.pointerId))
      sheet.current.releasePointerCapture(event.pointerId);
  }
  async function run() {
    if (
      !file ||
      running.current ||
      disabled ||
      loading ||
      (settings.stamp && stampLoading) ||
      draft
    )
      return;
    running.current = true;
    invalidate();
    setWorking(true);
    setStatus('正在本机处理…');
    try {
      if (settings.stamp && !stampImage) throw new Error('请先上传印章或签名图片。');
      const options: PdfEditOptions = {
        rotations,
        normalizeToA4: normalize,
        redactions,
        pageNumber: settings.pageNumber
          ? {
              format: settings.numberFormat,
              position: settings.numberPosition,
              skipFirstPage: settings.skipFirst,
              fontSizePt: settings.numberSize,
            }
          : undefined,
        watermark: settings.watermark
          ? {
              text: settings.watermarkText,
              opacity: settings.watermarkOpacity,
              fontSizePt: settings.watermarkSize,
              angle: settings.watermarkAngle,
              tiled: settings.tiled,
            }
          : undefined,
        stamp:
          settings.stamp && stampImage
            ? {
                pngBytes: stampImage.bytes,
                pagesSpec: stampSpec,
                widthMm: settings.stampWidth,
                opacity: settings.stampOpacity,
                xRatio: settings.stampX,
                yRatio: settings.stampY,
                mode: settings.stampMode,
                edge: settings.stampEdge,
              }
            : undefined,
        compress: settings.compress
          ? { dpi: settings.dpi, jpegQuality: settings.jpegQuality }
          : undefined,
      };
      backupFiles([file]);
      const result = await editPdf(file, options, setStatus);
      setOutput(result.output);
      setShowResult(true);
      setStatus(
        '处理完成：共 ' +
          result.count +
          ' 页，原大小 ' +
          fileSize(result.originalSize) +
          ' → 新大小 ' +
          fileSize(result.output.blob.size) +
          (result.compression
            ? result.compression.applied
              ? '。已采用较小的图片压缩结果，印章、页码和水印保留清晰图层'
              : '。压缩后未变小，已保留较小的已编辑结果；打码和其他修改均已保留，未打码页可能仍可选择文字'
            : '') +
          '。请翻页核对处理结果后下载。',
      );
    } catch (reason) {
      setStatus('');
      setError(reason instanceof Error ? reason.message : '无法处理这份 PDF。');
    } finally {
      running.current = false;
      setWorking(false);
    }
  }
  const currentRedactions = redactions.filter((item) => item.page === current);
  return (
    <section className="pdf-edit-panel" aria-label="PDF 编辑">
      <fieldset disabled={disabled}>
        <label>
          选择一份 PDF（最多 40 MB、500 页）
          <input
            type="file"
            accept=".pdf,application/pdf"
            onChange={(event) => {
              chooseFile(event.currentTarget.files?.[0]);
              event.currentTarget.value = '';
            }}
          />
        </label>
        <p>在本机添加印章、页码和水印，涂黑选区或调整页面，生成一份 PDF 副本。</p>
        <p>
          原文件不改动，原有超链接转为普通内容。带可见批注或交互表单的
          PDF，请先在原软件中导出静态副本。
        </p>
        {file && (
          <p className="pdf-file-name">
            {file.name} · {fileSize(file.size)}
          </p>
        )}
      </fieldset>
      {!file && <StampFavorite busy={disabled} />}
      <PresetControls
        context={file}
        title="PDF 叠加方案"
        description="保存页码、水印文字和盖章参数，不保存印章图片、涂黑框或原文件。水印文字会随配置备份导出。"
        busy={disabled || loading || stampLoading}
        ready={!!file && !!total}
        library={pdfPresetLibrary}
        capture={() => {
          if (stampPageError) throw new TypeError(stampPageError);
          return { settings: captureOverlays(settings) };
        }}
        apply={(preset) => {
          update(preset.settings);
          return '请核对当前 PDF 的页码范围和印章位置。';
        }}
      />
      {stampPageError && (
        <p role="alert">{stampPageError} 请在「电子印章 / 手写签名」中调整盖章页码。</p>
      )}
      {settings.stamp && !stampFile && (
        <p role="status">请在「电子印章 / 手写签名」中上传图片或载入本机收藏。</p>
      )}
      {file && (
        <>
          <div className="pdf-preview-toolbar">
            <button
              className="secondary-button"
              disabled={disabled || loading || current <= 1}
              onClick={() => {
                setCurrent(current - 1);
                setDraft(undefined);
              }}
            >
              上一页
            </button>
            <span aria-live="polite">
              第 {current} / {total || '…'} 页
            </span>
            <button
              className="secondary-button"
              disabled={disabled || loading || current >= total}
              onClick={() => {
                setCurrent(current + 1);
                setDraft(undefined);
              }}
            >
              下一页
            </button>
          </div>
          {output && (
            <div className="preview-buttons pdf-preview-modes">
              <button
                className="secondary-button"
                disabled={disabled || loading}
                aria-pressed={!showResult}
                onClick={() => setShowResult(false)}
              >
                编辑预览
              </button>
              <button
                className="secondary-button"
                disabled={disabled || loading}
                aria-pressed={showResult}
                onClick={() => setShowResult(true)}
              >
                核对生成的 PDF
              </button>
            </div>
          )}
          {total > 1 && (
            <>
              <label className="tool-option">
                <input
                  type="checkbox"
                  checked={overview}
                  disabled={disabled || loading}
                  onChange={(event) => setOverview(event.target.checked)}
                />
                多页核对（涂黑与骑缝章）
              </label>
              {overview && (
                <>
                  <p className="pdf-preview-caption">
                    {showResult
                      ? '显示已生成副本。'
                      : '仅预览涂黑和印章位置，页码、水印请查看大图。'}
                    点击缩略图切换页面。
                  </p>
                  <div className="pdf-thumbnails" aria-label="多页核对">
                    {thumbnails.map((view) => {
                      const mark =
                        !showResult && stampImage
                          ? previewStamp(view, stampImage, settings, stampOrder)
                          : undefined;
                      const regions = redactions.filter((region) => region.page === view.page);
                      return (
                        <button
                          key={view.page}
                          type="button"
                          aria-current={current === view.page ? 'page' : undefined}
                          disabled={disabled || loading}
                          onClick={() => {
                            setDraft(undefined);
                            setCurrent(view.page);
                          }}
                        >
                          <span
                            className="pdf-thumbnail-page"
                            style={{ aspectRatio: view.widthPt + ' / ' + view.heightPt }}
                          >
                            <img className="pdf-page-image" src={view.url} alt="" />
                            {!showResult &&
                              regions.map((region, index) => (
                                <span
                                  key={index}
                                  style={{
                                    position: 'absolute',
                                    background: 'black',
                                    left: region.xRatio * 100 + '%',
                                    top: region.yRatio * 100 + '%',
                                    width: region.wRatio * 100 + '%',
                                    height: region.hRatio * 100 + '%',
                                  }}
                                />
                              ))}
                            {mark && stampImage && (
                              <span className="pdf-thumb-stamp" style={mark.frame}>
                                <img src={stampImage.url} style={mark.image} alt="" />
                              </span>
                            )}
                          </span>
                          第 {view.page} 页{regions.length ? ' · 涂黑 ' + regions.length : ''}
                          {stampImage && stampOrder.includes(view.page) ? ' · 印章' : ''}
                        </button>
                      );
                    })}
                  </div>
                  {thumbnailError && <p role="alert">{thumbnailError}</p>}
                </>
              )}
            </>
          )}
          <div className="pdf-preview-well" aria-busy={loading}>
            {loading && <p role="status">正在生成第 {current} 页预览…</p>}
            {!loading && !preview && <p>PDF 预览尚未就绪。</p>}
            {preview && (
              <div
                ref={sheet}
                className={
                  'pdf-preview-sheet ' +
                  (interaction === 'redact' && !showResult ? 'is-redacting' : '')
                }
                style={{ aspectRatio: preview.widthPt + ' / ' + preview.heightPt }}
                onPointerDown={(event) => beginPointer(event)}
                onPointerMove={movePointer}
                onPointerUp={(event) => endPointer(event)}
                onPointerCancel={(event) => endPointer(event, true)}
                onLostPointerCapture={() => {
                  drag.current = undefined;
                  setDraft(undefined);
                }}
              >
                <img
                  className="pdf-page-image"
                  src={preview.url}
                  alt={'第 ' + current + ' 页' + (showResult ? '处理结果' : '编辑预览')}
                  draggable={false}
                />
                {!showResult && <canvas ref={overlay} className="pdf-overlay" aria-hidden="true" />}
                {!showResult && settings.stamp && stampImage && placement && (
                  <button
                    type="button"
                    className="pdf-stamp-overlay"
                    aria-label="印章位置，可拖动或使用方向键移动"
                    disabled={disabled || loading || interaction === 'redact'}
                    style={placement.frame}
                    onPointerDown={(event) => beginPointer(event, true)}
                    onKeyDown={(event) => {
                      const step = event.shiftKey ? 0.05 : 0.01;
                      if (['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown'].includes(event.key)) {
                        event.preventDefault();
                        update({
                          stampX: clampRatio(
                            settings.stampX +
                              (event.key === 'ArrowRight'
                                ? step
                                : event.key === 'ArrowLeft'
                                  ? -step
                                  : 0),
                          ),
                          stampY: clampRatio(
                            settings.stampY +
                              (event.key === 'ArrowDown'
                                ? step
                                : event.key === 'ArrowUp'
                                  ? -step
                                  : 0),
                          ),
                        });
                      }
                    }}
                  >
                    <img
                      style={placement.image}
                      src={stampImage.url}
                      alt="印章或签名"
                      draggable={false}
                    />
                  </button>
                )}
              </div>
            )}
          </div>
          {!showResult && (
            <p className="pdf-preview-caption">
              预览已应用页面方向和尺寸。
              {interaction === 'redact'
                ? '在页面上按住拖动，框选需要永久涂黑的区域。'
                : '点击页面放置印章，也可拖动印章微调。'}
            </p>
          )}
          <fieldset disabled={disabled || loading || !total} className="pdf-edit-controls">
            <details open>
              <summary>① 页面旋转与统一尺寸</summary>
              <div className="preview-buttons">
                <button className="secondary-button" onClick={() => rotate(String(current), 90)}>
                  当前页顺时针转 90°
                </button>
                {!!rotations.length && (
                  <button
                    className="secondary-button"
                    onClick={() => {
                      geometryChanged();
                      setRotations([]);
                    }}
                  >
                    重置旋转
                  </button>
                )}
              </div>
              <label>
                旋转页码（留空为全部页）
                <input
                  value={rotationSpec}
                  placeholder="例如 1,3-5"
                  onChange={(event) => setRotationSpec(event.target.value)}
                />
              </label>
              <div className="pdf-inline-controls">
                <label>
                  顺时针角度
                  <select
                    value={rotationAngle}
                    onChange={(event) =>
                      setRotationAngle(Number(event.target.value) as 90 | 180 | 270)
                    }
                  >
                    <option value={90}>90°</option>
                    <option value={180}>180°</option>
                    <option value={270}>270°</option>
                  </select>
                </label>
                <button
                  className="secondary-button"
                  onClick={() => rotate(rotationSpec, rotationAngle)}
                >
                  旋转指定页
                </button>
              </div>
              {!!rotations.length && (
                <p>
                  已调整 {rotations.length} 页。当前页额外旋转{' '}
                  {rotations.find((item) => item.page === current)?.angle ?? 0}°。
                </p>
              )}
              <label className="tool-option">
                <input
                  type="checkbox"
                  checked={normalize}
                  onChange={(event) => {
                    geometryChanged();
                    setNormalize(event.target.checked);
                  }}
                />
                全部等比缩放、居中至标准 A4
              </label>
              <p>改变页面方向或尺寸后，需重新框选涂黑区域。</p>
            </details>
            <details>
              <summary>② 页码与水印</summary>
              <label className="tool-option">
                <input
                  type="checkbox"
                  checked={settings.pageNumber}
                  onChange={(event) => update({ pageNumber: event.target.checked })}
                />
                添加统一页码
              </label>
              {settings.pageNumber && (
                <div className="pdf-option-fields">
                  <label>
                    页码样式
                    <select
                      value={settings.numberFormat}
                      onChange={(event) =>
                        update({
                          numberFormat: event.target.value as PdfUiSettings['numberFormat'],
                        })
                      }
                    >
                      <option value="page-of-total">第 1 页 / 共 10 页</option>
                      <option value="page-only">第 1 页</option>
                    </select>
                  </label>
                  <label>
                    位置
                    <select
                      value={settings.numberPosition}
                      onChange={(event) =>
                        update({
                          numberPosition: event.target.value as PdfUiSettings['numberPosition'],
                        })
                      }
                    >
                      <option value="bottom-center">底部居中</option>
                      <option value="bottom-right">右下角</option>
                    </select>
                  </label>
                  <label>
                    字号 {settings.numberSize} pt
                    <input
                      type="range"
                      min={6}
                      max={24}
                      value={settings.numberSize}
                      onChange={(event) => update({ numberSize: Number(event.target.value) })}
                    />
                  </label>
                  <label className="tool-option">
                    <input
                      type="checkbox"
                      checked={settings.skipFirst}
                      onChange={(event) => update({ skipFirst: event.target.checked })}
                    />
                    首页不显示页码（后续保留原页序）
                  </label>
                </div>
              )}
              <label className="tool-option">
                <input
                  type="checkbox"
                  checked={settings.watermark}
                  onChange={(event) => update({ watermark: event.target.checked })}
                />
                添加斜向水印
              </label>
              {settings.watermark && (
                <div className="pdf-option-fields">
                  <label>
                    水印文字
                    <input
                      value={settings.watermarkText}
                      maxLength={100}
                      onChange={(event) => update({ watermarkText: event.target.value })}
                    />
                  </label>
                  <label>
                    不透明度 {Math.round(settings.watermarkOpacity * 100)}%
                    <input
                      type="range"
                      min={0.05}
                      max={0.8}
                      step={0.01}
                      value={settings.watermarkOpacity}
                      onChange={(event) => update({ watermarkOpacity: Number(event.target.value) })}
                    />
                  </label>
                  <label>
                    字号 {settings.watermarkSize} pt
                    <input
                      type="range"
                      min={10}
                      max={72}
                      value={settings.watermarkSize}
                      onChange={(event) => update({ watermarkSize: Number(event.target.value) })}
                    />
                  </label>
                  <label>
                    倾斜角度 {settings.watermarkAngle}°
                    <input
                      type="range"
                      min={-90}
                      max={90}
                      value={settings.watermarkAngle}
                      onChange={(event) => update({ watermarkAngle: Number(event.target.value) })}
                    />
                  </label>
                  <label className="tool-option">
                    <input
                      type="checkbox"
                      checked={settings.tiled}
                      onChange={(event) => update({ tiled: event.target.checked })}
                    />
                    平铺满页
                  </label>
                </div>
              )}
            </details>
            <details>
              <summary>③ 电子印章 / 手写签名</summary>
              <label className="tool-option">
                <input
                  type="checkbox"
                  checked={settings.stamp}
                  onChange={(event) =>
                    update({
                      stamp: event.target.checked,
                      ...(event.target.checked &&
                      !stampFile &&
                      settings.stampPages === '1' &&
                      settings.stampMode === 'single'
                        ? { stampPages: String(current) }
                        : {}),
                    })
                  }
                />
                添加印章或签名
              </label>
              {settings.stamp && (
                <div className="pdf-option-fields">
                  <label>
                    上传印章或签名图片
                    <input
                      type="file"
                      accept=".png,.jpg,.jpeg,.webp,.bmp"
                      onChange={(event) => {
                        const next = event.currentTarget.files?.[0];
                        event.currentTarget.value = '';
                        if (next) {
                          invalidate();
                          setStampFile(next);
                          setInteraction('stamp');
                        }
                      }}
                    />
                  </label>
                  {stampFile && (
                    <p className="pdf-file-name">
                      {stampFile.name}（仅用于本次编辑，除非主动收藏）
                    </p>
                  )}
                  <StampFavorite
                    busy={disabled || stampLoading}
                    bytes={stampImage?.bytes}
                    onUse={(file) => {
                      update({ removeWhite: false });
                      setStampFile(file);
                      setInteraction('stamp');
                    }}
                  />
                  <label>
                    盖章方式
                    <select
                      value={settings.stampMode}
                      onChange={(event) => {
                        const mode = event.target.value as PdfUiSettings['stampMode'];
                        update({
                          stampMode: mode,
                          ...(mode === 'crossPage' &&
                          settings.stampPages.trim() === String(current) &&
                          total > 1
                            ? { stampPages: '全部' }
                            : {}),
                        });
                      }}
                    >
                      <option value="single">普通盖章（单页或多页同位置）</option>
                      <option value="crossPage">多页骑缝章（按页数纵向切分边缘）</option>
                    </select>
                  </label>
                  {settings.stampMode === 'crossPage' && (
                    <label>
                      骑缝位置
                      <select
                        value={settings.stampEdge}
                        onChange={(event) =>
                          update({ stampEdge: event.target.value as PdfUiSettings['stampEdge'] })
                        }
                      >
                        <option value="right">右侧边缘骑缝</option>
                        <option value="left">左侧边缘骑缝</option>
                      </select>
                    </label>
                  )}
                  <label className="tool-option">
                    <input
                      type="checkbox"
                      checked={settings.removeWhite}
                      onChange={(event) => update({ removeWhite: event.target.checked })}
                    />
                    自动去除白底
                  </label>
                  {settings.removeWhite && (
                    <label>
                      抠除强度：
                      {settings.whiteStrength < 34
                        ? '弱'
                        : settings.whiteStrength < 67
                          ? '中'
                          : '强'}
                      （{settings.whiteStrength}%）
                      <input
                        type="range"
                        min={0}
                        max={100}
                        step={1}
                        value={settings.whiteStrength}
                        aria-label="抠除强度"
                        onChange={(event) => update({ whiteStrength: Number(event.target.value) })}
                      />
                      <span className="pdf-strength-labels" aria-hidden="true">
                        <span>弱</span>
                        <span>中</span>
                        <span>强</span>
                      </span>
                      <small>
                        纸底偏灰或光线较暗时向右调；保留浅色笔迹时向左调。下方棋盘格表示透明区域。
                      </small>
                    </label>
                  )}
                  {stampLoading && <p role="status">正在处理印章图片…</p>}
                  {stampImage && (
                    <div className="pdf-stamp-sample" aria-label="灰白棋盘格上的透明印章预览">
                      <img src={stampImage.url} alt="透明化后的印章预览" />
                    </div>
                  )}
                  <div className="preview-buttons">
                    {(
                      [
                        ['公章', 42],
                        ['财务章', 38],
                        ['签名', 30],
                      ] as const
                    ).map(([title, width]) => (
                      <button
                        key={title}
                        className="secondary-button"
                        onClick={() => update({ stampWidth: width })}
                      >
                        {title}（{width} mm）
                      </button>
                    ))}
                  </div>
                  <label>
                    印章宽度 {settings.stampWidth} mm
                    <input
                      type="range"
                      min={15}
                      max={80}
                      value={settings.stampWidth}
                      onChange={(event) => update({ stampWidth: Number(event.target.value) })}
                    />
                  </label>
                  <label>
                    不透明度 {Math.round(settings.stampOpacity * 100)}%
                    <input
                      type="range"
                      min={0.1}
                      max={1}
                      step={0.01}
                      value={settings.stampOpacity}
                      onChange={(event) => update({ stampOpacity: Number(event.target.value) })}
                    />
                  </label>
                  <label>
                    盖章页码
                    <input
                      value={settings.stampPages}
                      placeholder="全部，或 1,3-5"
                      onChange={(event) => update({ stampPages: event.target.value })}
                    />
                  </label>
                  <div className="preview-buttons">
                    <button
                      className="secondary-button"
                      onClick={() => update({ stampPages: String(current) })}
                    >
                      仅当前第 {current} 页
                    </button>
                    <button
                      className="secondary-button"
                      onClick={() => update({ stampPages: '全部' })}
                    >
                      全部页面
                    </button>
                  </div>

                  {!stampPageError && !stampHere && <p>当前第 {current} 页不在盖章页码范围内。</p>}
                  <div className="pdf-coordinate-fields">
                    <label>
                      中心距左侧（%）
                      <input
                        type="number"
                        min={0}
                        max={100}
                        step={1}
                        value={Math.round(settings.stampX * 100)}
                        onChange={(event) =>
                          update({ stampX: clampRatio(Number(event.target.value) / 100) })
                        }
                      />
                    </label>
                    <label>
                      中心距顶部（%）
                      <input
                        type="number"
                        min={0}
                        max={100}
                        step={1}
                        value={Math.round(settings.stampY * 100)}
                        onChange={(event) =>
                          update({ stampY: clampRatio(Number(event.target.value) / 100) })
                        }
                      />
                    </label>
                  </div>
                  <button
                    className="secondary-button"
                    aria-pressed={interaction === 'stamp'}
                    onClick={() => {
                      setInteraction('stamp');
                      setShowResult(false);
                    }}
                  >
                    在预览上放置 / 拖动印章
                  </button>
                  <p>
                    印章使用相同的物理尺寸和相对位置。聚焦预览中的印章后，可用方向键移动，Shift
                    加方向键加快移动。
                  </p>
                </div>
              )}
            </details>
            <details>
              <summary>④ 涂黑打码与文件瘦身</summary>
              <p>涂黑页面会转成图片，选区内的底层文字会被移除。其他页面保留矢量内容。</p>
              <div className="preview-buttons">
                <button
                  className="secondary-button"
                  aria-pressed={interaction === 'redact'}
                  onClick={() => {
                    setInteraction('redact');
                    setShowResult(false);
                  }}
                >
                  在预览上框选涂黑区域
                </button>
                <button
                  className="secondary-button"
                  disabled={!redactions.length}
                  onClick={() => {
                    invalidate();
                    setRedactions((previous) => previous.slice(0, -1));
                  }}
                >
                  撤销最后一个框
                </button>
                <button
                  className="secondary-button"
                  disabled={!currentRedactions.length}
                  onClick={() => {
                    invalidate();
                    setRedactions((previous) => previous.filter((item) => item.page !== current));
                  }}
                >
                  清空当前页
                </button>
              </div>
              <p>
                当前页 {currentRedactions.length} 个框，全部共 {redactions.length} 个框。
              </p>
              {!!currentRedactions.length && (
                <ol className="pdf-region-list">
                  {currentRedactions.map((region, index) => (
                    <li key={index}>
                      <span>
                        区域 {index + 1}：距左 {Math.round(region.xRatio * 100)}%、距上{' '}
                        {Math.round(region.yRatio * 100)}%， 宽 {Math.round(region.wRatio * 100)}
                        %、高 {Math.round(region.hRatio * 100)}%
                      </span>
                      <button
                        className="secondary-button"
                        aria-label={'删除当前页涂黑区域 ' + (index + 1)}
                        onClick={() => {
                          invalidate();
                          setRedactions((previous) => previous.filter((item) => item !== region));
                        }}
                      >
                        删除
                      </button>
                    </li>
                  ))}
                </ol>
              )}
              <label className="tool-option">
                <input
                  type="checkbox"
                  checked={settings.compress}
                  onChange={(event) => update({ compress: event.target.checked })}
                />
                尝试压缩文件体积（变大时保留较小结果）
              </label>
              {settings.compress && (
                <div className="pdf-option-fields">
                  <label>
                    清晰度
                    <select
                      value={settings.dpi}
                      onChange={(event) =>
                        update({ dpi: Number(event.target.value) as 96 | 150 | 200 })
                      }
                    >
                      <option value={200}>高清 200 DPI</option>
                      <option value={150}>标书上传推荐 150 DPI</option>
                      <option value={96}>极限压缩 96 DPI</option>
                    </select>
                  </label>
                  <label>
                    图片质量 {Math.round(settings.jpegQuality * 100)}%
                    <input
                      type="range"
                      min={0.5}
                      max={0.92}
                      step={0.01}
                      value={settings.jpegQuality}
                      onChange={(event) => update({ jpegQuality: Number(event.target.value) })}
                    />
                  </label>
                  <p>
                    尝试将页面内容转成图片压缩，印章、页码和水印保留清晰图层。若压缩后更大，
                    保留较小的已编辑结果，未打码页可能仍可选择文字。涂黑区域始终移除底层文字。
                  </p>
                </div>
              )}
            </details>
            <button
              className="primary-button"
              disabled={
                !preview ||
                !!draft ||
                (settings.stamp && stampLoading) ||
                !!stampPageError ||
                (settings.stamp && !stampImage)
              }
              onClick={() => void run()}
            >
              {working ? '正在处理…' : '生成处理后的 PDF'}
            </button>
          </fieldset>
        </>
      )}
      {notice && (
        <p className="pdf-edit-notice" role="status">
          {notice}
        </p>
      )}
      {error && (
        <p className="error-card" role="alert">
          {error}
        </p>
      )}
      {status && <p role="status">{status}</p>}
      {output && (
        <button
          className="primary-button"
          disabled={disabled}
          onClick={() => downloadFile(output.name, output.blob)}
        >
          下载 {output.name}
        </button>
      )}
    </section>
  );
}

export function FileTools({ busy }: { busy: boolean }) {
  const [op, setOp] = useState<Operation>('read');
  const [working, setWorking] = useState(false);
  return (
    <div className="tool-stack">
      <label>
        选择处理方式
        <select
          value={op}
          disabled={busy || working}
          onChange={(e) => setOp(e.target.value as Operation)}
        >
          {Object.entries(operations).map(([key, title]) => (
            <option key={key} value={key}>
              {title}
            </option>
          ))}
        </select>
      </label>
      {op === 'pdfEdit' ? (
        <PdfEditPanel busy={busy} working={working} setWorking={setWorking} />
      ) : (
        <FileOperation key={op} op={op} busy={busy} working={working} setWorking={setWorking} />
      )}
    </div>
  );
}
