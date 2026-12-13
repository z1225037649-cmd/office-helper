import { useRef, useState } from 'react';
import {
  maskKinds,
  maskSensitive,
  renamedFile,
  type MaskKind,
} from '../features/file-tools/layout';
import {
  LocalReader,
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

const operations = {
  read: '提取文字、图片转表格与脱敏',
  arrange: 'PDF 合并、提取、排序与拆分',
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
  const [rule, setRule] = useState('{日期}-{编号}-{原名}');
  const [query, setQuery] = useState('');
  const [status, setStatus] = useState('');
  const [error, setError] = useState('');
  const [pages, setPages] = useState<ReadPage[]>();
  const [details, setDetails] = useState<string[]>([]);
  const [output, setOutput] = useState<OutputFile>();
  const cancelled = useRef(false);
  const search = op === 'search';
  const arrange = op === 'arrange';
  const read = op === 'read';
  const limit = search ? 300 : read ? 1 : 30;
  function reset() {
    setError('');
    setStatus('');
    setDetails([]);
    setOutput(undefined);
    setPages(undefined);
  }
  function select(files: File[]) {
    reset();
    setInputs([]);
    const selected = files.filter(
      (file) => supportedFiles.test(file.name) && !file.name.startsWith('~$'),
    );
    if (arrange && selected.some((file) => !/\.pdf$/iu.test(file.name)))
      return setError('页面整理仅支持 PDF 文件。');
    if (op === 'convert' && selected.some((file) => /\.pdf$/iu.test(file.name)))
      return setError('请选用文档、表格、文字或图片转换为 PDF。');
    if (!selected.length) return setError('没有找到支持的文档或图片。');
    if (!search && selected.length !== files.length)
      return setError('所选文件中含有不支持的格式。');
    if (selected.length > limit) return setError(`一次最多处理 ${limit} 份文件，请分批选择。`);
    if (!search && selected.reduce((sum, file) => sum + file.size, 0) > 100 * 1024 * 1024)
      return setError('所选文件合计超过 100 MB，请分批处理。');
    setInputs(selected.map((file) => ({ file, pages: '' })));
  }
  async function processBatch(reader: LocalReader) {
    const result: string[] = [];
    const files: OutputFile[] = [];
    const used = new Set<string>();
    let found = 0;
    let skipped = 0;
    let bytes = 0;
    for (const [index, { file }] of inputs.entries()) {
      if (cancelled.current) break;
      setStatus(`${index + 1}/${inputs.length} · ${file.name}`);
      if (search) {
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
        continue;
      }
      if (op === 'rename') {
        const text = rule.includes('{内容}')
          ? ((await reader.read(file, /\.pdf$/iu.test(file.name) ? '1' : ''))[0]?.text ?? '')
          : '';
        files.push({ name: renamedFile(file, rule, index, text, used), blob: file });
      } else files.push(await convertPdf(file, used, repeatHeader, originalLayout));
      bytes += files.at(-1)!.blob.size;
      if (bytes > 150 * 1024 * 1024) throw new Error('结果超过 150 MB，请分批处理。');
      result.push(`${file.name} → ${files.at(-1)!.name}`);
    }
    if (search)
      setStatus(
        `命中 ${found} 个页面或工作表，${skipped} 份文件未读出。${found > 300 ? '仅显示前 300 条命中。' : ''}`,
      );
    else if (!cancelled.current) {
      setOutput(
        files.length === 1
          ? files[0]
          : await packageFiles(files, op === 'rename' ? '重命名副本.zip' : '转换结果.zip'),
      );
      setStatus(`已生成 ${files.length} 份副本，请核对文件名。`);
    }
    setDetails(result);
  }
  async function run() {
    reset();
    setWorking(true);
    cancelled.current = false;
    setStatus('正在本机处理…');
    const reader = new LocalReader(setStatus);
    try {
      if (!search) backupFiles(inputs.map((input) => input.file));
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
      } else await processBatch(reader);
      if (cancelled.current) setStatus('处理已停止。');
    } catch (reason) {
      setStatus('');
      setError(reason instanceof Error ? reason.message : '无法处理所选文件。');
    } finally {
      try {
        await reader.close();
      } finally {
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
              使用本机 Word / Excel 保留原版式
            </label>
            <p>
              {originalLayout
                ? '在本机用 Microsoft Office 导出 DOCX 和 XLSX，保留插图、图表和打印布局。Excel 按工作簿的打印区域导出。其他格式使用本地排版。'
                : 'DOCX 正文、可见表格和文本会重新排版，可搜索和复制文字。Word 普通表格最多保留 8 列的行列结构，复杂表格按段落排列。图片单独成页。'}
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
          (search ? (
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
        <button
          className="primary-button"
          disabled={!inputs.length || (search && !query.trim())}
          onClick={() => void run()}
        >
          {search ? '开始搜索' : read ? '读取并核对' : '生成预览'}
        </button>
      </fieldset>
      {working && inputs.length > 1 && !arrange && (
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
        <p role="alert" className="error-card">
          {error}
        </p>
      )}
      {status && <p role="status">{status}</p>}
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
      <FileOperation key={op} op={op} busy={busy} working={working} setWorking={setWorking} />
    </div>
  );
}
