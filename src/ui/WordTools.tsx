import { PresetControls } from './PresetControls';
import { auditPresetLibrary } from '../features/word-tools/audit-presets';
import { configChangedEvent } from '../services/preset-library';
import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { backupFiles, downloadFile } from '../services/local-files';
import { NativeOfficeUnavailableError } from '../services/native-office';
import {
  readSavedDocxTemplates,
  type SavedDocxTemplate,
} from '../features/document-template/authoring';
import {
  genericReportRequestProfile,
  type DocxTemplateProfile,
} from '../features/document-template/generic-profile';
import { parseResidualTerms } from '../features/word-tools/residuals';
import {
  cancelWordPreview,
  checkWordFiles,
  confirmWordPreview,
  previewWordAction,
  templates,
  tools,
  type WordAction,
  type WordFile,
  type WordPreview,
} from '../features/word-tools';
import './word-tools.css';

type Tool = WordAction['kind'];
const descriptions: Record<Tool, string> = {
  structure: '根据大纲、编号和文字特征标出标题、正文、落款、日期和附件。可下载逐段清单。',
  audit: '可按固定通用基准、个人模板或同类段落检查字体、字号、行距等，同时查找标点、空格问题。',
  clean:
    '预览中文标点、中文间空格、标点前空格和连续空行清理。保护小数、编号、网址、邮箱及英文单词空格；带修订、书签、批注或复杂内容的段落保留。',
  residuals:
    '查找【填写】、XX公司、待补充、TODO 等占位符，以及自填的旧项目名称和残留词。只列出候选位置供人工复核。',
  contents: '可生成分级标题清单或 Word 动态目录。便携版可调用本机 WPS 文字 刷新标题和实际页码。',
  pages: '可跨节连续编号。页眉留空时沿用原设置，所选起始页之前隐藏页码。',
  compare: '按原稿、新稿顺序选择两份文件。按正文段落核对增删改，格式和页眉页脚请另行核对。',
  format:
    '标题居中，方正小标宋简体 22 磅，行距 33 磅。一级黑体、二级楷体、正文仿宋，均为 16 磅、行距 28 磅。审核自动分类后再下载。',
  replace:
    '按原样匹配普通正文中的文字，区分大小写。替换内容留空将删除匹配文字，复杂段落会列出并保留。',
  text: '按主文档中的段落顺序导出 UTF-8 文本，包含表格内文字。图片、格式、页眉和页脚请在原文件查看。',
  compose: '按实际情况填写每一项，预览全文后下载新的 DOCX。',
  layout: '支持嵌入和浮动图片、嵌套及浮动表格。嵌入图片居中时，同段文字也会居中。',
  merge: '按下方顺序分页合并，保留各份文件的分节、页眉页脚、图片、编号和样式。主题沿用第一份。',
  split:
    '按同级标题拆为独立 DOCX，首章之前的内容单列为前言。各章保留图片、分节、页眉页脚和编号样式。',
};

function requestDownload(file: WordFile) {
  const type = file.name.endsWith('.zip')
    ? 'application/zip'
    : file.name.endsWith('.txt')
      ? 'text/plain;charset=utf-8'
      : 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  downloadFile(file.name, new Blob([new Uint8Array(file.bytes)], { type }));
}

function options(
  kind: Tool,
  data: FormData,
  template: keyof typeof templates,
  profiles: SavedDocxTemplate[],
): WordAction {
  const text = (key: string) => String(data.get(key) ?? '');
  const number = (key: string) => Number(text(key));
  switch (kind) {
    case 'audit': {
      const baseline = text('baseline');
      let profile: DocxTemplateProfile | undefined;
      if (baseline === 'generic') profile = genericReportRequestProfile;
      else if (baseline !== 'common') {
        profile = profiles.find((entry) => 'personal:' + entry.id === baseline)?.profile;
        if (!profile) throw new Error('所选个人模板已不可用，请刷新模板列表。');
      }
      return {
        kind,
        profile,
        previousTerms: data.has('scanResiduals')
          ? parseResidualTerms(text('previousTerms'))
          : undefined,
      };
    }
    case 'residuals':
      return { kind, previousTerms: parseResidualTerms(text('previousTerms')) };
    case 'contents':
      return { kind, mode: text('contentsMode') as 'static' | 'dynamic' | 'word' };
    case 'pages':
      return {
        kind,
        firstNumberedPage: number('firstPage'),
        firstNumber: number('firstNumber'),
        header: text('header'),
        footer: text('footer'),
        replaceExisting: data.has('replaceExisting'),
        useWord: data.has('useWord'),
      };
    case 'compose':
      return {
        kind,
        template,
        title: text('title'),
        fields: Object.fromEntries(templates[template].map((label) => [label, text(label)])),
      };
    case 'replace':
      return { kind, find: text('find'), replacement: text('replacement') };
    case 'split':
      return { kind, level: number('level') };
    case 'layout':
      return {
        kind,
        imageWidthMm: text('imageWidth') ? number('imageWidth') : undefined,
        centerImages: data.has('centerImages'),
        caption: text('caption').trim(),
        tableWidthPercent: text('tableWidth') ? number('tableWidth') : undefined,
        tableAlign: text('tableAlign') as 'left' | 'center' | 'right',
        repeatHeaderRow: data.has('repeatHeaderRow'),
        preventRowSplit: data.has('preventRowSplit'),
      };
    default:
      return { kind };
  }
}

const pageSize = 20;

export function WordTools({ busy, autoOpen = false }: { busy: boolean; autoOpen?: boolean }) {
  const [kind, setKind] = useState<Tool>('structure');
  const [template, setTemplate] = useState<keyof typeof templates>('会议纪要');
  const [files, setFiles] = useState<File[]>([]);
  const [preview, setPreview] = useState<WordPreview>();
  const [page, setPage] = useState(0);
  const [working, setWorking] = useState(false);
  const [error, setError] = useState('');
  const [nativeUnavailable, setNativeUnavailable] = useState(false);
  const [contentsMode, setContentsMode] = useState<'static' | 'dynamic' | 'word'>('static');
  const [useWordPagination, setUseWordPagination] = useState(false);
  const [message, setMessage] = useState('');
  const [baseline, setBaseline] = useState('generic');
  const [scan, setScan] = useState(false);
  const [terms, setTerms] = useState('');
  const [profiles, setProfiles] = useState<SavedDocxTemplate[]>([]);
  const [libraryError, setLibraryError] = useState('');
  const generation = useRef(0);
  const form = useRef<HTMLFormElement>(null);
  const details = useRef<HTMLDetailsElement>(null);
  const blocked = working || busy;
  const multiple = !['structure', 'audit', 'residuals', 'contents', 'split'].includes(kind);
  function reloadProfiles() {
    try {
      setProfiles(readSavedDocxTemplates(window.localStorage));
      setLibraryError('');
    } catch {
      setProfiles([]);
      setLibraryError('个人模板库暂不可读，仍可选择通用基准或同类段落比较。');
    }
  }
  useEffect(() => {
    reloadProfiles();
  }, []);
  useLayoutEffect(() => {
    if (autoOpen && details.current) details.current.open = true;
  }, [autoOpen]);
  useEffect(
    () => () => {
      generation.current++;
    },
    [],
  );
  useEffect(() => {
    if (kind !== 'audit') return;
    window.addEventListener(configChangedEvent, reloadProfiles);
    return () => window.removeEventListener(configChangedEvent, reloadProfiles);
  }, [kind]);
  function invalidate() {
    if (preview) cancelWordPreview(preview);
    setPreview(undefined);
    setPage(0);
    setMessage('');
    setError('');
    setNativeUnavailable(false);
  }
  async function prepare(data: FormData, useBuiltinOfficeTools = false) {
    if (blocked) return;
    invalidate();
    const current = ++generation.current;
    setWorking(true);
    try {
      const input: WordFile[] = [];
      checkWordFiles(kind, files);
      // Keep the form as the user left it when file validation fails. The
      // fallback mode becomes the visible choice only once it can run.
      if (useBuiltinOfficeTools && kind === 'contents') setContentsMode('dynamic');
      if (useBuiltinOfficeTools && kind === 'pages') setUseWordPagination(false);
      backupFiles(files);
      for (const file of files) {
        const bytes = new Uint8Array(await file.arrayBuffer());
        if (current !== generation.current) return;
        if (bytes.length !== file.size) throw new Error('文件大小发生变化，请重新选择。');
        input.push({ name: file.name, bytes });
      }
      const action = options(kind, data, template, profiles);
      const result = await previewWordAction(
        useBuiltinOfficeTools && action.kind === 'contents'
          ? { ...action, mode: 'dynamic' }
          : useBuiltinOfficeTools && action.kind === 'pages'
            ? { ...action, useWord: false }
            : action,
        input,
      );
      if (current !== generation.current) cancelWordPreview(result);
      else setPreview(result);
    } catch (reason) {
      if (current === generation.current) {
        setError(reason instanceof Error ? reason.message : '处理失败，请检查文件后重试。');
        setNativeUnavailable(reason instanceof NativeOfficeUnavailableError);
      }
    } finally {
      if (current === generation.current) setWorking(false);
    }
  }
  function download() {
    if (blocked || !preview) return;
    try {
      const file = confirmWordPreview(preview);
      requestDownload(file);
      setMessage(`已请求下载 ${file.name}，请在浏览器下载记录中核对。`);
    } catch {
      setError('下载未能启动，请检查下载设置并重新预览。');
    } finally {
      setPreview(undefined);
    }
  }
  return (
    <details ref={details} className="activity word-tools">
      <summary>Word 文档工具</summary>
      <form
        ref={form}
        onChangeCapture={invalidate}
        onSubmit={(event) => {
          event.preventDefault();
          void prepare(new FormData(event.currentTarget));
        }}
      >
        <fieldset disabled={blocked}>
          <label>
            要做什么
            <select
              value={kind}
              onChange={(event) => {
                setKind(event.currentTarget.value as Tool);
                setFiles([]);
                setContentsMode('static');
                setUseWordPagination(false);
                if (event.currentTarget.value === 'audit') {
                  setBaseline('generic');
                  setScan(false);
                  setTerms('');
                  reloadProfiles();
                }
              }}
            >
              {Object.entries(tools).map(([id, title]) => (
                <option key={id} value={id}>
                  {title}
                </option>
              ))}
            </select>
          </label>
          <p>{descriptions[kind]}</p>
          {kind === 'audit' && (
            <>
              <PresetControls
                context={files}
                title="文档核查方案"
                description="保存格式基准和可选的占位扫描设置。自定义残留词会随配置备份导出。"
                busy={blocked}
                library={auditPresetLibrary}
                capture={() => {
                  if (
                    baseline.startsWith('personal:') &&
                    !readSavedDocxTemplates(window.localStorage).some(
                      (entry) => 'personal:' + entry.id === baseline,
                    )
                  )
                    throw new TypeError('个人模板已不可用，请重新选择。');
                  return { baseline, previousTerms: scan ? parseResidualTerms(terms) : null };
                }}
                apply={(preset) => {
                  invalidate();
                  const currentProfiles = readSavedDocxTemplates(window.localStorage);
                  setProfiles(currentProfiles);
                  if (
                    preset.baseline.startsWith('personal:') &&
                    !currentProfiles.some((entry) => 'personal:' + entry.id === preset.baseline)
                  )
                    throw new TypeError('方案引用的个人模板已不可用，请先恢复模板或更新方案。');
                  setBaseline(preset.baseline);
                  setScan(preset.previousTerms !== null);
                  setTerms(preset.previousTerms?.join('\n') ?? '');
                }}
              />
              <label className="tool-option">
                <input
                  type="checkbox"
                  name="scanResiduals"
                  checked={scan}
                  onChange={(event) => setScan(event.target.checked)}
                />
                同时扫描占位与残留词
              </label>
              {scan && (
                <label>
                  旧项目名称或残留词（可选，每行一项，最多 30 项）
                  <textarea
                    name="previousTerms"
                    maxLength={3030}
                    rows={3}
                    value={terms}
                    onChange={(event) => setTerms(event.target.value)}
                  />
                </label>
              )}
              <label>
                格式核对基准
                <select
                  name="baseline"
                  value={baseline}
                  onChange={(event) => setBaseline(event.currentTarget.value)}
                >
                  {baseline.startsWith('personal:') &&
                    !profiles.some((entry) => 'personal:' + entry.id === baseline) && (
                      <option value={baseline}>个人模板已不可用，请重新选择</option>
                    )}
                  <option value="generic">通用中文报告／请示固定基准</option>
                  <option value="common">同类段落多数格式</option>
                  {profiles.map((entry) => (
                    <option key={entry.id} value={'personal:' + entry.id}>
                      {entry.name}
                    </option>
                  ))}
                </select>
              </label>
              <button type="button" className="secondary-button" onClick={reloadProfiles}>
                刷新个人模板
              </button>
              {libraryError && <p role="status">{libraryError}</p>}
            </>
          )}
          {kind === 'residuals' && (
            <label>
              旧项目名称或残留词（可选，每行一项，最多 30 项）
              <textarea name="previousTerms" maxLength={3030} rows={3} />
            </label>
          )}
          {kind !== 'compose' && (
            <>
              <label>
                选择本机 DOCX{multiple ? '（最多 12 份，合计 30 MB）' : '（最多 10 MB）'}
                <input
                  key={kind}
                  type="file"
                  accept=".docx"
                  multiple={multiple}
                  onChange={(event) => {
                    setFiles(Array.from(event.currentTarget.files ?? []));
                    event.currentTarget.value = '';
                  }}
                />
              </label>
              {!!files.length && (
                <ol>
                  {files.map((file, index) => (
                    <li key={`${index}-${file.name}`}>
                      {kind === 'compare' && (index === 0 ? '原稿 · ' : '新稿 · ')}
                      {file.name}
                      {index > 0 && (kind === 'compare' || kind === 'merge') && (
                        <button
                          type="button"
                          className="secondary-button"
                          aria-label={`上移 ${file.name}`}
                          onClick={() => {
                            invalidate();
                            const next = [...files];
                            next.splice(index, 1);
                            next.splice(index - 1, 0, file);
                            setFiles(next);
                          }}
                        >
                          上移
                        </button>
                      )}
                    </li>
                  ))}
                </ol>
              )}
            </>
          )}
          {kind === 'compose' && (
            <>
              <label>
                文书类型
                <select
                  value={template}
                  onChange={(event) =>
                    setTemplate(event.currentTarget.value as keyof typeof templates)
                  }
                >
                  {Object.keys(templates).map((name) => (
                    <option key={name}>{name}</option>
                  ))}
                </select>
              </label>
              <div key={template}>
                <label>
                  标题
                  <input name="title" defaultValue={template} maxLength={100} required />
                </label>
                {templates[template].map((label) => (
                  <label key={label}>
                    {label}
                    <textarea name={label} maxLength={5000} rows={2} required />
                  </label>
                ))}
              </div>
            </>
          )}
          {kind === 'contents' && (
            <label>
              目录处理方式
              <select
                name="contentsMode"
                value={contentsMode}
                onChange={(event) =>
                  setContentsMode(event.currentTarget.value as typeof contentsMode)
                }
              >
                <option value="static">生成静态目录或核对已有目录</option>
                <option value="dynamic">写入动态目录，打开后更新页码</option>
                <option value="word">动态目录并用本机 WPS 文字 刷新页码（便携版）</option>
              </select>
            </label>
          )}
          {kind === 'pages' && (
            <>
              <label>
                页眉文字（可选）
                <input name="header" maxLength={160} />
              </label>
              <label>
                页脚文字（可选）
                <input name="footer" maxLength={160} />
              </label>
              <label>
                从第几页开始显示页码
                <input
                  type="number"
                  name="firstPage"
                  min={1}
                  max={9999}
                  defaultValue={1}
                  required
                />
              </label>
              <p>填 2 可隐藏首页页码。默认按分节、手动分页和文档上次保存的分页标记定位。</p>
              <label>
                第一个页码的数字
                <input
                  type="number"
                  name="firstNumber"
                  min={1}
                  max={9999}
                  defaultValue={1}
                  required
                />
              </label>
              <label className="word-tools-check">
                <input type="checkbox" name="replaceExisting" />
                允许在副本中替换已有页脚和指定的页眉
              </label>
              <label className="word-tools-check">
                <input
                  type="checkbox"
                  name="useWord"
                  checked={useWordPagination}
                  onChange={(event) => setUseWordPagination(event.currentTarget.checked)}
                />
                使用本机 WPS 文字 重新分页定位（便携版）
              </label>
            </>
          )}
          {kind === 'replace' && (
            <>
              <label>
                查找
                <input name="find" maxLength={200} required />
              </label>
              <label>
                替换为（留空即删除）
                <input name="replacement" maxLength={1000} />
              </label>
            </>
          )}
          {kind === 'layout' && (
            <>
              <label>
                图片宽度（毫米，留空保留）
                <input type="number" name="imageWidth" min={1} max={400} />
              </label>
              <label className="word-tools-check">
                <input type="checkbox" name="centerImages" />
                图片居中
              </label>
              <label>
                添加题注前缀（如“图”，自动编号）
                <input name="caption" maxLength={30} />
              </label>
              <label>
                表格宽度（百分比，留空保留宽度）
                <input type="number" name="tableWidth" min={1} max={100} />
              </label>
              <label>
                表格对齐
                <select name="tableAlign">
                  <option value="center">居中</option>
                  <option value="left">左对齐</option>
                  <option value="right">右对齐</option>
                </select>
              </label>
              <label className="word-tools-check">
                <input type="checkbox" name="repeatHeaderRow" />
                跨页重复表格首行
              </label>
              <label className="word-tools-check">
                <input type="checkbox" name="preventRowSplit" />
                禁止表格行跨页拆分
              </label>
            </>
          )}
          {kind === 'split' && (
            <label>
              按几级标题拆分
              <input name="level" type="number" min={1} max={9} defaultValue={1} required />
            </label>
          )}
          <button
            type="submit"
            className="primary-button"
            disabled={kind !== 'compose' && !files.length}
          >
            预览处理结果
          </button>
        </fieldset>
      </form>
      {working && <p role="status">正在本机检查文档…</p>}
      {error && (
        <div className="error-card native-office-fallback" role="alert">
          <p>{error}</p>
          {nativeUnavailable && kind === 'contents' && (
            <>
              <p>改用内置工具写入动态目录，打开副本后再更新页码。</p>
              <button
                type="button"
                className="secondary-button"
                disabled={blocked}
                onClick={() => {
                  if (form.current) void prepare(new FormData(form.current), true);
                }}
              >
                改用内置文档工具继续
              </button>
            </>
          )}
          {nativeUnavailable && kind === 'pages' && (
            <>
              <p>内置页码工具按文档已有分页标记定位，请核对处理后的实际分页。</p>
              <button
                type="button"
                className="secondary-button"
                disabled={blocked}
                onClick={() => {
                  if (form.current) void prepare(new FormData(form.current), true);
                }}
              >
                改用内置文档工具继续
              </button>
            </>
          )}
        </div>
      )}
      {message && <p role="status">{message}</p>}
      {preview && (
        <section aria-label="文档处理预览">
          <h3>
            {tools[kind]} · {preview.filenames.length} 份结果
          </h3>
          <ul>
            {preview.lines.slice(page * pageSize, (page + 1) * pageSize).map((text, index) => (
              <li key={index}>{text}</li>
            ))}
          </ul>
          {preview.lines.length > pageSize && (
            <div>
              <button
                type="button"
                className="secondary-button"
                disabled={page === 0}
                onClick={() => setPage(page - 1)}
              >
                上一页
              </button>
              {page + 1} / {Math.ceil(preview.lines.length / pageSize)}
              <button
                type="button"
                className="secondary-button"
                disabled={(page + 1) * pageSize >= preview.lines.length}
                onClick={() => setPage(page + 1)}
              >
                下一页
              </button>
            </div>
          )}
          <p>将单独下载 {preview.downloadName}，原件保留在本机。</p>
          <button type="button" className="primary-button" disabled={blocked} onClick={download}>
            确认下载
          </button>
          <button
            type="button"
            className="secondary-button"
            disabled={blocked}
            onClick={invalidate}
          >
            取消预览
          </button>
        </section>
      )}
    </details>
  );
}
