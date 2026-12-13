import { lazy, Suspense, useEffect, useRef, useState, useSyncExternalStore } from 'react';
import { ClipboardCheck, FileClock, Mic, MousePointerClick, ScanLine, Square } from 'lucide-react';
import {
  MAX_UNDO_STEPS,
  type HostAdapter,
  type TaskResult,
  type UndoEntry,
} from '../core/contracts';
import type { TaskRunner } from '../core/runner';
import {
  downloadFile,
  fileStorage,
  forgetFiles,
  loadFileStorage,
  persistOutputs,
  recentFiles,
  watchFiles,
  type RecentFile,
} from '../services/local-files';
import './assistant-support.css';

const RecentFilePreview = lazy(() => import('./RecentFilePreview'));

const speechLanguage = 'zh-CN';
// Chromium also requires processLocally when installing the language pack.
const speechOptions = { langs: [speechLanguage], processLocally: true };

interface LocalSpeech {
  lang: string;
  processLocally: boolean;
  start(): void;
  stop(): void;
  abort(): void;
  onresult?: (event: { results: ArrayLike<ArrayLike<{ transcript: string }>> }) => void;
  onerror?: (event: { error: string }) => void;
  onend?: () => void;
}
interface SpeechConstructor {
  new (): LocalSpeech;
  available?: (options: typeof speechOptions) => Promise<string>;
  install?: (options: typeof speechOptions) => Promise<boolean>;
}
function speechEngine() {
  const browser = window as Window & {
    SpeechRecognition?: SpeechConstructor;
    webkitSpeechRecognition?: SpeechConstructor;
  };
  const Engine = browser.SpeechRecognition ?? browser.webkitSpeechRecognition;
  return Engine && 'processLocally' in Engine.prototype ? Engine : undefined;
}

export function VoiceInput({ busy, onInput }: { busy: boolean; onInput: (text: string) => void }) {
  const active = useRef<LocalSpeech | undefined>(undefined);
  const [message, setMessage] = useState('');
  const [listening, setListening] = useState(false);
  const [checking, setChecking] = useState(false);
  const [downloadable, setDownloadable] = useState(false);
  useEffect(
    () => () => {
      const engine = active.current;
      active.current = undefined;
      engine?.abort();
    },
    [],
  );
  async function installPack() {
    setChecking(true);
    setMessage('正在下载本机中文语音包…');
    try {
      const installed = await speechEngine()?.install?.(speechOptions);
      if (!installed) throw new Error();
      setDownloadable(false);
      setMessage('中文语音包已安装。点击“语音输入”开始说话。');
    } catch {
      setMessage('语音包安装未完成，请检查网络和浏览器权限后重试。');
    } finally {
      setChecking(false);
    }
  }
  async function toggle() {
    if (active.current) {
      active.current.stop();
      return;
    }
    const Engine = speechEngine();
    setDownloadable(false);
    if (!Engine) return setMessage('当前窗口没有本机语音识别，请用键盘输入。');
    setChecking(true);
    try {
      const engine = new Engine();
      active.current = engine;
      engine.lang = speechLanguage;
      engine.processLocally = true;
      if (Engine.available) {
        const status = await Engine.available(speechOptions);
        if (active.current !== engine) return;
        if (status !== 'available') {
          active.current = undefined;
          if (status === 'downloadable' && Engine.install) {
            setDownloadable(true);
            setMessage('首次使用需联网下载中文语音包。语音在本机识别。');
          } else if (status === 'downloading') {
            setMessage('浏览器正在下载中文语音包，完成后请重试。');
          } else setMessage('本机中文语音包暂不可用，请在浏览器中启用中文语音包，或直接输入。');
          return;
        }
      }
      engine.onresult = (event) => {
        if (active.current !== engine) return;
        const text = event.results[0]?.[0]?.transcript.trim();
        if (!text || text.length > 300) return setMessage('请用 300 字以内的短句再说一遍。');
        onInput(text);
        setMessage('请核对识别文字，再点击箭头预览。');
      };
      engine.onerror = (event) => {
        if (active.current === engine)
          setMessage(
            event.error === 'not-allowed'
              ? '请允许使用麦克风，或直接输入。'
              : '没有听清，请重试或用键盘输入。',
          );
      };
      engine.onend = () => {
        if (active.current !== engine) return;
        active.current = undefined;
        setListening(false);
        setMessage((text) => (text === '请说出想做的操作…' ? '语音输入已结束。' : text));
      };
      engine.start();
      setListening(true);
      setMessage('请说出想做的操作…');
    } catch {
      active.current = undefined;
      setListening(false);
      setMessage('本机语音启动失败，请检查麦克风和中文语音包。');
    } finally {
      setChecking(false);
    }
  }
  return (
    <div className="voice-control">
      <button
        type="button"
        className="support-link"
        disabled={checking || (busy && !listening)}
        onClick={() => void toggle()}
      >
        {listening ? <Square size={16} /> : <Mic size={16} />}
        {listening ? '停止录音' : '语音输入'}
      </button>
      {message && <p role="status">{message}</p>}
      {downloadable && (
        <button
          type="button"
          className="support-link"
          disabled={busy || checking}
          onClick={() => void installPack()}
        >
          下载中文语音包
        </button>
      )}
    </div>
  );
}

async function checkReaders(signal: AbortSignal) {
  const components = [
    'ocr-worker.js',
    'ocr-core.js',
    'chi_sim.traineddata.gz',
    'eng.traineddata.gz',
    'pdf-worker.js',
    'jbig2.wasm',
    'openjpeg.wasm',
    'qcms_bg.wasm',
  ];
  const checks = await Promise.allSettled(
    components.map(async (name) => {
      const response = await fetch(`/assets/readers/${name}`, { method: 'HEAD', signal });
      if (!response.ok || /text\/html/iu.test(response.headers.get('Content-Type') ?? ''))
        throw new Error(name);
    }),
  );
  const missing = components.filter((_, i) => checks[i]?.status === 'rejected');
  return missing.length
    ? `请检查本地组件 ${missing.join('、')}`
    : 'PDF、OCR 与中英文识别资源可访问';
}
export function EnvironmentCheck({
  host,
  local,
  connected,
  busy = false,
}: {
  host?: HostAdapter;
  local?: boolean;
  connected?: boolean;
  busy?: boolean;
}) {
  const [open, setOpen] = useState(false);
  const [revision, setRevision] = useState(0);
  const [result, setResult] = useState<string[]>([]);
  useEffect(() => {
    if (!open) return;
    const controller = new AbortController();
    const timer = window.setTimeout(() => controller.abort(), 6000);
    setResult([]);
    const checks = [
      typeof Office !== 'undefined' ? 'Office.js 已加载' : 'Office.js 未加载',
      'wps' in window || 'Application' in window ? '检测到 WPS 接口' : '未检测到 WPS 接口',
      typeof Worker !== 'undefined' &&
      typeof WebAssembly !== 'undefined' &&
      !!document.createElement('canvas').getContext('2d')
        ? '支持后台运算和页面绘制'
        : '当前浏览器缺少本地识别所需能力',
      speechEngine() ? '支持设备端语音接口' : '缺少设备端语音接口',
    ];
    try {
      window.localStorage.getItem('office-helper');
      checks.push('可读取本机设置');
    } catch {
      checks.push('请检查浏览器本地存储权限');
    }
    let disposed = false;
    void checkReaders(controller.signal).then((text) => {
      if (!disposed) setResult([...checks, text]);
    });
    return () => {
      disposed = true;
      controller.abort();
      window.clearTimeout(timer);
    };
  }, [open, revision]);
  return (
    <details className="support-panel" onToggle={(e) => setOpen(e.currentTarget.open)}>
      <summary>运行环境自检</summary>
      <p>
        {local
          ? '本机文件模式 · 直接处理选取的文件'
          : host
            ? `${host.info.label} · ${host.info.id === 'mock' ? '演示环境' : connected ? '已读取文件' : '请检查文件连接'}`
            : '当前插件连接失败，请检查宿主和加载项。'}
      </p>
      {result.length ? (
        <ul>
          {result.map((text) => (
            <li key={text}>{text}</li>
          ))}
        </ul>
      ) : (
        <p role="status">正在检测本机组件…</p>
      )}
      <button
        className="secondary-button"
        disabled={busy || !result.length}
        onClick={() => setRevision((value) => value + 1)}
      >
        重新检测
      </button>
    </details>
  );
}

function OpenFile({ file }: { file: RecentFile }) {
  const [url, setUrl] = useState('');
  const [preview, setPreview] = useState(false);
  const [locating, setLocating] = useState(false);
  const [message, setMessage] = useState('');
  async function locate() {
    setLocating(true);
    setMessage('');
    try {
      const { revealDownload } = await import('../services/native-office');
      await revealDownload(file.name, file.blob);
    } catch (error) {
      setMessage(error instanceof Error ? error.message : '请在浏览器下载记录中查看文件位置。');
    } finally {
      setLocating(false);
    }
  }
  useEffect(() => {
    if (!/^(?:application\/pdf|image\/(?:png|jpeg|webp)|text\/plain)(?:;|$)/iu.test(file.blob.type))
      return;
    const value = URL.createObjectURL(file.blob);
    setUrl(value);
    return () => URL.revokeObjectURL(value);
  }, [file]);
  return (
    <>
      <div className="preview-buttons">
        {url && (
          <a className="secondary-button" href={url} target="_blank" rel="noreferrer">
            打开
          </a>
        )}
        {/\.(?:docx|xlsx|csv|tsv)$/iu.test(file.name) && (
          <button
            className="secondary-button"
            aria-expanded={preview}
            onClick={() => setPreview(!preview)}
          >
            {preview ? '收起预览' : '打开预览'}
          </button>
        )}
        <button
          className="secondary-button"
          onClick={() => downloadFile(file.name, file.blob, false)}
        >
          {file.backup ? '取回原件' : '再次下载'}
        </button>
        {!file.backup && (
          <button className="secondary-button" disabled={locating} onClick={() => void locate()}>
            {locating ? '正在核对文件…' : '打开所在文件夹'}
          </button>
        )}
      </div>
      {message && <p role="status">{message}</p>}
      {preview && (
        <Suspense fallback={<p>正在加载预览…</p>}>
          <RecentFilePreview file={file} />
        </Suspense>
      )}
    </>
  );
}

export function UndoHistory({
  entries,
  busy,
  onUndo,
}: {
  entries: readonly UndoEntry[];
  busy: boolean;
  onUndo: (entry: UndoEntry) => void;
}) {
  const [requested, setRequested] = useState<UndoEntry>();
  return (
    <details
      className="support-panel"
      onToggle={(event) => {
        if (!event.currentTarget.open) setRequested(undefined);
      }}
    >
      <summary>恢复到之前的操作（{entries.length}）</summary>
      <p>
        本次打开期间可逐步恢复最近 {MAX_UNDO_STEPS}{' '}
        次受支持的修改。选择某一步时，之后的修改也会一并恢复。
      </p>
      <ol className="tool-list">
        {entries.map((entry) => (
          <li key={entry.id}>
            <strong>{entry.title}</strong> · {new Date(entry.time).toLocaleTimeString('zh-CN')}
            <div>
              {entry.target} · {entry.scope}
            </div>
            {requested?.id === entry.id && requested.steps === entry.steps ? (
              <>
                <p>
                  将依次恢复
                  {entries
                    .slice(0, entry.steps)
                    .map((item) => item.scope)
                    .join('、')}
                  。遇到冲突时会停下。
                </p>
                <div className="preview-buttons">
                  <button
                    className="primary-button"
                    disabled={busy}
                    onClick={() => {
                      setRequested(undefined);
                      onUndo(entry);
                    }}
                  >
                    确认恢复 {entry.steps} 步
                  </button>
                  <button
                    className="secondary-button"
                    disabled={busy}
                    onClick={() => setRequested(undefined)}
                  >
                    取消
                  </button>
                </div>
              </>
            ) : (
              <button className="support-link" disabled={busy} onClick={() => setRequested(entry)}>
                恢复到这一步之前（{entry.steps} 步）
              </button>
            )}
          </li>
        ))}
      </ol>
    </details>
  );
}

export function RecentFiles({
  runner,
  native,
  busy,
  onOpen,
  onClear,
}: {
  runner?: TaskRunner;
  native?: TaskResult[];
  busy: boolean;
  onOpen?: (id: string) => void;
  onClear?: () => void;
}) {
  const files = useSyncExternalStore(watchFiles, recentFiles, recentFiles);
  const storage = useSyncExternalStore(watchFiles, fileStorage, fileStorage);
  useEffect(loadFileStorage, []);
  const [expanded, setExpanded] = useState(false);
  const [confirmClear, setConfirmClear] = useState(false);
  const backup = runner?.fileBackup;
  const count = files.length + (native?.length ?? 0) + (backup ? 1 : 0);
  useEffect(() => setConfirmClear(false), [expanded, files, native, backup?.time]);
  return (
    <details className="support-panel" onToggle={(e) => setExpanded(e.currentTarget.open)}>
      <summary>
        <FileClock size={17} />
        最近文件与原件备份（{count}）
      </summary>
      <label className="backup-option">
        <input
          type="checkbox"
          checked={storage.enabled}
          disabled={storage.busy || busy}
          onChange={(event) => persistOutputs(event.target.checked)}
        />
        在本机保留生成文件，下次打开可继续查看
      </label>
      <p>
        原件与生成文件各保留最近 30 份，分别最多 150 MB。原件只保留到窗口关闭。
        {storage.enabled ? '关闭保留选项会清除本机缓存的生成文件。' : '生成文件刷新或关闭后清空。'}
      </p>
      {storage.error && <p role="alert">{storage.error}</p>}
      {runner && backup && (
        <div>
          <strong>{backup.name}</strong>
          <p>
            最近一次整份备份 · {new Date(backup.time).toLocaleTimeString('zh-CN')} ·{' '}
            {Math.ceil(backup.size / 1024)} KB
          </p>
          <button
            className="secondary-button"
            disabled={busy}
            onClick={() => {
              const file = runner.getFileBackup();
              downloadFile(file.name, new Blob([file.bytes]), false);
            }}
          >
            下载操作前备份
          </button>
        </div>
      )}
      {native?.map((item) => (
        <div key={item.actions?.[0]?.id}>
          {item.location}
          <div className="preview-buttons">
            {item.actions?.map((action) => (
              <button
                className="secondary-button"
                key={action.id}
                disabled={busy}
                onClick={() => onOpen?.(action.id)}
              >
                {action.label}
              </button>
            ))}
          </div>
        </div>
      ))}
      {expanded && !!files.length && (
        <>
          <ol className="tool-list">
            {files.map((file) => (
              <li key={file.id}>
                <strong>{file.name}</strong>
                <br />
                {file.backup ? '处理前原件' : '生成文件'} ·{' '}
                {new Date(file.time).toLocaleTimeString('zh-CN')} ·{' '}
                {Math.ceil(file.blob.size / 1024)} KB
                <OpenFile file={file} />
              </li>
            ))}
          </ol>
        </>
      )}
      {(count > 0 || storage.error) &&
        (confirmClear ? (
          <>
            <p>清空后，无法再从这里取回这 {count} 份文件和备份。已保存到电脑的文件会保留。</p>
            <div className="preview-buttons">
              <button className="secondary-button" onClick={() => setConfirmClear(false)}>
                取消
              </button>
              <button
                className="primary-button"
                disabled={busy}
                onClick={() => {
                  forgetFiles();
                  onClear?.();
                }}
              >
                确认清空
              </button>
            </div>
          </>
        ) : (
          <button className="support-link" disabled={busy} onClick={() => setConfirmClear(true)}>
            {storage.enabled || storage.error
              ? '清空本机和本次文件记录及备份'
              : '清空本次文件记录及备份'}
          </button>
        ))}
    </details>
  );
}

export function BeginnerGuide({
  sheet,
  busy,
  onTry,
}: {
  sheet: boolean;
  busy: boolean;
  onTry: () => void;
}) {
  const [step, setStep] = useState(0);
  const steps = [
    {
      title: sheet ? '选中一块表格' : '选中一段文字',
      description: sheet
        ? '拖动鼠标选中单元格，再核对上方的工作表名称和地址。'
        : '拖动鼠标选中想处理的内容，再看上方显示的文档和范围。',
      Icon: MousePointerClick,
    },
    {
      title: '试试查看选区',
      description: '小帮手会先显示范围和操作说明。点击“查看结果”就能看到选区信息。',
      Icon: ScanLine,
    },
    {
      title: '看完预览再确认',
      description: '改格式前先核对范围。需要找回之前的版本时，展开下方的恢复记录或最近文件。',
      Icon: ClipboardCheck,
    },
  ];
  const { title, description, Icon } = steps[step]!;
  return (
    <details className="support-panel beginner">
      <summary>第一次用，跟着做</summary>
      <div className="guide-step">
        <Icon size={32} />
        <strong>
          {step + 1} / 3　{title}
        </strong>
      </div>
      <p>{description}</p>
      <div className="preview-buttons">
        {step > 0 && (
          <button className="secondary-button" onClick={() => setStep(step - 1)}>
            上一步
          </button>
        )}
        {step === 1 && (
          <button
            className="primary-button"
            disabled={busy}
            onClick={() => {
              setStep(2);
              onTry();
            }}
          >
            预览选区
          </button>
        )}
        {step !== 1 && (
          <button className="primary-button" onClick={() => setStep(step === 2 ? 0 : step + 1)}>
            {step === 2 ? '再看一遍' : '下一步'}
          </button>
        )}
      </div>
    </details>
  );
}
