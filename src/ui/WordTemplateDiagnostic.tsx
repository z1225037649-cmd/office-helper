import { useEffect, useRef, useState } from 'react';
import type { HostAdapter } from '../core/contracts';
import {
  isWordTemplateDiagnosticHost,
  serializeWordTemplateDiagnostic,
  type WordTemplateDiagnosticCapture,
} from '../dev/word-template-diagnostic';
import {
  emptyWordTemplatePreflightView,
  WordTemplatePreflightController,
  type WordTemplatePreflightView,
} from '../dev/word-template-preflight-controller';
import {
  downloadWordTemplatePreflightEvidence,
  WordTemplatePreflightPreview,
} from './WordTemplatePreflightPreview';

export function downloadWordTemplateDiagnostic(
  host: HostAdapter,
  capture: WordTemplateDiagnosticCapture,
): void {
  if (!isWordTemplateDiagnosticHost(host)) return;
  const json = serializeWordTemplateDiagnostic(capture);
  const url = URL.createObjectURL(new Blob([json], { type: 'application/json;charset=utf-8' }));
  const anchor = document.createElement('a');
  try {
    anchor.href = url;
    anchor.download = 'word-template-read-diagnostic.json';
    document.body.appendChild(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}

export function WordTemplateDiagnostic({
  host,
  busy,
  onBusyChange,
}: {
  host: HostAdapter;
  busy: boolean;
  onBusyChange: (busy: boolean) => void;
}) {
  const [state, setState] = useState<{ host: HostAdapter; view: WordTemplatePreflightView }>();
  const [downloadError, setDownloadError] = useState('');
  const session = useRef<
    { host: HostAdapter; controller: WordTemplatePreflightController } | undefined
  >(undefined);
  const busyCallback = useRef(onBusyChange);
  busyCallback.current = onBusyChange;
  useEffect(() => {
    setState(undefined);
    setDownloadError('');
    if (!isWordTemplateDiagnosticHost(host)) return;
    const controller = new WordTemplatePreflightController(host);
    session.current = { host, controller };
    setState({ host, view: controller.snapshot });
    let ownsBusy = false;
    const unsubscribe = controller.subscribe((view) => {
      if (session.current?.controller !== controller) return;
      setState({ host, view });
      if (view.busy !== ownsBusy) {
        ownsBusy = view.busy;
        busyCallback.current(view.busy);
      }
    });
    return () => {
      unsubscribe();
      controller.dispose();
      if (session.current?.controller === controller) {
        session.current = undefined;
        if (ownsBusy) busyCallback.current(false);
      }
    };
  }, [host]);
  if (!isWordTemplateDiagnosticHost(host)) return null;
  // Mask old-adapter data during the render before effect cleanup/setup runs.
  const view = state?.host === host ? state.view : emptyWordTemplatePreflightView();
  const capture = view.capture;
  function currentController() {
    return session.current?.host === host ? session.current.controller : undefined;
  }

  return (
    <details className="activity">
      <summary>开发验收：模板原生只读观察</summary>
      <p>
        采集时请暂停编辑。助手会读取主正文段落、节和页面设置，核对前后的正文范围、正文内容和修订状态。
        多次同步不构成原子快照。范围相同仍无法证明文档身份，不能据此写入或恢复格式。
        结果只存于本页内存，点击下载后才保存到本地。
      </p>
      <button
        className="secondary-button"
        disabled={busy || view.busy}
        onClick={() => {
          if (busy) return;
          setDownloadError('');
          void currentController()?.collectBaseline();
        }}
      >
        {view.operation === 'baseline' ? '正在读取模板观察…' : '采集模板观察（只读）'}
      </button>
      {view.baseline && <p>再次点击采集将重新建立基线，并清除全部角色、复核和预检报告。</p>}
      {(view.busy || view.baseline) && (
        <button
          className="secondary-button"
          disabled={view.cancelled}
          onClick={() => {
            setDownloadError('');
            currentController()?.cancel();
          }}
        >
          {view.busy ? '停止接收模板结果' : '取消本次只读预览'}
        </button>
      )}
      {view.cancelled && (
        <p role="status">
          {view.busy
            ? '本次基线和角色已清除。已送出的原生只读请求无法撤回，结束前不能再次采集。'
            : '本次基线和角色已清除，可显式重新采集。'}
        </p>
      )}
      {(view.error || downloadError) && <p role="alert">{view.error || downloadError}</p>}
      <WordTemplatePreflightPreview
        view={view}
        disabled={busy}
        onChoose={(location, role) => {
          currentController()?.choose(location, role);
        }}
        onPreview={() => {
          if (busy) return;
          setDownloadError('');
          void currentController()?.preview();
        }}
        onDownload={() => {
          const controller = currentController();
          if (!controller || busy) return;
          try {
            downloadWordTemplatePreflightEvidence(host, controller);
          } catch {
            setDownloadError('只读预检下载未完成，请重试。');
          }
        }}
      />
      {capture && (
        <div role="status">
          {capture.bodyRange && (
            <p>
              {
                {
                  'equal-before-and-after': '本次读取前后，正文范围都与基线位置一致。',
                  'different-before': '读取前正文范围与基线不一致，本次结果已丢弃。',
                  'different-after': '读取后正文范围与基线不一致，本次结果已丢弃。',
                  expired: '原来的正文范围已失效，请重新采集。',
                  incomplete: '未能完成正文范围核对。',
                }[capture.bodyRange]
              }
            </p>
          )}
          <p>
            {capture.result.ok
              ? `读取完成：${capture.result.read.locations.filter((item) => item.kind === 'paragraph').length} 个段落，${capture.result.read.locations.filter((item) => item.kind === 'section').length} 个节。原生身份和写入资格仍未证明。`
              : `本次不可用：${capture.result.failure.code} / ${capture.result.failure.stage}。`}
          </p>
          <pre style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>
            {serializeWordTemplateDiagnostic(capture)}
          </pre>
          <button
            className="secondary-button"
            disabled={busy || view.busy}
            onClick={() => {
              try {
                downloadWordTemplateDiagnostic(host, capture);
              } catch {
                setDownloadError('模板观察下载未完成，请重试。');
              }
            }}
          >
            下载模板只读观察 JSON
          </button>
        </div>
      )}
    </details>
  );
}
