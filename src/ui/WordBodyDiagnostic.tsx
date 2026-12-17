import { useState } from 'react';
import type { HostAdapter, WordBodyOoxmlDiagnosticCapture } from '../core/contracts';

export function downloadWordBodyOoxml(
  host: HostAdapter,
  capture: WordBodyOoxmlDiagnosticCapture,
): void {
  if (
    !import.meta.env.DEV ||
    host.info.id !== 'office' ||
    host.info.kind !== 'text' ||
    capture.rawOoxml === null
  )
    return;
  // Use the original string without adding a BOM, JSON escaping or DOM serialization.
  const url = URL.createObjectURL(
    new Blob([capture.rawOoxml], { type: 'application/xml;charset=utf-8' }),
  );
  const anchor = document.createElement('a');
  try {
    anchor.href = url;
    anchor.download = 'word-body-ooxml.xml';
    document.body.appendChild(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}

export function WordBodyDiagnostic({
  host,
  busy,
  onBusyChange,
}: {
  host: HostAdapter;
  busy: boolean;
  onBusyChange: (busy: boolean) => void;
}) {
  const [capture, setCapture] = useState<WordBodyOoxmlDiagnosticCapture>();
  const [capturing, setCapturing] = useState(false);
  const [error, setError] = useState('');
  if (
    !import.meta.env.DEV ||
    host.info.id !== 'office' ||
    host.info.kind !== 'text' ||
    !host.captureWordBodyOoxmlDiagnostic
  )
    return null;

  async function collect() {
    if (busy || capturing) return;
    setCapturing(true);
    onBusyChange(true);
    setCapture(undefined);
    setError('');
    try {
      setCapture(await host.captureWordBodyOoxmlDiagnostic!());
    } catch {
      setError('只读采集未完成，请检查 Word 连接后重试。');
    } finally {
      setCapturing(false);
      onBusyChange(false);
    }
  }

  return (
    <details className="activity">
      <summary>开发验收：只读正文 OOXML</summary>
      <p>
        可在标题准备前手动采集完整正文。采集不修改文档；摘要仅描述读取结果，不代表保持验收通过。
        原始 XML 含文档内容，仅在点击下载后保存到本地。
      </p>
      <button
        className="secondary-button"
        disabled={busy || capturing}
        onClick={() => void collect()}
      >
        {capturing ? '正在只读采集…' : '采集正文 OOXML（只读）'}
      </button>
      {error && <p role="alert">{error}</p>}
      {capture && (
        <div role="status">
          <p>采集时间：{capture.capturedAt}</p>
          <p>固定字段摘要（字符数为 UTF-16 长度；首行只统计表格的直接行节点）：</p>
          <pre style={{ whiteSpace: 'pre-wrap', overflowWrap: 'anywhere' }}>
            {JSON.stringify(capture.summary, null, 2)}
          </pre>
          <button
            className="secondary-button"
            disabled={busy || capturing || capture.rawOoxml === null}
            onClick={() => {
              try {
                downloadWordBodyOoxml(host, capture);
              } catch {
                setError('原始 OOXML 下载未完成，请重试。');
              }
            }}
          >
            下载原始 OOXML（Flat OPC）
          </button>
          {capture.rawOoxml === null && <p>原始返回超出 16,000,000 字符上限，未保留下载内容。</p>}
        </div>
      )}
    </details>
  );
}
