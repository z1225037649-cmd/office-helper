import { useEffect, useState } from 'react';
import type { HostAdapter } from '../core/contracts';
import {
  captureBidBoundarySupplement,
  getBidBoundaryView,
  isBidBoundaryHost,
  startBidBoundary,
  stopBidBoundary,
  subscribeBidBoundary,
} from '../dev/bid-boundary';

export function downloadBidBoundary(host: HostAdapter, json: string, run: string): void {
  if (!isBidBoundaryHost(host) || !json || !/^[a-z\d][a-z\d._-]{0,79}$/iu.test(run)) return;
  const url = URL.createObjectURL(new Blob([json], { type: 'application/json;charset=utf-8' }));
  const anchor = document.createElement('a');
  try {
    anchor.href = url;
    anchor.download = `bid-boundary-${run}.json`;
    document.body.appendChild(anchor);
    anchor.click();
  } finally {
    anchor.remove();
    window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  }
}

export function BidBoundaryAcceptance({
  host,
  documentName,
  busy,
  onBusyChange,
}: {
  host: HostAdapter;
  documentName: string | undefined;
  busy: boolean;
  onBusyChange: (busy: boolean) => void;
}) {
  const [run, setRun] = useState('');
  const [exactName, setExactName] = useState('');
  const [view, setView] = useState(() => getBidBoundaryView(host));
  const [error, setError] = useState('');
  const [capturing, setCapturing] = useState(false);
  useEffect(() => {
    setView(getBidBoundaryView(host));
    return subscribeBidBoundary(host, () => setView(getBidBoundaryView(host)));
  }, [host]);
  if (!isBidBoundaryHost(host)) return null;

  async function supplement(stage: 'before' | 'afterCancel' | 'afterResult') {
    if (busy || capturing || !view.enabled) return;
    setCapturing(true);
    onBusyChange(true);
    setError('');
    try {
      await captureBidBoundarySupplement(host, stage);
    } catch {
      setError('本次独立只读补采未完成；未导出宿主错误原文。');
    } finally {
      setCapturing(false);
      onBusyChange(false);
    }
  }

  return (
    <details className="activity">
      <summary>开发验收：BID 同次段落边界</summary>
      <p>
        默认关闭。手动绑定 run 与精确文档名后，只记录 BID 表单入口、prepare、execute-preflight
        的真实业务读取，并单独记录已缓存的表单材料、人工关联、实际报告与任务取消状态。
        启动本面板不读取正文；助手普通选区刷新仍按原流程读取。
        采集含完整正文及材料，仅存于本页内存，下载或复制后请按验收材料保管。不会自动判定验收通过。
      </p>
      <label>
        run（1–80 位字母、数字、点、下划线或连字符）
        <input
          value={run}
          maxLength={80}
          disabled={busy || view.enabled}
          onChange={(event) => setRun(event.target.value)}
          autoComplete="off"
        />
      </label>
      <label>
        精确文档名（当前显示：{documentName ?? '未读取'}）
        <input
          value={exactName}
          disabled={busy || view.enabled}
          onChange={(event) => setExactName(event.target.value)}
          autoComplete="off"
        />
      </label>
      <button
        className="secondary-button"
        disabled={busy || capturing || view.enabled}
        onClick={() => {
          if (!startBidBoundary(host, run, exactName, documentName)) {
            setError('未启用：请填写有效 run，并逐字输入当前显示的完整文档名。');
            return;
          }
          setError('');
          setView(getBidBoundaryView(host));
        }}
      >
        启用此 run（清空上次事件）
      </button>
      <button
        className="secondary-button"
        disabled={busy || capturing || !view.enabled}
        onClick={() => stopBidBoundary(host)}
      >
        停止采集并保留事件
      </button>
      <p>
        before / afterCancel / afterResult 是手动独立只读补采，标记为 independent-read，不能替代
        business-input。正常打开 BID 表单、提交预览与查看结果时自动关联同次业务输入。
      </p>
      {(['before', 'afterCancel', 'afterResult'] as const).map((stage) => (
        <button
          key={stage}
          className="secondary-button"
          disabled={busy || capturing || !view.enabled}
          onClick={() => void supplement(stage)}
        >
          独立只读补采 {stage}
        </button>
      ))}
      <div role="status">
        <p>{view.status}</p>
        <p>
          run：{view.run || '—'}；精确文档名：{view.documentName || '—'}
        </p>
        <p>
          stage：{view.stage ?? '—'}；event count：{view.eventCount} / 32
        </p>
        <p>business-state count：{view.businessEventCount} / 32</p>
        <p>{view.businessStatus}</p>
        <p>session：{view.sessionId || '尚无同次事件'}</p>
        <p style={{ overflowWrap: 'anywhere' }}>url / FullName：{view.documentUrl || '—'}</p>
      </div>
      {error && <p role="alert">{error}</p>}
      <button
        className="secondary-button"
        disabled={busy || capturing || (!view.eventCount && !view.businessEventCount)}
        onClick={() => {
          try {
            downloadBidBoundary(host, view.json, view.run);
          } catch {
            setError('JSON 下载未完成，可从下方完整 JSON 文本框复制。');
          }
        }}
      >
        下载完整 BID 边界 JSON
      </button>
      <label>
        完整导出 JSON（与下载内容相同，可全选复制转录）
        <textarea
          readOnly
          value={view.json}
          rows={12}
          style={{ width: '100%', fontFamily: 'monospace' }}
        />
      </label>
    </details>
  );
}
