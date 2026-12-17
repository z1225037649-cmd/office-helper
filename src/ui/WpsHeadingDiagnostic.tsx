import { useEffect, useRef, useState } from 'react';
import type { HostAdapter } from '../core/contracts';
import { userMessage } from '../core/errors';
import type { WriterHeadingCheck } from '../dev/wps-heading-check';

interface DiagnosticHost extends HostAdapter {
  startWriterHeadingCheck(): Promise<WriterHeadingCheck>;
}

export function WpsHeadingDiagnostic({
  host,
  busy,
  onBusyChange,
}: {
  host: HostAdapter;
  busy: boolean;
  onBusyChange: (busy: boolean) => void;
}) {
  const [baseline, setBaseline] = useState<{ host: HostAdapter; check: WriterHeadingCheck }>();
  const [message, setMessage] = useState('');
  const [appliedCount, setAppliedCount] = useState(1);
  const request = useRef(0);
  const running = useRef(false);
  useEffect(() => {
    setBaseline(undefined);
    setMessage('');
    return () => {
      request.current++;
      if (running.current) onBusyChange(false);
      running.current = false;
    };
  }, [host, onBusyChange]);
  if (
    !import.meta.env.DEV ||
    host.info.id !== 'wps' ||
    host.info.kind !== 'text' ||
    typeof (host as Partial<DiagnosticHost>).startWriterHeadingCheck !== 'function'
  )
    return null;

  const check = baseline?.host === host ? baseline.check : undefined;
  async function observe(stage: 'baseline' | 'apply' | 'restore' | 'partial') {
    if (busy || running.current) return;
    const id = ++request.current;
    running.current = true;
    onBusyChange(true);
    setMessage('');
    try {
      if (stage === 'baseline') {
        setBaseline(undefined);
        setAppliedCount(1);
        const check = await (host as DiagnosticHost).startWriterHeadingCheck();
        if (id === request.current) setBaseline({ host, check });
      } else if (check) {
        const result =
          stage === 'partial' ? check.comparePrefix(appliedCount) : check.compare(stage);
        const label =
          stage === 'partial'
            ? `仅前 ${appliedCount} 个目标已套用时的`
            : stage === 'apply'
              ? '套用后'
              : '恢复后';
        const saved =
          result.saved === undefined ? '保存状态未知' : result.saved ? '已保存' : '未保存';
        const shared = result.changedStyles.length
          ? `共享样式有变化（${result.changedStyles.map((style) => (style === 'Normal' ? '正文' : '标题 ' + style.slice(-1))).join('、')}）`
          : '共享样式的显示设置相符';
        const labels = {
          references: '书签或批注引用标记及其顺序',
          rowMargins: '表格行的单元格边距设置',
          rowBorders: '表格行的边框设置',
        };
        const changes = !result.xml.matches && result.xml.changes;
        const detail = changes ? `（涉及${changes.map((key) => labels[key]).join('、')}）` : '';
        setMessage(
          `${label}核对结果 · 原生段落${result.native ? '相符' : '有差异'}，全文 XML ${result.xml.matches ? '相符' : '有差异'}${detail}，直接段落格式${result.direct ? '相符' : '有差异或无法读取'}。${shared}。当前${saved}${result.savedChanged ? '，保存状态与原稿不同' : ''}。`,
        );
      }
    } catch (error) {
      if (id !== request.current) return;
      setBaseline(undefined);
      setMessage(userMessage(error));
    } finally {
      if (id === request.current) {
        running.current = false;
        onBusyChange(false);
      }
    }
  }
  return (
    <details className="activity">
      <summary>开发验收 · WPS 标题保留核对</summary>
      <p>
        在验收副本中先采集原稿，再手动套用列出的标题，核对后手动恢复并再次核对。助手只读取当前文档，原稿数据保存在本页内存。此处无法验证另存文件和打印效果。
      </p>
      <button className="secondary-button" disabled={busy} onClick={() => void observe('baseline')}>
        {check ? '重新采集原稿' : '采集标题原稿'}
      </button>
      {check && (
        <>
          <p>
            原稿《{check.summary.name}》共 {check.summary.rows} 条，含{' '}
            {check.summary.rowEnds.length} 个表格行尾。两次全文读取一致。
            修订已关闭且无修订记录，已记录 {check.summary.sharedCount} 种共享样式的显示设置。
          </p>
          <p>
            目标段落中有 {check.summary.directCount} 处直接设置的分页、对齐或段后间距。
            {check.summary.directMatches
              ? '原生读数与原稿一致。'
              : '部分原生读数缺失或与原稿不符。'}
          </p>
          <p>
            {check.summary.targets
              .map((item) => `第 ${item.paragraph} 段 → ${item.style}`)
              .join('、')}
          </p>
          {check.summary.targets.length > 1 && (
            <>
              <p>按清单从前往后套用，从后往前恢复。中途核对时，只计入开头仍已套用的目标。</p>
              <label>
                仍已套用的目标数
                <input
                  type="number"
                  min={1}
                  max={check.summary.targets.length - 1}
                  disabled={busy}
                  value={Number.isNaN(appliedCount) ? '' : appliedCount}
                  onChange={(event) => {
                    setAppliedCount(event.currentTarget.valueAsNumber);
                    setMessage('');
                  }}
                />
              </label>
              <button
                className="secondary-button"
                disabled={
                  busy ||
                  !Number.isSafeInteger(appliedCount) ||
                  appliedCount < 1 ||
                  appliedCount >= check.summary.targets.length
                }
                onClick={() => void observe('partial')}
              >
                核对中间状态
              </button>
            </>
          )}
          <button
            className="secondary-button"
            disabled={busy}
            onClick={() => void observe('apply')}
          >
            核对套用后的内容
          </button>
          <button
            className="secondary-button"
            disabled={busy}
            onClick={() => void observe('restore')}
          >
            核对恢复后的内容
          </button>
          <button
            className="secondary-button"
            disabled={busy}
            onClick={() => {
              setBaseline(undefined);
              setMessage('');
            }}
          >
            清除本次核对
          </button>
        </>
      )}
      {message && <p role="status">{message}</p>}
    </details>
  );
}
