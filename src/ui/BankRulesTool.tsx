import { useLayoutEffect, useRef, useState } from 'react';
import {
  classifyBankTransactions,
  exportBankRules,
  importBankRules,
  readBankRules,
  saveBankRules,
  validateBankRules,
  type BankClassificationPreview,
  type BankColumnMapping,
  type BankRule,
} from '../features/sheet-tools/bank-rules';
import type { SheetBatchPlan } from '../features/sheet-batch/types';
import { downloadFile } from '../services/local-files';

export function BankRulesTool({ plan, busy }: { plan: SheetBatchPlan; busy: boolean }) {
  const [initial] = useState(() => {
    try {
      return { rules: readBankRules(localStorage), error: '' };
    } catch (cause) {
      return {
        rules: [] as readonly BankRule[],
        error: cause instanceof Error ? cause.message : '本地规则无法读取。',
      };
    }
  });
  const [rules, setRules] = useState(initial.rules);
  const [mapping, setMapping] = useState<BankColumnMapping>({});
  const [draft, setDraft] = useState<Omit<BankRule, 'id'>>({
    priority: 100,
    field: 'either',
    mode: 'keyword',
    pattern: '',
    direction: 'any',
    account: '',
  });
  const [preview, setPreview] = useState<BankClassificationPreview>();
  const [filter, setFilter] = useState('all');
  const [error, setError] = useState(initial.error);
  const [notice, setNotice] = useState('');
  const [loading, setLoading] = useState(false);
  const picker = useRef<HTMLInputElement>(null);
  const request = useRef(0);
  const active = useRef(preview);
  const locked = busy || loading;
  useLayoutEffect(() => {
    active.current = preview;
    return () => {
      active.current = undefined;
      request.current++;
    };
  }, [preview, plan]);
  useLayoutEffect(() => {
    setPreview(undefined);
    setMapping({});
    setNotice('');
    request.current++;
  }, [plan]);
  function changed() {
    setPreview(undefined);
    active.current = undefined;
    setNotice('');
    setError('');
    request.current++;
  }
  function report(cause: unknown) {
    setError(cause instanceof Error ? cause.message : '本地规则处理失败。');
  }
  function addRule() {
    try {
      const next = validateBankRules([...rules, { ...draft, id: crypto.randomUUID() }]);
      changed();
      setRules(next);
      setDraft({ ...draft, pattern: '', account: '' });
    } catch (cause) {
      report(cause);
    }
  }
  async function importFile(file: File) {
    const id = ++request.current;
    setLoading(true);
    setError('');
    try {
      if (file.size > 512_000 || !/\.(?:json|csv)$/iu.test(file.name))
        throw new TypeError('请选择不超过 500 KB 的 JSON 或 CSV 规则表。');
      const next = importBankRules(await file.text(), /\.csv$/iu.test(file.name) ? 'csv' : 'json');
      if (id !== request.current) return;
      changed();
      setRules(next);
      setNotice('已导入 ' + next.length + ' 条规则；检查后可保存到本机。');
    } catch (cause) {
      if (id === request.current) report(cause);
    } finally {
      setLoading(false);
    }
  }
  function exportRules(format: 'json' | 'csv') {
    try {
      downloadFile(
        'bank-rules.' + format,
        new Blob([exportBankRules(rules, format)], {
          type: format === 'json' ? 'application/json;charset=utf-8' : 'text/csv;charset=utf-8',
        }),
      );
      setNotice('规则表已交给浏览器下载。');
    } catch (cause) {
      report(cause);
    }
  }
  async function downloadResult() {
    if (!preview) return;
    const current = preview;
    const id = ++request.current;
    setLoading(true);
    setError('');
    try {
      const { prepareSheetBatchXlsx } = await import('../features/sheet-batch/xlsx');
      if (id !== request.current || active.current !== current) return;
      const output = prepareSheetBatchXlsx(current.table.columns, current.table.rows, {
        numberFormats: current.table.numberFormats,
      });
      downloadFile(
        '银行流水-规则分类.xlsx',
        new Blob([output.bytes], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        }),
      );
      setNotice(
        '已生成带分类列的新 XLSX，冲突与未命中记录保留在表内。' +
          (output.longTextCells.length ? '部分内容较长，请核对打印预览。' : ''),
      );
    } catch (cause) {
      if (id === request.current) report(cause);
    } finally {
      setLoading(false);
    }
  }
  function column(label: string, key: keyof BankColumnMapping) {
    return (
      <label>
        {label}
        <select
          aria-label={label}
          value={mapping[key] ?? ''}
          disabled={locked}
          onChange={(event) => {
            changed();
            setMapping({ ...mapping, [key]: event.currentTarget.value || undefined });
          }}
        >
          <option value="">不选择</option>
          {plan.columns.map((name) => (
            <option key={name} value={name}>
              {name}
            </option>
          ))}
        </select>
      </label>
    );
  }
  const rows =
    preview?.rows.filter((row) => filter === 'all' || row.status === filter).slice(0, 30) ?? [];
  return (
    <section className="sheet-batch-findings" aria-label="银行流水规则分类">
      <h3>银行流水规则分类</h3>
      <p>
        关键词或正则结合收支方向映射会计科目。优先级越大越优先；最高优先级冲突时不填写科目。规则只保存在本机，可用
        JSON／CSV 交换。
      </p>
      <div>
        {column('摘要列', 'summary')}
        {column('对方户名列', 'counterparty')}
        {column('收支方向列', 'direction')}
        {column('带正负号的金额列（未选方向列时使用）', 'signedAmount')}
      </div>
      <p>
        方向列识别“收入／支出、收款／付款、in／out”等明确字样；未选方向列时才按正数收入、负数支出判断，零或无法转换的金额方向待核对。
      </p>
      <fieldset disabled={locked}>
        <legend>添加本地分类规则</legend>
        <label>
          匹配字段
          <select
            aria-label="规则匹配字段"
            value={draft.field}
            onChange={(event) =>
              setDraft({ ...draft, field: event.currentTarget.value as BankRule['field'] })
            }
          >
            <option value="either">摘要或对方户名</option>
            <option value="summary">摘要</option>
            <option value="counterparty">对方户名</option>
          </select>
        </label>
        <label>
          匹配方式
          <select
            aria-label="规则匹配方式"
            value={draft.mode}
            onChange={(event) =>
              setDraft({ ...draft, mode: event.currentTarget.value as BankRule['mode'] })
            }
          >
            <option value="keyword">关键词（不区分大小写）</option>
            <option value="regex">受限正则</option>
          </select>
        </label>
        <label>
          关键词或正则
          <input
            aria-label="规则内容"
            maxLength={128}
            value={draft.pattern}
            onChange={(event) => setDraft({ ...draft, pattern: event.currentTarget.value })}
          />
        </label>
        <label>
          收支方向
          <select
            aria-label="规则收支方向"
            value={draft.direction}
            onChange={(event) =>
              setDraft({ ...draft, direction: event.currentTarget.value as BankRule['direction'] })
            }
          >
            <option value="any">不限</option>
            <option value="income">收入</option>
            <option value="expense">支出</option>
          </select>
        </label>
        <label>
          会计科目
          <input
            aria-label="规则会计科目"
            maxLength={100}
            value={draft.account}
            onChange={(event) => setDraft({ ...draft, account: event.currentTarget.value })}
          />
        </label>
        <label>
          优先级
          <input
            aria-label="规则优先级"
            type="number"
            min="0"
            max="10000"
            value={draft.priority}
            onChange={(event) =>
              setDraft({ ...draft, priority: Number(event.currentTarget.value) })
            }
          />
        </label>
        <button type="button" className="secondary-button" onClick={addRule}>
          添加规则
        </button>
      </fieldset>
      <p>
        正则支持文字、字符类、.、^、$ 和 * +
        ?；示例：^工资.*、手续费、[0-9]+。不支持分组、或和回溯引用。单次计算、规则数量和文本长度均有限制。
      </p>
      {!!rules.length && (
        <ul aria-label="本地分类规则表">
          {rules.map((rule) => (
            <li key={rule.id}>
              <strong>
                {rule.priority} · {rule.account}
              </strong>
              <span>
                {rule.field} · {rule.mode} · {rule.pattern} · {rule.direction}
              </span>
              <button
                type="button"
                className="secondary-button"
                disabled={locked}
                onClick={() => {
                  changed();
                  setRules(rules.filter((item) => item.id !== rule.id));
                }}
              >
                删除规则 {rule.id.slice(0, 8)}
              </button>
            </li>
          ))}
        </ul>
      )}
      <div className="preview-buttons">
        <button
          type="button"
          className="secondary-button"
          disabled={locked}
          onClick={() => picker.current?.click()}
        >
          导入 JSON／CSV 规则
        </button>
        <input
          ref={picker}
          hidden
          type="file"
          aria-label="导入银行分类规则文件"
          accept=".json,.csv"
          onChange={(event) => {
            const file = event.currentTarget.files?.[0];
            event.currentTarget.value = '';
            if (file) void importFile(file);
          }}
        />
        <button
          type="button"
          className="secondary-button"
          disabled={locked}
          onClick={() => {
            try {
              saveBankRules(localStorage, rules);
              setNotice('分类规则已保存到本机，不包含流水数据。');
            } catch (cause) {
              report(cause);
            }
          }}
        >
          保存规则到本机
        </button>
        <button
          type="button"
          className="secondary-button"
          disabled={locked || !rules.length}
          onClick={() => exportRules('json')}
        >
          导出规则 JSON
        </button>
        <button
          type="button"
          className="secondary-button"
          disabled={locked || !rules.length}
          onClick={() => exportRules('csv')}
        >
          导出规则 CSV
        </button>
        <button
          type="button"
          className="primary-button"
          disabled={locked || !rules.length}
          onClick={() => {
            try {
              setError('');
              setNotice('');
              setPreview(classifyBankTransactions(plan, rules, mapping));
            } catch (cause) {
              report(cause);
            }
          }}
        >
          预览流水分类
        </button>
      </div>
      {preview && (
        <>
          <p role="status">
            已分类 {preview.counts.matched} 行，规则冲突 {preview.counts.conflict} 行，未命中{' '}
            {preview.counts.unmatched} 行。
          </p>
          <label>
            预览范围
            <select
              aria-label="流水分类预览范围"
              value={filter}
              onChange={(event) => setFilter(event.currentTarget.value)}
            >
              <option value="all">全部</option>
              <option value="conflict">规则冲突</option>
              <option value="unmatched">未命中</option>
            </select>
          </label>
          <ul aria-label="流水分类预览">
            {rows.map((row) => (
              <li key={row.rowIndex}>
                <strong>
                  {plan.rows[row.rowIndex]!.sourceLabel} · 原记录{' '}
                  {plan.rows[row.rowIndex]!.originalRowIndex + 1} ·{' '}
                  {row.account || (row.status === 'conflict' ? '规则冲突' : '未命中')}
                </strong>
                <span>
                  {row.matchedRuleIds.join('、')} {row.reason}
                </span>
              </li>
            ))}
          </ul>
          <p>预览显示所选范围前 30 行；导出保留全部原始列、来源位置与分类结果。</p>
          <button
            type="button"
            className="primary-button"
            disabled={locked}
            onClick={() => void downloadResult()}
          >
            确认分类并下载新 XLSX
          </button>
        </>
      )}
      {error && <p role="alert">{error}</p>}
      {notice && <p role="status">{notice}</p>}
    </section>
  );
}
