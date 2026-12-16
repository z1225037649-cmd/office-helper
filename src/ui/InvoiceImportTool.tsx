import { useLayoutEffect, useMemo, useRef, useState } from 'react';
import {
  extractInvoiceFile,
  invoiceExtractionLimits,
  invoiceRecordsToSource,
  type InvoiceRecord,
} from '../features/sheet-tools/invoice-extraction';
import type { SheetBatchSource } from '../features/sheet-batch/types';

export function InvoiceImportTool({
  busy,
  remainingFiles,
  remainingBytes,
  onAddSource,
}: {
  busy: boolean;
  remainingFiles: number;
  remainingBytes: number;
  onAddSource: (source: SheetBatchSource, files: readonly File[]) => void;
}) {
  const [records, setRecords] = useState<readonly InvoiceRecord[]>([]);
  const [files, setFiles] = useState<readonly File[]>([]);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState('');
  const [notice, setNotice] = useState('');
  const request = useRef(0);
  const picker = useRef<HTMLInputElement>(null);
  const locked = busy || loading;
  useLayoutEffect(
    () => () => {
      request.current++;
    },
    [],
  );
  const source = useMemo(
    () => (records.length ? invoiceRecordsToSource(records) : undefined),
    [records],
  );
  const complete =
    source?.rows.every((row) => row.slice(0, 4).every((value) => value !== '')) ?? false;
  const reviewed = records.length > 0 && records.every((record) => record.reviewed);

  async function readFiles(selected: readonly File[]) {
    const id = ++request.current;
    setLoading(true);
    setError('');
    setNotice('');
    try {
      if (
        !selected.length ||
        selected.length > Math.min(invoiceExtractionLimits.files, remainingFiles)
      )
        throw new TypeError('本次选择超过剩余文件数量，请减少发票文件。');
      if (selected.some((file) => !/\.(?:xml|ofd|pdf)$/iu.test(file.name)))
        throw new TypeError('请选择 XML、OFD 或带文字的 PDF 发票。');
      if (selected.some((file) => file.size > invoiceExtractionLimits.fileBytes))
        throw new TypeError('单张发票文件最多 10 MB。');
      if (selected.reduce((sum, file) => sum + file.size, 0) > remainingBytes)
        throw new TypeError('本次选择超过批次剩余容量，所有文件合计最多 50 MB。');
      const extracted: InvoiceRecord[] = [];
      for (const file of selected) {
        try {
          const record = await extractInvoiceFile(file, (message) => {
            if (id === request.current) setNotice(file.name + '：' + message);
          });
          if (id !== request.current) return;
          extracted.push(record);
        } catch (cause) {
          if (id !== request.current) return;
          extracted.push({
            sourceFile: file.name,
            location: '未自动提取',
            number: '',
            date: '',
            seller: '',
            total: '',
            issues: [cause instanceof Error ? cause.message : '文件无法读取，请对照原票补充。'],
          });
        }
      }
      if (id !== request.current) return;
      setFiles(selected);
      setRecords(extracted);
      setNotice('已完成本地提取。请逐张对照原票核对四项字段，并勾选复核后加入批次。');
    } catch (cause) {
      if (id === request.current)
        setError(cause instanceof Error ? cause.message : '发票文件无法读取。');
    } finally {
      if (id === request.current) setLoading(false);
    }
  }
  function edit(index: number, field: 'number' | 'date' | 'seller' | 'total', value: string) {
    setRecords((current) =>
      current.map((record, row) =>
        row === index ? { ...record, [field]: value, reviewed: false } : record,
      ),
    );
    setError('');
    setNotice('字段已修改，请重新勾选该票的复核确认。');
  }
  function confirm() {
    if (!source || !reviewed || !complete || locked) return;
    try {
      onAddSource(source, files);
      setRecords([]);
      setFiles([]);
      setNotice('已将复核后的发票作为一个来源加入批次；可与银行流水来源进行两表对账。');
      setError('');
    } catch (cause) {
      setError(cause instanceof Error ? cause.message : '无法加入批次。');
    }
  }
  return (
    <section className="sheet-batch-findings" aria-label="发票字段提取与复核">
      <h3>发票字段提取与复核</h3>
      <p>
        选择 XML、OFD 或带文字的
        PDF，提取发票号码、开票日期、销方名称、价税合计。每个文件按一张票处理；多张票、缺失字段和图片型
        PDF 需要人工补充。本入口不执行 OCR。
      </p>
      <p>
        发票号码按 8 位或 20
        位文本保存，保留前导零。提取结果先核对，再作为普通表格来源加入合并与两表对账；金额用于对账，重复导入仍需人工核对。
      </p>
      <input
        ref={picker}
        hidden
        type="file"
        multiple
        accept=".xml,.ofd,.pdf"
        aria-label="选择 XML、OFD 或 PDF 发票"
        disabled={locked || remainingFiles < 1}
        onChange={(event) => {
          const selected = Array.from(event.currentTarget.files ?? []);
          event.currentTarget.value = '';
          if (selected.length) void readFiles(selected);
        }}
      />
      <button
        type="button"
        className="secondary-button"
        disabled={locked || remainingFiles < 1}
        onClick={() => picker.current?.click()}
      >
        {loading ? '正在提取发票…' : records.length ? '重新选择发票文件' : '选择发票 XML／OFD／PDF'}
      </button>
      {!!records.length && (
        <>
          <div
            className="sheet-batch-table-wrap"
            role="region"
            aria-label="发票提取字段核对表"
            tabIndex={0}
          >
            <table>
              <thead>
                <tr>
                  <th>来源文件</th>
                  <th>发票号码（文本）</th>
                  <th>开票日期</th>
                  <th>销方名称</th>
                  <th>价税合计</th>
                  <th>复核</th>
                </tr>
              </thead>
              <tbody>
                {records.map((record, index) => (
                  <tr key={index}>
                    <td>
                      {record.sourceFile}
                      <br />
                      {record.location}
                    </td>
                    {(['number', 'date', 'seller', 'total'] as const).map((field) => (
                      <td key={field}>
                        <input
                          aria-label={
                            record.sourceFile +
                            ' ' +
                            {
                              number: '发票号码',
                              date: '开票日期',
                              seller: '销方名称',
                              total: '价税合计',
                            }[field]
                          }
                          type="text"
                          value={record[field]}
                          maxLength={field === 'seller' ? 200 : 64}
                          disabled={locked}
                          onChange={(event) => edit(index, field, event.currentTarget.value)}
                        />
                      </td>
                    ))}
                    <td>
                      <label>
                        <input
                          type="checkbox"
                          aria-label={record.sourceFile + ' 已对照原票复核'}
                          checked={!!record.reviewed}
                          disabled={locked}
                          onChange={(event) => {
                            const checked = event.currentTarget.checked;
                            setRecords((current) =>
                              current.map((row, rowIndex) =>
                                rowIndex === index ? { ...row, reviewed: checked } : row,
                              ),
                            );
                          }}
                        />
                        已对照原票复核
                      </label>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <ul aria-label="发票提取待复核项">
            {records.flatMap((record, index) =>
              record.issues.map((issue, issueIndex) => (
                <li key={index + '-' + issueIndex}>
                  <strong>{record.sourceFile}</strong>
                  <span>{issue}</span>
                </li>
              )),
            )}
          </ul>
          <p>
            上方保留提取时的待复核项作为记录。四项字段都须有效：8／20
            位号码、有效年月日、销方名称、最多两位小数的金额。图片票可对照原票手工填入。
          </p>
          {!complete && <p role="alert">仍有缺失或格式无法确定的字段，请补充后再加入批次。</p>}
          <button
            type="button"
            className="primary-button"
            disabled={locked || !reviewed || !complete}
            onClick={confirm}
          >
            确认发票字段并加入批次
          </button>
        </>
      )}
      {error && <p role="alert">{error}</p>}
      {notice && <p role="status">{notice}</p>}
    </section>
  );
}
