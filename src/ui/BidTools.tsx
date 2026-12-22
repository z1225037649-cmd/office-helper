import { useEffect, useLayoutEffect, useRef, useState } from 'react';
import { evidenceTextExcerpt } from '../features/bid-checklist/materials';
import { readBidSource } from '../features/bid-tools/source';
import { downloadFile } from '../services/local-files';
import { bidExport, exportNames, type ExportKind } from '../features/bid-tools/exports';
import { inspectBid } from '../features/bid-tools/inspect';
import { readLibrary, saveLibrary } from '../features/bid-tools/library';
import {
  categories,
  emptyReview,
  materialName,
  position,
  reviewStatuses,
  type BidReview,
  type BidSource,
  type InspectionItem,
  type Reviews,
  type SourceLine,
} from '../features/bid-tools/model';
import './bid-tools.css';

function today() {
  const now = new Date();
  return [
    now.getFullYear(),
    String(now.getMonth() + 1).padStart(2, '0'),
    String(now.getDate()).padStart(2, '0'),
  ].join('-');
}

function message(error: unknown) {
  return error instanceof Error ? error.message : '操作失败，请核对文档后重试。';
}

function SourceExcerpt({ label, line }: { label: string; line: SourceLine }) {
  return (
    <div className="bid-source">
      <strong>{label}</strong> · {position(line)}
      <pre>{line.text}</pre>
    </div>
  );
}

function ReviewItem({
  item,
  review,
  onChange,
  materials,
}: {
  item: InspectionItem;
  review: BidReview;
  onChange: (next: BidReview) => void;
  materials: BidSource[];
}) {
  return (
    <details className="bid-review-item">
      <summary>
        <strong>
          {item.attention && '重点 · '}
          {categories[item.category]} · {review.status}
        </strong>
        <span>{item.subject ?? evidenceTextExcerpt(item.original.text, 80)}</span>
      </summary>
      <p>{item.reason}</p>
      <SourceExcerpt label="原文" line={item.original} />
      {item.related && <SourceExcerpt label="对照原文" line={item.related} />}
      {item.response && <SourceExcerpt label="应答候选" line={item.response} />}
      {item.evidence?.map((line) => (
        <SourceExcerpt key={line.source} label="证明候选" line={line} />
      ))}
      {item.evidence && (
        <label className="form-field">
          人工填写的响应
          <textarea
            rows={3}
            maxLength={4000}
            value={review.response}
            onChange={(event) => onChange({ ...review, response: event.target.value })}
          />
        </label>
      )}
      {materials.length > 0 && (
        <fieldset>
          <legend>人工关联材料</legend>
          {materials.map((source, index) => {
            const name = materialName(source, index);
            return (
              <label className="check-option" key={name}>
                <input
                  type="checkbox"
                  checked={review.materials.includes(name)}
                  onChange={(event) =>
                    onChange({
                      ...review,
                      materials: event.target.checked
                        ? [...review.materials, name]
                        : review.materials.filter((entry) => entry !== name),
                    })
                  }
                />
                {name}
              </label>
            );
          })}
        </fieldset>
      )}
      <label className="form-field">
        复核状态
        <select
          value={review.status}
          onChange={(event) =>
            onChange({ ...review, status: event.target.value as BidReview['status'] })
          }
        >
          {reviewStatuses.map((status) => (
            <option key={status}>{status}</option>
          ))}
        </select>
      </label>
      <label className="form-field">
        核对说明
        <textarea
          rows={3}
          maxLength={1000}
          value={review.note}
          onChange={(event) => onChange({ ...review, note: event.target.value })}
        />
      </label>
    </details>
  );
}

const pageSize = 10;
const kinds = Object.keys(exportNames) as ExportKind[];

function InspectionResults({
  items,
  materials,
  onDownload,
}: {
  items: InspectionItem[];
  materials: BidSource[];
  onDownload: (kind: ExportKind, reviews: Reviews) => void;
}) {
  const [reviews, setReviews] = useState<Reviews>({});
  const [filter, setFilter] = useState('all');
  const [page, setPage] = useState(0);
  if (!items.length)
    return <p role="status">未提取到可核对项目，请检查正文、字段标签和分行，并人工核对原件。</p>;
  const filtered = items
    .map((item, index) => ({ item, index }))
    .filter(({ item }) => {
      if (filter === 'priority') return item.attention;
      if (filter === 'critical') return item.critical;
      if (filter === 'materials') return item.materialRequired;
      if (filter === 'omissions') return item.possibleOmission;
      return filter === 'all' || item.category === filter;
    });
  const reviewed = Object.values(reviews).filter(
    (review) => review && review.status !== '待人工核对',
  ).length;
  return (
    <section aria-label="标书核对结果">
      <p role="status">
        共 {items.length} 项，重点 {items.filter((item) => item.attention).length} 项，已复核{' '}
        {reviewed} 项。
      </p>
      <label className="form-field">
        筛选结果
        <select
          value={filter}
          onChange={(event) => {
            setFilter(event.target.value);
            setPage(0);
          }}
        >
          <option value="all">全部</option>
          <option value="priority">重点提示</option>
          <option value="critical">废标风险与重点条款</option>
          <option value="materials">疑似必交材料</option>
          <option value="omissions">可能漏答或缺件</option>
          {Object.entries(categories).map(([value, label]) => (
            <option key={value} value={value}>
              {label}
            </option>
          ))}
        </select>
      </label>
      {!filtered.length && <p>当前筛选下没有核对项。</p>}
      {filtered.slice(page * pageSize, (page + 1) * pageSize).map(({ item, index }) => (
        <ReviewItem
          key={index}
          item={item}
          review={reviews[index] ?? emptyReview}
          materials={materials}
          onChange={(next) => setReviews((previous) => ({ ...previous, [index]: next }))}
        />
      ))}
      {filtered.length > pageSize && (
        <div className="bid-actions">
          <button
            className="secondary-button"
            type="button"
            disabled={!page}
            onClick={() => setPage(page - 1)}
          >
            上一页
          </button>
          <span>
            {page + 1} / {Math.ceil(filtered.length / pageSize)}
          </span>
          <button
            className="secondary-button"
            type="button"
            disabled={(page + 1) * pageSize >= filtered.length}
            onClick={() => setPage(page + 1)}
          >
            下一页
          </button>
        </div>
      )}
      <p className="form-note">
        导出范围包含各页的全部相关项目。更改文档、材料或核对日期会清除本次复核记录，请先导出。
      </p>
      <div className="bid-actions">
        {kinds.map((kind) => (
          <button
            key={kind}
            className="secondary-button"
            type="button"
            onClick={() => onDownload(kind, reviews)}
          >
            {exportNames[kind]} XLSX
          </button>
        ))}
      </div>
    </section>
  );
}

function MaterialLibrary({
  materials,
  onChange,
}: {
  materials: BidSource[];
  onChange: (materials: BidSource[]) => void;
}) {
  const [saved, setSaved] = useState<BidSource[]>([]);
  const [info, setInfo] = useState('');
  const [search, setSearch] = useState('');
  const [name, setName] = useState('');
  const [text, setText] = useState('');
  const [deleting, setDeleting] = useState<number>();

  function refresh() {
    try {
      setSaved(readLibrary(localStorage));
      setDeleting(undefined);
      setInfo('');
    } catch (error) {
      setInfo(`读取本机材料库失败。${message(error)}`);
    }
  }

  useEffect(refresh, []);

  function updateLibrary(next: BidSource[]) {
    try {
      setSaved(saveLibrary(localStorage, saved, next));
      setDeleting(undefined);
      setInfo('已更新本机材料库。');
    } catch (error) {
      setInfo(`保存失败，请检查本机存储空间。${message(error)}`);
    }
  }

  function included(entries: BidSource[], source: BidSource) {
    return entries.some((item) => item.fileName === source.fileName && item.text === source.text);
  }

  return (
    <>
      <details>
        <summary>粘贴证明材料</summary>
        <label className="form-field">
          材料名称
          <input maxLength={160} value={name} onChange={(event) => setName(event.target.value)} />
        </label>
        <label className="form-field">
          材料正文
          <textarea
            maxLength={200000}
            value={text}
            onChange={(event) => setText(event.target.value)}
          />
        </label>
        <button
          type="button"
          className="secondary-button"
          disabled={!name.trim() || !text.trim() || materials.length >= 10}
          onClick={() => {
            onChange([...materials, { fileName: name.trim(), text }]);
            setName('');
            setText('');
          }}
        >
          添加到本次核对
        </button>
      </details>
      <p className="form-note">
        共 {materials.length} / 10
        份。点击“保存到本机”会将该份材料的名称和正文以明文保存在当前浏览器或插件的本地存储中。
      </p>
      {materials.map((source, index) => (
        <div key={index} className="bid-source">
          <details>
            <summary>{materialName(source, index)}</summary>
            <pre>{source.text}</pre>
          </details>
          <div className="bid-actions">
            <button
              type="button"
              className="secondary-button"
              disabled={included(saved, source)}
              onClick={() => updateLibrary([...saved, source])}
            >
              {included(saved, source) ? '已存入材料库' : '保存到本机'}
            </button>
            <button
              type="button"
              className="secondary-button"
              onClick={() => onChange(materials.filter((_, i) => i !== index))}
            >
              移出本次核对
            </button>
          </div>
        </div>
      ))}
      <details>
        <summary>本机企业材料库（{saved.length}）</summary>
        <button type="button" className="secondary-button" onClick={refresh}>
          刷新材料库
        </button>
        <label className="form-field">
          按名称或正文搜索
          <input type="search" value={search} onChange={(event) => setSearch(event.target.value)} />
        </label>
        {saved.map((source, index) => {
          if (
            ![source.fileName, source.text].some((value) =>
              value.toLowerCase().includes(search.trim().toLowerCase()),
            )
          )
            return null;
          return (
            <div key={index} className="bid-source">
              <details>
                <summary>{source.fileName}</summary>
                <pre>{source.text}</pre>
              </details>
              <div className="bid-actions">
                <button
                  type="button"
                  className="secondary-button"
                  disabled={materials.length >= 10 || included(materials, source)}
                  onClick={() => onChange([...materials, source])}
                >
                  加入本次核对
                </button>
                {deleting === index ? (
                  <>
                    <button
                      type="button"
                      className="secondary-button"
                      onClick={() => updateLibrary(saved.filter((_, i) => i !== index))}
                    >
                      确认从本机删除
                    </button>
                    <button
                      type="button"
                      className="secondary-button"
                      onClick={() => setDeleting(undefined)}
                    >
                      取消
                    </button>
                  </>
                ) : (
                  <button
                    type="button"
                    className="secondary-button"
                    onClick={() => setDeleting(index)}
                  >
                    从库中删除
                  </button>
                )}
              </div>
            </div>
          );
        })}
      </details>
      {info && <p role="status">{info}</p>}
    </>
  );
}

const sourceLabels = { tender: '招标文件', response: '投标文件', materials: '证明材料' };
type SourceKind = keyof typeof sourceLabels;
const blank = { fileName: '粘贴文本', text: '' };

export function BidTools({ busy, autoOpen = false }: { busy: boolean; autoOpen?: boolean }) {
  const [sources, setSources] = useState({ tender: blank, response: blank });
  const [materials, setMaterials] = useState<BidSource[]>([]);
  const [reference, setReference] = useState(today);
  const [previousTerms, setPreviousTerms] = useState('');
  const [results, setResults] = useState<InspectionItem[]>();
  const [error, setError] = useState('');
  const [activity, setActivity] = useState('');
  const revision = useRef(0);
  const details = useRef<HTMLDetailsElement>(null);
  useLayoutEffect(() => {
    if (autoOpen && details.current) details.current.open = true;
  }, [autoOpen]);
  useEffect(
    () => () => {
      revision.current++;
    },
    [],
  );

  function invalidate() {
    revision.current++;
    setActivity('');
    setResults(undefined);
    setError('');
  }

  async function load(kind: SourceKind, files: File[]) {
    if (!files.length) return;
    const read = ++revision.current;
    setError('');
    setActivity('正在读取文件…');
    try {
      if (kind === 'materials' && files.length + materials.length > 10)
        throw new TypeError('本次核对最多添加 10 份证明材料。');
      const loaded: BidSource[] = [];
      for (const file of files) {
        if (/\.(?:docx|txt)$/iu.test(file.name)) loaded.push(await readBidSource(file));
        else {
          const isPdf = /\.pdf$/iu.test(file.name);
          if (
            isPdf
              ? !(await file.slice(0, 1024).text()).includes('%PDF-')
              : !/\.(?:png|jpe?g|webp|bmp)$/iu.test(file.name)
          ) {
            throw new TypeError(
              `“${file.name}”格式不正确。支持 DOCX、TXT、PDF 和常见图片，请检查文件是否损坏。`,
            );
          }
          const { readLocalFile } = await import('../features/file-tools/reader');
          const pages = await readLocalFile(file, '', 'auto', (value) => {
            if (read === revision.current) setActivity(value);
          });
          if (!pages.some((page) => page.text.trim()))
            throw new Error(`“${file.name}”没有可识别的正文。`);
          const text = pages.map((page) => `【${page.label}】\n${page.text}`).join('\n');
          if (text.length > 200_000) throw new Error('材料超过 20 万字符，请按章节拆分后导入。');
          loaded.push({ fileName: file.name, text });
        }
        if (read !== revision.current) return;
      }
      if (kind === 'materials') setMaterials([...materials, ...loaded]);
      else setSources({ ...sources, [kind]: loaded[0]! });
      invalidate();
    } catch (error) {
      if (read === revision.current) setError(message(error));
    } finally {
      if (read === revision.current) setActivity('');
    }
  }

  function upload(kind: SourceKind) {
    return (
      <label className="form-field">
        导入{sourceLabels[kind]}
        <input
          type="file"
          accept=".docx,.txt,.pdf,.png,.jpg,.jpeg,.webp,.bmp"
          multiple={kind === 'materials'}
          onChange={(event) => {
            const files = Array.from(event.target.files ?? []);
            event.target.value = '';
            void load(kind, files);
          }}
        />
      </label>
    );
  }

  async function download(kind: ExportKind, reviews: Reviews) {
    if (!results) return;
    const id = ++revision.current;
    setError('');
    setActivity('正在生成工作簿…');
    try {
      const { fileName, columns, rows } = bidExport(kind, results, reviews);
      if (!rows.length) throw new TypeError(`本次没有可导出到“${exportNames[kind]}”的项目。`);
      const { serializeSheetBatchXlsx } = await import('../features/sheet-batch/xlsx');
      if (id !== revision.current) return;
      const bytes = serializeSheetBatchXlsx(columns, rows, exportNames[kind]);
      downloadFile(
        fileName,
        new Blob([bytes], {
          type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        }),
      );
    } catch (error) {
      if (id === revision.current) setError(message(error));
    } finally {
      if (id === revision.current) setActivity('');
    }
  }

  return (
    <details ref={details} className="bid-tools feature-form">
      <summary>标书核对与响应表</summary>
      <p className="form-note">
        导入 DOCX、TXT、PDF、扫描图片或粘贴正文。请核对识别文字和每条匹配依据。DOCX
        行号以提取的正文和表格行为准，页眉、页脚、文本框及图片请另行核对。
      </p>
      <fieldset className="bid-workspace" disabled={busy || !!activity}>
        {(['tender', 'response'] as const).map((kind) => (
          <div key={kind}>
            {upload(kind)}
            <label className="form-field">
              {sourceLabels[kind]}正文 · {sources[kind].fileName}
              <textarea
                rows={4}
                maxLength={200000}
                value={sources[kind].text}
                placeholder={`粘贴${sourceLabels[kind]}正文`}
                onChange={(event) => {
                  invalidate();
                  setSources({
                    ...sources,
                    [kind]: {
                      fileName: sources[kind].fileName === '粘贴文本' ? '粘贴文本' : '编辑后的文本',
                      text: event.target.value,
                    },
                  });
                }}
              />
            </label>
          </div>
        ))}
        {upload('materials')}
        <MaterialLibrary
          materials={materials}
          onChange={(next) => {
            invalidate();
            setMaterials(next);
          }}
        />
        <label className="form-field">
          证书核对日期（30 天内到期提醒）
          <input
            type="date"
            value={reference}
            onChange={(event) => {
              invalidate();
              setReference(event.target.value);
            }}
          />
        </label>
        <p className="form-note">
          项目名称、编号、公司、日期和报价可按“字段名：内容”填写。数量、单价和合计可连续分行填写，或从带表头的报价表粘贴。人民币大小写请放在同一行或相邻两行。
        </p>
        <label className="form-field">
          旧项目名称或残留词（可选，每行一项，最多 30 项）
          <textarea
            rows={3}
            maxLength={3030}
            value={previousTerms}
            onChange={(event) => {
              invalidate();
              setPreviousTerms(event.target.value);
            }}
          />
        </label>
        <p className="form-note">
          自动扫描投标正文和材料中的【填写】、XX公司、待补充、TODO
          等占位符；旧项目词按原文字面匹配，候选需人工复核。
        </p>
        <button
          className="primary-button"
          type="button"
          disabled={!!results}
          onClick={() => {
            try {
              setError('');
              setResults(
                inspectBid(
                  sources.tender,
                  sources.response,
                  materials,
                  reference,
                  previousTerms.split(/\r?\n/u),
                ),
              );
            } catch (error) {
              setError(message(error));
            }
          }}
        >
          开始核对
        </button>
        {results && (
          <InspectionResults items={results} materials={materials} onDownload={download} />
        )}
      </fieldset>
      {activity && <p role="status">{activity}</p>}
      {error && <p role="alert">{error}</p>}
    </details>
  );
}
