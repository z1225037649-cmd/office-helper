import { configChangedEvent } from '../services/preset-library';
import { useEffect } from 'react';
import { useId, useRef, useState } from 'react';
import {
  AlignCenter,
  Bold,
  Calculator,
  ChevronRight,
  IndentIncrease,
  ListCollapse,
  ScanText,
  Search,
  Sigma,
  Star,
  Columns3,
  WrapText,
  Printer,
  Copy,
  FileDown,
  FilePlus2,
  FileSpreadsheet,
  ScanSearch,
  Type,
  X,
  type LucideIcon,
} from 'lucide-react';
import type { FeatureDefinition } from '../core/contracts';
import { readPinnedFeatureIds, togglePinnedFeatureId } from '../services/pinned-features';

const featureLabels: Record<string, { label: string; Icon: LucideIcon }> = {
  'text.enlarge': { label: '调整字号', Icon: Type },
  'text.documentStyles': { label: '统一全文标题', Icon: ListCollapse },
  'text.previewDocumentStyles': { label: '预览全文标题（只读）', Icon: ListCollapse },
  'document.bidChecklist': { label: '检查标书要求', Icon: ScanSearch },
  'document.checkResiduals': { label: '检查交标残留词', Icon: ScanSearch },
  'text.bold': { label: '加粗文字', Icon: Bold },
  'text.cleanPunctuation': { label: '清理标点与空格', Icon: Type },
  'paragraph.center': { label: '段落居中', Icon: AlignCenter },
  'paragraph.spacing': { label: '设置行距', Icon: ListCollapse },
  'paragraph.indent': { label: '首行缩进', Icon: IndentIncrease },
  'sheet.sum': { label: '计算合计', Icon: Sigma },
  'sheet.average': { label: '计算平均值', Icon: Calculator },
  'sheet.writeFormula': { label: '当前格写公式', Icon: Calculator },
  'sheet.cleanValues': { label: '文本金额转数值', Icon: Columns3 },
  'sheet.cleanDates': { label: '清洗选区日期', Icon: Columns3 },
  'selection.inspect': { label: '查看选区', Icon: ScanText },
  'sheet.autofit': { label: '自动调整列宽', Icon: Columns3 },
  'sheet.wrap': { label: '单元格自动换行', Icon: WrapText },
  'sheet.header': { label: '强调选区表头', Icon: Bold },
  'sheet.print': { label: '打印前检查', Icon: Printer },
  'sheet.checkRecords': { label: '找重复和漏填', Icon: ScanSearch },
  'document.saveCopy': { label: '另存一份', Icon: Copy },
  'document.exportPdf': { label: '保存成 PDF', Icon: FileDown },
  'document.notice': { label: '生成通知', Icon: FilePlus2 },
};

const fallbackIcons = { text: Type, sum: Sigma, inspect: ScanText };
const maximumQuickFeatures = 4;
const groups = [
  { id: 'text', label: '文字' },
  { id: 'paragraph', label: '段落' },
  { id: 'sheet', label: '表格' },
  { id: 'document', label: '文件' },
  { id: 'other', label: '其他' },
] as const;

function featureGroup(id: string) {
  if (id.startsWith('text.')) return 'text';
  if (id.startsWith('paragraph.')) return 'paragraph';
  if (id.startsWith('sheet.')) return 'sheet';
  if (id.startsWith('document.')) return 'document';
  return 'other';
}

export function FeatureBrowser({
  features,
  busy,
  unavailableReason,
  onPrepare,
  onOpenBatchTool,
}: {
  features: readonly FeatureDefinition[];
  busy: boolean;
  unavailableReason: (feature: FeatureDefinition) => string | undefined;
  onPrepare: (id: string) => void;
  onOpenBatchTool: () => void;
}) {
  const [search, setSearch] = useState('');
  const [pinnedIds, setPinnedIds] = useState<readonly string[]>(() => {
    try {
      return readPinnedFeatureIds(localStorage);
    } catch {
      return [];
    }
  });
  const [pinError, setPinError] = useState('');
  const searchRef = useRef<HTMLInputElement>(null);
  const headingId = useId();
  const entries = features.map((feature) => ({ feature, reason: unavailableReason(feature) }));
  // The caller supplies features already filtered to the current document kind.
  const isSheet = features.some(
    (feature) => feature.kinds.includes('sheet') && !feature.kinds.includes('text'),
  );
  const preferredIds = isSheet
    ? ['sheet.cleanValues', 'sheet.writeFormula', 'sheet.sum', 'selection.inspect']
    : ['text.cleanPunctuation', 'text.enlarge', 'paragraph.spacing', 'selection.inspect'];
  const available = new Map(
    entries.filter(({ reason }) => !reason).map((entry) => [entry.feature.id, entry]),
  );
  useEffect(() => {
    function refresh() {
      try {
        setPinnedIds(readPinnedFeatureIds(localStorage));
        setPinError('');
      } catch {
        setPinError('无法读取常用功能设置。');
      }
    }
    window.addEventListener(configChangedEvent, refresh);
    return () => window.removeEventListener(configChangedEvent, refresh);
  }, []);
  const pinnedCount = pinnedIds.filter((id) => available.has(id)).length;
  const priority = new Set([...pinnedIds, ...preferredIds, ...available.keys()]);
  const quickFeatures = Array.from(priority)
    .filter((id) => available.has(id))
    .slice(0, maximumQuickFeatures)
    .map((id) => available.get(id)!);
  const query = search.trim().toLocaleLowerCase();
  const batchLabels = [
    '批量合并与数据检查',
    'csv',
    'tsv',
    'xlsx',
    '批量',
    '对账',
    '名单',
    '部门人数',
    '匹配',
    '汇总',
    '拆分',
    '清洗',
    '公式',
    '图表',
    '统计',
    '填充',
    '漏填',
    '查重',
  ];
  const showBatchTool =
    isSheet && batchLabels.some((label) => label.includes(query) || query.includes(label));
  const matchingFeatures = entries
    .filter(({ feature }) =>
      [
        feature.title,
        featureLabels[feature.id]?.label ?? feature.title,
        feature.description,
        ...feature.phrases,
      ].some((text) => text.toLocaleLowerCase().includes(query)),
    )
    .sort(
      (first, second) =>
        Number(pinnedIds.includes(second.feature.id)) -
        Number(pinnedIds.includes(first.feature.id)),
    );

  function togglePin(featureId: string) {
    setPinError('');
    try {
      setPinnedIds(togglePinnedFeatureId(localStorage, featureId, pinnedIds));
    } catch (error) {
      setPinError(error instanceof Error ? error.message : '无法保存常用功能设置。');
    }
  }

  function renderFeature({ feature, reason }: (typeof entries)[number], catalog = false) {
    const { label, Icon } = featureLabels[feature.id] ?? {
      label: feature.title,
      Icon: fallbackIcons[feature.icon],
    };
    const description = reason ?? feature.description;

    const isPinned = pinnedIds.includes(feature.id);
    return (
      <div key={feature.id} className={catalog ? 'catalog-feature-entry' : 'quick-feature-entry'}>
        <button
          type="button"
          className={catalog ? 'catalog-item' : 'quick-feature'}
          disabled={busy || !!reason}
          aria-label={label}
          aria-description={description}
          title={description}
          onClick={() => onPrepare(feature.id)}
        >
          <Icon size={16} aria-hidden="true" />
          {catalog ? (
            <span className="catalog-item-copy">
              <span className="feature-label">{label}</span>
              <span className="catalog-item-description">{description}</span>
            </span>
          ) : (
            <span className="feature-label">{label}</span>
          )}
        </button>
        <button
          type="button"
          className={'feature-pin-button' + (isPinned ? ' is-pinned' : '')}
          aria-label={isPinned ? '从常用功能移除：' + label : '固定到常用功能：' + label}
          aria-pressed={isPinned}
          title={isPinned ? '从常用功能移除' : '固定到常用功能'}
          onClick={() => togglePin(feature.id)}
        >
          <Star size={15} fill={isPinned ? 'currentColor' : 'none'} aria-hidden="true" />
        </button>
      </div>
    );
  }

  return (
    <>
      <section className="feature-section" aria-labelledby={headingId}>
        <div className="feature-section-heading">
          <h2 id={headingId}>快捷操作</h2>
          <span className="feature-count">{quickFeatures.length}</span>
        </div>
        <div className="quick-features">{quickFeatures.map((entry) => renderFeature(entry))}</div>
        {pinnedCount > maximumQuickFeatures && (
          <p className="feature-management-hint" role="status">
            已固定 {pinnedCount} 项，这里显示前 {maximumQuickFeatures}{' '}
            项。展开“全部功能”，点击实心星号可取消固定。
          </p>
        )}
        {pinError && (
          <p className="catalog-empty" role="status">
            {pinError}
          </p>
        )}
        {!quickFeatures.length && <p className="feature-empty">当前没有可用功能。</p>}
      </section>
      <details className="feature-catalog">
        <summary>
          <ChevronRight size={16} className="catalog-chevron" aria-hidden="true" />
          <span>全部功能</span>
          <span className="feature-count">{features.length}</span>
        </summary>
        <div className="feature-catalog-content">
          <div className="feature-search">
            <Search size={16} aria-hidden="true" />
            <input
              ref={searchRef}
              type="search"
              value={search}
              placeholder="搜索功能"
              aria-label="搜索功能"
              autoComplete="off"
              onChange={(event) => setSearch(event.target.value)}
            />
            {search && (
              <button
                type="button"
                className="feature-search-clear"
                aria-label="清空搜索"
                title="清空搜索"
                onClick={() => {
                  setSearch('');
                  searchRef.current?.focus();
                }}
              >
                <X size={16} aria-hidden="true" />
              </button>
            )}
          </div>
          {groups.map((group) => {
            const items = matchingFeatures.filter(
              ({ feature }) => featureGroup(feature.id) === group.id,
            );
            if (!items.length) return null;

            return (
              <section
                key={group.id}
                className="catalog-group"
                aria-labelledby={`${headingId}-${group.id}`}
              >
                <h3 id={`${headingId}-${group.id}`} className="catalog-group-heading">
                  {group.label}
                </h3>
                <div className="catalog-items">
                  {items.map((entry) => renderFeature(entry, true))}
                </div>
              </section>
            );
          })}
          {showBatchTool && (
            <section className="catalog-group" aria-labelledby={`${headingId}-batch`}>
              <h3 id={`${headingId}-batch`} className="catalog-group-heading">
                批量文件
              </h3>
              <div className="catalog-items">
                <button
                  type="button"
                  className="catalog-item"
                  disabled={busy}
                  onClick={onOpenBatchTool}
                >
                  <FileSpreadsheet size={16} aria-hidden="true" />
                  <span className="catalog-item-copy">
                    <span className="feature-label">批量合并与数据检查</span>
                    <span className="catalog-item-description">
                      导入 CSV、TSV 或 XLSX，合并、查重漏填、对账、清洗、汇总和拆分
                    </span>
                  </span>
                </button>
              </div>
            </section>
          )}
          {!matchingFeatures.length && !showBatchTool && (
            <p className="catalog-empty" role="status">
              {features.length
                ? '没有匹配的功能，试试其他关键词，或清空搜索。'
                : '当前没有可用功能。'}
            </p>
          )}
        </div>
      </details>
    </>
  );
}
