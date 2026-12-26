import { useEffect, useRef, useState } from 'react';
import { Trash2 } from 'lucide-react';
import type {
  BidAssociationStatus,
  BidEvidenceMaterial,
  BidRequirementAssociation,
  DuplicateOptions,
  ExportScope,
  FeatureDefinition,
  FeatureParameters,
  HostId,
  NoticeFields,
  PdfExportMode,
  SelectionSnapshot,
  SheetCleanOptions,
  SheetFormulaInput,
} from '../core/contracts';
import { selectionTarget } from '../core/selection';
import { bidRequirementId, initializeBidAssociations } from '../features/bid-checklist/association';
import { analyzeBidParagraphs, bidChecklistDisplayLimit } from '../features/bid-checklist/scope';
import { evidenceTextExcerpt, readBidEvidenceFile } from '../features/bid-checklist/materials';
import {
  bidMaterialLabel,
  numberDuplicateBidMaterials,
} from '../features/bid-checklist/material-names';
import type { BidBoundaryBusinessPayload, BidBoundaryToken } from '../dev/bid-boundary';

export interface FeatureFormContext {
  feature: FeatureDefinition;
  selection: SelectionSnapshot;
  bidBoundaryToken?: BidBoundaryToken;
}

export type BidFormDiagnostic = Pick<BidBoundaryBusinessPayload, 'parameters' | 'checkpoint'> & {
  stage: 'form-state' | 'form-cancel';
};

const bidCategoryLabels = {
  qualification: '资格与资质',
  technical: '技术要求',
  commercial: '商务与报价',
  submission: '文件提交',
  deadline: '时间节点',
  other: '其他要求',
} as const;

function defaultFormula(mode: SheetFormulaInput['mode']): SheetFormulaInput {
  switch (mode) {
    case 'aggregate':
      return { mode, operation: 'SUM', range: '' };
    case 'lookup':
      return { mode, key: '', searchRange: '', returnRange: '' };
    case 'sumifs':
      return { mode, sumRange: '', conditions: [{ range: '', condition: '' }] };
    case 'countifs':
      return { mode, conditions: [{ range: '', condition: '' }] };
    case 'duplicate':
      return { mode, range: '', key: '' };
    case 'phrase':
      return { mode, request: '' };
  }
}

export function FeatureForms({
  context,
  busy,
  initialParameters,
  hostId,
  onSubmit,
  onCancel,
  onBidDiagnostic,
}: {
  context: FeatureFormContext;
  busy: boolean;
  initialParameters?: FeatureParameters;
  hostId?: HostId;
  onSubmit: (parameters: FeatureParameters) => void;
  onCancel: () => void;
  onBidDiagnostic?: (event: BidFormDiagnostic) => void;
}) {
  const { feature, selection } = context;
  const columnCount = Math.max(0, ...(selection.values ?? []).map((row) => row.length));
  const [formulaInput, setFormulaInput] = useState<SheetFormulaInput>(
    () => initialParameters?.formula ?? defaultFormula('aggregate'),
  );
  const [cleanOptions, setCleanOptions] = useState<SheetCleanOptions>(
    () =>
      initialParameters?.cleanValues ??
      initialParameters?.cleanDates ?? {
        columns: Array.from({ length: columnCount }, (_, index) => index),
        hasHeader: false,
      },
  );
  const [duplicates, setDuplicates] = useState<DuplicateOptions>(
    initialParameters?.duplicates ?? {
      keyColumns: [],
      requiredColumns: [],
      trimWhitespace: true,
      ignoreCase: false,
      hasHeader: false,
    },
  );
  const [notice, setNotice] = useState<NoticeFields>(
    initialParameters?.notice ?? { title: '', time: '', location: '', body: '', contact: '' },
  );
  const [residualTerms, setResidualTerms] = useState(initialParameters?.residualTerms ?? '');
  const baseName = selection.documentName.replace(/\.[^.]+$/, '');
  const extension =
    feature.id === 'document.exportPdf'
      ? '.pdf'
      : (selection.documentName.match(/\.[a-z0-9]{2,5}$/iu)?.[0] ??
        (selection.kind === 'sheet' ? '.xlsx' : '.docx'));
  const [fileName, setFileName] = useState(
    initialParameters?.fileName ?? `${baseName}_副本${extension}`,
  );
  const [folder, setFolder] = useState(initialParameters?.folder ?? '');
  const [exportScope, setExportScope] = useState<ExportScope>(
    initialParameters?.exportScope ?? 'document',
  );
  const printCopyAvailable =
    hostId === 'wps' && selection.kind === 'sheet' && /\.xlsx$/iu.test(selection.documentName);
  const [pdfExportMode, setPdfExportMode] = useState<PdfExportMode>(
    printCopyAvailable ? (initialParameters?.pdfExportMode ?? 'direct') : 'direct',
  );
  const { entries: allBidEntries, scopeDescription: bidScopeDescription } = analyzeBidParagraphs(
    feature.form === 'bid-associations' ? (selection.documentTextParagraphs ?? []) : [],
  );
  const bidEntries = allBidEntries.slice(0, bidChecklistDisplayLimit);
  const [bidMaterials, setBidMaterials] = useState(() =>
    numberDuplicateBidMaterials(initialParameters?.bidMaterials ?? []),
  );
  const [bidAssociations, setBidAssociations] = useState<BidRequirementAssociation[]>(() =>
    initializeBidAssociations(bidEntries, initialParameters?.bidAssociations),
  );
  const [bidMaterialError, setBidMaterialError] = useState('');
  const [bidMaterialLoading, setBidMaterialLoading] = useState(false);
  const [bidImportCommit, setBidImportCommit] = useState(0);
  const bidDiagnosticRef = useRef(onBidDiagnostic);
  bidDiagnosticRef.current = onBidDiagnostic;
  useEffect(() => {
    if (!import.meta.env.DEV || feature.form !== 'bid-associations') return;
    try {
      bidDiagnosticRef.current?.({
        stage: 'form-state',
        checkpoint: bidImportCommit === 0 ? 'mounted' : 'materials-imported',
        parameters: structuredClone({ bidMaterials, bidAssociations }),
      });
    } catch {
      // Optional diagnostics cannot change form behavior.
    }
    // Capture the committed state at these checkpoints, rather than on every edit.
  }, [bidImportCommit]);
  const noticeLabels: { key: keyof NoticeFields; label: string; max: number }[] = [
    { key: 'title', label: '通知标题', max: 120 },
    { key: 'time', label: '时间', max: 200 },
    { key: 'location', label: '地点', max: 300 },
    { key: 'body', label: '正文', max: 12000 },
    { key: 'contact', label: '联系人及联系方式', max: 300 },
  ];

  function toggleColumn(key: 'keyColumns' | 'requiredColumns', column: number) {
    setDuplicates((value) => ({
      ...value,
      [key]: value[key].includes(column)
        ? value[key].filter((item) => item !== column)
        : [...value[key], column].sort((a, b) => a - b),
    }));
  }

  function updateBidAssociation(requirementId: string, patch: Partial<BidRequirementAssociation>) {
    setBidAssociations((current) => {
      const exists = current.some((association) => association.requirementId === requirementId);
      if (!exists)
        return [
          ...current,
          {
            requirementId,
            status: 'manual-review',
            responseText: '',
            materialIds: [],
            note: '尚未完成逐条核对',
            ...patch,
          },
        ];
      return current.map((association) =>
        association.requirementId === requirementId ? { ...association, ...patch } : association,
      );
    });
  }

  async function addBidMaterials(files: FileList | null) {
    if (!files?.length) return;
    setBidMaterialLoading(true);
    setBidMaterialError('');
    try {
      if (bidMaterials.length + files.length > 10) throw new TypeError('一次最多关联 10 份材料。');
      const parsed: BidEvidenceMaterial[] = [];
      for (const file of Array.from(files)) {
        const content = await readBidEvidenceFile(file);
        parsed.push({ id: crypto.randomUUID(), ...content });
      }
      setBidMaterials((current) => numberDuplicateBidMaterials([...current, ...parsed]));
      if (import.meta.env.DEV) setBidImportCommit((current) => current + 1);
    } catch (error) {
      setBidMaterialError(error instanceof Error ? error.message : '材料读取失败，请检查文件。');
    } finally {
      setBidMaterialLoading(false);
    }
  }

  return (
    <form
      className="feature-form"
      aria-label={`${feature.title}设置`}
      onSubmit={(event) => {
        event.preventDefault();
        if (busy || (feature.form === 'bid-associations' && bidMaterialLoading)) return;
        if (feature.form === 'formula') {
          onSubmit({ formula: formulaInput });
          return;
        }
        if (feature.form === 'amount-clean') {
          onSubmit({ cleanValues: cleanOptions });
          return;
        }
        if (feature.form === 'date-clean') {
          onSubmit({ cleanDates: cleanOptions });
          return;
        }
        if (feature.form === 'residuals') {
          onSubmit({ residualTerms });
          return;
        }
        onSubmit(
          feature.form === 'duplicates'
            ? { duplicates }
            : feature.form === 'notice'
              ? { notice }
              : feature.form === 'bid-associations'
                ? { bidAssociations, bidMaterials }
                : {
                    fileName,
                    ...(folder.trim() ? { folder: folder.trim() } : {}),
                    ...(feature.id === 'document.exportPdf'
                      ? {
                          exportScope: pdfExportMode === 'printCopy' ? 'document' : exportScope,
                          ...(pdfExportMode === 'printCopy' ? { pdfExportMode } : {}),
                        }
                      : {}),
                  },
        );
      }}
    >
      <h2>{feature.title}</h2>
      <p className="form-target">{selectionTarget(selection)}</p>
      {feature.form === 'formula' && (
        <>
          <p>先在 WPS 表格中单选一个结果格。预览公式后确认写入，可撤回原值、原公式及数字格式。</p>
          <fieldset disabled={busy}>
            <legend>公式向导</legend>
            <label className="form-field">
              计算方式
              <select
                value={formulaInput.mode}
                onChange={(event) =>
                  setFormulaInput(
                    defaultFormula(event.currentTarget.value as SheetFormulaInput['mode']),
                  )
                }
              >
                <option value="aggregate">求和、平均值与计数</option>
                <option value="lookup">精确查找（INDEX + MATCH）</option>
                <option value="sumifs">按条件求和（SUMIF / SUMIFS）</option>
                <option value="countifs">按条件计数（COUNTIF / COUNTIFS）</option>
                <option value="duplicate">查重计数（大于 1 即重复）</option>
                <option value="phrase">完整短句</option>
              </select>
            </label>
            {formulaInput.mode === 'aggregate' && (
              <>
                <label className="form-field">
                  汇总方法
                  <select
                    value={formulaInput.operation}
                    onChange={(event) =>
                      setFormulaInput({
                        ...formulaInput,
                        operation: event.currentTarget.value as typeof formulaInput.operation,
                      })
                    }
                  >
                    <option value="SUM">求和</option>
                    <option value="AVERAGE">平均值</option>
                    <option value="COUNT">数字计数</option>
                    <option value="MAX">最大值</option>
                    <option value="MIN">最小值</option>
                  </select>
                </label>
                <label className="form-field">
                  计算范围
                  <input
                    required
                    maxLength={100}
                    placeholder="B2:B20"
                    value={formulaInput.range}
                    onChange={(event) =>
                      setFormulaInput({ ...formulaInput, range: event.currentTarget.value })
                    }
                  />
                </label>
              </>
            )}
            {formulaInput.mode === 'lookup' && (
              <>
                <label className="form-field">
                  查找值所在单元格
                  <input
                    required
                    maxLength={100}
                    placeholder="A2"
                    value={formulaInput.key}
                    onChange={(event) =>
                      setFormulaInput({ ...formulaInput, key: event.currentTarget.value })
                    }
                  />
                </label>
                <label className="form-field">
                  查找范围（单列）
                  <input
                    required
                    maxLength={100}
                    placeholder="名单!A2:A100"
                    value={formulaInput.searchRange}
                    onChange={(event) =>
                      setFormulaInput({ ...formulaInput, searchRange: event.currentTarget.value })
                    }
                  />
                </label>
                <label className="form-field">
                  返回范围（相同行数的单列）
                  <input
                    required
                    maxLength={100}
                    placeholder="名单!C2:C100"
                    value={formulaInput.returnRange}
                    onChange={(event) =>
                      setFormulaInput({ ...formulaInput, returnRange: event.currentTarget.value })
                    }
                  />
                </label>
              </>
            )}
            {(formulaInput.mode === 'sumifs' || formulaInput.mode === 'countifs') && (
              <>
                {formulaInput.mode === 'sumifs' && (
                  <label className="form-field">
                    求和范围
                    <input
                      required
                      maxLength={100}
                      placeholder="D2:D20"
                      value={formulaInput.sumRange}
                      onChange={(event) =>
                        setFormulaInput({ ...formulaInput, sumRange: event.currentTarget.value })
                      }
                    />
                  </label>
                )}
                <p className="form-note">
                  条件之间同时满足。例：大于 80、等于 &quot;已付&quot;、等于 A2、非空。最多 5
                  个条件，范围的行列数须相同。
                </p>
                {formulaInput.conditions.map((condition, index) => (
                  <div className="column-option" key={index}>
                    <label className="form-field">
                      {'条件 ' + (index + 1) + ' 范围'}
                      <input
                        required
                        maxLength={100}
                        placeholder="B2:B20"
                        value={condition.range}
                        onChange={(event) =>
                          setFormulaInput({
                            ...formulaInput,
                            conditions: formulaInput.conditions.map((item, itemIndex) =>
                              itemIndex === index
                                ? { ...item, range: event.currentTarget.value }
                                : item,
                            ),
                          })
                        }
                      />
                    </label>
                    <label className="form-field">
                      {'条件 ' + (index + 1) + ' 判断'}
                      <input
                        required
                        maxLength={200}
                        placeholder={'等于 "已付"'}
                        value={condition.condition}
                        onChange={(event) =>
                          setFormulaInput({
                            ...formulaInput,
                            conditions: formulaInput.conditions.map((item, itemIndex) =>
                              itemIndex === index
                                ? { ...item, condition: event.currentTarget.value }
                                : item,
                            ),
                          })
                        }
                      />
                    </label>
                    {formulaInput.conditions.length > 1 && (
                      <button
                        type="button"
                        aria-label={'移除条件 ' + (index + 1)}
                        onClick={() =>
                          setFormulaInput({
                            ...formulaInput,
                            conditions: formulaInput.conditions.filter(
                              (_, itemIndex) => itemIndex !== index,
                            ),
                          })
                        }
                      >
                        移除条件
                      </button>
                    )}
                  </div>
                ))}
                <button
                  type="button"
                  disabled={formulaInput.conditions.length >= 5}
                  onClick={() =>
                    setFormulaInput({
                      ...formulaInput,
                      conditions: [...formulaInput.conditions, { range: '', condition: '' }],
                    })
                  }
                >
                  增加条件
                </button>
              </>
            )}
            {formulaInput.mode === 'duplicate' && (
              <>
                <label className="form-field">
                  待核对单元格
                  <input
                    required
                    maxLength={100}
                    placeholder="A2"
                    value={formulaInput.key}
                    onChange={(event) =>
                      setFormulaInput({ ...formulaInput, key: event.currentTarget.value })
                    }
                  />
                </label>
                <label className="form-field">
                  查重范围（单列）
                  <input
                    required
                    maxLength={100}
                    placeholder="$A$2:$A$100"
                    value={formulaInput.range}
                    onChange={(event) =>
                      setFormulaInput({ ...formulaInput, range: event.currentTarget.value })
                    }
                  />
                </label>
                <p className="form-note">
                  返回该值出现的次数；范围包含待核对格时，大于 1 表示重复。文本中带有 *、?
                  的值需人工核对通配符含义。
                </p>
              </>
            )}
            {formulaInput.mode === 'phrase' && (
              <label className="form-field">
                一个完整计算要求
                <textarea
                  required
                  rows={4}
                  maxLength={512}
                  placeholder={
                    '求和 B2:B20\n查找 A2 在 名单!A2:A100 返回 名单!C2:C100\n条件求和 B2:B20 大于 80 且 C2:C20 等于 "已付" 求和 D2:D20'
                  }
                  value={formulaInput.request}
                  onChange={(event) =>
                    setFormulaInput({ ...formulaInput, request: event.currentTarget.value })
                  }
                />
                <span className="form-note">
                  每次填写一个要求。仅支持本机内置的计算规则；结果先预览。
                </span>
              </label>
            )}
          </fieldset>
        </>
      )}
      {(feature.form === 'amount-clean' || feature.form === 'date-clean') && (
        <>
          <p>
            {feature.form === 'date-clean'
              ? '选择日期列，把 2026.12.17、20261217、年月日等文本日期统一为 YYYY-MM-DD 文本，并自适应选区涉及的整列宽度。可撤回原值、数字格式和列宽。'
              : '选择金额列，把含空格、人民币符号或千位逗号的文本金额转成数值，显示为 #,##0.00，并自适应当前选区涉及的整列宽度。可撤回原值、数字格式和列宽。'}
          </p>
          <p className="form-note">
            {feature.form === 'date-clean'
              ? '保留公式、数字、布尔值、空白和无法识别的日期文本。'
              : '保留公式、日期、布尔值、空白和无法识别的金额；前导零编号与 16 位以上的文本编号按原样保留。'}
          </p>
          <fieldset disabled={busy}>
            <legend>{feature.form === 'date-clean' ? '清洗哪些日期列' : '清洗哪些金额列'}</legend>
            {Array.from({ length: columnCount }, (_, column) => (
              <label className="check-option" key={column}>
                <input
                  type="checkbox"
                  aria-label={
                    '选区第 ' +
                    (column + 1) +
                    (feature.form === 'date-clean' ? ' 列为日期' : ' 列为金额')
                  }
                  checked={cleanOptions.columns.includes(column)}
                  onChange={() =>
                    setCleanOptions({
                      ...cleanOptions,
                      columns: cleanOptions.columns.includes(column)
                        ? cleanOptions.columns.filter((item) => item !== column)
                        : [...cleanOptions.columns, column].sort((a, b) => a - b),
                    })
                  }
                />
                {'选区第 ' +
                  (column + 1) +
                  ' 列 · ' +
                  String(selection.values?.[0]?.[column] ?? '空白').slice(0, 30)}
              </label>
            ))}
            <label className="check-option">
              <input
                type="checkbox"
                checked={cleanOptions.hasHeader}
                onChange={(event) =>
                  setCleanOptions({ ...cleanOptions, hasHeader: event.currentTarget.checked })
                }
              />
              第一行是表头，保留内容与格式
            </label>
          </fieldset>
        </>
      )}
      {feature.form === 'duplicates' && (
        <>
          <p>请明确选择判重列或必填列。只列出疑似问题，供你核对。</p>
          <fieldset disabled={busy}>
            <legend>检查哪些列</legend>
            <div className="column-options">
              {Array.from({ length: columnCount }, (_, column) => (
                <div className="column-option" key={column}>
                  <span title={String(selection.values?.[0]?.[column] ?? '')}>
                    选区第 {column + 1} 列 ·{' '}
                    {String(selection.values?.[0]?.[column] ?? '空白').slice(0, 30)}
                  </span>
                  <label>
                    <input
                      type="checkbox"
                      aria-label={`选区第 ${column + 1} 列用于判重`}
                      checked={duplicates.keyColumns.includes(column)}
                      onChange={() => toggleColumn('keyColumns', column)}
                    />
                    判重
                  </label>
                  <label>
                    <input
                      type="checkbox"
                      aria-label={`选区第 ${column + 1} 列为必填`}
                      checked={duplicates.requiredColumns.includes(column)}
                      onChange={() => toggleColumn('requiredColumns', column)}
                    />
                    必填
                  </label>
                </div>
              ))}
            </div>
            <label className="check-option">
              <input
                type="checkbox"
                checked={duplicates.hasHeader}
                onChange={(event) =>
                  setDuplicates({ ...duplicates, hasHeader: event.target.checked })
                }
              />
              第一行是表头，跳过检查
            </label>
            <label className="check-option">
              <input
                type="checkbox"
                checked={duplicates.trimWhitespace}
                onChange={(event) =>
                  setDuplicates({ ...duplicates, trimWhitespace: event.target.checked })
                }
              />
              忽略文字首尾空格
            </label>
            <label className="check-option">
              <input
                type="checkbox"
                checked={duplicates.ignoreCase}
                onChange={(event) =>
                  setDuplicates({ ...duplicates, ignoreCase: event.target.checked })
                }
              />
              文字判重忽略大小写
            </label>
          </fieldset>
        </>
      )}
      {feature.form === 'bid-associations' && (
        <>
          <p>
            从当前正文提取候选要求。导入响应／证明材料后，逐条填写响应摘录、关联来源及核对状态；系统不会自动认定满足要求。
          </p>
          <p className="form-note">{bidScopeDescription}</p>
          <label className="form-field">
            响应和证明材料（DOCX／TXT）
            <input
              type="file"
              accept=".docx,.txt,application/vnd.openxmlformats-officedocument.wordprocessingml.document,text/plain"
              multiple
              disabled={busy || bidMaterialLoading || bidMaterials.length >= 10}
              onChange={(event) => {
                void addBidMaterials(event.currentTarget.files);
                event.currentTarget.value = '';
              }}
            />
            <span className="form-note">
              读取 TXT 和 DOCX 正文（含表格文字）。每份最多 10 MB、200,000 字符，最多 10
              份。跳过修订中已删除和移走的旧文字。页眉、页脚、批注、图形、文本框、附件和 PDF
              扫描件不在读取范围内。
            </span>
          </label>
          {bidMaterialLoading && <p role="status">正在读取材料…</p>}
          {bidMaterialError && (
            <p className="sheet-batch-error" role="alert">
              {bidMaterialError}
            </p>
          )}
          {!!bidMaterials.length && (
            <ul className="bid-material-list" aria-label="已导入材料">
              {bidMaterials.map((material) => (
                <li key={material.id}>
                  <details>
                    <summary>{bidMaterialLabel(material)}</summary>
                    <label className="form-field">
                      已读取的材料正文（完整 {material.text.length} 个 UTF-16 字符）
                      <textarea
                        readOnly
                        rows={6}
                        aria-label={`${bidMaterialLabel(material)}完整正文`}
                        value={material.text}
                      />
                    </label>
                  </details>
                  <button
                    type="button"
                    className="icon-button"
                    aria-label={`移除 ${bidMaterialLabel(material)}`}
                    disabled={busy || bidMaterialLoading}
                    onClick={() => {
                      setBidMaterials((current) => current.filter(({ id }) => id !== material.id));
                      setBidAssociations((current) =>
                        current.map((association) => ({
                          ...association,
                          materialIds: association.materialIds.filter((id) => id !== material.id),
                        })),
                      );
                    }}
                  >
                    <Trash2 size={16} />
                  </button>
                </li>
              ))}
            </ul>
          )}
          {allBidEntries.length > bidEntries.length && (
            <p role="status">
              共识别 {allBidEntries.length} 条候选，本次最多关联前 {bidChecklistDisplayLimit}{' '}
              条；请拆分文件后继续检查其余条目。
            </p>
          )}
          {!bidEntries.length ? (
            <p role="status">当前正文没有识别到候选要求。</p>
          ) : (
            <div className="bid-association-list">
              {bidEntries.map((entry, index) => {
                const id = bidRequirementId(entry);
                const association = bidAssociations.find(
                  (candidate) => candidate.requirementId === id,
                ) ?? {
                  requirementId: id,
                  status: 'manual-review' as const,
                  responseText: '',
                  materialIds: [],
                  note: '尚未完成逐条核对',
                };
                return (
                  <details className="bid-association-item" key={id} open={index < 3}>
                    <summary>
                      <strong>
                        第 {entry.paragraphIndex + 1} 段{entry.inTable ? '（表格内）' : ''} ·{' '}
                        {bidCategoryLabels[entry.candidate.category]}
                      </strong>
                      <span>{evidenceTextExcerpt(entry.candidate.originalExcerpt, 140)}</span>
                    </summary>
                    <label className="form-field">
                      要求原文（完整；段内 UTF-16 字符偏移 {entry.candidate.startOffset}–
                      {entry.candidate.endOffset}，起点含、终点不含）
                      <textarea
                        readOnly
                        rows={4}
                        aria-label={`第 ${entry.paragraphIndex + 1} 段要求完整原文`}
                        value={entry.candidate.originalExcerpt}
                      />
                    </label>
                    <label className="form-field">
                      核对状态
                      <select
                        disabled={busy}
                        value={association.status}
                        onChange={(event) =>
                          updateBidAssociation(id, {
                            status: event.currentTarget.value as BidAssociationStatus,
                          })
                        }
                      >
                        <option value="found">已找到</option>
                        <option value="missing">缺失</option>
                        <option value="manual-review">待人工核对</option>
                      </select>
                    </label>
                    <label className="form-field">
                      对应响应摘录
                      <textarea
                        disabled={busy}
                        value={association.responseText}
                        maxLength={4000}
                        rows={3}
                        required={association.status === 'found'}
                        onChange={(event) =>
                          updateBidAssociation(id, { responseText: event.currentTarget.value })
                        }
                      />
                    </label>
                    <fieldset className="bid-material-options" disabled={busy}>
                      <legend>关联证明材料</legend>
                      {!bidMaterials.length ? (
                        <p>尚未导入材料。无单独证明材料要求时，请在核对说明中写明原因。</p>
                      ) : (
                        bidMaterials.map((material) => (
                          <label key={material.id}>
                            <input
                              type="checkbox"
                              checked={association.materialIds.includes(material.id)}
                              onChange={(event) =>
                                updateBidAssociation(id, {
                                  materialIds: event.currentTarget.checked
                                    ? [...association.materialIds, material.id]
                                    : association.materialIds.filter(
                                        (materialId) => materialId !== material.id,
                                      ),
                                })
                              }
                            />
                            {bidMaterialLabel(material)}
                          </label>
                        ))
                      )}
                    </fieldset>
                    <label className="form-field">
                      核对说明
                      <textarea
                        disabled={busy}
                        value={association.note}
                        maxLength={1000}
                        rows={2}
                        required
                        onChange={(event) =>
                          updateBidAssociation(id, { note: event.currentTarget.value })
                        }
                      />
                    </label>
                  </details>
                );
              })}
            </div>
          )}
        </>
      )}
      {feature.form === 'notice' && (
        <>
          <p>使用固定通知模板，以下五项都需要填写。确认后创建新文档。</p>
          {noticeLabels.map(({ key, label, max }) => (
            <label className="form-field" key={key}>
              {label}
              {key === 'body' ? (
                <textarea
                  required
                  disabled={busy}
                  value={notice[key]}
                  maxLength={max}
                  rows={6}
                  onChange={(event) => setNotice({ ...notice, [key]: event.target.value })}
                />
              ) : (
                <input
                  required
                  disabled={busy}
                  value={notice[key]}
                  maxLength={max}
                  onChange={(event) => setNotice({ ...notice, [key]: event.target.value })}
                />
              )}
            </label>
          ))}
        </>
      )}
      {feature.form === 'residuals' && (
        <>
          <p>
            只读扫描正文与表格中的常见占位符（【填写】、XX公司、待补充、TODO、TBD）以及下方填写的旧项目残留词。
          </p>
          <label className="form-field">
            旧项目残留词（可选，每行一项，最多 30 项）
            <textarea
              disabled={busy}
              rows={4}
              maxLength={3200}
              placeholder={'例如：\n旧采购人名称\n2025年度某项目'}
              value={residualTerms}
              onChange={(event) => setResidualTerms(event.currentTarget.value)}
            />
            <span className="form-note">
              按字面文字精确匹配，每项 2 至 100 字。页眉、页脚、批注和扫描图片不在检查范围内。
            </span>
          </label>
        </>
      )}
      {feature.form === 'save' && (
        <>
          {feature.id === 'document.exportPdf' ? (
            <>
              {printCopyAvailable && (
                <label className="form-field">
                  PDF 导出方式
                  <select
                    disabled={busy}
                    value={pdfExportMode}
                    onChange={(event) => setPdfExportMode(event.target.value as PdfExportMode)}
                  >
                    <option value="direct">普通导出（当前排版）</option>
                    <option value="printCopy">独立打印副本（仅在副本中换行与适配行高）</option>
                  </select>
                </label>
              )}
              {pdfExportMode === 'printCopy' ? (
                <p className="form-note">
                  请先保存工作簿。全部工作表须为可见、未保护的普通表。PDF 同目录会保留两份 .xlsx
                  文件，分别是排版前的工作副本和调整后的打印副本。助手会只读复开打印副本，核对后导出整簿。
                </p>
              ) : (
                <label className="form-field">
                  导出范围
                  <select
                    disabled={busy}
                    value={exportScope}
                    onChange={(event) => setExportScope(event.target.value as ExportScope)}
                  >
                    <option value="document">
                      {selection.kind === 'sheet' ? '整个工作簿，含全部工作表' : '整篇文档'}
                    </option>
                    <option value="selection">仅当前选区</option>
                    {selection.kind === 'sheet' && (
                      <option value="activeSheet">仅当前工作表</option>
                    )}
                  </select>
                </label>
              )}
            </>
          ) : (
            <p>
              副本范围：{selection.kind === 'sheet' ? '整个工作簿，含全部工作表' : '整篇文档'}。
            </p>
          )}
          <p>使用新名称，保留原稿；重名时请更换名称。原生保存窗口仍需由你确认。</p>
          <label className="form-field">
            新文件名
            <input
              required
              disabled={busy}
              maxLength={180}
              value={fileName}
              onChange={(event) => setFileName(event.target.value)}
            />
          </label>
          <label className="form-field">
            目标文件夹（可选）
            <input
              disabled={busy}
              maxLength={1000}
              placeholder="不填则在保存窗口选择"
              value={folder}
              onChange={(event) => setFolder(event.target.value)}
            />
          </label>
          <p className="form-note">
            宿主不能直接选择文件夹或核验落盘时，会说明原生操作步骤或浏览器下载位置的核对方法。
          </p>
        </>
      )}
      <div className="preview-buttons">
        <button
          className="primary-button"
          type="submit"
          disabled={
            busy ||
            (feature.form === 'bid-associations' && bidMaterialLoading) ||
            (feature.form === 'duplicates' &&
              !duplicates.keyColumns.length &&
              !duplicates.requiredColumns.length)
          }
        >
          预览下一步
        </button>
        <button
          className="secondary-button"
          type="button"
          disabled={busy}
          onClick={() => {
            if (import.meta.env.DEV && feature.form === 'bid-associations') {
              try {
                bidDiagnosticRef.current?.({
                  stage: 'form-cancel',
                  parameters: structuredClone({ bidMaterials, bidAssociations }),
                });
              } catch {
                // Cancelling remains available even if observation fails.
              }
            }
            onCancel();
          }}
        >
          取消
        </button>
      </div>
    </form>
  );
}
