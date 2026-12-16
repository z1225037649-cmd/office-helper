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
} from '../core/contracts';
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
  const columnCount = Math.max(0, ...(selection.values ?? []).map((row) => row.length));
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
      <p className="form-target">
        {selection.documentName} · {selection.targetLabel}
      </p>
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
