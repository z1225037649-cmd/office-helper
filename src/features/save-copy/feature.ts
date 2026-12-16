import type {
  ExtendedActionPlan,
  FeatureDefinition,
  FeatureParameters,
  SelectionSnapshot,
} from '../../core/contracts';
import { HelperError } from '../../core/errors';
import { validateExtendedPlan } from '../../core/extended-actions';

function prepareSave(
  type: 'document.saveCopy' | 'document.exportPdf',
  selection: SelectionSnapshot,
  parameters?: FeatureParameters,
) {
  if (selection.kind !== 'text' && selection.kind !== 'sheet')
    throw new HelperError('UNAVAILABLE', '请先打开文字文档或表格工作簿。');
  if (typeof parameters?.fileName !== 'string' || !parameters.fileName.trim()) {
    throw new HelperError(
      'INVALID_PLAN',
      type === 'document.exportPdf'
        ? '请先填写以 .pdf 结尾的目标文件名，再确认导出。'
        : '请先填写新的文件名，再确认另存副本。',
    );
  }
  const plan: ExtendedActionPlan = {
    type,
    fileName: parameters.fileName,
    ...(parameters.folder !== undefined ? { folder: parameters.folder } : {}),
    ...(type === 'document.exportPdf' && parameters.exportScope !== undefined
      ? { scope: parameters.exportScope }
      : {}),
    ...(type === 'document.exportPdf' && parameters.pdfExportMode !== undefined
      ? { mode: parameters.pdfExportMode }
      : {}),
  };
  validateExtendedPlan(plan);
  const exportScope = parameters.exportScope ?? 'document';
  const printCopy = type === 'document.exportPdf' && parameters.pdfExportMode === 'printCopy';
  if (printCopy && (selection.kind !== 'sheet' || !/\.xlsx$/iu.test(selection.documentName)))
    throw new HelperError('INVALID_PLAN', '独立打印副本首版仅支持 WPS 表格中的普通 .xlsx 工作簿。');
  if (type === 'document.saveCopy' && exportScope !== 'document')
    throw new HelperError('INVALID_PLAN', '副本保留整份原稿；需要部分内容时请选择导出 PDF。');
  if (exportScope === 'activeSheet' && selection.kind !== 'sheet')
    throw new HelperError('INVALID_PLAN', '当前工作表范围仅适用于表格。');
  if (
    exportScope === 'selection' &&
    (selection.kind === 'text' ? !selection.text?.trim() : !selection.values?.length)
  )
    throw new HelperError('EMPTY_SELECTION', '请先选中需要导出的文字或单元格，再重新预览。');
  const originalName = selection.documentName.split(/[\\/]/u).at(-1) ?? '';
  if (parameters.fileName.toLowerCase() === originalName.toLowerCase())
    throw new HelperError('INVALID_PLAN', '请填写不同于原稿的新文件名，避免同名覆盖原稿。');
  if (type === 'document.saveCopy') {
    const dot = originalName.lastIndexOf('.');
    const extension =
      dot > 0 && dot < originalName.length - 1
        ? originalName.slice(dot)
        : selection.kind === 'sheet'
          ? '.xlsx'
          : '.docx';
    const targetDot = parameters.fileName.lastIndexOf('.');
    if (
      targetDot <= 0 ||
      parameters.fileName.slice(targetDot).toLowerCase() !== extension.toLowerCase()
    )
      throw new HelperError(
        'INVALID_PLAN',
        `副本文件名必须保留原稿后缀 ${extension}，避免格式伪装或丢失宏等内容。请使用新的文件名。`,
      );
  }
  const pdf = type === 'document.exportPdf';
  const scope =
    exportScope === 'selection'
      ? `仅当前选区「${selection.targetLabel}」`
      : exportScope === 'activeSheet'
        ? '仅当前工作表（忽略原打印区域）'
        : selection.kind === 'sheet'
          ? `整个工作簿（所有工作表）${pdf ? '，忽略原打印区域' : ''}`
          : '整份文档';
  const destination = parameters.folder?.trim()
    ? `目标文件夹：${parameters.folder}`
    : '目标文件夹：在原生保存对话框中选择或确认';
  if (printCopy)
    return {
      summary: `将通过独立打印副本导出 PDF「${parameters.fileName}」。导出整个工作簿，忽略原打印区域。原稿须已保存，全部工作表须为可见、未保护的普通表。${destination}。取消位置窗口时不创建文件。同目录会保留两份新建的 .xlsx 文件。工作副本保留原排版。助手仅在工作副本中对可见文本换行，按使用范围适配可见行的行高，再另存为打印副本。保留列宽，不写入单元格内容、公式或隐藏行。助手会只读复开打印副本，核对换行和行高后导出 PDF。每次均以不保存方式关闭副本并返回原窗口。中途停止时可能已有文件。请逐页核对 PDF 的分页和文字完整性。`,
      plan,
      confirmLabel: '确认创建打印副本并导出',
    };
  return {
    summary: `将${pdf ? '导出 PDF' : '另存副本'}「${parameters.fileName}」。范围为${scope}${exportScope === 'document' ? '，不以当前选区为范围' : ''}。${destination}。请保留原件，遇到重名时换一个全新文件名。${pdf ? `逐页核对${selection.kind === 'sheet' ? '首末行列和长文字是否完整' : '内容和排版'}。宿主无法可靠导出所选范围时提供对应原生步骤。` : ''}本次为操作预览，完成结果以宿主返回为准。取消对话框不代表${pdf ? '导出' : '另存'}成功。`,
    plan,
    confirmLabel: pdf ? '确认导出' : '确认另存',
  };
}

export const saveCopy: FeatureDefinition = {
  id: 'document.saveCopy',
  title: '另存副本',
  description: '为整份文档或整个工作簿创建副本，保留原件',
  icon: 'inspect',
  kinds: ['text', 'sheet'],
  requires: ['selection.read', 'document.saveCopy'],
  form: 'save',
  phrases: ['另存副本', '另存一份', '保存副本', '另存为'],
  prepare: (selection, parameters) => prepareSave('document.saveCopy', selection, parameters),
};

export const exportPdf: FeatureDefinition = {
  id: 'document.exportPdf',
  title: '导出 PDF',
  description: '选择整份原稿、当前选区或当前工作表导出为 PDF',
  icon: 'inspect',
  kinds: ['text', 'sheet'],
  requires: ['selection.read', 'document.exportPdf'],
  form: 'save',
  phrases: [
    '导出PDF',
    '导出 PDF',
    '保存PDF',
    '保存 PDF',
    '保存成PDF',
    '保存成 PDF',
    '转成PDF',
    '转成 PDF',
  ],
  prepare: (selection, parameters) => prepareSave('document.exportPdf', selection, parameters),
};
