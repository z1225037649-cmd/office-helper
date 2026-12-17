import type { FeatureDefinition } from '../../core/contracts';
import {
  cleanAmountCells,
  cleanDateCells,
  formulaFromInput,
  requireSheetWrite,
  validateSheetFinancePlan,
} from './model';

export const writeFormula: FeatureDefinition = {
  id: 'sheet.writeFormula',
  title: '生成公式并写入当前格',
  description: '通过向导或完整短句生成计算、查找和条件求和公式，预览后写入一个结果格。',
  icon: 'sum',
  kinds: ['sheet'],
  requires: ['selection.read', 'sheet.writeFormula', 'history.undo'],
  phrases: ['生成公式', '写入公式', '公式向导'],
  form: 'formula',
  readOptions: { includeSheetWriteState: true },
  prepare(selection, parameters) {
    requireSheetWrite(selection);
    const input = parameters?.formula;
    const formula = formulaFromInput(input!);
    const plan = { type: 'sheet.writeFormula' as const, input: input!, formula };
    validateSheetFinancePlan(plan, selection);
    return {
      summary: `将公式 ${formula} 写入 ${selection.targetLabel}。原值和原公式会被替换，可在本次会话撤回。`,
      plan,
      confirmLabel: '确认写入当前格',
      previewDetails: [
        {
          id: 'formula-target',
          label: `当前结果格：${selection.targetLabel}`.slice(0, 160),
          description:
            `原内容：${selection.sheetWrite!.formulas[0]![0] || String(selection.values![0]![0] ?? '空白')}`.slice(
              0,
              500,
            ),
        },
        { id: 'formula-result', label: '将写入的公式', description: formula.slice(0, 500) },
      ],
    };
  },
};

export const cleanValues: FeatureDefinition = {
  id: 'sheet.cleanValues',
  title: '清洗选区金额',
  description: '去空格、人民币符号和千位分隔，将金额转为数值、显示两位小数并调整列宽。',
  icon: 'inspect',
  kinds: ['sheet'],
  requires: ['selection.read', 'sheet.cleanValues', 'history.undo'],
  phrases: ['清洗选区金额', '清洗金额', '金额转数值'],
  form: 'amount-clean',
  readOptions: { includeSheetWriteState: true },
  prepare(selection, parameters) {
    const { columns } = requireSheetWrite(selection);
    const options = parameters?.cleanValues ?? {
      columns: Array.from({ length: columns }, (_, i) => i),
      hasHeader: false,
    };
    const { cells, kept } = cleanAmountCells(selection, options);
    const note = `保留 ${kept.formulas} 个公式、${kept.identifiers} 个编号、${kept.other} 个无法转换的值和 ${kept.blank} 个空白。`;
    return {
      summary: cells.length
        ? `将 ${cells.length} 格金额转为数值或统一数字格式，显示两位小数，并自适应选区涉及的列宽。${note}可撤回值、格式和列宽。`
        : `当前没有需要转换或调整格式的金额。${note}`,
      plan: cells.length
        ? { type: 'sheet.cleanValues', options, cells }
        : { type: 'report', message: `无需修改。${note}` },
      confirmLabel: cells.length ? '确认清洗金额' : '查看结果',
      previewDetails: [
        { id: 'amount-keep', label: '保留内容', description: note },
        ...cells.slice(0, 100).map(({ row, column, value }) => ({
          id: `amount-${row}-${column}`,
          label: `选区第 ${row + 1} 行 · 第 ${column + 1} 列`,
          description: `${String(selection.values![row]![column]).slice(0, 180)} → ${value.toFixed(2)}（数值）`,
        })),
        ...(cells.length > 100
          ? [
              {
                id: 'amount-more',
                label: '其余转换',
                description: `另有 ${cells.length - 100} 格按相同规则转换。`,
              },
            ]
          : []),
      ],
    };
  },
};

export const cleanDates: FeatureDefinition = {
  id: 'sheet.cleanDates',
  title: '清洗选区日期',
  description: '将 2026.12.17、20261217、年月日等文本日期统一为 YYYY-MM-DD 文本并调整列宽。',
  icon: 'inspect',
  kinds: ['sheet'],
  requires: ['selection.read', 'sheet.cleanDates', 'history.undo'],
  phrases: ['清洗选区日期', '清洗日期', '统一日期格式'],
  form: 'date-clean',
  readOptions: { includeSheetWriteState: true },
  prepare(selection, parameters) {
    const { columns } = requireSheetWrite(selection);
    const options = parameters?.cleanDates ?? {
      columns: Array.from({ length: columns }, (_, i) => i),
      hasHeader: false,
    };
    const { cells, kept } = cleanDateCells(selection, options);
    const note = `保留 ${kept.formulas} 个公式、${kept.other} 个数字或无法识别的值和 ${kept.blank} 个空白。`;
    return {
      summary: cells.length
        ? `将 ${cells.length} 格日期统一为 YYYY-MM-DD 文本格式，并自适应选区涉及的列宽。${note}可撤回值、格式和列宽。`
        : `当前没有需要统一的文本日期。${note}`,
      plan: cells.length
        ? { type: 'sheet.cleanDates', options, cells }
        : { type: 'report', message: `无需修改。${note}` },
      confirmLabel: cells.length ? '确认清洗日期' : '查看结果',
      previewDetails: [
        { id: 'date-keep', label: '保留内容', description: note },
        ...cells.slice(0, 100).map(({ row, column, value }) => ({
          id: `date-${row}-${column}`,
          label: `选区第 ${row + 1} 行 · 第 ${column + 1} 列`,
          description: `${String(selection.values![row]![column]).slice(0, 180)} → ${value}（文本）`,
        })),
        ...(cells.length > 100
          ? [
              {
                id: 'date-more',
                label: '其余转换',
                description: `另有 ${cells.length - 100} 格按相同规则统一为日期文本。`,
              },
            ]
          : []),
      ],
    };
  },
};
