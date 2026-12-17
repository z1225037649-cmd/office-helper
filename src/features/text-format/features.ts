import type { FeatureDefinition, SelectionSnapshot, TextActionPlan } from '../../core/contracts';
import { HelperError, UnchangedFormatError } from '../../core/errors';
import { projectTextPlan, requireParagraphs, validateTextSelection } from '../../core/text-format';
import { normalizePunctuationAndWhitespace } from '../word-tools/text-cleaning';

const alignmentNames: Record<string, string> = {
  Left: '左对齐',
  Centered: '居中',
  Right: '右对齐',
  Justified: '两端对齐',
};

function prepareParagraph(selection: SelectionSnapshot, plan: TextActionPlan) {
  validateTextSelection(plan, selection);
  const before = requireParagraphs(selection);
  const after = projectTextPlan(selection, plan).paragraphs!;
  if (JSON.stringify(before) === JSON.stringify(after))
    throw new UnchangedFormatError('这些段落已经是要求的格式，这次不需要修改。');
  const changes = before.map((p, index) => {
    const next = after[index]!;
    const snippet = p.text.replace(/[\r\n]/g, '').slice(0, 24);
    const values =
      plan.type === 'paragraph.center'
        ? `${alignmentNames[p.alignment]} → 居中`
        : plan.type === 'paragraph.spacing'
          ? `${p.lineSpacing / 12} 倍 → ${next.lineSpacing / 12} 倍行距`
          : `首行缩进 ${Number(p.firstLineIndent.toFixed(2))} → ${Number(next.firstLineIndent.toFixed(2))} 磅`;
    return `第 ${index + 1} 段“${snippet}${p.text.length > 24 ? '…' : ''}”：${values}。`;
  });
  return {
    summary: `将处理选中文字所在的 ${before.length} 个完整段落（包括未选中的同段文字）。${changes.join('')}格式修改可能改变分页。`,
    plan,
  };
}

export const boldText: FeatureDefinition = {
  id: 'text.bold',
  title: '加粗文字',
  description: '加粗选中的文字，也可输入“取消加粗”',
  icon: 'text',
  kinds: ['text'],
  requires: ['selection.read', 'text.bold'],
  phrases: ['加粗', '粗体'],
  prepare(selection, parameters) {
    const plan: TextActionPlan = { type: 'text.bold', bold: parameters?.bold ?? true };
    validateTextSelection(plan, selection);
    if (selection.bold === plan.bold)
      throw new UnchangedFormatError('选中文字已经是要求的粗细，这次不需要修改。');
    return {
      summary: `只处理选中的文字：${selection.bold ? '加粗' : '常规'} → ${plan.bold ? '加粗' : '常规'}。文字内容保持不变，分页可能改变。`,
      plan,
    };
  },
};

export const centerParagraph: FeatureDefinition = {
  id: 'paragraph.center',
  title: '段落居中',
  description: '将选中文字所在的完整段落居中',
  icon: 'text',
  kinds: ['text'],
  requires: ['selection.read', 'paragraph.center'],
  phrases: ['段落居中', '文字居中', '居中对齐', '居中'],
  prepare: (selection) => prepareParagraph(selection, { type: 'paragraph.center' }),
};

export const spaceParagraph: FeatureDefinition = {
  id: 'paragraph.spacing',
  title: '设置行距',
  description: '输入具体倍数，例如“行距设为1.5倍”',
  icon: 'text',
  kinds: ['text'],
  requires: ['selection.read', 'paragraph.spacing'],
  phrases: ['行距'],
  inputPrompt: {
    prefix: '行距设为',
    message: '请在上方补上你想要的倍数，例如“行距设为1.5倍”（支持1–3倍）。',
  },
  prepare(selection, parameters) {
    if (parameters?.lineSpacingMultiple === undefined)
      throw new HelperError(
        'INVALID_PLAN',
        '请在上方输入具体行距，例如“行距设为1.5倍”（支持1–3倍）。',
      );
    return prepareParagraph(selection, {
      type: 'paragraph.spacing',
      multiple: parameters.lineSpacingMultiple,
    });
  },
};

export const indentParagraph: FeatureDefinition = {
  id: 'paragraph.indent',
  title: '设置首行缩进',
  description: '输入明确数值和单位，例如“首行缩进24磅”',
  icon: 'text',
  kinds: ['text'],
  requires: ['selection.read', 'paragraph.indent'],
  phrases: ['首行缩进', '缩进'],
  inputPrompt: {
    prefix: '首行缩进',
    message: '请在上方补上数值和单位，例如“首行缩进24磅”或“首行缩进1厘米”。',
  },
  prepare(selection, parameters) {
    if (parameters?.firstLineIndentPoints === undefined)
      throw new HelperError(
        'INVALID_PLAN',
        '请在上方输入明确的首行缩进，例如“首行缩进24磅”或“首行缩进1厘米”。',
      );
    return prepareParagraph(selection, {
      type: 'paragraph.indent',
      points: parameters.firstLineIndentPoints,
    });
  },
};

export const cleanPunctuation: FeatureDefinition = {
  id: 'text.cleanPunctuation',
  title: '清理标点与空格',
  description: '将选中纯文字中的中文半角标点和多余空格清理规范，保留小数点、网址与编号',
  icon: 'text',
  kinds: ['text'],
  requires: ['selection.read', 'text.cleanPunctuation'],
  phrases: ['清理标点', '清理空格', '标点空格清理', '规范标点'],
  prepare(selection) {
    if (selection.kind !== 'text' || !selection.text?.trim())
      throw new HelperError('EMPTY_SELECTION', '请先选中要清理标点和空格的文字。');
    const cleaned = normalizePunctuationAndWhitespace(selection.text).text;
    if (cleaned === selection.text) {
      // Run selection/format checks even when unchanged so unsupported selections report clearly.
      if (/[\r\n\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffc]/u.test(selection.text))
        throw new HelperError(
          'UNAVAILABLE',
          '当前只支持清理同一段内的纯文字，暂不支持跨段落、表格或含对象区域。',
        );
      return {
        summary: '选中文字的标点与空格已经很规范，无需修改。',
        plan: { type: 'report', message: '选中文字的标点与空格已经很规范，无需修改。' },
      };
    }
    const plan: TextActionPlan = {
      type: 'text.cleanPunctuation',
      beforeText: selection.text,
      afterText: cleaned,
    };
    validateTextSelection(plan, selection);
    const snippet = (value: string) => (value.length > 40 ? `${value.slice(0, 40)}…` : value);
    return {
      summary: `只处理选中的同一段纯文字。原文「${snippet(selection.text)}」→ 清理后「${snippet(cleaned)}」。`,
      plan,
      confirmLabel: '确认清理标点空格',
    };
  },
};
