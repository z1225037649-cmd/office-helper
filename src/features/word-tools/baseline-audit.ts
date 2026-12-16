import {
  parseDocumentTemplateSpec,
  type TemplateParagraphProperties,
} from '../document-styles/template-spec';
import type { DocxTemplateProfile } from '../document-template/generic-profile';
import type { ParagraphInfo } from './analysis';
import { all, attr, child, type WordDocument } from './package';

const labels: Record<string, string> = {
  fontEastAsia: '中文字体',
  fontLatin: '西文字体',
  fontComplexScript: '复杂文字字体',
  fontSize: '字号',
  lineSpacing: '行距',
  alignment: '对齐',
  marginTop: '上边距',
  marginBottom: '下边距',
  marginLeft: '左边距',
  marginRight: '右边距',
  headerDistance: '页眉距离',
  footerDistance: '页脚距离',
};
const margins: Record<string, string> = {
  marginTop: 'top',
  marginBottom: 'bottom',
  marginLeft: 'left',
  marginRight: 'right',
  headerDistance: 'header',
  footerDistance: 'footer',
};
const missing = '未直接指定（需核对继承属性）';

function targetValue(name: string, value: unknown): string {
  if (typeof value === 'string') return value;
  const number = value as { value: number; mode?: string };
  if (name === 'fontSize') return String(Math.round(number.value * 2));
  if (name === 'lineSpacing')
    return (
      (number.mode === 'multiple' ? 'auto' : number.mode) +
      ':' +
      Math.round(number.value * (number.mode === 'multiple' ? 240 : 20))
    );
  return String(Math.round(number.value * 20));
}

function readable(name: string, value: string): string {
  if (value === missing) return value;
  if (name === 'fontSize') return Number(value) / 2 + ' 磅';
  if (name === 'lineSpacing') {
    const [rule, amount] = value.split(':');
    return rule === 'auto'
      ? Number(amount) / 240 + ' 倍'
      : (rule === 'exact' ? '固定 ' : '最小 ') + Number(amount) / 20 + ' 磅';
  }
  if (name in margins) return Number(value) / 20 + ' 磅';
  if (name === 'alignment')
    return (
      (
        { left: '左对齐', right: '右对齐', center: '居中', both: '两端对齐' } as Record<
          string,
          string
        >
      )[value] ?? value
    );
  return value;
}

function paragraphValues(info: ParagraphInfo, name: keyof TemplateParagraphProperties): string[] {
  const pPr = child(info.node, 'pPr');
  if (name === 'alignment') return [attr(child(pPr, 'jc')) || missing];
  if (name === 'lineSpacing') {
    const spacing = child(pPr, 'spacing');
    const value = attr(spacing, 'line');
    return [value ? (attr(spacing, 'lineRule') || 'auto') + ':' + Number(value) : missing];
  }
  const runs = all(info.node, 'r').filter((run) => all(run, 't').some((node) => node.textContent));
  const values = runs.flatMap((run) => {
    const props = child(run, 'rPr');
    if (name === 'fontSize') return [attr(child(props, 'sz')) || missing];
    const fonts = child(props, 'rFonts');
    const names =
      name === 'fontLatin' ? ['ascii', 'hAnsi'] : [name === 'fontEastAsia' ? 'eastAsia' : 'cs'];
    return names.map((font) => attr(fonts, font) || missing);
  });
  return [...new Set(values.length ? values : [missing])];
}

/** Fixed targets stay independent of the majority of formatting in this document. */
export function auditAgainstTemplate(
  doc: WordDocument,
  rows: ParagraphInfo[],
  profile: DocxTemplateProfile,
): string[] {
  const specification = parseDocumentTemplateSpec(profile.specification);
  const findings: string[] = [];
  let checked = 0;
  let unmatched = 0;
  for (const info of rows) {
    const rules = specification.rules.filter(
      (rule) => rule.kind === 'paragraph' && rule.role === info.role,
    );
    if (!rules.length) {
      unmatched++;
      continue;
    }
    const properties = Object.assign(
      {},
      ...rules.map((rule) => rule.properties),
    ) as TemplateParagraphProperties;
    const issues: string[] = [];
    for (const [name, target] of Object.entries(properties)) {
      checked++;
      const expected = targetValue(name, target);
      const current = paragraphValues(info, name as keyof TemplateParagraphProperties);
      if (current.some((value) => value !== expected))
        issues.push(
          labels[name] +
            '为 ' +
            current.map((value) => readable(name, value)).join('、') +
            '，基准 ' +
            readable(name, expected),
        );
    }
    if (issues.length)
      findings.push('第 ' + (info.index + 1) + ' 段 · ' + issues.join('；') + '\n' + info.text);
  }
  const sections = all(doc.body, 'sectPr');
  const sectionRules = specification.rules.filter((rule) => rule.kind === 'section');
  if (sectionRules.length === 1) {
    for (const [index, section] of sections.entries()) {
      const issues: string[] = [];
      for (const [name, target] of Object.entries(sectionRules[0]!.properties)) {
        checked++;
        const current = attr(child(section, 'pgMar'), margins[name]!) || missing;
        const expected = targetValue(name, target);
        if (current !== expected)
          issues.push(
            labels[name] + '为 ' + readable(name, current) + '，基准 ' + readable(name, expected),
          );
      }
      if (issues.length) findings.push('第 ' + (index + 1) + ' 节 · ' + issues.join('；'));
    }
  }
  return [
    '固定基准：' +
      specification.title +
      '（' +
      specification.version +
      '）。核对 ' +
      checked +
      ' 项直接属性，' +
      findings.length +
      ' 个位置不符或待核；' +
      unmatched +
      ' 段未找到对应角色规则。',
    '角色按大纲和文字特征建议，请人工核对。未直接指定的属性需检查样式继承；此报告不认证实际字体、分页或标准符合性。' +
      (sectionRules.length > 1 ? '模板含多个节角色，无法自动绑定，请在个人模板工具逐节核对。' : ''),
    ...findings,
  ];
}
