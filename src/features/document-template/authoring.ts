import {
  parseDocumentTemplateSpec,
  templateArray,
  templateRecord,
  templateText,
} from '../document-styles/template-spec';
import type { DocxTemplateProfile } from './generic-profile';
import type { DocxTemplateStyleExtraction } from './docx';

export const documentTemplateLibraryKey = 'office-helper.document-templates.v1';
export const documentTemplateLibraryLimit = 12;
export const documentTemplateLibraryReadError =
  '无法读取本地模板库。内容无效或浏览器本地存储不可用，请检查此浏览器的本地存储设置后重试。';

export interface SavedDocxTemplate {
  id: string;
  name: string;
  createdAt: string;
  profile: DocxTemplateProfile;
}

export interface DocumentTemplateRoleSuggestion {
  role: string;
  confidence: 'high' | 'medium' | 'low';
  reason: string;
}

const numberedRolePatterns: readonly [string, RegExp, string][] = [
  ['level3-heading', /^\d+(?:\.\d+){2,3}\s+\S/u, '数字层级标题'],
  [
    'level2-heading',
    /^(?:（[一二三四五六七八九十]+）|\([一二三四五六七八九十]+\)|\d+\.\d+(?!\.)\s+)\s*\S/u,
    '编号副标题',
  ],
  [
    'level1-heading',
    /^(?:第[〇零一二三四五六七八九十百千万\d]{1,12}[章节部分篇]|[一二三四五六七八九十]+[、.．])\s*\S/u,
    '章节编号',
  ],
];

/** Returns an advisory structural guess. The caller must display and confirm it. */
export function suggestDocxTemplateRole(
  text: string,
  paragraphIndex: number,
  hasParagraphRole: (role: string) => boolean,
  writable: boolean,
): DocumentTemplateRoleSuggestion {
  if (!writable) return { role: 'preserve', confidence: 'high', reason: '包含受保护结构' };
  const content = text.trim();
  if (!content) return { role: 'preserve', confidence: 'high', reason: '空段落保持原样' };
  for (const [role, pattern, reason] of numberedRolePatterns) {
    if (!pattern.test(content)) continue;
    if (hasParagraphRole(role)) return { role, confidence: 'high', reason };
    return {
      role: 'preserve',
      confidence: 'low',
      reason: `识别为${reason}，当前模板尚未定义这种层级`,
    };
  }
  const hasHeading = numberedRolePatterns.some(([role]) => hasParagraphRole(role));
  if (
    paragraphIndex === 0 &&
    content.length <= 40 &&
    !/[。！？；，,;.!?]$/u.test(content) &&
    hasParagraphRole('title')
  )
    return { role: 'title', confidence: 'medium', reason: '短首段，可能是文档标题' };
  if (hasParagraphRole('body'))
    return {
      role: 'body',
      confidence: hasHeading ? 'low' : 'medium',
      reason: hasHeading ? '未识别为标题，建议作为正文并复核' : '当前模板中的普通段落角色',
    };
  return {
    role: 'preserve',
    confidence: 'low',
    reason: '当前模板没有适用角色，建议保留并手动复核',
  };
}

export function createSavedDocxTemplate(
  nameInput: string,
  referenceSha256: string,
  extraction: DocxTemplateStyleExtraction,
  now = Date.now(),
): SavedDocxTemplate {
  const name = templateText(nameInput.trim(), 'template.name');
  if (name.length > 80) throw new TypeError('模板名称不能超过80个字符。');
  if (!/^[a-f\d]{64}$/iu.test(referenceSha256))
    throw new TypeError('范文摘要无效。请重新检查示例文档。');
  if (!extraction.styles.length) {
    throw new TypeError('未提取到一致且明确的直接格式。请检查范文样式或逐项填写模板。');
  }
  const slug = name
    .toLocaleLowerCase('en-US')
    .replace(/[^a-z0-9]+/gu, '-')
    .replace(/^-|-$/gu, '')
    .slice(0, 24);
  const id = `local-${slug || 'template'}-${referenceSha256.slice(0, 12)}-${now.toString(36)}`;
  const specification = parseDocumentTemplateSpec({
    schemaVersion: 1,
    id,
    version: '1.0.0',
    title: name,
    sources: [
      {
        id: 'user-exemplar',
        title: '用户本地范文直接格式摘取',
        reference: `范文 SHA-256 ${referenceSha256}；仅记录可证明的直接 XML 属性`,
        provenance: 'caller-supplied',
      },
    ],
    scope: {
      documentRole: '用户自定义 DOCX 格式',
      applicability: '仅适用于用户逐项确认的可写段落与节',
    },
    unresolvedFields: [
      ...new Set([
        ...extraction.unresolvedFields,
        '未显式设置的属性保持原样，继承自 Word 样式的属性未被提取',
        '实际字体、分页、页眉页脚及 Word/WPS 原生版式尚未验证',
      ]),
    ].slice(0, 1500),
    rules: extraction.styles.map((style, index) => ({
      id: `${style.kind}-${style.role}-${index + 1}`,
      kind: style.kind,
      role: style.role,
      sourceIds: ['user-exemplar'],
      properties: style.properties,
    })),
  });
  return {
    id,
    name,
    createdAt: new Date(now).toISOString(),
    profile: { referenceSha256, specification },
  };
}

export function parseSavedDocxTemplates(input: unknown): SavedDocxTemplate[] {
  const library = templateRecord(
    input,
    ['schemaVersion', 'templates'],
    ['schemaVersion', 'templates'],
    'library',
  );
  if (library.schemaVersion !== 1) throw new TypeError('本地模板库版本无法识别。');
  const templates = templateArray(library.templates, 'library.templates', true);
  if (templates.length > documentTemplateLibraryLimit)
    throw new TypeError('本地模板数量超过支持上限。');
  const ids = new Set<string>();
  return templates.map((inputItem, index) => {
    const path = `library.templates[${index}]`;
    const item = templateRecord(
      inputItem,
      ['id', 'name', 'createdAt', 'profile'],
      ['id', 'name', 'createdAt', 'profile'],
      path,
    );
    const id = templateText(item.id, `${path}.id`);
    if (ids.has(id)) throw new TypeError('本地模板包含重复编号。');
    ids.add(id);
    const name = templateText(item.name, `${path}.name`);
    if (name.length > 80) throw new TypeError('本地模板名称超过支持长度。');
    const createdAt = templateText(item.createdAt, `${path}.createdAt`);
    if (Number.isNaN(Date.parse(createdAt))) throw new TypeError('本地模板日期无效。');
    const profileData = templateRecord(
      item.profile,
      ['referenceSha256', 'specification'],
      ['referenceSha256', 'specification'],
      `${path}.profile`,
    );
    if (
      typeof profileData.referenceSha256 !== 'string' ||
      !/^[a-f\d]{64}$/iu.test(profileData.referenceSha256)
    )
      throw new TypeError('本地模板范文摘要无效。');
    const specification = parseDocumentTemplateSpec(profileData.specification);
    if (specification.id !== id || specification.title !== name)
      throw new TypeError('本地模板名称或编号不匹配。');
    if (specification.rules.some((rule) => rule.role === 'preserve'))
      throw new TypeError('本地模板不能把保留原样设为格式角色。');
    return {
      id,
      name,
      createdAt,
      profile: { referenceSha256: profileData.referenceSha256, specification },
    };
  });
}

export function readSavedDocxTemplates(storage: Pick<Storage, 'getItem'>): SavedDocxTemplate[] {
  try {
    const serialized = storage.getItem(documentTemplateLibraryKey);
    if (serialized === null) return [];
    return parseSavedDocxTemplates(JSON.parse(serialized));
  } catch {
    throw new Error(documentTemplateLibraryReadError);
  }
}

export function writeSavedDocxTemplates(
  storage: Pick<Storage, 'getItem' | 'setItem'>,
  templates: readonly SavedDocxTemplate[],
): void {
  if (templates.length > documentTemplateLibraryLimit) throw new Error('最多保存12份个人模板。');
  const canonical = parseSavedDocxTemplates({ schemaVersion: 1, templates });
  const serialized = JSON.stringify({ schemaVersion: 1, templates: canonical });
  if (serialized.length > 100_000) throw new Error('模板设置超过本地存储限制。');
  // Never replace data that could not be parsed by the same reader used at startup.
  readSavedDocxTemplates(storage);
  try {
    storage.setItem(documentTemplateLibraryKey, serialized);
  } catch {
    throw new Error('浏览器未能保存模板设置。请检查本地存储空间后重试。');
  }
}
