import {
  parseDocumentTemplateSpec,
  type DocumentTemplateSpec,
} from '../document-styles/template-spec';

/** Source identity, not a unit approval or proof of installed fonts/native layout. */
export interface DocxTemplateProfile {
  referenceSha256: string;
  specification: DocumentTemplateSpec;
}

/**
 * Values selected in docs/templates/generic-report-request-v1/profile.json.
 * Text/XML conflicts there remain project choices; Latin and complex-script
 * fonts are available as explicit properties but this profile leaves them unchanged.
 */
export const genericReportRequestProfile: DocxTemplateProfile = {
  referenceSha256: '2e913c50a6b843abf4f02b7dff17f46219a902a0f9cf9a3f9b6beb5e49a9571a',
  specification: parseDocumentTemplateSpec({
    schemaVersion: 1,
    id: 'generic-zh-report-request-v1',
    version: '1.0.0',
    title: '通用中文报告／请示格式基线',
    sources: [
      {
        id: 'public-template',
        title: '铜川市印台区政府公开附件：报告、请示类公文规范模板',
        reference:
          'https://opk83.tongchuan.gov.cn/uploadfile/152/file/2021/11/17/20211117152240451.docx ; SHA256 2e913c50a6b843abf4f02b7dff17f46219a902a0f9cf9a3f9b6beb5e49a9571a',
        provenance: 'caller-supplied',
      },
      {
        id: 'project-choice',
        title: '2026-12-06 用户授权通用模板后的项目选择，非单位批准或国家标准认证',
        reference:
          'docs/templates/generic-report-request-v1/profile.json v1.0.0；标题居中33pt、其余已绑定文字28pt取来源文字；四边距和页眉页脚距离取源整数twips。原冲突保留。',
        provenance: 'caller-supplied',
      },
    ],
    scope: {
      documentRole: '中文报告／请示',
      applicability: '仅用于用户逐段、逐节明确绑定的DOCX副本；不自动推断角色，不改原件。',
    },
    unresolvedFields: [
      '字体安装、实际替代、分页及Word/WPS原生循环尚未验证',
      '西文、数字和标点字体及复杂文字目标字体未由来源确定；页码域、奇偶页脚、纸张、缩进及未列属性保持原样',
    ],
    rules: [
      ...[
        ['report-title', 'title', '方正小标宋简体', 22, 33],
        ['report-level1-heading', 'level1-heading', '黑体', 16, 28],
        ['report-level2-heading', 'level2-heading', '楷体_GB2312', 16, 28],
        ['report-body', 'body', '仿宋_GB2312', 16, 28],
      ].map(([id, role, fontEastAsia, fontSize, lineSpacing]) => ({
        id,
        kind: 'paragraph',
        role,
        sourceIds: ['public-template', 'project-choice'],
        properties: {
          fontEastAsia,
          fontSize: { unit: 'pt', value: fontSize },
          lineSpacing: { mode: 'exact', unit: 'pt', value: lineSpacing },
          ...(role === 'title' ? { alignment: 'center' } : {}),
        },
      })),
      {
        id: 'report-section',
        kind: 'section',
        role: 'document-section',
        sourceIds: ['public-template', 'project-choice'],
        properties: {
          marginTop: { unit: 'pt', value: 104.9 },
          marginBottom: { unit: 'pt', value: 99.25 },
          marginLeft: { unit: 'pt', value: 79.4 },
          marginRight: { unit: 'pt', value: 73.7 },
          headerDistance: { unit: 'pt', value: 28.35 },
          footerDistance: { unit: 'pt', value: 82.2 },
        },
      },
    ],
  }),
};
