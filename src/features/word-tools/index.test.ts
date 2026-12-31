import { genericReportRequestProfile } from '../document-template/generic-profile';
import JSZip from 'jszip';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  cancelWordPreview,
  checkWordFiles,
  confirmWordPreview,
  previewWordAction,
  templates,
  type WordAction,
  type WordFile,
} from './index';
import {
  all,
  attr,
  child,
  CT,
  mainPath,
  openDocument,
  paragraphStyle,
  paragraphText,
  parseXml,
  R,
  REL,
  relationsPath,
  saveDocument,
  typesPath,
  W,
  wordMime,
} from './package';

beforeEach(() => {
  vi.stubGlobal('DOMParser', DOMParser);
  vi.stubGlobal('XMLSerializer', XMLSerializer);
});
afterEach(() => {
  vi.unstubAllGlobals();
});

const p = (text: string, props = '') =>
  `<w:p>${props ? `<w:pPr>${props}</w:pPr>` : ''}<w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = `<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc>${p('表格文字')}</w:tc></w:tr></w:tbl>`;
async function sample(
  body: string,
  name = '报告.docx',
  parts: Record<string, string> = {},
  section = '<w:sectPr/>',
): Promise<WordFile> {
  const zip = new JSZip();
  const files = {
    [typesPath]: `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${wordMime}.document.main+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    [mainPath]: `<w:document xmlns:w="${W}"><w:body>${body}${section}</w:body></w:document>`,
    ...parts,
  };
  for (const [path, xml] of Object.entries(files)) zip.file(path, xml, { createFolders: false });
  return { name, bytes: await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' }) };
}

async function result(action: WordAction, ...files: WordFile[]) {
  return confirmWordPreview(await previewWordAction(action, files));
}

describe('本机文件预览与批处理', () => {
  it('拒绝空输入、错误扩展名、文件数和总大小超限', () => {
    const file = { name: 'a.docx', size: 10 * 1024 * 1024 };
    expect(() => checkWordFiles('audit', [])).toThrow(/请选择/);
    expect(() => checkWordFiles('compare', [file])).toThrow(/两份/);
    expect(() => checkWordFiles('merge', [file])).toThrow(/至少/);
    expect(() => checkWordFiles('structure', [file, file])).toThrow(/一份/);
    expect(() => checkWordFiles('text', [{ ...file, name: 'a.docm' }])).toThrow(/DOCX/);
    expect(() => checkWordFiles('replace', Array(4).fill(file))).toThrow(/30 MB/);
    expect(() => checkWordFiles('pages', Array(13).fill(file))).toThrow(/12/);
  });

  it('绑定本次预览，拒绝伪造、重复确认和取消后的下载，处理期间源数据变化不影响副本', async () => {
    const file = await sample(p('原始文字'));
    const old = await previewWordAction({ kind: 'text' }, [file]);
    expect(() => confirmWordPreview({ ...old })).toThrow(/失效/);
    cancelWordPreview(old);
    expect(() => confirmWordPreview(old)).toThrow(/失效/);
    const pending = previewWordAction({ kind: 'text' }, [file]);
    file.bytes.fill(0);
    const current = await pending;
    expect(new TextDecoder().decode(confirmWordPreview(current).bytes)).toBe('原始文字');
    expect(() => confirmWordPreview(current)).toThrow(/失效/);
  });

  it('同名批量转 TXT 在 ZIP 内逐个保留，预览名相符，保留换行、制表符与表格文字', async () => {
    const a = await sample(
      '<w:p><w:r><w:t>甲</w:t><w:tab/><w:t>乙</w:t><w:br/><w:t>丙</w:t></w:r></w:p>' + table,
      '../报告.docx',
    );
    const b = await sample(p('乙稿'), '../报告.docx');
    const preview = await previewWordAction({ kind: 'text' }, [a, b]);
    const zip = await JSZip.loadAsync(confirmWordPreview(preview).bytes);
    expect(Object.keys(zip.files)).toEqual(preview.filenames);
    expect(preview.filenames).toHaveLength(2);
    expect(preview.filenames.join()).not.toContain('/');
    expect(await zip.file(preview.filenames[0]!)!.async('string')).toContain(
      '甲\t乙\n丙\r\n表格文字',
    );
    expect(await zip.file(preview.filenames[1]!)!.async('string')).toContain('乙稿');
  });

  it('批次含受保护或损坏文件时整批拒绝', async () => {
    const file = await sample(p('正文'));
    const locked = await sample(p('正文'), '第二份.docx', {
      'word/settings.xml': `<w:settings xmlns:w="${W}"><w:documentProtection w:enforcement="true"/></w:settings>`,
    });
    await expect(result({ kind: 'format' }, file, locked)).rejects.toThrow(/保护/);
    await expect(
      result({ kind: 'text' }, file, { ...file, bytes: new Uint8Array([1, 2, 3]) }),
    ).rejects.toThrow();
  });
});

describe('DOCX 审计的有效格式', () => {
  const defaults =
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:eastAsia="仿宋_GB2312" w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="32"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:lineRule="exact" w:line="560"/><w:jc w:val="both"/></w:pPr></w:pPrDefault></w:docDefaults>';
  const profile = structuredClone(genericReportRequestProfile);
  profile.specification.rules = [
    {
      id: 'body',
      role: 'body',
      kind: 'paragraph',
      sourceIds: ['project-choice'],
      properties: {
        fontEastAsia: '仿宋_GB2312',
        fontLatin: 'Arial',
        fontComplexScript: 'Arial',
        fontSize: { unit: 'pt', value: 16 },
        lineSpacing: { mode: 'exact', unit: 'pt', value: 28 },
        alignment: 'both',
      },
    },
  ];
  async function audit(styles: string, body = p('正文。')) {
    const file = await sample(p('报告标题') + body, '格式.docx', {
      'word/styles.xml': '<w:styles xmlns:w="' + W + '">' + styles + '</w:styles>',
    });
    const original = file.bytes.slice();
    const preview = await previewWordAction({ kind: 'audit', profile }, [file]);
    expect(file.bytes).toEqual(original);
    return preview.lines.join('\n');
  }
  it('仅有文档默认值也可核对，缺少样式和默认值时保留提示', async () => {
    expect(await audit(defaults)).toContain('0 个位置不符或待核');
    expect(await audit('')).toContain('中文字体为 无法确定（需复核）');
  });
  it('默认段落、多级字符样式和直接格式分别覆盖对应属性', async () => {
    const styles =
      defaults +
      '<w:style w:type="paragraph" w:styleId="Base"><w:rPr><w:rFonts w:eastAsia="宋体"/><w:sz w:val="20"/></w:rPr><w:pPr><w:spacing w:line="440"/><w:jc w:val="left"/></w:pPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="Body" w:default="1"><w:basedOn w:val="Base"/><w:pPr><w:jc w:val="both"/></w:pPr></w:style>' +
      '<w:style w:type="character" w:styleId="Face"><w:rPr><w:rFonts w:eastAsia="仿宋_GB2312"/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="Strong"><w:basedOn w:val="Face"/><w:rPr><w:sz w:val="28"/></w:rPr></w:style>';
    const body =
      '<w:p><w:pPr><w:spacing w:line="560"/></w:pPr><w:r><w:rPr><w:rStyle w:val="Strong"/><w:sz w:val="32"/></w:rPr><w:t>正文。</w:t></w:r></w:p>';
    expect(await audit(styles, body)).toContain('0 个位置不符或待核');
    expect(await audit(styles, body.replace('<w:sz w:val="32"/>', ''))).toContain('字号为 14 磅');
    expect(await audit(styles)).toContain('中文字体为 宋体');
  });
  it.each([
    '<w:basedOn w:val="Absent"/>',
    '<w:basedOn w:val="Loop"/>',
    '<w:basedOn w:val="Char"/>',
  ])('不以默认值掩盖断链、循环或类型不符 %s', async (parent) => {
    const styles =
      defaults +
      '<w:style w:type="character" w:styleId="Char"/><w:style w:type="paragraph" w:styleId="Loop">' +
      parent +
      '</w:style>';
    const report = await audit(styles, p('正文。', '<w:pStyle w:val="Loop"/><w:jc w:val="both"/>'));
    expect(report).toContain('行距为 无法确定（需复核）');
    expect(report).not.toContain('对齐为');
  });
  it('默认字符样式作用于未指定样式的文字，主题字体和非法行距不回退', async () => {
    const styles =
      defaults +
      '<w:style w:type="character" w:styleId="Default" w:default="true"><w:rPr><w:rFonts w:eastAsia="仿宋_GB2312" w:eastAsiaTheme="minorEastAsia"/></w:rPr></w:style>';
    const report = await audit(styles, p('正文。', '<w:spacing w:lineRule="unknown"/>'));
    expect(report).toContain('中文字体为 无法确定（需复核）');
    expect(report).toContain('行距为 无法确定（需复核）');
    expect(report).not.toContain('西文字体为');
  });
  it('循环字符样式不回退，仍保留每个文字片段的直接字号', async () => {
    const styles =
      defaults +
      '<w:style w:type="character" w:styleId="Alpha"><w:basedOn w:val="Beta"/></w:style><w:style w:type="character" w:styleId="Beta"><w:basedOn w:val="Alpha"/></w:style>';
    const report = await audit(
      styles,
      '<w:p><w:r><w:t>甲</w:t></w:r><w:r><w:rPr><w:rStyle w:val="Alpha"/><w:sz w:val="24"/></w:rPr><w:t>文字。</w:t></w:r></w:p>',
    );
    expect(report).toContain('中文字体为 仿宋_GB2312、无法确定（需复核）');
    expect(report).toContain('字号为 16 磅、12 磅');
    expect(report).not.toContain('行距为');
  });
  it('同类段落全部缺失格式时仍列出复核位置', async () => {
    const file = await sample(p('文档标题') + p('文字。'));
    const report = (await previewWordAction({ kind: 'audit' }, [file])).lines.join();
    expect(report).toContain('格式无法确定（需复核），涉及 2 段：第 1、2 段');
  });
  it('同类比较中直接设置和继承同值不算偏差', async () => {
    const file = await sample(
      p('报告标题') +
        p('正文甲。') +
        p('正文乙。') +
        '<w:p><w:r><w:rPr><w:sz w:val="32"/></w:rPr><w:t>正文丙。</w:t></w:r></w:p>',
      '报告.docx',
      { 'word/styles.xml': '<w:styles xmlns:w="' + W + '">' + defaults + '</w:styles>' },
    );
    expect((await previewWordAction({ kind: 'audit' }, [file])).lines.join()).toContain(
      '0 段需复核',
    );
  });
});

describe('正文识别、格式检查、目录和对比', () => {
  it('识别标题层级、正文、落款、日期和附件，嵌套段标记为保留', async () => {
    const file = await sample(
      p('季度经营报告') +
        p('一、概况') +
        p('1.1 范围') +
        p('1.1.1 进度') +
        p('人员', '<w:outlineLvl w:val="3"/>') +
        p('正文内容。') +
        p('办公室') +
        p('2026年12月13日') +
        p('附件一：清单') +
        table,
    );
    const lines = (await previewWordAction({ kind: 'structure' }, [file])).lines.slice(1);
    const roles = [
      '文档标题',
      '1 级标题',
      '2 级标题',
      '3 级标题',
      '4 级标题',
      '正文',
      '落款',
      '日期',
      '附件',
      '保留',
    ];
    roles.forEach((role, index) => expect(lines[index]).toContain(`· ${role}（`));
  });

  it('仅对同类段落按众数报告直接格式偏差，并圈出标点和空格', async () => {
    const unusual =
      '<w:p><w:pPr><w:spacing w:line="360"/><w:ind w:left="40"/></w:pPr><w:r><w:rPr><w:rFonts w:eastAsia="宋体"/><w:sz w:val="24"/></w:rPr><w:t>文字,  多余空格。</w:t></w:r></w:p>';
    const file = await sample(p('标题') + p('正文甲。') + unusual + p('正文乙。'));
    const report = (await previewWordAction({ kind: 'audit' }, [file])).lines.join('\n');
    for (const key of [
      '1 段需复核',
      '第 3 段',
      '字体为 宋体',
      '字号为 12 磅',
      '行距为 1.5 倍',
      '缩进',
      '标点混用',
      '空格',
    ])
      expect(report).toContain(key);
  });

  it('生成、重新核对、按标题更新同一份目录，拒绝覆盖手工改写', async () => {
    const source = await sample(
      p('第一章 起点') + p('范围', '<w:pStyle w:val="Heading2"/>') + p('正文。'),
    );
    const action = { kind: 'contents' } as const;
    const output = await result(action, source);
    const doc = await openDocument(output);
    expect(doc.paragraphs.map(paragraphText)).toEqual([
      '目录',
      '第一章 起点',
      '范围',
      '第一章 起点',
      '范围',
      '正文。',
    ]);
    expect(attr(all(doc.body, 'ind')[1], 'left')).toBe('360');
    const check = await previewWordAction(action, [output]);
    expect(check.downloadName).toMatch(/\.txt$/u);
    expect(check.lines.join()).toContain('层级和顺序一致');
    all(doc.paragraphs[4]!, 't')[0]!.textContent = '调整范围';
    const updated = await result(action, { ...output, bytes: await saveDocument(doc) });
    const next = await openDocument(updated);
    expect(all(next.body, 'sdt')).toHaveLength(1);
    expect(paragraphText(next.paragraphs[2]!)).toBe('调整范围');
    all(next.paragraphs[2]!, 't')[0]!.textContent = '手工修改';
    await expect(result(action, { ...updated, bytes: await saveDocument(next) })).rejects.toThrow(
      /手工/,
    );
  });

  it('已有原生目录只输出对照报告，不生成第二份目录', async () => {
    const file = await sample(
      p('旧标题', '<w:pStyle w:val="TOC1"/>') + p('新标题', '<w:pStyle w:val="Heading1"/>'),
    );
    const preview = await previewWordAction({ kind: 'contents' }, [file]);
    expect(preview.downloadName).toMatch(/\.txt$/u);
    expect(preview.lines.join()).toContain('可能不一致');
  });

  it('按域边界识别跨 run 的原生目录，保留嵌套页码域并仅导出核对报告', async () => {
    const toc = `<w:p>
      <w:r><w:fldChar w:fldCharType="begin"/></w:r>
      <w:r><w:instrText xml:space="preserve"> TO</w:instrText></w:r>
      <w:r><w:instrText xml:space="preserve">C \\o "1-3" </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/></w:r>
      <w:r><w:t>项目安排</w:t></w:r>
      <w:r><w:fldChar w:fldCharType="begin"/><w:instrText> PAGEREF _Toc1 </w:instrText></w:r>
      <w:r><w:fldChar w:fldCharType="separate"/><w:t>2</w:t><w:fldChar w:fldCharType="end"/></w:r>
      <w:r><w:fldChar w:fldCharType="end"/></w:r>
    </w:p>`;
    const file = await sample(toc + p('项目安排', '<w:pStyle w:val="Heading1"/>'));
    const output = await result({ kind: 'contents' }, file);
    expect(output.name).toBe('报告.目录核对.txt');
    expect(new TextDecoder().decode(output.bytes)).toContain('已有 Word 目录');
  });

  it('独立域之间的文字及引用目标中的 TOC 不形成目录指令', async () => {
    const field = (code: string) =>
      `<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>${code}</w:instrText><w:fldChar w:fldCharType="end"/></w:r>`;
    const fields = `<w:p>${field(' TO')}${field('C ')}<w:fldSimple w:instr=" REF TOC "/></w:p>`;
    const source = await sample(fields + p('项目安排', '<w:pStyle w:val="Heading1"/>'));
    const doc = await openDocument(await result({ kind: 'contents' }, source));
    expect(all(doc.body, 'sdt')).toHaveLength(1);
    expect(all(doc.body, 'instrText').map((node) => node.textContent)).toEqual([' TO', 'C ']);
    expect(attr(all(doc.body, 'fldSimple')[0], 'instr')).toBe(' REF TOC ');
  });

  it('根据本地化样式 ID 对应的名称和大纲级别核对原生目录', async () => {
    const styles = `<w:styles xmlns:w="${W}"><w:style w:styleId="a3"><w:name w:val="toc 2"/></w:style><w:style w:styleId="12"><w:name w:val="小节"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr></w:style></w:styles>`;
    const file = await sample(
      p('同一标题', '<w:pStyle w:val="a3"/>') + p('同一标题', '<w:pStyle w:val="12"/>'),
      '本地化.docx',
      { 'word/styles.xml': styles },
    );
    const preview = await previewWordAction({ kind: 'contents' }, [file]);
    expect(preview.lines.join()).toContain('标题层级、顺序与文字一致');
  });

  it('对齐原稿与新稿，中间及结尾的增删改按各自段落编号定位', async () => {
    const a = await sample(['旧文', '锚点', '删除', '结尾'].map((text) => p(text)).join(''));
    const b = await sample(['新文', '锚点', '结尾', '补充'].map((text) => p(text)).join(''));
    const preview = await previewWordAction({ kind: 'compare' }, [a, b]);
    const report = preview.lines.join('\n');
    expect(report).toContain('新增 1 段、删除 1 段、修改 1 段');
    expect(report).toContain('删除 · 原稿第 3 段');
    expect(report).toContain('新增 · 新稿第 4 段');
    expect(report).toContain('原文 旧文\n新文 新文');
  });
});

describe('页眉、页脚及页码', () => {
  const action = {
    kind: 'pages',
    firstNumber: 1,
    firstNumberedPage: 2,
    header: '内部 & 预览',
    footer: '总务处',
  } as const;
  const page = '<w:p><w:r><w:t>上页</w:t><w:br w:type="page"/></w:r></w:p>';
  it('隐藏首页后次页从 1 开始，保留已有关系，关联页眉页脚和 PAGE 域', async () => {
    const file = await sample(page + p('第二页'), '页码.docx', {
      [relationsPath]: `<Relationships xmlns="${REL}"><Relationship Id="old" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
    });
    const doc = await openDocument(await result(action, file));
    expect(attr(all(doc.body, 'titlePg')[0])).toBe('1');
    expect(attr(all(doc.body, 'pgNumType')[0], 'start')).toBe('0');
    const rels = parseXml(await doc.zip.file(relationsPath)!.async('string'));
    const types = parseXml(await doc.zip.file(typesPath)!.async('string'));
    expect(all(rels, 'Relationship', REL)).toHaveLength(3);
    for (const part of ['header', 'footer']) {
      const reference = all(doc.body, `${part}Reference`)[0]!;
      const id = reference.getAttributeNS(R, 'id');
      const rel = all(rels, 'Relationship', REL).find((node) => node.getAttribute('Id') === id)!;
      expect(rel.getAttribute('Type')).toBe(`${R}/${part}`);
      const path = `word/${rel.getAttribute('Target')}`;
      expect(
        all(types, 'Override', CT).some((node) => node.getAttribute('PartName') === `/${path}`),
      ).toBe(true);
      const xml = parseXml(await doc.zip.file(path)!.async('string'));
      expect(xml.documentElement.textContent).toContain(
        part === 'header' ? action.header : action.footer,
      );
      if (part === 'footer') expect(attr(all(xml, 'fldSimple')[0], 'instr').trim()).toBe('PAGE');
    }
  });

  it('从第 3 页指定编号仅替换目标手动分页符，前节无页码', async () => {
    const file = await sample(
      page + page + p('第三页'),
      '页码.docx',
      {},
      '<w:sectPr><w:type w:val="continuous"/></w:sectPr>',
    );
    const doc = await openDocument(
      await result({ ...action, firstNumberedPage: 3, firstNumber: 17 }, file),
    );
    const sections = all(doc.body, 'sectPr');
    expect(sections).toHaveLength(2);
    expect(all(doc.body, 'br')).toHaveLength(1);
    expect(child(sections[0], 'footerReference')).toBeUndefined();
    expect(child(sections[1], 'footerReference')).toBeDefined();
    expect(attr(child(sections[1], 'type'))).toBe('nextPage');
    expect(attr(child(sections[1], 'pgNumType'), 'start')).toBe('17');
  });

  it('找不到显式分页或已有页脚时保护原件', async () => {
    const file = await sample(p('正文。'));
    await expect(result({ ...action, firstNumberedPage: 3 }, file)).rejects.toThrow(/手动分页/);
    const output = await result(action, file);
    await expect(result(action, output)).rejects.toThrow(/已有内容/);
  });
});

describe('格式、替换、文书和图表', () => {
  it('通用排版设置标题和正文直接格式，保留表格、来源字节与其他部件', async () => {
    const file = await sample(p('报告') + p('一、标题') + p('正文内容。') + table, '原稿.docx', {
      'word/styles.xml': `<w:styles xmlns:w="${W}"/>`,
    });
    const original = new Uint8Array(file.bytes);
    const doc = await openDocument(await result({ kind: 'format' }, file));
    expect(doc.paragraphs.map(paragraphText)).toEqual([
      '报告',
      '一、标题',
      '正文内容。',
      '表格文字',
    ]);
    for (const [index, font] of ['方正小标宋简体', '黑体', '仿宋_GB2312'].entries()) {
      const paragraph = doc.paragraphs[index]!;
      expect(attr(all(child(paragraph, 'pPr')!, 'rFonts')[0], 'eastAsia')).toBe(font);
      expect(attr(all(child(paragraph, 'r')!, 'rFonts')[0], 'eastAsia')).toBe(font);
    }
    expect(all(doc.paragraphs[3]!, 'rFonts')).toHaveLength(0);
    expect(await doc.zip.file('word/styles.xml')!.async('string')).toBe(
      `<w:styles xmlns:w="${W}"/>`,
    );
    expect(file.bytes).toEqual(original);
  });

  it('跨 run 连续替换为含 XML 字符和 $& 的原样文字，保留复杂域、表格和剩余文字格式', async () => {
    const file = await sample(
      '<w:p><w:r><w:t>前甲</w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>乙甲</w:t></w:r><w:r><w:t>乙后</w:t></w:r></w:p><w:p><w:fldSimple w:instr="AUTHOR"><w:r><w:t>甲乙</w:t></w:r></w:fldSimple></w:p>' +
        table,
    );
    const action = { kind: 'replace', find: '甲乙', replacement: '<$&>' } as const;
    const preview = await previewWordAction(action, [file]);
    expect(preview.lines.join()).toContain('替换 2 处，跳过 1 个复杂段落');
    const doc = await openDocument(confirmWordPreview(preview));
    expect(doc.paragraphs.map(paragraphText)).toEqual(['前<$&><$&>后', '甲乙', '表格文字']);
    expect(all(doc.body, 'b')).toHaveLength(1);
    const deleted = await openDocument(await result({ ...action, replacement: '' }, file));
    expect(paragraphText(deleted.paragraphs[0]!)).toBe('前后');
  });

  it.each(Object.keys(templates) as (keyof typeof templates)[])(
    '生成 %s 时正确保留分行与 XML 字符',
    async (template) => {
      const fields = Object.fromEntries(
        templates[template].map((key) => [key, '甲 & 乙\n<第二行>']),
      );
      const doc = await openDocument(
        await result({ kind: 'compose', template, title: template, fields }),
      );
      expect(doc.paragraphs.map(paragraphText)).toEqual([
        template,
        ...templates[template].flatMap((label) => [`${label}：甲 & 乙`, '<第二行>']),
      ]);
    },
  );

  it('等比同步缩放两处图片尺寸，居中、添加一次题注并设置表格宽度和对齐', async () => {
    const wp = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
    const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const pic = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
    const image = `<w:p><w:r><w:drawing><wp:inline xmlns:wp="${wp}" xmlns:a="${a}" xmlns:pic="${pic}"><wp:extent cx="400" cy="200"/><a:graphic><a:graphicData><pic:pic><pic:spPr><a:xfrm><a:ext cx="400" cy="200"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    const file = await sample(image + table);
    const action = {
      kind: 'layout',
      imageWidthMm: 80,
      centerImages: true,
      caption: '图',
      tableWidthPercent: 90,
      tableAlign: 'right',
    } as const;
    const doc = await openDocument(await result(action, await result(action, file)));
    for (const extent of [all(doc.body, 'extent', wp)[0]!, all(doc.body, 'ext', a)[0]!]) {
      expect(extent.getAttribute('cx')).toBe('2880000');
      expect(extent.getAttribute('cy')).toBe('1440000');
    }
    expect(doc.paragraphs.map(paragraphText)).toEqual(['', '图 1', '表格文字']);
    expect(attr(all(doc.body, 'tblW')[0], 'w')).toBe('4500');
    expect(attr(all(doc.body, 'jc')[0])).toBe('center');
    expect(attr(all(all(doc.body, 'tbl')[0]!, 'jc')[0])).toBe('right');
  });
});

describe('合并与分章', () => {
  it('按继承的大纲生成目录和分章，尊重显式正文级别并终止循环引用', async () => {
    const styles = `<w:styles xmlns:w="${W}">
      <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="Chapter"><w:basedOn w:val="Heading1"/></w:style>
      <w:style w:type="paragraph" w:styleId="Region"><w:basedOn w:val="Chapter"/></w:style>
      <w:style w:type="paragraph" w:styleId="Body"><w:basedOn w:val="Chapter"/><w:pPr><w:outlineLvl w:val="9"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="LoopA"><w:basedOn w:val="LoopB"/></w:style>
      <w:style w:type="paragraph" w:styleId="LoopB"><w:basedOn w:val="LoopA"/></w:style>
    </w:styles>`;
    const source = await sample(
      p('年度计划', '<w:pStyle w:val="Heading1"/>') +
        p('一、仅列作正文', '<w:pStyle w:val="Heading1"/><w:outlineLvl w:val="9"/>') +
        p('区域计划', '<w:pStyle w:val="Region"/>') +
        p('二、正文条目', '<w:pStyle w:val="Body"/>') +
        p('循环样式正文。', '<w:pStyle w:val="LoopA"/>') +
        p('预算', '<w:pStyle w:val="Heading1"/>'),
      '计划.docx',
      { 'word/styles.xml': styles },
    );
    const doc = await openDocument(await result({ kind: 'contents' }, source));
    expect(all(all(doc.body, 'sdtContent')[0]!, 'p').map(paragraphText)).toEqual([
      '目录',
      '年度计划',
      '区域计划',
      '预算',
    ]);
    const split = await result({ kind: 'split', level: 1 }, source);
    const zip = await JSZip.loadAsync(split.bytes, { checkCRC32: true });
    expect(Object.keys(zip.files)).toEqual([
      '01-年度计划.docx',
      '02-区域计划.docx',
      '03-预算.docx',
    ]);
    const chapter = await openDocument({
      name: '02-区域计划.docx',
      bytes: await zip.file('02-区域计划.docx')!.async('uint8array'),
    });
    expect(chapter.paragraphs.map(paragraphText)).toEqual([
      '区域计划',
      '二、正文条目',
      '循环样式正文。',
    ]);
  });

  it('拒绝缺少定义的编号，合并时隔离同名样式避免引入其他文件的编号', async () => {
    const numbering = `<w:style w:type="paragraph" w:styleId="ListNumber"><w:pPr><w:numPr><w:numId w:val="5"/></w:numPr></w:pPr></w:style>`;
    const styles = `<w:styles xmlns:w="${W}">${numbering}
      <w:style w:type="paragraph" w:styleId="Steps"><w:basedOn w:val="ListNumber"/></w:style>
      <w:style w:type="paragraph" w:styleId="Plain"><w:basedOn w:val="Steps"/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style>
    </w:styles>`;
    const parts = { 'word/styles.xml': styles };
    const body = (id: string) =>
      p('一、开始') + p('步骤内容', `<w:pStyle w:val="${id}"/>`) + p('二、结束');
    const numbered = await sample(body('Steps'), '编号.docx', parts);
    const plain = await sample(body('Plain'), '普通.docx', parts);
    const defaults = await sample(p('一、开始') + p('二、结束'), '默认编号.docx', {
      'word/styles.xml': `<w:styles xmlns:w="${W}">${numbering.replace('w:type=', 'w:default="1" w:type=')}</w:styles>`,
    });
    for (const doc of [numbered, defaults]) {
      await expect(result({ kind: 'merge' }, plain, doc)).rejects.toThrow(/编号列表/);
      await expect(result({ kind: 'split', level: 1 }, doc)).rejects.toThrow(/编号列表/);
    }
    const sameId = await sample(body('Steps'), '同名样式.docx', {
      'word/styles.xml': styles.replace('w:val="5"', 'w:val="0"'),
    });
    const isolated = await openDocument(await result({ kind: 'merge' }, plain, sameId));
    const importedProps = child(isolated.paragraphs[5], 'pPr');
    expect(attr(child(importedProps, 'pStyle'))).not.toBe('Steps');
    expect(paragraphStyle(isolated, importedProps).numbered).toBe(false);
    expect(isolated.styles.get('ListNumber')?.numId).toBe('5');
    const merged = await openDocument(await result({ kind: 'merge' }, plain, plain));
    expect(merged.paragraphs.map(paragraphText)).toEqual([
      '一、开始',
      '步骤内容',
      '二、结束',
      '\n',
      '一、开始',
      '步骤内容',
      '二、结束',
    ]);
    const split = await result({ kind: 'split', level: 1 }, plain);
    expect(Object.keys((await JSZip.loadAsync(split.bytes)).files)).toEqual([
      '01-一、开始.docx',
      '02-二、结束.docx',
    ]);
  });

  it('段落直接取消默认编号时合并仍可用，新增分页段同样禁用编号', async () => {
    const styles = `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="List">
      <w:pPr><w:numPr><w:numId w:val="8"/></w:numPr></w:pPr></w:style></w:styles>`;
    const plain = await sample(
      p('普通段落', '<w:numPr><w:numId w:val="0"/></w:numPr>'),
      '普通.docx',
      {
        'word/styles.xml': styles,
      },
    );
    const doc = await openDocument(await result({ kind: 'merge' }, plain, plain));
    expect(doc.paragraphs.map((node) => attr(all(node, 'numId')[0]))).toEqual(['0', '0', '0']);
    const numbered = await sample(p('编号条目', '<w:numPr><w:numId w:val="7"/></w:numPr>'));
    await expect(result({ kind: 'merge' }, plain, numbered)).rejects.toThrow(/编号列表/);
  });

  it('按输入顺序保留普通表格和段落，在文档间分页', async () => {
    const first = await sample(p('乙稿') + table);
    const second = await sample(p('甲稿'));
    const merged = await openDocument(await result({ kind: 'merge' }, first, second));
    expect(merged.paragraphs.map(paragraphText)).toEqual(['乙稿', '表格文字', '\n', '甲稿']);
    expect(all(merged.body, 'sectPr')).toHaveLength(1);
    expect(attr(all(merged.body, 'br')[0], 'type')).toBe('page');
  });

  it('拆分独立前言、两章和附属表格，输出文件名与预览一致', async () => {
    const source = await sample(
      p('开场') + p('一、计划') + p('第一段。') + table + p('二、实施') + p('第二段。'),
    );
    const preview = await previewWordAction({ kind: 'split', level: 1 }, [source]);
    const zip = await JSZip.loadAsync(confirmWordPreview(preview).bytes);
    expect(Object.keys(zip.files)).toEqual([
      '01-前言.docx',
      '02-一、计划.docx',
      '03-二、实施.docx',
    ]);
    const captured = [];
    for (const name of preview.filenames) {
      const doc = await openDocument({ name, bytes: await zip.file(name)!.async('uint8array') });
      captured.push(doc.paragraphs.map(paragraphText));
    }
    expect(captured).toEqual([
      ['开场'],
      ['一、计划', '第一段。', '表格文字'],
      ['二、实施', '第二段。'],
    ]);
  });

  it('合并与分章拒绝可能跨章节的书签和原件缺失的样式', async () => {
    const refs = await sample(
      p('一、说明') + '<w:p><w:bookmarkStart w:id="1" w:name="hello"/></w:p>' + p('二、结尾'),
    );
    const base = await sample(p('普通文档'));
    await expect(result({ kind: 'merge' }, base, refs)).rejects.toThrow(/跨段引用/);
    await expect(result({ kind: 'split', level: 1 }, refs)).rejects.toThrow(/跨段引用/);
    const style = await sample(p('其他样式', '<w:pStyle w:val="MyStyle"/>'));
    await expect(result({ kind: 'merge' }, base, style)).rejects.toThrow(/样式/);
  });
});

describe('动态目录和实际分页', () => {
  it('生成可刷新的原生 TOC 与 PAGEREF 域，再次生成复用书签并更新标题', async () => {
    const action = { kind: 'contents', mode: 'dynamic' } as const;
    const file = await sample(p('一、报送安排') + p('1.1 细则') + p('正文。'));
    const first = await openDocument(await result(action, file));
    const entries = all(first.body, 'fldSimple');
    expect(entries).toHaveLength(2);
    expect(all(first.body, 'instrText')[0]?.textContent).toContain('TOC ');
    expect(all(first.body, 'outlineLvl').map((node) => attr(node))).toEqual(['0', '1']);
    const names = all(first.body, 'bookmarkStart').map((node) => attr(node, 'name'));
    expect(new Set(names).size).toBe(2);
    entries.forEach((entry, i) => expect(attr(entry, 'instr')).toContain(`PAGEREF ${names[i]}`));
    all(first.paragraphs[3]!, 't')[0]!.textContent = '一、新安排';
    const updated = await openDocument(
      await result(action, { ...file, bytes: await saveDocument(first) }),
    );
    expect(all(updated.body, 'sdt')).toHaveLength(1);
    expect(all(updated.body, 'bookmarkStart')).toHaveLength(2);
    expect(paragraphText(updated.paragraphs[1]!)).toContain('一、新安排');
    expect(all(updated.body, 'fldChar').map((item) => attr(item, 'fldCharType'))).toEqual([
      'begin',
      'separate',
      'end',
    ]);
  });

  it('已有原生目录保留自定义参数，只标记目录域，非目录域保持原样', async () => {
    const body =
      '<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:instrText> TO</w:instrText></w:r><w:r><w:instrText>C \\o "1-2" </w:instrText><w:fldChar w:fldCharType="separate"/><w:t>原标题</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p><w:p><w:fldSimple w:instr=" AUTHOR "/></w:p>';
    const updated = await openDocument(
      await result({ kind: 'contents', mode: 'dynamic' }, await sample(body)),
    );
    expect(attr(all(updated.body, 'fldChar')[0], 'dirty')).toBe('true');
    expect(attr(all(updated.body, 'fldSimple')[0], 'dirty')).toBe('');
    expect(all(updated.body, 'instrText')[1]!.textContent).toContain('1-2');
    expect(all(updated.body, 'sdt')).toHaveLength(0);
  });

  it('手动和自动分页相邻时只计一次，支持在段落中间切分并保留两侧内容和样式', async () => {
    const file = await sample(
      '<w:p><w:r><w:t>甲</w:t><w:br w:type="page"/><w:lastRenderedPageBreak/><w:t>乙</w:t></w:r></w:p><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>丙</w:t><w:lastRenderedPageBreak/><w:t>丁</w:t></w:r></w:p>',
    );
    const doc = await openDocument(
      await result(
        { kind: 'pages', firstNumberedPage: 3, firstNumber: 8, header: '', footer: '' },
        file,
      ),
    );
    expect(doc.paragraphs.map(paragraphText)).toEqual(['甲\n乙', '丙', '丁']);
    expect(all(doc.body, 'sectPr')).toHaveLength(2);
    expect(all(doc.body, 'b')).toHaveLength(2);
    expect(attr(all(doc.body, 'pgNumType')[0], 'start')).toBe('8');
  });

  it('多节和奇偶页连续编号，授权替换后首节不再显示旧页脚', async () => {
    const section =
      '<w:sectPr><w:footerReference xmlns:r="' +
      R +
      '" w:type="default" r:id="rIdOld"/></w:sectPr>';
    const file = await sample(
      p('第一页', section) + p('第二页', '<w:sectPr><w:titlePg/></w:sectPr>') + p('第三页'),
      '页码.docx',
      { 'word/settings.xml': `<w:settings xmlns:w="${W}"><w:evenAndOddHeaders/></w:settings>` },
      '<w:sectPr><w:pgNumType w:start="12"/></w:sectPr>',
    );
    const doc = await openDocument(
      await result(
        {
          kind: 'pages',
          firstNumberedPage: 2,
          firstNumber: 5,
          header: '测试',
          footer: '保密',
          replaceExisting: true,
        },
        file,
      ),
    );
    const sections = all(doc.body, 'sectPr');
    expect(sections.map((s) => all(s, 'footerReference').length)).toEqual([0, 3, 2]);
    expect(sections.map((s) => all(s, 'headerReference').length)).toEqual([0, 3, 2]);
    expect(sections.map((s) => attr(child(s, 'pgNumType'), 'start'))).toEqual(['', '5', '']);
    const second = await openDocument(
      await result(
        {
          kind: 'pages',
          firstNumberedPage: 1,
          firstNumber: 1,
          header: '新页眉',
          footer: '',
          replaceExisting: true,
        },
        doc.source,
      ),
    );
    expect(all(second.body, 'footerReference')).toHaveLength(7);
    const rels = parseXml(await second.zip.file(relationsPath)!.async('string'));
    expect(new Set(all(rels, 'Relationship', REL).map((r) => r.getAttribute('Id'))).size).toBe(4);
  });

  it('启用本机 Word 时仅提交分页参数或包含目录域的副本，核验返回 DOCX', async () => {
    const file = await sample(p('一、标题') + p('正文'));
    const post = vi.fn(
      async (_url: string, init: RequestInit) =>
        new Response(init.body, { headers: { 'X-Office-Helper': 'local-file' } }),
    );
    vi.stubGlobal('fetch', post);
    const settings = { firstNumberedPage: 2, firstNumber: 3, header: '参考', footer: '办公室' };
    await result({ kind: 'pages', ...settings, useWord: true }, file);
    const toc = await openDocument(await result({ kind: 'contents', mode: 'word' }, file));
    expect(post.mock.calls.map(([url]) => url)).toEqual([
      '/local-office/pages',
      '/local-office/contents',
    ]);
    const headers = new Headers(post.mock.calls[0]![1].headers);
    expect(JSON.parse(decodeURIComponent(headers.get('X-Page-Settings')!))).toEqual(settings);
    expect(all(toc.body, 'instrText')[0]?.textContent).toContain('TOC ');
    vi.stubGlobal(
      'fetch',
      async () => new Response('bad', { headers: { 'X-Office-Helper': 'local-file' } }),
    );
    await expect(result({ kind: 'contents', mode: 'word' }, file)).rejects.toThrow();
  });
});

const wpNs = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const aNs = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const picNs = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const drawing = (kind: 'anchor' | 'inline') =>
  `<w:drawing xmlns:wp="${wpNs}" xmlns:pic="${picNs}" xmlns:a="${aNs}" xmlns:r="${R}"><wp:${kind}>${kind === 'anchor' ? '<wp:positionH relativeFrom="page"><wp:posOffset>53</wp:posOffset></wp:positionH>' : ''}<wp:extent cx="900" cy="300"/><wp:docPr id="1" name="图片"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rIdImg"/></pic:blipFill><pic:spPr><a:xfrm><a:ext cx="900" cy="300"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:${kind}></w:drawing>`;

describe('复杂图表和带资源的章节', () => {
  it('处理混排浮动和嵌入图片、浮动嵌套表格，重复执行题注无重复，保留原单元格合并', async () => {
    const mixed = `<w:p><w:r><w:t>正文</w:t>${drawing('anchor')}${drawing('inline')}</w:r></w:p>`;
    const nested = `<w:tbl><w:tblPr><w:tblpPr w:tblpX="80"/></w:tblPr><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${table}${p('外表格')}</w:tc></w:tr></w:tbl>`;
    const action = {
      kind: 'layout',
      imageWidthMm: 90,
      centerImages: true,
      caption: '图',
      tableWidthPercent: 80,
      tableAlign: 'center',
    } as const;
    const doc = await openDocument(
      await result(action, await result(action, await sample(mixed + nested))),
    );
    expect(doc.paragraphs.map(paragraphText)).toEqual([
      '正文',
      '图 1',
      '图 2',
      '表格文字',
      '外表格',
    ]);
    expect(all(doc.body, 'extent', wpNs).map((node) => node.getAttribute('cy'))).toEqual([
      '1080000',
      '1080000',
    ]);
    expect(all(doc.body, 'align', wpNs)[0]!.textContent).toBe('center');
    expect(all(doc.body, 'posOffset', wpNs)).toHaveLength(0);
    expect(all(doc.body, 'tblW').map((node) => attr(node, 'w'))).toEqual(['4000', '4000']);
    expect(attr(all(doc.body, 'gridSpan')[0])).toBe('2');
    expect(attr(all(doc.body, 'tblpPr')[0], 'tblpXSpec')).toBe('center');
  });

  async function richSample(name: string, color: string) {
    const body =
      p(`${name}章`, '<w:outlineLvl w:val="0"/>') +
      p(`${name}列表`, '<w:pStyle w:val="Step"/>') +
      `<w:p><w:r>${drawing('inline')}</w:r></w:p>`;
    const doc = await sample(
      body,
      `${name}.docx`,
      {
        [relationsPath]: `<Relationships xmlns="${REL}"><Relationship Id="rIdImg" Type="${R}/image" Target="media/image1.png"/><Relationship Id="rIdHdr" Type="${R}/header" Target="header1.xml"/><Relationship Id="rIdNum" Type="${R}/numbering" Target="numbering.xml"/><Relationship Id="rIdStyle" Type="${R}/styles" Target="styles.xml"/></Relationships>`,
        'word/media/image1.png': `正文图${name}`,
        'word/media/image2.png': `页眉图${name}`,
        'word/header1.xml': `<w:hdr xmlns:w="${W}">${p(`页眉${name}`)}<w:p><w:r>${drawing('inline')}</w:r></w:p></w:hdr>`,
        'word/_rels/header1.xml.rels': `<Relationships xmlns="${REL}"><Relationship Id="rIdImg" Type="${R}/image" Target="media/image2.png"/></Relationships>`,
        'word/styles.xml': `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Step"><w:name w:val="Step"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr><w:rPr><w:color w:val="${color}"/></w:rPr></w:style></w:styles>`,
        'word/numbering.xml': `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:pStyle w:val="Step"/><w:lvlText w:val="${name}%1"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
      },
      `<w:sectPr><w:headerReference xmlns:r="${R}" w:type="default" r:id="rIdHdr"/><w:pgSz w:w="10000"/></w:sectPr>`,
    );
    const zip = await JSZip.loadAsync(doc.bytes);
    const types = await zip.file(typesPath)!.async('string');
    zip.file(
      typesPath,
      types.replace(
        '</Types>',
        `<Default Extension="png" ContentType="image/png"/><Override PartName="/word/header1.xml" ContentType="${wordMime}.header+xml"/></Types>`,
      ),
    );
    return { name: doc.name, bytes: await zip.generateAsync({ type: 'uint8array' }) };
  }

  it('普通页眉与奇偶页页眉混合合并后，每节都能读取各自的偶数页页眉', async () => {
    const first = await richSample('甲', '000000');
    const second = await richSample('乙', '222222');
    const doc = await openDocument(second);
    doc.zip.file(
      'word/settings.xml',
      `<w:settings xmlns:w="${W}"><w:evenAndOddHeaders/></w:settings>`,
      { createFolders: false },
    );
    const merged = await openDocument(
      await result({ kind: 'merge' }, first, { ...second, bytes: await saveDocument(doc) }),
    );
    const settings = parseXml(await merged.zip.file('word/settings.xml')!.async('string'));
    expect(attr(all(settings, 'evenAndOddHeaders')[0])).toBe('1');
    const headers = all(merged.body, 'sectPr').map((section) => all(section, 'headerReference'));
    for (const refs of headers)
      expect(refs.map((ref) => attr(ref, 'type'))).toEqual(['default', 'even']);
    const [a, b] = headers.map((refs) => refs.map((ref) => ref.getAttributeNS(R, 'id')));
    expect(a![0]).toBe(a![1]);
    expect(b![0]).not.toBe(b![1]);
    expect(a![0]).not.toBe(b![1]);
  });

  it('合并两份同名图片、页眉、编号、样式并重新分章，部件与各自的引用一一对应', async () => {
    const a = await richSample('甲', '123456');
    const b = await richSample('乙', 'abcdef');
    const merged = await result({ kind: 'merge' }, a, b);
    const doc = await openDocument(merged);
    expect(all(doc.body, 'sectPr')).toHaveLength(2);
    expect(all(doc.body, 'docPr', wpNs).map((node) => node.getAttribute('id'))).toEqual(['1', '2']);
    const ids = doc.paragraphs
      .filter((node) => paragraphText(node).endsWith('列表'))
      .map((node) => paragraphStyle(doc, child(node, 'pPr')).numId);
    expect(ids).toEqual(['1', '2']);
    const numbering = parseXml(await doc.zip.file('word/numbering.xml')!.async('string'));
    expect(all(numbering, 'abstractNumId').map((node) => attr(node))).toEqual(['0', '1']);
    expect(all(numbering, 'pStyle').map((node) => attr(node))).toEqual(['Step', 'OH2_Step']);
    const split = await JSZip.loadAsync((await result({ kind: 'split', level: 1 }, merged)).bytes);
    expect(Object.keys(split.files)).toEqual(['01-甲章.docx', '02-乙章.docx']);
    for (const [name, file] of Object.entries(split.files)) {
      const chapter = await openDocument({ name, bytes: await file.async('uint8array') });
      const label = name.includes('甲') ? '甲' : '乙';
      expect(all(chapter.body, 'sectPr')).toHaveLength(1);
      const images = await Promise.all(
        chapter.zip.file(/\.png$/u).map((item) => item.async('string')),
      );
      expect(images.sort()).toEqual([`正文图${label}`, `页眉图${label}`].sort());
      const header = chapter.zip.file(/header1\.xml$/u);
      expect(header).toHaveLength(1);
      expect(await header[0]!.async('string')).toContain(`页眉${label}`);
      const refs = parseXml(await chapter.zip.file(relationsPath)!.async('string'));
      const ids = new Set(all(refs, 'Relationship', REL).map((rel) => rel.getAttribute('Id')));
      expect(ids.has(all(chapter.body, 'headerReference')[0]!.getAttributeNS(R, 'id'))).toBe(true);
      expect(ids.has(all(chapter.body, 'blip', aNs)[0]!.getAttributeNS(R, 'embed'))).toBe(true);
    }
  });
});
