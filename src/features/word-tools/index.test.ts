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

  it('仅在实际使用编号样式时阻止合并与拆分，按源文档和合并后的样式检查', async () => {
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
    await expect(result({ kind: 'merge' }, plain, sameId)).rejects.toThrow(/编号列表/);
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
