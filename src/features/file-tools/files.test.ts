import { read, utils, write } from '@e965/xlsx';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { PDFDocument } from 'pdf-lib';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { readBidEvidenceFile } from '../bid-checklist/materials';
import { documentRows } from './document-rows';
import { layoutText, maskKinds, maskSensitive, pageNumbers, renamedFile } from './layout';
import { arrangePdf, packageFiles, pagesToXlsx } from './outputs';
import { addPdfText } from './pdf-text';
import { readLocalFile } from './reader';

describe('文字识别后的整理与脱敏', () => {
  it('按行高归并倾斜的文字并分列，忽略空白和无效坐标', () => {
    const box = { width: 22, height: 12 };
    expect(
      layoutText([
        { ...box, x: 100, y: 12, text: '编号' },
        { ...box, x: 3, y: 10, text: '姓名' },
        { ...box, x: 106, y: 25, text: '0101' },
        { ...box, x: 3, y: 25, text: '甲' },
        { ...box, x: NaN, y: 25, text: '不显示' },
        { ...box, x: 50, y: 13, text: ' ' },
      ]),
    ).toBe('姓名\t编号\n甲\t0101');
  });
  it.each([
    ['+8613800000000', '+86138****0000'],
    ['１３８００００００００', '１３８****００００'],
    ['0086 138-0000-0000', '0086 138-****-0000'],
    ['110105 19491231 002X', '1101** ******** 002X'],
    ['4111 1111 1111 1111 8人', '4111 **** **** 1111 8人'],
    ['6222 1234 5678 1234 567', '6222 **** **** ***4 567'],
  ])('完整匹配 %s 并保留分组与相邻文字', (source, expected) => {
    expect(maskSensitive(source, maskKinds)).toEqual({ text: expected, count: 1 });
  });
  it('区分合法身份证与同长度银行卡，选区不能截断号码', () => {
    const id = '110105194912310011';
    expect(maskSensitive(id, ['银行卡'])).toEqual({ text: id, count: 0 });
    const text = '甲\n13800000000\n13900000000';
    expect(maskSensitive(text, ['手机号'], 2, 12)).toEqual({ text, count: 0 });
    expect(maskSensitive(text, ['手机号'], 2, 13, true).text).toBe('甲\n***********\n13900000000');
    expect(() => maskSensitive(text, ['手机号'], 2, 2)).toThrow('选择');
  });
  it('命名按日期、序号或首行展开，清理 Windows 路径并处理重名', () => {
    const used = new Set<string>();
    const file = new File(['正文'], '报告.txt', { lastModified: new Date(2026, 1, 2).getTime() });
    expect(renamedFile(file, '{日期}-{编号}-{原名}', 0, '', used)).toBe('2026-02-02-001-报告.txt');
    expect(renamedFile(file, '{内容}', 0, '\nA/B\n正文', used)).toBe('A_B.txt');
    expect(renamedFile(file, 'a_b', 1, '', used)).toBe('a_b (2).txt');
    expect(renamedFile(file, 'CON', 2, '', used)).toBe('_CON.txt');
    expect(() => renamedFile(file, '{未知}', 1, '', used)).toThrow('命名规则');
    expect(() => renamedFile(file, '{内容}', 1, '', used)).toThrow('首行');
  });
});

describe('编辑后导出文本单元格', () => {
  it('CSV 引号内的逗号、换行、制表符和反斜杠回读准确，编辑后链接及公式样式的文字仅作为文字', async () => {
    const csv = '字段,字段,备注\r\n"a,b","甲\n乙\t丙","C:\\name"\r\n001,13800000000,=1+2';
    const [page] = await readLocalFile(new File([csv], '带引号.csv'));
    const edited = { ...page!, text: maskSensitive(page!.text, ['手机号']).text };
    const book = read(await (await pagesToXlsx([edited])).arrayBuffer());
    const sheet = book.Sheets[book.SheetNames[0]!]!;
    expect(utils.sheet_to_json(sheet, { header: 1 })).toEqual([
      ['字段', '字段', '备注'],
      ['a,b', '甲\n乙\t丙', 'C:\\name'],
      ['001', '138****0000', '=1+2'],
    ]);
    expect(sheet.C3.f).toBeUndefined();
    expect(JSON.stringify(sheet)).not.toContain('13800000000');
  });
  it('按扩展名解析带 BOM 的 TSV 和空表头，并拒绝损坏的输入', async () => {
    const rows = await readLocalFile(new File(['\ufeff\t字段\n甲\t乙,丙'], '记录.tsv'));
    expect(rows[0]?.text).toBe('\t字段\n甲\t乙,丙');
    await expect(readLocalFile(new File(['"未闭合'], 'a.csv'))).rejects.toThrow('引号');
    await expect(readLocalFile(new File(['随意内容'], 'x.xlsx'))).rejects.toThrow('XLSX');
    await expect(readLocalFile(new File(['broken ZIP'], '坏文件.docx'))).rejects.toThrow(
      'DOCX 无法解压',
    );
    await expect(readLocalFile(new File(['内容'], 'a.exe'))).rejects.toThrow('请选择');
    await expect(readLocalFile(new File(['图片'], 'a.png'), '', 'off')).rejects.toThrow('开启');
  });
  it('过滤隐藏工作表、隐藏行列和隐藏值，保留原数值精度、日期及前导零', async () => {
    const book = utils.book_new();
    const data = utils.aoa_to_sheet([[123.456, '隐藏列', 12, 45292, 3388], ['隐藏行']]);
    data.A1.z = '0.00';
    data.C1.z = '0000';
    data.D1.z = 'yyyy-mm-dd';
    data.E1.z = ';;;';
    data['!cols'] = [{}, { hidden: true }];
    data['!rows'] = [{}, { hidden: true }];
    utils.book_append_sheet(book, data, '清单');
    utils.book_append_sheet(book, utils.aoa_to_sheet([['不输出']]), '隐藏表');
    utils.book_set_sheet_visibility(book, '隐藏表', 2);
    const pages = await readLocalFile(
      new File([write(book, { type: 'array', bookType: 'xlsx', cellStyles: true })], '清单.xlsx'),
    );
    expect(pages).toEqual([{ label: '清单', table: true, text: '123.456\t0012\t2024-01-01\t' }]);
  });
});

describe('DOCX 转 PDF 的正文与表格', () => {
  afterEach(() => vi.unstubAllGlobals());
  const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const row = (...cells: string[]) =>
    `<w:tr>${cells.map((value) => `<w:tc>${value}</w:tc>`).join('')}</w:tr>`;
  const grid = `<w:tbl>${row(p('编号'), p('说明'))}${row(p('001'), p('') + p('甲') + p('乙'))}</w:tbl>`;
  async function source(body: string) {
    vi.stubGlobal('DOMParser', DOMParser);
    vi.stubGlobal('Node', { ELEMENT_NODE: 1 });
    const archive = new JSZip();
    archive.file(
      'word/document.xml',
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document>`,
    );
    return new File([await archive.generateAsync({ type: 'arraybuffer' })], '材料.docx');
  }
  it('保留正文、两张相邻表和单元格内的空段，标书行号仍按原文计算', async () => {
    const file = await source(p('标题') + grid + grid + p('落款'));
    const expected = [
      { cells: ['编号', '说明'], table: true, first: true },
      { cells: ['001', '\n甲\n乙'], table: true, first: false },
    ];
    expect(await documentRows(file)).toEqual([
      { cells: ['标题'] },
      ...expected,
      ...expected,
      { cells: ['落款'] },
    ]);
    expect((await readBidEvidenceFile(file)).text).toBe(
      '标题\n编号\n说明\n001\n\n甲\n乙\n编号\n说明\n001\n\n甲\n乙\n落款',
    );
  });
  it('合并单元格、嵌套、行宽不一和超宽表逐段保留，避免数据错列或重复', async () => {
    const merged = `<w:tbl>${row('<w:tcPr><w:gridSpan w:val="2"/></w:tcPr>' + p('合并'), p('总价'))}</w:tbl>`;
    const nested = `<w:tbl>${row(p('外层') + grid, p('末列'))}</w:tbl>`;
    const irregular = `<w:tbl>${row(p('首行'))}${row(p('甲'), p('乙'))}</w:tbl>`;
    const wide = `<w:tbl>${row(...Array.from({ length: 9 }, (_, i) => p(String(i))))}</w:tbl>`;
    const file = await source(merged + nested + irregular + wide);
    const text = (await readBidEvidenceFile(file)).text;
    expect(await documentRows(file)).toEqual(text.split('\n').map((value) => ({ cells: [value] })));
  });
});

describe('PDF 页码、合并和拆分', () => {
  it('本机文字层跨字体子集后仍能搜索、分列，重排页面保留中文和扩展字符', async () => {
    const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs');
    const pdf = await PDFDocument.create();
    const page = pdf.addPage([595, 842]);
    const rows = Array.from({ length: 10 }, (_, row) =>
      Array.from({ length: 30 }, (_, i) => String.fromCodePoint(0x4e00 + row * 30 + i)).join(''),
    );
    const lines = [
      { x: 10, baseline: 40, text: '编号 001' },
      { x: 320, baseline: 40, text: '金额 123.45 元' },
      ...rows.map((text, i) => ({ x: 10, baseline: 90 + i * 40, text })),
      { x: 10, baseline: 500, text: '复核𠮷' },
    ];
    const measure = (text: string) =>
      Array.from(text).reduce((sum, char) => sum + (char === ' ' ? 5 : 20), 0);
    addPdfText({ page, left: 5, top: 830, scale: 0.5 }, lines, measure, 20);
    const original = new File([new Uint8Array(await pdf.save())], '中英混排.pdf');
    const { output } = await arrangePdf([{ file: original, pages: '1,1' }], false);
    const job = getDocument({ data: await output.blob.arrayBuffer(), isEvalSupported: false });
    try {
      const result = await job.promise;
      for (const n of [1, 2]) {
        const content = await (await result.getPage(n)).getTextContent();
        const boxes = content.items.flatMap((item) =>
          'str' in item
            ? [
                {
                  x: item.transform[4],
                  y: -item.transform[5],
                  width: item.width,
                  height: item.height,
                  text: item.str,
                },
              ]
            : [],
        );
        expect(layoutText(boxes)).toBe(['编号 001\t金额 123.45 元', ...rows, '复核𠮷'].join('\n'));
      }
    } finally {
      await job.destroy();
    }
  });
  it('保留倒序和重复，限制页码和工作量', () => {
    expect(pageNumbers('3至1， 2', 3)).toEqual([3, 2, 1, 2]);
    expect(pageNumbers('', 2)).toEqual([1, 2]);
    for (const bad of ['-1', '0', '2,', '4', '1-4', '一'])
      expect(() => pageNumbers(bad, 3)).toThrow();
    expect(() => pageNumbers('1-3,1', 3, 3)).toThrow('最多');
  });
  async function file(widths: number[], form = false) {
    const pdf = await PDFDocument.create();
    widths.forEach((width) => pdf.addPage([width, 300]));
    if (form) pdf.getForm().createTextField('name').addToPage(pdf.getPage(0));
    return new File([new Uint8Array(await pdf.save())], '材料.pdf');
  }
  it('真实 PDF 合并和逐页 ZIP 拆分后各页宽度符合指定顺序', async () => {
    const inputs = [
      { file: await file([210, 220]), pages: '2,1,2' },
      { file: await file([230]), pages: '' },
    ];
    const merged = await arrangePdf(inputs, false);
    const result = await PDFDocument.load(await merged.output.blob.arrayBuffer());
    expect(result.getPages().map((page) => page.getWidth())).toEqual([220, 210, 220, 230]);
    const split = await arrangePdf(inputs, true);
    const archive = await JSZip.loadAsync(await split.output.blob.arrayBuffer(), {
      checkCRC32: true,
    });
    const widths = [];
    for (const part of Object.values(archive.files)) {
      const single = await PDFDocument.load(await part.async('uint8array'));
      expect(single.getPageCount()).toBe(1);
      widths.push(single.getPage(0).getWidth());
    }
    expect(widths).toEqual([220, 210, 220, 230]);
  });
  it('对包含交互表单、损坏页面和重名压缩项给出提示', async () => {
    const form = await file([200], true);
    for (const split of [true, false])
      await expect(arrangePdf([{ file: form, pages: '' }], split)).rejects.toThrow('交互表单');
    await expect(
      arrangePdf([{ file: new File(['无效'], 'a.pdf'), pages: '' }], false),
    ).rejects.toThrow('损坏');
    const item = { name: 'a.pdf', blob: form };
    await expect(packageFiles([item, item], 'a.zip')).rejects.toThrow('冲突');
  });
});

describe('本机识别组件不可用时', () => {
  afterEach(() => {
    vi.doUnmock('tesseract.js');
    vi.unstubAllGlobals();
  });
  it('语言加载只向错误回调报告失败也会解除等待，并释放迟到的引擎', async () => {
    const terminate = vi.fn();
    vi.stubGlobal('window', { location: { href: 'http://localhost/' } });
    vi.stubGlobal('document', {
      createElement: () => ({ getContext: () => ({ fillRect: vi.fn(), drawImage: vi.fn() }) }),
    });
    vi.stubGlobal('createImageBitmap', async () => ({ width: 20, height: 20, close: vi.fn() }));
    vi.doMock('tesseract.js', () => ({
      createWorker: async (
        _languages: unknown,
        _mode: unknown,
        options: { errorHandler: (reason: string) => void },
      ) => {
        options.errorHandler('loadLanguage failed');
        return { terminate };
      },
    }));
    await expect(readLocalFile(new File(['样例'], '失败.png'))).rejects.toThrow('本地文字识别失败');
    expect(terminate).toHaveBeenCalledOnce();
  });
});
