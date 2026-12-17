import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { OfficeAdapter } from './adapter';
import {
  createBodyOoxmlDiagnosticCapture,
  MAX_BODY_OOXML_DIAGNOSTIC_DEPTH,
  MAX_BODY_OOXML_DIAGNOSTIC_LENGTH,
  MAX_BODY_OOXML_DIAGNOSTIC_NODES,
  summarizeBodyOoxml,
} from './body-ooxml-diagnostic';
import { installXmlDom, PKG, W } from './heading-ooxml.test-support';

const mainPart = (body: string) =>
  `<pkg:part pkg:name="/word/document.xml"><pkg:xmlData><w:document><w:body>${body}</w:body></w:document></pkg:xmlData></pkg:part>`;
const packageXml = (body: string) =>
  `<pkg:package xmlns:pkg="${PKG}" xmlns:w="${W}">${mainPart(body)}</pkg:package>`;
const rowMargins =
  '<w:tblPrEx><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPrEx>';
const table = `<w:tbl><w:tr>${rowMargins}<w:tc><w:p><w:r><w:t>private body</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;

beforeEach(() => installXmlDom());
afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
  vi.restoreAllMocks();
});

describe('只读正文 OOXML 的有界观察', () => {
  it('识别首表首行真实的行级边距，且统计其他表格中的同行属性', () => {
    const result = summarizeBodyOoxml(packageXml(`<w:p/>${table}${table}`));
    expect(result).toMatchObject({
      source: 'Body.getOoxml',
      status: 'parsed',
      tableCount: 2,
      rowExceptionCount: 2,
      rowCellMarginCount: 2,
      firstTable: {
        directRowCount: 1,
        firstRow: {
          exceptionCount: 1,
          cellMarginCount: 1,
          top: { count: 1, width: 0, type: 'dxa' },
          bottom: { count: 1, width: 0, type: 'dxa' },
        },
      },
    });
    expect(result.nodeCount).toBeGreaterThan(0);
    expect(JSON.stringify(result)).not.toContain('private body');
    expect(JSON.stringify(result).length).toBeLessThan(2048);
  });

  it('区分没有表格、没有直接行以及确实没有行级边距', () => {
    expect(summarizeBodyOoxml(packageXml('<w:p/>'))).toMatchObject({
      status: 'parsed',
      tableCount: 0,
      firstTable: null,
    });
    expect(summarizeBodyOoxml(packageXml('<w:tbl/>')).firstTable).toEqual({
      directRowCount: 0,
      firstRow: null,
    });
    expect(summarizeBodyOoxml(packageXml('<w:tbl><w:tr/></w:tbl>')).firstTable).toEqual({
      directRowCount: 1,
      firstRow: {
        exceptionCount: 0,
        cellMarginCount: 0,
        top: { count: 0, width: null, type: 'absent' },
        bottom: { count: 0, width: null, type: 'absent' },
      },
    });
  });

  it('按命名空间而非前缀识别原始 XML，并保留 prolog、BOM 及 CRLF 原串', () => {
    const xml =
      '\uFEFF<?xml version="1.0"?>\r\n<?mso-application progid="Word.Document"?>\r\n' +
      packageXml(table)
        .replaceAll('pkg:', 'opc:')
        .replaceAll('xmlns:pkg=', 'xmlns:opc=')
        .replaceAll('w:', 'doc:')
        .replaceAll('xmlns:w=', 'xmlns:doc=');
    const capture = createBodyOoxmlDiagnosticCapture(xml);
    expect(capture.summary.status).toBe('parsed');
    expect(capture.summary.firstTable?.firstRow?.top.width).toBe(0);
    expect(capture.rawOoxml).toBe(xml);
    expect(capture.summary.xmlLength).toBe(xml.length);
    expect(capture.capturedAt).toMatch(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$/u);
  });

  it('不把错误命名空间或嵌套在单元格中的同名属性算作行的直接属性', () => {
    const xml = packageXml(
      `<w:tbl><w:tr><w:tblPrEx xmlns:w="urn:private-namespace"><w:tblCellMar/></w:tblPrEx><w:tc>${rowMargins}<w:tbl><w:tr>${rowMargins}</w:tr></w:tbl></w:tc></w:tr></w:tbl>`,
    );
    const result = summarizeBodyOoxml(xml);
    expect(result).toMatchObject({
      status: 'parsed',
      tableCount: 2,
      rowExceptionCount: 1,
      rowCellMarginCount: 1,
      firstTable: { directRowCount: 1, firstRow: { exceptionCount: 0, cellMarginCount: 0 } },
    });
    expect(JSON.stringify(result)).not.toContain('private-namespace');
  });

  it('边距异常值只输出固定分类；重复边不猜测取值', () => {
    const xml = packageXml(
      '<w:tbl><w:tr><w:tblPrEx><w:tblCellMar><w:top w:w="private-number" w:type="private-type"/><w:bottom w:w="9999999" w:type="dxa"/><w:bottom w:w="1" w:type="dxa"/></w:tblCellMar></w:tblPrEx></w:tr></w:tbl>',
    );
    const summary = summarizeBodyOoxml(xml);
    expect(summary.firstTable?.firstRow).toMatchObject({
      top: { count: 1, width: null, type: 'other' },
      bottom: { count: 2, width: null, type: 'ambiguous' },
    });
    expect(JSON.stringify(summary)).not.toContain('private-');
  });

  it.each(['-1', '9999999', '１', ''])('不输出非有界整数边距 %s', (width) => {
    const xml = packageXml(table.replace('w:w="0"', `w:w="${width}"`));
    expect(summarizeBodyOoxml(xml).firstTable?.firstRow?.top.width).toBeNull();
  });

  it.each([
    [
      '重复主部件',
      `<pkg:package xmlns:pkg="${PKG}" xmlns:w="${W}">${mainPart(table)}${mainPart(table)}</pkg:package>`,
    ],
    ['缺少主部件', `<pkg:package xmlns:pkg="${PKG}"/>`],
    ['错误包命名空间', packageXml(table).replace(PKG, 'urn:private-package')],
    ['错误正文命名空间', packageXml(table).replace(W, 'urn:private-word')],
    ['重复正文', packageXml(table).replace('</w:document>', '<w:body/></w:document>')],
    ['重复 XML 数据', packageXml(table).replace('</pkg:part>', '<pkg:xmlData/></pkg:part>')],
    ['非包根节点', `<w:document xmlns:w="${W}"><w:body/></w:document>`],
  ])('将%s标为不支持，仍保留有界原始返回供独立审查', (_label, xml) => {
    const capture = createBodyOoxmlDiagnosticCapture(xml);
    expect(capture.summary).toMatchObject({ status: 'unsupported-package', tableCount: null });
    expect(capture.rawOoxml).toBe(xml);
  });

  it('不把解析失败、空返回或缺少解析器当作没有表格', () => {
    expect(summarizeBodyOoxml('<private-malformed>')).toMatchObject({
      status: 'invalid-xml',
      tableCount: null,
    });
    expect(summarizeBodyOoxml(' \r\n')).toMatchObject({ status: 'empty', tableCount: null });
    vi.stubGlobal('DOMParser', undefined);
    expect(summarizeBodyOoxml(packageXml(table))).toMatchObject({
      status: 'parser-unavailable',
      tableCount: null,
    });
  });

  it.each([
    '<!DOCTYPE pkg:package SYSTEM "https://private.test/file">',
    '<!ENTITY private "private body">',
    '<?private processing-instruction?>',
  ])('在解析前拒绝 DTD、实体或额外 PI，避免内容进入诊断 %s', (prefix) => {
    const parser = vi.fn();
    vi.stubGlobal('DOMParser', parser);
    const summary = summarizeBodyOoxml(prefix + packageXml(table));
    expect(summary.status).toBe('invalid-xml');
    expect(parser).not.toHaveBeenCalled();
    expect(JSON.stringify(summary)).not.toContain('private');
  });

  it('字符数超限时不解析或保留原始内容，摘要仍有界', () => {
    const parser = vi.fn();
    vi.stubGlobal('DOMParser', parser);
    const capture = createBodyOoxmlDiagnosticCapture(
      'x'.repeat(MAX_BODY_OOXML_DIAGNOSTIC_LENGTH + 1),
    );
    expect(capture).toMatchObject({ summary: { status: 'xml-limit' }, rawOoxml: null });
    expect(parser).not.toHaveBeenCalled();
    expect(JSON.stringify(capture).length).toBeLessThan(2048);
  });

  it('深度和节点数超限时停止结构扫描并保留未知计数', () => {
    const depth = MAX_BODY_OOXML_DIAGNOSTIC_DEPTH + 1;
    const deep = packageXml('<w:p>'.repeat(depth) + '</w:p>'.repeat(depth));
    const wide = packageXml('<w:p/>'.repeat(MAX_BODY_OOXML_DIAGNOSTIC_NODES));
    for (const xml of [deep, wide]) {
      expect(summarizeBodyOoxml(xml)).toMatchObject({
        status: 'structure-limit',
        tableCount: null,
        firstTable: null,
      });
    }
  });

  it('解析器异常文字不会进入摘要', () => {
    vi.stubGlobal(
      'DOMParser',
      class {
        parseFromString() {
          throw new Error('private XML and C:\\private\\file.docx');
        }
      },
    );
    const summary = summarizeBodyOoxml(packageXml(table));
    expect(summary.status).toBe('invalid-xml');
    expect(JSON.stringify(summary)).not.toContain('private');
  });
});

function setupCapture(xml: string) {
  const result = { value: '' };
  const getOoxml = vi.fn(() => result);
  const context = {
    document: Object.freeze({ body: Object.freeze({ getOoxml }) }),
    sync: vi.fn(async () => {
      result.value = xml;
    }),
  };
  const run = vi.fn(async (callback: (context: Word.RequestContext) => Promise<unknown>) =>
    callback(context as unknown as Word.RequestContext),
  );
  vi.stubGlobal('Word', { run });
  const host = new OfficeAdapter('text');
  return { host, run, getOoxml, context, result };
}

describe('Office Word 的独立 DEV 采集入口', () => {
  it('只调用 Body.getOoxml 和 sync，等待原生返回后保留原串，不调用选区或写入链', async () => {
    vi.stubEnv('DEV', true);
    const xml = packageXml(table);
    const { host, run, getOoxml, context } = setupCapture(xml);
    const readSelection = vi.spyOn(host, 'readSelection');
    const apply = vi.spyOn(host, 'apply');
    const undo = vi.spyOn(host, 'undo');
    const capture = await host.captureWordBodyOoxmlDiagnostic();
    expect(capture.rawOoxml).toBe(xml);
    expect(capture.summary.status).toBe('parsed');
    expect(run).toHaveBeenCalledOnce();
    expect(getOoxml).toHaveBeenCalledOnce();
    expect(context.sync).toHaveBeenCalledOnce();
    expect(readSelection).not.toHaveBeenCalled();
    expect(apply).not.toHaveBeenCalled();
    expect(undo).not.toHaveBeenCalled();
  });

  it.each(['production', 'excel', 'other-host'] as const)(
    '%s 条件下在访问宿主前拒绝',
    async (mode) => {
      vi.stubEnv('DEV', mode !== 'production');
      const { host: word, run, getOoxml } = setupCapture(packageXml(table));
      const host = mode === 'excel' ? new OfficeAdapter('sheet') : word;
      if (mode === 'other-host') host.info.id = 'mock';
      await expect(host.captureWordBodyOoxmlDiagnostic()).rejects.toMatchObject({
        code: 'UNAVAILABLE',
      });
      expect(run).not.toHaveBeenCalled();
      expect(getOoxml).not.toHaveBeenCalled();
    },
  );

  it('原生失败一律返回固定错误，不泄露异常内容', async () => {
    vi.stubEnv('DEV', true);
    const { host, context } = setupCapture(packageXml(table));
    context.sync.mockRejectedValueOnce(new Error('private document XML'));
    await expect(host.captureWordBodyOoxmlDiagnostic()).rejects.toMatchObject({
      code: 'UNAVAILABLE',
      message: '只读正文 OOXML 采集未完成，本次采集未执行写入。',
    });
  });

  it('已释放的适配器不再访问宿主', async () => {
    vi.stubEnv('DEV', true);
    const { host, run } = setupCapture(packageXml(table));
    host.dispose();
    await expect(host.captureWordBodyOoxmlDiagnostic()).rejects.toMatchObject({
      code: 'EXPIRED_TASK',
    });
    expect(run).not.toHaveBeenCalled();
  });
});
