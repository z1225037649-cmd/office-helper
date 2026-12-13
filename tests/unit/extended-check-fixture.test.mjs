import { afterAll, describe, expect, it, vi } from 'vitest';
import { mkdtemp, mkdir, readFile, writeFile, readdir, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, dirname, basename, resolve } from 'node:path';
import JSZip from 'jszip';
import { runInNewContext } from 'node:vm';
import {
  matrices,
  createWpsExtendedEntryMiddleware,
  prepareExtendedCheck,
  rows,
  verifyOutput,
  wpsBootstrap,
} from '../../scripts/prepare-extended-check.mjs';
import {
  assertExtendedConfig,
  extendedRows,
  fixtureText,
  outputName,
} from '../../src/dev/extended-check-spec';

const temporary = [];
async function setup() {
  const root = await mkdtemp(join(tmpdir(), 'office-helper-extended-'));
  temporary.push(root);
  await mkdir(join(root, 'manifests/office'), { recursive: true });
  await mkdir(join(root, '.local'));
  await writeFile(join(root, '.local/native-token'), 'a'.repeat(48));
  await writeFile(
    join(root, 'manifests/office/manifest.xml'),
    await readFile('manifests/office/manifest.xml'),
  );
  return root;
}

// Simulate native XLSX serialization without connecting to a host or using real run files.
async function sharedStringCopy(source, config) {
  const zip = await JSZip.loadAsync(source);
  const part = 'xl/worksheets/sheet2.xml';
  let sheet = await zip.file(part).async('string');
  for (const [index, address] of ['A1', 'B1', 'C1'].entries())
    sheet = sheet.replace(
      new RegExp(`<c r="${address}"[^>]*>.*?</c>`, 'u'),
      `<c r="${address}" t="s"><v>${index}</v></c>`,
    );
  zip.file(part, sheet);
  zip.file(
    'xl/sharedStrings.xml',
    `<?xml version="1.0"?><sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="4" uniqueCount="4"><si><t>OFFICE_HELPER_EXTENDED_SECOND_SHEET</t></si><si><t>${config.run}</t></si><si><t>${config.matrix}</t></si><si><t>wrong</t></si></sst>`,
  );
  zip.file(
    'xl/_rels/workbook.xml.rels',
    (await zip.file('xl/_rels/workbook.xml.rels').async('string')).replace(
      '</Relationships>',
      '<Relationship Id="rIdSharedStrings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>',
    ),
  );
  zip.file(
    '[Content_Types].xml',
    (await zip.file('[Content_Types].xml').async('string')).replace(
      '</Types>',
      '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>',
    ),
  );
  return zip;
}

// VM doubles only: these tests neither start a server nor connect to a real host.
function bootstrapHarness(script, app, api) {
  const delayed = [];
  const intervals = [];
  const status = {};
  const window = { Application: app, wps: api };
  const clearInterval = vi.fn();
  runInNewContext(script, {
    window,
    document: { getElementById: () => status },
    setTimeout: (callback, delay) => delayed.push({ callback, delay }),
    setInterval: (callback, delay) => intervals.push({ callback, delay }),
    clearInterval,
  });
  return { window, status, delayed, intervals, clearInterval };
}

function fixtureApp(config) {
  const source = {
    Name: config.fileName,
    FullName: config.fixturePath,
    Content: { Text: `${config.text.replaceAll('\n', '\r')}\r` },
  };
  const pane = { Visible: false };
  const app = {
    [config.kind === 'text' ? 'ActiveDocument' : 'ActiveWorkbook']: source,
    ActiveSheet: {
      Name: 'ExtendedData',
      Range: (address) => ({
        Value2:
          address === 'A1:C1'
            ? [['OFFICE_HELPER_EXTENDED_TEST_V1', config.run, config.matrix]]
            : structuredClone(config.values),
      }),
    },
    CreateTaskPane: vi.fn(() => pane),
  };
  return { app, source, pane };
}

function middlewareResponse() {
  return {
    statusCode: 200,
    setHeader: vi.fn(),
    end: vi.fn(),
  };
}
afterAll(async () => {
  for (const path of temporary) {
    if (
      dirname(resolve(path)).toLowerCase() !== resolve(tmpdir()).toLowerCase() ||
      !basename(path).startsWith('office-helper-extended-')
    )
      throw new Error('Unsafe test cleanup');
    await rm(path, { recursive: true, force: true });
  }
});

describe('扩展专项隔离样本准备（文件测试，不代表宿主通过）', () => {
  it('四单元跨轮文件名唯一且含完整 RUN/MATRIX，不改 token/已有样本；重复准备永不覆盖', async () => {
    const root = await setup();
    await mkdir(join(root, 'output/native'), { recursive: true });
    const existing = join(root, 'output/native/OfficeHelper-Native-Test.docx');
    await writeFile(existing, 'keep-existing');
    const first = await prepareExtendedCheck(root);
    const second = await prepareExtendedCheck(root);
    expect(first.directory).not.toBe(second.directory);
    expect(first.run).not.toBe(second.run);
    expect(first.configs.map((c) => c.matrix)).toEqual(matrices);
    expect(second.configs.map((c) => c.matrix)).toEqual(matrices);
    const configs = [...first.configs, ...second.configs];
    expect(new Set(configs.map((c) => basename(c.fixturePath))).size).toBe(8);
    expect(rows).toEqual(extendedRows);
    for (const config of configs) {
      expect(config.fileName).toBe(
        `OfficeHelper-Extended-Test-${config.run}-${config.matrix}.${config.kind === 'text' ? 'docx' : 'xlsx'}`,
      );
      expect(basename(config.fixturePath)).toBe(config.fileName);
      expect(() => assertExtendedConfig(config)).not.toThrow();
      expect(config.text).toBe(fixtureText(config.run, config.matrix));
      expect(await readdir(config.resultDirectory)).toEqual([]);
      expect(config.fixturePath).toContain(config.matrix);
      const zip = await JSZip.loadAsync(await readFile(config.fixturePath), { checkCRC32: true });
      const part = config.kind === 'text' ? 'word/document.xml' : 'xl/worksheets/sheet1.xml';
      const xml = await zip.file(part).async('string');
      expect(xml).toContain(config.run);
      expect(xml).toContain(config.matrix);
      expect(zip.file('_rels/.rels')).not.toBeNull();
      expect(zip.file('[Content_Types].xml')).not.toBeNull();
    }
    for (const result of [first, second]) {
      const instructions = await readFile(join(result.directory, 'WPS-ENTRY.md'), 'utf8');
      for (const config of result.configs.filter((c) => c.host === 'wps'))
        expect(instructions).toContain(`fixtures/${config.matrix}/${config.fileName}`);
      expect(instructions).not.toContain('fixtures/wps-text/OfficeHelper-Extended-Test.docx');
      expect(instructions).not.toContain('fixtures/wps-sheet/OfficeHelper-Extended-Test.xlsx');
    }
    expect(await readFile(existing, 'utf8')).toBe('keep-existing');
    expect(await readFile(join(root, '.local/native-token'), 'utf8')).toBe('a'.repeat(48));
    expect(await readdir(join(root, '.local'))).toEqual(['native-token']);
  });

  it('每个 Office 清单唯一 ID、指定宿主、隔离 URL；准备不生成注册/证书文件', async () => {
    const root = await setup();
    const result = await prepareExtendedCheck(root);
    const manifests = await Promise.all(
      ['office-text', 'office-sheet'].map((m) =>
        readFile(join(result.directory, `${m}.xml`), 'utf8'),
      ),
    );
    expect(manifests[0]).toContain('<Host Name="Document" />');
    expect(manifests[0]).not.toContain('<Host Name="Workbook" />');
    expect(manifests[1]).not.toContain('<Host Name="Document" />');
    expect(manifests[1]).toContain('<Host Name="Workbook" />');
    expect(manifests[0].match(/<Id>(.+)<\/Id>/)[1]).not.toBe(
      manifests[1].match(/<Id>(.+)<\/Id>/)[1],
    );
    for (const xml of manifests) {
      expect(xml).toContain(`/__extended/${result.run}/office-`);
      expect(xml).toContain('&amp;token=');
    }
    expect(await readdir(root)).toEqual(expect.arrayContaining(['.local', 'manifests', 'output']));
    expect(await readdir(root)).not.toContain('.office-addin-dev-certs');
    const list = await readFile(join(result.directory, 'CHECKLIST.md'), 'utf8');
    for (const text of [
      'EXPIRED_TASK',
      'STALE_SELECTION',
      'unsupported',
      'ScopeSentinel',
      '正常 UI',
      '不点击覆盖',
      '恢复冲突测试期间始终保持原精确目标选区',
      '表格保持 ExtendedData!B3:F10',
      '对整个 B3:F10 再次关闭自动换行',
      '按页面显示的“确认后快照”手动还原冲突属性',
      '不要改用单格选区继续',
    ])
      expect(list).toContain(text);
    const sourceExports = list.indexOf('\n6. 原稿阶段');
    const sourceNotice = list.indexOf('\n7. 通知');
    const terminal = list.indexOf('\n8. 全选原稿');
    const manualFiles = list.indexOf('\n9. 仅在第8步成功后');
    expect(sourceExports).toBeGreaterThan(0);
    expect(sourceNotice).toBeGreaterThan(sourceExports);
    expect(terminal).toBeGreaterThan(sourceNotice);
    expect(manualFiles).toBeGreaterThan(terminal);
    expect(list.slice(sourceExports, terminal)).toContain(
      '完成全部原稿自动测试、预览取消、定位、冲突与恢复后',
    );
    expect(list.slice(sourceNotice, terminal)).toContain('不关闭再打开、不用 Ctrl+O 重开原稿');
    for (const text of [
      '不可返回',
      '无待处理预览',
      '无待恢复修改',
      '无负向验证恢复锁',
      '无正在执行的操作',
      '再次严格核对原稿身份、内容和选区',
      '不再读取宿主',
      '不能用此阶段挽救旧轮次、重新绑定 sourceId',
      '严格核验或转换报告失败即停止',
      '文件核对始终计 manual-required',
      '总报告始终 acceptance=incomplete',
    ])
      expect(list.slice(terminal)).toContain(text);
  });

  it('表格具有偏移矩阵、混合格式、原始打印值、公式、隐藏重复行及第二表哨兵', async () => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs.find((c) => c.matrix === 'wps-sheet');
    const zip = await JSZip.loadAsync(await readFile(config.fixturePath));
    const sheet = await zip.file('xl/worksheets/sheet1.xml').async('string');
    expect(sheet).toContain('sqref="B3:F10"');
    expect(sheet).toContain('<c r="F8"><f>SUM(F4:F5)</f><v>30</v></c>');
    expect(sheet).toContain('<row r="9" hidden="1">');
    expect(sheet).toContain('orientation="portrait" scale="85" fitToWidth="2" fitToHeight="3"');
    expect(sheet).toContain('OFFICE_HELPER_EXTENDED_OUTSIDE');
    expect(sheet).toContain('t="b"><v>0</v>');
    expect(await zip.file('xl/worksheets/sheet2.xml').async('string')).toContain(
      'OFFICE_HELPER_EXTENDED_SECOND_SHEET',
    );
    expect(await zip.file('xl/workbook.xml').async('string')).toContain('ExtendedData!$B$3:$D$6');
  });

  it('缺少/错误 token 时尚未创建任何输出目录', async () => {
    const root = await setup();
    await expect(prepareExtendedCheck(root, 'bad')).rejects.toThrow('token');
    await expect(readdir(join(root, 'output'))).rejects.toMatchObject({ code: 'ENOENT' });
  });

  it('只读结果核对：合法副本仍需人工检查，拒绝缺件、错误标记和被修改的原稿', async () => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs[0];
    const path = join(config.resultDirectory, outputName('document.saveCopy', config));
    await writeFile(path, await readFile(config.fixturePath));
    expect(await verifyOutput(config, 'document.saveCopy')).toMatchObject({
      status: 'manual-required',
      path,
    });
    const wrong = new JSZip();
    wrong.file('word/document.xml', '<w:document>wrong</w:document>');
    await writeFile(path, await wrong.generateAsync({ type: 'nodebuffer' }));
    await expect(verifyOutput(config, 'document.saveCopy')).rejects.toThrow('标记');
    await writeFile(config.fixturePath, 'modified');
    await expect(verifyOutput(config, 'document.saveCopy')).rejects.toThrow('原始样本');
  });

  it.each(['office-sheet', 'wps-sheet'])(
    '%s 副本接受 inlineStr 和共享字符串标记，仍只返回 manual-required',
    async (matrix) => {
      const result = await prepareExtendedCheck(await setup());
      const config = result.configs.find((item) => item.matrix === matrix);
      const path = join(config.resultDirectory, outputName('document.saveCopy', config));
      const source = await readFile(config.fixturePath);
      await writeFile(path, source);
      expect(await verifyOutput(config, 'document.saveCopy')).toMatchObject({
        status: 'manual-required',
        path,
      });
      const zip = await sharedStringCopy(source, config);
      const bytes = await zip.generateAsync({ type: 'nodebuffer' });
      await writeFile(path, bytes);
      expect(await verifyOutput(config, 'document.saveCopy')).toMatchObject({
        status: 'manual-required',
        path,
        bytes: bytes.length,
      });
      expect(await readFile(path)).toEqual(bytes);
      expect(await readFile(config.fixturePath)).toEqual(source);
    },
  );

  it.each([
    'wrong-run',
    'wrong-matrix',
    'wrong-sentinel',
    'missing-cell',
    'invalid-shared-index',
    'formula-marker',
    'empty-formula',
    'self-closing-formula',
    'unresolved-shared-formula',
    'prefixed-empty-formula',
    'foreign-namespace-empty-formula',
    'remapped-empty-formula',
    'duplicate-cell',
    'duplicate-cell-other-row',
    'duplicate-cell-other-namespace',
    'missing-sheet',
    'external-sheet-relationship',
    'duplicate-sheet-relationship',
    'missing-sheet-relationship',
    'escaping-sheet-target',
    'missing-part',
  ])('XLSX 副本拒绝 %s，正确字符串留在其他部件也不能替代标记单元格', async (scenario) => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs.find((item) => item.matrix === 'wps-sheet');
    const source = await readFile(config.fixturePath);
    const path = join(config.resultDirectory, outputName('document.saveCopy', config));
    const zip = await sharedStringCopy(source, config);
    const part = 'xl/worksheets/sheet2.xml';
    let sheet = await zip.file(part).async('string');
    if (scenario === 'wrong-run') sheet = sheet.replace('<v>1</v>', '<v>3</v>');
    if (scenario === 'wrong-matrix') sheet = sheet.replace('<v>2</v>', '<v>3</v>');
    if (scenario === 'wrong-sentinel') sheet = sheet.replace('<v>0</v>', '<v>3</v>');
    if (scenario === 'missing-cell') sheet = sheet.replace(/<c r="B1"[^>]*>.*?<\/c>/u, '');
    if (scenario === 'invalid-shared-index') sheet = sheet.replace('<v>1</v>', '<v>99</v>');
    if (scenario === 'formula-marker') sheet = sheet.replace('<v>1</v>', '<f>"marker"</f><v>1</v>');
    if (scenario === 'empty-formula') sheet = sheet.replace('<v>1</v>', '<f></f><v>1</v>');
    if (scenario === 'self-closing-formula') sheet = sheet.replace('<v>1</v>', '<f/><v>1</v>');
    if (scenario === 'unresolved-shared-formula')
      sheet = sheet.replace('<v>1</v>', '<f t="shared" si="999"/><v>1</v>');
    if (scenario === 'prefixed-empty-formula')
      sheet = sheet.replace(
        '<v>1</v>',
        '<s:f xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/><v>1</v>',
      );
    if (scenario === 'foreign-namespace-empty-formula')
      sheet = sheet.replace('<v>1</v>', '<q:f xmlns:q="urn:other"/><v>1</v>');
    if (scenario === 'duplicate-cell')
      sheet = sheet.replace('</row>', '<c r="B1" t="s"><v>1</v></c></row>');
    if (scenario === 'duplicate-cell-other-row')
      sheet = sheet.replace(
        '</sheetData>',
        '<row r="2"><c r="B1" t="s"><f/><v>1</v></c></row></sheetData>',
      );
    if (scenario === 'duplicate-cell-other-namespace')
      sheet = sheet.replace(
        '</row>',
        '<q:c xmlns:q="urn:other" r="B1" t="s"><q:f/><q:v>1</q:v></q:c></row>',
      );
    zip.file(part, sheet);
    if (scenario === 'missing-sheet') {
      zip.file(
        'xl/workbook.xml',
        (await zip.file('xl/workbook.xml').async('string')).replace('ScopeSentinel', 'WrongSheet'),
      );
    }
    if (scenario === 'missing-part') zip.remove(part);
    const relsPath = 'xl/_rels/workbook.xml.rels';
    let rels = await zip.file(relsPath).async('string');
    if (scenario === 'remapped-empty-formula') {
      zip.file('xl/worksheets/sentinel.xml', sheet.replace('<v>1</v>', '<f/><v>1</v>'));
      rels = rels.replace('Target="worksheets/sheet2.xml"', 'Target="worksheets/sentinel.xml"');
    }
    if (scenario === 'external-sheet-relationship')
      rels = rels.replace(
        'Target="worksheets/sheet2.xml"',
        'Target="https://example.invalid/sentinel.xml" TargetMode="External"',
      );
    if (scenario === 'duplicate-sheet-relationship')
      rels = rels.replace('</Relationships>', '<Relationship Id="rId2"/></Relationships>');
    if (scenario === 'missing-sheet-relationship') rels = rels.replace('Id="rId2"', 'Id="missing"');
    if (scenario === 'escaping-sheet-target')
      rels = rels.replace('Target="worksheets/sheet2.xml"', 'Target="../../outside.xml"');
    zip.file(relsPath, rels);
    const bytes = await zip.generateAsync({ type: 'nodebuffer' });
    await writeFile(path, bytes);
    await expect(verifyOutput(config, 'document.saveCopy')).rejects.toThrow();
    expect(await readFile(path)).toEqual(bytes);
    expect(await readFile(config.fixturePath)).toEqual(source);
  });

  it('跟随真实 worksheet 关系，保留其他单元格公式而不误拒标记', async () => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs.find((item) => item.matrix === 'wps-sheet');
    const source = await readFile(config.fixturePath);
    const path = join(config.resultDirectory, outputName('document.saveCopy', config));
    const zip = await sharedStringCopy(source, config);
    const part = 'xl/worksheets/sheet2.xml';
    const sheet = await zip.file(part).async('string');
    zip.file(
      'xl/worksheets/sentinel.xml',
      sheet.replace('</row>', '<c r="D1"><f>1+1</f><v>2</v></c></row>'),
    );
    zip.file(part, sheet.replace('<v>1</v>', '<v>3</v>'));
    const rels = 'xl/_rels/workbook.xml.rels';
    zip.file(
      rels,
      (await zip.file(rels).async('string')).replace(
        'Target="worksheets/sheet2.xml"',
        'Target="worksheets/sentinel.xml"',
      ),
    );
    const bytes = await zip.generateAsync({ type: 'nodebuffer' });
    await writeFile(path, bytes);
    expect(await verifyOutput(config, 'document.saveCopy')).toMatchObject({
      status: 'manual-required',
    });
    expect(await readFile(path)).toEqual(bytes);
    expect(await readFile(config.fixturePath)).toEqual(source);
  });

  it('共享字符串副本仍拒绝原稿磁盘改变', async () => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs.find((item) => item.matrix === 'wps-sheet');
    const path = join(config.resultDirectory, outputName('document.saveCopy', config));
    const zip = await sharedStringCopy(await readFile(config.fixturePath), config);
    await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }));
    await writeFile(config.fixturePath, 'modified');
    await expect(verifyOutput(config, 'document.saveCopy')).rejects.toThrow('原始样本');
  });

  it('PDF 头尾验证不等于全范围通过，不接受任意类型', async () => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs[1];
    const path = join(config.resultDirectory, outputName('document.exportPdf', config));
    await writeFile(path, '%PDF-1.7\n%%EOF\n');
    expect((await verifyOutput(config, 'document.exportPdf')).status).toBe('manual-required');
    await writeFile(path, '%PDF-1.7\ntruncated');
    await expect(verifyOutput(config, 'document.exportPdf')).rejects.toThrow('结束');
    await expect(verifyOutput(config, '../../escape')).rejects.toThrow('类型');
  });

  it('独立 WPS 引导只有显式点击才能开窗格，错误文件不创建；不注册或改动文件', async () => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs.find((c) => c.matrix === 'wps-text');
    let created = 0;
    const status = {};
    const app = {
      ActiveDocument: {
        Name: config.fileName,
        FullName: config.fixturePath,
        Content: { Text: `${config.text.replaceAll('\n', '\r')}\r` },
      },
      CreateTaskPane(url) {
        expect(url).toBe(config.url);
        created++;
        return {};
      },
    };
    const window = { Application: app };
    runInNewContext(wpsBootstrap(config, config.url), {
      window,
      document: { getElementById: () => status },
    });
    expect(created).toBe(0);
    app.ActiveDocument.Name = 'real-user.docx';
    window.OnOpenExtendedCheck();
    expect(created).toBe(0);
    app.ActiveDocument.Name = config.fileName;
    expect(window.OnOpenExtendedCheck()).toBe(true);
    expect(created).toBe(1);
    window.OnOpenExtendedCheck();
    expect(created).toBe(1);
    expect(await readFile(join(result.directory, 'wps/wps-text/manifest.xml'), 'utf8')).toContain(
      result.run,
    );
    expect(await readFile(join(result.directory, 'WPS-ENTRY.md'), 'utf8')).toContain('blocked');
  });

  it('接管已注册 writer/sheet 的 HTML 与 main.js，HTML 原样返回且其它入口透传', async () => {
    const result = await prepareExtendedCheck(await setup());
    const middleware = createWpsExtendedEntryMiddleware(result.configs);
    for (const [entry, kind] of [
      ['writer', 'text'],
      ['sheet', 'sheet'],
    ]) {
      const response = middlewareResponse();
      const next = vi.fn();
      middleware({ method: 'GET', url: `/wps/${entry}/main.js?cache=1` }, response, next);
      expect(next).not.toHaveBeenCalled();
      expect(response.setHeader).toHaveBeenCalledWith('Cache-Control', 'no-store');
      expect(response.setHeader).toHaveBeenCalledWith(
        'Content-Type',
        'application/javascript; charset=utf-8',
      );
      const script = response.end.mock.calls[0][0];
      const config = result.configs.find((c) => c.matrix === `wps-${kind}`);
      expect(script).toContain(JSON.stringify(config.url));
      expect(script).toContain(JSON.stringify(config.fileName));
      expect(script).toContain(JSON.stringify(config.fixturePath));
      for (const other of result.configs.filter((c) => c !== config))
        expect(script).not.toContain(JSON.stringify(other.url));
      const { app } = fixtureApp(config);
      const harness = bootstrapHarness(script, app);
      expect(harness.window.OnAddinLoad()).toBe(true);
      expect(harness.window.OnOpenHelper()).toBe(true);
      expect(app.CreateTaskPane).toHaveBeenCalledExactlyOnceWith(config.url);
    }
    for (const [entry, sourcePath] of [
      ['writer', 'public/wps/writer/index.html'],
      ['sheet', 'public/wps/sheet/index.html'],
    ]) {
      const expected = await readFile(sourcePath, 'utf8');
      for (const url of [`/wps/${entry}/`, `/wps/${entry}/index.html?cache=1`]) {
        const response = middlewareResponse();
        const next = vi.fn();
        middleware({ method: 'GET', url }, response, next);
        expect(next).not.toHaveBeenCalled();
        expect(response.setHeader).toHaveBeenCalledWith('Cache-Control', 'no-store');
        expect(response.setHeader).toHaveBeenCalledWith('Content-Type', 'text/html; charset=utf-8');
        expect(response.end).toHaveBeenCalledExactlyOnceWith(expected);
        expect(response.end.mock.calls[0][0]).not.toContain('/@vite/client');
        expect(response.end.mock.calls[0][0]).not.toContain('/@react-refresh');
      }
    }
    for (const url of [
      '/wps/writer/ribbon.xml',
      '/wps/sheet/ribbon.xml',
      '/wps/writer/manifest.xml',
      '/wps/main.js',
      '/wps-native-test/writer/main.js',
      '/wps/writer/main.js.bak',
    ]) {
      const response = middlewareResponse();
      const next = vi.fn();
      middleware({ method: 'GET', url }, response, next);
      expect(next).toHaveBeenCalledOnce();
      expect(response.end).not.toHaveBeenCalled();
    }
    const instructions = await readFile(join(result.directory, 'WPS-ENTRY.md'), 'utf8');
    expect(instructions).toContain('无需改 publish.xml');
    expect(instructions).toContain('小帮手 → 帮我一下');
  });

  it('注册入口 HEAD 不返回 token 脚本，非读取请求拒绝；缺失或重复矩阵不能回退到普通入口', async () => {
    const result = await prepareExtendedCheck(await setup());
    const middleware = createWpsExtendedEntryMiddleware(result.configs);
    const head = middlewareResponse();
    const next = vi.fn();
    middleware({ method: 'HEAD', url: '/wps/writer/main.js' }, head, next);
    expect(head.end).toHaveBeenCalledExactlyOnceWith(undefined);
    const htmlHead = middlewareResponse();
    middleware({ method: 'HEAD', url: '/wps/sheet/index.html' }, htmlHead, next);
    expect(htmlHead.end).toHaveBeenCalledExactlyOnceWith(undefined);
    expect(htmlHead.setHeader).toHaveBeenCalledWith('Content-Type', 'text/html; charset=utf-8');
    const post = middlewareResponse();
    middleware({ method: 'POST', url: '/wps/sheet/main.js' }, post, next);
    expect(post.statusCode).toBe(405);
    expect(post.end).toHaveBeenCalledExactlyOnceWith();
    expect(next).not.toHaveBeenCalled();
    expect(() => createWpsExtendedEntryMiddleware(result.configs.slice(0, 3))).toThrow('唯一');
    expect(() => createWpsExtendedEntryMiddleware([...result.configs, result.configs[3]])).toThrow(
      '唯一',
    );
  });

  it.each(['text', 'sheet'])(
    '注册 %s 入口只轮询匹配样本并保留原回调，不自动执行 feature',
    async (kind) => {
      const result = await prepareExtendedCheck(await setup());
      const config = result.configs.find((c) => c.matrix === `wps-${kind}`);
      const { app, pane, source } = fixtureApp(config);
      const before = JSON.stringify(source);
      const harness = bootstrapHarness(
        wpsBootstrap(config, config.url, { registeredEntry: true }),
        app,
      );
      expect(harness.window.OnAddinLoad()).toBe(true);
      expect(harness.window.OnOpenHelper).toBe(harness.window.OnOpenExtendedCheck);
      expect(app.CreateTaskPane).not.toHaveBeenCalled();
      expect(harness.delayed[0].delay).toBe(1200);
      harness.delayed[0].callback();
      expect(harness.intervals[0].delay).toBe(700);
      harness.intervals[0].callback();
      expect(app.CreateTaskPane).toHaveBeenCalledExactlyOnceWith(config.url);
      expect(pane.Visible).toBe(true);
      expect(harness.clearInterval).toHaveBeenCalledExactlyOnceWith(1);
      expect(harness.window.OnOpenHelper()).toBe(true);
      expect(app.CreateTaskPane).toHaveBeenCalledOnce();
      expect(JSON.stringify(source)).toBe(before);
      source.Name = '普通用户文件.docx';
      pane.Visible = false;
      expect(harness.window.OnOpenHelper()).toBe(false);
      expect(app.CreateTaskPane).toHaveBeenCalledOnce();
      expect(pane.Visible).toBe(false);
    },
  );

  it.each(['text', 'sheet'])(
    '注册 %s 入口拒绝普通文件、同名其它路径、其它轮次/矩阵和不完整路径',
    async (kind) => {
      const result = await prepareExtendedCheck(await setup());
      const config = result.configs.find((c) => c.matrix === `wps-${kind}`);
      for (const change of [
        { Name: '普通文件.docx' },
        { FullName: join(dirname(config.fixturePath), 'other', config.fileName) },
        { FullName: config.fixturePath.replace(config.run, '0'.repeat(32)) },
        { FullName: config.fixturePath.replace(`wps-${kind}`, `office-${kind}`) },
        { FullName: config.fileName },
        { FullName: '' },
        { FullName: `${config.fixturePath}.bak` },
      ]) {
        const { app, source } = fixtureApp(config);
        Object.assign(source, change);
        const harness = bootstrapHarness(
          wpsBootstrap(config, config.url, { registeredEntry: true }),
          app,
        );
        expect(harness.window.OnOpenHelper()).toBe(false);
        harness.delayed[0].callback();
        for (let i = 0; i < 90; i++) harness.intervals[0].callback();
        expect(app.CreateTaskPane).not.toHaveBeenCalled();
        expect(harness.clearInterval).toHaveBeenCalledExactlyOnceWith(1);
        expect(harness.status.textContent).toContain('拒绝');
      }
    },
  );

  it('文件路径匹配后仍拒绝正文/RUN/MATRIX/矩阵篡改和错误工作表', async () => {
    const result = await prepareExtendedCheck(await setup());
    for (const config of result.configs.filter((c) => c.host === 'wps')) {
      for (const mismatch of ['content', 'run', 'matrix']) {
        const { app, source } = fixtureApp(config);
        if (config.kind === 'text') {
          source.Content.Text =
            mismatch === 'content'
              ? `${source.Content.Text}extra`
              : source.Content.Text.replace(
                  mismatch === 'run' ? config.run : config.matrix,
                  'wrong',
                );
        } else {
          const range = app.ActiveSheet.Range;
          app.ActiveSheet.Range = (address) => {
            const value = range(address);
            if (mismatch === 'content' && address === 'B3:F10') value.Value2[1][0] = 'modified';
            if (mismatch !== 'content' && address === 'A1:C1')
              value.Value2[0][mismatch === 'run' ? 1 : 2] = 'wrong';
            return value;
          };
        }
        const harness = bootstrapHarness(
          wpsBootstrap(config, config.url, { registeredEntry: true }),
          app,
        );
        expect(harness.window.OnOpenHelper()).toBe(false);
        harness.delayed[0].callback();
        harness.intervals[0].callback();
        expect(app.CreateTaskPane).not.toHaveBeenCalled();
      }
    }
    const config = result.configs.find((c) => c.matrix === 'wps-sheet');
    const { app } = fixtureApp(config);
    app.ActiveSheet.Name = 'ScopeSentinel';
    const harness = bootstrapHarness(
      wpsBootstrap(config, config.url, { registeredEntry: true }),
      app,
    );
    expect(harness.window.OnOpenHelper()).toBe(false);
    expect(app.CreateTaskPane).not.toHaveBeenCalled();
  });

  it('短轮询等待真实桥接/专用文件出现，WPS 本体桥接及数字 pane ID 可用，路径按 Windows 大小写比较', async () => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs.find((c) => c.matrix === 'wps-text');
    const { app, source, pane } = fixtureApp(config);
    const harness = bootstrapHarness(wpsBootstrap(config, config.url, { registeredEntry: true }));
    harness.delayed[0].callback();
    harness.intervals[0].callback();
    expect(app.CreateTaskPane).not.toHaveBeenCalled();
    source.FullName = source.FullName.replaceAll('\\', '/').toUpperCase();
    app.CreateTaskPane.mockReturnValue(7);
    app.GetTaskPane = vi.fn(() => pane);
    harness.window.wps = app;
    harness.intervals[0].callback();
    expect(app.CreateTaskPane).toHaveBeenCalledExactlyOnceWith(config.url);
    expect(app.GetTaskPane).toHaveBeenCalledExactlyOnceWith(7);
    expect(pane.Visible).toBe(true);
  });

  it('缺少宿主接口明确 unsupported；创建异常或无 GetTaskPane 不重复创建、不伪报 passed', async () => {
    const result = await prepareExtendedCheck(await setup());
    const config = result.configs.find((c) => c.matrix === 'wps-text');
    const missing = fixtureApp(config);
    delete missing.app.CreateTaskPane;
    const unavailable = bootstrapHarness(
      wpsBootstrap(config, config.url, { registeredEntry: true }),
      missing.app,
    );
    expect(unavailable.window.OnOpenHelper()).toBe(false);
    expect(unavailable.status.textContent).toContain('unsupported');
    for (const fail of [
      () => 7,
      () => {
        throw new Error('no native pane');
      },
    ]) {
      const { app } = fixtureApp(config);
      app.CreateTaskPane.mockImplementation(fail);
      const harness = bootstrapHarness(
        wpsBootstrap(config, config.url, { registeredEntry: true }),
        app,
      );
      harness.delayed[0].callback();
      harness.intervals[0].callback();
      expect(harness.window.OnOpenHelper()).toBe(false);
      expect(app.CreateTaskPane).toHaveBeenCalledOnce();
      expect(harness.clearInterval).toHaveBeenCalledExactlyOnceWith(1);
      expect(harness.status.textContent).toContain('unsupported');
      expect(harness.status.textContent).not.toContain('passed');
    }
  });
});
