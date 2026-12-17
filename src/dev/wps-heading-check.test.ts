import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import {
  defaultStyles,
  headingPackage,
  installXmlDom,
  paragraphXml,
} from '../adapters/office/heading-ooxml.test-support';
import { WpsAdapter } from '../adapters/wps/adapter';
import type { WpsApplication, WpsDocument, WpsRange } from '../adapters/wps/bridge';
import { captureWriterHeadingBaseline } from './wps-heading-check';
import { readWpsHeadingDirectFormats } from './wps-heading-xml';

const originalText = '第一章 项目概况';
const bodyText = '保留正文';
const styles = ['正文ID', '标题一ID', '标题二ID', '标题三ID'].reduce(
  (value, id, index) => value.replaceAll(id, String(index + 1)),
  defaultStyles,
);
const xml = (change = '') =>
  headingPackage(
    paragraphXml(originalText, `${change}<w:pageBreakBefore/>`) + paragraphXml(bodyText),
    { styles },
  );
const applied = xml('<w:pStyle w:val="2"/>');

function fixture() {
  const state = {
    xml: xml(),
    style: '正文',
    secondStyle: '正文',
    body: bodyText,
    offset: 0,
    breakBefore: -1,
    read: () => {},
  };
  const source = vi.fn(() => {
    state.read();
    return state.xml;
  });
  const revisions = { Count: 0 };
  const shared = ['正文', '标题 1', '标题 2', '标题 3'].map((NameLocal, index) => ({
    NameLocal,
    BuiltIn: true,
    AutomaticallyUpdate: false,
    Locked: false,
    Visibility: index > 1,
    UnhideWhenUsed: index > 1,
    Hidden: false,
  }));
  const doc: WpsDocument = {
    Name: '样本.docx',
    FullName: 'C:\\test\\样本.docx',
    ReadOnly: false,
    ProtectionType: -1,
    TrackRevisions: false,
    Revisions: revisions,
    Styles: { Item: (id) => ({ Parent: doc, ...shared[-1 - id]! }) },
    get WordOpenXML() {
      return source();
    },
  };
  const contentXml = vi.fn(() => {
    throw new Error('不能改读范围 XML');
  });
  const writes = vi.fn();
  const range = (index: number): WpsRange => ({
    Start: state.offset + (index === 1 ? 0 : originalText.length + 1),
    End: state.offset + originalText.length + 1 + (index === 1 ? 0 : state.body.length + 1),
    Text: (index === 1 ? originalText : state.body) + '\r',
    Document: doc,
    StoryType: 1,
    Tables: { Count: 0 },
    ListFormat: { ListType: 0 },
    Font: { Size: 12 },
    ParagraphFormat: { PageBreakBefore: state.breakBefore },
    get Style() {
      return index === 1 ? state.style : state.secondStyle;
    },
    set Style(value) {
      writes(value);
    },
    get Duplicate() {
      return range(index);
    },
  });
  doc.Content = {
    Document: doc,
    StoryType: 1,
    get Start() {
      return state.offset;
    },
    get End() {
      return state.offset + this.Text.length;
    },
    get Text() {
      return `${originalText}\r${state.body}\r`;
    },
    Paragraphs: { Count: 2, Item: (i) => ({ Range: range(i) }) },
  };
  Object.defineProperty(doc.Content, 'WordOpenXML', { get: contentXml });
  const app: WpsApplication = {
    ActiveDocument: doc,
    ActiveWindow: { Hwnd: 2 },
    Selection: { Start: 1, End: 1 },
    Enum: {
      wdMainTextStory: 1,
      wdStyleNormal: -1,
      wdStyleHeading1: -2,
      wdStyleHeading2: -3,
      wdStyleHeading3: -4,
      wdListNoNumbering: 0,
    },
  };
  const getApp = () => app;
  return {
    app,
    doc,
    state,
    source,
    contentXml,
    writes,
    getApp,
    shared,
    revisions,
    host: new WpsAdapter('text', getApp),
  };
}

beforeEach(installXmlDom);
afterEach(() => {
  vi.unstubAllGlobals();
  vi.unstubAllEnvs();
});

describe('WPS 文字开发窗格的只读标题核对', () => {
  it('只接受从前向后套用、由后往前恢复的目标，能发现跳段及中途手改', () => {
    const { getApp, state, source, writes } = fixture();
    state.body = '（一）材料';
    const update = (one: boolean, two: boolean) => {
      state.style = one ? '标题 1' : '正文';
      state.secondStyle = two ? '标题 2' : '正文';
      state.xml = headingPackage(
        paragraphXml(originalText, `${one ? '<w:pStyle w:val="2"/>' : ''}<w:pageBreakBefore/>`) +
          paragraphXml(state.body, two ? '<w:pStyle w:val="3"/>' : ''),
        { styles },
      );
    };
    update(false, false);
    const check = captureWriterHeadingBaseline(getApp);
    for (const count of [-1, 0.5, 3, NaN, Infinity])
      expect(() => check.comparePrefix(count)).toThrow(/目标范围/);
    expect(source).toHaveBeenCalledTimes(2);
    update(false, true);
    expect(check.comparePrefix(1)).toMatchObject({
      native: false,
      xml: { matches: false },
      matches: false,
    });
    update(true, true);
    expect(check.compare('apply').matches).toBe(true);
    update(true, false);
    expect(check.comparePrefix(1)).toMatchObject({
      native: true,
      xml: { matches: true },
      matches: true,
    });
    state.body += '修改';
    update(true, false);
    expect(check.comparePrefix(1)).toMatchObject({
      native: false,
      xml: { matches: false },
      matches: false,
    });
    state.body = '（一）材料';
    update(false, false);
    expect(check.comparePrefix(0).matches).toBe(true);
    expect(writes).not.toHaveBeenCalled();
  });
  it('全文未变时也能发现非目标标题和正文共享样式的变化，恢复后仍以最初原稿为准', () => {
    const { getApp, state, shared, writes } = fixture();
    const check = captureWriterHeadingBaseline(getApp);
    expect(check.summary.sharedCount).toBe(4);
    state.xml = applied;
    state.style = '标题 1';
    shared[2]!.Visibility = false;
    shared[3]!.UnhideWhenUsed = false;
    expect(check.compare('apply')).toMatchObject({
      native: true,
      xml: { matches: true },
      direct: true,
      changedStyles: ['Heading2', 'Heading3'],
      matches: false,
    });
    shared[2]!.Visibility = shared[3]!.UnhideWhenUsed = true;
    state.style = '正文';
    state.xml = xml();
    shared[0]!.Hidden = true;
    expect(check.compare('restore')).toMatchObject({ changedStyles: ['Normal'], matches: false });
    shared[0]!.Hidden = false;
    expect(check.compare('restore')).toMatchObject({ changedStyles: [], matches: true });
    expect(writes).not.toHaveBeenCalled();
  });

  it.each([
    { TrackRevisions: true },
    { TrackRevisions: undefined },
    { TrackRevisions: 0 },
    { Revisions: { Count: 1 } },
    { Revisions: undefined },
    { Revisions: { Count: '0' } },
    { Styles: undefined },
    { Styles: { Item: () => null } },
  ])('修订或样式状态不明确 %o 时普通预览仍可用，开发核对在读取全文前退出', async (overrides) => {
    const { doc, host, source } = fixture();
    Object.assign(doc, overrides);
    const preview = await host.readSelection({ includeDocumentStylePreview: true });
    expect(preview.documentParagraphs).toHaveLength(2);
    await expect(host.startWriterHeadingCheck()).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(source).not.toHaveBeenCalled();
  });

  it.each([
    { NameLocal: '标题 1' },
    { BuiltIn: false },
    { BuiltIn: 1 },
    { AutomaticallyUpdate: true },
    { Locked: true },
    { Visibility: 0 },
    { UnhideWhenUsed: undefined },
    { Hidden: null },
  ])('共享样式 %o 不能作为可信原稿', (overrides) => {
    const { getApp, shared, source } = fixture();
    Object.assign(shared[2]!, overrides);
    expect(() => captureWriterHeadingBaseline(getApp)).toThrow(/样式/);
    expect(source).not.toHaveBeenCalled();
  });

  it('拒绝同路径的其他样式所有者、读取中途切换窗口和接口异常', () => {
    const { doc, app, source, getApp, shared } = fixture();
    Object.assign(shared[2]!, { Parent: Object.create(doc) });
    expect(() => captureWriterHeadingBaseline(getApp)).toThrow(/当前文档/);
    Object.assign(shared[2]!, { Parent: doc });
    Object.defineProperty(shared[2], 'Hidden', {
      get() {
        app.ActiveWindow!.Hwnd = 3;
        return false;
      },
      enumerable: true,
    });
    expect(() => captureWriterHeadingBaseline(getApp)).toThrow(/窗口/);
    Object.defineProperty(doc, 'Styles', {
      get() {
        throw new Error(originalText);
      },
    });
    expect(() => captureWriterHeadingBaseline(getApp)).toThrow(/共享样式接口/);
    expect(source).not.toHaveBeenCalled();
  });

  it.each(['tracking', 'revision', 'shared', 'enum'] as const)(
    '比较期间出现 %s 则丢弃本次读数',
    (mode) => {
      const { app, doc, state, shared, revisions, getApp } = fixture();
      const check = captureWriterHeadingBaseline(getApp);
      state.read = () => {
        if (mode === 'tracking') Object.assign(doc, { TrackRevisions: true });
        if (mode === 'revision') revisions.Count = 1;
        if (mode === 'shared') shared[1]!.Hidden = true;
        if (mode === 'enum') app.Enum!.WdBuiltinStyle = { wdStyleHeading2: -4 };
      };
      expect(() => check.compare('restore')).toThrow(/修订|共享样式|枚举/);
    },
  );

  it('区分继承、显式不分页、右对齐、段后磅值和局部字形，不把有效值写入缺省属性', () => {
    const contents = headingPackage(
      paragraphXml('一') +
        paragraphXml('二', '<w:pageBreakBefore w:val="0"/><w:jc w:val="right"/>') +
        paragraphXml(
          '三',
          '<w:spacing w:after="340"/>',
          '<w:r><w:rPr><w:b/><w:sz w:val="38"/></w:rPr><w:t>三</w:t></w:r>',
        ),
      { styles },
    );
    const formats = readWpsHeadingDirectFormats(
      { scope: 'Document.WordOpenXML', reads: [contents, contents] },
      [
        { paragraphIndex: 2, text: '三', style: 'Heading3' },
        { paragraphIndex: 0, text: '一', style: 'Heading1' },
        { paragraphIndex: 1, text: '二', style: 'Heading2' },
      ],
    );
    expect(formats?.get(0)).toEqual({});
    expect(formats?.get(1)).toEqual({ pageBreakBefore: false, alignment: 'right' });
    expect(formats?.get(2)).toEqual({ spaceAfter: 17 });
  });

  it.each([
    '<w:pageBreakBefore w:val="2"/>',
    '<w:jc w:val="end"/>',
    '<w:spacing w:after="20" w:afterAutospacing="1"/>',
    '<w:spacing w:after="-1"/>',
    '<w:spacing after="120"/>',
  ])('无法用原生属性明确对应时拒绝 %s', (prop) => {
    const text = headingPackage(paragraphXml(originalText, prop), { styles });
    expect(
      readWpsHeadingDirectFormats({ scope: 'Document.WordOpenXML', reads: [text, text] }, [
        { paragraphIndex: 0, text: originalText, style: 'Heading1' },
      ]),
    ).toBeUndefined();
  });

  it('标题套用后仍核对直接设置的分页，并单列恢复后的未保存状态', () => {
    const { doc, state, getApp, writes } = fixture();
    doc.Saved = true;
    const check = captureWriterHeadingBaseline(getApp);
    expect(check.summary).toMatchObject({ directCount: 1, directMatches: true, saved: true });
    state.style = '标题 1';
    state.xml = applied;
    state.breakBefore = 0;
    expect(check.compare('apply')).toMatchObject({
      xml: { matches: true },
      direct: false,
      matches: false,
    });
    state.breakBefore = -1;
    state.style = '正文';
    state.xml = xml();
    doc.Saved = false;
    expect(check.compare('restore')).toMatchObject({
      matches: true,
      saved: false,
      savedChanged: true,
    });
    expect(writes).not.toHaveBeenCalled();
  });

  it('拒绝同路径替换的范围、未知窗口和权限读取期间的文档切换', () => {
    const { app, doc, getApp } = fixture();
    doc.Content!.Document = Object.create(doc);
    expect(() => captureWriterHeadingBaseline(getApp)).toThrow(/不属于当前文档/);
    doc.Content!.Document = doc;
    app.ActiveWindow = {};
    expect(() => captureWriterHeadingBaseline(getApp)).toThrow(/窗口/);
    app.ActiveWindow.Hwnd = 2;
    const check = captureWriterHeadingBaseline(getApp);
    Object.defineProperty(doc, 'ProtectionType', {
      get() {
        app.ActiveDocument = Object.create(doc);
        return -1;
      },
    });
    expect(() => check.compare('restore')).toThrow(/已改变/);
  });
  it('按完整文本和文件内样式编号核对，分别报告原生样式及 XML 变化，每次与同一原稿比', async () => {
    const { host, source, state, contentXml, writes } = fixture();
    await host.readSelection({ includeDocumentStylePreview: true });
    expect(source).not.toHaveBeenCalled();
    const check = await host.startWriterHeadingCheck();
    expect(source).toHaveBeenCalledTimes(2);
    expect(check.summary.targets).toEqual([{ paragraph: 1, style: 'Heading1' }]);
    expect(JSON.stringify(check)).not.toContain(originalText);
    state.xml = applied;
    expect(check.compare('apply')).toMatchObject({
      native: false,
      xml: { matches: true },
      matches: false,
    });
    state.style = '标题 1';
    expect(check.compare('apply').matches).toBe(true);
    state.xml = applied.replace('<w:pageBreakBefore/>', '');
    expect(check.compare('apply')).toMatchObject({
      native: true,
      xml: { matches: false },
      matches: false,
    });
    state.style = '正文';
    state.xml = xml('<w:bidi w:val="0"/>');
    expect(check.compare('restore').matches).toBe(false);
    state.xml = xml();
    state.offset++;
    expect(check.compare('restore').matches).toBe(false);
    state.offset--;
    expect(check.compare('restore').matches).toBe(true);
    expect(contentXml).not.toHaveBeenCalled();
    expect(writes).not.toHaveBeenCalled();
    expect(host.info.capabilities).not.toContain('text.documentStyles');
  });

  it.each(['changeXml', 'switchDoc', 'replaceSamePath', 'protection', 'body', 'window'] as const)(
    '连续读取时 %s 必须丢弃本次核对',
    (change) => {
      const { doc, app, state, getApp } = fixture();
      const check = captureWriterHeadingBaseline(getApp);
      let reads = 0;
      state.read = () => {
        if (++reads !== 2) return;
        if (change === 'changeXml') state.xml = applied;
        if (change === 'body') state.body = '另一正文';
        if (change === 'switchDoc') app.ActiveDocument = { Name: '其他.docx' };
        if (change === 'replaceSamePath') app.ActiveDocument = Object.create(doc);
        if (change === 'window') app.ActiveWindow!.Hwnd = 3;
        if (change === 'protection') doc.ProtectionType = 1;
      };
      expect(() => check.compare('restore')).toThrow();
    },
  );

  it.each([undefined, null, 42, '', '<bad/>', Promise.resolve('async')])(
    '缺少同步全文 %s 不降级为范围',
    (value) => {
      const { doc, getApp, contentXml } = fixture();
      Object.defineProperty(doc, 'WordOpenXML', { value });
      expect(() => captureWriterHeadingBaseline(getApp)).toThrow();
      expect(contentXml).not.toHaveBeenCalled();
    },
  );

  it.each([
    { ReadOnly: true },
    { ReadOnly: undefined },
    { ProtectionType: undefined },
    { ProtectionType: 1 },
  ])('权限未知或受限 %o 不读取 XML', (overrides) => {
    const { doc, getApp, source } = fixture();
    Object.assign(doc, overrides);
    expect(() => captureWriterHeadingBaseline(getApp)).toThrow();
    expect(source).not.toHaveBeenCalled();
  });

  it('本地开发以外或宿主释放后无法继续取数', async () => {
    const { host, source } = fixture();
    const check = await host.startWriterHeadingCheck();
    host.dispose();
    expect(() => check.compare('restore')).toThrow();
    expect(source).toHaveBeenCalledTimes(2);
    vi.stubEnv('DEV', false);
    const other = fixture();
    await expect(other.host.startWriterHeadingCheck()).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(other.source).not.toHaveBeenCalled();
  });
});
