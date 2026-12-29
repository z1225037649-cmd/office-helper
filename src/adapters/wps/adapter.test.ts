import JSZip from 'jszip';
import { describe, expect, it, vi } from 'vitest';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import { features } from '../../features';
import { autofitColumns, emphasizeHeader, wrapCells } from '../../features/sheet-layout/feature';
import { WpsAdapter } from './adapter';
import { withWpsPrintPreview } from './print-preview';
import type {
  WpsApplication,
  WpsDocument,
  WpsRange,
  WpsSelection,
  WpsSheetCell,
  WpsWorkbook,
  WpsWorksheet,
} from './bridge';

interface TextState {
  text: string;
  start: number;
  end: number;
  size: number;
  writes: number[];
  bold?: number | boolean;
  boldWrites: (number | boolean | undefined)[];
  storyType?: number;
}

function setup() {
  const document: WpsDocument = {
    Name: '通知.docx',
    FullName: 'C:/test/通知.docx',
    ReadOnly: false,
    ProtectionType: -1,
  };
  const original: TextState = {
    text: '活动通知',
    start: 0,
    end: 4,
    size: 18,
    writes: [],
    bold: 0,
    boldWrites: [],
  };
  const other: TextState = {
    text: '其他内容',
    start: 10,
    end: 14,
    size: 12,
    writes: [],
    bold: 0,
    boldWrites: [],
  };

  // 每个句柄绑定创建时的文字区域，移动 Selection 不会重定向已经取得的 Duplicate。
  function rangeFor(state: TextState): WpsRange {
    return {
      get Text() {
        return state.text;
      },
      set Text(text) {
        state.text = text;
      },
      get Start() {
        return state.start;
      },
      set Start(start) {
        state.start = start;
      },
      get End() {
        return state.end;
      },
      set End(end) {
        state.end = end;
      },
      Font: {
        get Bold() {
          return state.bold;
        },
        set Bold(bold) {
          state.boldWrites.push(bold);
          state.bold = bold;
        },
        get Size() {
          return state.size;
        },
        set Size(size) {
          state.writes.push(size);
          state.size = size;
        },
      },
      Document: document,
      get StoryType() {
        return state.storyType;
      },
      get Duplicate() {
        return rangeFor(state);
      },
    };
  }

  function selectionFor(state: TextState): WpsSelection {
    return {
      get Text() {
        return state.text;
      },
      get Start() {
        return state.start;
      },
      get End() {
        return state.end;
      },
      get Font() {
        return { Size: state.size, Bold: state.bold };
      },
      get Range() {
        return rangeFor(state);
      },
    };
  }

  const app: WpsApplication = {
    ActiveDocument: document,
    ActiveWindow: { Hwnd: 101 },
    Selection: selectionFor(original),
  };
  const host = new WpsAdapter('text', () => app);
  return { host, app, document, original, other, rangeFor, selectionFor };
}

async function packageBytes(main = 'word/document.xml') {
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types/>');
  zip.file(main, '<document/>');
  return zip.generateAsync({ type: 'uint8array' });
}

function backupApplication(
  app: WpsApplication,
  fresh: 'application' | 'source' | 'filesystem' | 'all',
) {
  const bridge = new Proxy(app, {
    get(target, property, receiver) {
      const value: unknown = Reflect.get(target, property, receiver);
      if (
        value &&
        typeof value === 'object' &&
        (((fresh === 'source' || fresh === 'all') &&
          (property === 'ActiveDocument' || property === 'ActiveWorkbook')) ||
          ((fresh === 'filesystem' || fresh === 'all') && property === 'FileSystem'))
      )
        return new Proxy(value, {});
      return value;
    },
  });
  return () => (fresh === 'application' || fresh === 'all' ? new Proxy(bridge, {}) : bridge);
}

describe('WPS 修改前的整份文件备份', () => {
  it('先读取已保存的真实字节，再修改选区并可下载备份', async () => {
    const { host, app, document, original } = setup();
    const bytes = await packageBytes();
    document.Saved = true;
    app.FileSystem = {
      Exists: () => true,
      ReadFileAsArrayBuffer: (path) => {
        expect(path).toBe('C:\\test\\通知.docx');
        expect(original.writes).toEqual([]);
        return bytes;
      },
    };
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    expect(runner.canBackupFile).toBe(true);
    await runner.execute((await runner.prepare('text.enlarge', { fontSize: 24 })).id, {
      backupFile: true,
    });
    expect(original.writes).toEqual([24]);
    expect(runner.getFileBackup().bytes).toEqual(bytes);
    expect(runner.getFileBackup().name).toMatch(/^通知-操作前备份-.+\.docx$/u);
  });
  it('已保存文字原稿的应用、文档与文件系统每次返回新包装器时仍先备份再写入', async () => {
    const { app, document, original } = setup();
    const bytes = await packageBytes();
    document.Saved = true;
    document.Content = { Text: '活动通知' };
    document.SaveCopyAs = vi.fn();
    app.FileSystem = {
      Exists: () => true,
      ReadFileAsArrayBuffer: (path) => {
        expect(path).toBe('C:\\test\\通知.docx');
        expect(original.writes).toEqual([]);
        return bytes;
      },
    };
    const host = new WpsAdapter('text', backupApplication(app, 'all'));
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    await runner.execute((await runner.prepare('text.enlarge', { fontSize: 24 })).id, {
      backupFile: true,
    });
    expect(original.writes).toEqual([24]);
    expect(document.SaveCopyAs).not.toHaveBeenCalled();
    expect(runner.getFileBackup().bytes).toEqual(bytes);
  });
  it.each(['损坏', '类型不符', '文档切换', '修改原件', '文件名改变', '窗口切换', '正文改变'])(
    '%s时中止写入',
    async (reason) => {
      const { host, app, document, original } = setup();
      const bytes = await packageBytes(reason === '类型不符' ? 'xl/workbook.xml' : undefined);
      document.Saved = true;
      document.Content = { Text: '活动通知' };
      app.FileSystem = {
        Exists: () => true,
        ReadFileAsArrayBuffer: () => {
          if (reason === '文档切换')
            app.ActiveDocument = {
              ...document,
              Name: '另一篇.docx',
              FullName: 'C:/test/另一篇.docx',
            };
          if (reason === '修改原件') document.Saved = false;
          if (reason === '文件名改变') document.Name = '另一篇.docx';
          if (reason === '窗口切换') app.ActiveWindow = { Hwnd: 102 };
          if (reason === '正文改变') document.Content!.Text = '用户在备份期间修改的正文';
          return reason === '损坏' ? bytes.slice(0, 12) : bytes;
        },
      };
      const runner = new TaskRunner(host, new FeatureRegistry(features));
      const preview = await runner.prepare('text.enlarge', { fontSize: 24 });
      await expect(runner.execute(preview.id, { backupFile: true })).rejects.toThrow();
      expect(original.writes).toEqual([]);
      expect(runner.fileBackup).toBeUndefined();
    },
  );
  it.each(['application', 'source', 'filesystem'] as const)(
    '未保存原稿的%s返回新包装器时要求先保存，不调用副本接口或写入',
    async (fresh) => {
      const { app, document, original } = setup();
      document.Saved = false;
      document.SaveCopyAs = vi.fn();
      const read = vi.fn();
      app.FileSystem = { Exists: () => false, ReadFileAsArrayBuffer: read };
      const host = new WpsAdapter('text', backupApplication(app, fresh));
      const runner = new TaskRunner(host, new FeatureRegistry(features));
      const preview = await runner.prepare('text.enlarge', { fontSize: 24 });
      await expect(runner.execute(preview.id, { backupFile: true })).rejects.toMatchObject({
        code: 'STALE_SELECTION',
        message: expect.stringContaining('先在 WPS 保存原稿'),
      });
      expect(document.SaveCopyAs).not.toHaveBeenCalled();
      expect(read).not.toHaveBeenCalled();
      expect(original.writes).toEqual([]);
      expect(runner.fileBackup).toBeUndefined();
    },
  );
  it('无另存副本接口的未保存原稿须先保存', () => {
    const { host, app, document } = setup();
    document.Saved = false;
    app.FileSystem = { Exists: () => true, ReadFileAsArrayBuffer: vi.fn() };
    expect(host.canBackupFile).toBe(false);
  });
  it.each(['再次保存', '同路径重开', '正文改变', '复制失败'])(
    '备份有修改的文稿时出现%s，中止写入',
    async (reason) => {
      const { host, app, document, original } = setup();
      const bytes = await packageBytes();
      let created = false;
      document.Saved = false;
      document.Content = { Text: '活动通知' };
      document.SaveCopyAs = async () => {
        created = true;
        if (reason === '再次保存') document.Saved = true;
        if (reason === '同路径重开') app.ActiveDocument = { ...document };
        if (reason === '正文改变') document.Content = { Text: '活动通知\r新增段落' };
        return reason !== '复制失败';
      };
      app.FileSystem = { Exists: () => created, ReadFileAsArrayBuffer: () => bytes };
      const runner = new TaskRunner(host, new FeatureRegistry(features));
      const preview = await runner.prepare('text.enlarge', { fontSize: 24 });
      await expect(runner.execute(preview.id, { backupFile: true })).rejects.toThrow();
      expect(created).toBe(true);
      expect(original.writes).toEqual([]);
      expect(runner.fileBackup).toBeUndefined();
    },
  );
});

describe('WPS 字号修改与恢复的安全边界', () => {
  it('保留不同选区的原始区域，较早的选区发生冲突时可核对后接着恢复', async () => {
    const { host, app, original, other, selectionFor } = setup();
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const first = await runner.prepare('text.enlarge', { fontSize: 24 });
    await runner.execute(first.id);
    app.Selection = selectionFor(other);
    await runner.execute((await runner.prepare('text.bold')).id);
    original.size = 26;
    await expect(runner.undo(first.id)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
      message: expect.stringContaining('已恢复 1 / 2 步'),
    });
    expect(other.boldWrites).toEqual([-1, 0]);
    expect(original.writes).toEqual([24]);
    expect(runner.undoHistory.map(({ id }) => id)).toEqual([first.id]);
    original.size = 24;
    await runner.undo(first.id);
    expect(original.size).toBe(18);
    expect(other.size).toBe(12);
  });

  it('移动选区并重新读取后，仍只恢复原始区域', async () => {
    const { host, app, original, other, selectionFor } = setup();
    const before = await host.readSelection();
    const receipt = await host.apply({ type: 'text.resize', size: 22 }, before);
    expect(receipt.canUndo).toBe(true);
    expect(original.size).toBe(22);

    app.Selection = selectionFor(other);
    await host.readSelection();
    await host.undo(receipt);

    expect(original).toMatchObject({ text: before.text, size: 18, writes: [22, 18] });
    expect(other).toMatchObject({ size: 12, writes: [] });
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });

  it('位置改变时即使文字与字号相同，也拒绝旧预览', async () => {
    const { host, app, original, other, selectionFor } = setup();
    const before = await host.readSelection();
    other.text = original.text;
    other.size = original.size;
    app.Selection = selectionFor(other);

    await expect(host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(original.writes).toEqual([]);
    expect(other.writes).toEqual([]);
  });

  it.each(['text.resize', 'text.bold'] as const)(
    '跨 story 即使位置、文字与格式相同，也拒绝旧 %s 预览',
    async (type) => {
      const { host, app, original, other, selectionFor } = setup();
      original.storyType = 41;
      Object.assign(other, {
        text: original.text,
        start: original.start,
        end: original.end,
        size: original.size,
        bold: original.bold,
        storyType: 47,
      });
      const before = await host.readSelection();
      app.Selection = selectionFor(other);
      const after = await host.readSelection();
      expect(after).toMatchObject({
        targetId: before.targetId,
        text: before.text,
        fontSize: before.fontSize,
        bold: before.bold,
      });
      expect(after.revision).not.toBe(before.revision);

      await expect(
        host.apply(type === 'text.resize' ? { type, size: 22 } : { type, bold: true }, before),
      ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(original.writes).toEqual([]);
      expect(other.writes).toEqual([]);
      expect(original.boldWrites).toEqual([]);
      expect(other.boldWrites).toEqual([]);
    },
  );

  it.each(['text.resize', 'text.bold'] as const)(
    'Duplicate 属于另一 story 时，%s 在写入前拒绝',
    async (type) => {
      const { host, app, original, other, rangeFor, selectionFor } = setup();
      original.storyType = 41;
      Object.assign(other, {
        text: original.text,
        start: original.start,
        end: original.end,
        size: original.size,
        bold: original.bold,
        storyType: 47,
      });
      const before = await host.readSelection();
      const range = rangeFor(original);
      Object.defineProperty(range, 'Duplicate', { value: rangeFor(other) });
      const selection = selectionFor(original);
      Object.defineProperty(selection, 'Range', { value: range });
      app.Selection = selection;
      expect(await host.readSelection()).toEqual(before);

      await expect(
        host.apply(type === 'text.resize' ? { type, size: 22 } : { type, bold: true }, before),
      ).rejects.toMatchObject({ code: 'STALE_SELECTION' });
      expect(original.writes).toEqual([]);
      expect(other.writes).toEqual([]);
      expect(original.boldWrites).toEqual([]);
      expect(other.boldWrites).toEqual([]);
    },
  );

  it.each(['missing', 'throws'] as const)(
    '旧宿主 StoryType %s 时仍可修改并恢复字号',
    async (mode) => {
      const { host, app, original, rangeFor, selectionFor } = setup();
      const range = rangeFor(original);
      if (mode === 'missing') delete range.StoryType;
      else
        Object.defineProperty(range, 'StoryType', {
          get() {
            throw new Error('StoryType unavailable');
          },
        });
      Object.defineProperty(range, 'Duplicate', { value: range });
      const selection = selectionFor(original);
      Object.defineProperty(selection, 'Range', { value: range });
      app.Selection = selection;

      const before = await host.readSelection();
      const receipt = await host.apply({ type: 'text.resize', size: 22 }, before);
      await host.undo(receipt);
      expect(original.writes).toEqual([22, 18]);
      expect(original.boldWrites).toEqual([]);
      expect(original.text).toBe(before.text);
    },
  );

  it.each([
    [41, 47],
    [41, undefined],
    [undefined, 41],
  ])('保存的 Range story 从 %s 变为 %s 时拒绝恢复', async (beforeStory, afterStory) => {
    const { host, original } = setup();
    original.storyType = beforeStory;
    const receipt = await host.apply({ type: 'text.resize', size: 22 }, await host.readSelection());
    original.storyType = afterStory;

    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(original.writes).toEqual([22]);
  });

  it('切换到同位置同文字的另一 story 后仍只恢复保存的原 Range', async () => {
    const { host, app, original, other, selectionFor } = setup();
    original.storyType = 41;
    Object.assign(other, {
      text: original.text,
      start: original.start,
      end: original.end,
      size: 22,
      storyType: 47,
    });
    const receipt = await host.apply({ type: 'text.resize', size: 22 }, await host.readSelection());
    app.Selection = selectionFor(other);
    await host.readSelection();
    await host.undo(receipt);

    expect(original.writes).toEqual([22, 18]);
    expect(other.writes).toEqual([]);
  });

  it.each(['apply', 'undo'] as const)('%s 写入期间 story 改变时不报告成功', async (stage) => {
    const { host, app, original, rangeFor, selectionFor } = setup();
    original.storyType = 41;
    const range = rangeFor(original);
    let changeStoryOnWrite = stage === 'apply';
    Object.defineProperty(range.Font, 'Size', {
      get: () => original.size,
      set: (size: number) => {
        original.writes.push(size);
        original.size = size;
        if (changeStoryOnWrite) original.storyType = 47;
      },
    });
    Object.defineProperty(range, 'Duplicate', { value: range });
    const selection = selectionFor(original);
    Object.defineProperty(selection, 'Range', { value: range });
    app.Selection = selection;
    const before = await host.readSelection();

    if (stage === 'apply') {
      await expect(host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject({
        code: 'INVALID_PLAN',
      });
      expect(original.writes).toEqual([22]);
    } else {
      const receipt = await host.apply({ type: 'text.resize', size: 22 }, before);
      changeStoryOnWrite = true;
      await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'INVALID_PLAN' });
      await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
      expect(original.writes).toEqual([22, 18]);
    }
  });

  it.each(['text', 'size'] as const)('预览后 %s 改变时拒绝写入', async (field) => {
    const { host, original } = setup();
    const before = await host.readSelection();
    if (field === 'text') original.text = '最新通知';
    else original.size = 26;

    await expect(host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(original.writes).toEqual([]);
    expect(original[field]).toBe(field === 'text' ? '最新通知' : 26);
  });

  it('换文件后即使选区内容相同，也拒绝旧预览', async () => {
    const { host, app, original } = setup();
    const before = await host.readSelection();
    app.ActiveDocument = { Name: '另一份.docx', FullName: 'C:/test/另一份.docx' };

    await expect(host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(original.writes).toEqual([]);
  });

  it('核对快照后、获取写入句柄前切换文件时，也不能写入另一份同内容文档', async () => {
    const first = setup();
    const second = setup();
    second.document.Name = '另一份.docx';
    second.document.FullName = 'C:/test/另一份.docx';
    let applicationReads = 0;
    const host = new WpsAdapter('text', () => {
      applicationReads += 1;
      return applicationReads <= 2 ? first.app : second.app;
    });
    const before = await host.readSelection();

    await expect(host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(first.original.writes).toEqual([]);
    expect(second.original.writes).toEqual([]);
  });

  it.each([
    ['apply', 'document'],
    ['undo', 'document'],
    ['apply', 'readonly'],
    ['undo', 'readonly'],
  ] as const)(
    '%s 在读取独立 Range 格式时 %s 变化，必须先拒绝再允许回原文重试',
    async (phase, what) => {
      const { app, document, host, original, rangeFor } = setup();
      const range = rangeFor(original);
      const selectionRange = rangeFor(original);
      vi.spyOn(selectionRange, 'Duplicate', 'get').mockReturnValue(range);
      vi.spyOn(app.Selection!, 'Range', 'get').mockReturnValue(selectionRange);
      const before = await host.readSelection();
      const apply = () => host.apply({ type: 'text.resize', size: 22 }, before);
      const receipt = phase === 'undo' ? await apply() : undefined;
      vi.spyOn(range.Font, 'Size', 'get').mockImplementationOnce(() => {
        if (what === 'document')
          app.ActiveDocument = { ...document, FullName: 'C:/other/通知.docx' };
        else document.ReadOnly = true;
        return original.size;
      });
      const attempt = () => (receipt ? host.undo(receipt) : apply());
      const error = await attempt().catch((cause: unknown) => cause);
      expect(original.writes).toEqual(receipt ? [22] : []);
      expect(error).toMatchObject({
        code: what === 'document' ? 'STALE_SELECTION' : 'UNAVAILABLE',
      });
      app.ActiveDocument = document;
      document.ReadOnly = false;
      await attempt();
      expect(original.writes).toEqual(receipt ? [22, 18] : [22]);
    },
  );

  it('独立 Range 与刚读到的选区不一致时不写入', async () => {
    const { host, app, original, other, selectionFor, rangeFor } = setup();
    const before = await host.readSelection();
    app.Selection = { ...selectionFor(original), Range: rangeFor(other) };

    await expect(host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(original.writes).toEqual([]);
    expect(other.writes).toEqual([]);
  });

  it('写入句柄必须属于已经核对的文档', async () => {
    const first = setup();
    const second = setup();
    second.document.Name = '另一份.docx';
    second.document.FullName = 'C:/test/另一份.docx';
    const before = await first.host.readSelection();
    first.app.Selection = {
      ...first.selectionFor(first.original),
      Range: second.rangeFor(second.original),
    };

    await expect(first.host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject(
      { code: 'STALE_SELECTION' },
    );
    expect(first.original.writes).toEqual([]);
    expect(second.original.writes).toEqual([]);
  });

  it.each([
    { ReadOnly: true, ProtectionType: -1 },
    { ReadOnly: false, ProtectionType: 0 },
    { ReadOnly: false, ProtectionType: 3 },
  ])('拒绝修改只读或受保护文档：%j', async (protection) => {
    const { host, document, original } = setup();
    const before = await host.readSelection();
    Object.assign(document, protection);

    await expect(host.apply({ type: 'text.resize', size: 22 }, before)).rejects.toMatchObject({
      code: 'UNAVAILABLE',
    });
    expect(original).toMatchObject({ size: 18, writes: [] });
  });

  it.each([
    { ReadOnly: true, ProtectionType: -1 },
    { ReadOnly: false, ProtectionType: 0 },
  ])('文档修改后被保护时拒绝恢复：%j', async (protection) => {
    const { host, document, original } = setup();
    const receipt = await host.apply({ type: 'text.resize', size: 22 }, await host.readSelection());
    Object.assign(document, protection);

    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(original).toMatchObject({ size: 22, writes: [22] });
  });

  it.each(['text', 'size'] as const)('恢复不会覆盖目标区域后续的 %s 修改', async (field) => {
    const { host, original } = setup();
    const receipt = await host.apply({ type: 'text.resize', size: 22 }, await host.readSelection());
    if (field === 'text') original.text = '用户新改的通知';
    else original.size = 30;

    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(original.writes).toEqual([22]);
    expect(original[field]).toBe(field === 'text' ? '用户新改的通知' : 30);
  });

  it('在其他文件拒绝恢复，回到原文件后允许恢复', async () => {
    const { host, app, document, original } = setup();
    const receipt = await host.apply({ type: 'text.resize', size: 22 }, await host.readSelection());
    app.ActiveDocument = { Name: '另一份.docx', FullName: 'C:/test/另一份.docx' };
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(original.writes).toEqual([22]);

    app.ActiveDocument = document;
    await host.undo(receipt);
    expect(original).toMatchObject({ size: 18, writes: [22, 18] });
  });

  it('新的修改使未保留的旧恢复凭证失效，最新凭证只恢复最近一步', async () => {
    const { host, original } = setup();
    const first = await host.apply({ type: 'text.resize', size: 22 }, await host.readSelection());
    const second = await host.apply({ type: 'text.resize', size: 26 }, await host.readSelection());

    await expect(host.undo(first)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(original.size).toBe(26);
    await host.undo(second);
    expect(original).toMatchObject({ size: 22, writes: [22, 26, 22] });
  });

  it('真实 runner 保留连续字号修改并逐步恢复原始设置', async () => {
    const { host, original } = setup();
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const first = await runner.prepare('text.enlarge', { fontSize: 22 });
    await runner.execute(first.id);
    const second = await runner.prepare('text.enlarge', { fontSize: 26 });
    await runner.execute(second.id);
    expect(runner.undoHistory.map(({ id }) => id)).toEqual([second.id, first.id]);
    await runner.undo();
    expect(original).toMatchObject({ size: 22, writes: [22, 26, 22] });
    await runner.undo();
    expect(original).toMatchObject({ size: 18, writes: [22, 26, 22, 18] });
    expect(runner.canUndo).toBe(false);
  });

  it('关闭适配器后，旧预览与恢复凭证均不能继续操作', async () => {
    const { host, original } = setup();
    const before = await host.readSelection();
    const receipt = await host.apply({ type: 'text.resize', size: 22 }, before);
    host.dispose();

    await expect(host.readSelection()).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    await expect(host.apply({ type: 'text.resize', size: 26 }, before)).rejects.toMatchObject({
      code: 'EXPIRED_TASK',
    });
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(original).toMatchObject({ size: 22, writes: [22] });
  });
});

describe('WPS 加粗与取消加粗', () => {
  it.each([
    [0, false],
    [-1, true],
    [false, false],
    [true, true],
    [9999999, undefined],
    [1, undefined],
    [undefined, undefined],
  ])('仅将明确的原生粗细 %s 转为 %s', async (raw, expected) => {
    const { host, original } = setup();
    original.bold = raw as number | boolean | undefined;
    expect((await host.readSelection()).bold).toBe(expected);
  });

  it.each([false, true])('支持改为 %s 并恢复，只写 Bold', async (bold) => {
    const { host, original } = setup();
    original.bold = bold ? 0 : -1;
    const before = await host.readSelection();
    const receipt = await host.apply({ type: 'text.bold', bold }, before);
    expect((await host.readSelection()).bold).toBe(bold);
    await host.undo(receipt);
    expect((await host.readSelection()).bold).toBe(!bold);
    expect(original.boldWrites).toEqual(bold ? [-1, 0] : [0, -1]);
    expect(original.writes).toEqual([]);
    expect(original.text).toBe(before.text);
  });

  it('加粗不需要统一字号，也不写字号', async () => {
    const { host, original } = setup();
    original.size = 9999999;
    const receipt = await host.apply({ type: 'text.bold', bold: true }, await host.readSelection());
    await host.undo(receipt);
    expect(original.size).toBe(9999999);
    expect(original.writes).toEqual([]);
  });

  it.each([9999999, undefined])('粗细未知或混合 %s 时拒绝加粗', async (bold) => {
    const { host, original } = setup();
    original.bold = bold;
    await expect(
      host.apply({ type: 'text.bold', bold: true }, await host.readSelection()),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(original.boldWrites).toEqual([]);
  });

  it('预览后的粗细变化使旧字号和加粗计划都失效', async () => {
    const { host, original } = setup();
    const before = await host.readSelection();
    original.bold = -1;
    for (const plan of [
      { type: 'text.bold', bold: true },
      { type: 'text.resize', size: 22 },
    ] as const)
      await expect(host.apply(plan, before)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(original.boldWrites).toEqual([]);
    expect(original.writes).toEqual([]);
  });

  it('获取的独立 Range 粗细不同于快照时不写入', async () => {
    const { host, app, original, rangeFor, selectionFor } = setup();
    const before = await host.readSelection();
    const range = rangeFor(original);
    range.Font = { Size: 18, Bold: -1 };
    app.Selection = { ...selectionFor(original), Range: range };
    Object.defineProperty(range, 'Duplicate', { value: range });
    await expect(host.apply({ type: 'text.bold', bold: true }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(original.boldWrites).toEqual([]);
  });

  it('移动选区不影响加粗恢复位置', async () => {
    const { host, app, original, other, selectionFor } = setup();
    const receipt = await host.apply({ type: 'text.bold', bold: true }, await host.readSelection());
    app.Selection = selectionFor(other);
    await host.readSelection();
    await host.undo(receipt);
    expect(original.boldWrites).toEqual([-1, 0]);
    expect(other.boldWrites).toEqual([]);
  });

  it.each(['text', 'size', 'bold'] as const)('恢复加粗不会覆盖后来更改的 %s', async (field) => {
    const { host, original } = setup();
    const receipt = await host.apply({ type: 'text.bold', bold: true }, await host.readSelection());
    if (field === 'text') original.text = '新的正文';
    else if (field === 'size') original.size = 30;
    else original.bold = 0;
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    expect(original.boldWrites).toEqual([-1]);
  });

  it('换文件拒绝执行与恢复加粗', async () => {
    const { host, app, document, original } = setup();
    const before = await host.readSelection();
    const receipt = await host.apply({ type: 'text.bold', bold: true }, before);
    app.ActiveDocument = { Name: '另一份.docx', FullName: 'C:/test/另一份.docx' };
    await expect(host.undo(receipt)).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    await expect(host.apply({ type: 'text.bold', bold: false }, before)).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    app.ActiveDocument = document;
    await host.undo(receipt);
    expect(original.boldWrites).toEqual([-1, 0]);
  });

  it.each([{ ReadOnly: true }, { ProtectionType: 0 }])(
    '加粗尊重文档保护 %j',
    async (protection) => {
      const { host, document, original } = setup();
      Object.assign(document, protection);
      await expect(
        host.apply({ type: 'text.bold', bold: true }, await host.readSelection()),
      ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
      expect(original.boldWrites).toEqual([]);
    },
  );

  it('无法读取完整段落时拒绝段落格式操作', async () => {
    const { host, original } = setup();
    expect(host.info.capabilities).toContain('text.bold');
    expect(host.info.capabilities).toContain('paragraph.center');
    for (const plan of [
      { type: 'paragraph.center' },
      { type: 'paragraph.spacing', multiple: 1.5 },
      { type: 'paragraph.indent', points: 24 },
    ] as const)
      await expect(host.apply(plan, await host.readSelection())).rejects.toMatchObject({
        code: 'UNAVAILABLE',
      });
    expect(original.boldWrites).toEqual([]);
  });

  it.each(['text.resize', 'text.bold'] as const)(
    '插入光标即使返回右侧文字也拒绝 %s',
    async (type) => {
      const { host, original } = setup();
      original.end = original.start;
      const snapshot = await host.readSelection();
      expect(snapshot.text).toBe('');
      await expect(
        host.apply(type === 'text.resize' ? { type, size: 22 } : { type, bold: true }, snapshot),
      ).rejects.toMatchObject({ code: 'EMPTY_SELECTION' });
      expect(original.writes).toEqual([]);
      expect(original.boldWrites).toEqual([]);
    },
  );

  it('部分写入失败不能留下旧恢复凭证', async () => {
    const { host, app, original, rangeFor, selectionFor } = setup();
    const previous = await host.apply(
      { type: 'text.resize', size: 22 },
      await host.readSelection(),
    );
    const range = rangeFor(original);
    Object.defineProperty(range.Font, 'Bold', {
      get: () => original.bold,
      set: (value) => {
        original.bold = value;
        throw new Error('bridge failure');
      },
    });
    Object.defineProperty(range, 'Duplicate', { value: range });
    app.Selection = { ...selectionFor(original), Range: range };
    await expect(
      host.apply({ type: 'text.bold', bold: true }, await host.readSelection()),
    ).rejects.toMatchObject({ code: 'INVALID_PLAN' });
    await expect(host.undo(previous)).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
    expect(original.bold).toBe(-1);
  });
});

describe('WPS 表格换行能力关闭', () => {
  function sheetFixture() {
    const state = { widths: [10, 18], bold: [false, true], writes: [] as string[] };
    const book: WpsWorkbook = {
      Name: '费用.xlsx',
      FullName: 'C:\\work\\费用.xlsx',
      ReadOnly: false,
    };
    const sheet: WpsWorksheet = { Name: '费用', Parent: book, ProtectContents: false };
    const range: WpsSelection = {
      Rows: { Count: 2 },
      Columns: {
        Count: 2,
        AutoFit: () => {
          state.writes.push('autofit');
          state.widths = [20, 24];
        },
      },
      Areas: { Count: 1 },
      Row: 2,
      Column: 2,
      Address: '$B$2:$C$3',
      Worksheet: sheet,
      Value2: [
        ['项目', '金额'],
        ['甲', 12],
      ],
      Cells: {
        Item: (row, column): WpsSheetCell => ({
          get ColumnWidth() {
            return state.widths[column - 1]!;
          },
          set ColumnWidth(value) {
            state.writes.push(`width:${column}`);
            state.widths[column - 1] = value!;
          },
          MergeCells: false,
          WrapText: false,
          Font: {
            get Bold() {
              return state.bold[column - 1] ? -1 : 0;
            },
            set Bold(value: number | boolean | undefined) {
              state.writes.push(`bold:${row}:${column}`);
              state.bold[column - 1] = value === -1 || value === true;
            },
          },
        }),
      },
    };
    sheet.Range = (address) => {
      if (address !== range.Address) throw new Error(`Unexpected range ${address}`);
      return range;
    };
    const app: WpsApplication = {
      ActiveWorkbook: book,
      ActiveSheet: sheet,
      Selection: range,
      ActiveWindow: { Hwnd: 9 },
    };
    const host = new WpsAdapter('sheet', () => app);
    const registry = new FeatureRegistry([autofitColumns, emphasizeHeader, wrapCells]);
    return { state, host, app, book, registry, runner: new TaskRunner(host, registry) };
  }

  it('带打印预览的表格入口先为未保存改动创建唯一副本并读取副本', async () => {
    const { host, app, book, state, registry } = sheetFixture();
    const bytes = await packageBytes('xl/workbook.xml');
    let copy = '';
    book.Saved = false;
    book.SaveCopyAs = (path) => {
      copy = path;
    };
    app.FileSystem = {
      Exists: (path) => path === copy,
      ReadFileAsArrayBuffer: (path) => {
        expect(path).toBe(copy);
        expect(state.writes).toEqual([]);
        return bytes;
      },
    };
    const runner = new TaskRunner(
      withWpsPrintPreview(host, () => app),
      registry,
    );
    expect(runner.canBackupFile).toBe(true);
    await runner.execute((await runner.prepare('sheet.header')).id, { backupFile: true });
    expect(copy).toMatch(/^C:\\work\\费用-操作前备份-.+\.xlsx$/u);
    expect(runner.getFileBackup().bytes).toEqual(bytes);
    expect(state.writes.length).toBeGreaterThan(0);
  });

  it('已保存表格原稿的应用、工作簿与文件系统返回新包装器时读取磁盘备份后才写入', async () => {
    const { app, book, state, registry } = sheetFixture();
    const bytes = await packageBytes('xl/workbook.xml');
    book.Saved = true;
    book.SaveCopyAs = vi.fn();
    app.FileSystem = {
      Exists: () => true,
      ReadFileAsArrayBuffer: (path) => {
        expect(path).toBe('C:\\work\\费用.xlsx');
        expect(state.writes).toEqual([]);
        return bytes;
      },
    };
    const application = backupApplication(app, 'all');
    const host = new WpsAdapter('sheet', application);
    const runner = new TaskRunner(withWpsPrintPreview(host, application), registry);
    await runner.execute((await runner.prepare('sheet.header')).id, { backupFile: true });
    expect(book.SaveCopyAs).not.toHaveBeenCalled();
    expect(runner.getFileBackup().bytes).toEqual(bytes);
    expect(state.writes.length).toBeGreaterThan(0);
  });

  it('打印预览包装保留表格连续修改的恢复栈与只读选区摘要', async () => {
    const { state, host, app } = sheetFixture();
    const decorated = withWpsPrintPreview(host, () => app);
    const runner = new TaskRunner(
      decorated,
      new FeatureRegistry([autofitColumns, emphasizeHeader]),
    );
    const before = await host.readSelection({ includeSheetLayout: true });
    expect(await decorated.readSelectionSummary!()).toEqual({
      documentName: '费用.xlsx',
      targetId: '费用!$B$2:$C$3',
    });
    const first = await runner.prepare('sheet.autofit');
    await runner.execute(first.id);
    const second = await runner.prepare('sheet.header');
    await runner.execute(second.id);
    expect(runner.undoHistory.map(({ id }) => id)).toEqual([second.id, first.id]);
    expect(state.bold).toEqual([true, true]);
    await runner.undo(first.id);
    expect(runner.canUndo).toBe(false);
    expect(await host.readSelection({ includeSheetLayout: true })).toEqual(before);
  });

  it('不再声明换行能力，保留相邻表格能力并提供原生处理指引', () => {
    const { host, registry } = sheetFixture();
    expect(host.info.capabilities).not.toContain('sheet.wrap');
    expect(host.info.capabilities).toEqual(
      expect.arrayContaining([
        'selection.read',
        'sheet.autofit',
        'sheet.header',
        'sheet.print',
        'selection.locate',
        'history.undo',
      ]),
    );
    expect(registry.unavailableReason(wrapCells, host.info)).toBe('当前版本尚未接通这个功能');
    expect(registry.unavailableReason(autofitColumns, host.info)).toBeUndefined();
    expect(registry.unavailableReason(emphasizeHeader, host.info)).toBeUndefined();
    expect(host.info.notice).toContain('计算、定位、列宽、表头与页面设置');
    expect(host.info.notice).toContain('自动换行请使用 WPS 原生功能并核对行高');
  });

  it('预览换行在读取原生选区前拒绝', async () => {
    const application = vi.fn((): WpsApplication => {
      throw new Error('不应读取原生选区');
    });
    const host = new WpsAdapter('sheet', application);
    const runner = new TaskRunner(host, new FeatureRegistry([wrapCells]));
    await expect(runner.prepare('sheet.wrap')).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(application).not.toHaveBeenCalled();
    expect(runner.canUndo).toBe(false);
  });

  it.each(['sheet.autofit', 'sheet.header'] as const)(
    '换行预览及旧预览确认的拒绝不消耗已有 %s 恢复入口',
    async (featureId) => {
      const { state, host, runner } = sheetFixture();
      const before = await host.readSelection({ includeSheetLayout: true });
      const previous = await runner.prepare(featureId);
      await runner.execute(previous.id);
      expect(runner.canUndo).toBe(true);
      const writeCount = state.writes.length;
      expect(writeCount).toBeGreaterThan(0);

      await expect(runner.prepare('sheet.wrap')).rejects.toMatchObject({ code: 'UNAVAILABLE' });
      expect(runner.canUndo).toBe(true);

      // 模拟旧能力声明下已形成的预览，确认时使用当前撤下换行能力的宿主。
      const capabilities = host.info.capabilities;
      host.info.capabilities = [...capabilities, 'sheet.wrap'];
      let oldPreview;
      try {
        oldPreview = await runner.prepare('sheet.wrap');
      } finally {
        host.info.capabilities = capabilities;
      }
      const read = vi.spyOn(host, 'readSelection');
      const apply = vi.spyOn(host, 'apply');
      const undo = vi.spyOn(host, 'undo');
      await expect(runner.execute(oldPreview.id)).rejects.toMatchObject({ code: 'UNAVAILABLE' });
      expect(read).not.toHaveBeenCalled();
      expect(apply).not.toHaveBeenCalled();
      expect(undo).not.toHaveBeenCalled();
      expect(state.writes).toHaveLength(writeCount);
      expect(runner.canUndo).toBe(true);

      await runner.undo();
      expect(undo).toHaveBeenCalledOnce();
      expect(runner.canUndo).toBe(false);
      expect(await host.readSelection({ includeSheetLayout: true })).toEqual(before);
    },
  );

  it.each(['文本,保留\r', '文本，保留\r'])('清理选区 %j 提示避开段末回车', async (text) => {
    const { host, original } = setup();
    original.text = text;
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    await expect(runner.prepare('text.cleanPunctuation')).rejects.toThrow('避开段末回车');
    expect(original.text).toBe(text);
  });

  it('WPS 文字标点空格清理读回校验并可撤回原文', async () => {
    const { host, original } = setup();
    original.text = '投标人 应确认 3.14 万元 ,谢谢!';
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const preview = await runner.prepare('text.cleanPunctuation');
    expect(preview.summary).toContain('投标人应确认 3.14 万元，谢谢！');
    await runner.execute(preview.id);
    expect(original.text).toBe('投标人应确认 3.14 万元，谢谢！');
    await runner.undo();
    expect(original.text).toBe('投标人 应确认 3.14 万元 ,谢谢!');
  });
});
