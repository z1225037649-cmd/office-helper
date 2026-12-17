import { afterEach, describe, expect, it, vi } from 'vitest';
import { createAdapter } from '../index';
import { WpsAdapter } from './adapter';
import type { WpsApplication, WpsSelection, WpsWorkbook, WpsWorksheet } from './bridge';

function fixture() {
  const book: WpsWorkbook = { Name: '数据.xlsx', FullName: 'C:\\files\\数据.xlsx' };
  const sheet: WpsWorksheet = { Name: 'Data', Parent: book };
  const selection: WpsSelection = {
    Rows: { Count: 1 },
    Columns: { Count: 1 },
    Worksheet: sheet,
    Parent: sheet,
    Address(this: WpsSelection) {
      expect(this).toBe(selection);
      return '$A$2';
    },
    get Value2(): unknown {
      throw new Error('summary must not read cell values');
    },
    get Areas(): { Count: number } {
      throw new Error('summary must not inspect selection areas');
    },
  };
  const app: WpsApplication = {
    ActiveWorkbook: book,
    ActiveSheet: sheet,
    ActiveWindow: { Hwnd: 17 },
    Selection: selection,
  };
  const host = new WpsAdapter('sheet', () => app);
  return { app, book, sheet, selection, host };
}

describe('WPS 表格工作簿与选区上下文', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('正式入口连接和窗格刷新均不读整列，计算仍先检查 5,000 格限制', async () => {
    const { app, selection } = fixture();
    selection.Rows = { Count: 1048576 };
    selection.Address = '$A:$A';
    vi.stubGlobal('window', { Application: app });
    const host = await createAdapter('?host=wps&kind=sheet');
    await expect(host.readSelectionSummary!()).resolves.toEqual({
      documentName: '数据.xlsx',
      targetId: 'Data!$A:$A',
    });
    await expect(host.readSelection()).rejects.toMatchObject({ code: 'SELECTION_TOO_LARGE' });
    host.dispose();
    await expect(host.readSelectionSummary!()).rejects.toMatchObject({ code: 'EXPIRED_TASK' });
  });

  it.each(['window', 'address', 'sheet', 'fullName', 'parent'] as const)(
    '读值时原生上下文原地变动 %s，拒绝旧快照',
    async (field) => {
      const { app, book, sheet, selection, host } = fixture();
      Object.defineProperty(selection, 'Value2', {
        get() {
          if (field === 'window') app.ActiveWindow!.Hwnd = 18;
          if (field === 'address') selection.Address = '$H$14';
          if (field === 'sheet') sheet.Name = '新表';
          if (field === 'fullName') book.FullName = 'D:\\files\\数据.xlsx';
          if (field === 'parent') selection.Parent = { Name: '旧表', Parent: book };
          return 12;
        },
      });
      await expect(host.readSelection()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
    },
  );

  it('轻量摘要只读文件名、工作表及地址，且保留原生 Address 接收者', async () => {
    const { host } = fixture();
    await expect(host.readSelectionSummary()).resolves.toEqual({
      documentName: '数据.xlsx',
      targetId: 'Data!$A$2',
    });
  });

  it('兼容仅有最小原生字段的旧桥普通读取', async () => {
    const app: WpsApplication = {
      ActiveWorkbook: { Name: '旧表格.xlsx' },
      ActiveSheet: { Name: 'Sheet1' },
      Selection: {
        Rows: { Count: 1 },
        Columns: { Count: 1 },
        Address: 'A1',
        Value2: 12,
      },
    };
    const host = new WpsAdapter('sheet', () => app);
    await expect(host.readSelection()).resolves.toMatchObject({
      documentName: '旧表格.xlsx',
      targetId: 'Sheet1!A1',
      values: [[12]],
    });
  });

  it('同名工作表属于另一工作簿时拒绝拼出误导性摘要', async () => {
    const { app } = fixture();
    const otherBook: WpsWorkbook = { Name: '另一个数据.xlsx', FullName: 'D:\\files\\数据.xlsx' };
    const otherSheet: WpsWorksheet = { Name: 'Data', Parent: otherBook };
    app.ActiveSheet = otherSheet;
    app.Selection = {
      Rows: { Count: 1 },
      Columns: { Count: 1 },
      Address: '$A$2',
      Worksheet: otherSheet,
      Parent: otherSheet,
      Value2: 1,
    };
    const host = new WpsAdapter('sheet', () => app);
    await expect(host.readSelectionSummary()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
  });

  it('一个只读快照跨工作簿切换时不返回旧值与新文件的混合结果', async () => {
    const f = fixture();
    const otherBook: WpsWorkbook = { Name: '另一个数据.xlsx', FullName: 'D:\\files\\数据.xlsx' };
    const otherSheet: WpsWorksheet = { Name: 'Data', Parent: otherBook };
    const selection: WpsSelection = {
      Rows: { Count: 1 },
      Columns: { Count: 1 },
      Address: 'A2',
      Worksheet: f.sheet,
      Parent: f.sheet,
      get Value2() {
        f.app.ActiveWorkbook = otherBook;
        f.app.ActiveSheet = otherSheet;
        f.app.Selection = {
          Rows: { Count: 1 },
          Columns: { Count: 1 },
          Address: 'A2',
          Worksheet: otherSheet,
          Parent: otherSheet,
          Value2: 99,
        };
        return 12;
      },
    };
    f.app.Selection = selection;
    const host = new WpsAdapter('sheet', () => f.app);
    await expect(host.readSelection()).rejects.toMatchObject({ code: 'STALE_SELECTION' });
  });

  it.each([
    ['summary', 1],
    ['summary', 2],
    ['snapshot', 2],
  ] as const)('%s 在第 %i 次读取地址时切换到同名工作簿，拒绝旧结果', async (kind, step) => {
    const f = fixture();
    const otherBook: WpsWorkbook = { Name: '数据.xlsx', FullName: 'D:\\files\\数据.xlsx' };
    const otherSheet: WpsWorksheet = { Name: 'Data', Parent: otherBook };
    Object.defineProperty(f.selection, 'Value2', { value: 12 });
    let calls = 0;
    const address = vi.fn(function (this: WpsSelection) {
      expect(this).toBe(f.selection);
      if (++calls !== step) return 'A2';
      f.app.ActiveWorkbook = otherBook;
      f.app.ActiveSheet = otherSheet;
      f.app.Selection = {
        Rows: { Count: 1 },
        Columns: { Count: 1 },
        Address: 'A2',
        Worksheet: otherSheet,
        Parent: otherSheet,
        Value2: 99,
      };
      return 'A2';
    });
    f.selection.Address = address;
    const read = kind === 'summary' ? f.host.readSelectionSummary() : f.host.readSelection();
    await expect(read).rejects.toMatchObject({
      code: 'STALE_SELECTION',
    });
    expect(address).toHaveBeenCalledTimes(step);
  });
});
