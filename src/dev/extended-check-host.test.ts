import { afterEach, describe, expect, it, vi } from 'vitest';
import { WpsAdapter } from '../adapters/wps/adapter';
import { createExtendedObserver, type ExtendedNativeState } from './extended-check-host';
import {
  extendedMarker,
  extendedRows,
  fixtureText,
  peerFixtureConfig,
  type ExtendedConfig,
} from './extended-check-spec';

function config(kind: 'text' | 'sheet'): ExtendedConfig {
  const run = 'c'.repeat(32);
  const matrix = `wps-${kind}` as const;
  const fileName = `OfficeHelper-Extended-Test-${run}-${matrix}.${kind === 'text' ? 'docx' : 'xlsx'}`;
  const directory = `C:\\workspace\\output\\native\\extended\\${run}`;
  return {
    schema: 1,
    run,
    host: 'wps',
    kind,
    matrix,
    fileName,
    fixturePath: `${directory}\\fixtures\\${matrix}\\${fileName}`,
    resultDirectory: `${directory}\\results\\${matrix}`,
    text: fixtureText(run, matrix),
    values: structuredClone(extendedRows),
    notice: {
      title: `扩展诊断通知 ${run}`,
      time: '2026年11月28日 09:00（测试数据）',
      location: '隔离验收室（测试数据）',
      body: `${extendedMarker}\nRUN=${run}\nMATRIX=${matrix}`,
      contact: '测试联系人，不发送通知',
    },
  };
}

function sheetFixture(c: ExtendedConfig): ExtendedNativeState {
  const values: unknown[][] = Array.from({ length: 12 }, () => Array<unknown>(6).fill(''));
  values[0]!.splice(0, 3, extendedMarker, c.run, c.matrix);
  c.values.forEach((row, r) => values[r + 2]!.splice(1, 5, ...row));
  values[11]![1] = 'OFFICE_HELPER_EXTENDED_OUTSIDE';
  values[11]![5] = 909;
  const formulas = Array.from({ length: 12 }, () => Array<string | null>(6).fill(null));
  formulas[7]![5] = '=SUM(F4:F5)';
  return {
    path: c.fixturePath,
    values,
    formulas,
    second: [['OFFICE_HELPER_EXTENDED_SECOND_SHEET', c.run, c.matrix]],
    catalogue: ['ExtendedData', 'ScopeSentinel'],
    hidden: Array.from({ length: 12 }, (_, r) => r === 8),
    rowHeights: Array.from({ length: 12 }, (_, r) => (r === 8 ? 0 : 15)),
  };
}

afterEach(() => vi.unstubAllGlobals());

describe('WPS 有界 peer 观察不放宽普通 read', () => {
  it('正文 peer 必须精确同轮路径和完整正文，原 read 仍只接受原文件', async () => {
    const c = config('text');
    const peer = peerFixtureConfig(c);
    const doc = (expected: ExtendedConfig) => ({
      Name: expected.fileName,
      FullName: expected.fixturePath,
      Content: { Text: expected.text },
    });
    const app = { ActiveDocument: doc(c) };
    vi.stubGlobal('window', { Application: app });
    const observer = createExtendedObserver(new WpsAdapter('text'), c);
    await expect(observer.read()).resolves.toMatchObject({ path: c.fixturePath });
    await expect(observer.readPeer!()).rejects.toThrow('不是本轮专用样本');
    app.ActiveDocument = doc(peer);
    await expect(observer.readPeer!()).resolves.toEqual({
      path: peer.fixturePath,
      text: peer.text,
    });
    await expect(observer.read()).rejects.toThrow('不是本轮专用样本');
    app.ActiveDocument.Content.Text = `${peer.text}\nextra`;
    await expect(observer.readPeer!()).rejects.toThrow('完整标记');
    app.ActiveDocument = doc(peer);
    app.ActiveDocument.FullName = peer.fixturePath.replaceAll(peer.run, 'd'.repeat(32));
    await expect(
      Reflect.apply(observer.readPeer!, observer, [app.ActiveDocument.FullName]),
    ).rejects.toThrow('不是本轮专用样本');
  });

  it('表格 peer 核对完整矩阵、公式、隐藏行和第二表，读取不调用任何写接口', async () => {
    const c = config('sheet');
    const peer = peerFixtureConfig(c);
    let state = sheetFixture(c);
    const writes = vi.fn();
    const second = {
      UsedRange: { Row: 1, Column: 1, Rows: { Count: 1 }, Columns: { Count: 3 } },
      Range: () => ({ Value2: state.second, Cells: { Item: () => ({ Formula: '' }) } }),
    };
    const sheet = {
      UsedRange: { Row: 1, Column: 1, Rows: { Count: 12 }, Columns: { Count: 6 } },
      Activate: writes,
      Range: (address: string) => {
        if (address === 'A1:F12')
          return {
            Value2: state.values,
            Cells: {
              Item: (row: number, column: number) => ({
                Formula: state.formulas![row - 1]![column - 1] ?? '',
                ColumnWidth: 11,
                Font: { Bold: false },
                WrapText: false,
                Select: writes,
              }),
            },
          };
        const row = Number(address.slice(1)) - 1;
        return { RowHeight: state.rowHeights![row], EntireRow: { Hidden: state.hidden![row] } };
      },
    };
    vi.stubGlobal('window', {
      Application: {
        ActiveWorkbook: {
          get FullName() {
            return state.path;
          },
          Sheets: { Count: 2, Item: (index: number) => ({ Name: state.catalogue![index - 1] }) },
          Worksheets: { Item: (name: string) => (name === 'ExtendedData' ? sheet : second) },
          SaveCopyAs: writes,
          ExportAsFixedFormat: writes,
        },
      },
    });
    const observer = createExtendedObserver(new WpsAdapter('sheet'), c);
    await expect(observer.read()).resolves.toMatchObject({ path: c.fixturePath });
    state = sheetFixture(peer);
    const before = structuredClone(state);
    await expect(observer.readPeer!()).resolves.toMatchObject({
      path: peer.fixturePath,
      values: state.values,
    });
    expect(state).toEqual(before);
    await expect(observer.read()).rejects.toThrow('不是本轮专用样本');
    state.formulas![7]![5] = '=SUM(F4:F6)';
    await expect(observer.readPeer!()).rejects.toThrow('完整原生矩阵');
    state = sheetFixture(peer);
    state.second![0]![1] = 'd'.repeat(32);
    await expect(observer.readPeer!()).rejects.toThrow('完整原生矩阵');
    state = sheetFixture(peer);
    state.hidden![8] = false;
    state.rowHeights![8] = 15;
    await expect(observer.readPeer!()).rejects.toThrow('完整原生矩阵');
    expect(writes).not.toHaveBeenCalled();
  });
});
