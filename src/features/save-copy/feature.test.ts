import { describe, expect, it, vi } from 'vitest';
import type { HostAdapter, SelectionSnapshot } from '../../core/contracts';
import { validateExtendedPlan } from '../../core/extended-actions';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import { exportPdf } from './feature';

const selection: SelectionSnapshot = {
  documentId: 'source',
  documentName: '原稿.xlsx',
  kind: 'sheet',
  targetId: 'A1',
  targetLabel: 'A1',
  revision: 'v1',
  values: [['文字']],
};

describe('显式独立打印副本计划', () => {
  it('默认普通 PDF 的计划不带模式，仍保留指定选区', () => {
    const result = exportPdf.prepare(selection, { fileName: '结果.pdf', exportScope: 'selection' });
    expect(result.plan).toEqual({
      type: 'document.exportPdf',
      fileName: '结果.pdf',
      scope: 'selection',
    });
    expect(result.summary).not.toContain('独立打印副本');
    expect(result.summary).toContain('仅当前选区「A1」');
    expect(result.summary).not.toContain('忽略原打印区域');
  });
  it.each(['document', 'activeSheet'] as const)('明确 %s PDF 不局限于原打印区域', (exportScope) => {
    const result = exportPdf.prepare(selection, { fileName: '结果.pdf', exportScope });
    expect(result.summary).toContain(exportScope === 'document' ? '整个工作簿' : '仅当前工作表');
    expect(result.summary).toContain('忽略原打印区域');
    expect(result.summary).toContain('首末行列');
  });
  it('预览具体列出副本范围、允许的排版、关闭及保留行为', () => {
    const result = exportPdf.prepare(selection, {
      fileName: '结果.pdf',
      pdfExportMode: 'printCopy',
    });
    expect(result.plan).toEqual({
      type: 'document.exportPdf',
      fileName: '结果.pdf',
      mode: 'printCopy',
    });
    expect(result.summary).toContain('同目录会保留两份新建的 .xlsx');
    expect(result.summary).toContain('不写入单元格内容、公式或隐藏行');
    expect(result.summary).toContain('不保存方式关闭副本');
    expect(result.summary).toContain('工作副本保留原排版');
    expect(result.summary).toContain('只读复开打印副本');
    expect(result.confirmLabel).toBe('确认创建打印副本并导出');
  });
  it.each(['selection', 'activeSheet'] as const)('拒绝以 %s 伪装整个工作簿副本', (scope) => {
    expect(() =>
      validateExtendedPlan({
        type: 'document.exportPdf',
        fileName: '结果.pdf',
        mode: 'printCopy',
        scope,
      }),
    ).toThrow('整个工作簿');
  });
  it.each(['原稿.xlsm', '原稿.xls', '原稿.csv', '原稿.docx'])('拒绝 %s', (documentName) => {
    expect(() =>
      exportPdf.prepare(
        { ...selection, documentName },
        { fileName: '结果.pdf', pdfExportMode: 'printCopy' },
      ),
    ).toThrow('.xlsx');
  });
  it('非法模式不能经过计划验证', () => {
    expect(() =>
      validateExtendedPlan({
        type: 'document.exportPdf',
        fileName: '结果.pdf',
        mode: 'unknown' as 'direct',
      }),
    ).toThrow('导出方式');
  });
  it.each(['office', 'mock'] as const)('拒绝 %s 宿主，且不调用其普通导出', async (id) => {
    const host: HostAdapter = {
      info: {
        id,
        kind: 'sheet',
        label: id,
        capabilities: ['selection.read', 'document.exportPdf'],
      },
      readSelection: vi.fn(async () => selection),
      apply: vi.fn(),
      undo: vi.fn(),
      dispose: vi.fn(),
    };
    const runner = new TaskRunner(host, new FeatureRegistry([exportPdf]));
    await expect(
      runner.prepare('document.exportPdf', { fileName: '结果.pdf', pdfExportMode: 'printCopy' }),
    ).rejects.toMatchObject({ code: 'UNAVAILABLE' });
    expect(host.apply).not.toHaveBeenCalled();
    expect(runner.history).toHaveLength(0);
  });
  it('WPS 表格允许预览显式模式，尚未执行任何原生操作', async () => {
    const host: HostAdapter = {
      info: {
        id: 'wps',
        kind: 'sheet',
        label: 'WPS',
        capabilities: ['selection.read', 'document.exportPdf'],
      },
      readSelection: vi.fn(async () => selection),
      apply: vi.fn(),
      undo: vi.fn(),
      dispose: vi.fn(),
    };
    const runner = new TaskRunner(host, new FeatureRegistry([exportPdf]));
    expect(
      (
        await runner.prepare('document.exportPdf', {
          fileName: '结果.pdf',
          pdfExportMode: 'printCopy',
        })
      ).confirmLabel,
    ).toContain('打印副本');
    expect(host.apply).not.toHaveBeenCalled();
  });
});
