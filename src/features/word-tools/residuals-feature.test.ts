import { describe, expect, it } from 'vitest';
import { MockAdapter } from '../../adapters/mock/adapter';
import { FeatureRegistry } from '../../core/registry';
import { TaskRunner } from '../../core/runner';
import { features } from '..';

describe('全文交标残留词只读检查', () => {
  it('扫描占位符与旧项目词，返回可校验偏移与只读报告', async () => {
    const host = new MockAdapter('text');
    (
      host as unknown as {
        documentParagraphs: {
          index: number;
          text: string;
          style: string;
          isListItem: boolean;
          inTable: boolean;
        }[];
      }
    ).documentParagraphs = [
      {
        index: 0,
        text: '本项目采购人为【请填写采购人】，旧项目名称XX项目需核对。',
        style: 'Normal',
        isListItem: false,
        inTable: false,
      },
      {
        index: 1,
        text: '联系单位：某老客户单位，待补充营业执照。',
        style: 'Normal',
        isListItem: false,
        inTable: true,
      },
    ];
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const preview = await runner.prepare('document.checkResiduals', {
      residualTerms: '某老客户单位\n',
    });
    expect(preview.changesDocument).toBe(false);
    const result = await runner.execute(preview.id);
    expect(result.canUndo).toBe(false);
    expect(result.findings).toHaveLength(4);
    expect(result.findings!.map((f) => f.description)).toEqual([
      expect.stringContaining('【请填写采购人】'),
      expect.stringContaining('XX项目'),
      expect.stringContaining('某老客户单位'),
      expect.stringContaining('待补充'),
    ]);
  });

  it('无残留词时提示已扫描段数并提醒人工复核页眉页脚', async () => {
    const host = new MockAdapter('text');
    const runner = new TaskRunner(host, new FeatureRegistry(features));
    const preview = await runner.prepare('document.checkResiduals', { residualTerms: '' });
    const result = await runner.execute(preview.id);
    expect(result.findings).toBeUndefined();
    expect(result.message).toContain('未发现常见占位符');
  });
});
