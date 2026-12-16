import { describe, expect, it } from 'vitest';
import { features } from '../../src/features';
import { LocalIntentProvider } from '../../src/services/intent';

const provider = new LocalIntentProvider();
describe('WPS 当前选区财务意图', () => {
  it.each(['生成公式', '写入公式', '公式向导', '请帮我生成公式。'])(
    '打开向导 %s',
    async (input) => {
      expect(await provider.resolve(input, features)).toEqual({
        type: 'match',
        featureId: 'sheet.writeFormula',
      });
    },
  );
  it.each([
    ['生成公式 求和 B2:B20', '求和 B2:B20'],
    [
      '请帮我写入公式：查找 A2 在 SalesData!A2:A20 返回 SalesData!C2:C20',
      '查找 A2 在 SalesData!A2:A20 返回 SalesData!C2:C20',
    ],
    [
      '生成公式 条件求和 B2:B20 大于 80 且 C2:C20 等于 "Paid A" 求和 D2:D20',
      '条件求和 B2:B20 大于 80 且 C2:C20 等于 "Paid A" 求和 D2:D20',
    ],
    [
      '生成公式 条件计数 B2:B20 大于 80 且 C2:C20 不等于 "取消"',
      '条件计数 B2:B20 大于 80 且 C2:C20 不等于 "取消"',
    ],
  ])('完整消费公式要求并保留工作表和条件 %s', async (input, request) => {
    expect(await provider.resolve(input!, features)).toEqual({
      type: 'match',
      featureId: 'sheet.writeFormula',
      parameters: { formula: { mode: 'phrase', request } },
    });
  });
  it.each([
    '不要生成公式 求和B2:B20',
    '生成公式 求和B2:B20然后清洗金额',
    '生成公式 =SUM(B2:B20)',
    '生成公式 求和B2:B20并写入D2',
    '我昨天听说生成公式',
  ])('不丢弃否定、额外动作和指定目标 %s', async (input) => {
    expect(await provider.resolve(input, features)).toMatchObject({ type: 'clarify' });
  });
  it.each(['清洗金额', '清洗选区金额', '金额转数值', '请把当前选区清洗金额一下'])(
    '只打开当前选区金额表单 %s',
    async (input) => {
      expect(await provider.resolve(input, features)).toEqual({
        type: 'match',
        featureId: 'sheet.cleanValues',
      });
    },
  );
  it.each([
    '不要清洗金额',
    '清洗金额到第3列',
    '清洗金额但排除隐藏行',
    '将A1:B2金额转数值',
    '清洗金额然后删除空行',
  ])('不能猜测范围或忽略条件 %s', async (input) => {
    const result = await provider.resolve(input, features);
    expect(result.type).not.toBe('match');
  });
  it('原有求和和平均值仍是报告，不默认写入', async () => {
    expect(await provider.resolve('求和', features)).not.toMatchObject({
      featureId: 'sheet.writeFormula',
    });
    expect(await provider.resolve('算一下选中范围的平均值', features)).toMatchObject({
      type: 'match',
      featureId: 'sheet.average',
    });
    expect(
      await provider.resolve(
        '生成公式 求和B2:B20',
        features.filter((feature) => feature.id !== 'sheet.writeFormula'),
      ),
    ).not.toMatchObject({ featureId: 'sheet.writeFormula' });
  });
});
