import { describe, expect, it } from 'vitest';
import * as XLSX from '@e965/xlsx';
import { serializeSheetBatchXlsx } from '../sheet-batch/xlsx';
import { financialMoney } from './checks';
import { bidExport } from './exports';
import { inspectBid } from './inspect';
import { readLibrary, saveLibrary } from './library';
import { emptyReview } from './model';

function inspect(tender: string, response = '', materials: string[] = []) {
  return inspectBid(
    { fileName: '招标.txt', text: tender },
    { fileName: '应答.txt', text: response },
    materials.map((text) => ({ fileName: '材料.txt', text })),
    '2026-12-13',
  );
}

describe('招标条款与应答、材料', () => {
  it('识别跨章节的分行条款，保留原文行号，排除豁免项', () => {
    const results = inspect(
      '一、资格要求\r\n\r\n投标人必须具备营业执照。\r\n无需提供许可证。\r\n技术参数\n内存 ≥ 16 GB\n商务要求\n交货期为 10 天\n评分标准\n类似业绩每个 2 分。\n开标时间：2027年1月1日',
    );
    expect(results.map((item) => item.category)).toEqual([
      'qualification',
      'technical',
      'commercial',
      'scoring',
      'deadline',
    ]);
    expect(results[0]?.original.line).toBe(3);
    expect(results[0]?.materialRequired).toBe(true);
    expect(results.every((item) => !item.possibleOmission)).toBe(true);
  });
  it('对照两套来源，保留同名材料编号与位置，区分候选和可能漏项', () => {
    const results = inspect(
      '★必须提交营业执照，否则废标。\n须提交纳税证明。\n无需提供复印件，但须提交授权书。',
      '公司信息\n附营业执照。',
      ['营业执照\n副本', '其他\n营业执照正本'],
    );
    expect(results[0]).toMatchObject({
      critical: true,
      materialRequired: true,
      response: { line: 2 },
      evidence: [
        { source: '材料 1 · 材料.txt', line: 1 },
        { source: '材料 2 · 材料.txt', line: 2 },
      ],
    });
    expect(results[1]?.reason).toMatch(/可能漏答.*可能缺件/u);
    expect(results[2]?.materialRequired).toBe(true);
    expect(results[2]?.reason).toContain('可能缺件');
  });
  it('材料的匹配不能代替应答，豁免与非废标提示不作为风险', () => {
    const results = inspect(
      '无需提交许可证。\n复印件缺失不构成废标。\n须提交营业执照。',
      '未列出附件',
      ['营业执照'],
    );
    expect(results).toHaveLength(1);
    expect(results[0]).toMatchObject({ possibleOmission: true, critical: false });
    expect(results[0]?.reason).not.toContain('缺件');
  });
  it.each([
    '无需提供营业执照，但须提交授权书。',
    '须提交授权书；营业执照可不提供。',
    '营业执照不必提交但必须提供授权书。',
    '不须提供营业执照，不过须提交授权书。',
  ])('豁免内容不参与应答或证明匹配，原文保留：%s', (text) => {
    const [missing] = inspect(text, '营业执照', ['营业执照']);
    expect(missing).toMatchObject({
      original: { text },
      materialRequired: true,
      possibleOmission: true,
      attention: true,
      evidence: [],
    });
    expect(missing?.response).toBeUndefined();
    expect(missing?.reason).toMatch(/可能漏答.*可能缺件/u);
    const [found] = inspect(text, '营业执照\n授权书', ['营业执照', '授权书']);
    expect(found).toMatchObject({
      response: { line: 2 },
      evidence: [{ source: '材料 2 · 材料.txt' }],
      attention: false,
    });
  });
  it('保留说明豁免原因的义务，授权书本身仍可免交', () => {
    const [item] = inspect('投标人必须说明无需提供授权书的原因。', '无需提供授权书的原因如下。');
    expect(item).toMatchObject({ materialRequired: false, response: { line: 1 } });
  });
  it('没有任何来源时拒绝空运行', () => {
    expect(() => inspect('')).toThrow('请添加');
  });
});

describe('投标信息、金额与有效期', () => {
  it('比较两份文件对应字段，统一半角、千分位、万元及日期格式', () => {
    const result = inspect(
      '项目名称：测试甲\n项目编号：A-01\n报价：1.2万元\n投标日期：2026年12月12日',
      '项目名称：测试乙，项目编号：A-02\n投标人名称：星甲公司\n公司名称：星乙公司\n投标报价：￥12,000.00元\n总报价：12300元\n投标日期：2026/12/12\n投标日期：2026-12-14',
    );
    expect(
      result
        .filter((item) => item.category === 'consistency')
        .map((item) => item.reason.split('前')[0]),
    ).toEqual(['项目名称', '项目编号', '公司名称', '投标日期']);
    expect(result.filter((item) => item.category === 'amount')).toMatchObject([
      { related: { line: 3 }, original: { line: 5 }, attention: true },
    ]);
  });
  it.each([
    ['壹亿零壹万零壹元零伍分', 10001000105n],
    ['壹拾贰万叁仟肆佰伍拾陆元柒角捌分', 12345678n],
    ['零圆伍角整', 50n],
    ['叁拾贰元正', 3200n],
    ['壹佰佰元整', undefined],
  ] as const)('解析金融大写 %s', (text, expected) => {
    expect(financialMoney(text)).toBe(expected);
  });
  it('同一行或相邻行的大小写按分比对，不跨文件配对', () => {
    const result = inspect(
      '金额大写：叁元整',
      '小写：4元\n\n大写：壹仟贰佰元伍角\n小写：￥1,200.50\n金额（大写）：贰元整，小写：3元',
    );
    expect(result.filter((item) => item.category === 'amount')).toMatchObject([
      { attention: false, related: { line: 3 }, original: { line: 4 } },
      { attention: true, original: { line: 5 } },
    ]);
  });
  it.each([
    '投标报价：小写1200元，大写壹仟贰佰元整',
    '投标报价：大写壹仟贰佰元整，小写：￥1,200.00元',
    '投标总价：（大写）人民币壹仟贰佰元整；（小写）0.12万元',
    '总报价（小写）：0.000012亿元，大写：壹仟贰佰元整',
    '报价：大写壹仟贰佰元整\n小写：1200元',
    '报价：小写1200元\n大写：壹仟贰佰元整',
  ])('大小写顺序和单位不影响报价比对：%s', (text) => {
    const rows = inspect('投标报价：1200元', text).filter((item) => item.category === 'amount');
    expect(rows).toHaveLength(1);
    expect(rows[0]?.attention).toBe(false);
    expect(rows[0]?.reason).toMatch(/大写折合 1200\.00 元.*小写为 1200\.00 元.*两者一致/u);
  });
  it.each([
    '投标报价：小写1美元，大写壹元整',
    '投标报价：大写壹元整，小写：1千元',
    '投标报价：小写1.00000000001亿元，大写壹亿元整',
    '投标报价：大写壹佰佰元整，小写：1元',
    '投标报价：小写1元，大写无法辨认',
    '投标报价：小写1美元\n大写：壹元整',
  ])('无效金额仅提示一次手工核对：%s', (text) => {
    const rows = inspect('', text);
    expect(rows).toHaveLength(1);
    expect(rows[0]?.attention).toBe(true);
    expect(rows[0]?.reason).toContain('手工核对');
  });
  it('同一行多字段保持独立，报价差异和大小写差异分别保留', () => {
    const items = inspect(
      '项目编号：A，报价：1万元，投标日期：2026-12-01',
      '项目编号：B，报价：大写壹万元整，小写：1亿元，投标日期：2026-12-02',
    ).filter((item) => item.category === 'amount' || item.category === 'consistency');
    expect(items.map((item) => item.reason)).toEqual([
      expect.stringContaining('项目编号前后不同'),
      expect.stringMatching(/报价前后不同.*1万元.*1亿元/u),
      expect.stringContaining('投标日期前后不同'),
      expect.stringMatching(/10000\.00 元.*100000000\.00 元.*不一致/u),
    ]);
  });
  it('数量与单价按十进制相乘，精确到分，保留不一致金额', () => {
    const rows = inspect(
      '',
      '数量：3，单价：0.10元，合计：0.30元\n数量2.5 单价 1.25 元 总价3.11元',
    );
    expect(rows.map((row) => row.attention)).toEqual([false, true]);
    expect(rows[1]?.reason).toMatch(/3.13 元.*3.11 元/u);
  });
  it('字段、行合计和大小写均按元、万元和亿元换算到分', () => {
    const items = inspect(
      '投标报价：人民币 1.0000000001 亿元',
      '总报价：10000.000001 万元\n报价：￥100,000,000.01元\n报价：1元\n' +
        '数量：2，单价：人民币 1 亿元，合计：20,000万元\n' +
        '大写：壹亿元零壹分，小写：￥1.0000000001亿元\n大写：壹元整，小写：1亿元',
    ).filter((item) => item.category === 'amount');
    expect(items.map((item) => item.attention)).toEqual([true, false, false, true]);
    expect(items[0]?.reason).toMatch(/报价前后不同.*1.0000000001 亿元.*1元/u);
    expect(items[1]?.reason).toContain('200000000.00 元');
    expect(items[2]?.reason).toContain('100000000.01 元');
    expect(items[3]?.reason).toMatch(/1.00 元.*100000000.00 元.*不一致/u);
  });
  it.each(['1美元', '1万亿', '1千元', '1.00000000001亿元', '1,23元', '1e8元', '1%', '1（万元）'])(
    '拒绝将不可靠的金额 %s 截成整数元',
    (amount) => {
      const rows = inspect(
        '',
        `报价：${amount}\n数量：2，单价：${amount}，合计：2元\n大写：壹元整，小写：${amount}`,
      );
      expect(rows).toHaveLength(3);
      for (const row of rows) {
        expect(row.attention).toBe(true);
        expect(row.reason).toContain('手工');
      }
    },
  );
  it('检查已过期、当日、30 天边界、较远有效期和非法日期', () => {
    const rows = inspect('', '投标有效期：90天\n证书到期日：2026-12-12', [
      '有效期至2026年12月13日\n资质证书有效期：2025/1/1至2027/1/12\n有效至2027.1.13\n执照有效期至2027-02-29\n营业执照有效期：长期',
    ]);
    expect(rows.map((row) => row.attention)).toEqual([true, true, true, false, true]);
    expect(rows[0]?.reason).toContain('已过期 1 天');
    expect(rows[1]?.reason).toContain('当天到期');
    expect(rows[2]?.reason).toContain('还剩 30 天');
    expect(rows[4]?.reason).toContain('请查证原件');
  });
  it.each([
    '证书有效期至2026-12-12，复审日期：2027-12-12',
    '证书有效期：自2025/1/1起至2026/12/12，发证日期：2025/1/1',
    '证书有效期：自2025/1/1起，至2026/12/12，发证日期：2025/1/1',
    '资质有效期限：2025.1.1—2026.12.12 复查日2027.1.1',
    '资质有效期：2025-01-01 - 2026-12-12，变更日期：2026-01-01',
    '证书到期日期：2026年12月12日；打印日期：2026年12月13日',
  ])('只按有效期字段的到期日核对：%s', (text) => {
    const [row] = inspect('', '', [text]);
    expect(row?.attention).toBe(true);
    expect(row?.reason).toContain('已过期 1 天');
  });
  it.each([
    '证书有效期自2025-01-01，复审日期：2027-12-12',
    '证书有效期至：待定，复审日期：2027-12-12',
    '证书有效期：2025-01-01至，复审日期：2027-12-12',
    '证书有效期：2026-02-29至2027-12-12',
    '证书有效期：2028-12-12至2027-12-12',
  ])('缺失、非法或倒序期限提示查证：%s', (text) => {
    const [row] = inspect('', '', [text]);
    expect(row?.attention).toBe(true);
    expect(row?.reason).toContain('请查证原件');
  });
});

describe('复核输出与材料库', () => {
  it('报告回读中有效报价只给一条比对结论，无效报价只给一条核对提示', () => {
    const items = inspect(
      '',
      '投标报价：小写1200元，大写壹仟贰佰元整\n投标报价：大写壹仟贰佰元整，小写：￥1,200.00元\n投标报价：小写1200美元，大写壹仟贰佰元整',
    );
    const { columns, rows } = bidExport('report', items, {});
    const book = XLSX.read(serializeSheetBatchXlsx(columns, rows), { type: 'array' });
    const sheet = book.Sheets[book.SheetNames[0]!]!;
    expect(sheet['!ref']).toBe('A1:L4');
    expect(sheet.J2.v).toContain('两者一致');
    expect(sheet.J3.v).toContain('两者一致');
    expect(sheet.J4.v).toContain('手工核对');
  });
  it('检查报告回读保留真实差额、到期日及缺件依据', () => {
    const tender = '无需提供营业执照，但须提交授权书。';
    const items = inspect(tender, '营业执照\n数量：2，单价：1亿元，合计：2元', [
      '营业执照\n证书有效期至2026-12-12，复审日期：2027-12-12',
    ]);
    const { columns, rows } = bidExport('report', items, {});
    const bytes = serializeSheetBatchXlsx(columns, rows);
    const book = XLSX.read(bytes, { type: 'array' });
    const sheet = book.Sheets[book.SheetNames[0]!]!;
    expect(sheet.C2.v).toBe(tender);
    expect(sheet.F2?.v ?? '').toBe('');
    expect(sheet.H2?.v ?? '').toBe('');
    expect(sheet.J2.v).toMatch(/可能漏答.*可能缺件/u);
    expect(sheet.J3.v).toMatch(/200000000.00 元.*2.00 元.*不一致/u);
    expect(sheet.J4.v).toContain('有效期至 2026-12-12，已过期 1 天');
  });
  it('四种工作簿可回读原文、候选与人工意见，字符串不变为公式', () => {
    const items = inspect(
      '技术要求：必须支持离线运行。\n商务要求：付款期限30天。\n须提供营业执照。',
      '我方支持离线运行。',
      ['营业执照'],
    );
    const reviews = {
      0: {
        ...emptyReview,
        status: '已核实' as const,
        materials: ['材料 1 · 材料.txt'],
        response: '=1+2',
        note: '人工说明',
      },
    };
    for (const kind of ['technical', 'commercial', 'materials', 'report'] as const) {
      const { fileName, columns, rows } = bidExport(kind, items, reviews);
      expect(fileName).toMatch(/\.xlsx$/u);
      expect(rows).toHaveLength(kind === 'report' ? 3 : kind === 'materials' ? 2 : 1);
      const book = XLSX.read(serializeSheetBatchXlsx(columns, rows), { type: 'array' });
      const sheet = book.Sheets[book.SheetNames[0]!]!;
      expect(sheet.B2.v).toContain('招标.txt 第');
      if (kind !== 'commercial') {
        expect(sheet.G2).toMatchObject({ v: '=1+2', t: 's' });
        expect(sheet.G2.f).toBeUndefined();
        expect(sheet.I2.v).toContain('材料 1');
        expect(sheet.K2.v).toBe('已核实');
        expect(sheet.L2.v).toBe('人工说明');
      }
    }
  });
  it('仅显式写入，拒绝覆盖外部变更，最后一份删除后清除存储项', () => {
    let data: string | null = null;
    const storage = {
      getItem: () => data,
      setItem: (_: string, value: string) => {
        data = value;
      },
      removeItem: () => {
        data = null;
      },
    };
    const entry = { fileName: '执照', text: '营业执照' };
    expect(readLibrary(storage)).toEqual([]);
    expect(data).toBeNull();
    saveLibrary(storage, [], [entry]);
    expect(readLibrary(storage)).toEqual([entry]);
    expect(() => saveLibrary(storage, [], [])).toThrow('其他窗口');
    saveLibrary(storage, [entry], []);
    expect(data).toBeNull();
    data = '[{}]';
    expect(() => readLibrary(storage)).toThrow('无法识别');
  });
});

describe('交标占位和旧项目词', () => {
  it('扫描投标与材料，招标模板内的填写提示不误报为投标问题，报告可导出', () => {
    const results = inspectBid(
      { fileName: '招标.txt', text: '【填写投标人】' },
      { fileName: '投标.txt', text: '项目名称：旧项目甲\nXX公司 TODO' },
      [{ fileName: '证明.txt', text: '待补充' }],
      '2026-12-16',
      ['旧项目甲'],
    ).filter((item) => item.category === 'residual');
    expect(results).toHaveLength(3);
    expect(results.map((item) => item.original.line)).toEqual([1, 2, 1]);
    expect(results[0]?.reason).toContain('第 6–9 字符');
    expect(results[2]?.original.source).toBe('材料 1 · 证明.txt');
    expect(bidExport('report', results, {}).rows.map((row) => row[0])).toEqual(
      Array(3).fill('交标占位与残留'),
    );
  });
  it('自定义词是原样匹配并限制数量，保留正常公司与单词', () => {
    const results = inspectBid(
      { fileName: '', text: '' },
      { fileName: '投标.txt', text: '星甲公司，TODOList 合格。a+b' },
      [],
      '2026-12-16',
      ['a+b'],
    );
    expect(results.filter((item) => item.category === 'residual')).toHaveLength(1);
    expect(results.find((item) => item.category === 'residual')?.reason).toContain('a+b');
    expect(() =>
      inspectBid(
        { fileName: '', text: '正文' },
        { fileName: '', text: '' },
        [],
        '2026-12-16',
        Array.from({ length: 31 }, (_, i) => '项目' + i),
      ),
    ).toThrow('最多 30');
  });
});
