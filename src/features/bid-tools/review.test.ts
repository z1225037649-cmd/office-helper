import { describe, expect, it, vi } from 'vitest';
import { DOMParser } from '@xmldom/xmldom';
import JSZip from 'jszip';
import { inspectBid } from './inspect';
import { bidExport } from './exports';
import { readBidSource } from './source';

function inspect(tender: string, response: string, ...materials: string[]) {
  return inspectBid(
    { fileName: '招标.txt', text: tender },
    { fileName: '应答.txt', text: response },
    materials.map((text, index) => ({ fileName: `附件${index + 1}.txt`, text })),
    '2026-12-13',
  );
}

describe('连续字段与带表头的报价', () => {
  it('跨行复算并导出原文和行号，遇到空行、新项目或另一份文档即停止合并', () => {
    const text = '项目甲 数量：2.5台\n单价：1.25元\n合计：3.11元';
    const rows = inspect(
      '数量：3',
      `${text}\n数量：2\n\n单价：3\n合计：6\n数量：7\n产品乙 单价：9\n合计：3`,
    );
    const amounts = rows.filter((item) => item.category === 'amount');
    expect(amounts).toHaveLength(1);
    expect(amounts[0]?.reason).toMatch(/3.13 元.*3.11 元.*少 0.02 元/u);
    expect(bidExport('report', amounts, {}).rows[0]?.slice(1, 3)).toEqual([
      '投标 · 应答.txt 第 1–3 行',
      text,
    ]);
  });

  it('从 DOCX 提取表格，保留空单元格与多段名称，按表头单位和列序复算', async () => {
    vi.stubGlobal('DOMParser', DOMParser);
    vi.stubGlobal(
      'Node',
      class {
        static ELEMENT_NODE = 1;
      },
    );
    const zip = new JSZip();
    const rows = [
      ['名称', '金额（元）', '单价（万元）', '数量'],
      ['设备\n甲', '200.00', '0.01', '2'],
      ['设备乙', '60', '', '3'],
      ['合计', '260', '', ''],
    ];
    const xml = rows
      .map(
        (row) =>
          `<w:tr>${row
            .map(
              (cell) =>
                `<w:tc>${cell
                  .split('\n')
                  .map((part) => `<w:p><w:r><w:t>${part}</w:t></w:r></w:p>`)
                  .join('')}</w:tc>`,
            )
            .join('')}</w:tr>`,
      )
      .join('');
    zip.file(
      'word/document.xml',
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:tbl>${xml}</w:tbl></w:body></w:document>`,
    );
    try {
      const file = new File([await zip.generateAsync({ type: 'arraybuffer' })], '报价表.docx');
      const source = await readBidSource(file);
      expect(source.text.split('\n')).toEqual(
        rows.map((row) => row.join('\t').replaceAll('\n', ' ')),
      );
      const result = inspect('', source.text);
      expect(result).toMatchObject([
        { original: { line: 2 }, related: { line: 1 }, attention: false },
        { original: { line: 3 }, attention: true },
        { original: { line: 4 }, attention: true },
      ]);
      expect(result[0]?.reason).toContain('200.00 元');
      expect(result[2]?.reason).toContain('手工核对整表合计');
    } finally {
      vi.unstubAllGlobals();
    }
  });

  it.each(['\t', '|', ' ', ','])('复算列序变化的明细和表尾合计，分隔符 %j', (delimiter) => {
    const text = [
      ['名称', '含税单价(元)', '采购数量', '合价'],
      ['电脑', '5.20', '2', '10.40'],
      ['配件', '0.30', '2', '0.50'],
      ['总计', '10.90'],
    ]
      .map((row) => row.join(delimiter))
      .join('\n');
    const items = inspect('', text);
    expect(items.map((item) => item.attention)).toEqual([false, true, true]);
    expect(items[2]?.reason).toMatch(/10.90 元.*11.00 元.*10.90 元.*少 0.10 元/u);
  });

  it('避免把未知表头币种、行内缺失或美元当作元', () => {
    const items = inspect(
      '',
      '数量\t单价(美元)\t总价(美元)\n1\t2\t2\n数量\t单价\t总价\n2\t3美元\t6',
    );
    expect(items.map((item) => item.attention)).toEqual([true, true]);
    expect(items.every((item) => item.reason.includes('手工'))).toBe(true);
  });
});

describe('跨段候选、材料与风险依据', () => {
  it('必交材料列表保留章节位置，识别偏离表和开标一览表，区分材料用途', () => {
    const rows = inspect(
      '投标人须提交以下材料：\n（一）报价表\n（二）技术响应表\n（三）商务响应表\n可不提交授权书。',
      '详见开标一览表。\n技术参数偏离表。',
      '开标一览表',
      '技术参数偏离表',
    );
    expect(rows).toHaveLength(3);
    expect(rows.every((row) => row.materialRequired && row.related?.line === 1)).toBe(true);
    expect(rows.map((row) => row.evidence?.length)).toEqual([1, 1, 0]);
    expect(rows[2]?.possibleOmission).toBe(true);
  });

  it('不予否决、禁止事项和未报名即否决分别处理', () => {
    const rows = inspect(
      '未附复印件不予否决。\n不得提交虚假材料，否则投标将被否决。\n未报名的投标文件视为无效。',
      '按时完成报名。',
    );
    expect(rows).toHaveLength(2);
    expect(rows.every((row) => row.critical && !row.materialRequired)).toBe(true);
    expect(rows[1]?.reason).toContain('投标文件视为无效');
  });

  it('同义表述和相邻段落能命中，报告展示段落范围、匹配依据与人工意见', () => {
    const rows = inspect(
      '须提交质量管理体系认证证书。\n技术要求：设备质保期为3年。\n商务要求：交货期为10天。',
      '本企业已通过 ISO\n9001:2015。\n保修期限\n3年\n合同签订后10天内完成交付。',
      'ISO 9001 证书',
      'ISO 14001 环境管理体系认证证书',
    );
    expect(rows).toMatchObject([
      { response: { line: 1, endLine: 2 }, evidence: [{ source: '材料 1 · 附件1.txt' }] },
      { response: { line: 3, endLine: 4 }, attention: false },
      { response: { line: 5 }, attention: false },
    ]);
    const { rows: report } = bidExport('report', rows, {
      0: { status: '已核实', response: '符合', materials: ['附件1'], note: '已查证原件' },
    });
    expect(report[0]?.[4]).toContain('第 1–2 行');
    expect(report[0]?.[7]).toContain('附件1.txt');
    expect(report[0]?.[9]).toMatch(/应答候选匹配.*质量管理体系认证.*材料 1 匹配/u);
    expect(report[0]?.slice(10)).toEqual(['已核实', '已查证原件']);
  });

  it('独立标注并列必交材料缺件，排除其他种类凭证和否定表述', () => {
    const rows = inspect(
      '须提供营业执照、纳税证明及社保缴费证明。',
      '工商执照和完税凭证已附，社保证明暂缺。',
      '营业执照',
      '完税\n凭证',
      '尚未提供社保缴费证明',
      '其他缴费凭证',
    );
    expect(rows).toHaveLength(3);
    expect(rows.slice(0, 2).every((item) => !item.attention)).toBe(true);
    expect(rows[0]?.evidence).toMatchObject([{ source: '材料 1 · 附件1.txt' }]);
    expect(rows[1]?.evidence).toMatchObject([
      { source: '材料 2 · 附件2.txt', line: 1, endLine: 2 },
    ]);
    expect(rows[2]).toMatchObject({ possibleOmission: true, attention: true, evidence: [] });
    expect(rows[2]?.reason).toMatch(/社保缴费证明.*否定.*可能缺件/u);
  });

  it('任选材料只需匹配一项，避免跨文件、跨空行或无关材料拼接', () => {
    const rows = inspect(
      '须提交营业执照或事业单位法人证书。\n须提供纳税证明。',
      '事业单位法人证书已附。\n完税\n\n凭证',
      '事业单位法人证书',
      '完税',
      '凭证',
      '社会保险缴费证明',
    );
    expect(rows).toHaveLength(2);
    expect(rows[0]).toMatchObject({
      attention: false,
      evidence: [{ source: '材料 1 · 附件1.txt' }],
    });
    expect(rows[1]).toMatchObject({ attention: true, possibleOmission: true, evidence: [] });
  });

  it('识别否决清单子项、非废标说明、条件豁免和仍需提交的材料', () => {
    const rows = inspect(
      '有下列情形之一的，投标将被否决：\n（一）未按要求盖章。\n（二）交货期不符合规定。\n其他说明\n材料不完整不作为否决投标的依据。\n营业执照免予提交，但仍须附授权委托书。\n须提供完税证明（小微企业免交）。',
      '已盖章。\n交付期为10天。\n附授权函。\n完税凭证',
      '授权书',
      '纳税证明',
    );
    expect(rows).toHaveLength(4);
    expect(rows.slice(0, 2).every((item) => item.critical && item.related?.line === 1)).toBe(true);
    expect(rows[2]).toMatchObject({
      critical: false,
      materialRequired: true,
      response: { line: 3 },
      evidence: [{ line: 1 }],
    });
    expect(rows[3]?.reason).toContain('豁免');
    expect(rows[3]?.attention).toBe(true);
  });

  it('相近参数和否定表述保留原文并突出提示', () => {
    const rows = inspect(
      '内存至少16GB。\n设备必须支持离线运行。',
      '运存为8GB。\n设备不支持脱机运行。',
    );
    expect(rows[0]?.reason).toContain('数值及单位');
    expect(rows[1]?.reason).toContain('否定');
    expect(rows.every((item) => item.attention && item.response)).toBe(true);
  });

  it('分行字段、表格字段和证书未生效时间均保留原文范围', () => {
    const rows = inspect(
      '项目编号：\nA-001',
      '项目编号\tB-001',
      '证书有效期：\n2027年1月1日至2028年1月1日',
    );
    expect(rows).toMatchObject([
      { category: 'consistency', related: { line: 1, endLine: 2 } },
      { category: 'expiry', attention: true, original: { line: 1, endLine: 2 } },
    ]);
    expect(rows[1]?.reason).toContain('尚未生效');
  });
});
