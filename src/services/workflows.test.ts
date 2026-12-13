import { parseHTML } from 'linkedom';
import { act, createElement } from 'react';
import { createRoot } from 'react-dom/client';
import { describe, expect, it, vi } from 'vitest';
import { features } from '../features';
import { WorkflowControls } from '../ui/WorkflowControls';
import { LocalIntentProvider } from './intent';
import { deleteWorkflow, readWorkflows, resolveWorkflow, saveWorkflow } from './workflows';

const text = features.filter((feature) => feature.kinds.includes('text'));
const sheet = features.filter((feature) => feature.kinds.includes('sheet'));
const intent = new LocalIntentProvider();

describe('分步解析和现有单步解析的衔接', () => {
  it('原有的功能短句加礼貌前后缀仍可直接使用', async () => {
    for (const feature of features) {
      for (const phrase of feature.phrases) {
        const input = `请帮我${phrase}一下，谢谢。`;
        const previous = await intent.resolve(input, features);
        if (previous.type === 'match')
          expect(await resolveWorkflow(input, features, intent), input).toEqual(previous);
      }
    }
  });
  it('保留文字字号、倍数行距、加粗和 PDF 选区，并逐步复用单步解析', async () => {
    const resolve = vi.fn(intent.resolve.bind(intent));
    const result = await resolveWorkflow(
      '先把选中的文字字号调到１６磅，然后行距设为 1.5 倍，再加粗，最后导出当前选区为 PDF。',
      text,
      { resolve },
    );
    expect(result).toMatchObject({
      type: 'workflow',
      steps: [
        { featureId: 'text.enlarge', parameters: { fontSize: 16 } },
        { featureId: 'paragraph.spacing', parameters: { lineSpacingMultiple: 1.5 } },
        { featureId: 'text.bold', parameters: { bold: true } },
        { featureId: 'document.exportPdf', parameters: { exportScope: 'selection' } },
      ],
    });
    expect(resolve).toHaveBeenCalledTimes(4);
  });
  it('口语中的中文数值、标点和换行可混合使用', async () => {
    expect(
      await resolveWorkflow('请把字号设为十八磅\n行距一点五倍，接着加粗后导出PDF', text, intent),
    ).toMatchObject({
      type: 'workflow',
      steps: [
        { featureId: 'text.enlarge', parameters: { fontSize: 18 } },
        { featureId: 'paragraph.spacing', parameters: { lineSpacingMultiple: 1.5 } },
        { featureId: 'text.bold' },
        { featureId: 'document.exportPdf' },
      ],
    });
  });
  it('指定标题和正文时要求逐步选中各自的范围，并识别中文字号', async () => {
    expect(
      await resolveWorkflow(
        '帮我把这份文件整理一下，标题加粗，正文用小四，行距调成1.5倍，最后保存成PDF。',
        text,
        intent,
      ),
    ).toMatchObject({
      type: 'workflow',
      steps: [
        { selectionRole: '标题', featureId: 'text.bold' },
        { selectionRole: '正文', featureId: 'text.enlarge', parameters: { fontSize: 12 } },
        {
          selectionRole: '正文',
          featureId: 'paragraph.spacing',
          parameters: { lineSpacingMultiple: 1.5 },
        },
        { featureId: 'document.exportPdf' },
      ],
    });
    expect(await resolveWorkflow('选中的文字改为五号', text, intent)).toMatchObject({
      type: 'match',
      parameters: { fontSize: 10.5 },
    });
  });
  it('按口头表述整理报告，区分正文和标题，保留另存为 PDF 的范围', async () => {
    expect(
      await resolveWorkflow(
        '麻烦帮忙整理一下这份报告，先把标题字体设为粗体，再把正文换成小四号字，行间距调整为一点五倍，全文另存为 PDF 文件。',
        text,
        intent,
      ),
    ).toMatchObject({
      type: 'workflow',
      steps: [
        { selectionRole: '标题', featureId: 'text.bold', parameters: { bold: true } },
        { selectionRole: '正文', featureId: 'text.enlarge', parameters: { fontSize: 12 } },
        {
          selectionRole: '正文',
          featureId: 'paragraph.spacing',
          parameters: { lineSpacingMultiple: 1.5 },
        },
        { featureId: 'document.exportPdf', parameters: { exportScope: 'document' } },
      ],
    });
  });
  it.each([
    ['正文行间距用一倍半', 1.5],
    ['正文行距换成单倍', 1],
    ['正文行距调成双倍', 2],
  ])('识别口语倍数 %s', async (command, lineSpacingMultiple) => {
    expect(await resolveWorkflow(command, text, intent)).toMatchObject({
      type: 'workflow',
      steps: [
        {
          selectionRole: '正文',
          featureId: 'paragraph.spacing',
          parameters: { lineSpacingMultiple },
        },
      ],
    });
  });
  it.each([
    '把字放大一点',
    '把字放大到30.5磅',
    '取消加粗',
    '首行缩进0.74厘米',
    '段落居中',
    '导出PDF',
    '检查标书要求',
    '另存一份',
    '看看选中了什么',
    '选中内容',
  ])('保留既有明确单步 %s', async (command) => {
    const existing = await intent.resolve(command, text);
    expect(existing.type).toBe('match');
    expect(await resolveWorkflow(command, text, intent)).toEqual(existing);
  });
  it.each([
    '加粗后清空全文',
    '不要加粗，导出PDF',
    '加粗或者居中',
    '加粗，然后撤销',
    '字号改成 16 px 然后居中',
    '全文改成16磅，再加粗',
    '加粗，然后行距固定20磅',
    '加粗，再将第3段居中',
    '首行缩进2个字符，导出PDF',
    '加粗，再导出PDF到桌面',
    '导出第2页为PDF，然后加粗',
    '字号调成1 6磅，再居中',
    '字号调成18.2磅，然后导出PDF',
    '先帮我直接发送邮件，最后导出PDF',
    '加粗然后',
    '加粗，再检查漏填电话',
    '标题改为红色粗体，正文换成小四',
    '正文换成小四，然后再给所有文档排版',
    '标题和正文都居中，最后转为PDF',
    '标题加粗，正文行间距调整成固定值20磅',
    '排版这份报告，第二段行距调成一倍半',
  ])('拒绝不完整、不支持或含歧义的流程 %s', async (command) => {
    const result = await resolveWorkflow(command, text, intent);
    expect(result.type).toBe('clarify');
  });
  it('单步解析器返回不可用功能时拒绝整条流程', async () => {
    const result = await resolveWorkflow('加粗，然后导出PDF', text, {
      resolve: async () => ({ type: 'match', featureId: 'missing' }),
    });
    expect(result.type).toBe('clarify');
  });
});

describe('表格口语与复用流程', () => {
  it('点选已保存的流程只回填指令，保持当前未保存的输入在内存中', () => {
    const window = parseHTML('<html><body><main></main></body></html>');
    const values = new Map<string, string>();
    const storage = {
      getItem: (key: string) => values.get(key) ?? null,
      setItem: (key: string, value: string) => values.set(key, value),
      removeItem: (key: string) => values.delete(key),
    };
    vi.stubGlobal('window', window);
    vi.stubGlobal('document', window.document);
    vi.stubGlobal('localStorage', storage);
    vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
    const root = createRoot(document.querySelector('main')!);
    try {
      saveWorkflow(storage, '存档', '加粗，然后导出PDF');
      const onUse = vi.fn();
      const props = { busy: false, input: '输入中的临时内容', onUse, onRun: vi.fn() };
      act(() => root.render(createElement(WorkflowControls, props)));
      expect(onUse).not.toHaveBeenCalled();
      expect(JSON.stringify(readWorkflows(storage))).not.toContain('临时内容');
      act(() =>
        document.querySelector<HTMLButtonElement>('[aria-label="填入流程：存档"]')!.click(),
      );
      expect(onUse).toHaveBeenCalledWith('加粗，然后导出PDF');
      expect(props.onRun).not.toHaveBeenCalled();
      act(() =>
        document.querySelector<HTMLButtonElement>('[aria-label="删除流程：存档"]')!.click(),
      );
      expect(values.size).toBe(0);
    } finally {
      act(() => root.unmount());
      vi.unstubAllGlobals();
    }
  });
  it.each([
    '检查漏填电话',
    '帮我找出没填电话的人',
    '看看谁没留联系电话',
    '查一下哪些人漏填了手机号',
    '看看电话有没有漏填',
    '找找电话这一列为空的记录',
    '谁的电话号码没写',
    '查查哪些行没填写手机号码',
    '检查一下选区里哪些人没有填电话',
    '查一下哪些人还没填写联系手机',
    '帮我看看有没有人漏填了联系电话号码',
  ])('提示检查电话列 %s', async (command) => {
    expect(await resolveWorkflow(command, sheet, intent)).toMatchObject({
      type: 'workflow',
      steps: [{ featureId: 'sheet.checkRecords', requiredHeader: '电话' }],
    });
  });
  it.each([
    ['帮忙看看哪些人没填部门', '部门'],
    ['看看谁还没填写身份证号', '身份证号'],
    ['找出没有留邮箱的人员', '邮箱'],
    ['麻烦你检查一下名单里哪些员工未填姓名', '姓名'],
    ['选中的数据里工号这一列是否为空', '工号'],
    ['有没有人漏写性别', '性别'],
    ['请检查类别这一列有没有漏填', '类别'],
    ['查一下哪些行缺少“所属区域（中文）”', '所属区域（中文）'],
    ['请列出没有填"Cost Center ID"的人', 'Cost Center ID'],
    ["看看'合并与再分配，2026'这一列为空的记录", '合并与再分配，2026'],
    ['看看谁没有填「部门和工号」', '部门和工号'],
    ['找出没填‘不含税金额’的行', '不含税金额'],
  ])('漏填请求 %s 定位指定的表头', async (command, requiredHeader) => {
    expect(await resolveWorkflow(command, sheet, intent)).toMatchObject({
      type: 'workflow',
      steps: [{ featureId: 'sheet.checkRecords', requiredHeader }],
    });
  });
  it('每个步骤分别保留加引号的列名、连接词和大小写', async () => {
    const result = await resolveWorkflow(
      '看看谁没填“Post ID”，再找出没填「合并后姓名」的人',
      sheet,
      intent,
    );
    expect(result).toEqual({
      type: 'workflow',
      steps: [
        {
          input: '看看谁没填“Post ID”',
          featureId: 'sheet.checkRecords',
          requiredHeader: 'Post ID',
        },
        {
          input: '找出没填「合并后姓名」的人',
          featureId: 'sheet.checkRecords',
          requiredHeader: '合并后姓名',
        },
      ],
    });
  });
  it('用完整口语短句查重并设置选区版式', async () => {
    expect(
      await resolveWorkflow(
        '看看有没有重复的记录，然后表头加粗，接下来让列宽自动调整，最后打开自动换行',
        sheet,
        intent,
      ),
    ).toMatchObject({
      type: 'workflow',
      steps: [
        { featureId: 'sheet.checkRecords' },
        { featureId: 'sheet.header' },
        { featureId: 'sheet.autofit' },
        { featureId: 'sheet.wrap' },
      ],
    });
  });
  it('可在同一流程中检查选区、设置表头和自动列宽', async () => {
    expect(
      await resolveWorkflow('先检查漏填电话，接着加粗表头，再自动调整列宽', sheet, intent),
    ).toMatchObject({
      type: 'workflow',
      steps: [
        { featureId: 'sheet.checkRecords', requiredHeader: '电话' },
        { featureId: 'sheet.header' },
        { featureId: 'sheet.autofit' },
      ],
    });
  });
  it.each([
    '别找出漏填电话',
    '检查漏填电话并删除空行',
    '查找全表没填电话的人',
    '不要检查重复，自动调整列宽',
    '把漏填电话的人手机号补上',
    '检查漏填电话并上传',
    '把A列自动换行再查漏填',
    '看看谁没填部门和工号',
    '检查漏填邮箱或姓名',
    '别检查哪些人没填部门',
    '不要查谁没填“出生日期”',
    '看看全表谁没填部门',
    '检查第二张表的姓名漏填',
    '请找出没填工号的人并替他们填好',
    '查看没填“姓名”和“性别”的人',
    '谁没填“姓名',
    '找出没填「  」的人',
    '谁没填“邮箱”或者“电话”',
    '谁没填“部门”，并发送给负责人',
    '看看有没有重复的人并删除',
    '表头加粗再把所有列宽调为十',
    '正文设置表头',
  ])('不截取复杂请求的一部分 %s', async (command) => {
    expect(['clarify', 'unknown']).toContain((await resolveWorkflow(command, sheet, intent)).type);
  });
  it('只在显式保存时写入，重名、过期删除及无法识别的数据不会覆盖已保存指令', () => {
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
    expect(readWorkflows(storage)).toEqual([]);
    expect(data).toBeNull();
    const [first] = saveWorkflow(storage, ' 排版 ', ' 加粗，再居中 ');
    expect(first).toEqual({ name: '排版', input: '加粗，再居中' });
    expect(() => saveWorkflow(storage, '排版', '导出PDF')).toThrow('同名');
    expect(deleteWorkflow(storage, { name: '排版', input: '另存副本' })).toEqual([first]);
    deleteWorkflow(storage, first!);
    expect(data).toBeNull();
    data = '[{}]';
    expect(() => saveWorkflow(storage, '新流程', '查重')).toThrow('格式无效');
    expect(data).toBe('[{}]');
  });
});
