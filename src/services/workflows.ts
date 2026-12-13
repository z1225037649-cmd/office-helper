import type { FeatureDefinition, FeatureParameters } from '../core/contracts';
import type { IntentProvider, IntentResult } from './intent';

export interface WorkflowStep {
  input: string;
  featureId: string;
  parameters?: FeatureParameters;
  requiredHeader?: string;
  selectionRole?: '标题' | '正文';
}

export type WorkflowResult = IntentResult | { type: 'workflow'; steps: WorkflowStep[] };

const separator =
  /(?:[，,、；;。\r\n]+|然后|接下来|接着|之后|最后|并且|再|顺便|以及|同时|并|且|和(?=加粗|居中|行距|导出|调整列宽|自动换行)|(?<=加粗|居中|磅|倍|行距|列宽|换行|漏填|表头)后)+/u;
const phoneColumn = /^(?:联系电话(?:号码?)?|联系手机|手机号码?|电话号(?:码)?|电话|手机|联系方式)$/u;
const commonColumn =
  /^(?:(?:员工|人员|真实)?姓名|名字|部门|所属部门|单位|工作单位|身份证(?:号码?)?|证件号码?|工号|学号|员工编号|编号|(?:电子)?邮箱(?:地址)?|电子邮件(?:地址)?|性别|类别|年龄|出生日期|入职日期|日期|地址|住址|联系地址|家庭地址|岗位|职位|金额|备注)$/u;
const missingBeforeField =
  /^(?:有谁|谁|哪(?:些|几)(?:个?人(?:员)?|行|记录|员工|同事)|有没有人?)?(?:还|都)?(?:漏填(?:写)?|漏写|忘(?:记)?填(?:写)?|没(?:有)?(?:填(?:写)?|写|留)|未(?:填(?:写)?|写|留)|少填|缺少|缺失)了?的?(.+)$/u;
const missingAfterField =
  /^(?:(?:谁|哪些(?:人|行|记录))的?)?(.+?)(?:有没有|是否有?|哪(?:些|几)行)?(?:还)?(?:漏填(?:写)?|漏写|没(?:有)?(?:填(?:写)?|写|留)|未(?:填(?:写)?|写|留)|为空|空白|是空的|缺失)了?$/u;

// Protect literal column names before normalizing case, spaces and step separators.
function quoteColumns(input: string) {
  if (/[\uE000\uE001]/u.test(input)) return;
  const names = new Map<string, string>();
  const request = input.replace(
    /"[^"\r\n]+"|“[^“”\r\n]+”|'[^'\r\n]+'|‘[^‘’\r\n]+’|「[^「」\r\n]+」/gu,
    (quote) => {
      const token = `\uE000${names.size}\uE001`;
      names.set(token, quote);
      return token;
    },
  );
  if (/["“”'‘’「」]/u.test(request)) return;
  return { request, names };
}

function cleanRequest(input: string): string {
  return input
    .normalize('NFKC')
    .toLowerCase()
    .trim()
    .replace(/[\r\n]+/gu, ';')
    .replace(/(?<!\d)\s+|\s+(?![\s\d.])/gu, '')
    .replace(/(?:[。.!?！？；;,]|谢谢|就好|即可|吧|呀|啊)+$/gu, '');
}

function withoutCourtesy(text: string) {
  return text
    .replace(/^(?:请|你|麻烦|帮我|帮忙|给我|先|把|将|帮着){1,8}/u, '')
    .replace(/一下$/u, '');
}

function missingColumn(text: string, names: ReadonlyMap<string, string>) {
  const normalized = text
    .replace(/^(?:查查|检查|找出|查找|查看|找找|找|看看|看|查|核对|列出)(?:一下|下)?/u, '')
    .replace(/^(?:当前)?(?:选区|选中(?:的)?(?:范围|区域|数据)|这些人|表格|名单)(?:里|中)?/u, '')
    .replace(/(?:的(?:人|人员|员工|行|记录|名单))?(?:吗|呢)?$/u, '');
  const match = missingBeforeField.exec(normalized) ?? missingAfterField.exec(normalized);
  const field = match?.[1]?.replace(/这?一?列$/u, '');
  if (!field) return;
  const literal = names.get(field)?.slice(1, -1).trim();
  if (phoneColumn.test(literal ?? field)) return '电话';
  return literal || (commonColumn.test(field) ? field : undefined);
}

const hanDigits = '零一二三四五六七八九';
function spokenNumber(value: string): string {
  const [integer, fraction] = value.replace('两', '二').split('点');
  if (
    !integer ||
    !/^(?:[一二三四五六七八九]?十[一二三四五六七八九]?|[零一二三四五六七八九])$/u.test(integer)
  )
    return value;
  const parts = integer.split('十');
  const whole =
    parts.length === 1
      ? hanDigits.indexOf(integer)
      : hanDigits.indexOf(parts[0] || '一') * 10 + hanDigits.indexOf(parts[1] || '零');
  if (!fraction) return String(whole);
  return `${whole}.${Array.from(fraction, (char) => hanDigits.indexOf(char)).join('')}`;
}

const namedSizes: Record<string, number> = {
  初号: 42,
  小初: 36,
  一号: 26,
  小一: 24,
  二号: 22,
  小二: 18,
  三号: 16,
  小三: 15,
  四号: 14,
  小四: 12,
  五号: 10.5,
  小五: 9,
};

function formatRequest(text: string) {
  if (/^(?:选区的?)?表头(?:字体)?(?:加粗|设为粗体)$/u.test(text)) return '加粗表头';
  if (/^(?:让)?列宽(?:自动调整|自动适应|自适应内容)$/u.test(text)) return '自动调整列宽';
  if (/^(?:开启|启用|设置|打开)自动换行$/u.test(text)) return '自动换行';
  if (/^(?:找出|检查|查找|看看)(?:一下)?(?:有没有)?重复(?:的)?(?:行|项|记录|人员|人)$/u.test(text))
    return '检查重复';
  const named =
    /^(?:(?:当前)?(?:选中的?|选区的?|这段|所选))?(?:文字|文本|字体|字)?的?(?:字号|大小)?(?:调整|设置|调|改|设|用|换)?(?:到|为|成)?(初号|[一二三四五]号|小[初一二三四五])(?:号)?(?:字)?$/u.exec(
      text,
    );
  if (named) return `把字放大到${namedSizes[named[1]!]}磅`;
  const request = text
    .replace('行间距', '行距')
    .replace(/^行距(?:用|换成)/u, '行距设为')
    .replace(/一倍半(?=行距|$)/u, '1.5倍')
    .replace(/单倍(?=行距|$)/u, '1倍')
    .replace(/双倍(?=行距|$)/u, '2倍')
    .replace(/[零一二两三四五六七八九十]+(?:点[零一二三四五六七八九]+)?(?=磅|倍)/gu, spokenNumber);
  const size =
    /^(?:(?:当前)?(?:选中(?:的)?|选区(?:的)?|这段|这部分|所选))?(?:文字|文本|字体|字)?(?:的)?(?:字号|大小)?(?:调整|设置|调|设|改|放大|变)?(?:到|为|成)?(\d+(?:\.\d+)?)(磅|pt)?$/u.exec(
      request,
    );
  if (size && (size[2] || request.includes('字号'))) return `把字放大到${size[1]}磅`;
  if (/^字放大(?:一点|一些)?$/u.test(request)) return `把${request}`;
  return request;
}

function pdfRequest(text: string): FeatureParameters | undefined {
  const match =
    /^(?:(当前选区|选区|选中的内容|所选范围|整份文档|整个文档|全文|整个工作簿)?(?:导出|另存|保存|转换?)(?:成|为)?|导出(当前选区|选区|选中的内容|所选范围|整份文档|整个文档|全文|整个工作簿)(?:成|为)?)pdf(?:文件|格式)?$/u.exec(
      text,
    );
  if (!match) return;
  const scope = match[1] ?? match[2];
  if (!scope) return {};
  return { exportScope: /选/u.test(scope) ? 'selection' : 'document' };
}

// These single-step resolvers already require the entire command and validate
// their own parameters. Features with substring-only matches need an exact phrase.
const completeParsers = new Set([
  'text.enlarge',
  'text.bold',
  'paragraph.spacing',
  'paragraph.indent',
  'paragraph.center',
  'sheet.header',
  'sheet.autofit',
  'sheet.wrap',
  'sheet.average',
]);

function isCompletePhrase(text: string, feature: FeatureDefinition): boolean {
  if (feature.phrases.some((value) => cleanRequest(value) === text)) return true;
  if (feature.id.startsWith('document.')) return false;
  const phrase = text.replace(/^(?:当前)?(?:选中(?:的)?(?:范围|数据|内容)?|选区)(?:的)?/u, '');
  return feature.phrases.some((value) => cleanRequest(value) === phrase);
}

/** Accept a chain only after every step resolves in the current host's available features. */
export async function resolveWorkflow(
  input: string,
  available: readonly FeatureDefinition[],
  intent: IntentProvider,
): Promise<WorkflowResult> {
  const quoted = quoteColumns(input);
  if (!quoted) return { type: 'clarify', message: '请用成对的引号标注一个完整的列名。' };
  const normalized = cleanRequest(quoted.request);
  if (!normalized) return { type: 'unknown' };
  const parts = normalized.split(separator);
  if (
    parts.length > 1 &&
    /^(?:这(?:份|篇)(?:文档|文件|材料|报告|文章)(?:整理|排版|排一?下版)|(?:整理|排版|排一?下版)(?:一下)?这(?:份|篇)(?:文档|文件|材料|报告|文章))$/u.test(
      withoutCourtesy(parts[0]!),
    )
  )
    parts.shift();
  if (parts.some((part) => !part.trim()))
    return { type: 'clarify', message: '请补全每一步操作，再用“然后”连接。' };
  const steps: WorkflowStep[] = [];
  for (const [index, part] of parts.entries()) {
    const label = `第 ${index + 1} 步`;
    const display = part.replace(/\uE000\d+\uE001/gu, (token) => quoted.names.get(token)!);
    const instruction = withoutCourtesy(part);
    const role =
      /^(标题|正文)(?:的)?(?=取消|加粗|粗体|居中|字号|用|字体|文字|改|换|调|设|行间?距|首行缩进|小[初一二三四五]|[一二三四五]号)/u.exec(
        instruction,
      )?.[1] as WorkflowStep['selectionRole'];
    const text = role ? instruction.slice(role.length).replace(/^的/u, '') : instruction;
    const requiredHeader = missingColumn(text, quoted.names);
    if (
      !requiredHeader &&
      /不要|不用|不必|不想|不能|不得|不可|不需要|无需|无须|别|勿|禁止|避免|停止|撤销|或者|或是|还是|要么|取消(?!加粗|粗体)/u.test(
        text,
      )
    ) {
      return { type: 'clarify', message: `${label}包含否定或备选操作，请明确要执行的步骤。` };
    }
    if (!requiredHeader && text.includes('\uE000'))
      return {
        type: 'clarify',
        message: `${label}请指定一个待检查的列名，例如“看看谁没填「工号」”。`,
      };
    const pdf = pdfRequest(text);
    const command = requiredHeader ? '检查漏填' : pdf ? '导出pdf' : formatRequest(text);
    const resolved = await intent.resolve(command, available);
    if (resolved.type !== 'match') {
      if (parts.length === 1) return resolved;
      const hint =
        resolved.type === 'clarify' ? resolved.message : '请明确一项当前可用的操作和范围。';
      return { type: 'clarify', message: `${label}“${display}”无法确定。${hint}` };
    }
    const feature = available.find((candidate) => candidate.id === resolved.featureId);
    const formatsText = /^(?:text\.(?:enlarge|bold)|paragraph\.(?:indent|center|spacing))$/u.test(
      resolved.featureId,
    );
    if (
      !feature ||
      (role && !formatsText) ||
      (requiredHeader && feature.id !== 'sheet.checkRecords') ||
      (pdf && feature.id !== 'document.exportPdf')
    ) {
      return { type: 'clarify', message: `${label}在当前文档或宿主中不可用。` };
    }
    if (!completeParsers.has(feature.id) && !isCompletePhrase(command, feature)) {
      return {
        type: 'clarify',
        message: `${label}中有未识别的范围、参数或操作，请核对“${display}”。`,
      };
    }
    const parameters = pdf?.exportScope ? { ...resolved.parameters, ...pdf } : resolved.parameters;
    // Consecutive formatting instructions refer to the last named text range.
    const selectionRole = role ?? (formatsText ? steps.at(-1)?.selectionRole : undefined);
    if (parts.length === 1 && !requiredHeader && !selectionRole)
      return parameters ? { ...resolved, parameters } : resolved;
    steps.push({
      input: display,
      featureId: feature.id,
      ...(parameters ? { parameters } : {}),
      ...(requiredHeader ? { requiredHeader } : {}),
      ...(selectionRole ? { selectionRole } : {}),
    });
  }
  return { type: 'workflow', steps };
}

export interface SavedWorkflow {
  name: string;
  input: string;
}
const workflowsKey = 'office-helper.workflows.v1';

export function readWorkflows(storage: Pick<Storage, 'getItem'>): SavedWorkflow[] {
  const raw = storage.getItem(workflowsKey);
  if (raw === null) return [];
  const parsed: unknown = JSON.parse(raw);
  if (
    !Array.isArray(parsed) ||
    !parsed.every(
      (entry) =>
        entry &&
        typeof entry.name === 'string' &&
        entry.name.trim() &&
        typeof entry.input === 'string' &&
        entry.input.trim(),
    ) ||
    new Set(parsed.map((entry) => entry.name)).size !== parsed.length
  ) {
    throw new TypeError('本机保存的流程格式无效。');
  }
  return parsed.map(({ name, input }) => ({ name, input }));
}

export function saveWorkflow(
  storage: Pick<Storage, 'getItem' | 'setItem'>,
  name: string,
  input: string,
): SavedWorkflow[] {
  const items = readWorkflows(storage);
  const entry = { name: name.trim(), input: input.trim() };
  if (!entry.name || !entry.input) throw new TypeError('请补全流程名称和指令。');
  if (items.some((item) => item.name === entry.name))
    throw new TypeError('已有同名流程，请换一个名称。');
  const next = [...items, entry];
  storage.setItem(workflowsKey, JSON.stringify(next));
  return next;
}

export function deleteWorkflow(
  storage: Pick<Storage, 'getItem' | 'setItem' | 'removeItem'>,
  entry: SavedWorkflow,
): SavedWorkflow[] {
  const items = readWorkflows(storage);
  const next = items.filter((item) => item.name !== entry.name || item.input !== entry.input);
  if (next.length) storage.setItem(workflowsKey, JSON.stringify(next));
  else storage.removeItem(workflowsKey);
  return next;
}
