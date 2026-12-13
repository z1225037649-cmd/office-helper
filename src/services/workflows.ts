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
  /(?:[，,、；;。\r\n]+|然后|接着|之后|最后|并且|再|顺便|以及|同时|并|且|和(?=加粗|居中|行距|导出|调整列宽|自动换行)|(?<=加粗|居中|磅|倍|行距|列宽|换行|漏填|表头)后)+/u;
const phoneColumn = /(?:联系电话|手机号码|手机号|电话号(?:码)?|电话|手机|联系方式)(?:这?一?列)?/u;
const missingPhone =
  /^(?:谁|哪些人|哪些行|有没有人|有没有|哪几个人|哪几行|有谁)?(?:漏填|漏写|忘(?:记)?填|没(?:有)?(?:填(?:写)?|写|留)|未(?:填(?:写)?|留)|少填|缺少|缺失)了?的?电话$/u;
const phoneMissing =
  /^(?:谁的?|哪些人(?:的)?|哪些行(?:的)?)?电话(?:有没有|是否有?|哪(?:些|几)行)?(?:漏填|漏写|没(?:有)?(?:填(?:写)?|写|留)|未(?:填(?:写)?|留)|为空|空白|是空的|缺失)了?$/u;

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
  return text.replace(/^(?:请|你|麻烦|帮我|帮忙|给我|先|把|将){1,8}/u, '').replace(/一下$/u, '');
}

function phoneRequest(text: string) {
  if (!phoneColumn.test(text)) return false;
  const normalized = text
    .replace(phoneColumn, '电话')
    .replace(/^(?:查查|检查|找出|查找|查看|找找|找|看看|看下|看|查|核对)(?:一下|下)?/u, '')
    .replace(/^(?:选区|这些人|表格)(?:里|中)?/u, '')
    .replace(/(?:的(?:人|行|记录|名单))?(?:吗|呢)?$/u, '');
  return missingPhone.test(normalized) || phoneMissing.test(normalized);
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
  const named =
    /^(?:(?:当前)?(?:选中的?|选区的?|这段|所选))?(?:文字|文本|字体|字)?的?(?:字号|大小)?(?:调整|设置|调|改|设|用)?(?:到|为|成)?(初号|[一二三四五]号|小[初一二三四五])(?:号)?(?:字)?$/u.exec(
      text,
    );
  if (named) return `把字放大到${namedSizes[named[1]!]}磅`;
  const request = text.replace(
    /[零一二两三四五六七八九十]+(?:点[零一二三四五六七八九]+)?(?=磅|倍)/gu,
    spokenNumber,
  );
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
    /^(?:(当前选区|选区|选中的内容|所选范围|整份文档|整个文档|全文|整个工作簿)?(?:导出|另存|保存|转)(?:成|为)?|导出(当前选区|选区|选中的内容|所选范围|整份文档|整个文档|全文|整个工作簿)(?:成|为)?)pdf$/u.exec(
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
  const normalized = cleanRequest(input);
  if (!normalized) return { type: 'unknown' };
  const parts = normalized.split(separator);
  if (
    parts.length > 1 &&
    /^(?:请)?(?:帮我)?(?:把|将)?这份(?:文档|文件|材料)整理一下$/u.test(parts[0]!)
  )
    parts.shift();
  if (parts.some((part) => !part.trim()))
    return { type: 'clarify', message: '请补全每一步操作，再用“然后”连接。' };
  const steps: WorkflowStep[] = [];
  for (const [index, part] of parts.entries()) {
    const label = `第 ${index + 1} 步`;
    const instruction = withoutCourtesy(part);
    const role = /^(标题|正文)(?:的)?(?=加粗|居中|字号|用|字体|改为|行距|首行缩进)/u.exec(
      instruction,
    )?.[1] as WorkflowStep['selectionRole'];
    const text = role ? instruction.slice(role.length).replace(/^的/u, '') : instruction;
    if (
      /不要|不用|不必|不想|不能|不得|不可|不需要|无需|无须|别|勿|禁止|避免|停止|撤销|或者|或是|还是|要么|取消(?!加粗|粗体)/u.test(
        text,
      )
    ) {
      return { type: 'clarify', message: `${label}包含否定或备选操作，请明确要执行的步骤。` };
    }
    const phone = phoneRequest(text);
    const pdf = pdfRequest(text);
    const command = phone ? '检查漏填' : pdf ? '导出pdf' : formatRequest(text);
    const resolved = await intent.resolve(command, available);
    if (resolved.type !== 'match') {
      if (parts.length === 1) return resolved;
      const hint =
        resolved.type === 'clarify' ? resolved.message : '请明确一项当前可用的操作和范围。';
      return { type: 'clarify', message: `${label}“${part}”无法确定。${hint}` };
    }
    const feature = available.find((candidate) => candidate.id === resolved.featureId);
    if (
      !feature ||
      (phone && feature.id !== 'sheet.checkRecords') ||
      (pdf && feature.id !== 'document.exportPdf')
    ) {
      return { type: 'clarify', message: `${label}在当前文档或宿主中不可用。` };
    }
    if (!completeParsers.has(feature.id) && !isCompletePhrase(command, feature)) {
      return {
        type: 'clarify',
        message: `${label}中有未识别的范围、参数或操作，请核对“${part}”。`,
      };
    }
    const parameters = pdf?.exportScope ? { ...resolved.parameters, ...pdf } : resolved.parameters;
    // Consecutive formatting instructions refer to the last named text range.
    const selectionRole =
      role ??
      (/^(?:text\.(?:enlarge|bold)|paragraph\.(?:indent|center|spacing))$/u.test(feature.id)
        ? steps.at(-1)?.selectionRole
        : undefined);
    if (parts.length === 1 && !phone && !selectionRole)
      return parameters ? { ...resolved, parameters } : resolved;
    steps.push({
      input: part,
      featureId: feature.id,
      ...(parameters ? { parameters } : {}),
      ...(phone ? { requiredHeader: '电话' } : {}),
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
