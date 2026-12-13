import { lineRange, type SourceLine } from './model';

const documents: [string, RegExp][] = [
  ['营业执照', /营业执照|工商执照|市场主体登记证|工商登记证|businesslicen[cs]e/u],
  ['事业单位法人证书', /事业单位法人证/u],
  [
    '纳税证明',
    /完税(?:凭证|证明|证|记录)|(?:缴税|税收缴纳|纳税|缴纳税收|缴纳税款)(?:情况|的)?(?:凭证|证明|记录|凭据|凭单|票据)|税收缴款书/u,
  ],
  [
    '社保缴费证明',
    /(?:社保|社会(?:保障|保险))(?:资金|费)?(?:缴纳|缴费|参保)?(?:情况|的)?(?:凭证|证明|记录|凭据|明细|清单)|参保证明/u,
  ],
  ['授权书', /授权(?:委托)?(?:书|函)|法人委托书/u],
  ['法定代表人身份证明', /法定代表人身份证明?|法人身份证明/u],
  ['质量管理体系认证', /质量管理体系|iso[-:]?9001(?!\d)/u],
  ['环境管理体系认证', /环境管理体系|iso[-:]?14001(?!\d)/u],
  ['职业健康安全管理体系认证', /职业健康安全管理体系|iso[-:]?45001(?!\d)/u],
  ['安全生产许可证', /安全生产许可/u],
  ['食品经营许可证', /食品经营许可/u],
  ['类似业绩', /(?:类似|同类|同等)(?:项目|合同|服务|产品)?(?:业绩|经验|合同)|业绩合同/u],
  ['信用证明', /信用(?:查询|报告|证明|记录)|信用中国|征信报告/u],
  ['审计报告', /审计报告|经审计的?财务报告/u],
  ['保证金凭证', /保证金(?:缴纳|支付|转账|汇款)?(?:凭证|回单|收据|证明)/u],
  ['投标函', /投标函|投标书/u],
  ['报价表', /报价(?:明细|汇总|一览)?表|开标一览表/u],
  ['技术响应表', /技术(?:参数)?(?:响应|偏离|偏差)表/u],
  ['商务响应表', /商务(?:条款)?(?:响应|偏离|偏差)表/u],
  ['中小企业声明函', /中小(?:微)?企业声明(?:书|函)/u],
];

const subjects: [string, RegExp][] = [
  ...documents,
  ['质保', /质保|质量保证期|保修|warranty/u],
  [
    '交货期',
    /交货期|交付期|供货期|交货时间|供货时间|交付时间|交期|供货周期|交付周期|到货期|完成交货|完成交付|交付完毕/u,
  ],
  ['支付', /付款|支付|结算方式|付清|款项结清/u],
  [
    '离线运行',
    /(?:离线|脱机|断网|无网络|无网|未联网)(?:环境下?|时|状态下?|模式)?(?:仍)?(?:可|能|可以|正常|独立)*(?:使用|运行|工作|操作|访问)|离线模式|脱机模式/u,
  ],
  ['内存', /内存|运行存储|运存|\bram\b/u],
  ['处理器', /处理器|cpu/u],
  ['响应时间', /响应时间|响应时限|响应速度|响应期|内响应/u],
  ['投标有效期', /(?:投标|报价|响应)有效期/u],
];

function compact(value: string) {
  return value.normalize('NFKC').toLowerCase().replace(/\s/gu, '');
}

export function documentNames(value: string) {
  const text = compact(value);
  return documents.filter(([, pattern]) => pattern.test(text)).map(([label]) => label);
}

function measures(value: string) {
  return new Set(
    value.match(
      /(?<!\d)\d+(?:\.\d+)?(?:gbps|mbps|[kmgt]b|mhz|ghz|小时|分钟|个月|工作日|日历天|天|年|%)/gu,
    ),
  );
}

function terms(value: string) {
  const text = compact(value);
  const topics = subjects.filter(([, pattern]) => pattern.test(text)).map(([label]) => label);
  const parts =
    value
      .normalize('NFKC')
      .toLowerCase()
      .replace(
        /投标人|投标文件|响应文件|供应商|必须|应当|提供|提交|本项目|相关|要求|证明材料|复印件|扫描件|加盖公章|有效的?|满足|不得|否则|废标|具备|我方|技术参数|商务条款|证书|证明|材料|文件|\b(?:shall|must|the|bidder|provide|submit)\b/gu,
        ' ',
      )
      .match(/[\p{Script=Han}]{2,}|[a-z][a-z0-9-]+/gu) ?? [];
  const words = new Set<string>();
  for (const part of parts) {
    if (/^[a-z]/u.test(part)) words.add(part);
    else for (let i = 1; i < part.length; i++) words.add(part.slice(i - 1, i + 1));
  }
  return { topics, words, measures: measures(text) };
}

const negative =
  /未能?(?:附|提交|提供|具备|取得|满足|响应|通过|达到)|不(?:予|再)?(?:提供|支持|满足|具备|接受|符合|响应)|无法(?:提交|提供|满足|响应|达到)|缺少|缺失|尚无|暂缺|待补(?:充|交)|负偏离/u;

function hasDenial(text: string, labels: string[]) {
  if (!negative.test(text)) return false;
  const topics = subjects.filter(([name]) => labels.includes(name));
  const relevant = text
    .split(/[。；;，,！？!?]|但(?:是)?|不过/u)
    .filter((part) =>
      topics.length
        ? topics.some(([, pattern]) => pattern.test(part))
        : labels.some((label) => part.includes(label)),
    );
  return !relevant.length || relevant.some((part) => negative.test(part));
}

export interface Match {
  line: SourceLine;
  basis: string;
  denied: boolean;
  different: boolean;
}

// Index each file separately. A match can span two consecutive paragraphs within that file.
export function createSearch(lines: SourceLine[]) {
  const index = new Map<string, SourceLine[]>();
  function add(line: SourceLine) {
    const { topics, words } = terms(line.text);
    for (const token of new Set([...topics, ...words])) {
      const hits = index.get(token);
      if (hits) hits.push(line);
      else index.set(token, [line]);
    }
  }
  for (const [index, line] of lines.entries()) {
    add(line);
    const next = lines[index + 1];
    if (
      next &&
      next.line === line.line + 1 &&
      line.text.length + next.text.length <= 1600 &&
      !/【.+】/u.test(line.text + next.text)
    )
      add(lineRange(line, next));
  }
  const cache = new Map<string, Match | undefined>();
  return (request: string): Match | undefined => {
    if (cache.has(request)) return cache.get(request);
    const query = terms(request);
    const hits = new Map<SourceLine, string[]>();
    const keys = query.topics.length ? query.topics : query.words;
    for (const token of keys) {
      for (const line of index.get(token) ?? []) {
        const labels = hits.get(line);
        if (labels) labels.push(token);
        else hits.set(line, [token]);
      }
    }
    let best: Match | undefined;
    let bestScore = -Infinity;
    for (const [line, labels] of hits) {
      if (!query.topics.length && labels.length < Math.min(2, query.words.size)) continue;
      const candidate = compact(line.text);
      const denied = hasDenial(candidate, labels);
      const values = measures(candidate);
      const matchingValues = [...query.measures].filter((value) => values.has(value));
      const different = matchingValues.length !== query.measures.size;
      const score =
        labels.length * 4 + matchingValues.length * 2 - (line.endLine ? 1 : 0) - (denied ? 2 : 0);
      if (score <= bestScore) continue;
      bestScore = score;
      const basis = [...labels.slice(0, 4), ...matchingValues.slice(0, 3)].join('、');
      best = { line, basis, denied, different };
    }
    cache.set(request, best);
    return best;
  };
}
