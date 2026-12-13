import { analyzeBidChecklist, type BidChecklistCategory } from '../bid-checklist/analyze';
import { inspectDetails } from './checks';
import {
  sourceLines,
  type BidSource,
  type Category,
  type InspectionItem,
  type SourceLine,
} from './model';

const sections: [Category, RegExp][] = [
  [
    'scoring',
    /评分|评审标准|评标办法|分值|得分|加分|扣分|满分|\d+(?:\.\d+)?\s*分(?:[，。；）)]|$)|\bscoring\b/iu,
  ],
  [
    'deadline',
    /开标(?:时间|日期)|报名(?:时间|日期)|截止|截至|递交时间|答疑时间|时间节点|招标日程/u,
  ],
  ['qualification', /资格|资质|许可证|营业执照|业绩|信用证明|纳税证明|社保记录/u],
  [
    'commercial',
    /商务|付款|支付|交货期|交付期|交货地点|履约保证金|违约责任|投标有效期|结算方式|报价要求/u,
  ],
  ['technical', /技术|参数|性能|规格|兼容|分辨率|内存|容量|带宽|处理器|质保|保修|响应时间|[≥≤]/u],
  ['submission', /必交|必备材料|必需材料|提交材料|材料清单|须提交|应提交|投标文件组成/u],
];
const risk =
  /废标|无效(?:标|投标|响应)|(?:投标|响应)(?:将被|为|视为)?无效|否决(?:其)?投标|拒绝其投标|不予受理|取消(?:其)?(?:投标|中标)资格|一票否决|实质性(?:条款|要求)|[★▲]|disqualif|bid (?:will be )?rejected/iu;
const waived =
  /不(?:作为|构成|导致|予以)废标|不(?:予|会)否决|无须|无需|不必|不需|不须|[不未]要求|可不(?:提交|提供)|非必交|可选材料|\bnot\s+(?:required|mandatory|necessary|needed)\b/iu;
const clauseBoundary = /[。；;，,！？!?]|(?<!不)但(?:是)?|不过|\b(?:but|however|yet)\b/iu;
const materials =
  /证书|执照|资质|证明|许可证|声明函|授权书|承诺书|保证金凭证|复印件|扫描件|原件|副本|文件|材料|报告|清单|业绩合同|附件|报价表|响应表|投标函|certificate|licen[cs]e/iu;
const mustSupply =
  /必交|必备|必须|应当|须|需要|需提供|需提交|提交|提供|附上|出具|附带|附有|附具|上传|具备|持有|递交|[★▲]|\b(?:must|submit|provide|shall)\b/iu;

function classify(
  text: string,
  base: BidChecklistCategory | undefined,
  section: Category | undefined,
) {
  const direct = sections.find(([, pattern]) => pattern.test(text))?.[0];
  if (direct === 'scoring' || direct === 'deadline' || base === 'deadline')
    return direct === 'scoring' ? direct : 'deadline';
  if (section === 'scoring') return section;
  if (direct && direct !== 'submission') return direct;
  if (base && base !== 'other' && base !== 'submission') return base;
  return section ?? direct ?? base ?? 'other';
}

function requirements(lines: SourceLine[]) {
  const results: { item: InspectionItem; terms: Set<string> }[] = [];
  let section: Category | undefined;
  let listOfMaterials = false;
  for (const original of lines) {
    const text = original.text.trim();
    const title = text.replace(
      /^(?:第[一二三四五六七八九十\d]+[章节]|[一二三四五六七八九十\d]+[、.．])\s*/u,
      '',
    );
    if (
      /^(?:资格(?:条件|要求)|投标人资格要求|技术(?:规格|参数|要求|标准)|商务(?:条款|要求)|评分(?:标准|办法|细则)|评标办法|时间节点|招标日程|(?:必交|必备|提交|证明)材料(?:清单)?|材料清单|投标文件组成|项目背景|项目概况|其他说明|附录)[:：]?$/u.test(
        title,
      )
    ) {
      section = sections.find(([, pattern]) => pattern.test(title))?.[0];
      listOfMaterials = /材料|文件组成/u.test(title);
      continue;
    }
    const clauses = text
      .split(clauseBoundary)
      .filter((clause) => clause.trim() && !waived.test(clause));
    const affirmative = clauses.join('，');
    // A request to explain an exemption still needs an answer, but not the waived document.
    const request = affirmative || text;
    const base = analyzeBidChecklist(request)[0]?.category;
    if (!affirmative && !base) continue;
    const critical = risk.test(affirmative);
    const materialRequired =
      listOfMaterials ||
      /必交|必备材料/u.test(affirmative) ||
      clauses.some(
        (clause) =>
          materials.test(clause) &&
          mustSupply.test(clause) &&
          !/不得(?:提交|提供)|严禁/u.test(clause),
      );
    const explicit = sections.some(([, pattern]) => pattern.test(affirmative));
    if (!base && !critical && !materialRequired && !explicit && !section) continue;
    if (
      !base &&
      !critical &&
      !materialRequired &&
      /^(?:项目背景|说明|备注|示例|项目概况)[:：]/u.test(text)
    )
      continue;
    const category = classify(affirmative, base, section);
    const reasons = [];
    if (critical) reasons.push('含否决、废标或重点条款标记，请核实适用条件。');
    if (materialRequired) reasons.push('疑似必交材料，请对照原文核实。');
    const item: InspectionItem = {
      category,
      original,
      critical,
      materialRequired,
      attention: critical,
      reason: reasons.join(''),
    };
    results.push({ item, terms: tokens(request) });
  }
  return results;
}

// Index adjacent Chinese characters and complete alphanumeric tokens. Responses and
// evidence are searched independently, so a certificate cannot stand in for a response.
function tokens(text: string): Set<string> {
  const parts =
    text
      .normalize('NFKC')
      .toLowerCase()
      .replace(
        /投标人|投标文件|响应文件|供应商|必须|应当|提供|提交|本项目|相关|要求|证明材料|复印件|加盖公章|有效的?|满足|不得|否则|废标|具备|我方|\b(?:shall|must|the|bidder|provide|submit)\b/gu,
        ' ',
      )
      .match(/[\p{Script=Han}]{2,}|[a-z][a-z0-9-]+|\d+(?:\.\d+)?[a-z]+/gu) ?? [];
  const terms = new Set<string>();
  for (const part of parts) {
    if (/^[a-z0-9]/u.test(part)) terms.add(part);
    else for (let i = 1; i < part.length; i++) terms.add(part.slice(i - 1, i + 1));
  }
  return terms;
}

function createSearch(lines: SourceLine[]) {
  const index = new Map<string, SourceLine[]>();
  for (const line of lines) {
    for (const term of tokens(line.text)) {
      const hits = index.get(term);
      if (hits) hits.push(line);
      else index.set(term, [line]);
    }
  }
  return (terms: Set<string>): SourceLine | undefined => {
    const scores = new Map<SourceLine, number>();
    let best: SourceLine | undefined;
    let bestScore = terms.size <= 2 ? 0 : 1;
    for (const term of terms) {
      for (const line of index.get(term) ?? []) {
        const score = (scores.get(line) ?? 0) + 1;
        scores.set(line, score);
        if (score > bestScore) {
          bestScore = score;
          best = line;
        }
      }
    }
    return best;
  };
}

export function inspectBid(
  tender: BidSource,
  response: BidSource,
  materials: BidSource[],
  reference: string,
): InspectionItem[] {
  if (!tender.text.trim() && !response.text.trim() && !materials.length)
    throw new TypeError('请添加招标文件、投标文件或证明材料。');
  if ([tender, response, ...materials].some((source) => source.text.length > 200_000))
    throw new TypeError('单份文档请控制在 200,000 字符以内。');
  const tenderLines = sourceLines(tender, '招标');
  const responseLines = sourceLines(response, '投标');
  const evidence = materials.map((material, index) => sourceLines(material, `材料 ${index + 1}`));
  const requests = requirements(tenderLines);
  if (requests.length) {
    const findResponse = createSearch(responseLines);
    const findEvidence = evidence.map(createSearch);
    for (const { item, terms } of requests) {
      item.response = findResponse(terms);
      item.evidence = findEvidence
        .map((search) => search(terms))
        .filter((line): line is SourceLine => !!line);
      if (!responseLines.length) item.reason += '未提供投标正文，尚未比对应答。';
      else if (!item.response) {
        item.reason += '投标正文未找到相近表述，可能漏答。';
        item.possibleOmission = true;
      } else item.reason += '按相同关键词找到应答候选，请核实内容及偏差。';
      if (item.materialRequired && !item.evidence.length) {
        if (materials.length) {
          item.reason += '材料中未检索到相近文字，可能缺件。';
          item.possibleOmission = true;
        } else item.reason += '未添加证明材料，尚未核对齐备性。';
      }
      item.attention = !!(
        item.critical ||
        item.possibleOmission ||
        (item.materialRequired && !item.evidence.length)
      );
    }
  }
  return [
    ...requests.map(({ item }) => item),
    ...inspectDetails(tenderLines, responseLines, evidence, reference),
  ];
}
