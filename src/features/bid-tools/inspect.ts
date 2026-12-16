import { analyzeBidChecklist, type BidChecklistCategory } from '../bid-checklist/analyze';
import { inspectDetails } from './checks';
import { createSearch, documentNames } from './matching';
import { parseResidualTerms, scanResidualText } from '../word-tools/residuals';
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
  [
    'qualification',
    /资格|资质|许可证|营业执照|业绩|信用证明|纳税证明|社保记录|管理体系认证|完税|参保证明|ISO\s*\d+/iu,
  ],
  [
    'commercial',
    /商务|付款|支付|交货期|交付期|供货期|交付周期|交货地点|履约保证金|违约责任|投标有效期|结算方式|报价要求/u,
  ],
  [
    'technical',
    /技术|参数|性能|规格|兼容|分辨率|内存|容量|带宽|处理器|质保|质量保证期|保修|响应时间|[≥≤]/u,
  ],
  ['submission', /必交|必备材料|必需材料|提交材料|材料清单|须提交|应提交|投标文件组成/u],
];
const risk =
  /废标|无效(?:标|投标|响应)|(?:投标|响应)(?:文件)?(?:将|应|被|为|视为|认定为|判定为|予以|作|按)*(?:无效|否决|拒绝)|否决(?:其|该)?投标|拒绝其投标|不予(?:受理|接受|通过)|(?:未|不)通过(?:资格|符合性)审查|取消(?:其)?(?:投标|中标)资格|一票否决|实质性(?:条款|要求)|[★▲]|disqualif|bid (?:will be )?rejected/iu;
const waived =
  /(?:不(?:作为|属于|构成|视为|作|导致|认定为|影响|予以|会|应|得|予)|非|并非)(?:(?!否则|即为|视同|将被)[^，。；]){0,20}?(?:废标|否决|(?:投标|响应)(?:文件)?无效|无效投标)|无须|无需|不必|不需|不须|[不未]要求|可(?:以)?不(?:提交|提供|附)|免(?:予|于)?(?:提交|提供|交|附)|非必交|可选材料|\bnot\s+(?:required|mandatory|necessary|needed)\b/iu;
const clauseBoundary =
  /[。；;，,！？!?]|(?<!不)但(?:是)?|不过|(?:而|且|仍)(?=(?:须|应|必须|需))|\b(?:but|however|yet)\b/iu;
const materials =
  /证书|执照|资质|证明|许可证|声明函|授权(?:委托)?书|承诺书|凭证|复印件|扫描件|原件|副本|文件|材料|报告|清单|业绩合同|附件|报价表|响应表|投标函|certificate|licen[cs]e/iu;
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
  const results: { item: InspectionItem; request: string }[] = [];
  let section: Category | undefined;
  let listOfMaterials = false;
  let rejectionHeading: SourceLine | undefined;
  let materialHeading: SourceLine | undefined;
  for (const original of lines) {
    const text = original.text.trim();
    const title = text.replace(
      /^(?:第[一二三四五六七八九十\d]+[章节]|[一二三四五六七八九十\d]+[、.．])\s*/u,
      '',
    );
    if (
      risk.test(title) &&
      !waived.test(title) &&
      /(?:情形之一|下列(?:情况|情形)|(?:废标|否决投标|投标无效|无效投标)(?:条款|情形|条件|事项))[^。]*[:：]?$/u.test(
        title,
      )
    ) {
      rejectionHeading = original;
      materialHeading = undefined;
      listOfMaterials = false;
      section = undefined;
      continue;
    }
    if (
      /^(?:资格(?:条件|要求)|投标人资格要求|技术(?:规格|参数|要求|标准)|商务(?:条款|要求)|评分(?:标准|办法|细则)|评标办法|时间节点|招标日程|(?:必交|必备|提交|证明)材料(?:清单)?|材料清单|投标文件组成|项目背景|项目概况|其他说明|附录|(?:投标人|供应商)?(?:必须|须|应|需)(?:提交|提供)(?:如下|以下|下列)(?:证明|资格)?材料)[:：]?$/u.test(
        title,
      )
    ) {
      section = sections.find(([, pattern]) => pattern.test(title))?.[0];
      listOfMaterials = /材料|文件组成/u.test(title);
      materialHeading = listOfMaterials ? original : undefined;
      rejectionHeading = undefined;
      continue;
    }
    if (!/^(?:[（(]?[一二三四五六七八九十\d]+[)）、.．]|[-•])/u.test(text))
      rejectionHeading = undefined;
    const clauses = text
      .replace(/[（(]([^()（）]*)[）)]/gu, (full, content: string) =>
        waived.test(content) ? '' : full,
      )
      .split(clauseBoundary)
      .filter((clause) => clause.trim() && !waived.test(clause));
    const affirmative = clauses.join('，');
    // A request to explain an exemption still needs an answer, but not the waived document.
    const request = affirmative || text;
    const base = analyzeBidChecklist(request)[0]?.category;
    if (!affirmative && !(base && /说明|解释|确认|证明为何|explain|state|confirm/iu.test(text)))
      continue;
    const marker = risk.exec(affirmative)?.[0];
    const critical = !!(marker || rejectionHeading);
    const materialRequired =
      listOfMaterials ||
      /必交|必备材料/u.test(affirmative) ||
      clauses.some(
        (clause) =>
          (materials.test(clause) || documentNames(clause).length > 0) &&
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
    if (marker) reasons.push(`原文含“${marker}”，请核实否决或重点条款的适用条件。`);
    if (rejectionHeading) reasons.push('本项列于否决条款清单，请对照标题及原文逐项复核。');
    if (materialRequired) reasons.push('疑似必交材料，请对照原文核实。');
    const conditional =
      /除.{1,30}外|豁免|符合.{0,16}条件|仅限|另有规定|[（(][^）)]*(?:免交|免予|无需|可不)/u.test(
        text,
      );
    if (waived.test(text) || conditional)
      reasons.push('含豁免或例外表述，请核实适用主体和提交条件。');
    const item: InspectionItem = {
      category,
      original,
      related: rejectionHeading ?? materialHeading,
      critical,
      materialRequired,
      attention: critical || conditional,
      reason: reasons.join(''),
    };
    const names = materialRequired ? documentNames(affirmative) : [];
    if (names.length > 1 && !/或|任选|任一|其一|其中之一/u.test(affirmative)) {
      for (const name of names) {
        results.push({
          item: { ...item, subject: name, reason: `本项核对“${name}”。${item.reason}` },
          request: name,
        });
      }
    } else results.push({ item, request });
  }
  return results;
}

export function inspectBid(
  tender: BidSource,
  response: BidSource,
  materials: BidSource[],
  reference: string,
  previousTerms: readonly string[] = [],
): InspectionItem[] {
  if (!tender.text.trim() && !response.text.trim() && !materials.length)
    throw new TypeError('请添加招标文件、投标文件或证明材料。');
  if ([tender, response, ...materials].some((source) => source.text.length > 200_000))
    throw new TypeError('单份文档请控制在 200,000 字符以内。');
  const tenderLines = sourceLines(tender, '招标');
  const responseLines = sourceLines(response, '投标');
  const evidence = materials.map((material, index) => sourceLines(material, `材料 ${index + 1}`));
  const requests = requirements(tenderLines);
  const residualTerms = parseResidualTerms(previousTerms);
  const residuals: InspectionItem[] = [];
  for (const original of [...responseLines, ...evidence.flat()]) {
    const hits = scanResidualText(original.text, residualTerms);
    if (hits.length)
      residuals.push({
        category: 'residual',
        original,
        attention: true,
        reason:
          hits
            .map(
              (hit) =>
                (hit.kind === 'placeholder' ? '占位符' : '旧项目残留词') +
                '“' +
                hit.text +
                '”（第 ' +
                (hit.startOffset + 1) +
                '–' +
                hit.endOffset +
                ' 字符）',
            )
            .join('；') + '。请在交标前逐项核对，本检查不自动修改正文。',
      });
  }
  if (requests.length) {
    const findResponse = createSearch(responseLines);
    for (const { item, request } of requests) {
      const answer = findResponse(request);
      item.response = answer?.line;
      item.evidence = [];
      if (!responseLines.length) item.reason += '未提供投标正文，尚未比对应答。';
      else if (!answer) {
        item.reason += '投标正文未找到相近表述，可能漏答。';
        item.possibleOmission = true;
      } else {
        item.reason += `应答候选匹配“${answer.basis}”，请核实内容及偏差。`;
        if (answer.denied) {
          item.reason += '应答包含否定或缺失表述，请核实是否漏答。';
          item.possibleOmission = true;
        }
        if (answer.different) {
          item.reason += '应答未找到相同的数值及单位，请核对参数或期限。';
          item.attention = true;
        }
      }
    }
    for (const [index, lines] of evidence.entries()) {
      const findEvidence = createSearch(lines);
      for (const { item, request } of requests) {
        const match = findEvidence(request);
        if (!match) continue;
        if (match.denied) {
          item.reason += `材料 ${index + 1} 中“${match.basis}”附近有否定或缺失表述，请核实。`;
          continue;
        }
        item.evidence!.push(match.line);
        item.reason += `材料 ${index + 1} 匹配“${match.basis}”。`;
      }
    }
    for (const { item } of requests) {
      if (item.materialRequired && !item.evidence?.length) {
        if (materials.length) {
          item.reason += '材料中未检索到相近文字，可能缺件。';
          item.possibleOmission = true;
        } else item.reason += '未添加证明材料，尚未核对齐备性。';
      }
      item.attention = !!(
        item.attention ||
        item.possibleOmission ||
        (item.materialRequired && !item.evidence?.length)
      );
    }
  }
  return [
    ...requests.map(({ item }) => item),
    ...inspectDetails(tenderLines, responseLines, evidence, reference),
    ...residuals,
  ];
}
