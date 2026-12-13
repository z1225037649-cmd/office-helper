import { analyze } from './analysis';
import {
  all,
  attr,
  child,
  children,
  elements,
  paragraph,
  paragraphText,
  serialize,
  word,
  type WordDocument,
} from './package';

const prefix = 'OfficeHelperTOC:';

async function fingerprint(node: Element) {
  // Rebuild from the same namespace context to include edits to text and markup.
  const bytes = new TextEncoder().encode(serialize(node));
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes));
  return [...digest.slice(0, 16)].map((byte) => byte.toString(16).padStart(2, '0')).join('');
}

export async function updateContents(doc: WordDocument) {
  const headings = analyze(doc).filter((info) => info.level > 0);
  if (!headings.length)
    throw new Error('未找到带标题级别或明确编号的段落。请先在 Word 中设置标题样式。');
  const ours = children(doc.body, 'sdt').filter((node) =>
    attr(child(child(node, 'sdtPr'), 'tag')).startsWith(prefix),
  );
  if (ours.length > 1) throw new Error('发现多份目录，请先保留一份再更新。');
  const native =
    all(doc.body, 'instrText').some((node) => /\bTOC\b/iu.test(node.textContent ?? '')) ||
    all(doc.body, 'fldSimple').some((node) => /\bTOC\b/iu.test(attr(node, 'instr')));
  const knownEntries = doc.paragraphs.flatMap((node) => {
    const id = attr(child(child(node, 'pPr'), 'pStyle'));
    const match = /^(?:toc|目录)\s*(\d+)$/iu.exec(doc.styles.get(id)?.name || id);
    return match
      ? [{ level: Number(match[1]), text: paragraphText(node).split('\t')[0]!.trim() }]
      : [];
  });
  const labels = headings.map((heading) => heading.text.trim());
  const lines = headings.map(
    (heading) => `${heading.level} 级 · 第 ${heading.index + 1} 段 · ${heading.text.trim()}`,
  );
  if (native || knownEntries.length) {
    const consistent =
      knownEntries.length === labels.length &&
      knownEntries.every(
        (entry, index) => entry.text === labels[index] && entry.level === headings[index]!.level,
      );
    const state = !knownEntries.length
      ? '未能读取目录结果'
      : consistent
        ? '标题层级、顺序与文字一致'
        : '目录与正文标题可能不一致';
    return {
      changed: false,
      lines: [`已有 Word 目录，${state}。请在 Word 中右键目录，选择“更新整个目录”。`, ...lines],
    };
  }
  const previous = ours[0];
  if (previous) {
    const content = child(previous, 'sdtContent');
    if (
      !content ||
      `${prefix}${await fingerprint(content)}` !== attr(child(child(previous, 'sdtPr'), 'tag'))
    )
      throw new Error('原目录已被手工或其他软件修改。请先在副本中核对并移除该目录，再生成新目录。');
    const entries = children(content, 'p').slice(1);
    if (
      entries.length === headings.length &&
      entries.every((node, index) => {
        const indent = attr(child(child(node, 'pPr'), 'ind'), 'left');
        return (
          paragraphText(node) === labels[index] &&
          Number(indent) === (headings[index]!.level - 1) * 360
        );
      })
    )
      return { changed: false, lines: ['目录与正文的标题文字、层级和顺序一致。', ...lines] };
  } else if (doc.paragraphs.some((node) => /^目\s*录$/u.test(paragraphText(node).trim()))) {
    return {
      changed: false,
      lines: ['发现手工目录标题，保留原目录。请对照以下正文标题逐项复核。', ...lines],
    };
  }
  const sdt = word(doc.xml, 'sdt');
  const props = sdt.appendChild(word(doc.xml, 'sdtPr'));
  props.appendChild(word(doc.xml, 'alias', { val: '办公小帮手目录' }));
  const content = sdt.appendChild(word(doc.xml, 'sdtContent'));
  content.appendChild(paragraph(doc.xml, '目录', 'center'));
  for (const info of headings) {
    const p = paragraph(doc.xml, info.text.trim());
    const pPr = p.insertBefore(word(doc.xml, 'pPr'), p.firstChild);
    pPr.appendChild(word(doc.xml, 'ind', { left: (info.level - 1) * 360 }));
    content.appendChild(p);
  }
  if (previous) doc.body.replaceChild(sdt, previous);
  else doc.body.insertBefore(sdt, elements(doc.body)[0] ?? null);
  props.appendChild(word(doc.xml, 'tag', { val: `${prefix}${await fingerprint(content)}` }));
  return {
    changed: true,
    lines: [
      `${previous ? '目录与正文不一致，更新' : '在正文开头添加'} ${headings.length} 条分级目录。目录列出标题，不含动态页码。`,
      ...lines,
    ],
  };
}
