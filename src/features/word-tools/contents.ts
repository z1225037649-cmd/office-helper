import { analyze } from './analysis';
import {
  all,
  attr,
  child,
  children,
  elements,
  ensure,
  paragraph,
  paragraphStyle,
  paragraphText,
  putText,
  serialize,
  setWordAttr,
  word,
  type WordDocument,
} from './package';

const prefix = 'OfficeHelperTOC:';
const dynamicPrefix = 'OfficeHelperDynamicTOC:';

function contentsFields(body: Element) {
  const toc = /^\s*TOC\b/iu;
  // Word can split a single instruction across runs or nest fields inside a result.
  // A null frame marks the result, which must not be appended to the parent code.
  const fields: { node: Element; code: string | null }[] = [];
  const found = new Set<Element>();
  for (const node of all(body, '*')) {
    if (node.localName === 'fldSimple' && toc.test(attr(node, 'instr'))) found.add(node);
    if (node.localName === 'instrText') {
      const text = node.textContent ?? '';
      if (!fields.length && toc.test(text)) found.add(node);
      const field = fields.at(-1);
      if (field?.code != null) field.code += text;
    }
    if (node.localName !== 'fldChar') continue;
    const type = attr(node, 'fldCharType');
    if (type === 'begin') fields.push({ node, code: '' });
    else if (fields.length && (type === 'separate' || type === 'end')) {
      const field = fields.at(-1)!;
      if (toc.test(field.code ?? '')) found.add(field.node);
      if (type === 'separate') field.code = null;
      else fields.pop();
    }
  }
  for (const field of fields) if (field.code && toc.test(field.code)) found.add(field.node);
  return [...found];
}

async function fingerprint(node: Element) {
  // Rebuild from the same namespace context to include edits to text and markup.
  const bytes = new TextEncoder().encode(serialize(node));
  const digest = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes));
  return [...digest.slice(0, 16)].map((byte) => byte.toString(16).padStart(2, '0')).join('');
}

function addDynamicFields(
  doc: WordDocument,
  content: Element,
  headings: ReturnType<typeof analyze>,
) {
  const entries = children(content, 'p').slice(1);
  const bookmarks = all(doc.body, 'bookmarkStart');
  const names = new Set(bookmarks.map((node) => attr(node, 'name')));
  let next = bookmarks.reduce((max, node) => Math.max(max, Number(attr(node, 'id')) || 0), 0) + 1;
  for (const [i, heading] of headings.entries()) {
    const p = heading.node;
    const props = child(p, 'pPr') ?? p.insertBefore(word(doc.xml, 'pPr'), p.firstChild);
    setWordAttr(
      ensure(props, 'outlineLvl', ['divId', 'cnfStyle', 'rPr', 'sectPr', 'pPrChange']),
      'val',
      heading.level - 1,
    );
    let name = children(p, 'bookmarkStart')
      .map((node) => attr(node, 'name'))
      .find((name) => /^_OHToc\d+$/u.test(name));
    if (!name) {
      while (names.has(`_OHToc${next}`)) next++;
      name = `_OHToc${next}`;
      p.insertBefore(word(doc.xml, 'bookmarkStart', { name, id: next }), props.nextSibling);
      p.appendChild(word(doc.xml, 'bookmarkEnd', { id: next++ }));
    }
    const entry = entries[i]!;
    const pPr = child(entry, 'pPr')!;
    const tabs = ensure(pPr, 'tabs', ['ind']);
    tabs.appendChild(word(doc.xml, 'tab', { val: 'right', leader: 'dot', pos: 8300 }));
    if (i === 0) {
      const start = entry.insertBefore(word(doc.xml, 'r'), pPr.nextSibling);
      start.appendChild(word(doc.xml, 'fldChar', { fldCharType: 'begin', dirty: 'true' }));
      putText(start.appendChild(word(doc.xml, 'instrText')), ' TOC \\o "1-9" \\h \\z \\u ');
      start.appendChild(word(doc.xml, 'fldChar', { fldCharType: 'separate' }));
    }
    entry.appendChild(word(doc.xml, 'r')).appendChild(word(doc.xml, 'tab'));
    const reference = entry.appendChild(
      word(doc.xml, 'fldSimple', { instr: ` PAGEREF ${name} \\h `, dirty: 'true' }),
    );
    reference.appendChild(word(doc.xml, 'r')).appendChild(word(doc.xml, 't')).textContent = '…';
    if (i === entries.length - 1)
      entry
        .appendChild(word(doc.xml, 'r'))
        .appendChild(word(doc.xml, 'fldChar', { fldCharType: 'end' }));
  }
}

export async function updateContents(doc: WordDocument, dynamic = false) {
  const headings = analyze(doc).filter((info) => info.level > 0);
  const fields = contentsFields(doc.body);
  if (!headings.length && !(dynamic && fields.length))
    throw new Error('未找到带标题级别或明确编号的段落。请先在 Word 中设置标题样式。');
  const tag = (node: Element) => attr(child(child(node, 'sdtPr'), 'tag'));
  const ours = children(doc.body, 'sdt').filter(
    (node) => tag(node).startsWith(prefix) || tag(node).startsWith(dynamicPrefix),
  );
  if (ours.length > 1) throw new Error('发现多份目录，请先保留一份再更新。');
  const previous = ours[0];
  const previousDynamic = previous && tag(previous).startsWith(dynamicPrefix);
  const canRebuild =
    dynamic &&
    previousDynamic &&
    headings.length &&
    fields.length === 1 &&
    tag(previous) === `${dynamicPrefix}${await fingerprint(child(previous, 'sdtContent')!)}`;
  const knownEntries = doc.paragraphs.flatMap((node) => {
    const style = paragraphStyle(doc, child(node, 'pPr'));
    const match = /^(?:toc|目录)\s*(\d+)$/iu.exec(style.name);
    return match
      ? [{ level: Number(match[1]), text: paragraphText(node).split('\t')[0]!.trim() }]
      : [];
  });
  const labels = headings.map((heading) => heading.text.trim());
  const lines = headings.map(
    (heading) => `${heading.level} 级 · 第 ${heading.index + 1} 段 · ${heading.text.trim()}`,
  );
  if ((fields.length || knownEntries.length) && !canRebuild) {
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
    if (dynamic && fields.length) {
      for (const field of fields) {
        if (field.localName === 'instrText')
          throw new Error('已有目录域不完整，请先用 Word 修复。');
        if (['1', 'true', 'on'].includes(attr(field, 'fldLock')))
          throw new Error('已有目录域已锁定，请先在 Word 中解除锁定。');
        setWordAttr(field, 'dirty', 'true');
      }
      return {
        changed: true,
        lines: [
          `保留 ${fields.length} 份 Word 原生目录的格式和选项，${state}。已标记重新计算目录与页码。`,
          ...lines,
        ],
      };
    }
    return {
      changed: false,
      lines: [`已有 Word 目录，${state}。请在 Word 中右键目录，选择“更新整个目录”。`, ...lines],
    };
  }
  if (previous) {
    const content = child(previous, 'sdtContent');
    if (
      !content ||
      `${previousDynamic ? dynamicPrefix : prefix}${await fingerprint(content)}` !== tag(previous)
    )
      throw new Error('原目录已被手工或其他软件修改。请先在副本中核对并移除该目录，再生成新目录。');
    const entries = children(content, 'p').slice(1);
    if (
      !dynamic &&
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
  if (dynamic) addDynamicFields(doc, content, headings);
  if (previous) doc.body.replaceChild(sdt, previous);
  else doc.body.insertBefore(sdt, elements(doc.body)[0] ?? null);
  props.appendChild(
    word(doc.xml, 'tag', {
      val: `${dynamic ? dynamicPrefix : prefix}${await fingerprint(content)}`,
    }),
  );
  return {
    changed: true,
    lines: [
      dynamic
        ? `为 ${headings.length} 个标题设置对应大纲级别，写入 Word 动态目录与页码域。`
        : `${previous ? '目录与正文不一致，更新' : '在正文开头添加'} ${headings.length} 条分级目录。目录列出标题，不含动态页码。`,
      ...lines,
    ],
  };
}
