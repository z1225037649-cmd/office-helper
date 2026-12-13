import JSZip from 'jszip';
import { docxTemplateLimits } from '../document-template/docx';
import { auditReport, compareParagraphs, structureReport } from './analysis';
import { compose, mergeDocuments, splitDocument, type WritingOptions } from './assemble';
import { updateContents } from './contents';
import { formatDocument, layoutObjects, replaceText, type LayoutOptions } from './edit';
import { openDocument, paragraphText, safeName, saveDocument, type WordFile } from './package';
import { setPageNumbers, type PageOptions } from './pages';

export { templates } from './assemble';
export type { WordFile } from './package';

export const tools = {
  structure: '识别文档结构',
  audit: '检查全文格式',
  contents: '生成或核对标题目录',
  pages: '设置页眉、页脚和页码',
  compare: '对比原稿与新稿',
  format: '批量统一排版',
  replace: '批量替换文字',
  text: '批量转为 TXT',
  compose: '按模板写文书',
  layout: '调整图片和表格',
  merge: '合并多份文档',
  split: '按章节拆分',
};

export type WordAction =
  | { kind: 'structure' | 'audit' | 'contents' | 'compare' | 'format' | 'text' | 'merge' }
  | ({ kind: 'pages' } & PageOptions)
  | { kind: 'replace'; find: string; replacement: string }
  | ({ kind: 'compose' } & WritingOptions)
  | ({ kind: 'layout' } & LayoutOptions)
  | { kind: 'split'; level: number };

export interface WordPreview {
  readonly lines: readonly string[];
  readonly filenames: readonly string[];
  readonly downloadName: string;
}

const downloads = new WeakMap<WordPreview, WordFile>();

export function cancelWordPreview(preview: WordPreview) {
  downloads.delete(preview);
}

export function confirmWordPreview(preview: WordPreview) {
  const file = downloads.get(preview);
  if (!file) throw new Error('预览已失效，请重新预览。');
  downloads.delete(preview);
  return file;
}

async function prepareOutput(lines: string[], outputs: WordFile[]): Promise<WordPreview> {
  if (!outputs.length) throw new Error('没有生成可下载的文件，请核对所选操作。');
  const filenames = outputs.map((file) => file.name);
  let download = outputs[0]!;
  if (outputs.length > 1) {
    const zip = new JSZip();
    const duplicate =
      new Set(filenames.map((name) => name.toLowerCase())).size !== filenames.length;
    for (const [index, file] of outputs.entries()) {
      if (duplicate) filenames[index] = `${String(index + 1).padStart(2, '0')}-${file.name}`;
      zip.file(filenames[index]!, file.bytes, { createFolders: false });
    }
    download = { name: '文档处理结果.zip', bytes: await zip.generateAsync({ type: 'uint8array' }) };
  }
  const preview = Object.freeze({
    lines: Object.freeze(lines),
    filenames: Object.freeze(filenames),
    downloadName: download.name,
  });
  downloads.set(preview, download);
  return preview;
}

function textFile(name: string, lines: string[]): WordFile {
  return { name: `${name}.txt`, bytes: new TextEncoder().encode(`\ufeff${lines.join('\r\n')}`) };
}

export function checkWordFiles(
  kind: WordAction['kind'],
  sources: readonly { name: string; size: number }[],
) {
  if (kind === 'compose') return;
  if (!sources.length || sources.length > 12) throw new Error('请选择 1 到 12 份 DOCX。');
  if (kind === 'compare' && sources.length !== 2)
    throw new Error('请按原稿、新稿顺序选择两份 DOCX。');
  if (kind === 'merge' && sources.length < 2) throw new Error('合并需要至少两份 DOCX。');
  if (['structure', 'audit', 'contents', 'split'].includes(kind) && sources.length !== 1)
    throw new Error('该操作每次处理一份 DOCX。');
  if (
    sources.some(
      (source) =>
        !/\.docx$/iu.test(source.name) ||
        source.size <= 0 ||
        source.size > docxTemplateLimits.fileBytes,
    )
  )
    throw new Error('请选择每份不超过 10 MB 的非空 DOCX。');
  if (sources.reduce((sum, file) => sum + file.size, 0) > 30 * 1024 * 1024)
    throw new Error('本次所选文件合计超过 30 MB，请分批处理。');
}

export async function previewWordAction(
  input: WordAction,
  sources: readonly WordFile[],
): Promise<WordPreview> {
  const action = structuredClone(input);
  if (action.kind === 'compose') {
    const { lines, file } = await compose(action);
    return prepareOutput(lines, [file]);
  }
  checkWordFiles(
    action.kind,
    sources.map((source) => ({ name: source.name, size: source.bytes.length })),
  );
  const files = sources.map(({ name, bytes }) => ({ name, bytes: new Uint8Array(bytes) }));
  const first = await openDocument(files[0]!);
  const stem = safeName(first.source.name);
  if (action.kind === 'merge') {
    const rest = [];
    for (const file of files.slice(1)) rest.push(await openDocument(file));
    const { lines, file } = await mergeDocuments(first, rest);
    return prepareOutput(lines, [file]);
  }
  if (action.kind === 'split') {
    const { lines, outputs } = await splitDocument(first, action.level);
    return prepareOutput(lines, outputs);
  }
  if (action.kind === 'compare') {
    const second = await openDocument(files[1]!);
    const lines = [
      `原稿 ${first.source.name} · 新稿 ${second.source.name}`,
      ...compareParagraphs(
        first.paragraphs.map(paragraphText),
        second.paragraphs.map(paragraphText),
      ),
    ];
    return prepareOutput(lines, [textFile(`${stem}.对比`, lines)]);
  }
  if (action.kind === 'structure' || action.kind === 'audit') {
    const report = action.kind === 'structure' ? structureReport(first) : auditReport(first);
    const lines = [first.source.name, ...report];
    return prepareOutput(lines, [textFile(`${stem}.${tools[action.kind]}`, lines)]);
  }
  const lines: string[] = [];
  const outputs: WordFile[] = [];
  for (const [index, file] of files.entries()) {
    const doc = index === 0 ? first : await openDocument(file);
    const base = safeName(file.name);
    lines.push(`文件 ${file.name}`);
    if (action.kind === 'text') {
      const text = doc.paragraphs.map(paragraphText);
      outputs.push(textFile(`${base}.正文`, text));
      lines.push(`${text.length} 个段落 · ${text.join('\n').length} 个字符`, ...text.slice(0, 3));
    } else if (action.kind === 'format') {
      const formatted = await formatDocument(doc);
      lines.push(...formatted.lines);
      outputs.push({ name: `${base}.统一格式.docx`, bytes: formatted.bytes });
    } else if (action.kind === 'contents') {
      const result = await updateContents(doc);
      lines.push(...result.lines);
      outputs.push(
        result.changed
          ? { name: `${base}.目录.docx`, bytes: await saveDocument(doc) }
          : textFile(`${base}.目录核对`, lines),
      );
    } else if (action.kind === 'replace') {
      const result = replaceText(doc, action.find, action.replacement);
      lines.push(...result.lines);
      outputs.push({
        name: `${base}.替换.docx`,
        bytes: result.changed ? await saveDocument(doc) : file.bytes,
      });
    } else if (action.kind === 'layout') {
      lines.push(...layoutObjects(doc, action));
      outputs.push({ name: `${base}.图表.docx`, bytes: await saveDocument(doc) });
    } else if (action.kind === 'pages') {
      lines.push(...(await setPageNumbers(doc, action)));
      outputs.push({ name: `${base}.页码.docx`, bytes: await saveDocument(doc) });
    }
  }
  return prepareOutput(lines, outputs);
}
