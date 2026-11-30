import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';
import * as XLSX from '@e965/xlsx';

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..');
const fixtureRoot = resolve(root, 'docs/acceptance-fixtures/s1-v1');
const outputName = process.argv[2] ?? 'native';
if (!/^[a-z0-9-]+$/iu.test(outputName)) {
  throw new Error('输出目录必须是简单目录名（仅字母、数字和连字符）。');
}
const output = resolve(fixtureRoot, outputName);
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');
const xml = (value) =>
  String(value).replace(/[&<>"']/gu, (character) => {
    const entities = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' };
    return entities[character];
  });

function run(text, properties = '') {
  return `<w:r>${properties}<w:t xml:space="preserve">${xml(text)}</w:t></w:r>`;
}

function paragraph(text, { style = 'Normal', list = false, pageBreak = false } = {}) {
  const paragraphProperties = [
    style ? `<w:pStyle w:val="${style}"/>` : '',
    list ? '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' : '',
    pageBreak ? '<w:pageBreakBefore/>' : '',
  ].join('');
  return `<w:p><w:pPr>${paragraphProperties}</w:pPr>${run(text)}</w:p>`;
}

function table(text) {
  return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${paragraph(text)}</w:tc></w:tr></w:tbl>`;
}

function documentPackage(body, { comment = false } = {}) {
  const zip = new JSZip();
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
      (comment
        ? '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>'
        : '') +
      '</Types>',
  );
  zip.file(
    '_rels/.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
  );
  zip.file(
    'word/_rels/document.xml.rels',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/><Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
      (comment
        ? '<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>'
        : '') +
      '</Relationships>',
  );
  zip.file(
    'word/styles.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:eastAsia="SimSun"/><w:sz w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style><w:style w:type="paragraph" w:styleId="CustomTitle"><w:name w:val="Unit Custom Title"/><w:basedOn w:val="Normal"/></w:style><w:style w:type="character" w:styleId="CommentReference"><w:name w:val="Comment Reference"/></w:style></w:styles>',
  );
  zip.file(
    'word/numbering.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="720"/></w:tabs><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>',
  );
  zip.file(
    'word/header1.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>HEADER_SCOPE_SENTINEL</w:t></w:r></w:p></w:hdr>',
  );
  zip.file(
    'word/footer1.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>FOOTER_SCOPE_SENTINEL</w:t></w:r></w:p></w:ftr>',
  );
  if (comment) {
    zip.file(
      'word/comments.xml',
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="0" w:author="Fixture" w:date="2026-11-28T00:00:00Z"><w:p><w:r><w:t>固定人工预期：评论必须保持不变。</w:t></w:r></w:p></w:comment></w:comments>',
    );
  }
  zip.file(
    'word/document.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>' +
      body +
      '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:footerReference w:type="default" r:id="rIdFooter"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>',
  );
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });
}

function makeWorkbook(sheets) {
  const workbook = XLSX.utils.book_new();
  for (const [name, rows] of sheets) {
    XLSX.utils.book_append_sheet(
      workbook,
      XLSX.utils.aoa_to_sheet(rows, { cellDates: true, UTC: true }),
      name,
    );
  }
  return Buffer.from(XLSX.write(workbook, { bookType: 'xlsx', type: 'array', compression: true }));
}

const requirements = (await readFile(resolve(fixtureRoot, 'bid-requirements.txt'), 'utf8'))
  .replace(/\r\n?/gu, '\n')
  .trimEnd()
  .split('\n')
  .slice(1);
const bidBody =
  requirements.map((line) => paragraph(line)).join('') +
  table('附表：本段仅用于确认正文／表格读取边界。');
const bidDocx = await documentPackage(bidBody);

const formatOracle = JSON.parse(await readFile(resolve(fixtureRoot, 'format-case.json'), 'utf8'));
const formatParas = formatOracle.paragraphs.map((item, index) => {
  if (index === 4) return paragraph(item.text, { style: 'Heading1' });
  if (index === 5) return paragraph(item.text, { style: 'CustomTitle' });
  if (index === 6) return paragraph(item.text, { list: true });
  if (index === 7) return table(item.text);
  return paragraph(item.text);
});
const commentParagraph =
  '<w:p><w:pPr><w:pStyle w:val="Normal"/><w:pageBreakBefore/></w:pPr><w:commentRangeStart w:id="0"/><w:bookmarkStart w:id="1" w:name="Phase1Reference"/>' +
  run('恢复检查段落；后续编辑不得被恢复覆盖。') +
  '<w:bookmarkEnd w:id="1"/><w:commentRangeEnd w:id="0"/><w:r><w:rPr><w:rStyle w:val="CommentReference"/></w:rPr><w:commentReference w:id="0"/></w:r></w:p>';
const mixedParagraph =
  '<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr>' +
  run('混合格式：普通字。') +
  run('粗体二号字。', '<w:rPr><w:b/><w:sz w:val="40"/></w:rPr>') +
  '</w:p>';
const fields =
  '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>目录字段哨兵</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>' +
  '<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> REF Phase1Reference </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>交叉引用哨兵</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
const formatBody = formatParas.join('') + commentParagraph + mixedParagraph + fields;
const formatDocx = await documentPackage(formatBody, { comment: true });

const workbookA = await makeWorkbook([
  [
    'A-Q1',
    [
      ['编号', '姓名', '联系方式', '金额', '日期', '备注'],
      ['0001', 'Alice', '13800000001', 10, '2026-11-28', '常规'],
      ['0002', ' alice ', '13800000001', 20, '2026-11-29', '含,逗号'],
    ],
  ],
  [
    'A-Q2',
    [
      ['姓名', '编号', '日期', '金额', '联系方式', '备注'],
      ['Bob', '0003', '2026-02-30', 0, '', '第一行\n第二行'],
    ],
  ],
]);
const workbookB = await makeWorkbook([
  [
    'B-Q1',
    [
      ['联系方式', '姓名', '编号', '日期', '金额', '备注', '部门'],
      ['13800000001', 'ALICE', '0004', '2026-12-01', 30, '隐藏行语义另在原生样本验证', '行政'],
      ['13800000005', '', '0005', '', 'false', '', '财务'],
    ],
  ],
  [
    'B-Q2',
    [
      ['联系方式', '姓名', '编号', '日期', '金额', '备注', '部门'],
      ['13800000006', 'Carol', '0006', ' 2026-11-28 ', '001.50', 'N/A', '档案'],
    ],
  ],
]);

const typedWorkbook = XLSX.utils.book_new();
const typedSheet = XLSX.utils.aoa_to_sheet([
  ['ID', 'Phone', 'Count', 'Active', 'Created', 'Formula'],
  ['00042', '0013800000000', 0, true, new Date('2024-02-29T12:34:56.000Z'), null],
]);
typedSheet.F2 = { t: 'n', f: 'C2+1', v: 1 };
XLSX.utils.book_append_sheet(typedWorkbook, typedSheet, 'TypedValues');
const typedBytes = Buffer.from(XLSX.write(typedWorkbook, { bookType: 'xlsx', type: 'array' }));

const errorWorkbook = XLSX.utils.book_new();
const errorSheet = XLSX.utils.aoa_to_sheet([['Value'], [null]]);
errorSheet.A2 = { t: 'e', v: 7, w: '#DIV/0!', f: '1/0' };
XLSX.utils.book_append_sheet(errorWorkbook, errorSheet, 'Errors');
const errorBytes = Buffer.from(XLSX.write(errorWorkbook, { bookType: 'xlsx', type: 'array' }));

const files = [
  ['bid-requirements.docx', bidDocx],
  ['format-case-complex.docx', formatDocx],
  ['merge-workbook-a.xlsx', workbookA],
  ['merge-workbook-b.xlsx', workbookB],
  ['typed-values.xlsx', typedBytes],
  ['error-cell.xlsx', errorBytes],
];
await mkdir(output, { recursive: false });
for (const [name, bytes] of files) {
  await writeFile(resolve(output, name), bytes, { flag: 'wx', mode: 0o600 });
  console.log(`${name}\t${bytes.length}\t${sha256(bytes)}`);
}
