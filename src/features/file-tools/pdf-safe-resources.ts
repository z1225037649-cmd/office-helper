import {
  PDFArray,
  PDFBool,
  PDFContentStream,
  PDFDict,
  PDFHexString,
  PDFName,
  PDFNull,
  PDFNumber,
  PDFObject,
  PDFPage,
  PDFRawStream,
  PDFRef,
  PDFString,
  decodePDFRawStream,
} from 'pdf-lib';

const MAX_STREAM = 16 * 1024 * 1024;
const MAX_BYTES = 64 * 1024 * 1024;
const MAX_DEPTH = 24;
const MAX_NODES = 50_000;
const MAX_TOKENS = 1_000_000;
const FALLBACK = '请开启“压缩文件体积 / 转成图片版 PDF”后再打码。';

function unsupported(detail: string): never {
  throw new Error('这份 PDF 的矢量资源无法安全保留（' + detail + '）。' + FALLBACK);
}

type Operand =
  | { kind: 'name'; value: string }
  | { kind: 'number' }
  | { kind: 'string' }
  | { kind: 'array'; values: Operand[] }
  | { kind: 'dict' }
  | { kind: 'literal' };
type Category = 'XObject' | 'Font' | 'ExtGState' | 'ColorSpace' | 'Properties';
type Usage = Record<Category, Set<string>>;
const categories: Category[] = ['XObject', 'Font', 'ExtGState', 'ColorSpace', 'Properties'];
const deviceSpaces = new Set(['DeviceGray', 'DeviceRGB', 'DeviceCMYK']);
const whitespace = (byte: number) => [0, 9, 10, 12, 13, 32].includes(byte);
const delimiter = (byte: number) => [40, 41, 60, 62, 91, 93, 123, 125, 47, 37].includes(byte);
const hex = (byte: number) =>
  byte >= 48 && byte <= 57
    ? byte - 48
    : byte >= 65 && byte <= 70
      ? byte - 55
      : byte >= 97 && byte <= 102
        ? byte - 87
        : -1;

/** A bounded content lexer, deliberately separate from pdf-lib's object parser. */
class ContentLexer {
  private offset = 0;
  private tokens = 0;
  constructor(private readonly bytes: Uint8Array) {}

  private skip() {
    while (this.offset < this.bytes.length) {
      if (whitespace(this.bytes[this.offset]!)) this.offset++;
      else if (this.bytes[this.offset] === 37) {
        while (this.offset < this.bytes.length && ![10, 13].includes(this.bytes[this.offset]!))
          this.offset++;
      } else break;
    }
  }

  private word() {
    const start = this.offset;
    while (
      this.offset < this.bytes.length &&
      !whitespace(this.bytes[this.offset]!) &&
      !delimiter(this.bytes[this.offset]!)
    )
      this.offset++;
    if (start === this.offset) unsupported('内容流分隔符损坏');
    if (this.offset - start > 1024) unsupported('内容流标记过长');
    let value = '';
    for (let i = start; i < this.offset; i++) value += String.fromCharCode(this.bytes[i]!);
    return value;
  }

  private name(): Operand {
    this.offset++;
    let value = '';
    while (
      this.offset < this.bytes.length &&
      !whitespace(this.bytes[this.offset]!) &&
      !delimiter(this.bytes[this.offset]!)
    ) {
      let byte = this.bytes[this.offset++]!;
      if (byte === 35) {
        const hi = hex(this.bytes[this.offset++] ?? -1);
        const lo = hex(this.bytes[this.offset++] ?? -1);
        if (hi < 0 || lo < 0) unsupported('资源名称转义损坏');
        byte = hi * 16 + lo;
      }
      value += String.fromCharCode(byte);
      if (value.length > 1024) unsupported('资源名称过长');
    }
    return { kind: 'name', value };
  }

  private string(): Operand {
    this.offset++;
    let nesting = 1;
    while (this.offset < this.bytes.length) {
      const byte = this.bytes[this.offset++]!;
      if (byte === 92) {
        if (this.offset >= this.bytes.length) break;
        const escaped = this.bytes[this.offset++]!;
        if (escaped === 13 && this.bytes[this.offset] === 10) this.offset++;
      } else if (byte === 40) {
        if (++nesting > MAX_DEPTH) unsupported('字符串嵌套过深');
      } else if (byte === 41 && --nesting === 0) return { kind: 'string' };
    }
    return unsupported('字符串未闭合');
  }

  private value(depth: number): Operand | string {
    if (depth > MAX_DEPTH || ++this.tokens > MAX_TOKENS) unsupported('内容流过于复杂');
    this.skip();
    const byte = this.bytes[this.offset];
    if (byte === undefined) unsupported('内容流意外结束');
    if (byte === 47) return this.name();
    if (byte === 40) return this.string();
    if (byte === 60 && this.bytes[this.offset + 1] !== 60) {
      this.offset++;
      while (this.offset < this.bytes.length && this.bytes[this.offset] !== 62) {
        const digit = this.bytes[this.offset++]!;
        if (!whitespace(digit) && hex(digit) < 0) unsupported('十六进制字符串损坏');
      }
      if (this.bytes[this.offset++] !== 62) unsupported('十六进制字符串未闭合');
      return { kind: 'string' };
    }
    if (byte === 91) {
      this.offset++;
      const values: Operand[] = [];
      this.skip();
      while (this.bytes[this.offset] !== 93) {
        const item = this.value(depth + 1);
        if (typeof item === 'string') unsupported('数组中含操作符或间接引用');
        values.push(item);
        if (values.length > MAX_NODES) unsupported('内容数组过长');
        this.skip();
      }
      this.offset++;
      return { kind: 'array', values };
    }
    if (byte === 60 && this.bytes[this.offset + 1] === 60) {
      this.offset += 2;
      this.skip();
      while (!(this.bytes[this.offset] === 62 && this.bytes[this.offset + 1] === 62)) {
        const key = this.value(depth + 1);
        if (typeof key === 'string' || key.kind !== 'name') unsupported('内容字典键无效');
        const item = this.value(depth + 1);
        if (typeof item === 'string') unsupported('内容字典含间接引用或操作符');
        if (
          key.value === 'OC' ||
          (key.value === 'Type' &&
            item.kind === 'name' &&
            ['OCG', 'OCMD', 'Page', 'Pages', 'Catalog'].includes(item.value))
        )
          unsupported('内容字典包含图层或页面引用');
        this.skip();
      }
      this.offset += 2;
      return { kind: 'dict' };
    }
    const word = this.word();
    if (/^[+-]?(?:\d+\.?\d*|\.\d+)$/u.test(word)) {
      if (!Number.isFinite(Number(word))) unsupported('内容数字无效');
      return { kind: 'number' };
    }
    if (word === 'true' || word === 'false' || word === 'null') return { kind: 'literal' };
    if (depth) unsupported('内容集合中出现未知标记');
    return word;
  }

  scan(): Usage {
    const used = Object.fromEntries(
      categories.map((category) => [category, new Set<string>()]),
    ) as Usage;
    let operands: Operand[] = [];
    const fixedNumbers: Record<string, number> = {
      cm: 6,
      w: 1,
      J: 1,
      j: 1,
      M: 1,
      i: 1,
      m: 2,
      l: 2,
      c: 6,
      v: 4,
      y: 4,
      re: 4,
      Tc: 1,
      Tw: 1,
      Tz: 1,
      TL: 1,
      Tr: 1,
      Ts: 1,
      Td: 2,
      TD: 2,
      Tm: 6,
      G: 1,
      g: 1,
      RG: 3,
      rg: 3,
      K: 4,
      k: 4,
    };
    const noOperands = new Set([
      'q',
      'Q',
      'h',
      'S',
      's',
      'f',
      'F',
      'f*',
      'B',
      'B*',
      'b',
      'b*',
      'n',
      'W',
      'W*',
      'BT',
      'ET',
      'T*',
      'EMC',
      'BX',
      'EX',
    ]);
    const check = (ok: boolean) => {
      if (!ok) unsupported('操作符参数无效');
    };
    const nameAt = (index: number) => {
      const item = operands[index];
      if (item?.kind !== 'name') unsupported('资源操作符缺少名称');
      return item.value;
    };
    while (true) {
      this.skip();
      if (this.offset >= this.bytes.length) break;
      const token = this.value(0);
      if (typeof token !== 'string') {
        operands.push(token);
        if (operands.length > 1024) unsupported('操作符参数过多');
        continue;
      }
      if (token === 'BI' || token === 'ID' || token === 'EI') unsupported('内联图片');
      if (token === 'd0' || token === 'd1') unsupported('Type3 字体');
      if (token === 'sh') unsupported('渐变着色资源');
      if (Object.hasOwn(fixedNumbers, token)) {
        check(
          operands.length === fixedNumbers[token] &&
            operands.every((item) => item.kind === 'number'),
        );
      } else if (noOperands.has(token)) check(operands.length === 0);
      else if (['Do', 'gs', 'CS', 'cs'].includes(token)) {
        check(operands.length === 1);
        const name = nameAt(0);
        if (name === 'Pattern' && (token === 'CS' || token === 'cs')) unsupported('图案颜色空间');
        const category = token === 'Do' ? 'XObject' : token === 'gs' ? 'ExtGState' : 'ColorSpace';
        if (category !== 'ColorSpace' || !deviceSpaces.has(name)) used[category].add(name);
      } else if (token === 'Tf') {
        check(operands.length === 2 && operands[1]?.kind === 'number');
        used.Font.add(nameAt(0));
      } else if (['SC', 'sc', 'SCN', 'scn'].includes(token)) {
        if (operands.some((item) => item.kind === 'name')) unsupported('图案填充');
        check(
          operands.length > 0 &&
            operands.length <= 32 &&
            operands.every((item) => item.kind === 'number'),
        );
      } else if (token === 'd') {
        const dash = operands[0];
        check(
          operands.length === 2 &&
            dash?.kind === 'array' &&
            dash.values.every((item) => item.kind === 'number') &&
            operands[1]?.kind === 'number',
        );
      } else if (token === 'ri' || token === 'MP' || token === 'BMC') {
        check(operands.length === 1);
        if (nameAt(0) === 'OC' && token !== 'ri') unsupported('可选内容图层');
      } else if (token === 'BDC' || token === 'DP') {
        check(operands.length === 2);
        if (nameAt(0) === 'OC') unsupported('可选内容图层');
        const property = operands[1];
        if (property?.kind === 'name') used.Properties.add(property.value);
        else check(property?.kind === 'dict');
      } else if (token === 'Tj' || token === "'") {
        check(operands.length === 1 && operands[0]?.kind === 'string');
      } else if (token === '"') {
        check(
          operands.length === 3 &&
            operands[0]?.kind === 'number' &&
            operands[1]?.kind === 'number' &&
            operands[2]?.kind === 'string',
        );
      } else if (token === 'TJ') {
        const text = operands[0];
        check(
          operands.length === 1 &&
            text?.kind === 'array' &&
            text.values.every((item) => item.kind === 'number' || item.kind === 'string'),
        );
      } else unsupported('未知内容操作符 ' + token.slice(0, 30));
      operands = [];
    }
    if (operands.length) unsupported('内容流缺少操作符');
    return used;
  }
}

type Rule = (value: PDFObject, depth: number) => PDFObject;

class ResourceSanitizer {
  private readonly context;
  private readonly active = new Set<PDFObject>();
  private bytes = 0;
  private nodes = 0;
  constructor(page: PDFPage) {
    this.context = page.doc.context;
  }

  private resolve(value: PDFObject | undefined): PDFObject {
    const seen = new Set<PDFObject>();
    while (value instanceof PDFRef) {
      if (seen.has(value) || seen.size >= MAX_DEPTH) unsupported('循环间接引用');
      seen.add(value);
      value = this.context.lookup(value);
    }
    if (!value) unsupported('缺失资源引用');
    return value;
  }

  private guard<T>(value: PDFObject, depth: number, build: (resolved: PDFObject) => T): T {
    const resolved = this.resolve(value);
    if (depth > MAX_DEPTH || ++this.nodes > MAX_NODES) unsupported('资源嵌套过深或过多');
    if (this.active.has(resolved)) unsupported('循环资源引用');
    this.active.add(resolved);
    try {
      return build(resolved);
    } finally {
      this.active.delete(resolved);
    }
  }

  private dict(value: PDFObject, depth: number, build: (source: PDFDict, target: PDFDict) => void) {
    return this.guard(value, depth, (resolved) => {
      if (!(resolved instanceof PDFDict)) unsupported('资源字典类型无效');
      const type = resolved.get(PDFName.of('Type'));
      if (type) {
        const name = this.name(type, depth + 1).decodeText();
        if (['Page', 'Pages', 'Catalog', 'OCG', 'OCMD'].includes(name))
          unsupported('资源引用页面、目录或图层');
      }
      const target = PDFDict.withContext(this.context);
      build(resolved, target);
      return target;
    });
  }

  private fields(source: PDFDict, target: PDFDict, depth: number, rules: Record<string, Rule>) {
    // Unknown/private references are never copied, including metadata and page links.
    for (const [key, rule] of Object.entries(rules)) {
      const value = source.get(PDFName.of(key));
      if (value) target.set(PDFName.of(key), rule(value, depth + 1));
    }
  }

  private number = (value: PDFObject, _depth: number): PDFNumber => {
    const resolved = this.resolve(value);
    if (!(resolved instanceof PDFNumber) || !Number.isFinite(resolved.asNumber()))
      unsupported('资源数字无效');
    return PDFNumber.of(resolved.asNumber());
  };
  private name = (value: PDFObject, _depth: number): PDFName => {
    const resolved = this.resolve(value);
    if (!(resolved instanceof PDFName) || resolved.asString().length > 1024)
      unsupported('资源名称无效');
    return resolved;
  };
  private boolean = (value: PDFObject, _depth: number): PDFBool => {
    const resolved = this.resolve(value);
    if (!(resolved instanceof PDFBool)) unsupported('资源布尔值无效');
    return resolved;
  };
  private string = (value: PDFObject, _depth: number): PDFString | PDFHexString => {
    const resolved = this.resolve(value);
    if (
      !(resolved instanceof PDFString || resolved instanceof PDFHexString) ||
      resolved.asString().length > MAX_STREAM
    )
      unsupported('资源字符串无效');
    return resolved.clone();
  };

  private array(value: PDFObject, depth: number, rule: Rule, length?: number): PDFArray {
    return this.guard(value, depth, (resolved) => {
      if (
        !(resolved instanceof PDFArray) ||
        resolved.size() > MAX_NODES ||
        (length !== undefined && resolved.size() !== length)
      )
        unsupported('资源数组无效');
      const target = PDFArray.withContext(this.context);
      for (const item of resolved.asArray()) target.push(rule(item, depth + 1));
      return target;
    });
  }
  private numbers = (value: PDFObject, depth: number) => this.array(value, depth, this.number);
  private numericTree = (value: PDFObject, depth: number): PDFObject =>
    this.resolve(value) instanceof PDFArray
      ? this.array(value, depth, this.numericTree)
      : this.number(value, depth);
  private numberOrName = (value: PDFObject, depth: number) =>
    this.resolve(value) instanceof PDFNumber ? this.number(value, depth) : this.name(value, depth);

  private assertType(source: PDFDict, key: string, allowed: readonly string[], required = false) {
    const value = source.get(PDFName.of(key));
    if (!value) {
      if (required) unsupported('资源缺少 ' + key);
      return;
    }
    if (!allowed.includes(this.name(value, 0).decodeText())) unsupported('不支持的 ' + key);
  }

  private account(length: number) {
    this.bytes += length;
    if (length > MAX_STREAM || this.bytes > MAX_BYTES) unsupported('资源解压体积过大');
  }

  private compressed(bytes: Uint8Array, dictionary: PDFDict) {
    const stream = this.context.flateStream(bytes);
    for (const [key, value] of dictionary.entries()) {
      if (!['/Filter', '/Length', '/DecodeParms'].includes(key.asString()))
        stream.dict.set(key, value);
    }
    return this.context.register(stream);
  }

  private decodeParameters = (value: PDFObject, depth: number): PDFObject => {
    if (this.resolve(value) === PDFNull) return PDFNull;
    if (this.resolve(value) instanceof PDFArray)
      return this.array(value, depth, this.decodeParameters);
    return this.dict(value, depth, (source, target) => {
      const numbers = [
        'Predictor',
        'Colors',
        'BitsPerComponent',
        'Columns',
        'EarlyChange',
        'ColorTransform',
        'K',
        'Rows',
        'DamagedRowsBeforeError',
      ];
      const booleans = ['EndOfLine', 'EncodedByteAlign', 'EndOfBlock', 'BlackIs1'];
      this.fields(
        source,
        target,
        depth,
        Object.fromEntries([
          ...numbers.map((key) => [key, this.number]),
          ...booleans.map((key) => [key, this.boolean]),
        ]),
      );
    });
  };

  private encodingFields(source: PDFDict, target: PDFDict, depth: number, image: boolean) {
    const filter = source.get(PDFName.of('Filter'));
    if (filter) {
      const allowed = [
        'FlateDecode',
        'LZWDecode',
        'ASCII85Decode',
        'ASCIIHexDecode',
        'RunLengthDecode',
      ];
      if (image) allowed.push('DCTDecode', 'CCITTFaxDecode');
      const rule: Rule = (value, level) => {
        const name = this.name(value, level);
        if (!allowed.includes(name.decodeText())) unsupported('未知或不支持的资源过滤器');
        return name;
      };
      target.set(
        PDFName.of('Filter'),
        this.resolve(filter) instanceof PDFArray
          ? this.array(filter, depth + 1, rule)
          : rule(filter, depth + 1),
      );
    }
    const parameters = source.get(PDFName.of('DecodeParms'));
    if (parameters)
      target.set(PDFName.of('DecodeParms'), this.decodeParameters(parameters, depth + 1));
  }

  private decoded(stream: PDFRawStream | PDFContentStream, depth: number): Uint8Array {
    if (stream instanceof PDFContentStream) {
      if (stream.getUnencodedContentsSize() > MAX_STREAM) unsupported('内容流过大');
      const bytes = stream.getUnencodedContents();
      this.account(bytes.length);
      return bytes;
    }
    const dict = PDFDict.withContext(this.context);
    this.encodingFields(stream.dict, dict, depth, false);
    const parameters = dict.get(PDFName.of('DecodeParms'));
    const predictorCheck = (value: PDFObject) => {
      if (value instanceof PDFArray) {
        for (const item of value.asArray()) predictorCheck(item);
      } else if (value instanceof PDFDict) {
        const predictor = value.get(PDFName.of('Predictor'));
        if (predictor && this.number(predictor, 0).asNumber() !== 1)
          unsupported('非图片流使用预测编码');
      }
    };
    if (parameters) predictorCheck(parameters);
    try {
      // Avoid decode(), which eagerly expands the complete stream.
      const limit = Math.min(MAX_STREAM, MAX_BYTES - this.bytes);
      const bytes = decodePDFRawStream(PDFRawStream.of(dict, stream.contents)).getBytes(limit + 1);
      this.account(bytes.length);
      return new Uint8Array(bytes);
    } catch (cause) {
      if (cause instanceof Error && cause.message.includes(FALLBACK)) throw cause;
      return unsupported('资源流无法解码');
    }
  }

  private opaque = (value: PDFObject, depth: number): PDFRef =>
    this.guard(value, depth, (resolved) => {
      if (!(resolved instanceof PDFRawStream || resolved instanceof PDFContentStream))
        unsupported('资源流类型无效');
      const bytes = this.decoded(resolved, depth);
      const dict = PDFDict.withContext(this.context);
      this.fields(resolved.dict, dict, depth, {
        Length1: this.number,
        Length2: this.number,
        Length3: this.number,
        Subtype: this.name,
      });
      return this.compressed(bytes, dict);
    });

  contents(
    value: PDFObject | undefined,
    streams?: Set<PDFRawStream | PDFContentStream>,
  ): Uint8Array {
    if (!value) return new Uint8Array();
    const chunks: Uint8Array[] = [];
    const collect = (input: PDFObject, depth: number) =>
      this.guard(input, depth, (resolved) => {
        if (resolved instanceof PDFArray) {
          if (depth || resolved.size() > MAX_NODES) unsupported('嵌套页面内容数组');
          for (const item of resolved.asArray()) collect(item, depth + 1);
        } else if (resolved instanceof PDFRawStream || resolved instanceof PDFContentStream) {
          streams?.add(resolved);
          chunks.push(this.decoded(resolved, depth));
        } else unsupported('页面内容流类型无效');
      });
    collect(value, 0);
    const length = chunks.reduce((sum, chunk) => sum + chunk.length + 1, 0);
    if (length > MAX_STREAM) unsupported('合并后的页面内容过大');
    const result = new Uint8Array(length);
    let offset = 0;
    for (const chunk of chunks) {
      result.set(chunk, offset);
      offset += chunk.length;
      result[offset++] = 10;
    }
    return result;
  }

  /** Read drawing dependencies without cloning/registering anything in the PDF context. */
  drawingStreams(page: PDFPage): Set<PDFRawStream | PDFContentStream> {
    if (page.doc.context !== this.context) unsupported('共享分析包含不同文档');
    const streams = new Set<PDFRawStream | PDFContentStream>();
    const bytes = this.contents(page.node.Contents(), streams);
    this.drawingResources(bytes, page.node.Resources(), streams, 0);
    return streams;
  }

  private drawingResource(resources: PDFDict | undefined, category: Category, name: string) {
    const dictionary = this.resolve(resources?.get(PDFName.of(category)));
    if (!(dictionary instanceof PDFDict)) unsupported('资源分类字典无效');
    return this.resolve(dictionary.get(PDFName.of(name)));
  }

  private drawingFont(value: PDFObject, depth: number) {
    this.guard(value, depth, (font) => {
      if (!(font instanceof PDFDict)) unsupported('字体资源无效');
      // Type3 glyph programs may themselves paint forms/images. Fall back rather
      // than treating a shared font dictionary as a shared page drawing.
      this.assertType(
        font,
        'Subtype',
        ['Type0', 'Type1', 'MMType1', 'TrueType', 'CIDFontType0', 'CIDFontType2'],
        true,
      );
    });
  }

  private drawingColorSpace(value: PDFObject, resources: PDFDict | undefined, depth: number) {
    this.guard(value, depth, (space) => {
      if (space instanceof PDFName) {
        if (deviceSpaces.has(space.decodeText())) return;
        if (space.decodeText() === 'Pattern') unsupported('图案颜色空间');
        this.drawingColorSpace(
          this.drawingResource(resources, 'ColorSpace', space.decodeText()),
          resources,
          depth + 1,
        );
        return;
      }
      if (!(space instanceof PDFArray) || !space.size()) unsupported('颜色空间结构无效');
      const kind = this.name(space.get(0), depth + 1).decodeText();
      if (['CalGray', 'CalRGB', 'Lab'].includes(kind) && space.size() === 2) return;
      if (kind === 'Indexed' && space.size() === 4) {
        this.drawingColorSpace(space.get(1), resources, depth + 1);
        return;
      }
      if (kind === 'ICCBased' && space.size() === 2) {
        const profile = this.resolve(space.get(1));
        if (!(profile instanceof PDFRawStream)) unsupported('ICC 颜色配置无效');
        const alternate = profile.dict.get(PDFName.of('Alternate'));
        if (alternate) this.drawingColorSpace(alternate, resources, depth + 1);
        return;
      }
      unsupported('共享分析不支持的颜色空间');
    });
  }

  private drawingResources(
    bytes: Uint8Array,
    resources: PDFDict | undefined,
    streams: Set<PDFRawStream | PDFContentStream>,
    depth: number,
  ) {
    const used = new ContentLexer(bytes).scan();
    for (const name of used.Font)
      this.drawingFont(this.drawingResource(resources, 'Font', name), depth + 1);
    for (const name of used.ExtGState) {
      this.guard(this.drawingResource(resources, 'ExtGState', name), depth + 1, (state) => {
        if (!(state instanceof PDFDict)) unsupported('图形状态资源无效');
        const mask = state.get(PDFName.of('SMask'));
        if (mask && this.name(mask, depth + 1).decodeText() !== 'None') unsupported('软遮罩组');
        const font = state.get(PDFName.of('Font'));
        if (font) {
          const pair = this.resolve(font);
          if (!(pair instanceof PDFArray) || pair.size() !== 2) unsupported('图形状态字体无效');
          this.drawingFont(pair.get(0), depth + 1);
        }
      });
    }
    for (const name of used.ColorSpace)
      this.drawingColorSpace(
        this.drawingResource(resources, 'ColorSpace', name),
        resources,
        depth + 1,
      );
    for (const name of used.XObject)
      this.drawingXObject(
        this.drawingResource(resources, 'XObject', name),
        resources,
        streams,
        depth + 1,
      );
  }

  private drawingXObject(
    value: PDFObject,
    resources: PDFDict | undefined,
    streams: Set<PDFRawStream | PDFContentStream>,
    depth: number,
  ) {
    this.guard(value, depth, (stream) => {
      if (!(stream instanceof PDFRawStream || stream instanceof PDFContentStream))
        unsupported('XObject 流类型无效');
      this.assertType(stream.dict, 'Subtype', ['Image', 'Form'], true);
      streams.add(stream);
      if (this.name(stream.dict.get(PDFName.of('Subtype'))!, depth).decodeText() === 'Image') {
        if (!(stream instanceof PDFRawStream)) unsupported('图片流类型无效');
        this.account(stream.contents.length);
        const colorSpace = stream.dict.get(PDFName.of('ColorSpace'));
        if (colorSpace) this.drawingColorSpace(colorSpace, resources, depth + 1);
        for (const key of ['Mask', 'SMask']) {
          const value = stream.dict.get(PDFName.of(key));
          if (!value) continue;
          const mask = this.resolve(value);
          if (key === 'Mask' && mask instanceof PDFArray) {
            if (mask.size() > MAX_NODES) unsupported('图片遮罩数组过长');
            for (const item of mask.asArray()) this.number(item, depth + 1);
          } else this.drawingXObject(mask, resources, streams, depth + 1);
        }
      } else {
        const own = stream.dict.get(PDFName.of('Resources'));
        const scope = own ? this.resolve(own) : resources;
        if (scope && !(scope instanceof PDFDict)) unsupported('Form 资源字典无效');
        this.drawingResources(this.decoded(stream, depth), scope, streams, depth + 1);
      }
    });
  }

  resources(bytes: Uint8Array, input: PDFDict | undefined, depth = 0): PDFDict {
    const used = new ContentLexer(bytes).scan();
    const target = PDFDict.withContext(this.context);
    for (const category of categories) {
      const names = used[category];
      const original = input?.get(PDFName.of(category));
      if (category === 'ColorSpace' && original) {
        const colors = this.resolve(original);
        if (!(colors instanceof PDFDict)) unsupported('颜色空间资源无效');
        for (const name of ['DefaultGray', 'DefaultRGB', 'DefaultCMYK'])
          if (colors.has(PDFName.of(name))) names.add(name);
      }
      if (!names.size) continue;
      if (!original) unsupported('找不到被使用的 ' + category + ' 资源');
      const source = this.resolve(original);
      if (!(source instanceof PDFDict)) unsupported('资源分类字典无效');
      const selected = PDFDict.withContext(this.context);
      for (const name of names) {
        const value = source.get(PDFName.of(name));
        if (!value) unsupported('缺少资源 ' + category + '/' + name.slice(0, 30));
        let safe: PDFObject;
        if (category === 'XObject') safe = this.xobject(value, input, depth + 1);
        else if (category === 'Font') safe = this.font(value, depth + 1);
        else if (category === 'ExtGState') safe = this.graphicsState(value, depth + 1);
        else if (category === 'ColorSpace') safe = this.colorSpace(value, input, depth + 1);
        else safe = this.properties(value, depth + 1);
        selected.set(PDFName.of(name), safe);
      }
      target.set(PDFName.of(category), selected);
    }
    return target;
  }

  private font = (value: PDFObject, depth: number): PDFDict =>
    this.dict(value, depth, (source, target) => {
      this.assertType(source, 'Type', ['Font']);
      this.assertType(
        source,
        'Subtype',
        ['Type0', 'Type1', 'MMType1', 'TrueType', 'CIDFontType0', 'CIDFontType2'],
        true,
      );
      target.set(PDFName.of('Type'), PDFName.of('Font'));
      this.fields(source, target, depth, {
        Subtype: this.name,
        BaseFont: this.name,
        Name: this.name,
        FirstChar: this.number,
        LastChar: this.number,
        Widths: this.numbers,
        FontDescriptor: this.fontDescriptor,
        Encoding: this.fontEncoding,
        ToUnicode: this.opaque,
        DescendantFonts: (item, level) => this.array(item, level, this.font, 1),
        CIDSystemInfo: this.cidSystemInfo,
        DW: this.number,
        W: this.numericTree,
        DW2: this.numbers,
        W2: this.numericTree,
        CIDToGIDMap: (item, level) =>
          this.resolve(item) instanceof PDFName ? this.name(item, level) : this.opaque(item, level),
      });
    });

  private fontEncoding = (value: PDFObject, depth: number): PDFObject => {
    if (this.resolve(value) instanceof PDFName) return this.name(value, depth);
    return this.dict(value, depth, (source, target) => {
      this.assertType(source, 'Type', ['Encoding']);
      this.fields(source, target, depth, {
        Type: this.name,
        BaseEncoding: this.name,
        Differences: (item, level) => this.array(item, level, this.numberOrName),
      });
    });
  };

  private cidSystemInfo = (value: PDFObject, depth: number) =>
    this.dict(value, depth, (source, target) => {
      this.fields(source, target, depth, {
        Registry: this.string,
        Ordering: this.string,
        Supplement: this.number,
      });
    });

  private fontDescriptor = (value: PDFObject, depth: number) =>
    this.dict(value, depth, (source, target) => {
      this.assertType(source, 'Type', ['FontDescriptor']);
      target.set(PDFName.of('Type'), PDFName.of('FontDescriptor'));
      const scalarNumbers = [
        'FontWeight',
        'Flags',
        'ItalicAngle',
        'Ascent',
        'Descent',
        'Leading',
        'CapHeight',
        'XHeight',
        'StemV',
        'StemH',
        'AvgWidth',
        'MaxWidth',
        'MissingWidth',
      ];
      this.fields(source, target, depth, {
        ...Object.fromEntries(scalarNumbers.map((key) => [key, this.number])),
        FontName: this.name,
        FontFamily: this.string,
        FontStretch: this.name,
        FontBBox: this.numbers,
        CharSet: this.string,
        FontFile: this.opaque,
        FontFile2: this.opaque,
        FontFile3: this.opaque,
        CIDSet: this.opaque,
      });
    });

  private colorSpace(value: PDFObject, resources: PDFDict | undefined, depth: number): PDFObject {
    return this.guard(value, depth, (resolved) => {
      if (resolved instanceof PDFName) {
        const name = resolved.decodeText();
        if (deviceSpaces.has(name)) return resolved;
        if (name === 'Pattern') unsupported('图案颜色空间');
        const source = resources?.get(PDFName.of('ColorSpace'));
        const dictionary = source && this.resolve(source);
        const replacement = dictionary instanceof PDFDict ? dictionary.get(resolved) : undefined;
        if (!replacement) unsupported('无法解析颜色空间');
        return this.colorSpace(replacement, resources, depth + 1);
      }
      if (!(resolved instanceof PDFArray) || !resolved.size()) unsupported('颜色空间结构无效');
      const kind = this.name(resolved.get(0), depth + 1).decodeText();
      const target = PDFArray.withContext(this.context);
      target.push(PDFName.of(kind));
      if (['CalGray', 'CalRGB', 'Lab'].includes(kind) && resolved.size() === 2) {
        target.push(
          this.dict(resolved.get(1), depth + 1, (source, dict) => {
            this.fields(source, dict, depth + 1, {
              WhitePoint: this.numbers,
              BlackPoint: this.numbers,
              Gamma: this.numericTree,
              Matrix: this.numbers,
              Range: this.numbers,
            });
          }),
        );
      } else if (kind === 'ICCBased' && resolved.size() === 2) {
        target.push(this.iccProfile(resolved.get(1), resources, depth + 1));
      } else if (kind === 'Indexed' && resolved.size() === 4) {
        target.push(this.colorSpace(resolved.get(1), resources, depth + 1));
        target.push(this.number(resolved.get(2), depth + 1));
        const lookup = this.resolve(resolved.get(3));
        target.push(
          lookup instanceof PDFString || lookup instanceof PDFHexString
            ? this.string(lookup, depth + 1)
            : this.opaque(lookup, depth + 1),
        );
      } else unsupported('特殊颜色空间或图案');
      return target;
    });
  }

  private iccProfile(value: PDFObject, resources: PDFDict | undefined, depth: number): PDFRef {
    return this.guard(value, depth, (resolved) => {
      if (!(resolved instanceof PDFRawStream)) unsupported('ICC 颜色配置无效');
      const bytes = this.decoded(resolved, depth);
      const dict = PDFDict.withContext(this.context);
      this.fields(resolved.dict, dict, depth, {
        N: this.number,
        Range: this.numbers,
        Alternate: (item, level) => this.colorSpace(item, resources, level),
      });
      return this.compressed(bytes, dict);
    });
  }

  private xobject(value: PDFObject, resources: PDFDict | undefined, depth: number): PDFRef {
    return this.guard(value, depth, (resolved) => {
      if (!(resolved instanceof PDFRawStream)) unsupported('XObject 流类型无效');
      const source = resolved.dict;
      this.assertType(source, 'Type', ['XObject']);
      this.assertType(source, 'Subtype', ['Image', 'Form'], true);
      const subtype = this.name(source.get(PDFName.of('Subtype'))!, depth).decodeText();
      const target = PDFDict.withContext(this.context);
      target.set(PDFName.of('Type'), PDFName.of('XObject'));
      target.set(PDFName.of('Subtype'), PDFName.of(subtype));
      if (subtype === 'Image') {
        this.account(resolved.contents.length);
        this.encodingFields(source, target, depth, true);
        this.fields(source, target, depth, {
          Width: this.number,
          Height: this.number,
          BitsPerComponent: this.number,
          ColorSpace: (item, level) => this.colorSpace(item, resources, level),
          Decode: this.numbers,
          Interpolate: this.boolean,
          ImageMask: this.boolean,
          Intent: this.name,
          Matte: this.numbers,
          SMask: (item, level) => this.xobject(item, resources, level),
          Mask: (item, level) =>
            this.resolve(item) instanceof PDFArray
              ? this.numbers(item, level)
              : this.xobject(item, resources, level),
        });
        return this.context.register(PDFRawStream.of(target, resolved.contents.slice()));
      }
      const ownResources = source.get(PDFName.of('Resources'));
      const scope = ownResources ? this.resolve(ownResources) : resources;
      if (scope && !(scope instanceof PDFDict)) unsupported('Form 资源字典无效');
      const bytes = this.decoded(resolved, depth);
      target.set(PDFName.of('Resources'), this.resources(bytes, scope, depth + 1));
      this.fields(source, target, depth, {
        BBox: (item, level) => this.array(item, level, this.number, 4),
        Matrix: (item, level) => this.array(item, level, this.number, 6),
        FormType: this.number,
        Group: (item, level) => this.transparencyGroup(item, scope, level),
      });
      if (!target.has(PDFName.of('BBox'))) unsupported('Form 缺少边界框');
      return this.compressed(bytes, target);
    });
  }

  private transparencyGroup(value: PDFObject, resources: PDFDict | undefined, depth: number) {
    return this.dict(value, depth, (source, target) => {
      this.assertType(source, 'Type', ['Group']);
      this.assertType(source, 'S', ['Transparency'], true);
      this.fields(source, target, depth, {
        Type: this.name,
        S: this.name,
        I: this.boolean,
        K: this.boolean,
        CS: (item, level) => this.colorSpace(item, resources, level),
      });
    });
  }

  private graphicsState = (value: PDFObject, depth: number) =>
    this.dict(value, depth, (source, target) => {
      this.assertType(source, 'Type', ['ExtGState']);
      const mask = source.get(PDFName.of('SMask'));
      if (
        mask &&
        (!(this.resolve(mask) instanceof PDFName) || this.name(mask, depth).decodeText() !== 'None')
      )
        unsupported('软遮罩组');
      if (source.has(PDFName.of('HT')) || source.has(PDFName.of('HTP'))) unsupported('半色调资源');
      for (const key of ['BG', 'BG2', 'UCR', 'UCR2', 'TR', 'TR2']) {
        const item = source.get(PDFName.of(key));
        if (
          item &&
          (!(this.resolve(item) instanceof PDFName) ||
            !['Default', 'Identity'].includes(this.name(item, depth).decodeText()))
        )
          unsupported('传递函数资源');
      }
      const scalarNumbers = ['LW', 'LC', 'LJ', 'ML', 'OPM', 'FL', 'SM', 'CA', 'ca'];
      const booleans = ['OP', 'op', 'SA', 'AIS', 'TK'];
      this.fields(source, target, depth, {
        ...Object.fromEntries(scalarNumbers.map((key) => [key, this.number])),
        ...Object.fromEntries(booleans.map((key) => [key, this.boolean])),
        Type: this.name,
        RI: this.name,
        SMask: this.name,
        UseBlackPtComp: this.name,
        BG: this.name,
        BG2: this.name,
        UCR: this.name,
        UCR2: this.name,
        TR: this.name,
        TR2: this.name,
        BM: (item, level) =>
          this.resolve(item) instanceof PDFArray
            ? this.array(item, level, this.name)
            : this.name(item, level),
        D: (item, level) => {
          const dash = this.resolve(item);
          if (!(dash instanceof PDFArray) || dash.size() !== 2) unsupported('虚线资源无效');
          const result = PDFArray.withContext(this.context);
          result.push(this.numbers(dash.get(0), level + 1));
          result.push(this.number(dash.get(1), level + 1));
          return result;
        },
        Font: (item, level) => {
          const font = this.resolve(item);
          if (!(font instanceof PDFArray) || font.size() !== 2) unsupported('图形状态字体无效');
          const result = PDFArray.withContext(this.context);
          result.push(this.font(font.get(0), level + 1));
          result.push(this.number(font.get(1), level + 1));
          return result;
        },
      });
    });

  private properties = (value: PDFObject, depth: number) =>
    this.dict(value, depth, (source, target) => {
      if (source.has(PDFName.of('OC'))) unsupported('可选内容属性');
      // Accessibility/structure/private fields are not drawing dependencies.
      this.fields(source, target, depth, { MCID: this.number });
    });
}

/**
 * Build an isolated drawing graph in the source context. The caller must replace
 * BOTH /Resources and /Contents on its temporary page leaf before embedding it.
 * Do not attach original stream dictionaries or original resource references.
 */
export function safeVectorResources(page: PDFPage): { resources: PDFDict; contents: PDFRawStream } {
  const sanitizer = new ResourceSanitizer(page);
  const bytes = sanitizer.contents(page.node.Contents());
  const resources = sanitizer.resources(bytes, page.node.Resources());
  return { resources, contents: page.doc.context.flateStream(bytes) };
}

/**
 * Find unredacted pages which could re-import a redacted page's source drawing.
 * Compare resolved stream identities, not fonts or resource dictionaries. Any
 * unsupported/ambiguous graph falls back to rasterizing every unredacted page.
 */
export function redactionSharedPages(
  pages: readonly PDFPage[],
  redactedPageNumbers: ReadonlySet<number>,
): Set<number> {
  const unredacted = new Set(
    pages.flatMap((_, index) => (redactedPageNumbers.has(index + 1) ? [] : [index + 1])),
  );
  if (!redactedPageNumbers.size || !unredacted.size) return new Set();
  try {
    const analyzer = new ResourceSanitizer(pages[0]!);
    const protectedStreams = new Set<PDFRawStream | PDFContentStream>();
    for (const number of redactedPageNumbers) {
      if (!Number.isInteger(number) || number < 1 || number > pages.length)
        unsupported('页码超出范围');
      for (const stream of analyzer.drawingStreams(pages[number - 1]!))
        protectedStreams.add(stream);
    }
    const shared = new Set<number>();
    for (const number of unredacted)
      for (const stream of analyzer.drawingStreams(pages[number - 1]!))
        if (protectedStreams.has(stream)) {
          shared.add(number);
          break;
        }
    return shared;
  } catch {
    return unredacted;
  }
}
