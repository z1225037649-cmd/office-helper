// Validate the ZIP directory before inflating only the requested entries.
interface ZipLimits {
  parts: number;
  partBytes: (name: string) => number;
  totalInflatedBytes: number;
}

class ZipError extends TypeError {}

function fail(message: string): never {
  throw new ZipError(message);
}

export function equalBytes(a: Uint8Array, b: Uint8Array): boolean {
  return a.length === b.length && a.every((byte, index) => byte === b[index]);
}

interface ZipEntry {
  size: number;
  crc: number;
  method: number;
  dataStart: number;
  dataEnd: number;
}

/** Validate central sizes before any inflation; reject ZIP64/aliases/duplicates. */
export function zipDirectory(bytes: Uint8Array, limits: ZipLimits): Map<string, ZipEntry> {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u16 = (at: number) => view.getUint16(at, true);
  const u32 = (at: number) => view.getUint32(at, true);
  let eocd = -1;
  for (let at = bytes.length - 22; at >= Math.max(0, bytes.length - 65557); at--) {
    if (u32(at) === 0x06054b50 && at + 22 + u16(at + 20) === bytes.length) {
      eocd = at;
      break;
    }
  }
  if (eocd < 0) return fail('不是受支持的完整ZIP容器。');
  const count = u16(eocd + 10);
  const size = u32(eocd + 12);
  const offset = u32(eocd + 16);
  if (
    u16(eocd + 4) ||
    u16(eocd + 6) ||
    u16(eocd + 8) !== count ||
    !count ||
    count > limits.parts ||
    offset + size !== eocd ||
    offset >= eocd
  )
    return fail('分卷、ZIP64、过多部件或异常ZIP目录暂不支持。');
  const names = new Map<string, ZipEntry>();
  const foldedNames = new Set<string>();
  const intervals: [number, number][] = [];
  const checkExtra = (start: number, end: number) => {
    for (let cursor = start; cursor < end;) {
      if (cursor + 4 > end) return fail('ZIP扩展字段损坏。');
      const id = u16(cursor);
      const length = u16(cursor + 2);
      cursor += 4 + length;
      if (cursor > end || id === 0x0001) return fail('ZIP64或异常扩展字段暂不支持。');
    }
  };
  let at = offset;
  let total = 0;
  for (let index = 0; index < count; index++) {
    if (at + 46 > eocd || u32(at) !== 0x02014b50) return fail('ZIP目录损坏。');
    const flags = u16(at + 8);
    const method = u16(at + 10);
    const crc = u32(at + 16);
    const compressed = u32(at + 20);
    const inflated = u32(at + 24);
    const nameLength = u16(at + 28);
    const extraLength = u16(at + 30);
    const commentLength = u16(at + 32);
    const local = u32(at + 42);
    const end = at + 46 + nameLength + extraLength + commentLength;
    if (end > eocd || !nameLength || flags & ~0x080e || ![0, 8].includes(method) || u16(at + 34))
      return fail('加密、未知压缩方式或异常ZIP条目暂不支持。');
    const nameBytes = bytes.slice(at + 46, at + 46 + nameLength);
    let name: string;
    try {
      name = new TextDecoder('utf-8', { fatal: true }).decode(nameBytes);
    } catch {
      return fail('部件名编码暂不支持。');
    }
    if (
      /[\\\u0000-\u001f:%]/u.test(name) ||
      name.startsWith('/') ||
      name
        .split('/')
        .some((part, i, all) => part === '.' || part === '..' || (!part && i !== all.length - 1)) ||
      foldedNames.has(name.toLocaleLowerCase('en-US')) ||
      name.normalize('NFC') !== name
    )
      return fail('重复、转义或不安全的部件名。');
    checkExtra(at + 46 + nameLength, at + 46 + nameLength + extraLength);
    const unixKind = (u32(at + 38) >>> 16) & 0xf000;
    if (unixKind && ![0x4000, 0x8000].includes(unixKind))
      return fail('符号链接或特殊ZIP条目暂不支持。');
    if (method === 0 && compressed !== inflated) return fail('未压缩ZIP条目大小不一致。');
    if (inflated > limits.partBytes(name)) return fail('单部件解压大小超过限制。');
    total += inflated;
    if (total > limits.totalInflatedBytes)
      return fail(`总解压大小超过${limits.totalInflatedBytes / (1024 * 1024)} MB限制。`);
    if (
      local + 30 > offset ||
      u32(local) !== 0x04034b50 ||
      u16(local + 6) !== flags ||
      u16(local + 8) !== method
    )
      return fail('ZIP本地头与目录不一致。');
    const localName = u16(local + 26);
    const localExtra = u16(local + 28);
    const dataStart = local + 30 + localName + localExtra;
    const dataEnd = dataStart + compressed;
    if (dataEnd > offset || !equalBytes(bytes.slice(local + 30, local + 30 + localName), nameBytes))
      return fail('ZIP本地路径或压缩范围不一致。');
    checkExtra(local + 30 + localName, dataStart);
    if (
      !(flags & 8) &&
      (u32(local + 14) !== crc || u32(local + 18) !== compressed || u32(local + 22) !== inflated)
    )
      return fail('ZIP本地大小或CRC与目录不一致。');
    intervals.push([local, dataEnd]);
    names.set(name, { size: inflated, crc, method, dataStart, dataEnd });
    foldedNames.add(name.toLocaleLowerCase('en-US'));
    at = end;
  }
  intervals.sort((a, b) => a[0] - b[0]);
  if (at !== eocd || intervals.some((range, i) => i > 0 && range[0] < intervals[i - 1]![1]))
    return fail('ZIP目录或压缩范围重叠。');
  return names;
}

const crcTable = Uint32Array.from({ length: 256 }, (_, byte) => {
  let crc = byte;
  for (let bit = 0; bit < 8; bit++) crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1;
  return crc >>> 0;
});

function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = crcTable[(crc ^ byte) & 255]! ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}

/**
 * Never let JSZip inflate attacker-declared sizes. Native streaming output is
 * counted before retention; compressed input chunks are capped at 512 bytes so
 * an individual transform cannot expand the entire archive before cancellation.
 * Missing raw-DEFLATE support is an explicit refusal, never an unbounded fallback.
 */
export async function inflateEntry(bytes: Uint8Array, entry: ZipEntry): Promise<Uint8Array> {
  let data: Uint8Array;
  if (entry.method === 0) data = bytes.slice(entry.dataStart, entry.dataEnd);
  else {
    let decompressor: DecompressionStream;
    try {
      decompressor = new DecompressionStream('deflate-raw');
    } catch {
      return fail('当前环境缺少有界raw-DEFLATE流解压能力，未生成副本。');
    }
    let cursor = entry.dataStart;
    const input = new ReadableStream<Uint8Array<ArrayBuffer>>({
      pull(controller) {
        if (cursor === entry.dataEnd) {
          controller.close();
          return;
        }
        const end = Math.min(cursor + 512, entry.dataEnd);
        controller.enqueue(bytes.slice(cursor, end));
        cursor = end;
      },
    });
    const reader = input.pipeThrough(decompressor).getReader();
    const chunks: Uint8Array[] = [];
    let size = 0;
    try {
      while (true) {
        const { done, value } = await reader.read();
        if (done) break;
        size += value.length;
        if (size > entry.size) return fail('ZIP部件实际解压大小超过声明或限制。');
        chunks.push(value);
      }
    } catch (error) {
      try {
        await reader.cancel();
      } catch {
        /* Stream may already be errored. */
      }
      if (error instanceof ZipError) throw error;
      return fail('ZIP部件流式解压失败。');
    } finally {
      reader.releaseLock();
    }
    data = new Uint8Array(size);
    let at = 0;
    for (const chunk of chunks) {
      data.set(chunk, at);
      at += chunk.length;
    }
  }
  if (data.length !== entry.size) return fail('ZIP部件实际解压大小不一致。');
  if (crc32(data) !== entry.crc) return fail('ZIP容器无法读取：部件CRC不一致。');
  return data;
}
