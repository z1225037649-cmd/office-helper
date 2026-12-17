const fs = require('node:fs');
const path = require('node:path');
const zlib = require('node:zlib');
const root = 'C:\\Users\\user\\.dsh\\sessions\\--C-Users-user-Desktop-mimo-office-helper--';
const out = path.join(__dirname, 'session-summary.json');
function limited(v, depth = 0) {
  if (typeof v === 'string') return v.length > 1600 ? v.slice(0, 1600) + ' [truncated]' : v;
  if (!v || typeof v !== 'object') return v;
  if (depth > 6) return '[nested]';
  if (Array.isArray(v)) return v.slice(-12).map(x => limited(x, depth + 1));
  return Object.fromEntries(Object.entries(v).filter(([k]) => !/^(stream|tools|headers|authorization|apiKey|token|system|delta|deltas)$/i.test(k)).map(([k, x]) => [k, limited(x, depth + 1)]));
}
function decodeFrames(buffer) {
  let offset = 0;
  const decoded = [];
  while (offset < buffer.length) {
    const start = offset;
    if (buffer.length - offset < 5) break;
    if (buffer.readUInt32LE(offset) !== 0xFD2FB528) throw new Error('invalid Zstandard magic at ' + offset);
    offset += 4;
    const descriptor = buffer.readUInt8(offset++);
    if (descriptor & 0x18) throw new Error('reserved frame-header bit');
    const contentFlag = descriptor >>> 6;
    const single = Boolean(descriptor & 0x20);
    const dictFlag = descriptor & 3;
    offset += (single ? 0 : 1) + (dictFlag === 3 ? 4 : dictFlag) + (contentFlag === 0 ? (single ? 1 : 0) : 1 << contentFlag);
    if (offset > buffer.length) break;
    let complete = false;
    while (offset + 3 <= buffer.length) {
      const block = buffer.readUIntLE(offset, 3);
      offset += 3;
      const type = (block >>> 1) & 3;
      if (type === 3) throw new Error('reserved block type');
      offset += type === 1 ? 1 : block >>> 3;
      if (offset > buffer.length) break;
      if (block & 1) { complete = true; break; }
    }
    if (!complete) break;
    if (descriptor & 4) offset += 4;
    if (offset > buffer.length) break;
    decoded.push(zlib.zstdDecompressSync(buffer.subarray(start, offset), {maxOutputLength:64*1024*1024}));
  }
  return Buffer.concat(decoded).toString('utf8');
}
const files = fs.readdirSync(root, {withFileTypes:true}).filter(d => d.isDirectory()).map(d => path.join(root, d.name, 'session.v4.jsonl.zstd')).filter(f => fs.existsSync(f)).map(f => ({f, s:fs.statSync(f)})).sort((a,b) => b.s.mtimeMs-a.s.mtimeMs);
const results = [];
for (const {f,s} of files.slice(0,7)) {
  try {
    if (s.size > 128*1024*1024) { results.push({path:f, error:'size limit'}); continue; }
    const rows = decodeFrames(fs.readFileSync(f)).trim().split('\n').map((l,i) => ({line:i+1, ...JSON.parse(l)}));
    const counts = {};
    for (const r of rows) counts[r.type || r.kind || 'header'] = (counts[r.type || r.kind || 'header']||0)+1;
    const selected = rows.filter(r => /error|turn\/end|step\/end|assistant\/attempt|title|request\/context/.test(r.type||r.kind||''));
    const user = rows.filter(r => (r.type||'') === 'user/message' && (r.data?.source?.kind === 'user' || !r.data?.source));
    results.push({path:f, modified:s.mtime.toISOString(), bytes:s.size, rows:rows.length, header:limited(rows[0]), counts, routes:rows.filter(r => r.type === 'request/context').map(r => limited(r)), headers:rows.filter(r => r.type === 'request/header').map(r => limited(r)), failedAttempts:rows.filter(r => r.type === 'assistant/attempt').map(r => ({line:r.line,time:r.time,data:limited(r.data),stream:limited(r.data?.stream)})), recentAssistant:rows.filter(r => r.type === 'assistant/message').slice(-5).map(r => ({line:r.line,time:r.time,message:limited(r.data?.message)})), recentUsers:user.slice(-3).map(r => limited(r)), recent:selected.slice(-15).map(r => limited(r)), lastRows:rows.slice(-3).map(r => limited(r))});
  } catch(e) {results.push({path:f,error:String(e)});}
}
fs.writeFileSync(out, JSON.stringify({runtime:{electron:process.versions.electron,node:process.versions.node},sessions:results},null,2));
console.log(out);
