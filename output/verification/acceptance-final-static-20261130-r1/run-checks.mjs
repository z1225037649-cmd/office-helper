import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { execFileSync, spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const root = process.cwd();
const output = path.dirname(fileURLToPath(import.meta.url));
const relativeOutput = path.relative(root, output).replaceAll('\\', '/');
const startedAt = new Date().toISOString();
const original = JSON.parse(fs.readFileSync(path.join(root, 'output/verification/acceptance-format-fix-20261129-r1/format-files.json'), 'utf8'));
const additions = ['src/core/document-style-diagnostic.ts', 'tests/unit/document-style-diagnostic.test.ts'];
const formatFiles = [...new Set([...original.files, ...additions])].sort();
if (original.count !== 87 || original.files.length !== 87 || formatFiles.length !== 89) throw new Error('Unexpected format scope');
const hashScopes = ['src', 'scripts', 'tests', 'vite.config.ts', 'package.json', 'package-lock.json', 'tsconfig.json', 'tsconfig.node.json'];
const sha256 = bytes => crypto.createHash('sha256').update(bytes).digest('hex');
const saveJson = (name, value) => fs.writeFileSync(path.join(output, name), JSON.stringify(value, null, 2) + '\n');
function captureSource() {
  const names = execFileSync('git', ['-c', 'core.quotepath=false', 'ls-files', '-z', '--cached', '--others', '--exclude-standard', '--', ...hashScopes], {cwd: root, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe']}).split('\0').filter(Boolean);
  const files = [...new Set(names)].sort().filter(name => fs.existsSync(path.join(root, name))).map(name => {
    const bytes = fs.readFileSync(path.join(root, name));
    return {path: name, bytes: bytes.length, sha256: sha256(bytes)};
  });
  return {capturedAt: new Date().toISOString(), scopes: hashScopes, fileCount: files.length, aggregateSha256: sha256(Buffer.from(files.map(file => `${file.path}\0${file.bytes}\0${file.sha256}\n`).join(''))), files};
}
function differences(before, after) {
  const left = new Map(before.files.map(file => [file.path, file]));
  const right = new Map(after.files.map(file => [file.path, file]));
  return [...new Set([...left.keys(), ...right.keys()])].filter(name => left.get(name)?.sha256 !== right.get(name)?.sha256).map(name => ({path: name, before: left.get(name) ?? null, after: right.get(name) ?? null}));
}
async function run(definition) {
  const start = new Date().toISOString();
  const stdout = fs.openSync(path.join(output, `${definition.id}.stdout.log`), 'wx');
  const stderr = fs.openSync(path.join(output, `${definition.id}.stderr.log`), 'wx');
  return await new Promise(resolve => {
    const child = spawn(definition.executable, definition.args, {cwd: root, env: {...process.env, NO_COLOR: '1'}, windowsHide: true, stdio: ['ignore', stdout, stderr]});
    let error;
    child.on('error', value => {error = String(value);});
    child.on('close', (code, signal) => {
      fs.closeSync(stdout);
      fs.closeSync(stderr);
      const result = {...definition, cwd: root, startedAt: start, finishedAt: new Date().toISOString(), exitCode: code, signal, ...(error ? {error} : {}), stdout: `${definition.id}.stdout.log`, stderr: `${definition.id}.stderr.log`};
      saveJson(`${definition.id}.command.json`, result);
      console.log(`${definition.id}: exit ${code}`);
      resolve(result);
    });
  });
}
const before = captureSource();
saveJson('validation-source-before.json', before);
saveJson('format-files.json', {count: formatFiles.length, originalCount: original.count, copiedFrom: 'acceptance-format-fix-20261129-r1/format-files.json', added: additions, files: formatFiles});
const npmCli = path.join(path.dirname(process.execPath), 'node_modules/npm/bin/npm-cli.js');
const definitions = [
  {id: 'typecheck', display: 'npm run typecheck', executable: process.execPath, args: [npmCli, 'run', 'typecheck']},
  {id: 'test', display: `npm test -- --reporter=default --reporter=json --outputFile=${relativeOutput}/vitest.json`, executable: process.execPath, args: [npmCli, 'test', '--', '--reporter=default', '--reporter=json', `--outputFile=${relativeOutput}/vitest.json`]},
  {id: 'prettier', display: 'Prettier --check original 87 files plus 2 new diagnostic files', executable: process.execPath, args: [path.join(root, 'node_modules/prettier/bin/prettier.cjs'), '--check', ...formatFiles]},
  {id: 'diff-check', display: 'git diff --check', executable: 'git', args: ['diff', '--check']},
  {id: 'isolated-production-build', display: `vite build --outDir ${relativeOutput}/production-build`, executable: process.execPath, args: [path.join(root, 'node_modules/vite/bin/vite.js'), 'build', '--outDir', `${relativeOutput}/production-build`]},
];
const settled = await Promise.allSettled(definitions.map(run));
const commands = settled.map((result, index) => result.status === 'fulfilled' ? result.value : {id: definitions[index].id, exitCode: null, error: String(result.reason)});
saveJson('commands.json', commands);
const after = captureSource();
saveJson('validation-source-after.json', after);
const changes = differences(before, after);
const vitestPath = path.join(output, 'vitest.json');
const report = fs.existsSync(vitestPath) ? JSON.parse(fs.readFileSync(vitestPath, 'utf8')) : null;
const tests = report ? {success: report.success, files: report.testResults.length, passedFiles: report.testResults.filter(file => file.status === 'passed').length, totalTests: report.numTotalTests, passedTests: report.numPassedTests, failedTests: report.numFailedTests, pendingTests: report.numPendingTests} : null;
const productionFiles = [];
function visit(directory) {
  if (!fs.existsSync(directory)) return;
  for (const entry of fs.readdirSync(directory, {withFileTypes: true})) {
    const target = path.join(directory, entry.name);
    if (entry.isDirectory()) visit(target);
    else if (entry.name.endsWith('.js')) productionFiles.push(target);
  }
}
visit(path.join(output, 'production-build'));
const markers = ['[DEV heading-selection', '[DEV heading-undo', 'runner-pre-execute', 'adapter-before-apply', 'before-undo-assert'];
const markerHits = productionFiles.flatMap(name => {
  const text = fs.readFileSync(name, 'utf8');
  return markers.filter(marker => text.includes(marker)).map(marker => ({path: path.relative(output, name).replaceAll('\\', '/'), marker}));
});
const productionDiagnosticCheck = {javascriptFiles: productionFiles.length, markers, hits: markerHits, passed: productionFiles.length > 0 && markerHits.length === 0, limitation: 'Marker absence verifies development-only message/callsite removal; not a native Word execution or full portable release check.'};
saveJson('production-diagnostic-check.json', productionDiagnosticCheck);
const summary = {schemaVersion: 1, root, output, startedAt, finishedAt: new Date().toISOString(), timeZoneForDisplay: 'Asia/Shanghai', purpose: 'Fresh full static validation of current source after first-confirm diagnosis and evidence-backed fixes; isolated Vite production build. Native acceptance is recorded separately. No portable package or release build.', formatFileCount: formatFiles.length, validationSourceFileCount: before.fileCount, validationBeforeAggregateSha256: before.aggregateSha256, validationAfterAggregateSha256: after.aggregateSha256, validationSourceUnchanged: changes.length === 0, validationChanges: changes, commands: commands.map(({id, display, exitCode, error}) => ({id, display, exitCode, ...(error ? {error} : {})})), tests, productionDiagnosticCheck, overallPassed: commands.every(command => command.exitCode === 0) && tests?.success === true && changes.length === 0 && productionDiagnosticCheck.passed};
saveJson('summary.json', summary);
const localTime = value => new Date(value).toLocaleString('zh-CN', {timeZone: 'Asia/Shanghai', hour12: false});
fs.writeFileSync(path.join(output, 'README.zh-CN.md'), [
  '# 当前源码的完整静态复核', '',
  `执行时间：${localTime(startedAt)} — ${localTime(summary.finishedAt)}（Asia/Shanghai）。`, '',
  `结果：**${summary.overallPassed ? '本轮静态及隔离生产构建检查全部通过' : '本轮检查未全部通过'}**。原生 Word 各轮结果另见对应证据目录；完整阶段状态以验收登记为准。`, '',
  '| 检查 | 结果 | 日志 |', '|---|---|---|',
  ...commands.map(command => `| ${command.id} | exit ${command.exitCode} | [stdout](${command.id}.stdout.log) / [stderr](${command.id}.stderr.log) |`), '',
  tests ? `完整测试：${tests.passedFiles}/${tests.files} 文件，${tests.passedTests}/${tests.totalTests} 测试通过；失败 ${tests.failedTests}，pending ${tests.pendingTests}。` : '未取得完整测试 JSON。', '',
  `Prettier 使用原有 87 文件清单并加入 2 个新诊断文件，共 ${formatFiles.length} 文件。未缩小检查范围，也未在本轮执行格式写入。`, '',
  `${before.fileCount} 个源文件、测试、脚本、配置及依赖文件前后哈希${changes.length ? '存在变化' : '全部一致'}；聚合 SHA-256：${before.aggregateSha256}。`, '',
  `生产构建位于本目录 production-build/，没有覆盖 dist 或旧 0.2.3 候选包；${productionFiles.length} 个 JS 文件中，DEV 诊断输出与调用阶段标记 ${markerHits.length} 处匹配。见 [生产诊断检查](production-diagnostic-check.json)。该隔离 Vite 构建没有执行 build-wps-entries 或完整便携生命周期，不是新候选交付。`, '',
  '静态检查不包含原生点击；各项修复和 DEV 诊断的准确范围以当前源码及对应原生记录为准。', '',
  '旧轮首次确认失败记录完整保留；本轮静态通过不能覆盖失败或代替新的独立首次确认。', '',
  '机器结果：[summary.json](summary.json)；完整测试：[vitest.json](vitest.json)；精确命令：[commands.json](commands.json)。', '',
].join('\n'));
console.log(JSON.stringify(summary, null, 2));
