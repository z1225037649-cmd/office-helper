# 当前源码的完整静态复核

执行时间：2026/11/30 01:34:03 — 2026/11/30 01:34:25（Asia/Shanghai）。

结果：**本轮静态及隔离生产构建检查全部通过**。原生 Word 各轮结果另见对应证据目录；完整阶段状态以验收登记为准。

| 检查 | 结果 | 日志 |
|---|---|---|
| typecheck | exit 0 | [stdout](typecheck.stdout.log) / [stderr](typecheck.stderr.log) |
| test | exit 0 | [stdout](test.stdout.log) / [stderr](test.stderr.log) |
| prettier | exit 0 | [stdout](prettier.stdout.log) / [stderr](prettier.stderr.log) |
| diff-check | exit 0 | [stdout](diff-check.stdout.log) / [stderr](diff-check.stderr.log) |
| isolated-production-build | exit 0 | [stdout](isolated-production-build.stdout.log) / [stderr](isolated-production-build.stderr.log) |

完整测试：47/47 文件，1954/1954 测试通过；失败 0，pending 0。

这里的“完整测试”按当前 `vitest.config.ts` 的三个 include 范围执行：`tests/unit/**/*.test.ts`、`tests/unit/**/*.test.mjs`、`src/**/*.test.ts`。本轮没有运行 `tests/portable` 下单独的 Node 与 PowerShell 套件。独立读取 `vitest.json` 的 1954 条 assertion，计数和顶层汇总、stdout 完全一致，全部为 passed。

Prettier 使用原有 87 文件清单并加入 2 个新诊断文件，共 89 文件。未缩小检查范围，也未在本轮执行格式写入。

149 个源文件、测试、脚本、配置及依赖文件前后哈希全部一致；聚合 SHA-256：17cc3c792474934546fbc71419e9dea9d13df3459d210d16623e8f5871355c56。

哈希范围以 `validation-source-before.json` 中列明的 149 文件为准。独立复算前后两份清单，并再次读取当前文件，三个聚合值均相同，逐文件变化数为 0。本轮只执行一次 harness，未再次运行，也未修改任何源码或测试。

五份单项 command JSON 与 `commands.json` 逐项一致。typecheck、test、prettier、production build 的 stderr 均为空；`git diff --check` 的 stderr 保留了 65 行 LF 将被 Git 转为 CRLF 的提示，exit 0，没有 whitespace error。该 Git 检查不覆盖未跟踪文件；89 文件 Prettier 清单另外包含本轮新增源码和测试。

生产构建位于本目录 production-build/，没有覆盖 dist 或旧 0.2.3 候选包；9 个 JS 文件中，DEV 诊断输出与调用阶段标记 0 处匹配。见 [生产诊断检查](production-diagnostic-check.json)。该隔离 Vite 构建没有执行 build-wps-entries 或完整便携生命周期，不是新候选交付。

独立遍历生产目录的 9 个 JS，原有五个诊断标记及较宽的 `[DEV` 字面量均为 0 命中。9 文件包括 6 份 Vite 生成的 bundle，以及从 public 复制的 3 份 WPS 入口；不能将后者记为本轮重新生成的 WPS 交付。标记缺席只证明所列诊断文本和阶段标记已从这些文件移除，不证明所有开发代码均已消除。

静态检查不包含原生点击；各项修复和 DEV 诊断的准确范围以当前源码及对应原生记录为准。

旧轮首次确认失败记录完整保留；本轮静态通过不能覆盖失败或代替新的独立首次确认。

机器结果：[summary.json](summary.json)；完整测试：[vitest.json](vitest.json)；精确命令：[commands.json](commands.json)。

独立交叉核对结果：[audit-results.json](audit-results.json)，`passed: true`。原始 stdout、stderr 和 command JSON 均完整保留。
