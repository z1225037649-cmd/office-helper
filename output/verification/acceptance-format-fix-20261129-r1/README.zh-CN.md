# 17 文件限定格式修复与完整静态回归

执行时间：2026/11/29 22:30:08 — 2026/11/29 22:30:31（Asia/Shanghai）。

本轮结果：**静态回归全部通过**。旧失败目录 acceptance-static-resume-20261129 原样保留，本次为独立新轮。

严格只格式化已授权17文件，修前原始字节保存在 before/；候选输出保存在 formatted-candidate/。12/17 文件归一化EOL后字节相同；16/16 源文件严格TypeScript AST相同（比较前明确归一化CRLF/CR为LF，忽略位置和编译器缓存，不忽略语法/字面量）；package.json结构严格深等 1/1。详见 [等价预检](equivalence-preflight.json) 与 [实际修改范围](repair-changes.json)。未接受逻辑或语义变化。

| 检查 | 结果 | 日志 |
|---|---|---|
| format-write | exit 0 | [stdout](format-write.stdout.log) / [stderr](format-write.stderr.log) |
| typecheck | exit 0 | [stdout](typecheck.stdout.log) / [stderr](typecheck.stderr.log) |
| test | exit 0 | [stdout](test.stdout.log) / [stderr](test.stderr.log) |
| prettier | exit 0 | [stdout](prettier.stdout.log) / [stderr](prettier.stderr.log) |
| diff-check | exit 0 | [stdout](diff-check.stdout.log) / [stderr](diff-check.stderr.log) |

测试：46/46 文件、1644/1644 测试通过；失败 0，pending 0。

Prettier复核使用上一轮相同87文件清单，没有缩小检查范围。

新基线：147 个源码/脚本/测试/配置与依赖文件在完整检查前后逐项SHA-256完全一致；聚合SHA-256 f11a91b0180cc48873b77a5951b787d25035868d4b9b6062df19a139ebfc4dc2。详见 [验证前](validation-source-before.json) / [验证后](validation-source-after.json)。

本轮未build、未打包、未操作UI，未修改文档及授权17文件外的源码。静态通过不代表Word/WPS/Excel尚未关闭的原生流程通过，也不改变旧候选包内容。

精确命令/退出码见 [commands.json](commands.json)，机器结论见 [summary.json](summary.json)，原始测试结果见 [vitest.json](vitest.json)。
