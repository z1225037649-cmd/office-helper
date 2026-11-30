# 最终静态回归与证据归档

执行时间：2026-11-29 17:06:14 +08:00 至 2026-11-29 17:06:43 +08:00。结论：**未全部通过（格式检查失败，其余检查结果见下表）**。

本轮仅在此新证据目录写入检查脚本、日志和归档材料。全量测试、类型检查及限定范围检查均基于当时已冻结源码；没有进行格式化写入、源码修复、UI/服务操作、构建、打包或旧证据及登记表改写。

| 检查 | 实际结果 |
| --- | --- |
| 完整单元回归 | 46/46 个测试文件、1578/1578 项测试通过；失败 0、跳过 0、待办 0 |
| 类型检查 | 退出码 0 |
| 33 文件 Prettier 检查 | 退出码 1；4 个文件存在代码风格问题 |
| 33 文件 git diff --check | 退出码 0；日志中的 LF/CRLF 提示另行保留 |
| 实际文件空白检查（含未跟踪文件） | 尾随空格/制表符和额外空白 EOF 共 0 个违规 |
| 源码前后保护 | 177 个文件；变化 0 个 |
| dist 与历史 ZIP 前后保护 | 27 个文件；变化 0 个 |
| 归档时再次核对 | 源码偏差 0 个，dist/包偏差 0 个 |

格式问题文件：`src/core/contracts.ts`、`src/features/check-records/feature.ts`、`src/ui/App.tsx`、`vite.config.ts`。按源码冻结约束，仅记录，没有修复；因此不得将本轮总体静态结论记为全部通过。其他未纳入这 33 文件的全仓库格式状态没有在本轮作出结论。

检查范围较上一轮 18 文件扩大，包含 Office heading 三文件、dev 诊断三文件、records 两文件、来源歧义拒绝的 validate/UI/index 测试三文件、App/Vite 及相关支撑文件。机器可核验分组见 [范围覆盖](scope-coverage.json)。源码和保护产物散列覆盖范围详见环境与前后清单。

本结论只覆盖当前源码静态回归。原生 Office/WPS、导出文件窗口抽查、发布构建及发布包不能由此推定通过；原生验收由对应独立证据决定。历史证据保持原状，不以本轮结果覆盖。

## 证据入口

- [机器摘要](summary.json)、[执行环境](environment.json)、[建立来源](run-origin.json)
- [命令与时间记录](commands.json)、[精确命令参数](command-invocations.json)
- [全量测试日志](npm-test.log)、[完整 Vitest JSON](vitest.json)、[类型检查日志](typecheck.log)
- [格式检查日志](scoped-prettier.log)、[格式问题文件](format-findings.json)、[diff 检查日志](scoped-diff-check.log)
- [实际文件空白检查](scoped-whitespace-check.json)、[33 文件明细](scoped-files.json)
- [源码前散列](source-hashes-before.json)、[源码后散列](source-hashes-after.json)、[源码前状态](source-git-status-before.txt)、[源码后状态](source-git-status-after.txt)
- [dist/包前散列](dist-and-package-hashes-before.json)、[dist/包后散列](dist-and-package-hashes-after.json)、[保护比较](preservation-check.json)
- [最终完整性结果](final-integrity-check.json)、[归档 SHA-256 清单](archive-sha256.json)
- [回归脚本](verify.ps1)、[归档复核脚本](finalize.ps1)

归档清单包含本目录所有普通文件，只有该清单自身除外。封存时已逐文件回读校验，并复核全部本地链接。后续复验必须另建新目录；本目录脚本仅作原始证据留存，复跑会改写证据。
