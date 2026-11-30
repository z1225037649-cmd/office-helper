# 本轮最终静态回归证据

执行时间：2026-11-29 16:07:23–16:07:49（Asia/Shanghai）。结论：**静态回归全部通过**。

本轮先于 16:05:11 仅用 Prettier 格式化指定的 8 个文件，命令退出码为 0。格式化前后散列与原调用信息见 [格式化来源记录](formatting-provenance.json)；归档时重查 8 个格式化后散列均一致。该记录由同一会话已完成的调用结果恢复，未为补证重跑写入命令。

| 检查 | 结果 |
| --- | --- |
| 完整单元回归 | 45/45 测试文件、1485/1485 测试通过；失败、跳过、待办均为 0 |
| 类型检查 | `npm run typecheck`，退出码 0 |
| 18 文件 Prettier 检查 | 退出码 0 |
| 18 文件 `git diff --check` | 退出码 0；仅有 Git 的 LF/CRLF 提示 |
| 18 文件尾随空白检查（含未跟踪文件） | 0 个违规 |
| 回归前后源码保护 | 175 个文件散列一致 |
| dist / 历史 ZIP 保护 | 27 个文件散列一致 |
| 旧失败证据及登记表保护 | 15:31 旧失败归档、登记表、只读剩余项地图均逐文件复核未变 |

Office PI 三文件 `heading-ooxml.ts`、`heading-ooxml.test.ts`、`document-styles.test.ts` 均包含于本轮 18 文件检查范围，见 [PI 范围确认](office-pi-scope.json) 与 [完整范围](scoped-files.json)。重点测试通过数：Office heading OOXML 118、Office 文档样式 25、WPS 文档样式 18、WPS 打印预览 41、WPS 任务 165、runner 20。

这是当前源码的静态回归结论。原生 Office/WPS 验收、发布构建与发布包验证仍按各自原生和发布证据判断。本归档执行未操作 UI、服务、构建、打包或登记表；仅写入本新证据目录。历史 15:31 归档的格式失败结论仍保留在 [历史失败证据](../final-static-20261129-153150-8a25baba/summary.json)。

## 证据入口

- [机器摘要](summary.json)、[执行环境](environment.json)、[原始命令记录](commands.json)、[精确命令参数](command-invocations.json)
- [完整测试日志](npm-test.log)、[Vitest 原始 JSON](vitest.json)、[类型检查日志](typecheck.log)
- [Prettier 日志](scoped-prettier.log)、[diff 日志](scoped-diff-check.log)、[含未跟踪文件的尾随空白结果](scoped-whitespace-check.json)
- [源码前散列](source-hashes-before.json)、[源码后散列](source-hashes-after.json)、[dist/包前散列](dist-and-package-hashes-before.json)、[dist/包后散列](dist-and-package-hashes-after.json)、[保护对比](preservation-check.json)
- [旧证据及登记表前散列](preserved-prior-evidence-before.json)、[旧证据及登记表后散列](preserved-prior-evidence-after.json)、[最终完整性复核](final-integrity-check.json)
- [只读回归脚本](verify.ps1)、[归档复核脚本](finalize.ps1)、[归档文件 SHA-256 清单](archive-sha256.json)

归档散列清单包含本目录所有普通文件（除该清单自身），生成后已逐文件回读验证。复跑脚本会重新写入对应证据，因此已封存目录应只读使用；后续复验应建立新目录。
