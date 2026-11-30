# 四文件限定格式修复与验收

结论：**仅换行格式修复通过，源码已冻结**。只对指定四个文件运行一次 Prettier 写入；未运行全量测试、构建、打包、服务或 UI 操作。

实际变化全部为 CRLF → LF，共删除 1092 个仅位于 LF 前的 CR 字节。逐文件二进制对比证明，除此以外每个字节均保持一致，包括注释、字符串和 JSX 内容。换行归一化后，TypeScript 5.9.3 的四文件严格 AST 均相同，解析诊断均为零。

| 检查 | 结果 |
| --- | --- |
| 限定四文件 Prettier 写入 | 退出码 0 |
| 限定四文件 Prettier 检查 | 退出码 0 |
| 类型检查 | 退出码 0 |
| 限定四文件 git diff --check | 退出码 0 |
| 实际尾随/额外 EOF 空白 | 0 |
| 二进制仅 CRLF→LF 证明 | 4/4 通过；288、220、559、25 个 CR 分别被删除 |
| 换行归一化后的 TypeScript 严格 AST | 4/4 相同，解析诊断 0 |
| 其他源码保护 | 177 个文件核对，四文件之外变化 0 个 |
| 原失败归档保护 | 26 个文件逐文件 SHA/字节核对，变化 0 个 |

初次直接比较原始 AST 时，App.tsx 中 JSX 文本保留原始 CRLF，因而产生物理换行差异。该初始失败及摘要保留。后续二进制证明和显式归一化换行后的严格 AST 比较解释并消除了这项检查假阴性，没有据此改写任何源码。Git 默认的换行过滤会隐藏 CRLF 差异；另行归档了关闭自动换行转换后的实际 diff 和逐行字节差异映射。

## 冻结后 SHA-256

| 文件 | SHA-256 |
| --- | --- |
| `src/core/contracts.ts` | `0694b82ea0b90b7d7c99dd4b3fb4f75c5994f7606e8c995b1142058d870912cb` |
| `src/features/check-records/feature.ts` | `9529c8aa01a4515804574fdb440694606d2f1d291095b3eeed89e45f78421fc6` |
| `src/ui/App.tsx` | `169821428aacc307e91b026f301f1dd63731b842e75f94b4f936cb15a4f8a47e` |
| `vite.config.ts` | `69d9e76b90b46df9d1c7682d501577b2c0ee8b42702b6f869580bfeb28730d5a` |

## 证据

- [最终摘要](summary.json)、[初始摘要](initial-summary.json)、[授权范围](authorization-and-scope.json)、[四文件范围](scoped-files.json)
- [原命令记录](commands.json)、[补充只读验证命令](supplemental-commands.json)
- [修改前散列和备份路径](before-hashes.json)、[修改后散列和快照路径](after-hashes.json)、[初次实际 diff 列表](actual-diff-files.json)
- [Prettier 写入日志](prettier-write.log)、[Prettier 检查](prettier-check.log)、[类型检查](typecheck.log)、[diff 检查](diff-check.log)、[实际空白](actual-whitespace.json)
- [精确二进制仅换行证明](line-ending-only-proof.json)、[换行归一化严格 AST 比较](typescript-ast-eol-normalized-equivalence.json)、[原始 AST 比较](typescript-ast-equivalence.json)
- [源码保护](scope-preservation.json)、[最终源码散列](final-source-hashes.json)、[旧失败归档前散列](prior-failure-hashes-before.json)、[旧失败归档后散列](prior-failure-hashes-after.json)
- [contracts 字节 diff](src__core__contracts.ts.byte-diff.json)、[records 字节 diff](src__features__check-records__feature.ts.byte-diff.json)、[App 字节 diff](src__ui__App.tsx.byte-diff.json)、[Vite 字节 diff](vite.config.ts.byte-diff.json)
- [contracts 实际 diff](src__core__contracts.ts.raw.diff)、[records 实际 diff](src__features__check-records__feature.ts.raw.diff)、[App 实际 diff](src__ui__App.tsx.raw.diff)、[Vite 实际 diff](vite.config.ts.raw.diff)
- [归档完整性](archive-integrity.json)、[归档 SHA-256 清单](archive-sha256.json)

上一轮 170614 失败归档保持原结论和原文件不变。本次不以四文件格式修复推定完整静态回归或原生验收已通过；全量复验等根代理另行通知。后续复验另建新目录，本目录封存后不得复跑写入脚本。
