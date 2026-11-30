# Word 第四隔离副本：编号 webextension 部件名拒绝

日期：2026-11-29（Asia/Shanghai）。**首次确认失败，未记为通过。** 本轮使用新的原始源副本，Word 原生另存为后开启正常开发任务窗格；仅执行一次预览、一次确认，没有预热、额外全文检查或自动重试。

- 输入为 `word-first-confirm-source-r4.docx`，原生另存为 `word-first-confirm-normalized-r4.docx`；确认前复制磁盘基线为 `word-before-first-confirm.docx`。
- 第一次预览为全文 12 段，第一次确认拒绝“文件内容或选中范围变了，请重新预览后再操作。”。完整可访问性观察归档为 [first-confirm-observed.txt](first-confirm-observed.txt)。
- 实际诊断仍为 `phase=runner-pre-execute`，位于调用 `host.apply` 之前。文档身份及 12 段的 text／style／list／table 均相等；revision 首差为 xml，可写证明 5→6、只读 context 4→3，第 0 段由只读 context 变为可写 xml。
- 本轮明确记录 `expectedRejectionReason=package-name-webextension-numbered`，确认可写侧为 `null`。这把 r3 的 `package-parts` 细分到编号 webextension 部件名不在当时严格允许清单的分支。诊断使用固定类别，没有输出实际路径、编号或任意 XML；不能据此猜测未记录的具体编号。
- 既有 context proof 摘要与 r2／r3 同形：14 部件，document 子元素 1、body 子元素 3、首段三个 `r`，含一项 `Other`。该形态摘要不替代关系闭包、内容类型、锚点或可写保护核验。
- 本轮没有第二次预览／确认，没有执行恢复，也没有保存拒绝后的文档。拒绝后磁盘归档为 `word-after-first-confirm-rejected.docx`。

独立只读 SHA-256 核对如下。原生打开的 normalized 文件被普通 `Get-FileHash` 报占用，改用只读、允许共享访问的 `FileStream` 核对；未操作 UI 或保存文件。

| 文件                                     |   字节 | SHA-256                                                            |
| ---------------------------------------- | -----: | ------------------------------------------------------------------ |
| `word-first-confirm-source-r4.docx`      |  4,205 | `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2` |
| `word-first-confirm-normalized-r4.docx`  | 20,632 | `e07bc5879a3663f8c333817d9c56c63d4b318e8c36aa78f9fffdbd9d404c3c89` |
| `word-before-first-confirm.docx`         | 20,632 | `e07bc5879a3663f8c333817d9c56c63d4b318e8c36aa78f9fffdbd9d404c3c89` |
| `word-after-first-confirm-rejected.docx` | 20,632 | `e07bc5879a3663f8c333817d9c56c63d4b318e8c36aa78f9fffdbd9d404c3c89` |
| `first-confirm-observed.txt`             |  1,051 | `166e70dd3b831ca375804f174971e8cb040a60fbe471bcf907dc691681b7a4d1` |

结论：本轮确证首次严格检查因编号 webextension 部件名被拒绝，随后读取中首段被接受为可写证明，形成 revision 分类迁移。尚无本轮修复后首次确认成功证据。下一步须以最小真实兼容修复保持部件／关系闭包保护，再用全新隔离副本执行独立首次预览→首次确认；不能以忽略 revision、预热或自动重试替代。

相同磁盘哈希只证明归档磁盘包相同，不能单独证明活文档内存零写；写前拒绝阶段另由实际诊断及 runner 调用顺序支持。本轮不关闭 FORMAT-01／03，不替代复杂内容或冲突恢复矩阵，也没有构建／打包。
