# Word 第五隔离副本：编号兼容后仍被 webextension 结构守卫拒绝

本轮实际观察时间为 2026-11-30 00:04（Asia/Shanghai），沿用 `20261129-r5` 归档批次名。**首次确认失败，未记为通过。** 本轮使用新的原始源副本，Word 原生另存为后开启正常开发任务窗格；仅执行一次预览、一次确认，没有预热、额外全文检查或自动重试。

- 输入为 [word-first-confirm-source-r5.docx](word-first-confirm-source-r5.docx)，原生另存为 [word-first-confirm-normalized-r5.docx](word-first-confirm-normalized-r5.docx)；确认前复制磁盘基线为 [word-before-first-confirm.docx](word-before-first-confirm.docx)。
- 第一次预览为全文 12 段，第一次确认拒绝“文件内容或选中范围变了，请重新预览后再操作。”。完整可访问性观察归档为 [first-confirm-observed.txt](first-confirm-observed.txt)。
- 实际诊断为 `phase=runner-pre-execute`，位于调用 `host.apply` 之前。文档身份及 12 段的 text／style／list／table 均相等；revision 首差为 xml，可写证明 5→6、只读 context 4→3，第 0 段由只读 context 变为可写 xml。
- 本轮明确记录 `expectedRejectionReason=webextension`，确认可写侧为 `null`。相较 [r4 的编号部件名拒绝](../acceptance-first-confirm-20261129-r4/README.zh-CN.md)，本轮新编号兼容代码已生效并越过名称守卫，但预览阶段仍有 webextension 结构不受支持。当前只有固定的结构类别，尚不能据此确定是哪个内部属性、子元素或关系条件。
- 既有 context proof 摘要仍为 14 部件，document 子元素 1、body 子元素 3、首段三个 `r`，含一项 `Other`。该形态摘要不替代关系闭包、内容类型、锚点或可写保护核验。
- 本轮没有第二次预览／确认，没有执行恢复，也没有保存拒绝后的文档。拒绝后磁盘归档为 [word-after-first-confirm-rejected.docx](word-after-first-confirm-rejected.docx)。

独立只读 SHA-256 核对如下。所有文件均通过只读、允许共享访问的 `FileStream` 读取；未操作 UI 或保存文件。

| 文件                                     |   字节 | SHA-256                                                            |
| ---------------------------------------- | -----: | ------------------------------------------------------------------ |
| `word-first-confirm-source-r5.docx`      |  4,205 | `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2` |
| `word-first-confirm-normalized-r5.docx`  | 20,633 | `fd871a628aa03647f70ff39dd092237bbe3e9dc55695163bea9fa7807212fed3` |
| `word-before-first-confirm.docx`         | 20,633 | `fd871a628aa03647f70ff39dd092237bbe3e9dc55695163bea9fa7807212fed3` |
| `word-after-first-confirm-rejected.docx` | 20,633 | `fd871a628aa03647f70ff39dd092237bbe3e9dc55695163bea9fa7807212fed3` |
| `first-confirm-observed.txt`             |  1,029 | `a4c3c7fc0da56f10f0633bb025b7a5fe16014a41e2337b14225a4781faa11b77` |

只读检查确认前 DOCX ZIP 的 19 个条目，没有 `webextension`／`taskpanes` 条目。这个保存包不包含本轮瞬时 OOXML 中诊断出的同名部件，不能用它直接还原或推断实际拒绝的扩展结构。下一步继续保持现有拒绝语义，细分 webextension 守卫的固定诊断类别，再根据新的原生首次循环证据做最小真实兼容修复。

结论：本轮证实编号部件名问题已向前推进，但首次确认仍因预览与确认的可写／只读分类迁移而失败；尚无本轮修复后首次确认成功证据。必须继续使用全新隔离副本验证首次预览→首次确认，不能以忽略 revision、预热或自动重试替代。

相同磁盘哈希只证明归档磁盘包相同，不能单独证明活文档内存零写；写前拒绝阶段另由实际诊断及 runner 调用顺序支持。本轮不关闭 FORMAT-01／03，不替代复杂内容或冲突恢复矩阵，也没有构建／打包。
