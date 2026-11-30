# Word 第九隔离副本：首次确认中的 UI 附件存在性诊断

**首次确认仍失败，未记为通过。** 本轮使用新的原始源副本，经 Word 原生另存为后开启正常开发任务窗格，只执行一次预览、一次确认；没有预热、第二次预览、重试确认或 revision 绕过。源码冻结于 2026-11-30 01:02:37.131（Asia/Shanghai），见 [validation-source.json](validation-source.json)。该时间记录点击前的源码身份；实际观察记录时间为 2026-11-30 01:08:07.997（Asia/Shanghai），见 [first-confirm-observation.json](first-confirm-observation.json)。

- 输入为 [word-first-confirm-source-r9.docx](word-first-confirm-source-r9.docx)，原生另存为 [word-first-confirm-normalized-r9.docx](word-first-confirm-normalized-r9.docx)；确认前磁盘基线为 [word-before-first-confirm.docx](word-before-first-confirm.docx)。预览识别 12 段，其中 Heading 1／2／3 各 1，已有标题 1，列表／表格跳过 2。
- 结果为 `blocked-stale-before-apply`。实际诊断 `phase=runner-pre-execute`，位于调用 `host.apply` 之前；文档身份相等，12→12 段，text／style／list／table 均相等。revision 首差为 xml，fingerprint 首差区域为 `support`。
- 可写 XML proof 6→6，其中 5 对相等、1 对变化；3 对只读 context 全部相等。首差为第 0 个 XML proof，其 origin 相等，支持部件数量为 12→9。首个不同部件 `/_rels/.rels` 两侧均存在，根元素同为相同命名空间的 `Relationships`、属性数均为 0、直接子元素数 2→1。
- 新诊断在全部 9 对 proof 中检查 UI 附件投影：仅 1 对出现完整三部件存在→不存在的变化；预期侧共有 2 种状态，其中首个完整三部件状态只覆盖 1/9，实际侧 9/9 均为三部件不存在。完整状态中根关系有 1 条 officeDocument、1 条任务窗格关系及 0 条其他关系，任务窗格到扩展的精确关系为 1。
- 该完整状态的 properties 为 0，AutoShow 属性不存在，其他属性为 0，引用商店类别为 `registry-developer`，引用 ID 与仓库开发 manifest ID 相同。去除诊断中指定的三部件及精确根关系后，9 对 proof 的其余支持内容均相等，无不可读、单侧或剩余变化。
- 上述 UI 附件字段来自 `canonical-filtered` 证明的诊断投影。它把 R8 的部件数量差异进一步定位到这一组 UI 附件，但不能单独证明原始 XML wrapper 没有未知属性／内容、整组关系图严格隔离，或所有原始属性均满足安全边界。不能仅凭投影放行；后续修复仍需原始 DOM 的完整图、所有权和空业务载荷校验。
- 本轮只加入诊断，strict／revision／writer 与 R8 相同，未包含后续整组 UI 图归一化修复。拒绝后磁盘归档为 [word-after-first-confirm-rejected.docx](word-after-first-confirm-rejected.docx)；没有执行第二次预览／确认、应用或恢复。

以下 SHA-256 仅独立读取已归档原始字节：

| 文件                                     | 字节   | SHA-256                                                            |
| ---------------------------------------- | -----: | ------------------------------------------------------------------ |
| `word-first-confirm-source-r9.docx`      |  4,205 | `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2` |
| `word-first-confirm-normalized-r9.docx`  | 20,640 | `1af650c26eec41a0fd44286015fead5311ec15c1ce672e973a94ceab317dc9a9` |
| `word-before-first-confirm.docx`         | 20,640 | `1af650c26eec41a0fd44286015fead5311ec15c1ce672e973a94ceab317dc9a9` |
| `word-after-first-confirm-rejected.docx` | 20,640 | `1af650c26eec41a0fd44286015fead5311ec15c1ce672e973a94ceab317dc9a9` |
| `first-confirm-observation.json`         |  3,968 | `1b9f8bdb5de4efc0e85a9607f4d52fbc739e23590c29aca428deab65e6b26a9e` |
| `validation-source.json`                 |  1,278 | `1e260b2341bda1083e93fb214b37663e644a395b263a992d7d22ceb3aae164e1` |

基线与拒绝后磁盘包的相同哈希只证明这些归档磁盘字节相同，不能单独证明活文档内存零写；写前拒绝阶段由实际诊断及 runner 调用顺序支持。本轮不关闭 FORMAT-01／03，不替代复杂内容或冲突恢复矩阵，也没有构建／打包。完成严格修复后仍需全新隔离副本的首次预览→首次确认，并单独验收保存、恢复和重新打开。
