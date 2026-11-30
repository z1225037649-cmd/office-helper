# Word 第七隔离副本：首次证明中的空 snapshot 形态

本轮观察时间为 2026-11-30 00:27（Asia/Shanghai）。**首次确认失败，未记为通过。** 本轮使用新的原始源副本，Word 原生另存为后开启正常开发任务窗格；仅执行一次预览、一次确认，没有预热、额外全文检查或自动重试。

- 输入为 [word-first-confirm-source-r7.docx](word-first-confirm-source-r7.docx)，原生另存为 [word-first-confirm-normalized-r7.docx](word-first-confirm-normalized-r7.docx)；确认前复制磁盘基线为 [word-before-first-confirm.docx](word-before-first-confirm.docx)。
- 第一次预览为全文 12 段，一级／二级／三级各 1 个，已有标题 1 个，列表及表格共跳过 2 段。第一次确认拒绝“文件内容或选中范围变了，请重新预览后再操作。”。完整可访问性观察归档为 [first-confirm-observed.txt](first-confirm-observed.txt)。
- 实际诊断为 `phase=runner-pre-execute`，位于调用 `host.apply` 之前。文档身份及 12 段的 text／style／list／table 均相等；revision 首差为 xml，可写证明 5→6、只读 context 4→3，第 0 段由只读 context 变为可写 xml。
- 本轮 `expectedRejectionReason=webextension-child-count`，确认可写侧为 `null`，与 [r6 的数量拒绝](../acceptance-first-confirm-20261130-r6/README.zh-CN.md)相同。新增形态摘要只解析该轮已经存在的 context canonical proof，没有额外读取宿主，也没有改变比较或拒绝规则。
- 固定类别摘要显示一个名称及命名空间匹配的 webextension 根，其直接元素恰为 `reference`、`alternateReferences`、`properties`、`bindings`、`snapshot`，各 1 个；`extLst` 与 `Other` 均为 0，没有截断。根上保留的属性数量为 1，非空文本和其他子节点均为 0。
- 唯一 `snapshot` 与 webextension 命名空间匹配；其 canonical proof 保留属性数为 0，子元素、非空文本和其他子节点均为 0。诊断明确标注 `attributeProof=canonical-filtered`，因此“保留属性 0”只描述过滤后的证明，**不能据此断言原始 snapshot 没有属性**，也不能据此推断原始属性名或值。
- 包摘要仍为 14 部件，document 子元素 1、body 子元素 3、首段三个 `r`，含一项 `Other`。形态摘要不替代关系闭包、内容类型、原始属性、锚点或可写保护核验。
- 本轮没有第二次预览／确认，没有执行恢复，也没有保存拒绝后的文档。拒绝后磁盘归档为 [word-after-first-confirm-rejected.docx](word-after-first-confirm-rejected.docx)。

独立只读 SHA-256 核对如下。所有文件均通过只读、允许共享访问的 `FileStream` 读取；未操作 UI 或保存文件。

| 文件                                     |   字节 | SHA-256                                                            |
| ---------------------------------------- | -----: | ------------------------------------------------------------------ |
| `word-first-confirm-source-r7.docx`      |  4,205 | `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2` |
| `word-first-confirm-normalized-r7.docx`  | 20,635 | `ffcfc6d395aecc8eb3f82ca1328351bebbddc7779ba2bd92d3152b4727ccb662` |
| `word-before-first-confirm.docx`         | 20,635 | `ffcfc6d395aecc8eb3f82ca1328351bebbddc7779ba2bd92d3152b4727ccb662` |
| `word-after-first-confirm-rejected.docx` | 20,635 | `ffcfc6d395aecc8eb3f82ca1328351bebbddc7779ba2bd92d3152b4727ccb662` |
| `first-confirm-observed.txt`             |  1,775 | `c67f4c9b86ae0ad625d929ba9630645ae0f5558179c539c55bcf6aab72b17f03` |

结论：本轮把额外直接子元素具体缩小到同命名空间、过滤后内容为空的 `snapshot` 形态；首次确认仍失败，尚无窄兼容修复后的首次成功证据。后续修复必须直接校验原始属性和内容、保持其余包图保护，再用全新隔离副本完成首次预览→首次确认。不能以忽略 revision、预热或自动重试替代。

相同磁盘哈希只证明归档磁盘包相同，不能单独证明活文档内存零写；写前拒绝阶段另由实际诊断及 runner 调用顺序支持。本轮不关闭 FORMAT-01／03，不替代复杂内容或冲突恢复矩阵，也没有构建／打包。
