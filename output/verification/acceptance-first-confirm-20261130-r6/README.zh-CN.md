# Word 第六隔离副本：webextension 额外直接子元素仍被拒绝

本轮观察时间为 2026-11-30 00:15（Asia/Shanghai）。**首次确认失败，未记为通过。** 本轮使用新的原始源副本，Word 原生另存为后开启正常开发任务窗格；仅执行一次预览、一次确认，没有预热、额外全文检查或自动重试。

- 输入为 [word-first-confirm-source-r6.docx](word-first-confirm-source-r6.docx)，原生另存为 [word-first-confirm-normalized-r6.docx](word-first-confirm-normalized-r6.docx)；确认前复制磁盘基线为 [word-before-first-confirm.docx](word-before-first-confirm.docx)。
- 第一次预览为全文 12 段，第一次确认拒绝“文件内容或选中范围变了，请重新预览后再操作。”。完整可访问性观察归档为 [first-confirm-observed.txt](first-confirm-observed.txt)。
- 实际诊断为 `phase=runner-pre-execute`，位于调用 `host.apply` 之前。文档身份及 12 段的 text／style／list／table 均相等；revision 首差为 xml，可写证明 5→6、只读 context 4→3，第 0 段由只读 context 变为可写 xml。
- 本轮明确记录 `expectedRejectionReason=webextension-child-count`，确认可写侧为 `null`，把 [r5 的 webextension 结构类别](../acceptance-first-confirm-20261129-r5/README.zh-CN.md)进一步缩小到直接子元素数量。按本轮守卫的诊断顺序，`reference`、`alternateReferences`、`bindings`、`properties` 四个已知必需容器均恰好一个，但直接子元素总数不等于四，因此还存在其他直接子元素。当前诊断没有给出额外元素的身份、名称、命名空间或内容，不能据此猜测具体兼容规则。
- 既有 context proof 摘要仍为 14 部件，document 子元素 1、body 子元素 3、首段三个 `r`，含一项 `Other`。该形态摘要不替代关系闭包、内容类型、锚点或可写保护核验。
- 本轮没有第二次预览／确认，没有执行恢复，也没有保存拒绝后的文档。拒绝后磁盘归档为 [word-after-first-confirm-rejected.docx](word-after-first-confirm-rejected.docx)。

独立只读 SHA-256 核对如下。所有文件均通过只读、允许共享访问的 `FileStream` 读取；未操作 UI 或保存文件。

| 文件                                     |   字节 | SHA-256                                                            |
| ---------------------------------------- | -----: | ------------------------------------------------------------------ |
| `word-first-confirm-source-r6.docx`      |  4,205 | `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2` |
| `word-first-confirm-normalized-r6.docx`  | 20,630 | `8f8df9739abeb0c0f312c401f84be113ef949d16af7001099bff92fd4908068e` |
| `word-before-first-confirm.docx`         | 20,630 | `8f8df9739abeb0c0f312c401f84be113ef949d16af7001099bff92fd4908068e` |
| `word-after-first-confirm-rejected.docx` | 20,630 | `8f8df9739abeb0c0f312c401f84be113ef949d16af7001099bff92fd4908068e` |
| `first-confirm-observed.txt`             |  1,041 | `d0dd4163f98c0965ea5c9e66684df74f11f22f466cd28a5d51cc162d78a2fed0` |

结论：本轮保持原有拒绝语义，并把首次预览不支持的结构缩小到 webextension 的额外直接子元素；首次确认仍失败。下一步从已有 context proof 提取固定类别的直接子元素形态，不增加宿主读取，再以新的隔离副本执行首次预览→首次确认，根据实际结构做最小真实兼容修复。不能以忽略 revision、预热或自动重试替代。

相同磁盘哈希只证明归档磁盘包相同，不能单独证明活文档内存零写；写前拒绝阶段另由实际诊断及 runner 调用顺序支持。本轮不关闭 FORMAT-01／03，不替代复杂内容或冲突恢复矩阵，也没有构建／打包。
