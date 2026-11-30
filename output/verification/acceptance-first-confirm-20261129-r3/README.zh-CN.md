# Word 第三隔离副本：首次确认定位至 package-parts

日期：2026-11-29（Asia/Shanghai）。**首次确认失败，未记为通过。** 本轮使用新的原始源副本，在 Word 原生另存为完成后开启正常开发任务窗格；仅执行一次预览、一次确认，没有预热、额外全文检查或自动重试。

原生另存为之前曾遇到 Windows 窗口激活／焦点阻挡，随后已恢复正常焦点并完成另存为及首次预览／确认。该旧 UI 阻挡不再是本轮当前状态，也不是本次产品拒绝原因。

- 输入为 `word-first-confirm-source-r3.docx`，原生另存为 `word-first-confirm-normalized-r3.docx`；确认前复制磁盘基线为 `word-before-first-confirm.docx`。
- 正常入口第一次预览为全文 12 段；第一次确认拒绝“文件内容或选中范围变了，请重新预览后再操作。”。完整可访问性观察归档为 [first-confirm-observed.txt](first-confirm-observed.txt)。
- 实际诊断为 `phase=runner-pre-execute`，位于调用 `host.apply` 之前。文档身份相等，12 段的 text／style／list／table 均相等；revision 首差为 xml，可写证明 5→6、只读 context 4→3，第 0 段从只读 context 变为可写 xml。
- 预览侧 `expectedRejectionReason=package-parts`，确认可写侧为 `null`。既有 context proof 的有界摘要为 14 部件，document 子元素 1、body 子元素 3、首段三个子元素均为 `r`。具名分类未显示 comments／header／footer，仍含 `Other`；摘要不证明未知部件不存在。
- 本轮没有第二次预览／确认，没有执行恢复，也没有保存拒绝后的文档。拒绝后磁盘归档为 `word-after-first-rejection.docx`。

独立只读 SHA-256 核对如下。原生打开的 normalized 文件被普通 `Get-FileHash` 报占用，改用只读、允许共享访问的 `FileStream` 核对；未操作 UI 或保存文件。

| 文件                                    |   字节 | SHA-256                                                            |
| --------------------------------------- | -----: | ------------------------------------------------------------------ |
| `word-first-confirm-source-r3.docx`     |  4,205 | `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2` |
| `word-first-confirm-normalized-r3.docx` | 20,636 | `00793c48611cab6f7d1bf69de110cab8714eed9b0b3442027e6268478173d48c` |
| `word-before-first-confirm.docx`        | 20,636 | `00793c48611cab6f7d1bf69de110cab8714eed9b0b3442027e6268478173d48c` |
| `word-after-first-rejection.docx`       | 20,636 | `00793c48611cab6f7d1bf69de110cab8714eed9b0b3442027e6268478173d48c` |
| `first-confirm-observed.txt`            |  1,011 | `eb839d4b5ca439987a3ca300153b4caad7922451abb33d766d1301e6cc48b797` |

结论：本轮将首次分类迁移定位到严格包部件检查阶段 `package-parts`，其内部具体规则在本轮尚未确定。相同磁盘哈希只证明归档磁盘包相同，不能单独证明活文档内存零写；写前拒绝阶段另由实际诊断及 runner 调用顺序支持。此次诊断不构成修复，不关闭 FORMAT-01／03，也不替代复杂内容或后续编辑冲突矩阵。

后续 [r4 证据](../acceptance-first-confirm-20261129-r4/README.zh-CN.md) 已另行细分部件拒绝原因；本轮原始失败与诊断文本保持不变。本目录未构建或打包。
