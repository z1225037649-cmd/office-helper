# Word 第八隔离副本：首次确认中的支持部件数量变化

**首次确认失败，未记为通过。** 本轮使用新的原始源副本，Word 原生另存为后开启正常开发任务窗格；仅执行一次预览、一次确认，没有预热、额外全文检查或自动重试。源码冻结时间为 2026-11-30 00:38:03（Asia/Shanghai），见 [validation-source.json](validation-source.json)；该时间记录源码身份，不作为点击操作的精确时间。

- 输入为 [word-first-confirm-source-r8.docx](word-first-confirm-source-r8.docx)，原生另存为 [word-first-confirm-normalized-r8.docx](word-first-confirm-normalized-r8.docx)；确认前复制磁盘基线为 [word-before-first-confirm.docx](word-before-first-confirm.docx)。
- 本轮接续 [r7 的空 snapshot 形态观察](../acceptance-first-confirm-20261130-r7/README.zh-CN.md)，使用允许严格校验的空 `snapshot` 形态的实现。第一次确认仍拒绝“文件内容或选中范围变了，请重新预览后再操作。”。完整可访问性观察归档为 [first-confirm-observed.txt](first-confirm-observed.txt)。
- 实际诊断为 `phase=runner-pre-execute`，位于调用 `host.apply` 之前。文档身份及 12 段的 text／style／list／table 均相等；revision 首差为 xml，可写证明 6→6、只读 context 3→3，第 0 段两侧均有 xml proof，origin 相等，fingerprint 不相等。
- 指纹首差区域为 `support`，支持部件数量为 12→9。首个不同部件为 `/_rels/.rels`，两侧均存在；其根元素均为同命名空间的 `Relationships`，属性数均为 0，直接子元素数量为 2→1，深度为 0，差异类别为 `child-count`。
- 这些字段只证明支持部件数量减少及根关系子元素数量变化。它们没有归档消失部件的完整名称、关系身份或原始 XML，**不能据此断言整组 webextension UI 附件消失**，也不能据此把任何支持部件变化改判为无害。该假设仍需独立诊断与严格包图核验。
- 本轮没有第二次预览／确认，没有执行恢复，也没有保存拒绝后的文档。拒绝后磁盘归档为 [word-after-first-confirm-rejected.docx](word-after-first-confirm-rejected.docx)。

独立只读 SHA-256 核对如下；只读取已归档文件，未操作 UI 或保存文档。

| 文件                                     | 字节   | SHA-256                                                            |
| ---------------------------------------- | ------ | ------------------------------------------------------------------ |
| `word-first-confirm-source-r8.docx`      | 4,205  | `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2` |
| `word-first-confirm-normalized-r8.docx`  | 20,651 | `af4080e06d20b75bfcdaaa053c3dbe65da393836eca2c355f08ec7348ab0f372` |
| `word-before-first-confirm.docx`         | 20,651 | `af4080e06d20b75bfcdaaa053c3dbe65da393836eca2c355f08ec7348ab0f372` |
| `word-after-first-confirm-rejected.docx` | 20,651 | `af4080e06d20b75bfcdaaa053c3dbe65da393836eca2c355f08ec7348ab0f372` |
| `first-confirm-observed.txt`             | 963    | `5592a535e6069b0f9ea922858e6f74ca4111aca78bc8032f3b2ab74721130b38` |
| `validation-source.json`                 | 1,012  | `f23b20d8d64ab83f64d8e2987a7a117c3102f201dc70fce55d070f3eb7f56e0d` |
| `verify_saved_packages.py`               | 5,574  | `657d5bbdd4e784f25e5bebf51d4e2361eb84f9e0710ff1a1b4667710e64fa680` |

[verify_saved_packages.py](verify_saved_packages.py) 是尚未执行的后续保存包核验脚本。本轮没有成功应用／恢复，脚本所需的 `word-applied-native-save.docx` 和 `word-restored-native-save.docx` 尚不存在，不能运行它或宣称保存包检查通过。该脚本执行时还会生成或覆盖 `saved-package-check.json`，因此不能把它的存在当成只读核验已经完成的证据。

相同磁盘哈希只证明归档磁盘包相同，不能单独证明活文档内存零写；写前拒绝阶段另由实际诊断及 runner 调用顺序支持。本轮不关闭 FORMAT-01／03，不替代复杂内容或冲突恢复矩阵，也没有构建／打包。后续必须保持对非法／未知包图及属性内容变化的保护，再用全新隔离副本完成首次预览→首次确认，成功后另行验证保存、恢复与重新打开。
