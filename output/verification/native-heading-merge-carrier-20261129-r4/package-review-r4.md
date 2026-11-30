# r4 Word 输出包只读复核

复核对象为三份 DOCX：`word-before-apply.docx`、`word-applied-before-saved-undo.docx`、`word-restored-after-saved-undo-persisted.docx`。只读解包比对 ZIP 部件 SHA-256，并解析 `word/document.xml` 与 `word/styles.xml`；未打开 Word UI，未改动输入文件。

**应用输出：包级通过。** 应用前前三段没有显式 `w:pStyle`；应用态前三段分别为 `1`、`2`、`3`，在样式表中对应 `heading 1`、`heading 2`、`heading 3`。段落文本分别是“第一章 项目概况”“1.2 服务范围”“1.2.3 交付要求”。

**撤销保存输出：失败／矛盾，不能认证整体恢复。** 原生观察记录产品撤销 UI 提示成功且导航视图移除了新增标题；但 `word-restored-after-saved-undo-persisted.docx` 与应用态文件长度均为 21,906 bytes，整体 SHA-256 都是 `39BEE57A07B18D60F4E537DA2DB1F1BE86E81919FA82E0C4B5DA92494ACD2F56`。二者 22 个 ZIP 部件逐个相同，`word/document.xml` 也完全相同，前三段仍保存为 `1/2/3`。因此产品 UI 的成功提示不能证明撤销已写入所记录的保存输出。

| 文件 | 文件大小 / SHA-256 | 包部件数 | `document.xml` 大小 / SHA-256 | 正文段落¹ | 前三段样式 |
|---|---|---:|---|---:|---|
| 应用前 | 20,639 bytes / `B6E7A2F9B244E488983BE408ED8D843BCE547AB98A518851D786DB15DE172D6B` | 19 | 7,023 bytes / `1680EAE9A1C2BBB2B1E8FF82939D3118FB1FBE2EF6E9DFC65A36210E567AA245` | 11 + 表格内1段 | 无、无、无 |
| 应用后、撤销前 | 21,906 bytes / `39BEE57A07B18D60F4E537DA2DB1F1BE86E81919FA82E0C4B5DA92494ACD2F56` | 22 | 7,131 bytes / `E1510D3C5CC34FDB2F2950CE1CF8EB92CBA4DD5E13F1F61E0B377F29585C1680` | 11 + 表格内1段 | 1、2、3 |
| 撤销后持久化快照 | 与应用态完全相同 | 22 | 与应用态完全相同 | 11 + 表格内1段 | **1、2、3** |

应用前到应用态：新增 3 个 `word/webextensions` 部件；8 个已有部件内容变化（包括 `word/document.xml`、关系/内容类型、属性、settings、footnotes、endnotes）；未删除部件。三份文档的段落、表格与节数量一致（11个直接正文段落，1个表格内段落，1表/1行/1单元格，1节），这次差异集中在段落样式及包元数据/加载项部件。

¹ 段落总数按 `word/document.xml` 中 `w:body` 后代统计，包含表格内1段；直接 `w:body/w:p` 为11段。

详细逐文件身份、首三段、逐部件差异及方法见 [package-review-r4.json](package-review-r4.json)。原生操作记录见 [NATIVE-OBSERVATIONS.zh-CN.md](NATIVE-OBSERVATIONS.zh-CN.md)。