# Word carrier r4 原生观察（2026-11-29）

范围：新的隔离 r4 文档，原生 Word 开发加载项。产品恢复与原生保存已实际执行。

- 原始隔离副本：`format-case-complex-carrier-r4-source.docx`，复制自已核验的 r3 输入源；创建后内容哈希与来源相同。
- Word F12 原生另存归一化：`word-native-normalized-r4.docx`，兼容性模式，20639 bytes。写前基线归档为 `word-before-apply.docx`，20639 bytes，SHA-256 `B6E7A2F9B244E488983BE408ED8D843BCE547AB98A518851D786DB15DE172D6B`。
- 第一次预览：全文 12 段；识别一级 1、二级 1、三级 1；已有标题 1；列表和表格中 2 段跳过。
- **第一次确认未通过**：普通提示“文件内容或选中范围变了，请重新预览后再操作。”，无 DEV 摘要，未证明进入写入。保留这一首次观察。
- 未改正文，重新预览后再次确认：成功，显示“已统一全文 3 个标题段落的内置样式。”，导航显示前三标题。
- 点击原生文档正文后 Ctrl+S，标题栏显示已保存。
- 保存后点击产品“恢复上一次修改”：加载项显示“已经恢复到上一次修改之前。”；导航只剩写前既有“第二章 已有标题”，前三新增标题消失，恢复入口禁用。产品/UI 层报告成功。
- 按原生要求再 Ctrl+S 保存恢复态并归档为 `word-restored-after-saved-undo-persisted.docx`，21906 bytes，SHA-256 `39BEE57A07B18D60F4E537DA2DB1F1BE86E81919FA82E0C4B5DA92494ACD2F56`。恢复前应用态 `word-applied-before-saved-undo.docx` 也是 21906 bytes、同 SHA。
- 独立解包检查写前 DOCX 的前三段没有显式 pStyle；应用快照和恢复后保存快照的前三段 pStyle 仍分别为 1/2/3。应用与恢复后 `word/document.xml` SHA 均为 `E1510D3C5CC34FDB2F2950CE1CF8EB92CBA4DD5E13F1F61E0B377F29585C1680`；写前 document.xml SHA 为 `1680EAE9A1C2BBB2B1E8FF82939D3118FB1FBE2EF6E9DFC65A36210E567AA245`。

## 判定

- 首次预览确认：failed（与 r2/r3 一致的普通 stale）。
- 第二次预览确认并应用 3 标题：passed。
- Ctrl+S：passed。
- 产品 UI 提示及导航：显示恢复成功。
- 保存后包级恢复：**failed**；恢复态保存包与应用态包字节相同，前三样式在 DOCX 仍为 1/2/3。不得用 UI 成功提示单独升格为端到端 passed。
- 因首次 stale 仍存在，不能把本次失败归因于 rsids 增长；下一步应保留DEV并分析严格首差异，不能绕过保护。
