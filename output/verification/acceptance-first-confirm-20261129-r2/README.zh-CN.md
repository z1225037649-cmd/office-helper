# Word 第二隔离副本的首次确认诊断

日期：2026-11-29（Asia/Shanghai）。**失败，未修复。** 本轮是新的原始源副本，正常原生 Word 打开、F12 另存后才开启“办公小帮手（开发版）”，没有预热、额外全文检查或自动重试。

- 文件：`word-first-confirm-source-r2.docx` 与 r1 原始源同 SHA-256 `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2`。
- 原生窗口 `7804402`，文件 `word-first-confirm-normalized-r2.docx`，兼容模式。保存完成后磁盘基线复制为 `word-before-first-confirm.docx`，SHA-256 `93f43244fc41715089a5e3c92ef262afee932ce02eca5bc32c8e2e56d2f630a6`。
- 正常功能入口的首次预览仍为 12 段，一／二／三级各 1 个、既有标题 1 个、列表与表格跳过 2 段。第一次点击确认后在 `runner-pre-execute` 阶段拒绝，尚未调用 `host.apply`。完整观察文本在 `first-confirm-observed.txt`。
- 文档身份、12 段文本／样式／列表／表格完全相同；可写证明 5→6、只读 context 4→3，第 0 段由 context 变为 xml，复现 r1 分类迁移。
- 本轮追加摘要只读该次已有 context canonical proof，没有重读宿主，也没有改变 revision 或比较规则。首次 context 包含 14 个部件类别：relationships、document、relationships、footnotes、endnotes、taskpanes、webextension、theme、Other、settings、numbering、styles、webSettings、fontTable。未出现 comments、header、footer；`Other` 仍保留未知类别，不能猜为有害或无害。
- document 只有 1 个子节点，body 有 3 个子节点，首段 3 个子节点均为 `r`。canonical 已忽略原有允许忽略的会话属性，单凭该形状无法断言尾部边界是否符合严格规则，也无法判断所有关系、文本或样式条件。
- 没有再次点击预览／确认、没有执行恢复、没有保存失败后文件。导航仍仅既有“第二章 已有标题”。拒绝后的磁盘复制件 `word-after-first-rejection.docx` 与基线 SHA-256 相同；这只证明磁盘包不变，阶段判断另由实际诊断及代码路径支持。

下一步是在同次严格检查已经抛出错误时记录固定枚举的拒绝阶段，再用第三个全新隔离副本复现。不能把本次摘要当作修复，更不能忽略结构证明或添加自动重试使样例通过。
