# 标题保留契约与恢复凭证集成状态

更新：2026-11-29（Asia/Shanghai）。一阶段整体仍为 **未完成／部分完成**；本说明汇总标题保留契约、runner 凭证修复、各轮静态证据及后续原生观察，并追加 Excel 固定样本的清洗输出局部结论。Word／WPS 标题应用恢复及整体未因此通过。业务状态以[一阶段验收登记](../../../docs/phase1-acceptance-register.md)为准。

## 最新完整静态轮与其后独立换行修复

2026-11-29 17:06:14—17:06:43完整轮为46/46测试文件、1578/1578项通过，typecheck及33文件diff-check退出0，实际尾随／额外EOF空白0；但33文件Prettier退出1，四文件存在格式问题，`overallPassed=false`。177源文件及27个dist／历史包前后哈希一致。[完整报告](../final-static-20261129-170614-e61840f1/README.md)、[摘要](../final-static-20261129-170614-e61840f1/summary.json)及[命令记录](../final-static-20261129-170614-e61840f1/commands.json)保留该失败，不记为全项通过。

其后仅对指定四文件执行一次Prettier写入，二进制证明只有CRLF→LF，共移除1092个CR；限定Prettier、typecheck、diff-check通过，换行归一化严格AST四文件相同、解析诊断0。该[独立修复报告](../static-format-repair-20261129-171042-69b59805/README.md)及[摘要](../static-format-repair-20261129-171042-69b59805/summary.json)保留原始AST假阴性和解释，旧完整静态失败归档26文件不变。**修复后未再运行全量，不能合成为新的全量全部通过。**未构建、打包、发布或据此提升原生验收。

## 历史静态复验：16:07 基线（保留）

执行时间为 2026-11-29 16:07:23—16:07:49（Asia/Shanghai）。[历史机器摘要](../final-static-20261129-160723-545b62ab/summary.json)记录：45/45 测试文件、1485/1485 项通过，typecheck、18 文件 Prettier、18 文件 diff-check 均退出 0，尾随空白违规 0。Office 标题 helper 118 项与 adapter 25 项合计 143/143；runner 20/20；WPS 文档样式 18/18、打印预览 41/41、任务 165/165。

标准 PI 兼容涉及的三文件包含在本次检查范围；175 个源文件、27 个 dist／历史包文件在该次验证前后哈希一致。本轮归档未操作原生 UI、服务、构建或打包，不能据此宣称原生或既有发布包通过。详见[范围和结果](../final-static-20261129-160723-545b62ab/README.md)、[命令退出码](../final-static-20261129-160723-545b62ab/commands.json)、[PI范围](../final-static-20261129-160723-545b62ab/office-pi-scope.json)及[格式化来源](../final-static-20261129-160723-545b62ab/formatting-provenance.json)。

此前 15:37 轮的测试为 1456/1456，但 Prettier 退出 1、8 文件格式警告，`overallPassed=false`。该[旧失败摘要](../final-static-20261129-153150-8a25baba/summary.json)原样保留；随后仅格式化指定 8 文件并通过本次静态复验，不改写旧失败结论。下方 15:14 轮 1452 项结果亦作为独立历史基线保留。

## Word 原生观察：插入同步完成后最终断言失败

以下按实际观察先后追加，旧失败不覆盖。早轮标准 PI 兼容补丁后，复杂12段样本预览全文12段／目标3段，确认提示：

> 文件内容或选中范围变了，请重新预览后再操作。

当时未见正文或导航改变。后续普通产品已实际执行预览、取消及重新确认；确认提示“标题样式可能已部分修改，读回核对未通过。请检查全文，并使用 Word 原生撤销。”，没有成功恢复凭证。该提示的catch跨写前检查、原生插入／sync及最终核验，单凭提示不能断言已发生写入或确切阶段。另存失败现场副本的12段文本及6个可写段显式原样式／pPr存在性与只读S1一致，未见新增三个标题落盘；保存归一化不能全部归因于产品。

最新第二次DEV实际显示：`phase=final-assert paragraphIndex=null insertQueued=true insertSyncCompleted=true code=STALE_SELECTION errorLocation=absent`。这证明插入已入队且原生同步完成，随后最终断言拒绝；仍没有成功凭证，不能据此宣称标题正确应用、恢复或结构完整保留通过，也不能写成“没有发生写入”。参见[普通产品与阶段诊断实测](../native-repair-followup-20261129-r2/PRODUCT-OBSERVATIONS.zh-CN.md)。下一步窄化最终断言差异，不放宽保护。FORMAT-01／03仍未闭环，最终根因未确认；WPS标题与FORMAT-02保持原状态。

## Excel schema 生命周期与 RECORDS 验收口径

[Excel schema原生案例](../native-excel-schema-20261129-r1/README.zh-CN.md)已局部通过：顺序导入first／second为2来源、3行、3列，Name判重与Status必填得到重复2行／1组、漏填1格／1行、3详情；移除first后按列名保持选择和规则，变为1来源、2行、2列，重复1行／1组、漏填0、1详情，second逻辑记录2对应合并行3；清空后来源卡、统计、报告、下载入口无残留，历史为0。本组无下载，不产生XLSX／CSV导出或复开结论，不扩大至WPS或RECORDS-03整项。

RECORDS-02区分预览待确认与报告定位：移动选区可使待确认预览失效；已生成报告应在同原工作表移动选区后仍定位原检查范围。切换工作簿及原范围值／类型变化拒绝须用新普通产品报告分别验证，旧WPS stale事件不等于所有原因逐项通过。批量来源追溯属于RECORDS-03，核对文件／表／范围／原行与批次标签、schema及来源变化；现有File内存快照无可靠绝对路径／可重开句柄，不要求不存在的磁盘可访问导航或以手工开文件冒充产品导航。同文件名＋表＋范围的新歧义拒绝仍需原生提示、拒绝不改旧批次及不同表／范围可接受证据。契约见[扩展功能边界](../../../docs/extended-features.md)，详细状态见[验收登记](../../../docs/phase1-acceptance-register.md)。

## Excel 非 A1 清洗输出的局部补验

- root 实际取消清洗后见“已取消清洗；没有生成清洗文件”，重新双选首尾空格与纯空白文本规则，预览 4 变化、确认并完成结果／台账各 XLSX／CSV 四份真实下载。
- 独立 ZIP/XML 及严格 CSV 核验：清洗结果 `A1:K8` 共 88/88 单元格、日志 `A1:H5` 共 40/40 单元格值和类型精确一致；四条来源／前后值／规则与 oracle 一致。CSV 分别为 8×11、5×8 逻辑记录，BOM、前导零、逗号和单格 LF 精确保留；两 XLSX 0 公式，输入身份及四输出查看后哈希一致。
- 两 XLSX 均经 Excel 原生文件入口独立复开，标题正确且无修复提示；结果原生可见前导零、0／FALSE／TRUE、业务来源和 H—K 工具来源顺序，F2 公式栏两行；台账原生可见 4 条、源行 4／4／5／6、对应列／规则／新值，F3 公式栏两行。root 未保存查看变化。精确空格和全量类型正确性来自静态解析，不声称已逐格原生点击检查。
- WPS 默认打开尝试被旧打印弹框阻挡，不能计为 WPS 复开通过。此证据仅补 DATA-02／03 及 MERGE-02／03 的本固定样本局部状态，不覆盖其他组合、typed、限额、RECORDS 或原生 CSV 导入。

见[root原生观察](../native-offset-cleaning-20261129-r1/NATIVE-OBSERVATIONS.zh-CN.md)、[独立报告](../native-offset-cleaning-20261129-r1/INDEPENDENT-VALIDATION.zh-CN.md)、[逐格明细](../native-offset-cleaning-20261129-r1/independent-validation.json)和[查看后身份复核](../native-offset-cleaning-20261129-r1/post-native-identities.json)。

## 已修补的源码行为

- **Office 标题应用／恢复**：移除直接 `styleBuiltIn` setter；使用 namespace-aware Flat OPC 解析，在当前目标段 OOXML 中只改 `pPr/pStyle`。全部目标在首写前预检，每次写前重新获取目标及 OOXML，写后核对；恢复基于当前内容并检查后续编辑冲突，保留原 `pPr/pStyle` 存在状态、分页属性、直接格式和混合 runs。
- **写入资格与保留边界**：复杂非目标候选正文只保留只读完整包指纹，不能授权写入，也不会阻断其他安全目标。目标包含不支持的字段、REF／TOC、书签、批注、修订、真实脚尾注引用等结构时整组首写前拒绝。受保护文档、修订状态及未知包形状仍拒绝；不改变用户修订设置。不确定或部分写失败使 adapter 凭证失效，不自动回滚，也不生成成功凭证。
- **附带部件**：仅允许命名空间和结构均符合严格检查的空脚尾注分隔符，以及单个本地 taskpane→webextension、无 bindings 或 alternateReferences 的完整内部关系闭包。接受的附带 XML 及分隔符显式样式的继承定义均进入保留指纹；真实脚尾注正文和引用仍不支持。
- **WPS 标题**：预览仍依赖可验证的宿主枚举与范围接口。尚无可证明结构保留的契约时，实际应用及旧凭证恢复都在首个样式写入前安全拒绝。自动测试中的 `styleWrites=[]` 证明零写拒绝；不能据此记为 WPS 应用／恢复功能通过，也不是本轮新原生 UI 结果。
- **runner 恢复入口**：`host.undo` 抛出 `HelperError` 的 `EXPIRED_TASK` 或 `INVALID_PLAN` 后清除 runner 凭证，令 `canUndo=false`；`STALE_SELECTION`、`UNAVAILABLE`、`HOST_CONNECTION` 和普通错误不据此清除原入口。该区别已由回归覆盖。

## 历史静态结果：15:14 基线（保留）

该历史轮执行时间为 2026-11-29 15:14:39 至 15:15:00（Asia/Shanghai）。该轮未执行 build，未由该静态验证操作原生 UI 或用户工作文件，也未归档 token 值；最新完整静态轮及后续限定修复见上方独立记录。

| 检查 | 结果 | 证据 |
| --- | --- | --- |
| 全量自动测试 | 45/45 文件；1452/1452 项 | [完整测试日志](../format03-sidecars-static-20261129-151439-a786350b/npm-test.log) |
| Office 标题专项 | helper 92 + adapter 22 = 114/114 项 | [最终报告](../format03-sidecars-static-20261129-151439-a786350b/final-report.json) |
| runner | 20/20 项，包含失效凭证分支 | [最终报告](../format03-sidecars-static-20261129-151439-a786350b/final-report.json) |
| 类型检查 | 通过，退出码 0 | [typecheck 日志](../format03-sidecars-static-20261129-151439-a786350b/typecheck.log) |
| 限定范围格式与差异检查 | 通过 | [Prettier 日志](../format03-sidecars-static-20261129-151439-a786350b/prettier-check.log)、[diff-check 日志](../format03-sidecars-static-20261129-151439-a786350b/scoped-diff-check.log) |

归档还包含[范围说明](../format03-sidecars-static-20261129-151439-a786350b/README.zh-CN.md)、[执行摘要](../format03-sidecars-static-20261129-151439-a786350b/summary.json)和[证据哈希清单](../format03-sidecars-static-20261129-151439-a786350b/hash-manifest.json)。最终报告记录七个相关源文件的 SHA-256，供后续原生验证确认源码基线。

## 原生证据的限制与未闭环项

1. **Office FORMAT-01／03**：已有12段／3目标的普通产品预览／取消及确认失败，最新DEV为insert同步完成后的final-assert／STALE_SELECTION、无成功凭证；应用／恢复／完整结构保留未通过。须先定位最终断言差异，再在隔离DOCX新预览完成应用、分页／结构读回及恢复，覆盖支持范围、后续编辑冲突和不支持目标整组零写拒绝。当前不能关闭这两个子项。
2. **真实 Word 附带部件**：[r6 getOoxml 结构记录](../phase1-closeout-20261127/word-r6-observed-structure.json)只有脚尾注部件名和段数，未保存原始脚尾注 XML；[r6 保存的 DOCX](../../native/word-format-repair-20261127-r6/OfficeHelper-Native-Test.docx)可核实本地加载项关系链，但没有 footnotes.xml／endnotes.xml。严格空分隔符形状目前只有合成回归证据，仍需新原生验证，不能由两个旧证据拼接推断已通过。
3. **WPS 标题**：安全拒绝是当前实现边界；结构保留契约、应用／恢复功能及其完整原生流程仍未通过。
4. **单位模板及其他业务**：FORMAT-02同时缺规格和实现，不能记为仅待用户证据。匿名模板或明确来源规则至少固定名称／提供方／版本、文种／范围、标题及正文字体字号对齐、行距模式和值、段距缩进分页、纸张页边距方向与适用页眉页脚页码，以及允许修改／保留属性、原值／目标值／恢复／冲突契约。取得后仍须实现、静态验证及Word／WPS各自原生循环；通用Heading1—3或泛用GB/T不能替代。规格收集可先行，原生写入依赖FORMAT-01安全基础，其他业务独立推进。BID、清洗／台账剩余组合及宿主、映射歧义、限额、RECORDS其余场景、WPS打印、DOCX独立重开及保存生命周期继续未完成；offset清洗与Excel schema仅各自固定案例局部通过。
5. **三编码及现代 CSV**：沿用登记中已追加的真实输出和现代加载结论，原有旧向导失败、WPS 与其他边界保持原状态；本次未改其证据，参见[现代加载保存副本核验](../native-gap-resolution-20261129-delimited-r1/modern-load-static-check.json)。
6. **交付候选**：`0.2.3` 包未重建或发布，本轮源码修补不等于既有包已更新。后续需在必要原生验收完成后另建新候选及其构建、包哈希和完整回归证据。

本轮登记同步保留所有历史执行结论，并将“仅审查、尚未修补”和“Office 当前直接写／撤销 styleBuiltIn”的旧现状表述更新为本轮已修补、静态通过、原生未闭环。

此前 15:14 轮登记同步后曾读回：17 个新增本地链接全部存在，七个相关源文件的 SHA-256 与该轮最终静态报告一致；当时现代 CSV 整节以及 MERGE-01、MERGE-03、E-EXCEL-DELIMITED 三行与同步前哈希相同。这是前次同步的保护结论；本次按新证据局部更新 MERGE-03 等行，不能把旧哈希相同表述当作本次结论。本次仍只写验收登记和本状态说明，未改生产源码或既有归档。
