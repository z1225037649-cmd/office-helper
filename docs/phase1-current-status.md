# 一阶段当前状态与接续入口

更新于 2026-12-14（Asia/Shanghai）。完整 S1 **15 项仍开放，整体验收未完成**。当前由阶段二继续承接；新增代码尚未关闭任何宿主验收项。原始范围与历史失败保留在[范围计划](phase1-development-acceptance.md)和[验收台账](phase1-acceptance-register.md)。[逐项缺口](../.local/phase1-resume-20261212-r1/D-s1-gap-audit/02-s1-gap-audit.zh-CN.md)列出原始名称和依赖，联合验证及 r7 状态以下文最新证据为准。

## 最近完成的实现与证据

- **r7 已完成构建和独立静态复核。** [七文件联合检查](../.local/phase1-independent-gap-integration-20261212-r1/verification.json)中全局类型检查、10 文件 361/361 用例及七文件格式通过。[独立复核](../.local/phase1-resume-20261213-r1/r7-review/README.zh-CN.md)逐项确认检查时 171 份构建输入、7 个产物及 JS/CSS 完整性摘要。r7 包含跨来源类型修复，显式角色只读预检属于 DEV。首次标记审计误判已保留。原有 `public/acceptance-current.json` 仍指向 5204。
- **跨来源混合类型已修复漏报。** [冻结样本](../.local/phase1-data-cross-source-types-20261212-r1/manual-oracle.json)为同名金额列的数字 12 和文本“12”。单源各 0，组合旧版 0、新版 1，保留两个 Data!A2。表格 143 个用例已计入 361。Word 的[二次只读预检](../.local/phase1-word-template-preflight-ui-20261212-r1/word-template-read-only-preflight-current.json)含 4 个角色位置、9 个保留位置、16 项属性比较和 36 项阻断，三权限均为 false。两次读取相隔约 6 小时 42 分，`CONTENT_CHANGED` 原因未确定。
- **merge24 的 Excel 保存、关闭和精确路径复开已完成，严格验收失败。** [原生记录](../.local/phase1-merge24-excel-lifecycle-20261211-r1/10-merge24-lifecycle-close-reopen-review-20261212-r1.json)与[逐部件审计](../.local/phase1-resume-20261212-r1/C-merge24-package-review/03-review-conclusions.zh-CN.md)确认 42/42 值类型及 14 个语义空串保持，冻结的空串表示仅 0/14，六列各窄 9/256，行高和页面设置有差异。原保护检查 71/72 继续保留。
- **Word 模板 collector r3 已完成真实 DEV 只读观察。** [冻结整合](../.local/phase1-word-template-diagnostic-20261212-r2/report-r2.json)同次 480/480、全局类型、13 文件格式通过，并经独审；真实 Word 于 03:21:42 读得 12 段／1 节／1 表，[8113 字节原样下载](../.local/phase1-word-template-diagnostic-20261212-r2/native-r3-success.json)已绑定。paragraph:9 字号为 unavailable/unproven，12 段 Latin 字体和行距模式仍未证明。旧 r2 首次失败仍保留，不能反推其原标量。DEV/HMR 观察没有授予原生身份、原子性、directOrigin、carrier 或写入／恢复资格，三权限 false；它不属于 r5/r6 固定 production 原生加载。
- **BID 实际业务状态观察接线通过。** [本轮交付](../.local/phase1-bid-business-observation-20261212-r1/README.zh-CN.md)记录实际材料、关联、prepare 缓存、取消及结果，私有 host/run token 防止旧异步操作污染新 run。冻结联合 **143/143**、全局 TypeScript 和 10 文件格式绿；A 的 52 项已包含其中。[B 独审](../.local/phase1-bid-business-observation-20261212-r1/B-final-independent-review-r1.md)源码阻断 0、独立 6 组通过，UI 部分是轻量 hooks 模型，没有真实 ReactDOM 或宿主。每 run 业务预算 32 条／累计 1000000 UTF16 含键／20000 nodes／深度128；businessIncomplete=false 只说明未受预算限制，仍需逐阶段验证完整链。旧表单 restart 后的新 prepare 可观察，缺同 run 表单阶段不得验收。
- **r6 固定静态候选已生成并独立核验。** [静态审计](../.local/phase1-bid-business-observation-20261212-r1/A-r6-static-audit.json)绑定 buildId f130311e003bf3dfae0d3e10912110f7cd44593f5f8adde86845230d0bd108ec、manifest SHA256 0d01c6f791a6f934282e11165b7c716259250dcd8ce13e8fd65320d8d394158f。168 源前后／final 字节一致，构建与独立验证分别24/24，7产物及SRI／库存通过；19 个实际 DEV BID 标记在3个运行产物中剔除。nativeLoaded=false、completeVersionBinding=false，未发布或改 current。旧 r4/r5 各保留自己的源码时点，不继承新 BID 结论。
- **纯模板层与既有导出修复仍按原边界有效。** descriptor270、DOCX37、节XML170、FlatOPC194、A/B/C354是各自范围，FlatOPC writer 仍 CARRIER_UNPROVEN；[模型整合](../.local/phase1-template-integration-20261212-r4/README.zh-CN.md)不替代原生写入。Office 导出异步失效[修复126/126](../.local/phase1-office-export-lifetime-fix-20261212-r1/01-result.json)仍缺新固定候选真实 Office 导出；已提交 I/O 不保证回滚。较早 collector480 与本轮 BID143不是一个当前总数。
- **clean18 原生动作链已完成，严格保真仍失败。** [原生结果](../.local/phase1-clean18-excel-lifecycle-20261211-r1/05-native-lifecycle-result-20261212-r1.json)为42/42值类型与14语义空串保持，但 Excel 改为共享空串，冻结 str/inlineStr 规则0/14、checker exit1；[十部件独审](../.local/phase1-clean18-excel-lifecycle-20261211-r1/independent-package-review-20261212-r1/03-review-conclusions.md)记录A—F各列宽减9/256，行高／页面差异也保留。不能记成仍待其保护视图或版式通过。

## 仍开放的完整验收

| 任务 | 当前剩余工作 |
| --- | --- |
| S1-BID-01／02／03 | Word/WPS 提取、长段落、否定／时间表达、材料与人工关联矩阵。须在同一活文档核对原生正文数组、真实参数／plan／task、两种取消及结果链，核验非正文和原稿保护。12 月 12 日 Word 业务流程中断。 |
| S1-FORMAT-01／02／03 | 编号标题和通用模板仍缺原生身份与生命周期、可证明的属性载体、逐次复读后写入、完整读回及逐属性恢复。显式角色已进入 Word DEV 只读预检。字体缺失／替代、实际分页、复杂内容差异、未请求内容保全和 WPS 循环仍开放。 |
| S1-MERGE-01／02／03 | 多簿／多表／范围／映射、公式／错误／日期／类型矩阵及真实来源输出。merge24、clean18 均有空串表示与几何严格失败，WPS 既有字体／列宽差异保留。 |
| S1-DATA-01／02／03 | 错误／日期／公式／混合类型与组合规则人工答案；拒绝后批次及非零 confirmedCleaning；取消／重预览／确认到双宿主真实产物和逐项记录。 |
| S1-RECORDS-01／02／03 | 隐藏／筛选／错误／大结果／歧义来源。WPS 固定 5204 须先证明普通原生入口及产品空批次，再核扫描 202 行、重复 201 行一组、批量展示 30 条详情。实际跨簿写入、生产凭据恢复、全局身份与非空历史仍开放。 |

跨项还需同次原生加载的固定构建与全部响应／SDK／bridge／宿主绑定，owner／instance／generation／lifetime、完整内存及 I/O 边界、窄窗／键盘／缩放与目标用户独立流程，以及 Portable 普通可信启动至卸载。局部检查不能关闭完整任务。

## 当前直接依赖与接续

1. **Word DEV 业务流程中断，未取得原样导出。** `phase1-bid-r1-20261212` 曾导入两份材料，预览为已找到 1、缺失 1、待核对 0。已观察返回修改、先不做、新表单取消和重填。点击查看结果后界面第二段少了“无”，字数 616→615，原因未知。恢复时原窗口已消失。[局部日志](../.local/phase1-resume-20261212-r1/root-bid-ui-journal-r1.jsonl)仅覆盖部分填写。[磁盘复核](../.local/phase1-resume-20261213-r1/bid-disk-readback.json)显示八文件字节一致，原件和工作副本四段正文均逐字相符，第二段仍为“无需提供纸质副本。”。工作副本和两份材料副本的 ctimeNs 已改变，严格身份失败。内存正文保全未证实。
2. **后续 BID 用新副本和新 run。** 按[独立校验说明](../.local/phase1-resume-20261212-r1/B-bid-verifier/README.zh-CN.md)从 before 开始，覆盖两个取消入口、结果和同次下载。四段合计 642 UTF16，加入三个 LF 为 645，材料分别 4076 和 64。旧 run 缺少 before，afterCancel、afterResult 和实际业务结果均未核实。
3. **Harness 最新第15轮仍终态502。** 最新请求为14冻结输入的read-model独审，自动5/5后源站无效响应；[当前观察](../.local/phase1-bid-business-observation-20261212-r1/native-current-observation-r1.json)及原生状态核验确认新报告不存在，14输入仍匹配，本次未重发。旧followup／02:15旧请求不冒充此轮产出，服务故障没有产品PASS/FAIL含义。

严格保护失败继续保留。[旧 Word 来源 ctime 失败](../.local/phase1-bid-business-observation-20261212-r1/fixture-original-identity-observation.json)仍未归因。历史 clean18 保护 71/72 与后来独立窗口 72/72 稳定分开记录。所有旧基线保持原样，overallAcceptanceComplete=false。
