# 原生修复后续观察归档（2026-11-29，r2）

本归档记录本轮 Word 标题快照只读诊断和 WPS 操作障碍。**本轮没有新的原生功能验收通过结果。** 两次 Word 诊断的 `acceptancePassed` 均为 `false`；生产修复正在另一个代理中处理，尚未以新的独立 run 验证通过。本归档不修改验收登记。

## 证据与记录方式

- [heading-events.jsonl](heading-events.jsonl)：Word 只读诊断原始事件。本次读取到 20 条事件，21672 字节，时间范围为 `2026-11-29T08:27:30.123Z` 至 `2026-11-29T08:42:17.581Z`（北京时间 16:27:30 至 16:42:17）。本次读取快照的 SHA-256 为 `88d3ce450b20aafb0185120891d38cd7be6b2d1a2477c488f6c79618a4059dcd`。若此文件后续追加事件，该哈希仅标识本次读取快照。
- [instrumentation.json](instrumentation.json)：临时诊断导航、run 标识和只读报告约束的配置记录。
- [observations.json](observations.json)：本归档的结构化观察、来源和验收边界。
- Word 事件由本归档子任务直接只读解析；WPS 窗口、菜单、HMR 后页面与保留状态由主操作者实际观察后提供，本归档子任务没有重复操作 UI、Office、服务或诊断 run。

## Word：两次只读诊断均观察到 R1 → R2 漂移

| 项目 | 第一轮 | 第二轮 |
| --- | --- | --- |
| run | `heading-77b524f3-1413-43d6-821d-a495966c1022` | `heading-d1a51a15-4eb8-4e7d-b2e7-2c968e81c6b1` |
| claim（UTC） | `08:27:30.260Z` | `08:36:01.529Z` |
| 完成（UTC） | `08:27:31.415Z` | `08:36:02.283Z` |
| 运行性质 | `readonly: true` | `readonly: true` |
| 段落 metadata | 12 段，R1/R2 摘要完全一致 | 12 段，R1/R2 摘要完全一致 |
| 候选及快照范围 | 9 候选；6 writable、3 context | 9 候选；6 writable、3 context |
| R1/R2 指纹 | 6 writable、3 context 均发生漂移 | 6 writable、3 context 均发生漂移 |
| 完成结果 | `readonly-drift`；`acceptancePassed: false` | `readonly-drift`；`acceptancePassed: false` |

两轮 R1/R2 的段落 metadata 摘要均为 `cbfcc3d9e845b7c618323e63dc290b016adac93f40f18dae7356fe81dd91d06c`，`documentId` 在各自 run 内保持一致。`selection`、`revision`、writable 和 context 的指纹摘要发生变化。metadata 一致并不等同于完整 OOXML 一致，也不是应用或恢复验收通过的证据。

第一轮差异摘要已定位到 `support` 区域，但没有语义路径说明。第二轮增加的语义记录明确显示：**已报告的前三条首差**均位于 `/word/settings.xml` 中的 `w:settings/w:rsids/w:rsid/@w:val`，前后值均分类为长度 8 的 `hex8`。这是已观测差异的位置与类型，不能据此断言所有差异都只来自 rsid，也不能断言已证明此前原生确认拒绝的完整根因。

两轮 `heading-snapshot-diff` 都设置 `differenceLimit: 3`，只报告 writable 索引 0、1、2 的首差。**该摘要最多三条，不能用它断言不存在后续差异。** `changedParagraphs: []` 和 `rawOnlyDrift: []` 也不应被解释为完整文档没有变化。

两轮 same-state raw XML 记录及独立 probe 均在采样的索引 0、1 检出一个前导 `mso-application` PI，记录 `standardWordDocument: true`，并有 XML 声明。这证实标准 `Word.Document` PI 在真实宿主返回中存在；它的存在本身不构成根因证明或修复通过证明。

本轮仅执行 R1、R2 只读获取、限量比较和只读 probe，**S1 未执行**，没有据此声称标题应用、恢复或保存通过。

## HMR 后旧页面失败的归属

主操作者观察到 Word HMR 后旧 run 页面显示 `failed`，随后已通过右键返回隔离导航并停留。原始事件中的 `2026-11-29T08:42:17.574Z` 为旧 `heading-d1a51a15-4eb8-4e7d-b2e7-2c968e81c6b1` 的 `heading-snapshot-stopped`，阶段 `fixture-guard`、代码 `DIAGNOSTIC_STOPPED`；紧随其后的 `failed` 提示“标题快照只读诊断已安全停止，请查看限量stage摘要。”

08:42:17 这组事件没有新的独立 claim、R1/R2 或 complete，**是该旧页面的失败/安全停止，不是新的独立 run**，也不是生产修复后的新验收结果。

## WPS：跨进程命中检查阻止“另存为”

以下为主操作者提供的真实 UI 观察：

- 实际 WPS 主窗口为 `529678`，进程 `wps.exe`；表格和“文件”菜单由 `et.exe` 承载。
- 尝试点击“另存为”时，工具命中检查报 `point over et.exe not target wps.exe`。按操作协议激活并刷新状态后再次尝试仍失败；窗口清单中没有可单独选择的 `et.exe` 目标。
- 此前的 WPS 打印对话框已经由 Escape 关闭。**本轮阻碍是当前跨进程目标命中限制，不能再写为仍受旧打印框阻挡。**
- 没有完成另存，没有退出、丢弃未保存内容或杀进程。旧 `858` 未保存样本保留；新 `8090` 临时服务已停止，锁保留，不重放。

该操作障碍不等于导出内容错误，也不等于 WPS 原生另存、重新打开或功能验收已通过；这些项目在本轮仍缺少成功执行证据。

## 后续更新规则

保留本轮原始事件与上述历史观察。后续如有生产修复、服务状态变化或新的独立 run，应在本文件追加带日期、run、来源及验收边界的小节，并向 `observations.json` 的 `updates` 数组追加记录；不得把本轮 `readonly-drift` 或旧页面 `failed` 改写为功能通过。只有新的真实执行及读回证据才能更新对应验收状态。

## 追加记录 1：第三轮只读诊断（2026-11-29）

第三轮真实独立 run 为 `heading-fb1fbb0c-4b53-4663-b1ba-222b0d726ec9`，claim 时间 `2026-11-29T08:51:21.590Z`，R1/R2 分别为 `08:51:21.930Z`、`08:51:22.253Z`，完成于 `08:51:22.397Z`（北京时间 16:51:22）。本次读取的 [heading-events.jsonl](heading-events.jsonl) 已追加至 28 条、31691 字节，SHA-256 为 `6bcb24a22720c81b692ee629694a695daf99140f3329b545a953b24ce24de591`；前述 20 条快照及两轮失败记录继续保留为历史。

- 仍为 12 段、9 候选、6 writable、3 context；R1/R2 metadata 摘要与前两轮一致，run 内 `documentId` 一致。
- 6 个 writable（索引 0、1、2、3、4、9）的规范化指纹全部稳定，context 8、10 也稳定。只有 context 11 的规范化指纹发生漂移；`selection`、`revision` 摘要仍变化。
- 差异摘要报告 context 11 与整体 `revision` 两条差异；context 11 的首差定位在 `/word/document.xml` 的 `w:document/w:body/w:sectPr` 属性，前后分类均为长度 8 的 `hex8`。主操作者已确认该属性为 `w:rsidSect`。原始日志自身将属性名记为 `other`，附 `unknownName` 长度 75 与哈希 `a2c855a87a6e4ee886c49ffe6106b064c8f2ebb0bfed06cb3ac067d214460f0c`；“rsidSect”确认与原始日志摘要的来源在结构化记录中分别保留。
- `rawOnlyDrift` 列出这 6 个 writable，说明规范化指纹稳定时，原始 OOXML 摘要仍可能变化。`changedParagraphs: []` 不作为完整 OOXML 不变证明。差异上限仍为 3，首差定位也不证明该 context 内不存在后续差异。
- 完成结果仍为 `readonly-drift`、`acceptancePassed: false`，S1 未执行。本轮改善了 writable 快照稳定性，**没有形成标题应用、恢复或整组原生验收通过结果**。

## 追加记录 2：修复代理三文件冻结与静态结果（2026-11-29）

以下测试结果来源于**修复代理本轮完成回报，经主代理转述**，不是独立归档报告。本归档没有重跑测试；主代理随后会另做完整静态归档。

| 协作回报项目 | 结果 | 证据性质 |
| --- | --- | --- |
| helper 专项 | 159/159 | 静态测试回报 |
| adapter 专项 | 33/33 | 静态测试回报 |
| 合计 | 192/192 | 定向静态测试，非原生证据 |
| typecheck | 通过 | 静态检查回报 |
| 限定三文件 Prettier | 通过 | 静态检查回报 |
| diff-check | 通过 | 静态检查回报 |

本归档只读核对了以下三文件当前 SHA-256，均与主代理提供的冻结值一致；**哈希匹配只证明本次读取时文件身份一致，不证明原生功能通过**。

| 冻结文件 | SHA-256 |
| --- | --- |
| `src/adapters/office/heading-ooxml.ts` | `4E9EE59741107A9E1381751DF5C7DEE91FB21F1866AB5BB9CF8C13657ECA89AC` |
| `src/adapters/office/heading-ooxml.test.ts` | `CB8598752A425459D91FD9B836E9704949E1A8E33981742C25CD8B85354B8F1C` |
| `src/adapters/office/document-styles.test.ts` | `01D818719D97720720C70D2D85ABB9A437597138C3498984AF2D14C8AA5E5002` |

第三轮诊断仍未通过的原生状态、既有 WPS 障碍和未保存样本保护记录均继续有效；192 项静态通过不覆盖这些原生缺口。

## 追加记录 3：第四轮只读比较未复现漂移（2026-11-29）

第四轮独立 run 为 `heading-1a2e83d1-0508-48d5-8576-7c938f9cc4dd`，claim 于 `2026-11-29T09:01:54.423Z`，完成于 `09:01:55.561Z`（北京时间 17:01:55）。本次读取的 [heading-events.jsonl](heading-events.jsonl) 为 38 条、43416 字节，SHA-256 为 `984e56f722090440c3df0560a8634f75b54281d46164f0472bb8019c36956690`；此前各次快照记录保留。

| 比较 | 事件时间（UTC） | equal | differences |
| --- | --- | --- | --- |
| R1-to-R2 | `09:01:55.127Z` | `true` | `[]` |
| R2-to-S1 | `09:01:55.480Z` | `true` | `[]` |

R1、R2、S1 分别采于 `09:01:54.766Z`、`09:01:55.095Z`、`09:01:55.439Z`，三个阶段均为 `readonly: true`，S1 阶段名为 `S1-strict`。三阶段的 12 段 metadata、6 writable 与 3 context 规范化指纹、`documentId`、`selection`、`revision` 摘要保持一致。两个比较仍记录 `rawOnlyDrift: [0,1,2,3,4,9]`，不能把规范化比较一致写成原始 OOXML 字节完全一致。

本轮完成结果为 **`outcome: not-reproduced`、`acceptancePassed: false`**，表示在这次只读快照比较中没有复现此前漂移。`S1-strict` 也是只读检查；本轮没有执行标题应用或恢复，因此不提升为标题功能通过、整组原生验收通过或 WPS 障碍解除。

## 追加记录 4：临时 App/Vite 插桩精确还原记录（2026-11-29）

[instrumentation-restored.json](instrumentation-restored.json) 记录还原时间为 `2026-11-29T17:03:34.3825019+08:00`，`exactOriginalHashesRestored: true`、`beforeProductApply: true`。该记录文件的 SHA-256 为 `c6e21a0a0ccb0e49bcd4ff841c45feae12bc15e9c784abb7e613c1a189620fb1`。

本归档子任务只读核验该记录与原始 `instrumentation.json` 的基线字段，并直接计算当前文件哈希；结果均一致：

| 文件 | 原始基线、还原记录和本次只读计算一致的 SHA-256 |
| --- | --- |
| `src/ui/App.tsx` | `13A9C5F0D74954F4341434482FD9AF7331CC1ED95EB8BE20B89013683AAB0061` |
| `vite.config.ts` | `D30679DBE17D277F8BA2B331AE262A3A5AE77414F778A3E37C3132B4210DB8BD` |

这证明本次核验时上述两个文件已与插桩前身份一致；`beforeProductApply` 是还原记录提供的时序声明，不是新的原生应用通过证据。本归档子任务没有执行还原、产品应用、服务或 UI 操作，也未写入源事件或其他文件。
