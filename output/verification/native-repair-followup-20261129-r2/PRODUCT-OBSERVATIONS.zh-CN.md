# 普通产品入口原生观察（2026-11-29）

本文件由主操作者记录真实 Windows UI 操作，不把自动测试或只读快照稳定性当作功能验收通过。仅使用隔离样本，未打开或修改用户工作文件。

## Word 第一轮普通产品操作

- 宿主窗口最初为 `format-case-complex - 兼容性模式 - Word`，返回普通产品页后已移除临时诊断入口和报告中间件。精确还原见 [instrumentation-restored.json](instrumentation-restored.json)。
- 第四次只读诊断的 R1→R2、R2→S1 均 `equal:true`；该入口始终 `acceptancePassed:false`，没有应用或恢复操作。
- 普通产品“统一全文标题样式”实际预览：全文 12 段，一级／二级／三级各 1，已有标题 1，列表／表格跳过 2。先点击“先不做”，界面返回功能列表，正文与导航未见变化。
- 重新点击功能并展开三条明细：第 1 段 Normal→Heading1；第 2 段 Normal→Heading2；第 3 段 Normal→Heading3，原文对应固定样本。
- 实际点击“确认统一标题样式”后，界面提示“标题样式可能已部分修改，读回核对未通过。请检查全文，并使用 Word 原生撤销。”没有成功恢复凭证，导航中未出现这三条新增标题。
- 该提示的 catch 同时包住首目标写前检查、原生插入／sync 和最终核验，**不能仅凭提示认定已发生写入，或认定失败确实在写后读回**。
- 随后以 Word 原生 F12 另存为新证据 [word-apply-readback-failed-1707.docx](word-apply-readback-failed-1707.docx)。首次遇到格式升级提示时选择取消，再勾选“保留与 Word 早期版本的兼容性”并以同一新名称保存成功；没有覆盖原夹具。窗口标题变为新副本名称并显示兼容模式。
- 保存包只读分析与最新 S1 对照：12 段文本一致；6 个 writable 的显式原样式及 pPr 存在性一致，未见新增三个标题样式落盘。保存时的宿主归一化不能全部归因于产品操作，也不能据此放宽结构保护。

本轮结论：预览及取消已执行；确认失败已保留现场。应用、恢复、保存生命周期和完整结构保留仍未通过，下一步先用有界阶段诊断定位原始错误。

## Excel 后续操作准备

根操作者已激活 `OfficeHelper-Sample - Excel`，在普通产品“全部功能→批量合并与数据检查”打开批量工具并点击文件选择。当前导入对话框位于隔离 `output/s1-boundary-r3-limits-20261129` 目录；截至本条记录尚未选择或导入 schema 文件，不能记作该组通过。

## WPS 保留状态

沿用 [README.md](README.md) 和 [observations.json](observations.json) 的实际跨进程窗口障碍记录；没有继续重试，没有保存或关闭含未知修改的旧样本，也没有关闭或绕过安全设置。

## Word 临时阶段诊断复现（本轮追加）

- 重新以 Word 原生打开固定 `format-case-complex.docx`，新窗口为兼容模式；启动已安装的开发版办公小帮手。未保存覆盖原夹具，也未触碰之前的失败证据副本。
- 第一次普通预览仍显示12段、一级/二级/三级各1、已有标题1、列表/表格跳过2；确认后提示文档内容或选中范围变化，未进入成功状态。
- 不编辑正文，再次预览后确认，临时DEV阶段摘要实际显示：`phase=final-assert paragraphIndex=null insertQueued=true insertSyncCompleted=true code=STALE_SELECTION errorLocation=absent`。
- 这次证据将失败定位为原生insert同步完成后的最终断言；仍不能凭此宣称标题已正确应用或结构完整保留，导航也未出现三个新增标题。下一步窄化最终断言的差异原因，不放宽保护。
- 临时诊断仅在两个限定源码文件内，备份和冻结报告见 `../heading-write-dev-diagnostic-20261129-1755/`。该代码尚待精确撤销。

## Word 第二轮有界差异诊断（2026-11-29）

- 在同一隔离夹具窗口，通过普通产品“统一全文标题”重新预览并确认；预览仍为12段、三级各1、已有标题1、列表/表格跳过2。
- 实际警报：`phase=final-assert paragraphIndex=null insertQueued=true insertSyncCompleted=true code=STALE_SELECTION errorLocation=absent`。
- `[DEV heading-final]` 实测：`firstField=documentParagraphs.style`、`firstParagraphIndex=0`、`documentIdEqual=true`、`expectedCount=12`、`actualCount=12`、`textEqual=true`、`listEqual=true`、`tableEqual=true`。
- 三个目标分别为索引0/1/2，预期Heading1/Heading2/Heading3，实际均Normal；`readback=writable`、`originMatchesPlanned=false`、`originUnchanged=true`，`omittedTargets=0`。
- 由此可确认三次原生插入同步后，目标样式及目标段原始属性仍未按计划变化；失败不是段数、文本、列表、表格或文档身份差异。最终断言及结构保护未放宽。未保存覆盖原夹具，也未宣告应用或恢复通过。
- 诊断冻结证据见 `../heading-write-dev-diagnostic-stage2-20261129-1800/frozen-report.json`。下一步修复原生段落属性写入方式后重新验收。