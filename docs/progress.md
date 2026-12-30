# 项目进度与续开发入口

更新于 2026-12-31（Asia/Shanghai，验收记录使用 2026-12-30 UTC）。当前分支 `v0.3.3`，版本元数据 `0.3.3`。**本地验收和打包已完成，尚未对外发布。** 范围为 WPS 文字／表格侧栏和 Windows 本机离线文件工具。旧四宿主记录保留历史范围。

## v0.3.3 本地交付

当前 r15 候选的冻结源码为 `818d6f3821f8eeb4ef343e9fb3885047baa7c473`，ZIP 43,935,980 字节，SHA-256 `53d0754b771cc03ba2429c5ef9ccf3e4ebdc72bd7ddf58c8af5a4b51883b8fd3`，build-info 时间 `2026-12-30T04:01:48.582Z`。r14 原包完整保留于 `output/verification/release-0.3.3-r14/preserved-candidate/`；说明文档提交与冻结构建源码身份分开记录，本次文档同步不再升版或重封包。

- **工程和产物核验通过。** 103 个文件共 3,226 项单测、类型检查、构建、格式和 3 项校验器回归通过。最终复跑 66 项便携测试、51 个 WinPS 隔离场景及 345 条断言通过。726 个构建输入、232 个站点文件、250 个包文件和 13 项历史产物已核对。固定端口两模式的 50 项 HTTP 检查使用控制器替身。原生结果另行实测。
- **核对修复的影响范围。** 40 项检查确认 r14 与 r15 只有 Launcher、控制器和 build-info 变化，247 个其余文件逐字节相同，包含全部 232 个站点文件。r14 的正常停止失败保留原件。r15 正式控制器成功恢复已重排的真实旧挂载。后续故障测试中两条新挂载也确实发生属性重排，第一次停止即正确清理。
- **r15 双宿主重开及清理通过 23 项独立复核。** 全部 26 张原截图和 11 份状态支持 Writer／Sheet 正常关闭后由新宿主正确连接、Stop、再 Start 及正常 X。恢复、最终 Stop／X 后自有挂载不存在、`ownership.wps=null`、运行时记录为 null，自有 Node 退出、端口释放，任务根目录直接／递归文件与目录枚举均空无错；ownership 文件及根目录本身保留。恢复时原有 9 个 WPS／ET 身份在，后续 CEF 6776 自然退出，其余 8 个及最终 Sheet 身份保留。禁用合成节点全程保持，不外推真实第三方插件运行兼容。
- **r15 Writer 代表保存回读通过 15 项。** 四段原文保持，仅第三段 20 个 Unicode 文本字符有效粗体 false→true（含两个空格；WPS 选区计数 18），其他 9 份样本字节不变，保存关闭重开后粗体可见保留。目标段落标记也带直接粗体，原生保存增加／重写 OOXML 结构，没有本轮仅保存对照，不承诺全部格式／字节等价或重开后磁盘哈希相同。Sheet 重开正确连接，单格 D3 公式 `=B3*C3`／值 30 保留，未重做两格合计。
- **输入保护按实际操作范围通过。** 沿用 r14 真实双宿主输入和目标切换、取消恢复、未保存的 A1=8、局部失败期间合计和重试证据。r15 复测受影响路径，未重跑整个矩阵。切换目标后需确认选区并重新点击命令框。
- **物理断网冷启动 7/7。** 本机断网后启动冻结包，在全新 Edge 配置完成三组 OCR、6 个懒加载模块、13 项功能和 14 份下载回读。页面与工作线程的 38 个 HTTP 响应均匹配包内资源，外网请求为 0。功能完成和服务停止均早于复网。见[断网报告](../output/verification/release-0.3.3-completion-r15-20261230/offline-preparation/physical-success-review/acceptance.md)。
- **实际故障后恢复。** 中断千页任务的自有 PowerShell 后，WPS 进程和任务保留，下一次请求收到 503。测试人员协助隐藏的私有 WPS 正常退出，启动器重试后自动回收。重启后 7 次请求均成功，覆盖四类原生输出、页码回导、故障重试和在途停止。两份千页 PDF 逐页匹配，末态无自有进程、任务子项、挂载或监听。见[故障复核](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/recovery.md)。
- **已知限制。** 默认 120 秒超时及特定 COM 异常以隔离方式验证。隐藏实例未必能从界面关闭，未知记录可能持续阻断 WPS 自动处理。可保留记录并改用内置工具，复核版式。普通版 WPS 12.1.0.30321 和专用 Edge 的结果不能外推所有环境。

交付目录为 `output/portable/`，含 ZIP 及同名 `.zip.sha256`。r15 本地证据在 `output/verification/release-0.3.3-completion-r15-20261230/`，归档 r14 证据在 `output/verification/release-0.3.3-completion-20261230/`。详见[发布说明](release-v0.3.3.md)、[实机验收表](v0.3.3-acceptance.md)、[本轮执行清单](release-checklist-v0.3.3.md)和[版本路线图](version-roadmap.md)。

以下为历史记录。

## 2026-12-14 阶段二继续开发

用户已确定当前阶段不安排五人用户试用、产品自动更新、商店发布和大模型接入，继续处理其余功能和验收工作。

- **一阶段仍未完成并由阶段二继续承接。** 当前台账记有 15 项开放子项。四种文字／表格宿主完整实测、严格 DOCX／XLSX 文件生命周期和完整便携流程继续开放。自动化测试结果不代替这些验收。
- **XLSX 错误值与文本往返边界已补齐。** 导入前扫描所选范围并报告错误单元格坐标及已知错误值，最多列出 20 项，同时报告完整总数；范围外错误不阻断导入。新增共享字符串、inline string、字面 XML 实体、SpreadsheetML 转义和控制字符回归，覆盖 `serializeSheetBatchXlsx` 导出后再次导入的文本保留。
- **记录检查的缺列状态已防止静默改写。** 已选判重列或必填列因移除来源、套用方案等原因不在当前批次时，暂停检查并提示缺失项；保留缺失选择供用户取消或恢复来源，列重排仍按列名映射。
- **标书材料解析与批次拒绝状态已补测。** DOCX 正文 XML 使用有界解压，不能只依赖 ZIP 声明大小；保留每份文件 10 MB、正文 XML 5 MB、文本 200,000 字符和最多 10 份材料限制。React 回归确认一批文件中后续文件无效时拒绝整批并保留既有材料。
- **DOCX 复杂文字字体映射已实现为独立显式属性。** `fontComplexScript` 对应 `w:rFonts/@w:cs`，只处理调用方明确指定的值；抽取遇到未设置或不一致时保留未解决状态。通用报告基线未指定该字体，继续保留原文。写入仍使用现有副本与原字节恢复流程，尚不代表 Office／WPS 实机通过。
- **补齐两项离线回归维护。** 表格导出测试覆盖业务列占用“来源文件”“原始记录号”及生成后缀名称时保留原值并继续消歧；验收 oracle 随实现更新。便携包核验脚本保留 0.2.2 历史说明检查，并按版本检查后续包的使用说明标题。
- **语音识别功能已从产品入口和支持模块移除。** 应用渲染回归检查确认不再显示语音输入、录音或语音包安装入口；图片／PDF 本地 OCR 工具和构建资源仍保留。
- **当前工作树交叉测试通过。** Vitest 105 个文件／4,479 项、验收快照与完整性检查 21 项、便携隔离测试 101 项通过，共 4,601 项自动检查；TypeScript、生产构建、改动源码与配置文件的 Prettier 检查、便携核验脚本 Python 语法检查及 `git diff --check` 通过。便携测试使用证书和宿主模拟，没有修改真实注册表、系统证书、宿主或端口。
- **格式检查范围记录。** 覆盖全部改动文件的 Prettier 检查对 10 个 Markdown／JSON 文件返回格式提示；相同 10 个文件在当前基线内容上也返回格式提示。
- **0.2.7 便携 ZIP 状态不变。** 既有包通过 259 项 ZIP 清单核对，SHA-256 为 `efafd3673587f61a5d9631377e4ad673e747e5439b570b4fa123fc218aa656ec`。当前工作树改动尚未重新构建进 ZIP，便携完整生命周期及四宿主完整实机验收仍未完成。

以下一阶段记录保留其原有版本和验收边界。

更新于 2026-12-08（Asia/Shanghai）。交接分支为 `codex/portable-office-window`。接续时核对实际远端提交，保留本地及并行工作区改动，尚未发布 Release。

## 2026-12-08 WPS 静态修复样本保存复开补充

[WPS 首次显示及保存复开证据](../.local/phase1-readable-candidate-wps-first-display-20261208-r1/README.zh-CN.md)现已覆盖独立工作副本的首次显示、主机保存、关闭及按精确路径重开；保存阶段由 [独立审查](../.local/phase1-readable-candidate-wps-first-display-review-20261208-r1/review.json)完成只读复核。27–29 记录 Ctrl+S、关闭目标文件、重开相同绝对路径；冻结源未动，重开后身份与保存时一致并在复读中稳定。40/40 单元格语义核对通过、公式节点为 0、F4 前导 TAB 保留；重开视觉核对 8/8，A1:J4 中 J1、F3、来源列、前导零及日期均可读，行 1 和 3 的 39 磅行高及测试换行设置保留。

严格包保全仍未通过：WPS 保存后字体树由 1 项变为 21 项且 font0 XML 改变；10 列宽全部各差 `+0.0013020833333`，没有放宽比较。25 的 preparation→working `ctimeNs` 严格身份失败原因未知并保留；后续保存后的身份稳定是分开的事实，不抵销该失败。保存前阶段的 26 结论和历史 README 内容由 [30 补充记录](../.local/phase1-readable-candidate-wps-first-display-20261208-r1/30-post-save-reopen-supplement.json)承接，不回写为早期观察。

早先打印预览绑定被拒并停止输入，是当时的有效记录；此后已重新绑定 WPS，并在 [31 预览记录](../.local/phase1-readable-candidate-wps-first-display-20261208-r1/31-print-preview-pagination.json)补录 1–3/共3页：A:E、F:H、I:J。A4 纵向、100%、无打印缩放，预览文字较小；样本无预期页数 oracle，分页验收与实物打印可读性均未判通过。本轮未打印、未导出 PDF、未改页面设置。工作件仍是静态修复样本，未绑定 fresh build 1464；新增关闭完整 S1 为 0，原 15 项仍开放，`nativeAcceptanceComplete=false`、`overallAcceptanceComplete=false`。字体树 1→21、十列宽严格 0/10（各差 `+0.0013020833333`）、preparation→working `ctimeNs` 历史严格失败及旧 F3 裁切、CRLF reader 失败继续有效。

## 2026-12-08 候选 Excel 重复导入补测，Word 与 WPS 仍阻塞

[候选重复导入与移除重加结论](../.local/phase1-current-fixes-candidate-excel-matrix-20261208-r1/conclusion.json)补入原生 Excel 中 `1464d19ac06e` production snapshot 的冻结 workflow 交互观察：从空临时批次按原 CSV → TSV 导入，五行、两业务列，trim 预览五变化；在同一文件选择框多选新 `00-new.csv` 与重复原 CSV，整个新选择被拒绝，旧两来源／五行及预览保留，确认失效、四清洗下载入口消失。重复 TSV 同样拒绝。移除原 CSV 临时引用后为 TSV 两行／两变化；重新加入 CSV 恢复原文件名标签及 TSV → CSV 顺序，再单独加入新 CSV 为三来源六行，末记录 Zed／ok。

**仍有冻结预期差异**：workflow step1 未选规则时，oracle 要求确认按钮可见，实际清洗预览及确认按钮均未出现。差异原样保留，未修改 oracle 或放宽条件。step10 只复核最终确认、四下载入口、history0／恢复禁用，未在本矩阵重复下载或逐格比较；此前另一候选运行的六份实际下载 264/264 格、30/30 检查及零差异仍有效，但不能充当本次同一事务的下载子步骤。[独立矩阵复核](../.local/phase1-current-fixes-candidate-excel-matrix-review-20261208-r1/review.json)与[采样措辞澄清](../.local/phase1-current-fixes-candidate-excel-matrix-20261208-r1/wording-clarification.json)区分原始观察和结论：离散采样前后 71 项目标文件名集合相同，不能排除采样间瞬时文件操作；AX 折叠空白也不能单独证明字段内 LF。

[本轮最终身份](../.local/phase1-current-fixes-candidate-excel-matrix-20261208-r1/final-identities.json)显示三输入、容器及 oracle 在本次观察前后九字段保持；容器／oracle 相对原基线保持。三输入相对最初冻结基线仍各为 ctime-only 严格 FAIL，其余八字段匹配，原因未知，不归因产品写入，不用本次稳定观察抵消原失败。[25 个固定引用双轮读回](../.local/phase1-current-fixes-candidate-excel-matrix-20261208-r1/evidence-readback.json)仅证明这些引用稳定；后加措辞澄清由独审另行绑定。

[Word 加载项管理页刷新观察](../.local/phase1-word-package-entry-refresh-20261208-r1/observation.json)记录 My Add-ins 刷新后仍空、完整包入口未出现；[当前窗格复核](../.local/phase1-word-package-entry-refresh-20261208-r1/current-pane-recheck.json)仍为 `word-material-long-working` 中旧 `66f555…` production pane，不能作为新候选或完整包探针 `3fb428…` 已加载。此次复核未重开管理页；所记 `apiInvoked=false` 只约束这次动作，不是全局调用审计，也不证明 SDK 不支持。完整 Word 包尚未采集。

[WPS r2 隔离副本准备](../.local/phase1-readable-candidate-wps-native-20261208-r2/preparation.json)已完成：源与工作副本同为 8,744B、SHA-256 `67f335100e22f86f974c4d1a24d23c935a3e651202a4d4762b34151838f78463`，独立文件标识，源九字段保持。该件为静态修复样本，不能代表候选 1464 实时导出。r1 准备记录缺少复制前 realPath，保留并由 r2 替代，不用于原生验收。[WPS 本次复核](../.local/phase1-readable-candidate-wps-native-20261208-r2/wps-recheck-20261208-r1.json)仍是旧 `fresh-r5-display.xlsx` 的打印模态：激活与一次关闭点击均超时，经重新绑定和刷新后仍见打印框，r2 未打开、未提交打印，首次显示尚未建立。输入超时的具体效果未知，不能外推永久故障或进程原因；[身份类型映射](../.local/phase1-readable-candidate-wps-native-20261208-r2/wps-recheck-identity-mapping.json)仅把 bytes 数值／十进制字符串作精确数量映射，其余八字段直接比较，无差异。旧 F3 裁切 FAIL 与首次 CRLF reader 回归失败继续保留。

[入口与准备独审](../.local/phase1-resumed-entry-blockers-review-20261208-r1/review.json)及[本次 WPS／Word 复核独审](../.local/phase1-wps-recheck-review-20261208-r1/review.json)均为有界磁盘核验，不能独立重现截图或替代原生首次显示。负向／错误／其他宿主及完整内存／包、SDK／bridge／owner／receipt／原生响应摘要仍未闭环。**完整 S1 新增关闭 0，原 15 项全部仍开放，fixedCandidateAcceptanceComplete=false，overallAcceptanceComplete=false。** 原进度和验收表按历史观察时点保留；本节为新增量。

## 2026-12-08 固定候选 Excel 局部原生通过，完整验收仍开放

[候选 Excel 结论](../.local/phase1-current-fixes-candidate-excel-native-20261208-r1/conclusion.json)补入已发布 `1464d19ac06e` production snapshot 的实际加载与独立重测：TSV → 原 CSV → `00-new.csv` 为三来源六行、两业务列；仅开启 trim，未开启清空纯空白，五项变化确认一次，确认本身新增下载 0。本轮不继承此前 DEV 结果。

[六份实际下载账本](../.local/phase1-current-fixes-candidate-excel-native-20261208-r1/download-ledger.json)绑定合并、清洗及变更记录的 XLSX／CSV；结论精确引用[报告目录](../.local/phase1-current-fixes-native-20261207-r1/export-review/)中六份 `candidate-20261208-*` 报告。合并及清洗各件 42/42 格、日志各件 48/48 格，合计 **264/264 格、30/30 结构及读取前后身份检查通过，差异 0**。六次均为显式下载；最终 history0、恢复 disabled，本轮未保存原工作簿。

[原基线及本轮身份](../.local/phase1-current-fixes-candidate-excel-native-20261208-r1/final-identities.json)保留三份输入相对原冻结基线仅 ctime 不同的严格 FAIL，内容 SHA 及其余八字段保持，原因未知、不归因产品改写。候选本轮开始前至结束后三输入九字段均保持；这个独立观察窗口不替换原基线、不抵消历史失败。容器与 oracle 相对原基线九字段保持。

[38 项固定引用读回](../.local/phase1-current-fixes-candidate-excel-native-20261208-r1/evidence-readback.json)全部九字段匹配；草稿 URL 重复后缀的修正记录保留，最终 URL 与目标 AX 精确相符。局部通过仅覆盖本次来源顺序、合并、trim、确认及六份导出；候选的重复拒绝、移除重加、负向／错误／其他宿主矩阵尚未验证，全部内存／包及 SDK／bridge／owner／receipt／原生响应摘要仍未闭环。**完整 S1 新增关闭 0，原 15 项仍开放，fixedCandidateAcceptanceComplete=false，overallAcceptanceComplete=false。**

## 2026-12-08 Excel DEV 接续完成：六份导出通过，三来源严格身份仍失败

[Excel DEV 接续结论](../.local/phase1-current-fixes-excel-continuation-20261208-r1/conclusion.json)已补齐此前文件框之后的流程：用户提交原 CSV 后，重加为两来源五行；单独加入 `00-new.csv` 后为三来源六行、两业务列，来源顺序 TSV → 原 CSV → 新 CSV，五项 trim 变化保持。[清洗确认](../.local/phase1-current-fixes-excel-continuation-20261208-r1/excel-23-cleaning-confirmed.json)出现四个下载按钮，确认本身新增下载 0；四按钮分别点击，未重复确认。

[六份实际下载账本](../.local/phase1-current-fixes-excel-continuation-20261208-r1/final-download-ledger.json)绑定合并、清洗结果及逐项变更记录的 XLSX／CSV。两份合并各 42/42 格、两份清洗各 42/42 格、两份日志各 48/48 格，合计 **264/264 格、30/30 结构及读取前后身份检查通过，差异 0**；六份逐格报告由结论精确引用并经 root 读回。原始字段内 LF／首尾空格、清洗后 LF、空业务记录、真实文件名和原始记录号均符合原冻结 oracle；XLSX 记录号保持数值，CSV 保持十进制文本。[最终可见状态](../.local/phase1-current-fixes-excel-continuation-20261208-r1/excel-24-final-state.json)为 history0、恢复 disabled。

[原基线最终九字段](../.local/phase1-current-fixes-excel-continuation-20261208-r1/final-identities.json)仍要求 ctime：原 CSV 的 ctimeNs 从 `1796652149290332000` 变为 `1796659625575426900`，TSV 从 `1796652149291330300` 变为 `1796654320060954700`，新 CSV 从 `1796652149291836400` 变为 `1796659911301596200`。三件其余八字段及内容 SHA 保持，但均为严格 FAIL、原因未知；不归因产品改写，不豁免／重锁／重建基线，两轮当前稳定复读不抵消失败。容器与 oracle 九字段保持。

[本次证据读回](../.local/phase1-current-fixes-excel-continuation-20261208-r1/evidence-readback.json)固定 27 个引用文件。旧 pending、partial 与 published-outcome 保留各自观察时点原文；本轮始终在原 DEV 窗格，不能继承为已发布 `1464d19ac06e` 候选 Excel 原生通过。**完整 S1 新增关闭 0，原 15 项仍开放，fixedCandidateAcceptanceComplete=false，overallAcceptanceComplete=false。**

## 2026-12-07 新修复候选已发布：Word 局部回归通过，Excel 仍待接续

新修复候选 `1464d19ac06e53eeb2813c3d07a6fa1a677508f4d2b51aa415fc101fd0b8490d` 已从原封存包实际发布，并完成独立的 current 指针切换；snapshot manifest SHA-256 为 `685a2112b376a4893207838ca7002a4c7c1d7f10a6d7b7bac8d6bc521af0283d`。[apply 独立复核](../.local/phase1-current-fixes-apply-independent-review-20261207-r1/review-result.json) **14/14** 通过，实际进程 exit0、50 条连续收据与成功 stdout 一致，新增 13 个文件与包／部署清单相符；原针在 apply 阶段保持。[switch 独立复核](../.local/phase1-current-fixes-switch-independent-review-20261207-r1/review-result-final.json) **15/15** 通过，实际进程 exit0、8 条连续收据匹配，current 已有意替换为新针；两个 origin 保存的新针均 297B、SHA-256 `a94d29850ac097f3c37dedfc836fe7c17a710d827d78ba3ae5aebe10d9b8818c`。switch 首轮审查脚本误用 apply 收据字段产生的两项失败与修正依据全部保留。

[HTTP／HTTPS 资源读回](../.local/phase1-current-fixes-http-readback-20261207-r3/http-resource-readback.json) **26/26** 通过，两个 origin 各 13 个文件均核对完整长度及 SHA-256，采用正常 TLS／主机名验证；[离线独立复核](../.local/phase1-current-fixes-http-independent-review-20261207-r1/http-independent-review.json) **129/129**，其中 8 个 SRI 响应独立重算 SHA-384 通过。首轮 PowerShell 7.7 的响应 URI 属性不兼容失败保留：报告含 0 条 response 记录，但已有 1 份下载文件；r2 driver 只适配实际运行时的 URI 属性并拒绝 null，未放宽原 origin、长度、摘要或 TLS 要求。WindowsPowerShell 未签名拒绝未绕过，原尝试仅有工具输出、没有独立报告目录。离线审查未独立联网复现握手，不能据此声称已绑定原生 response SHA、证书链或 SDK。

[Word 新候选原生结论](../.local/phase1-current-fixes-candidate-native-20261207-r1/word-conclusion.json)记录普通链接正例→反例→正例：三个不同 document-id，均为同一构建及 runId，观察器 ready、文档 complete；模块／样式事件依次 load／error／load，正例运行与 CSS 标记正确，反例模块未执行、CSS 值为空。第一轮实际 DEV 普通入口没有可选 round=1，按真实 URL 留存，未重写记录。随后普通链接进入 production snapshot，展开详情显示完整新构建 ID；manifest 绑定来自 DEV 入口和封存／发布资料，详情本身没有显示 manifest SHA。

在这个新 snapshot 中独立执行六段 BID 回归：表单仅 P1／P2 入选，完整原文及段内 UTF-16 偏移为 [0,18)／[0,61)，P3—P6 四个负控排除；预览和结果均为 2 待人工核对、0 找到、0 缺失，未导入材料。表单→预览→结果→历史四阶段宿主正文均精确等于固定 315 UTF-16 输入；恢复按钮 disabled，历史从 0 到 1，仅有检查标书要求。[原基线至最终九字段](../.local/phase1-current-fixes-candidate-native-20261207-r1/word-final-identities.json)包含 ctime 全部精确保持，未保存工作件、未重建基线。结果仅覆盖所观察 Word 窗格与该六段样例，不替代完整 BID 矩阵、材料导入、完整内存／DOCX 包保持或 SDK／bridge／owner／receipt 绑定。

Excel 仍属于此前当前 DEV 回归。[无遮挡后的有界尝试](../.local/phase1-current-fixes-candidate-native-20261207-r1/excel-unoccluded-open-attempt.json)仍因“打开”按钮归属 msedgewebview2.exe、与可绑定 Excel 窗口不一致而失败；[最新观察](../.local/phase1-current-fixes-candidate-native-20261207-r1/excel-pending-manual-state.json)已将原文件框置前，文件名仍为 `原始,名单.csv`，没有成功提交或重复点击。重加 CSV、单独加入新文件、最终六行及四种清洗下载仍未执行，需手动单击现有文件框的“打开”后接续。原 TSV ctime-only 严格身份 FAIL、原因未知继续保留，不能由重新读回稳定抵消；DEV 结果不继承为新候选 Excel 通过。

封存候选内 preparedOnly／published=false／nativeLoaded=false 等字段保留其准备时点原值，后续事实由上述外部证据补录。**本次完整 S1 新增关闭 0，原 15 项仍开放，fixedCandidateAcceptanceComplete=false，overallAcceptanceComplete=false。** 更早“未发布／未加载／未执行”等历史描述按各自观察时点解释，原失败、全部历史正文和原 S1 行保持。

## 2026-12-07 当前 DEV 回归：Word 样例通过，Excel 仍未完成

[Word 否定宾语从句原生回归](../.local/phase1-current-fixes-native-20261207-r1/word-conclusion.json)已完成表单、预览与只读报告：六段固定输入仅 P1／P2 入选，完整原文及 UTF-16 偏移分别为 [0,18)／[0,61)，P3—P6 四个负控排除；报告为 2 待人工核对、0 找到、0 缺失。三阶段正文均为同一 315 UTF-16，工作件九字段精确保持。[独立复核](../.local/phase1-current-fixes-native-20261207-r1/independent-review/result-final.json)有界 18/18 检查通过，前两次审计失败保留；范围仅本次当前 DEV 样例，不是新版固定候选或完整 BID 通过。

[Excel 部分结果](../.local/phase1-current-fixes-native-20261207-r1/excel-partial-conclusion.json)支持 CSV＋TSV 两来源五行的真实文件名、逻辑记录号、空记录及字段内 LF；实际下载的初始合并、trim 清洗结果、五项变更记录分别经[36/36](../.local/phase1-current-fixes-native-20261207-r1/export-review/initial-merged-xlsx.json)、[36/36](../.local/phase1-current-fixes-native-20261207-r1/export-review/initial-cleaned-xlsx.json)、[48/48](../.local/phase1-current-fixes-native-20261207-r1/export-review/initial-cleaning-log-xlsx.json)逐格核对。一次多选新文件＋重复 CSV 整批拒绝，重复 TSV 同样拒绝；两次均保持原两来源五行、trim 与五项预览，并使清洗确认失效。页面移除 CSV 后仅 TSV 两行，未删除源文件。

重加 CSV 仍停在已填文件名的原生“打开”框：工具报告对话框属 msedgewebview2.exe，与可绑定 Excel 窗口不一致；[有界当前 DEV／对话框记录](../.local/phase1-current-fixes-native-20261207-r1/excel-19-pending-dialog-scoped.json)未记成功提交。重加、新文件单独加入、最终六行及四种清洗下载尚未执行。[原冻结基线核对](../.local/phase1-current-fixes-native-20261207-r1/excel-pending-dialog-identities.json)中容器、原 CSV 与新 CSV 九字段保持，TSV 仅 ctimeNs 从 1796652149291330300 变为 1796654320060954700，内容 SHA 与其余八绑定字段不变；严格身份 FAIL、原因未知，独立 Node 进程复读确认，不重建基线或豁免。**本次完整 S1 新增关闭 0，原 15 项仍开放，overallAcceptanceComplete=false。**

## 2026-12-07 模板接续：真实保存复开完成，字体与布局仍失败

[真实 Downloads R3 结论](../.local/phase1-word-template-resumed-native-20261207-r1/conclusion.json)现已补齐：Word 可编辑打开后 F12 另存，关闭并确认窗口缺席，再按保存件完整路径复开，完成两页打印预览，未提交打印。[独立比较](../.local/phase1-word-template-resumed-native-20261207-r1/independent-save-audit/attempt-01/findings.zh-CN.md)确认 21 段文字及全部空白、五个目标直接属性、页面几何局部通过；完整段落、节、页脚、样式、绘图和严格包保持仍 FAIL。默认／偶数页脚按关系语义对应，不能按同名部件误报页码交换。

[Word 原生字体替换](../.local/phase1-word-template-resumed-native-20261207-r1/font-substitution-native.json)逐项明确方正小标宋简体、仿宋_GB2312、楷体_GB2312 缺失，均以微软雅黑显示和打印；设置已取消，未永久转换。预览仍见签发人第三字换行、主标题三行、页码说明独占第二页，布局 FAIL，未证明全部原因仅为字体。[最终身份](../.local/phase1-word-template-resumed-native-20261207-r1/final-identities.json)中源基线→最终仅 ctimeNs 改变，严格 FAIL、原因未知，不豁免或归因产品写入；保存件首次→最终九字段精确相同。源件其余八字段及内容哈希保持，新读取窗口稳定不能抵消这一历史失败。

完整包探针注册核对正确，但原窗口与[普通启动后的新空白窗口](../.local/phase1-word-template-resumed-native-20261207-r1/probe-fresh-window-entry.json)均只枚举四个旧项；这不是完整重启。入口未打开、API 未调用、完整包未采集，未关闭无关窗口。历史“未执行”保留为当时记录；当前源码修复未由此绑定新原生候选。**本次完整 S1 新增关闭 0，原 15 项仍开放，`overallAcceptanceComplete=false`；独立审计 `overallAcceptancePassed=false`。**

## 2026-12-07 继续实现：修复投标否定从句漏检与 CSV／TSV 来源歧义

修复[投标候选提取](../src/features/bid-checklist/analyze.ts)：`投标人必须说明无需提供授权书的原因。`、`The bidder must confirm that no further permits are required.` 等明确说明义务不再被宾语中的豁免误删。例外限于肯定主句及明确的宾语连接；“不要求确认”和“需要说明情况的投标人无需提交”等主句豁免仍排除。新增编号、CRLF、Unicode、完整原文／UTF-16 偏移及只读报告回归，相关 7 个测试文件 **65/65** 通过；提取仍是有界启发式候选，需人工核对。

修复[CSV／TSV 解析](../src/features/sheet-batch/delimited.ts)及[导入入口](../src/ui/SheetBatchTool.tsx)：以真实 `file.name` 写入 `provenance.sourceFile`，显示别名单独保留，导出／清洗／变更日志／判重定位不再将 `(2)` 别名当成原文件名。同名实际来源按既有规则拒绝，当前批次保持，移除后可重新加入；导入开始时清除清洗确认仍按原有行为。相关 6 个测试文件 **128/128** 通过，验证为纯函数链与代码审查，不计作 DOM／原生宿主验收。

两项修复合入当前工作区后，`npm test -- --reporter=dot` **70 个文件、2918/2918** 通过，`npm run typecheck -- --pretty false` 通过。原生 Word 激活故障仍见下节，尚未获得完整包采集或模板保存／关闭／复开的新结果；未将源码通过外推为已加载的固定宿主候选通过。原 15 项 S1 及整体仍未完成，既有历史失败与封存保持。

## 2026-12-07 继续实现：独立 Word 完整包采集入口已接入

新增[独立完整包采集工具](word-package-probe.md)：显式点击后仅调用 `getFileAsync(Compressed)`、顺序分片读取及关闭，不加载普通 App，也不在页面连接时读取正文／选区。完成 64 MiB／1024 片限制、完整性检查、失败无部分包下载、只含固定字段的调用记录、SHA-256 及一页一次采集。核心、会话和页面边界 **88/88** 测试、项目类型检查与官方 Office 清单校验通过。固定 r2 构建已生成，HTTPS 回读 HTML／JS 与构建字节相同；独立 Word-only、`ReadAllDocument` 清单已注册，其他开发入口保持。详见[构建与 HTTP 回读](../.local/word-package-probe-build-20261207-r2/http-readback.json)及[实际注册记录](../.local/word-package-probe-build-20261207-r2/registration.json)。r1 缺 tsconfig 来源绑定，保留但不用于实测。

模板真实 Downloads R3 的新 Word 保存链未执行：Word 窗口激活失败，重新枚举并绑定后仍报 `failed to activate captured window`，依操作规范停止该 UI 分支。未输入模板路径、未打开该件、未保存；[本轮失败记录](../.local/phase1-remaining-template-save-native-20261207-r1/native-ui-block.json)与前后源身份均已保留，九字段精确一致。完整包入口尚未在 Word 点击采集，不能将代码、注册或 HTTPS 通过计作原生采集／保存通过。后续需恢复 Word 控制，继续实际完整包观察及模板保存、关闭、路径复开。原 15 项 S1 及整体仍未完成；既有 checkpoint／seal 仍仅绑定各自历史窗口。

## 2026-12-07 接续增量：拒绝矩阵、Word 键盘与 schema 原生保存链已归档

中断处的记录已接续收尾；本次完成源清单、独立审计和真实 schema 输出的 Excel 另存／关闭／复开／全三页预览。**完整 S1 新增关闭 0，原始 15 项仍开放，`overallAcceptanceComplete=false`。** 下接 r6 累计增量一次，原 H1／导语、原首 H2 后全部历史字节和 15 行状态保留；历史“尚未纳入／未执行”按当时的文件和观察范围解释。

- [N1 与 Word 独立复核](../.local/phase1-resumed-evidence-review-20261207-r2/README.zh-CN.md)确认 R02—R19 共 **18 案、327/327 检查、1782/1782 显示位置保持**；额外同源歧义案 **29/29、99/99**，保留其非零确认及四下载入口。N1 的 19 业务输入 before→after→该审计当前九字段（含真实 bigint ctimeNs）全部精确一致。R12 旧短错误／当前完整错误、早期无效点击、同源 Date／Notes 与实际 Created／Formula 差异均保留，没有修改冻结答案。99 AX 字符串不证明 raw 类型或全部内存。
- Word 稳定 07→09→11 字号按钮从放大到还原再回初态，正文 11 份均同一 **645 UTF-16**，完整表单 **60 行／8 控件**保持，history 为 2。实际 Tab／Space 与焦点环取原聊天工具历史；AX 仍报告 view_9，08／10 即时旧态保留，不冒充 DOM 焦点或完整文档包保护。[外置源清单](../.local/phase1-continuation-source-seal-20261207-r2/README.zh-CN.md)已固定 **299 N1＋11 Word＝310 原始文件**，manifest 共 324 项，全部初读／回读通过；原目录没加内部 seal，不追认过去封存时点。外置 seal **2566B／SHA `2a33ab46eda188eb547f0434fed8d78649adce31fc5a75650a69312055c3acf4`**。
- [新 schema 原生链](../.local/phase1-continuation-native-20261207-r2/README.zh-CN.md)使用真实 `合并结果 (20).xlsx`（9646B／SHA `8d3051e8b5be284bee967dbbb57b3ffce856c6404871673f68cafffda523b5fb`），本轮未见保护视图／修复提示，普通 F12 存成新文件 `office-helper-schema-native-excel-20261207-r1.xlsx`（9640B／SHA `87f0d773f118a6c227334b8bf5d122cc2afa0ade799fae2efb26e3ebceda744c`）。关闭后按完整路径重开，**99/99 地址／显示字符串相同**；默认 A4 纵向、正常边距、无缩放共三页，依次 A–D／E–G／H–K，已检查换行、长字面文本及末来源记录，未提交打印／导出 PDF。Esc 返回、Ctrl+W 后最终目标窗口缺席，关闭过渡和捕获错误均原样记录。该新链不追认旧三份保护视图副本的未执行保存链及身份失败。
- [独立文件审计](../.local/phase1-schema-native-saveas-independent-audit-20261207-r2/README.md)确认原件／保存件各 **99/99 原值与类型**、三个日期十字段和 LF／TAB／空格精确，15 显式空串、8 缺映射无节点及 0 公式保持；198 派生显示记录追溯真实树。全 99 有效字体树保持；新增宋体 9 只被 phoneticPr 引用。**字体集合严格不等、11 列宽各精确 -9/256、九 ZIP 成员改变／新增，整包严格保持 FAIL**，未加容差或盲改生成器。独立 seal **14361B／SHA `94b03f5a68f23d07db9c561126d635eb1822f051df355ce1641afa036b4ff488`**，27 固定 payload 回读精确；初次 null AX 脚本中断与更正保留。
- 原输出本轮 ctimeNs 从 `1796634983519351300` 变为 `1796645739592253800`，其余八字段及 SHA 保持，**严格身份 FAIL 不豁免、不归因产品改写**。保存件从另存完成到关闭及独立读取九字段全同，已存档真实保存字节。原生源包 59 payload＋8 外部引用、67 项回读相同，seal **1545B／SHA `cecbed17d70d88e58fa152822b753f2095661ffd7277465bc412dbc247385983`**。

[本轮文档整合记录](../.local/phase1-continuation-docs-integration-20261207-r2/README.zh-CN.md)给出写入前备份、完整历史后缀与 S1 行保护、r6 两份原累计片段只插入一次、链接检查及最终一次性 checkpoint 的实际结果。checkpoint 的文档／portable／readable-XLSX 核验不替代本新语义审计，也不代表一阶段通过。

后续入口仍是复杂 Word 表格／字段／目录保持与首差异归因、模板双宿主字体／分页／保存恢复、WPS 12／11 同 live 段边界、SDK／bridge／owner／receipt／内存合同、其他 XLSX 样例与严格布局、SaveCopy／PDF 实际产物及原稿保护、便携普通受信启动和重启／移动／卸载。完整范围见[验收登记最新段](phase1-acceptance-register.md)。

## 2026-12-07 增量：Excel批次／映射、Word取消及原生首开的有限结果

已补入三组已封存结果：生产Excel批次／schema源 **40**、独立审计 **72** 个payload；Word表单取消源 **14**、独立审计 **19** 个payload；Excel首开源 **14**、portable工作流独立审计 **12** 个payload。新增关闭完整S1 **0**，原始 **15项仍开放**，`overallAcceptanceComplete=false`。后接完整r5原字节保留，较早“未纳入新的Excel／尚未覆盖表单取消”等描述按其当时状态解释；本节未纳入之后新N1、sourceambiguity及键盘结果。

[Excel源](../.local/phase1-fixed-candidate-sheet-batch-native-20261207-r1/conclusion.json)与[独立审计](../.local/phase1-fixed-candidate-sheet-batch-independent-audit-20261207-r1/conclusion.json)支持七件真实下载 **491文件逻辑位置**，before／after各 **17/17** 业务检查，**196对应位置**及三对完整包／ZIP成员字节相同，新schema文件 **99/99**。源16输入的新窗口严格通过，独立最终77条literal-path记录／76实际文件按Node bigint九字段精确核验，无ctime豁免。文件层值／类型、完整日期十字段、前导零、LF、公式样文本和四来源列见[文件审计说明](../.local/phase1-fixed-candidate-sheet-batch-independent-audit-20261207-r1/README.zh-CN.md)。R01实际为typed两来源＋单picker11文件，精确max10拒绝后来源／报告／规则／非零预览1保持、确认失效及下载退出；R20在双Code草稿准备并重确认后一次加入拒绝，原确认／来源／报告／预览／下载按钮保持。**两拒绝共享跨区间的一组after下载，没有紧接R01的单独下载，不能分摊成两次独立文件结论。**

ID→ID_mapped编辑后typed退出committed，仅CSV5，确认及下载退出；显式重加入后CSV5→typed3、8行／7业务列，仍未确认。新99位置含8个缺列无XML节点；其blank表示的源码上下文、读取新输出前修订的superseded初版oracle与开发失败均已披露。24／25／26共 **249个AX表头／显示位置**核对只支持展示，不是raw类型验证；25“已加入批次”stale legend保留，来源退出按列表／按钮／报告判定，无独立pixel核验。见[schema显示投影](../.local/phase1-fixed-candidate-sheet-batch-independent-audit-20261207-r1/schema-ui-projections.json)。

[Word取消源](../.local/phase1-fixed-candidate-word-form-cancel-native-20261207-r1/conclusion.json)和[独立审计](../.local/phase1-fixed-candidate-word-form-cancel-independent-audit-20261207-r1/conclusion.json)确认04首项真实AX“已找到”及两个精确取消专用标记；稳定05a表单与标记退出，稳定06a恢复两个“待人工核对”、响应AX无Value、默认说明及未导材料，完整60表单节点与03相同。05即时AX残留旧表单、06即时AX未呈现新表单均保留，不能当作稳定结果。五阶段正文同一 **645 UTF-16**，history保持2、无新可见报告；四个原输入九字段相同，独立范围21文件。空响应不等于raw类型证明，root单次取消／无预览结果记录不等于独立完整ledger，亦无截图payload或pixel核验。见[AX与stale边界](../.local/phase1-fixed-candidate-word-form-cancel-independent-audit-20261207-r1/ui-projections.json)。这是表单取消后默认重入的补充，不替代r5材料导入／预览返回修改链，不关闭完整BID02。

[Excel原生首开源](../.local/phase1-fixed-candidate-sheet-roundtrip-native-20261207-r1/conclusion.json)与[12-payload独立审计](../.local/phase1-fixed-candidate-sheet-roundtrip-independent-audit-20261207-r1/conclusion.json)支持三条Downloads→batch→native副本完整字节链、三份受保护视图AX可读及未见存档修复提示。前两份各90坐标、log16坐标可见；日期到秒，LF／空格及部分类型不可由AX精确外推。三个打开对话框AX为null，路径仍是root视觉／动作证据。**保存、保存后关闭、保存后重开、打印预览四项全部 `NOT_EXECUTED_PROTECTED_VIEW`，保存产物0**；初始Alt+F4未证merged关闭。原Downloads历史 **3 PASS**；native-copy **0 PASS／3严格FAIL**，都只差`ctimeNs`，绝不豁免；独立新24输入或本次读取稳定不能抵消过去FAIL。见[历史身份重算](../.local/phase1-fixed-candidate-sheet-roundtrip-independent-audit-20261207-r1/historical-strict-identities.json)。

生产可见build仍为`66f555c1bbdf1e87df95d60aee2172fa37798c8a996c438c187acfdafd21b75b`；同次SDK／bridge响应字节、global owner、内部对象、raw类型／checked及全部内存样式仍未知。复杂Word保持、历史ctime FAIL、无C0与完整S1门禁继续开放。正式docs及一次性checkpoint本准备包均未执行；按[preflight](../.local/phase1-docs-integration-preflight-20261207-r1/preflight.json)将新段＋完整r5原字节放在原首H2前，H1／导语、15行与历史后缀保持。既有102输入审查是Node bigint真实ctime，不受r4旧Python创建时间字段限制；r4限制继续保留且不能用新采样反向补证。新N1／键盘应由root另建后续段，再进行最终整合。

## 2026-12-07 增量：生产 Word 两材料流程获得有限通过证据

已补入[生产原生源包](../.local/phase1-fixed-candidate-word-material-native-20261207-r1/conclusion.json)与[独立审计](../.local/phase1-fixed-candidate-word-material-native-independent-audit-20261207-r1/conclusion.json)：源 17／审计 14 个 payload 核验，审计窗口 23 项输入严格保持。新增关闭完整 S1 **0**，原始 **15 项仍开放**，`overallAcceptanceComplete=false`。后接 r4 完整原字节保留；“未纳入进行中 Word 材料”等旧语句按其当时状态解释，本节补充后续封存结果。本节不纳入新的 Excel 流程或未封存包。

12 份 AX 支持 Word 窗口 `330270` 中生产 build `66f555c1bbdf1e87df95d60aee2172fa37798c8a996c438c187acfdafd21b75b` 与已连接；旧 `LOCAL_DEV` oracle 仅为 fixture，不继承 DEV 通过。7 份表单完整候选为第 1／3 段、**16／578 UTF-16**，12 份文档文本均为同一 **645 UTF-16** 全文。见[生产身份与完整字段](../.local/phase1-fixed-candidate-word-material-native-independent-audit-20261207-r1/production-identity-and-full-candidates.json)。

alpha／beta 实际 TXT 原文／SHA 匹配 fixture，长度 **4076／64 UTF-16**；AX 支持完整长度标签、首尾 marker 及 LF／TAB 归一后的完整列表。alpha 独立 Value **3348 UTF-16** 截尾，不能证明 UI 原始 LF／TAB 逐字相同。checkbox checked 仅有 root 视觉记录，AX 没有状态属性、没有独立像素核验；最终单一来源另由报告 AX 支持。见[材料全文标签和限制](../.local/phase1-fixed-candidate-word-material-native-independent-audit-20261207-r1/material-import-full-labels-and-raw-text-limits.json)。

09→11 状态、响应、备注和材料名保持；两次预览均 **1 找到／1 缺失／0 待核**。返回修改只支持预览重开，不证明表单级取消／先不做或内部 runner 完整 ledger。最终第 1 段 `[0,16)` 已找到且仅 alpha，第 3 段 `[0,578)` 缺失且仅 beta，逐条字段匹配；长要求截短提示与人工核对／扫描范围说明保留。history 02→12 为 **1**、最终为 **2**，恢复始终 disabled。见[返回修改／两次预览](../.local/phase1-fixed-candidate-word-material-native-independent-audit-20261207-r1/return-to-edit-retention-and-two-previews.json)、[最终报告](../.local/phase1-fixed-candidate-word-material-native-independent-audit-20261207-r1/final-report-associations-text-and-history.json)。

四个输入 working／alpha／beta／oracle 的 01→14 完整身份严格相同，审计时实际读回匹配 14；无 ctime 豁免。root 未编辑／保存记录、同一 AX 文本和磁盘身份不能证明全部内存格式。3 次工具失败及恢复、即时 AX 陈旧、无独立像素／逐调用 ledger 的限制保留。全局 owner、同加载 SDK／bridge 响应 hash 绑定、复杂 Word 保持及保护视图／字体／恢复仍开放，原生宿主、固定候选、整体验收未完成。见[四输入身份](../.local/phase1-fixed-candidate-word-material-native-independent-audit-20261207-r1/strict-four-inputs-and-current-readback.json)、[失败与开放门禁](../.local/phase1-fixed-candidate-word-material-native-independent-audit-20261207-r1/operation-failures-scope-and-open-gates.json)。

r4 准备校验中的 Python 3.12 Windows ctime 实为创建时间，dev 表示也与 Node 不同；其字节／封存／历史后缀校验保持，但“严格身份”仅限当次 Python 字段采样。r5 改用主流程相同的 Node bigint 真实 ctime 等完整身份做本次 before／after 和实际读回；不能反推过去 r4 的 Node 严格通过，也不豁免历史 ctime FAIL。

## 2026-12-07 增量：模板 A/B 与复杂文档原生控制已封存，验收仍有缺口

本节仅补入已封存模板原件／r3 和复杂无 Helper 控制及其独立审计。新增关闭完整 S1 为 **0**，原始 **15 项仍开放**，`overallAcceptanceComplete=false`。后接 r3、r2、r1 的完整片段逐字节保留；旧段落“尚未加入模板结果”“待原生复核”等是各自观察时点的状态，本节补充后续事实。此后进行中的 Word 材料、新 Excel 流程未纳入本节。

模板[原生对照](../.local/phase1-template-word-original-ab-native-20261207-r1/conclusion.json)和[独立审计](../.local/phase1-template-word-original-ab-independent-audit-20261207-r1/conclusion.json)已核实 17 个源 payload、22 项审计窗口严格输入。AX 支持原件／r3 均保护视图、只读、2 页、细节 100%，概览 41%／61% 比例不同；P21 全文未丢。root 视觉记录为原件 P21 跨页、r3 整段在第 2 页两行，未独立核验像素，页码状态不能替代物理页面判断。第三签署占位字两份均换行，标题均三行，P6／P9 指令保留；09 的 pending 字段及两次工具失败不改写。见[页数／保护视图／缩放](../.local/phase1-template-word-original-ab-independent-audit-20261207-r1/native-ax-pages-protected-view-zoom.json)、[版面限制](../.local/phase1-template-word-original-ab-independent-audit-20261207-r1/visual-layout-observations-and-limits.json)。

模板原实验 **original FAIL、r3 FAIL、oldWorking PASS** 保持：前两者仅 ctime 变化仍是严格失败，原因未知；大小／SHA／mtime／birthtime／dev／ino／realPath 未变，当前实际文件匹配 14 记录也不豁免。实际字体、保存关闭按路径重开和恢复循环仍未通过，`templateFormat02Accepted=false`。见[严格身份](../.local/phase1-template-word-original-ab-independent-audit-20261207-r1/strict-input-comparison-and-current-readback.json)、[操作边界](../.local/phase1-template-word-original-ab-independent-audit-20261207-r1/operational-boundaries-and-tool-failures.json)。

复杂[原生控制](../.local/phase1-complex-native-control-20261207-r1/conclusion.json)和[独立审计](../.local/phase1-complex-native-control-independent-audit-20261207-r1/conclusion.json)核实 8 个源 payload、12 项审计窗口输入严格不变；同一 clone 窗口 `2888704` 的 03／04 AX 支持保护视图／只读、2 页、100%。保存被保护视图禁用；F12、取消、未启用保存／编辑及未打开 Helper 为 root 记录与采样 AX，相容样本不能证明全程卸载或纯 Word 因果。计划输出在 05 和审计前后均不存在，**无 C0、无 early Body OOXML／Compressed**。见[保存受阻和输出](../.local/phase1-complex-native-control-independent-audit-20261207-r1/native-open-protected-view-save-block-and-output.json)、[范围限制](../.local/phase1-complex-native-control-independent-audit-20261207-r1/operational-boundaries-and-conclusion-scope.json)。

复杂 source 严格 **PASS**，clone ctime-only 严格 **FAIL**，原因未知；实际读回匹配 05 不改写失败。历史静态磁盘首表首行 `tblPrEx/tblCellMar` **1/1** 保留，但历史 plan 与本次 01 的 dev、ctime 不同；不能外推当前原生内存节点 1/1。无 C0 可比，首次损失和唯一责任方未定位；无新鲜 Word 版本、无独立像素核验，一次工具失败保留。历史严格 **14/25**、内容 **23/28** FAIL 不变。见[身份审计](../.local/phase1-complex-native-control-independent-audit-20261207-r1/strict-input-comparison-and-current-readback.json)、[历史节点与采集缺口](../.local/phase1-complex-native-control-independent-audit-20261207-r1/historical-node-baseline-and-capture-gap.json)。原生宿主、固定候选及整体验收均未完成。

## 2026-12-07 最新增量：Excel生产候选限定回归已独立核对，剩余验收继续

**一阶段整体未完成，新增关闭完整S1为0，原15条S1与overall=false保持。** 以下按本次Excel→r2→r1顺序整合；下方r2／r1片段原文字节保留，其“进行中”“仅准备／未发布”“本节未新增Excel”等文字仅表示原记录时点，由更上方的后续证据承接。本节不加入新的Word模板结果，也不回写历史FAIL。

- **Excel生产源36payload及独立审计16payload均已封存读回。** [源包结论](../.local/phase1-fixed-candidate-excel-native-20261207-r1/conclusion.json)与[独立结论](../.local/phase1-fixed-candidate-excel-native-independent-audit-20261207-r1/conclusion.json)绑定build `66f555c1bbdf1e87df95d60aee2172fa37798c8a996c438c187acfdafd21b75b`；原生探针三个不同document ID为正→反→新正，module／CSS load→error→load，18份production AX路径与连接得到支持。
- **跨簿只读execute与同报告locate拒绝有界通过。** [只读execute](../.local/phase1-fixed-candidate-excel-native-independent-audit-20261207-r1/readonly-execute-and-A-positive.json)中B观察UTC07:35:25.046／45.446严格夹住called40.123及settled40.128；[locate](../.local/phase1-fixed-candidate-excel-native-independent-audit-20261207-r1/same-report-locate-and-A-positive.json)中B观察UTC07:41:16.180／51.153夹住called27.924及settled27.950，均为STALE_SELECTION。回A新只读预览完成；原2条finding报告／AX节点／history2保持，回A同报告定位A3／Ada，源记录无重prepare。该记录与相容AX不代替完整操作ledger或内部report对象；旧负向trace仍为refused。
- **普通A内wrap／undo仅关闭本次限定检查。** [AX状态及视觉笔记范围](../.local/phase1-fixed-candidate-excel-native-independent-audit-20261207-r1/ordinary-wrap-undo-and-observation-scope.json)支持history2→3→4、恢复disabled→enabled→disabled及应用／恢复文本。原生wrap unchecked→checked→unchecked仅root视觉记录，AX无checked状态、源包无独立PNG；审计未重看原画面。生产无延时undo入口，不能以同簿普通恢复代替跨簿receipt undo。
- **原件保护通过与内存未知分开。** [05对14／24／32完整身份对象](../.local/phase1-fixed-candidate-excel-native-independent-audit-20261207-r1/disk-samples-and-current-readback.json)中两个工作簿path／realPath及严格七字段全部精确相同，无ctime豁免；审计当时实际文件也匹配，40项输入身份前后保持。[09污染排除](../.local/phase1-fixed-candidate-excel-native-independent-audit-20261207-r1/contamination-and-memory-limits.json)明确其混入A及Word窗口／正文，不能作B单元格或target-local内存证明；B视觉记录只覆盖标题、A1:A4、Name／Ada／Ada／空，没有完整公式／格式／native selection／owner／lifetime。

继续开放跨簿 **write execute**、生产跨簿 **receipt undo**、**global identity** 与 **same-load SDK／bridge响应hash** 四门。execute始终只读，trace的 `globalActiveWorkbookIdentityVerified=false`、`countsAsAcceptancePass=false` 保持；完整S1、原生全宿主、固定候选及overall均未关闭。正式docs未由本草稿修改；整合原字节、sealed锚、全部片段链接及历史suffix／15原行核对见[整合索引](../.local/phase1-current-docs-delta-20261207-r3/evidence-index.json)，其余开放矩阵按下方历史登记与后续增量继续。

## 2026-12-07 增量：固定候选实际应用与Word生产窗格限定回归已有封存证据

**一阶段总验收仍未完成，新增关闭完整S1为0；原15行S1及历史FAIL保留。** 本节登记已经完成的有限检查，供下一轮继续补开放门；本节未新增Excel验收结论。

- **长材料DEV独立审计已封存。** [结论](../.local/phase1-word-material-long-independent-audit-20261207-r1/conclusion.json)绑定 `LOCAL_DEV`、实际下载296555字节及8事件，四段16／9／578／39 UTF-16和64个textEvidence自洽，正文及OOXML精确，3份保护文件从保存基线到整链后审计严格七字段保持。材料源alpha4076／beta64精确，form候选全文与所见人工关联支持有限通过；下载缺prepare／最终业务对象、AX的LF／TAB归一、长结果500／578截短等[业务缺口](../.local/phase1-word-material-long-independent-audit-20261207-r1/business-binding-gaps.json)仍开放，不能继承为生产长材料通过，也没有独立afterCancel严格文件采样。
- **固定候选已经实际应用并切换current。** buildId `66f555c1bbdf1e87df95d60aee2172fa37798c8a996c438c187acfdafd21b75b`、snapshot manifest SHA-256 `bc03926bdd15c56340b84518f6327db077bf335130817a93eba759c656e964b3`。[应用独立审计](../.local/phase1-fixed-candidate-applied-independent-audit-20261207-r1/conclusion.json)支持13份新public准确，双外部seal参数、exit0、47条连续ledger及16项mutation绑定；原378锁准确结果为377项严格不变＋1项授权current的SHA／mtimeNs／ctimeNs变化，旧13public及300依赖保持。新current SHA-256为 `47af61cfab83dc44d62bb381d671ad2898175855599f3ad9a293b67524c7e60f`。该审计不等于原生业务验收。
- **HTTP失败没有被覆盖。** [HTTP／SRI读回](../.local/phase1-fixed-candidate-applied-independent-audit-20261207-r1/http-and-sri-independent-readback.json)保留r1 curl／Schannel HTTPS13项exit35／`CRYPT_E_NO_REVOCATION_CHECK`失败及HTTP13项通过；r2 PowerShell7／.NET的HTTP13＋HTTPS13保存body准确，记录默认证书／hostname校验。r2不把r1改为PASS，也不证明两客户端撤销策略一致。运行时path／version／hash元数据仍不构成SDK／注入桥全部响应绑定。
- **Word生产窗格最小回归及独立复核已封存。** [原生14payload](../.local/phase1-fixed-candidate-word-native-20261207-r1/conclusion.json)与[Word独立审计](../.local/phase1-fixed-candidate-word-native-independent-audit-20261207-r1/conclusion.json)支持同一Word窗口的SRI正→反→新正、三个不同document ID、production完整build／path与文档连接、9阶段正文精确、form候选16／578全文、preview→cancel→再preview→result。范围为无材料且两候选待人工；第二次完整form未独立保存，长结果只显示500／578精确前缀并披露截短。没有production长材料关联、raw SDK boundary／prepare payload、same-load响应hash或native owner／lifetime证据。
- **Word文件身份保留两层限定。** [磁盘读回](../.local/phase1-fixed-candidate-word-native-independent-audit-20261207-r1/disk-samples-and-strict-endpoint-readback.json)中的production 05／09／12是path／realPath／size／毫秒mtime／ctime／birthtime／SHA七项全等，缺ns／dev／ino；另一次3份保护文件的项目严格七字段端点比较通过。不能登记为production三个阶段均做了严格七字段采样。

继续执行原15条S1剩余矩阵并补上述业务／宿主绑定开放门；本增量不关闭完整S1、全宿主、固定候选或overall。当前已封存证据的seal／manifest／引用文件锚及正式docs保持校验见[结构化索引](../.local/phase1-current-docs-delta-20261207-r2/evidence-index.json)；完整范围登记见[验收子项登记](phase1-acceptance-register.md)。

## 2026-12-07 增量：已完成局部核验与继续验收的开放入口

**一阶段仍未完成，原15条S1新增完整闭门0；当前验收继续。** 本段是增量登记，不是结束验收的节点。root正在执行Word长材料/响应组合原生链，最终结果待实际封存，不能从准备文件推断完成。

- **完成了限定技术整合。** [r2技术复验](../.local/phase1-bid-integrated-check-20261207-r2/README.zh-CN.md)：冻结根378文件/依赖300，67文件2807测试、tsc446输入(158项目+288依赖，外部0)、直接Vite/11文件Prettier通过；116输出/23JS的严格生产零诊断scaffolding和最终读回通过。旧r1严格FAIL保留；该结果没有原生宿主/固定候选/整体通过含义。
- **完成了Excel DEV跨来源typed固定链。** [实际三输出和原生限定结论](../.local/phase1-cross-source-typed-excel-native-20261207-r1/conclusion.json)：复合键1重复/1组、2缺失格/2行、skip2；blank-only预览1→取消无下载→重预览1→确认一次。三真实XLSX [196/196位置精确typed审计](../.local/phase1-cross-source-typed-independent-audit-20261207-r1/audit-result-summary.json)和Excel首开观察完成；[日期期望序列化勘误](../.local/phase1-cross-source-typed-independent-audit-20261207-r1/date-serialization-supplement-01/README.zh-CN.md)使业务17/17，保留原16/17。两输入+三输出五ctime-only仍严格FAIL、原因未知、无容差；保存/打印0、候选未加载。旧清单对此组合的“进行中”文字只代表旧时点，后续不重跑冒充新增。
- **模板已静态定位，原生仍未过。** [新静态结论](../.local/phase1-template-layout-static-review-20261207-r1/conclusion.json)定位签发人为未改写P5（20个空格），P6/P9是指令、P21是普通说明；8处属性变更及46run/15非main部件精确保全。字体清单408/215已解析/193不支持不能证明实际替代；Word布局/clone ctime、保存重开打印未测，WPS保存10部件严格FAIL均继续开放。公开通用模板流程已经存在，不再因缺私有模板等待；不改写原FORMAT-02历史行。
- **Word7和runtime只保留各自局部PASS。** [Word7](../.local/phase1-bid-word-seven-native-20261207-r1/conclusion.json)89/89/112 textEvidence/盘7字段不关闭完整BID；[当前长材料oracle](../.local/phase1-word-material-long-native-20261207-r1/oracle.json)只作root正在执行的固定基准。[attempt02 runtime](../.local/phase1-attempt02-runtime-native-20261207-r1/conclusion.json)3启停/302响应不等于Launcher/宿主/真实信任注册；[普通Launcher](../.local/phase1-attempt02-launcher-native-20261207-r1/launch-attempt-pending.json)仍在具体人工安全提示前，不能自动绕过。
- **新候选准备不计为完成。** [当前准备状态](../.local/phase1-fixed-candidate-revised-20261207-r1/preparation-result.json)`PREPARED_NOT_PUBLISHED_NOT_LOADED`；buildId `66f555c1bbdf1e87df95d60aee2172fa37798c8a996c438c187acfdafd21b75b`，静态构建通过，记录时strict review/独立读回pending，候选/原生/overall均false。最终严格封存和同一实际生产加载响应/SDK/bridge/host绑定另行继续。

后续依赖顺序：root完成当前Word真实链并封存；并行完成候选独立审查/读回和剩余矩阵映射；取得对应结果后，按可可靠绑定的宿主顺序继续第一个未覆盖案例。仍开放15个S1及7类跨项门，详见[完整开放清单](../.local/phase1-acceptance-register-delta-20261207-r1/open-gates.updated.md)（含每项局部覆盖、严格FAIL、未测、依赖、下一步）及[JSON](../.local/phase1-acceptance-register-delta-20261207-r1/open-gates.updated.json)。Protected View/字体许可/Launcher/旧未绑定弹窗仅阻断具体分支，不阻断其他可执行工作。全部必需证据尚有FAIL、未测或受阻时，不得把检查点或本次进度登记当作全部验收结束。

## 2026-12-07 增量：Excel跨B undo修复已完成限定复测

本节补充随后完成的原生负向、回A正控及全量自动回归；下方原检查点和15条S1状态按各自原时点保留。**总验收继续未完成，不以本次局部通过结束后续工作。**

- **先复现失败再修复，原FAIL保留。** [跨B undo证据](../.local/phase1-excel-cross-undo-native-20261207-r1/README.zh-CN.md)记录旧源码在B前台时仍完成后台A undo，history 5→6、恢复disabled并消耗receipt。修复在任何恢复setter之前新增独立只读选区preflight；这不构成全局前台簿身份认证。
- **修复后DEV原生固定链限定通过。** B前台北京时间13:10:43.586／13:11:03.008覆盖undo调用13:10:59.942及settle13:11:00.029，返回`STALE_SELECTION`；A history仍1且恢复enabled，A1:A4原生wrap checked、非mixed。无新预览或写入，回A同receipt普通undo成功，history2、恢复disabled，原生wrap unchecked、非mixed。B最终可见Name／Ada／Ada／空及A1:A4，原生wrap为checked；无B内存格式前快照，不声称其全部内存未变。A／B盘路径与七字段精确保持。7份零字节tree及根工具画面限制如实保留，没有本地截图替身。
- **合并后全量自动验证已封存。** [322输入隔离复核](../.local/phase1-undo-integrated-check-20261207-r1/README.zh-CN.md)为65文件／2783测试全通过，tsc、直接Vite生产构建、五文件Prettier均exit0；类型输入442＝154项目＋288依赖、外部项目0，511文件seal逐项SHA读回。未运行会写public的npm build前钩子，自动替身与原生结果分别计证。
- **新代码未进入固定attempt02，整体仍false。** [结构化结论及封存清单](../.local/phase1-excel-cross-undo-native-20261207-r1/conclusion.json)绑定修复源码及既有候选：attempt02的undo仍为旧SHA `86959968f4979da2662609492a7506984a223e9f73a14e0410d4b42d8e5fae02`，不含新preflight，不继承本轮原生通过。全局身份／trace认证仍false，完整内存、RECORDS剩余矩阵、固定新包及其他开放门继续；新增关闭完整S1为0，`overallAcceptanceComplete=false`。此轮未运行r4 verify-checkpoint，runtime结果由主流程另行登记。

## 2026-12-07 当前进度与继续验收入口

一阶段总验收仍为 **未完成／部分完成**。本节及[验收登记顶部检查点](phase1-acceptance-register.md)作为当前入口；下方按日期保留历史事实及全部FAIL，不把阶段进展作为验收结束点。

- **Word无表固定标题run2业务闭环通过。** 12-07根聊天记录了取消、应用、同一live恢复、应用件／恢复件保存关闭重开；本次仅据原记录登记，未重跑或创建不存在的原生JSON。独立[文件审查](../.local/phase1-resume-word-bid-plan-20261207-r1/word-run2-final-audit/README.zh-CN.md)确认7段正文精确、4个非目标段完整XML相同、styles字节相同；原生样式ID`1/2/3`确为heading 1/2/3，恢复为原Normal。严格paraId／rsid、加项及保存元数据差异仍保留为诊断FAIL；复杂表格、字段、字体替代、分页、WPS及FORMAT整组均未关闭。
- **通用模板已有授权、来源及产品实现。** 用户已授权选取公开通用模板；文件级明确角色绑定、预览／取消、独立副本、核验及原始字节恢复已有实现与实际输出，不再等待用户私有单位模板。Word／WPS原生字体、分页及非目标保全仍未通过；WPS已观察到缺失字体和保存包差异。来源见[通用基线](templates/generic-report-request-v1/README.zh-CN.md)，当前实现与证据见验收登记12-06末次追加；该来源说明中的初始“尚未实现”属于当时状态。
- **r5的WPS实际另存、关闭、精确路径复开已完成，严格格式仍FAIL。** [原生转录](../.local/phase1-resume-word-bid-plan-20261207-r1/native-xlsx/wps-native-ui-r1.json)及[独立解释](../.local/phase1-resume-word-bid-plan-20261207-r1/native-xlsx/interpretation-wps-r1/README.zh-CN.md)确认保存件46/46业务、40格typed值及3日期各10字段精确保持，40格仍绑定Calibri 12；完整font0、十列width、有效布局／打印与未知包差异门仍开放，原17成员／257差异及false不改。该r5专用excel-working的已归档保护视图门与下述可编辑A工作件分开，其原生保存链未执行，不阻断其他分支。
- **WPS真实筛选到报告／隐藏行定位固定链已完成。** [本轮证据](../.local/phase1-resume-filter-20261207-r1/README.zh-CN.md)记录原生菜单Keep筛选、预览取消、重新预览和最终报告，全部5行检查、重复1行／1组及漏填1格；实际定位隐藏B5和D5，筛选保持。关闭不保存后源／工作件七字段身份相同。前一次浮层输入失败保留，只核可见r5页，不覆盖全部SDK／桥绑定或整个RECORDS矩阵。
- **r5原生显示确认F3裁切，代码已修，双宿主完整复验未完。** [显示观察](../.local/phase1-r5-wps-display-20261207-r1/README.zh-CN.md)在100%下确认40位置可见而F3文字被邻列截断；打印未提交，最后接续观察仍有跨进程绑定受阻的弹窗，该轮fresh副本未收尾。四文件七字段中间身份保持，保存件显示副本未打开。[fresh限定修复](../.local/phase1-xlsx-readable-fix-20261207-r1/README.zh-CN.md)只加必要文本换行及行高，同40格13/13精确比较通过，业务值、日期、原列宽及完整字体树保持；125定向和65文件2769全量Vitest通过。新XLSX为8744B／SHA `67f335100e22f86f974c4d1a24d23c935a3e651202a4d4762b34151838f78463`；J1／F3换行、行1／3为39pt，不能以估算关闭保存复开／打印或原严格格式门。
- **fresh的Excel局部首次显示已观察，副本ctime严格身份FAIL保留。** [本轮证据](../.local/phase1-xlsx-readable-excel-native-20261207-r1/README.zh-CN.md)记录100%保护视图下F3全文两行及末尾`literal")`可见，右移后J1完整；未观察到修复提示，随后关闭，无保存提示、未保存或打印。源七字段保持；clone仅ctimeNs由`1796616572592695600`变为`1796617478566395300`，其余六字段及路径保持，内容仍为上述8744B／SHA；`passed=false`不改，不推断内容改写。该窗口已关闭，未解除保护视图、未执行保存复开／完整分页，也不背书attempt02。
- **Excel非空history／真实receipt的DEV局部原生链已封存。** [报告及严格边界](../.local/phase1-excel-nonempty-cross-native-20261207-r1/README.zh-CN.md)记录根观察A同一runner未刷新贯穿：跨B延时只读execute／locate均为`STALE_SELECTION`，回A新预览execute和同一报告locate正控成功，原簿普通undo完成。字面history为wrap1→readonly execute2→RECORDS3→undo4，拒绝后分别保持1／3，undo后disabled；根原生A1:A4自动换行后查unchecked、非mixed，Escape关闭，无该对话框落盘截图。A／B盘前后路径及七字段逐项精确保持；disk-after的`same:false`原样保留，envelope不同形不替代字段比较。磁盘不是未保存内存快照；该轮未含跨B undo负向、内部receipt token／entry ID及全局身份认证，DEV trace原false字段保留，不是固定候选或完整S1通过。
- **先前候选及Launcher历史局部结果分开保留。** [旧候选](../.local/phase1-resume-portable-20261207-r1/candidate-current-20261207-r1/README.zh-CN.md)SHA-256为`881f193c08be63d44abd1287d75232a7700bcbdfbfa4721621db706e17507927`，180/180相关测试、44文件、HTTP／HTTPS三轮服务和80项请求检查通过；68/68隔离测试另列。旧包不含新归属及XLSX修复，不能背书下述新候选。先前普通启动的未签名脚本拒绝未解决；临时Process Bypass的无选择／Office说明取消、隔离WPS启停／修复只计该轮局部UI通过，安全区根因仍在诊断。遗留Launcher 5616与Node 19476已于11:09关闭，[进程及端口检查](../.local/phase1-resume-20261207-r2/previous-launcher-close.json)确认退出、18765／18766无监听。
- **r4 attempt02已完成配置隔离、封包和独立文件复审，仅该范围通过。** [新构建](../.local/phase1-integrated-candidate-20261207-r4/attempt-02/README.zh-CN.md)重新冻结278输入、显式绝对项目配置；272/272定向、31/31 package／ZIP、类型检查、生产构建和44文件字节核对通过。[独立复审](../.local/phase1-integrated-attempt02-review-20261207-r1/README.zh-CN.md)关闭attempt01漏tsconfig、裸tsc向上解析的P2隔离缺口：150直接项目源，442实际解析＝154工作区输入＋288依赖，外部非依赖项目路径0，77项新／68项旧seal保持。原README的150＋292分类P3已有[旁置勘误](../.local/phase1-integrated-candidate-20261207-r4/attempt-02-configuration-counts-erratum.zh-CN.md)，未改旧封存。ZIP为35,041,583B、SHA `c492ae4afedea05197c0c9bbcce7d7cf0c05eb03a8546f12fb33b083e124b591`，不同于attempt01的`52aeb4896c997b8bb42073b5e88c6b5b778f671bfce3bc2c181d84fb979039f9`；2769全量只引用已绑定既有证据。新包未启动Launcher或真实runtime，`NotSigned`只是只读状态，不能说已新启动失败；`nativeEvidenceInherited=false`，真实配置／信任、宿主、保存复开／打印及移动卸载仍开放。
- **便携归属r2已修复并完成独立复审。** [r2报告](../.local/phase1-portable-ownership-fix-20261207-r1/report-r2.md)记录精确证书树归属、变更前后journal、operation.lock保留及回滚重验，真实helper集成53/53、证书12/12、包／ZIP31/31和4/4复现通过；[独立复审](../.local/phase1-portable-ownership-review-20261207-r1/review-r2.zh-CN.md)另补4/4异常边界，原P1／P2在该范围内关闭。原首轮mock通过及失败复现保留；未操作真实配置，TOCTOU／强杀残留／旧bool-only迁移局限保留，不代表完整便携生命周期通过。真实WPS publish最终[只读身份比较](../.local/phase1-resume-20261207-r2/final-wps-publish-comparison.json)与UI前基线全部相同，不代替真实安装／卸载验收。
- **BID历史UI12／XML11仍缺同一live原生边界。** [只读复核](../.local/phase1-bid-paragraph-boundary-review-20261207-r1/README.zh-CN.md)确认历史WPS UI为10非表＋2表，三份XML均10非表＋1表且表后已有正文空段；第12项为终止范围仍是假设。需捕获实际form-entry／prepare／execute-preflight与before／afterCancel／afterResult完整数组、UTF-16及原生owner／边界，事后补读和synthetic测试不替代。可编辑Word的独立窄文字分支可先做，不能据其结果关闭历史WPS专属缺口。
- **按分支依赖继续，不把全部工作挂在用户安全门。** 可编辑Excel／Word及独立核验继续推进；仅需要编辑保存的受保护专用文件由用户启用编辑，仅无法可靠绑定的WPS打印弹窗需用户关闭，不以放宽策略绕过，也不再等待单位模板。fresh继续WPS完整显示、双宿主保存复开／打印并保留clone ctime FAIL；Excel本封存轮未覆盖的跨B undo负向、全内存／内部身份及其余RECORDS边界分别续验，未完成后续不预写结果。复杂Word／WPS格式与通用模板、BID实际数组／原稿保护、SaveCopy／PDF所有权／可读性，以及attempt02普通可信启动、真实宿主、重启／移动／卸载残留继续开放。各版本独立绑定，历史seal失配、未知结构与旧FAIL保留；本次新增关闭完整S1为0，`overallAcceptanceComplete=false`。

## 2026-12-03—04 接续验收的当前状态

阶段一仍为 **未完成／部分完成**。用户还原 Excel 后已完成本轮剩余 N1、两来源实际合并输出及宿主大结果首尾定位，最大并发为 2。旧受阻记录保持历史状态，当前不再等待窗口还原。证据目录沿用 12-03 命名，末尾操作跨入 12-04；逐项见[验收登记](phase1-acceptance-register.md)。

- **Excel 范围／映射基线保持补验完成。** r2 的超列数、超格数、缺表头、重复表头／映射、重复来源及新单格拒绝均保留完整 Offset 基线。结合 r1，九种范围／映射拒绝及同文件同表同范围歧义拒绝已有稳定展示证据。修正重复表头可加入，移出临时来源后基线恢复；合法第二表加入后为 2 来源／7 行／7 业务列和 7 项 DATA 候选，展示值及来源符合冻结答案。
- **实际合并输出与原生只读复开完成。** 本次真实下载 XLSX 为 10174 字节，SHA-256 `51f211950b42bab51a44981566c184d3b351df22b0c3fd68ca2054ed9aa0faa3`；独立 OOXML 核验全部 88 格原值／类型及四来源列、0 公式节点。Excel 受保护视图复开无修复提示，原生显示值吻合。未执行编辑后保存周期。openpyxl 的四个空字符串读取差异及初始报告均保留，严格原值断言没有放宽。
- **宿主大结果计数和移动选区后的首尾定位完成限定验证。** CSV A1:A203 扫描／检查 202 行、重复 201 行／1 组，报告明确只显示前 200 条。两次先移至 C10，再点击报告，分别实见 A3 和 A202。只核验首尾视口和截断文案，没有逐项枚举 200 条；真实跨工作簿拒绝、其他规则和 WPS 对应场景仍待补齐。
- **可读性仍有缺口。** 批量预览列过窄、候选说明英文；原生输出长来源名与换行展示受限。上述数据通过不关闭这些问题。见[r2 原生报告](../output/verification/acceptance-excel-native-20261203-r2/README.zh-CN.md)和[独立复核](../output/verification/acceptance-excel-review-20261203-r2/README.zh-CN.md)。本轮没有改产品代码、冻结业务输入或历史证据。
- **下一步按依赖推进。** Word 先采集激活后未 prepare 的原生保存点及只读 body OOXML，确认非目标表格节点可观察性，保留严格 14/25、内容 23/28 的失败；FORMAT-02 仍需有来源的单位规格及实现。其余业务／宿主边界、WPS reader／标题保持及打印／PDF 可读性、新候选和便携完整生命周期继续未完成。Portable 未签名脚本拒绝及 Bypass 依赖仍按前一检查点保留，未改安全设置或重跑受阻命令。

## 历史：2026-12-03 Excel 01—17 检查点

阶段一仍为 **未完成／部分完成**。本次并发上限为 2，原生操作与只读复核分开推进；当前 Excel 登记截止 01—17，18 及以后仍在进行。逐项状态见[一阶段验收登记](phase1-acceptance-register.md)。

Excel 续跑已获用户授权，但控制工具恢复窗口时仍循环返回人工输入检测及最小化提示，已请求手动还原现有窗口。18 只归档此恢复受阻；N1 A1:GS2 超列数读取仍为 **not-run**，不是产品失败，已有 01—17 结论不变。见[续跑检查点](../output/verification/acceptance-excel-native-20261203-r1/18-resume-blocked.json)。

- **Excel 范围／映射组新增局部原生证据。** 开发窗格恢复连接；九项 N0 拒绝覆盖单格、反向、零行、行／列／格数上限、缺表头、重复表头和手动映射重名。拒绝时无已加入来源及输出控件，历史 0，不能用历史数替代未显示的来源计数。Code／Code 修正为 Code／Other code 后加入 1 来源／2 行／2 业务列；再编辑已加入草稿切换工作表，旧来源及输出退出批次。见[原生记录](../output/verification/acceptance-excel-native-20261203-r1/README.zh-CN.md)及[独立复核](../output/verification/acceptance-excel-review-20261203-r1/README.zh-CN.md)。
- **Excel N1 完整展示保持只确认三项。** Offset Data!B3:G7 基线为 1 来源／4 行／6 业务列及 6 候选；15—17 的反向、零行和超数据行拒绝后，10 个表头、40 个数据／来源展示单元、来源列表、计数和候选与稳定基线相同。14 的单格拒绝只支持截图中的拒绝及计数保持。可访问性文本折叠空格和换行，不能据此认定原值、类型或真实输出保持。两来源七项 DATA oracle、其余 N1、下载和宿主选区 RECORDS 继续待验。见[01—17 摘要](../output/verification/acceptance-excel-review-20261203-r1/checkpoint-summary.json)。
- **Word 表格保持问题仍未关闭。** 独立归档与源码复核确认，历史同输入原生另存也删除 `tblPrEx/tblCellMar`，产品归因未确证；当前运行时保持检查确实未覆盖非目标表格行属性。默认样式的边距值相同不能替代真实继承和版面验证。R2 严格 14/25、内容 23/28 均 exit 1，三项精确拒绝场景的既有局部通过保留。下一步采集激活后未 prepare 的原生保存点及只读 body OOXML，先确认原节点可观察性，再确定最小保护修复。见[Word 复核](../output/verification/acceptance-word-review-20261203-r1/README.zh-CN.md)。
- **Portable 本轮未整体通过。** Node package／server 子集 31/31、exit 0，开发 Office 清单校验 exit 0；证书脚本因未签名在加载前拒绝、exit 1。ZIP／控制器入口显式依赖 Bypass，完整 `test:portable` 按本轮约束预检后未运行、exitCode null。没有改执行策略、安全标记、信任或测试。见[报告](../output/verification/acceptance-portable-20261203-r1/README.zh-CN.md)及[复核后摘要](../output/verification/acceptance-portable-20261203-r1/reviewed-summary.json)。补充诊断将默认 Security 加载失败定位到 `FormatXmlUpdateException`／类型成员重复；在新 Windows PowerShell 5.1 进程显式加载系统 Security 3.0 后，只读观察到有效及 CurrentUser 策略 RemoteSigned、其他 scope Undefined，脚本 NotSigned 且仅有 `:$DATA`。模块查询障碍已有可行的只读处理，但原样 `-File` 的签名拒绝原因仍未明，未重跑测试或改环境，失败继续保留。见[5.1 补充诊断及下一步](../output/verification/acceptance-portable-20261203-r1/security-diagnostic.zh-CN.md)。
- **后续仍按未关闭子项推进。** FORMAT-02 单位模板规格及实现、Word 结构／冲突保持、其余 BID／MERGE／DATA／RECORDS 边界、WPS reader／标题能力与打印／PDF 可读性，以及候选构建封包和便携完整生命周期仍待关闭。没有用本轮归档复核追认旧失败，也没有把开发清单有效当作宿主或便携交付通过。

## 历史：2026-12-02 接续验收状态

阶段一仍为 **未完成／部分完成**。逐项状态见[一阶段验收登记](phase1-acceptance-register.md)。

- **当前源码静态回归及隔离构建通过。** 21:06:34—21:07:04，47/47 测试文件、2053/2053 测试、typecheck 和差异空白检查通过，253 个输入哈希一致；首次全仓格式检查因验收登记失败。21:18:57—21:19:09，同一快照的隔离生产构建通过。文档整理及定向格式修复后，全仓格式和差异空白检查均退出 0。见[静态证据](../output/verification/acceptance-static-20261202-r1/README.md)、[构建证据](../output/verification/acceptance-build-20261202-r1/README.md)及[文档复查](../output/verification/acceptance-docs-20261202-r1/README.md)。
- **Word R1 首次准备被拒绝，真实保存件已独立检查。** 主代理先误开便携加载项，再打开开发加载项，文档同时带有两个加载项。源码规则只接受一个，这种形态足以构成拒绝条件，缺少当时 `getOoxml` 与拒绝阶段，具体 guard 尚待确证。12 段文字和段落属性相等，保存件首张表首行的 `tblPrEx/tblCellMar` 被删除，完整表格格式保持未通过。R1 停在准备阶段，确认及恢复均未执行。见[R1 原生记录](../output/verification/acceptance-word-native-20261202-r1/README.md)及[独立差异复核](../output/verification/acceptance-static-20261202-r1/dual-addin-package-review.md)。
- **Word R2 已完成原生应用与恢复，保存包校验失败。** 用户启用编辑后，仅使用开发加载项，prepare、确认、恢复各一次，通过 Word 顶部 FileSave 保存 control、applied、restored 三次。应用态与恢复态均从完整路径原生重开，保护视图下正文可读、无修复提示。严格校验为 **14/25、exit 1**，内容校验为 **23/28、exit 1**，两态均删除首表首行的 `tblPrEx/tblCellMar`，FORMAT-01／03 继续未完成。两份保存包各有一个开发加载项及一个可见窗格。见[R2 记录](../output/verification/acceptance-word-native-20261202-r2/README.md)。
- **历史原生另存对照出现相同表格节点删除。** 2026-12-01 对照与 R2 before 完整字节相同，未打开 Office Helper、未执行内容格式动作，经原生打开及 F12 另存后出现相同删除，首表完整 XML 与 R2 应用态相等。当时 OfficePLUS 窗格存在。R2 具体触发时点、产品写入是否额外贡献及版面语义仍待确认，两套失败继续保留。见[写入边界与历史对照分析](../output/verification/acceptance-word-native-20261202-r2/write-boundary-analysis.md)。
- **Word 三项固定边界已通过原生与独立包审查。** 第四段追加标记后确认旧预览被拒绝，拒绝后文件与人工编辑态完整相等，均为 21981 字节。应用标题后再编辑第四段，恢复被拒绝，前后均为 22004 字节且完整相等，前三段保持 heading 1／2／3。第三目标首字符带书签时，首次准备整组拒绝，前后均为 22009 字节且完整相等，前三段保持 Normal。三例均保持 12 段，种子继承 R2 的 `tblPrEx` 缺失，FORMAT-01／03 整体继续未完成。见[过期预览审查](../output/verification/acceptance-word-boundaries-20261202-r1/stale-package-review.md)、[恢复冲突审查](../output/verification/acceptance-word-boundaries-20261202-r1/undo-package-review.md)及[书签目标审查](../output/verification/acceptance-word-boundaries-20261202-r1/bookmark-package-review.md)。
- **Excel 新边界输入及执行预期已准备。** 范围／映射／重复来源、宿主选区大结果及定位、DATA 七项 oracle 三组原生状态均为 **not-run**。见[Excel 准备记录](../output/verification/acceptance-excel-boundaries-20261202-r1/README.zh-CN.md)。
- **Excel R2 原生入口受保护视图阻挡。** 原生 Excel `16.0.20625.20142` 已打开独立宿主副本，需用户手动点击“启用编辑”后继续；尚未激活开发加载项，三组业务仍为 **not-run**。两个冻结业务输入哈希一致，宿主副本未变。见[原生检查点](../output/verification/acceptance-excel-native-20261202-r2/README.zh-CN.md)。
- **Portable 当前隔离回归未整体通过。** 23:36:36—23:36:39（Asia/Shanghai），Node 35/35 通过；证书 PowerShell 脚本因未数字签名被拒绝加载，控制器未运行，整条命令退出 1。253 个既有输入路径执行前后哈希一致，未改变执行策略或安全标记。见[本轮回归报告](../output/verification/acceptance-portable-static-20261202-r2/README.zh-CN.md)。
- **Excel 已有证据已同步到当前子项。** N1 九类拒绝、最终基线读回及 RECORDS 原值／类型变化拒绝均已有归档。DATA 第二份结果与变更记录已有独立文件核验，原生复开范围按各轮原记录保留。见[N1 归档](../output/verification/phase1-completion-20261201-r1/excel-merge-n1/README.md)、[RECORDS 归档](../output/verification/acceptance-records-resume-20261201-r1/README.md)及[DATA 接续归档](../output/verification/acceptance-continuation-20261201-r2/README.md)。
- **WPS 及交付缺口继续保留。** d86 已有核心打印与恢复、查重定位及输出重开局部证据，自动副本／PDF 仍为 unsupported／guidance，长文本截断影响打印与 PDF 可读性；reader 和标题保留能力仍未确证。FORMAT-02 仍缺有来源的单位规格及实现，BID／MERGE／DATA／RECORDS 其余边界、其他宿主矩阵和新候选完整便携生命周期仍待完成。见[WPS d86 报告](../output/verification/wps-sheet-source-completion-20261130-d86f74d5/README.zh-CN.md)及[当前验收登记](phase1-acceptance-register.md)。

## 历史：2026-11-30 接续验收状态

整体仍为 **未完成／部分完成**，逐子项见[一阶段验收登记](phase1-acceptance-register.md)。最近补验只关闭固定样例范围内的部分证据，没有关闭阶段一。

- **当前静态快照通过**：2026-11-30 01:34，47/47 测试文件、1954/1954 项通过，typecheck、89 文件 Prettier、`git diff --check` 和隔离生产构建均通过。149 个受检文件前后哈希一致，聚合 SHA-256 `17cc3c792474934546fbc71419e9dea9d13df3459d210d16623e8f5871355c56`。完整便携生命周期和新候选封包未运行；详见[静态复核](../output/verification/acceptance-final-static-20261130-r1/README.zh-CN.md)。
- **Portable 隔离自动回归单列通过**：2026-11-30 00:54:17—00:54:45（Asia/Shanghai），`npm run test:portable` 退出码 0：Node 35/35、PowerShell 证书 12/12、控制器 20/20 通过。此轮与上述 01:34 源码静态快照分别归档；测试使用隔离资源及必要替身，不替代真实便携生命周期或新候选交付。见[Portable 隔离自动回归](../output/verification/acceptance-portable-static-20261130-r1/README.zh-CN.md)。
- **Word R10 仅确认内存中的首次应用和恢复**：正常任务窗格单次预览、单次确认将三个目标段应用为 Heading 1/2/3，单次恢复成功；从窗格焦点尝试 Ctrl+S 后，before、apply-attempt 和 restore-attempt 三个归档同为 20,628 字节、SHA-256 `7fac1827791151f3f29ff77d3ab9b768232051215d241fed3793b985cee3e2e3`。没有保存态包，也未执行冻结包检。见[R10 原生记录](../output/verification/acceptance-first-confirm-20261130-r10/README.md)及[观察 JSON](../output/verification/acceptance-first-confirm-20261130-r10/first-confirm-observation.json)。
- **Word R11 有保存与独立重开局部证据，但严格包检失败**：应用态、恢复态保存后分别从完整路径在新 Word 窗口重开，标题导航、正文／列表／表格／混排／批注／目录字段及交叉引用哨兵可见，无修复或错误对话框。原冻结严格包检仍为 **16/25，退出码 1**；差异局限在七个已观察 `w14:paraId` 路径。只排除此七个精确属性的独立补充语义检查为 25/25、保护条件 11/11、内存负例 21/21，但它保留严格失败结论，只覆盖这三份固定样例。见[R11 记录](../output/verification/acceptance-first-confirm-20261130-r11/README.md)、[严格包检](../output/verification/acceptance-first-confirm-20261130-r11/saved-package-check.json)、[补充检查](../output/verification/acceptance-first-confirm-20261130-r11/semantic-package-check.json)及[独立重开观察](../output/verification/acceptance-first-confirm-20261130-r11/native-reopen-observations.json)。
- **100,002 条清洗日志只增加了归档 CSV 的只读复核**：新增参数化标准库检查 16/16，通过完整检查 50,001 条源记录及 100,002 条输出记录；这没有重跑 Downloads 路径依赖的历史 34/34，不重新验原生 UI、输出文件下载／复开或候选交付。见[只读复核](../output/verification/acceptance-cleaning-csv-readonly-20261130-r1/README.zh-CN.md)。
- **阶段一仍不能验收通过**：FORMAT-02 单位模板规格与实现缺失；FORMAT-01 的 stale／不支持目标／后续编辑冲突矩阵未闭环，严格 R11 包检失败；WPS 入口、标题保留能力和打印确认阻挡未解决；BID、MERGE、DATA、RECORDS 还有明确边界和宿主输出缺口，新候选与完整便携交付也未完成。静态通过、限定语义复核或单一原生固定样例都不能替代这些项目。

## 历史：2026-11-29 接续验收状态快照

整体仍为 **未完成／部分完成**，逐子项见[一阶段验收登记](phase1-acceptance-register.md)。本轮已补上静态格式门槛、Word 恢复保存／重开和 Excel 大变更日志及两项限额拒绝的证据；单位模板、首次确认 stale、WPS 和其余边界仍未关闭。

- **静态通过快照**：22:30:08—22:30:31，46 个文件／1644 项测试、typecheck、同一 87 文件 Prettier 和 `git diff --check` 全通过。17 文件限定格式修复经 16 个代码文件 AST 等价及 1 个 JSON 深度相等核验；147 文件在该轮前后哈希一致。见[完整报告](../output/verification/acceptance-format-fix-20261129-r1/README.zh-CN.md)。此轮在 Word 首次确认 DEV 安全诊断编辑之前，不覆盖后续编辑；新增诊断仅供定位，不能记为缺陷修复或原生通过。旧格式失败保留，本轮没有 build、便携检查或重新封包。
- **Word 固定样例**：r4 第二次预览已应用 3 标题；本轮明确点击 Word 保存按钮后，新恢复件 8/8 独立包检通过，前三段样式恢复写前状态，全文文本／结构计数／非样式段落属性／表格／节属性相符。root 从完整路径独立打开归档 `word-restored-native-save.docx`，窗口 `3218194`、兼容模式、无修复提示，导航仅剩原有第二章，前三新增标题无残留。见[包检](../output/verification/acceptance-resume-20261129-r1/word-package-check.json)及[原生记录](../output/verification/acceptance-resume-20261129-r1/README.zh-CN.md)。旧 r4 恢复归档仍等于应用态的矛盾保留历史，不再列为当前代码恢复失败。首次确认 stale、不支持目标及冲突恢复矩阵仍待验。
- **Word 首次确认仍未通过，已定位分类迁移**：r1／r2 各从新隔离样例执行正常窗格第一次预览→第一次确认，无预热或自动重试，均在 `runner-pre-execute`、`host.apply` 前拒绝。身份及 12 段文本／样式／列表／表格相等；可写 xml 证明 5→6、只读 context 4→3，第 0 段从 context 变为可写证明。r2 的既有 context 摘要为 14 部件、body 3 子元素、首段 3 个 `r`；具名部件分类未显示 comments／header／footer，另含 1 项 `Other`，不能据此排除未知部件或确定具体拒绝 guard。见[r1 原生记录](../output/verification/acceptance-first-confirm-20261129-r1/README.zh-CN.md)及[r2 完整诊断](../output/verification/acceptance-first-confirm-20261129-r2/first-confirm-observed.txt)。具体 guard 继续诊断，尚未修复，不记为通过。
- **Excel 日志与限额**：50001 行×2 业务列双规则预览／确认 100002 变化，日志 XLSX 因含表头安全上限禁用、CSV 可下载且已取得。Python 标准库全量核验 34/34：100002 数据行加表头、每行 8 列，记录 1…50001 的 Name／Note、前后值、顺序、来源及规则全部一致，下载与归档 SHA 相同，源夹具与清单一致。另以 Name／Ada 的 1 来源／1 行／1 列基线，实际验证已有 1 来源再加 10 文件、六文件合计超 50 MB 两项拒绝，拒绝后旧批次保持。见[CSV 全量检查](../output/verification/acceptance-resume-20261129-r1/cleaning-log-independent-check.json)及[原生记录](../output/verification/acceptance-resume-20261129-r1/README.zh-CN.md)。仅这两项 N1 通过；其他限额和本组清洗结果文件的下载／复开未据此通过。
- **BID 已有局部实机证据**：Word 普通窗格完成固定 7 候选的响应／材料人工关联、返回修改、再预览和最终报告，状态为 2 找到／2 缺失／3 人工核对；4934 UTF-16 字符材料末尾哨兵和 emoji 完整可查。见[报告观察](../output/verification/overall-acceptance-fix-r3-20261128-d4c9e8/word-bid-final-fixed-observed.txt)及[完整材料观察](../output/verification/overall-acceptance-fix-r3-20261128-d4c9e8/word-bid-material-full-observed.txt)。原文可见计数未变且没有写入／保存，完整范围、限额、长行及独立包保护仍待补齐，WPS 未通过。

当时登记的下一步为定位首次确认分类迁移的拒绝 guard，取得有来源的 FORMAT-02 单位模板规格，并复验 WPS 入口、标题保留能力和打印确认阻挡。当前源码、包和阶段二进度见本文开头与最新的验收登记，不用该历史快照代替当前状态。

## 接续开发先读：一阶段范围及后续承接（2026-11-28）

用户要求已纳入[一阶段开发、验收与后续阶段承接计划](phase1-development-acceptance.md)。继续开发或总验收前必须核对五组任务：`S1-BID` 标书要求／响应材料核对、`S1-FORMAT` 全文／模板格式、`S1-MERGE` CSV／TSV／XLSX 批量汇总、`S1-DATA` 异常检查与确认后清洗、`S1-RECORDS` 重复／漏填与定位。当前工作区已实现人工响应／证明材料关联、XLSX 多簿多表、类型保留、异常地址、两项确认清洗规则及带来源的 CSV／XLSX 结果；单位专用模板尚未实现。

该阶段源码曾通过 TypeScript、40 个测试文件／1,229 项 Vitest、67 项便携隔离测试和生产构建，属于 2026-11-28 历史检查点；更新的静态快照及 Word／Excel 局部原生证据见顶部。继续按固定样例补各宿主剩余边界；扩展脚本或自动测试不能代替任务窗格与文件核对。

后续每个阶段都必须保留相关内容：承接上一阶段未关闭子项，并安排已通过功能的相关回归。交接登记原始归属阶段、当前承接阶段、缺口／原因、依赖、下一步和证据；沿用编号直到关闭。进入后续阶段不视为原阶段通过，不能以当前简化实现或未实施的延期代替完成。源码实现与自动回归本身不新增 Office／WPS 实机结论，原生证据各按其样例范围登记。

## 2026-11-28：用户确认后的总验收补验

该次便携与宿主补验仍为 **未完成／部分完成**。响应材料关联、XLSX 多簿多表、确认清洗和批量来源定位随后已在工作区实现，但该次报告不包含这些新源码；当时尚无对应原生或输出证据，后续局部证据按顶部及[验收登记](phase1-acceptance-register.md)分列。

- 用户亲自确认便携Office证书，Windows PowerShell 5.1只读Inspect为有效且受信任、`reason:ready`；有效期至北京时间2026-12-28 01:50:44。严格包内运行核验新增32项HTTP／HTTPS检查通过，退出码0、stderr为空、证书材料和43个解压文件未变。下方证书缺失／TLS失败是授权前的历史结果。
- 从0.2.3包内新样本实际连接Word／Excel便携窗格：Word选区7字符（含段落标记）、18磅；Excel `Sheet1!B2:B5` 平均值112.625、四个数字，预览取消有效，再次执行结果正确。均未保存原稿。启动器保留的旧本地样本仍引用0.2.1.0，另列升级体验缺口，未覆盖旧文件。
- 新样本纯函数六项通过：BID候选、标题建议、CSV／TSV合并与来源、CSV内存往返、异常候选和公式样式计数；这是当时的逻辑证据。来源列同名样本当时复现重复输出表头；当前源码已增加后缀消歧和自动测试，但仍须在宿主打开实际输出核验。
- WPS新run `58dcfba2a4c188cd1b66c2d9099c9a2c` 在服务就绪后打开正确样本，正常入口仍未出现任务窗格；0 claim／0 case。已打开的调试器保留旧资源校验错误，没有新时间戳，不断言为本次新错误；没有绕过校验。下一次正常退出重开前，需用户亲自处理无关未保存的“工作簿2”。
- 启动器已显示停止；18765／18766／5173／3443均无监听，WPS服务锁保留、所记PID已退出。151个冻结源码输入、23个dist文件、43个包内原始文件、四份新轮夹具和旧版本六项交付物哈希一致；包目录另有Office样本打开产生的两份占用文件，保留并单独记录。

该次证据为 `output/verification/overall-acceptance-20261128-8849f478/`，准确报告、检查局限及后续动作见[验证记录](verification.md)。该次没有重新构建或封包；本轮工作区源码随后已通过构建，但尚未打包或发布新候选。

## 历史：2026-11-28 0.2.3 构建时的验收检查点

下列证书、TLS及剩余流程状态为用户授权前的记录；当前状态以上方补验为准，原始失败证据保留。

- 本机 Office `16.0.20625.20142` 的 Word／Excel 已可连接，WPS 为 `12.1.0.29690`；旧设备登录／授权限制不再是当前阻挡。Office 开发 3443 证书已验证，便携 18766 HTTPS 仍待验证。
- Word 格式专项 r7 已于 `2026-11-27T17:07:25.970Z` **实机通过**，清理和最终通过均为 `restored:true`。独立复核归档为 `output/verification/phase1-closeout-20261127/word-r7-review-20261127T171015Z-a9a506/`：claim 至 passed 共 26 条事件、无失败、13 项覆盖完整；仅证明该版本 Word 格式专项，不代替 Word 扩展功能或四宿主完整矩阵。
- Office 打印接口不能完整读取并恢复未启用的缩放参数，当前源码已改为**仅原生指引、不写打印设置**。旧 run 的 API 投影通过不算自动打印或完整恢复通过；WPS 按实际能力开放。
- Excel 平均值只读专项、WPS 文字通知与表格列宽自适应已有局部实机通过。WPS 换行行高修复仍待重验；四宿主完整矩阵和便携完整流程仍未完成。
- Excel 扩展 run `740f6639bd5422748b460c0a26cb7663` 的查重漏填核心周期及四个结果定位通过：C5／D6／C9／C10，隐藏行 C9 未被取消隐藏；本轮再次核对。副本与 PDF 的预览通过，确认均为 `unsupported/guidance`，没有自动保存文件。WPS 新 run `83c736b354f3f0726b858349cec1f54f` 因原入口显示 `Main resource content verification failed` 未 claim、未执行 case；不能算功能通过或 API 不支持。
- 本轮在 0.2.3 上重新通过 **35 个文件、1,209 项源码测试、TypeScript、生产构建和 67 项便携隔离检查**（35 + 12 + 20）；151 个产品／构建／测试输入前后哈希一致。
- **0.2.3 候选包已构建**，43 文件、34,825,029 字节，SHA256 `3c146c410f6ea198fdcd35e6a62ff2ec4e62b23a9790dac7bb6507f360c6fc2c`。静态、微软清单及 37 项包内 HTTP 检查通过；旧 0.2.1／0.2.2 六项交付物未变。证据为 `output/verification/candidate-0.2.3-20261128-83c736/`。
- 严格 TLS 核验因 `%LOCALAPPDATA%\OfficeHelperPortable\certificates\manifest.json` 不存在退出码 1，没有生成 TLS 通过报告，也未修改证书或信任。WPS 入口恢复／行高重验、Word 扩展输出／通知、四宿主完整矩阵、便携 HTTPS／启动器完整流程仍待完成，总收尾为 `incomplete`。本轮专项服务已停止；保留打开的样本及无关未保存文件，没有提交、推送或发布。

## 上一轮本机检查点（已由上方收尾状态更新）

以下保留上一轮检查时的原始阶段结论；其中“冻结”“尚未修复”和服务清理状态仅对应该轮，不能描述当前源码或运行状态。

- 当前 Word 可编辑；本机 Office 为 `16.0.20625.20142`，WPS 为 `12.1.0.29690`。此前登录黑框和换设备安排属于下方历史记录，不能继续作为本机阻挡结论。
- 用户已亲自安装 HTTPS 3443 所需的 Office 开发证书，`office-addin-dev-certs verify` 退出码为 0；真实 Word 已记录 `host-connected`。本轮初次 `HOST_CONNECTION` 后已成功连通，不再作为当前连接阻挡。便携 18766 证书与开发证书独立，仍未验证。
- Word 格式专项在全选三段正文后记录 `selection-verified`、`claim`，随后在 `word-format-fixture-verified` 之前的只读阶段出现 `ItemNotFound`，专项未通过。最新开发源只读对照中，原适配器及 raw tracked range 第二次读取段落均在 `ParagraphCollection.getItem` 报同错；fresh `getRange('Whole').paragraphs` 三次读取均通过，`count:3`、`textMatches:true`；track／read／compare（`Equal`）／untrack 通过。
- 日志未输出逐项格式值，以上不等于格式一致、写入或 undo 验收通过。最小候选方向是让 writable 读取使用 fresh range，源码冻结，本轮未修复。最终证据已追加归档至 `output/verification/office-resume-20261127-2210/`，含 72 条事件和 4,497 字节只读探针；旧检查点及 `output/native/results.jsonl` 保留。详细 run、时间与文件见 [验证记录](verification.md)。
- 开发源 Office Excel 平均值专项于 `2026-11-27T14:54:27.020Z` 实机 `passed`：4 个单元格，平均值 112.625、合计 450.5，取消验证通过；`readonly:true`、`canUndo:false`，没有 undo。
- Office Excel 扩展 run `04b9939b8c8468dd894d03c99702ed7d` 的 fixture、表头及打印各自 preview／cancel／confirm／undo 已记录自动 `passed`。打印人工观察到 B3:F10、横向、宽 1 页、高空白（自动），预览共 1 页；长备注因原列宽截断，排版质量未通过。undo 后原生 B3:D6／纵向／85% 已核对；未启用 fit 字段显示宽 1 页、高空白，与磁盘夹具原宽 2／高 3 不同，但缺少操作前界面对照，不能归因于本轮功能变更；API 不可见字段的完整保留仍未验证。
- 该 run 已记录人工打印补证，summary 为 `incomplete`（`evidenceCount:12`、`pending:null`、`undo:null`）。本轮人工停止继续执行，未设置 session stopped，不记为 `failed` 或自动 `stopped`；查重漏填／导出未验。代码复核确认 Office 恢复保留、写回并比对 API 原始 `zoom`，snapshot 将 `null`／`undefined` fit 归为 0；下一步需独立控制副本和新 run，比较操作前后原生界面与 API，完整扩展矩阵仍未验收。
- 本轮实机清理已完成：专用 Excel 样本选择“不保存”关闭并观察到空白窗口；两项隔离注册已移除，普通共享入口保留；自启 session 92800 经 Ctrl+C 停止，3443 无监听。四份专用夹具磁盘哈希未变，冻结输入 146／146、`dist` 23／23 匹配，0.2.2 候选包大小与哈希未变。
- WPS 文字 `document.notice` 已在真实任务窗格通过。`document.saveCopy`、`document.exportPdf` 仅返回 `guidance`；PDF 文件另有独立核验，但不能据此把助手导出动作升格为原生完成。
- WPS 表格 `sheet.autofit` 的 preview、cancel、confirm、undo 已实机通过；选区 B:F 显示为工作表第 2–6 列的坐标修复已核对。
- 旧 `sheet.wrap.undo` 日志没有采集行高，不能证明行高已恢复。现已补入产品逐行行高／隐藏状态保护和只读诊断，产品、诊断定向测试分别为 **140/140、67/67**；新增保护尚未完成实机重验。诊断只验证可观察行高与隐藏状态，不验证隐藏行内部高度。
- 此前 WPS 行高实机重验因 `sky.launch_app` 返回 `computer-use request budget exhausted` 停止。新 run `8de811034e3647342c5cdb2f541a5dbd` 未 claim，44566 专项服务已停止，该 run 不得重放。此前 WPS 阶段未执行表头、打印设置／预览、查重漏填或表格导出，不能宣称五项四宿主总验收通过。
- 最终 TypeScript 与生产构建通过，Vitest **32 个文件、1,111 项**、便携隔离 **67 项**通过；146 个构建输入保持冻结。新 0.2.2 候选包的静态核验与 37 项 HTTP 检查通过；本机无可复用便携证书，**便携 18766 HTTPS 未验证，真实宿主总验收仍未完成**。产物哈希与完整证据见 [验证记录](verification.md)。本轮没有提交、推送或发布 Release。

以下保留各阶段原始结论与证据；其中设备版本、阻挡原因、测试数量和候选包身份均只对应当时阶段，当前状态以上方记录为准。

## 历史交接：换设备验收安排

此前用户决定在另一台有可用 Office 的设备继续验收，当时的 Office 登录黑框暂不处理。对应交接见 [0.2.2 五项功能交接](handoff-0.2.2-acceptance.md)，其中汇总当时完成范围、原生指引边界、冻结版本验证证据、候选包身份及逐宿主验收步骤。

用户已在整理交接后授权推送本次开发进度；另一台设备拉取时须确认目标提交同时包含本轮源码、测试和交接文档，以实际远端状态为准。`output/` 被 Git 忽略，候选 ZIP 和原始证据须单独迁移，或在新设备针对新源码重新生成并验证。后续并行改动不自动继承已冻结 0.2.2 的验证结论。

本次进度提交在独立源码快照重新验证：TypeScript 与 Vite 构建通过，Vitest **30 个文件、1,049 项通过、0 失败**，便携隔离检查 **63 项通过**；随后只补充交接文字。PowerShell 测试仅对测试子进程使用临时执行策略参数，没有更改系统策略或真实宿主。本次未重打原 0.2.2 ZIP、未增加实机通过记录；下方 1,035 项及候选包哈希仍为原冻结版证据。

### 2026-11-27 并行模块收口复核

当前工作区在标书候选、批量表格和 WPS 全文样式三个并行模块合并后重新通过 TypeScript、32 个测试文件的 1,073 项 Vitest 和 Vite 生产构建。交叉审查还修正了 WPS 写入侧对分组枚举／本地化 `正文` 样式名的判断、批量工具“原始行号”与逻辑记录号不一致的文案，以及表格搜索命中批量入口时仍显示空结果提示的问题。真实 Word／WPS 全文样式写入与恢复仍待宿主实机验收；本轮没有重打便携 ZIP、提交或推送。

## 历史阶段：0.2.2 候选包收口与验收边界

- 五项缺口已完成源码接入：表格列宽／换行／表头，打印设置及原生预览入口，整份副本与多范围PDF，重复／漏填与定位，独立通知模板。原生接口不可靠时明确给出指引，不把指引或下载交接记作已保存。
- PDF可选择整份、当前选区或当前工作表。Office Excel PDF及Word选区PDF使用范围明确的原生步骤；WPS按对应范围调用导出器，不回退为整份。WPS局部表格导出要求仅选中原工作表，未知或成组状态拒绝自动执行；文字选区仅支持原生枚举可确认的正文区域。保存窗口后及输出后复核范围，状态变化时提示检查可能残件，不记完成、不自动重试。
- WPS正文选区快照加入文字区域身份，并补充写入及恢复边界检查；旧宿主无法读取该属性时仍保留原有字号功能。WPS打印结果在接口完整时提供专用原生预览按钮，不提交打印；缺接口时提示原生步骤，仍保留可用的恢复凭据。
- 冻结构建验证：26个文件、**1,035项Vitest全部通过**，TypeScript及Vite生产构建通过；构建前后对`src/`、`public/`、`manifests/`、`scripts/`、`portable/`逐文件核对哈希一致。WPS任务129项、Office任务90项、WPS打印预览40项、扩展诊断与样本57项均包含在全量结果中。完整工作区还包含另一对话正在开发的模块；本记录不对这些模块作专项交付承诺。
- 便携隔离检查**63项通过**：31项Node测试、12组内存证书生命周期、20项控制器测试；未更改真实注册表、系统证书或用户文件。生产页面19项交互检查通过，控制台0错误／0警告，350px大字号无横向溢出。证据位于本地`output/verification/five-gaps-022-*`和`output/playwright/`。
- 0.2.2候选ZIP使用本轮已验证的生产资源，不重用旧0.2.1资源；旧包和校验文件保留。具体ZIP、SHA256、解包与服务验证结果见[验证记录](verification.md)及[便携版说明](portable.md)。没有提交、推送或发布Release。
- 四宿主专项样本及只在专项服务启用的诊断入口已准备，普通文件和普通生产包不会进入专项执行。该历史阶段新增五项**尚无四宿主真实任务窗格通过报告**：当时 Office 受登录／产品授权提示阻挡；桌面操作收到 Esc 停止信号后停止，未在扩展样本中执行新增动作。未更改宿主注册或机器信任，也未把替身测试算成实机通过。

接续实机验证时使用`node scripts/prepare-extended-check.mjs`生成新一轮独立目录，按该目录`CHECKLIST.md`逐项操作；专项服务的启动锁禁止重放旧轮次，缺接口、人工完成或未执行项不能计原生通过。实际分页、PDF内容及结果路径仍须在原生界面核对，最终打印由用户提交。使用范围详见[扩展能力说明](extended-features.md)。

## 五项缺口首轮实现与集成记录（已由上方收口记录更新）

- 新增8个注册功能：表格列宽、换行、表头，打印前检查，另存副本、导出PDF，重复／漏填检查，固定模板生成通知。延续紧凑常用入口，新功能可从分类目录或短句进入。
- 通用契约增加布局／打印按需快照、参数表单、结果状态、报告行定位与不透明结果按钮。表单打开后范围改变会阻止沿用旧参数；通知等表单可从预览返回修改并保留输入。
- 排版与打印保留原始状态并回读，缺少合并／保护等可靠检查时拒绝写入或明确原生指引。外部保存／新建与原稿格式恢复分开，取消、指引、下载交接不会误记为已保存。
- 重复／漏填按显式选择列及比较规则只读执行，包含隐藏／筛选行，错误记录排除并报告；结果完整计数、展示最多200条，并核对原范围后定位。通知五项必填、完整预览、创建新文档，原稿不替换。
- Office Excel PDF 因无法可靠指定整个工作簿范围，在选择位置及读取导出字节前显示原生指引；WPS 表格 PDF 仅在全工作簿（含图表表）目录完整、全表可见且目标目录可靠时自动导出，忽略各表打印区域。首版保存范围固定为整篇／整个工作簿。
- 最终集成验证：20 个测试文件、**887 项 Vitest 全部通过**，TypeScript 类型检查与 Vite 生产构建通过。Office 与 WPS 新任务分别有87项、111项专项替身测试，覆盖真实注册 feature 到 runner／adapter 的衔接；这些结果不代表真实宿主验收。
- 浏览器回归覆盖排版三项与打印的预览／确认／恢复、保存和 PDF 参数及降级状态、重复／漏填计数和原始行定位、通知五项必填／完整预览／返回修改／独立生成。故障注入验证执行失败保留草稿、检查范围变化时清空旧列选择；最终生产页面13项交互检查通过，控制台0错误／0警告，350px大字号界面无横向溢出。截图与临时测试页保存在忽略目录 `output/playwright/`。使用范围和实机复验条件见 [扩展能力说明](extended-features.md)。
- 本轮未更改用户真实Office／WPS文档、宿主注册或机器证书；没有重打便携ZIP、提交或推送。这些新增能力仍待逐宿主真实任务窗格验收。

## 历史阶段：侧栏改为紧凑的常用入口与功能目录

- 根据用户对按钮过大、难以容纳更多功能的反馈，将逐项大卡片替换为最多4项的两列常用功能入口；文字和表格按当前宿主分别展示适用功能。
- 新增 `src/ui/FeatureBrowser.tsx`：默认收起的“全部功能”按文字、段落、表格及其他分类，展开后可搜索名称、描述或指令短句；未识别的新功能仍会出现在目录中，功能开关和宿主能力检查继续生效。
- 收紧顶部介绍、文件信息、输入框及留白；常用按钮默认40px高，保留可切换的大字号模式，极窄窗口自动改成单列。预览、结果和错误位于功能入口之前，确认、取消和恢复仍由原执行器处理。
- 同一1280px浏览器视口下，原文字功能卡片为82～101px高，六项列表约598px；新版默认功能区（常用入口加折叠目录）约158px，整个助手面板从1218px缩至560px。
- 类型检查、382项Vitest、生产构建、修改文件的格式检查和差异空白检查通过。浏览器回归覆盖目录搜索／清空／无匹配、键盘展开收起、参数输入与取消、字号18→22→18、合计450.5、平均值112.625及只读查询；350px窄屏、280px极窄屏和大字号布局无横向溢出。以上为浏览器验证，本轮未重复进行真实Office／WPS任务窗格验收。
- 截图和临时浏览器检查脚本保存在忽略目录 `output/playwright/`。便携ZIP未重新打包，尚未包含本次界面调整。

## 历史阶段：平均值功能完成，WPS 当时设备实机通过

- 按可并行的模块拆分平均值开发，并由不同模块交叉审查：功能与指令、Office 读取、WPS 读取、公共快照执行器及原生诊断分别实现／复核。修复了重复无效指令造成的解析卡顿，并恢复“求一下平均值”“看看一下平均值”等短句兼容。
- 新增 `sheet.average` 只读查询。仅计入带原生数值类型的有限数字；文字数字、空白、布尔值不计入且分别说明数量；范围含错误单元格时拒绝计算；缺少或不可靠的原生类型、完整行范围时不提供平均值。包含选区内隐藏行和筛选行，结果只显示在助手中，不写回单元格。
- Office.js 在读取平均值所需的类型矩阵时按需加载 `valueTypes`；WPS 通过原生单元格引用和 `WorksheetFunction.IsError` 探测类型，缺接口或探测不稳定时安全拒绝。求和路径仍按原样读取。
- **本机 WPS 12.1.0.19770 开发接入实机通过。** 专用 `OfficeHelper-Native-Test.xlsx` 的 A1 标记及 B2:B5 四个值经界面核对。通过真实 WPS 表格任务窗格依次验证取消的预览不能执行、平均值112.625、既有合计450.5、无恢复记录；报告 `sheet-average-passed` 标记 `readonly:true`，验收期间原生快照未变化。
- 历史设备观察：Office／Word 与 Excel 程序可见启动试验中，Excel `/x` 能显示指定专用样本窗口；当时再次启动 Excel 时，窗口标题显示“未经授权产品”，并出现“登录以设置 Office”提示，尝试启动 Word 时没有返回可操作窗口。因此该阶段新增 Office 平均值与 Word 格式没有真实任务窗格验收记录；该登录阻挡不代表顶部记录的本机当前状态。
- 补强 WPS 专用样本生成器测试：覆盖带命名空间、单引号 `dimension ref`、含 `sheetPr` 的无范围节点，以及注释内包含伪标签的模板；生成的隔离 Excel 样本中5个 XML 部件均可解析，B2:B5数值及范围 `A1:B5` 核对正确。当前打开的 WPS 样本没有被重写。
- 自动验证：Vitest **382 项全部通过**，TypeScript 类型检查通过，Vite 生产构建通过；便携隔离检查 **31 项通过**（2项服务、12组证书、19项控制器）。Office/WPS 适配器和只读诊断均有独立替身测试，但这些不替代本机 Office 真实验收。
- 当前 `output/portable/OfficeHelper-0.2.1-win-x64.zip` 是此前构建的忽略产物，不含这次源代码新增的平均值；源码验收通过不代表ZIP已更新或发布。
- 当前 WPS 开发注册已恢复为正常 `/wps/writer/`、`/wps/sheet/` 地址；便携注册保持原有18765地址。带测试令牌的5173诊断服务已停止；本轮没有提交或推送。

### 后续

1. Office 登录／授权状态可用后，在专用 Excel 样本真实验收平均值，并在 Word 验收段落格式；不可将启动窗口或替身结果写成任务窗格通过。
2. 按需重新构建便携包并生成新校验值，之后才交付包含平均值的新包；旧 ZIP 不覆盖性需先确认。
3. 继续检查错误值、文字数字、空白、布尔值及隐藏／筛选行在其他宿主版本上的真实边界。

## 历史阶段：新设备便携包重建与校验完成

- 2026-11-27 在新设备继续，源码产品版本保持 `0.2.1`。修复便携 Office 清单版本映射：旧值 `0.2.1.0` 被微软校验器以低于1.0拒绝；现改为 `1.0.2.1`，最终包的微软清单校验通过。开发清单及加载项ID未改。
- 最终ZIP为 `output/portable/OfficeHelper-0.2.1-win-x64.zip`，40个文件、34,646,677字节，SHA256为 `61cc733aba97ee0b0aac89e50d873851e55536a7475dd0c22ac943b8c35fb002`，与校验文件一致，尚未发布Release。
- 包内Excel样本的A1:B5实际有5行10格，B2:B5为120、85、45.5、200，合计450.5；当前模板没有可选的dimension节点，范围按单元格地址核对。Word样本两段正文的显式单倍行距和零首行缩进通过检查。7个前端assets与生产构建逐文件一致，ZIP的CRC32检查通过，未发现开发源码、诊断令牌或私钥。
- 最终ZIP已实际解压到中文及空格路径，在PATH不含系统Node/npm的子进程中使用包内Node，HTTP与校验开启的HTTPS均通过；localhost、IPv4／IPv6回环访问、诊断页面不发布、正常停止及18765／18766端口释放通过。仅复用本机既有便携证书，未改系统信任或宿主注册。
- 本会话259项Vitest和类型检查通过，本轮生产构建及31项便携隔离检查通过。证据保存在本机 `output/verification/portable-20261127.json`、`portable-runtime-20261127.json` 和 `office-manifest-20261127.txt`，不随Git迁移。
- 本机实际检测到Word／Excel `16.0.20625.20108` 和WPS `12.1.0.19770`；便携证书有效且已受信任，开发证书不受信任。旧设备WPS `12.1.0.29690` 的新增格式通过记录不能替代本机兼容性验收。
- 用户已同意继续原计划。真实Word新增格式、便携Office完整界面流程尚未完成：桌面操作工具初始化时持续报 `CreateProcessWithLogonW failed: 32`，未能连接实际窗口。本轮没有运行格式专项、点击启动器或改写用户文档；服务检查不能代替界面验收。

## 前次交接：WPS 便携侧栏通过，剩余两项暂缓

- **用户决定：剩余两项先不验收，提交并推送进度，次日换设备继续。** 暂缓的是真实 Word 新格式验收、便携 Office 从首次配置到任务窗格的完整流程；两项均未通过。
- **WPS 12.1.0.29690 的18765便携正常侧栏已通过。** 用户重启WPS并亲自确认加载信任后，文字的字号、加粗／取消加粗、段落居中、倍数行距、首行缩进完成预览、取消、确认与恢复。首行缩进部分选字会预览完整段落，1厘米生效并恢复，其他标题不受影响。
- **便携表格侧栏已通过。** 专用文件 `output/native/wps/OfficeHelper-Native-Test.xlsx` 的 B2:B5 为120、85、45.5、200；取消无写入，确认显示“合计450.5，共4个数字，结果仅显示在这里”。恢复按钮禁用，四格原值不变。
- **Word 网页版只完成上传和阅读。** 用户授权上传专用三段DOCX和测试清单；实际已上传DOCX，阅读成功，切换编辑时提示无法打开文档。专项清单尚未上传，格式脚本未运行，报告没有 `word-format-passed`。本机无可用桌面Word／Excel，桌面授权未确认；本地HTTPS信任也未完成。
- 已修复便携表格样本为空的生成缺陷：微软模板使用带命名空间的自闭合 `x:sheetData`，旧脚本未匹配。源码现支持带／不带前缀、自闭合／成对节点，并对缺失或重复节点报错；实际模板和结构变体的XML检查通过。**本地旧ZIP尚未包含此修复，需重新打包；修复后的包尚未实机验收。**
- 提交前259项Vitest、31项便携隔离检查、类型检查和生产构建通过。此前便携启动器在中文与空格路径、无系统Node/npm环境的开始／打开WPS／停止及释放18765端口通过；未安装Word／Excel时按钮禁用。

## 历史交接：换设备接续步骤

先拉取同一分支并读本文件，再读 [验证记录](verification.md) 和 [宿主接入](host-integration.md)。新目录可执行：

```powershell
git clone --branch codex/portable-office-window https://github.com/z1225037649-cmd/office-helper.git
Set-Location office-helper
npm.cmd ci
npm.cmd run typecheck
npm.cmd test -- --configLoader runner
npm.cmd run build -- --configLoader runner
```

已有克隆先确保本地工作已妥善处理，再 `git fetch origin`、切换上述分支并 `git pull --ff-only`。不要重新建框架或把历史最小场景当作全部验收通过。

- Git同步源码、测试和文档；`node_modules/`、`dist/`、`output/`、`.local/`、证书、测试令牌、WPS注册项及登录会话均不随Git迁移。不要复制旧设备私钥；在新设备按需重新配置宿主及本机信任。
- 便携包在Windows x64上先生产构建，再 `node scripts/build-portable.mjs`。新包输出到 `output/portable/`，生成新的SHA256；旧ZIP的校验值仅保留在 [便携版说明](portable.md) 的历史构建记录中。
- Word专项仅重新生成文件：`node scripts/prepare-native-check.mjs --word-format`。输出 `.local/office-word-format-check.xml`、`.local/word-format-check-url.txt` 和 `output/native/word-format/OfficeHelper-Native-Test.docx`；测试令牌不得提交。服务和证书配置见 [宿主接入](host-integration.md)。
- 若重建WPS三段样本，先 `npm.cmd run prepare:native`，再 `node scripts/prepare-wps-fixtures.mjs`，输出到 `output/native/wps-paragraphs/`；只操作专用验收文件。

### 前次续开发：WPS 行距、首行缩进开放并验收通过（开发接入）

- WPS 12.1.0.29690 正常文字侧栏已开放倍数行距和首行缩进，沿用完整段落预览、确认和单步恢复。支持 `行距设为1.5倍`、`首行缩进24磅`、`首行缩进1厘米`；仍限普通正文，最多20段／20,000完整段落字符。
- 行距按运行时枚举处理原有单倍、1.5倍、双倍和可恢复的多倍规则，逐段保留规则及原值；固定、未知或不一致规则拒绝修改。首行缩进写磅值前清除字符缩进，恢复时还原原有字符／磅值，参数仍仅接受磅／厘米。
- 原生诊断于2026-11-26 16:02:32.403 UTC报告 `spacing-indent-passed`、`restored: true`。通过1／1.5／2／1.2／3倍行距、0／24／28.35／144磅缩进、混合原值恢复、部分选字、独占结束边界、移动选区恢复、过期预览及后续编辑冲突。另通过字符缩进下字号18→22→18的回归。
- 正常侧栏实机通过：三段1.5倍行距、第一段部分选字对应完整段落的1厘米缩进，各自预览、取消、确认与恢复；其余段落未受缩进影响。WPS恢复后有时需要点击正文刷新版面，回读原值及刷新后的布局均正确。
- 本次诊断恢复的是运行前捕获的内存状态（三段左／右／居中、18磅常规、单倍行距、零缩进），没有覆盖为此前生成文件的左／右／左，也未保存已有的未保存改动。
- 累计259项Vitest测试通过，其中WPS适配器43项、段落43项；类型检查、生产构建与局部格式检查通过。新增原生验收脚本 `src/dev/wps-format-check.ts`，报告通道的单次运行占用检查防止多个任务窗格同时修改测试样本。普通5173服务不带测试令牌，诊断写入停用。

### 前次续开发：WPS 段落居中与正常侧栏验收通过

- WPS 12.1.0.29690 普通正文完整段落读取、居中写入与逐段恢复已实机通过，并开放正常入口；兼容平铺／分组运行时枚举，不假设 Office 数值，完整段落最多20段／20,000字符。当时行距和首行缩进尚未开放，现已完成上方验收。
- 累计240项自动化测试通过，其中 WPS 适配器43项、段落24项；类型检查和生产构建通过。覆盖部分选字、多段不同原值、独占结束边界、移动选区恢复、后续编辑冲突、缺失接口和部分写入失败。
- 审查修正两处边界：完整段落超限仅禁用段落操作，不影响少量选字的字号／加粗；恢复凭证复用已验证的写后段落状态，无法回读时拒绝恢复。插入光标即使返回右侧字符也不再视为选中文字。
- 增加可复现三段验收文件生成脚本 `scripts/prepare-wps-fixtures.mjs`，原对齐为左／右／左，输出到 `output/native/wps-paragraphs/`；开发诊断加入段落接口探测及居中／恢复检查。
- 原生诊断最终 `passed`：2026-11-26 14:20:04.646 UTC（北京时间22:20:04）。验证三段居中及各自原值恢复、部分选字、取消、移动选区恢复、独占结束边界、过期预览、恢复冲突和插入光标拒绝；专用文件恢复原始状态。
- 正常文字侧栏的空选区提示、完整段落预览、取消无修改、确认居中及恢复、字号18→22→18、加粗及恢复、26字符／18磅读取均通过，测试文件已保存为原始格式。早前 Escape 中止记录已由本次完成记录取代。
- 实机发现窄侧栏的预览／错误反馈容易落到视口下方，已补显式自动滚动并保留预览标题键盘焦点。修复后文字空选区错误、完整段落预览，以及表格默认／大字号的合计预览和结果均已实机回归，反馈可见，预览确认／取消按钮完整显示。
- 用户完成 OfficeHelperSheet 加载信任提示后，正常表格侧栏通过 B2:B5 合计450.5、取消无写入和只读结果；查询不启用恢复。大界面字号显示正常，已恢复默认字号；多步指令“算合计并删除单元格”仅给出澄清，四格仍为120、85、45.5、200。

## 已完成的本轮里程碑

**按用户选择继续 WPS：文字加粗／取消加粗与恢复完成，并在当前 WPS 的5173开发接入中实机通过；表格合计也已复验。**

- WPS 12.1.0.29690 文字真实任务窗格：字号18 → 22 → 18磅、加粗／取消加粗及两种方向恢复通过，专用文件最终还原为18磅常规文本。WPS 表格专用文件 B2:B5 合计450.5通过，没有改写单元格。
- WPS 加粗只接受粗细一致的选中文字，每次只写目标格式属性；快照和恢复核对正文、字号、粗细及文档／Range归属，拒绝过期预览和后续编辑冲突。写入或回读失败会废弃旧恢复凭据并提示使用WPS原生撤销。普通正文段落居中、倍数行距及首行缩进均已开放并验收。
- 修复便携控制器对WPS自定义安装目录的识别：注册表优先，缺失时校验运行中进程的绝对 `wps.exe` 文件路径。本机实际识别成功；无注册项且WPS未运行仍无法识别。
- 此前演示和Word适配器已实现加粗／取消加粗、段落居中、明确倍数行距、明确首行缩进；Word新增格式仍待真实宿主验收。Excel保持现有合计查询。
- 指令仅接受完整的支持句式；未知余文、否定、多步要求、冲突数值和不支持单位要求澄清。例：`加粗`、`取消加粗`、`段落居中`、`行距设为1.5倍`、`首行缩进24磅`。
- 预览列出完整段落、原值与目标值；每次最多20段／完整段落20,000字符。逐属性写入，逐段恢复；完整段落内容或所读格式发生变化、切换文件时拒绝过期操作或冲突恢复。
- 字号8–72磅、0.5磅精度；行距1–3倍、0.05倍精度；首行缩进0–144磅，厘米会换算至0.05磅后预览。不接受字符数参数或编号段落缩进；WPS可保留并恢复原有字符缩进。Word拒绝无法确认显式倍数规则的行距，WPS拒绝固定、未知或无法精确恢复的规则。
- 参数按钮只填入操作前缀并聚焦输入框，由用户补齐数值。

## 验证与环境

- 类型检查、259项Vitest测试、生产构建通过；测试和构建使用 `--configLoader runner`。WPS适配器43项、段落43项测试通过。格式检查结果和完整范围见 [验证记录](verification.md)。
- 31项便携隔离检查通过（2项服务、12组证书、17项控制器）。当前PowerShell执行策略会阻止直接npm脚本，使用仅当前测试进程的ExecutionPolicy参数运行两个隔离`.ps1`测试；没有更改机器策略或系统证书信任。
- 浏览器演示已检查四项新功能的预览、确认和恢复，以及350px窄侧栏的大字号预览。
- 前一设备未检测到Word／Excel；新设备已检测到相应程序，见上方最新进度。WPS12.1.0.29690文字／表格记录存于前一设备 `output/native/results.jsonl`，不随Git迁移。
- 新设备`dist/`与v0.2.1便携ZIP已重新构建并核对样本。v0.2.0及旧v0.2.1产物记录保留在验证文档的历史章节，均不随Git同步。
- 前次开发验收收尾已启动不带测试令牌的5173普通服务，两个WPS开发注册节点恢复日常入口，报告通道返回403；本次18765文字和表格便携入口也已实机通过，信任提示由用户处理。本轮没有安装Microsoft Office或购买授权；新设备需重新启动服务并配置入口。

## 历史后续执行顺序（已由顶部当前状态更新）

1. **完成新设备上的两项Office验收。** 便携包重建、样本与校验值检查已完成；恢复桌面工具连接后，先使用本机已安装的Word／Excel及已有受信任的便携证书检查真实窗口和任务窗格。开发证书仍不受信任，不得把便携信任状态套用到3443开发服务。
2. **完成真实Word新增格式专项和便携Office完整流程。** 专项需实际宿主同时报告 `word-format-cleanup-verified`、`word-format-passed` 且 `restored:true`；便携Office需补首次配置、真实窗口和任务窗格完整流程。只操作独立验收文件，不关闭或保存用户其他文档。前一设备Word网页编辑失败原因尚未定位，本机可优先桌面验收；历史字号最小场景不覆盖新格式。
3. **补充WPS复杂场景验收。** 开发接入的居中、倍数行距、首行缩进及正常侧栏已通过；复杂文件、保护状态、多窗口和原生撤销交互仍需专项实测。保留现有普通正文范围及可恢复规则限制。
4. **WPS表格后续扩展先做只读平均值查询。** 明确非数字／错误／隐藏行边界，不写回公式，保留合计现有语义和测试；列宽、换行和表头格式随后分别设计恢复契约。

下一轮先读本文件顶部的当前范围，再读[一阶段开发、验收与后续阶段承接计划](phase1-development-acceptance.md)和[路线图](product-roadmap.md)；下方历史分批顺序不能取代当前五组任务及后续承接要求，无需重复做产品调研或重建框架。

## 2026-12-09 固定 5204 三来源六行合并 XLSX（下载与文件级读回检查点）

本轮真实下载为 `C:\Users\user\Downloads\合并结果 (24).xlsx`，大小 **8,570 B**，SHA-256 `6435c7b2139b85ced5474e5ce9c290b4142e14b79f03aa2785ab6182a5c298a5`，文件时间 `2026-12-09 23:22:05 +08:00`。production 窗格 UIA 观察显示 `5204d0c7abf0`；完整 build ID `5204d0c7abf0ad81258dc5703bbed4e7773f650e3ae6edc57e28f9d6c6819421` 与固定 URL 由本轮可见聊天／工具快照和 `public/acceptance-current.json` 交叉引用。宿主为 `phase1-excel-host-20261202-r2 - Excel`，未重启或重复注册。

按 `tsvThenCsvThenNew` 顺序实际导入 `入库 表格.tsv`（2 行）、`原始,名单.csv`（3 行）、`00-new.csv`（1 行），共 6 条业务记录；未执行清洗，界面记录 5 个异常候选。独立文件读回将输出与冻结 oracle `oracle.json` 逐格比对，42/42 值和类型匹配，结构与无公式检查通过。14 个空字符串单元格在 XML 中均为显式 `str` 单元格；前后空白与单元格内换行保留。六条记录、文件散列、oracle 身份及证据引用见[本轮独立证据](../.local/phase1-merge24-closeout-20261209-r1/merge-24-closeout-evidence.json)。原下载只读保留；专用工作副本另存于同目录 `work-copy/`，未覆盖下载原件。

12 月 8 日旧下载账本仍是既有 5 条，最后一条仍为 `合并结果 (4).csv`；本轮文件是 12 月 9 日独立事务，没有回填旧记录。用户协助点击前两个文件选择器，证据仅来自聊天记录。当前目录没有本轮合并截图；旧 `codex-01..06.png` 时间早于此次事务，未作为本轮截图。`merge-24-native-observation.json` 是 UIA 树；`merge-24-codex-tool-timeline.json` 是 UIA／聊天快照，不是精确鼠标事件日志。

此处只关闭固定 5204 的真实下载与文件级 oracle 读回检查点。Excel 对工作副本的正常打开、逐项可见内容和原稿保护仍待完成；本记录不扩大为完整 S1 或一阶段总验收通过，所有历史 FAIL 和开放项按原登记保留。

### Excel 工作副本首开观察（部分，仍开放）

在原 Excel 进程内通过“文件 > 打开”打开独立工作副本 `merge-24-work-copy.xlsx`，未重启或重复注册宿主。文件已载入，但 Excel 将它置于“受保护的视图”，黄色安全栏提示文件来自 Internet 并显示“启用编辑”。没有点击该按钮，也没有保存或覆盖文件。当前画面显示工作表网格，但此线程没有连接 Excel 文档读取工具，且截图仅作为当前聊天工具输出显示、未保存成本地图片，因此不能登记逐项可见内容通过或普通非保护视图通过。

打开后对 Downloads 原件、工作副本、三份夹具及冻结 oracle 的字节数和 SHA-256 复核均与打开前记录一致。独立副本和源文件保护检查通过；Excel 非保护视图及逐项视觉验收仍开放。当前线程的工具发现仅返回 Artifact Session 表格编辑能力，没有连接 Excel 文档读取工具，不能用其他表格接口替代。本轮后续继续交接矩阵中已准备的 WPS 静态修复副本首显检查，并保留本 Excel 项待具备受支持的读取能力后完成。

## 2026-12-10 固定5204 merge-24 Excel受保护视图可见性补证（只追加）

[本轮限定结果](../.local/phase1-merge24-excel-visible-20261210-r1/result.json)补充此前首开时点，未改写旧结论。既有Excel窗口 `merge-24-work-copy [受保护的视图] - Excel`、工作表“合并结果”、100%缩放下，实际Computer Use顶/底两视图覆盖A1:F7：六个表头、Ada/Bob/Ada/空姓名/Ada/Zed六行顺序、来源文件及记录号可读；B4分两行显示first和continued，未见裁切或覆盖C列，末行Zed／00-new.csv／1可见。AX显示语义42/42；精确首尾空白、LF、类型及14个显式空串只引用既有文件级42/42，不以视觉代替。

有效截图与AX分别保存于新目录 `top.jpg`、`lower.jpg`、`top-ax.txt`、`lower-ax.txt`，其大小/SHA载于结果。早先暂存lower图片含无效前缀，原件保留且排除；top已由本轮实际快照重存。新图是此次工作副本观察，不能冒充23:22下载截图或点击前基线。未点击启用编辑，未改值/格式/尺寸，未保存；AX显示分页预览禁用，未调用。观察后原下载、工作副本、三夹具及oracle大小/SHA均与旧closeout相符（6/6）；两份XLSX仍8570B、SHA `6435c7b2139b85ced5474e5ce9c290b4142e14b79f03aa2785ab6182a5c298a5`。只证明字节与SHA保持，不声称严格九字段或全内存相等。

本次关闭的是受保护视图下的可见性局部检查点；普通编辑、保存关闭复开门继续开放。新增完整S1关闭0，原15项、历史FAIL及 `overallAcceptanceComplete=false` 保留。WPS旧静态样本、Keep链和无表标题已封子例不重做。

### 2026-12-10 Excel 日期拒绝分支真实入口检查（限定记录，工具阻挡）

- 记录时间（Asia/Shanghai）：2026-12-10 03:03:35；证据：.local/phase1-excel-date-guard-20261210-r1/result.json；冻结预期：frozen-checkpoint.json。S1-MERGE-02 / normal-single-source-export-refuses-lossy-9999-date 的 Excel 分支尚未通过，不继承旧 WPS 分支通过。
- 未重启或重复注册现有 phase1-excel-host-20261202-r2。实际原生 AX 显示 production 5204d0c7abf0 及完整 5204 快照 URL；这不替代完整宿主/SDK/bridge/实际加载字节绑定。
- 已创建 boundary-date-edges-excel.xlsx 独立工作副本，9057 B、SHA-256 86331d231b852f9d56cd864ea3af4e655eb2534a89a41d2c1ea1acfe4cb7316d。原生文件选择器已真实打开且 AX 核对完整副本路径。set_value 超时后通过只读 AX 确认路径确实已填入，未重复设置。
- “打开”动作被 Computer Use 跨进程目标验证拒绝：点位落在 msedgewebview2.exe 打开(&O)，目标为 EXCEL.EXE。激活现有 Excel、刷新后规定重试一次仍拒绝。真实截图/AX/工具错误保存于 08、10、12、14、15 与 actual-tool-timeline.json；01 为被其他窗口覆盖的观察，明确不当作本业务子例证明。没有猜测句柄或解除保护。
- 当前停在文件选择器，尚未导入成功、未配置范围、导出点击0、未观察日期拒绝；Downloads 仅有阻挡时清单，不能声称已完成导出前/立即后/稳定后无新增检查。所需冻结预期仍为 Typed Boundary!C4:H7、1来源/3行/6列、未清洗，拒绝输出 E4←原 G7 的9999日期无损导出。
- 本检查区间源夹具与独立副本 bytes/SHA/mtimeNs/ctimeNs/birthtimeNs 五字段均一致；不重置历史 ctime FAIL，不扩大为全身份/内存通过。merge24 原下载与工作副本仍为8570 B、既有6435c7…c298a5 SHA完全匹配。
- 下一实际动作：用户仅点击当前已填好路径的“打开”一次；恢复后再核对真实范围/映射/未清洗，获取导出前清单，进行一次正常导出拒绝与立即/稳定后目录复核。普通保护视图编辑保存门、完整S1与总验收均继续开放；newlyClosedS1=0，overallAcceptanceComplete=false。原全部旧字节及历史FAIL保留。

### 2026-12-10 Excel 5204 日期边界正常导出拒绝（用户协助打开后的新证据，只追加）

S1-MERGE-02 / normal-single-source-export-refuses-lossy-9999-date 的 Excel 分支已完成本次真实产品行为检查。证据见 [result.json](../.local/phase1-excel-date-guard-execution-20261210-r1/result.json)。用户报告点击已填好路径的文件选择器“打开”；该点击本身仅有本对话报告，之后 Computer Use 实际观察到工作簿已读取、工作表 Typed Boundary，不能伪造点击前截图或精确点击时间。前一目录的工具阻挡结论和全部旧字节保留，未追改成当时成功。现有 phase1-excel-host-20261202-r2 未重启、未重复注册；原生 AX 再见 production 5204d0c7abf0 与完整固定5204快照URL，只证明界面标识和URL，不扩大为实际加载字节或完整SDK/bridge绑定。

实际设置并读取 Typed Boundary!C4:H7，移出旧三来源内存批次项后只加入该日期范围，界面为1来源、3行、6业务列，映射 ID／Phone／Count／Active／Created／Formula，未选择清洗规则。AX三条日期依次为1900-02-28T23:59:59.999Z、2024-02-29T12:34:56.007Z、9999-12-31T23:59:59.999Z，原始行号5、6、7。独立ZIP/XML核对源与副本24格一致；源中真实公式节点为1，另两项为公式风险字符串，不能把源夹具登记为0公式。

北京时间2026-12-10 10:09:20正常点击“下载合并结果 XLSX”恰好一次，真实AX和完整可见错误截图31显示：“无法生成 XLSX：第 4 行第 5 列的日期无法无损导出为 Excel 数值日期（日期时间显示与原值不一致）。” 对应输出E4←源G7。Downloads在10:08:33开始的点击前账本、10:09:23立即后账本、10:09:48稳定后账本均120项（119个普通文件逐个SHA-256，1目录只记身份），无新增、移除或五字段变化；子目录未递归，下载目标为Downloads根目录。此处只登记本分支精确拒绝与零下载的局部产品行为通过，不继承旧WPS通过。

本次导出前后，源夹具、专用日期副本、merge24原下载及工作副本各自bytes／SHA／mtimeNs／ctimeNs／birthtimeNs均5/5稳定；日期两件仍9057B、SHA 86331d231b852f9d56cd864ea3af4e655eb2534a89a41d2c1ea1acfe4cb7316d，merge24两件仍8570B、SHA 6435c7b2139b85ced5474e5ce9c290b4142e14b79f03aa2785ab6182a5c298a5。但日期副本对最初冻结copyBefore只有严格4/5：ctimeNs由1796805816696761300变为1796867025788716900，原因未知，保留FAIL，不重置基线也不归因UI或产品；源对冻结基线5/5。没有启用编辑、改内容/格式/尺寸、安全设置或保存，也没有重导merge24。

实际截图、AX、工具时间线、前/立即后/稳定后账本、身份比较及独立输入复核均保存在上述新目录。普通非保护视图编辑保存复开门、完整身份/内存和宿主绑定仍开放；本轮新增完整S1关闭0，原15项及全部历史FAIL保留，overallAcceptanceComplete=false。下一步依既有开放矩阵选择尚未完成且具备当前前置条件的独立业务子例，继续先冻结预期再取真实证据。

### 2026-12-10 13:48:48（Asia/Shanghai） S1-RECORDS-02 本轮独立工作副本可编辑性预检受阻

证据目录：`.local/phase1-excel-nonempty-cross-20261210-r1`。冻结合同为 `frozen-checkpoint.json`，真实结果 `result.json`，本轮实际工具续接时间线 `continuation-tool-timeline.json`。沿用既有 Excel 宿主及本事务 04/05 AX 的 production · 5204d0c7abf0；未重启、重复注册或扩大为全资源/SDK/bridge 绑定证明。

实际正常打开专用 A 副本。Explorer 元素 51 缓存不可用错误原样保留；新截图输入后已见“打开方式 > Excel”。首次打开遇原生“对话框打开时，Excel 无法执行该操作。请关闭对话框，然后继续。”，关闭普通错误后使用现有原生打开文件名框提交 A 路径。31 窗口枚举及 32 截图/AX 确认 `nonempty-a-5204 [受保护的视图] - Excel`、来自 Internet 保护提示、100%缩放、A1=Name/A2=Ada/A3=Ada、原生撤销禁用。未点击启用编辑，未改内容/格式/尺寸、未保存。

合同在可编辑性前置门停止：B尚未打开验证；未建立 A3 apply、非空产品history或有效undo receipt，未运行30秒跨簿任务、未声称真实STALE_SELECTION及拒绝后状态保留/正常恢复。本子例保持 BLOCKED/OPEN；标题/网格/磁盘hash不替代全局targetId或完整内存。

33/34 文件级复核：sourceA、sourceB、copyB 各5/5稳定；copyA大小8932B及SHA-256 a30cf5d1561cf22a7cd6bfddc5099d77ece3dc64eadca9e6e647709145762444、mtimeNs、birthtimeNs保持，但ctimeNs 1796805807568389300 → 1796881446206733700，严格身份 **4/5 FAIL，原因未知**。四件内容SHA均保持；不将此升格为完整原稿/副本身份通过。

全部旧字节、历史FAIL、旧开发版本同值报告均保留；本轮不是12月8日旧5件，不重做merge-24下载/WPS静态/Keep/已封无表标题。新增完整S1=0，新增封闭业务分支=0，overallAcceptanceComplete=false，总验收未完成。下一独立候选为 S1-RECORDS-01 当前5204跨来源类型组合只读报告，先冻结2来源/8行/6列与扫描8、重复1行1组、漏填2格2行、空键跳过2、错误0、详情3，再实际执行。

### 2026-12-10｜S1-RECORDS-01 当前5204类型组合：部分证据，规则输入门仍开放

独立新事务证据：`.local/phase1-excel-typed-report-5204-20261210-r1/`（result.json、README.zh-CN.md、实际截图/AX、actual-tool-timeline.json）。沿用Excel窗口788290，原生AX实际显示production · 5204d0c7abf0及固定快照URL；未重启/重复注册。旧日期来源已实际移除（17号AX，仅空来源列表，旧警报仍在）；两个正常选择器按顺序导入boundary-typed.xlsx的Typed Boundary!C4:H7三行，再typed-key-text.csv五逻辑记录。50/61号AX确认2来源、8行、6业务列及四来源追踪列；六列映射逐项一致。

64号限定AX显示比较：表头10/10、8×10预览位置80/80，仅空白归一化显示语义，未冒充精确空格/LF/类型或新下载文件读回。独立输入review是此前代理轮磁盘核对本轮落盘，48业务位置按合同解释一致；源XLSX真实公式节点1（H5=E5+1、缓存1），产品投影合同为表达式文本。62/63号同一输入/oracle的大小、SHA、mtime/ctime/birthtime五字段共15/15保持。

当前状态PARTIAL_AT_RULE_CONFIGURATION_UI_INPUT_GATE：只勾选Count判重，Phone/Active与必填尚未完成。真实中间报告为扫描/实际8、重复3行1组、漏填0、跳过空键1、错误0，详情合并行6/7/9、CSV逻辑2/3/5；不是冻结报告通过或产品规则FAIL。冻结终态仍须Phone+Count+Active判重、Count+Active必填，重复1/1、漏填2格2行、跳过2、错误0和CSV逻辑记录2/4/5三详情。

旧合并结果(24)下载浮层的点击被Computer Use目标进程校验拒绝（msedgewebview2.exe/EXCEL.EXE不匹配）；早先键盘可导入，工具会话重置并重绑同一窗口后导航/可见Phone点击没有可见效果。未绕过工具/安全门，未再下载、未清洗、未编辑内容/格式/尺寸、未保存、未点启用编辑。下一动作是普通UI关闭旧下载浮层并恢复窗格焦点后直接补齐现有批次规则，不重新导入。03号无截图，不补造点击前基线。用户协助前两个文件选择器属于先前merge-24事务，本次未新增声称用户点击。

本轮不重计12月8日旧5件、merge-24、WPS静态首显、Keep链或无表标题已封子例；旧ctime/字体树/列宽FAIL及跨簿非空history/undo、普通编辑保存门均保留。下一候选BATCH-LARGE-WPS仅完成只读筛选，尚无WPS5204真实执行，不能拿Excel报告替代。新增完整S1=0，新增封闭业务分支=0，总验收未完成。

### 2026-12-10 16:27（Asia/Shanghai）｜S1-RECORDS-01 当前5204类型组合：冻结报告子检查点通过（DSH协助）

独立续接证据 `.local/phase1-excel-typed-report-final-5204-20261210-r1/`（result.json、08-final-contract-comparison.json、07-current-product-ax.txt、05/06真实截图及12实际工具时间线）。先前目录 `.local/phase1-excel-typed-report-5204-20261210-r1/` 的user-assistance-completion.json、user-assisted-final-report-ax.json与两张full PNG已只读复核并保存大小/SHA引用；原partial result、seal和中间态未改。实际规则操作人是DSH root助手：用户明确授权、Codex先暂停，DSH通过真实UIA完成Phone→Count→Active判重、Count→Active必填及顺序纠正；不是用户亲自点击。Codex续接只做现有窗口788290激活、观察、只读滚动和磁盘复核，没有重新导入/配置、清洗、下载、编辑或保存。

冻结终态独立比较28/28通过：表头/trim开、ignoreCase关；扫描/实际8、错误行/格0/0、重复1行1组、漏填2格2行、空键跳过2、共3详情。当前Computer Use产品AX再次确认固定URL及production · 5204d0c7abf0、原两来源顺序和这组统计；三详情依序为CSV逻辑记录2（合并行6 Phone重复、首见行5）、记录4（合并行8列3 Count漏填）、记录5（合并行9列4 Active漏填）。On/Off属性由DSH最终原生AX证明，当前sky树不提供toggle值；两者报告列序吻合。只按ListItem计三条，不重复计算其子Text；DSH脚本误计及早期DPI裁切截图保留，不判产品FAIL。截图有可视范围裁切，完整详情由真实AX支持，未把视觉当精确空格/类型/公式读回。

11身份比较：同一boundary-typed.xlsx、typed-key-text.csv及冻结oracle，本续接前后大小/SHA/mtimeNs/ctimeNs/birthtimeNs共15/15保持，且对上一检查点15/15保持；源XLSX真实公式节点1的既有结论不变。可见版本只支持局部URL/标签，未扩大为SDK/bridge/资源字节绑定。状态PASS_REPORT_SUBCHECKPOINT_ONLY；普通编辑保存复开、跨簿非空history/undo、严格ctime/字体树/列宽历史FAIL等仍开放，完整S1新增关闭0，完整业务分支新增关闭0，总验收未完成。

下一子例BATCH-LARGE-WPS：仅适用原生WPS固定5204，已冻结单源records-truncated.csv 1218B/SHA 8d8552b0ca807adb5123034269aede96a347a3f07ee52459a57a3826765f01b4；Name判重、无必填、header/trim开、ignoreCase关，扫描/实际202、重复201行1组、其他0；批量恰30详情，选区行3–32对应来源逻辑2–31，行33不出现，两种200/30截断说明均须保留。尚缺本轮WPS5204宿主及空来源/草稿起始态、正常单次导入、汇总/30详情/边界和同保护集合五身份。下一动作先观察当前WPS宿主资格；不重做旧静态样本首显、Keep链或已封无表标题，不用Excel或浏览器替代。

### 2026-12-10 BATCH-LARGE-WPS：正常服务恢复与原生5204入口门（局部，业务未执行）

本轮证据：`.local/phase1-wps-large-batch-5204-preflight-20261210-r1/`，结论 `BLOCKED_AT_NATIVE_WPS_5204_ENTRY_GATE`。这是入口前提未取得，不能登记为批量业务FAIL或通过。前一类型组合报告的 `PASS_REPORT_SUBCHECKPOINT_ONLY`、DSH实际操作归属、旧partial/seal与历史FAIL全部保留。本轮操作人为Codex主线程，经允许的node_repl/@oai/sky进行普通UI；内部并行代理只读入口代码和开放矩阵，没有DSH的WPS界面操作可记。

冻结编号仍为BATCH-LARGE-WPS，仅适用原生WPS产品固定production5204；Name判重、无必填、表头/trim开、ignoreCase关；预期扫描/实际202、重复201行1组，漏填/错误/空键0；批量列表恰30条（选区3…32对应来源逻辑2…31），选区33/来源32不出现，两条200/30截断提示都需真实核对。这些仍是预期，未拿准备oracle充当产品结果。

实际先观察既有窗口265700 `readable-candidate-wps-working.xlsx - WPS Office`，正常工具菜单和WPS加载项对话框显示OfficeHelperSheet/OfficeHelperPortableSheet；Sheet为在线、启用、登记URL `http://127.0.0.1:5173/wps/sheet`。对话框均取消，未改启用/登记。随后实测5173拒绝连接，3443请求失败，5173/3443/18765/18766无监听。用现成Node直接启动Vite普通HTTP5173（session40109，PID20644），跳过会重写入口的predev，不重启/重复注册宿主；三个HTTP请求（指针/正常sheet入口/快照）200，指针和快照元数据为完整5204及production；五个入口文件25/25身份字段不变。此HTTP结论仅证明资源可取，未证明WPS已运行固定资源或SDK/bridge。

服务恢复后真实截图仍无“小帮手”功能区；普通命令搜索“帮我一下”只见帮助/AI/模板结果。Escape/点击工具后的即时截图仍保留搜索浮层（18/19文件名是尝试意图，不是关闭成功）；后经正常Ctrl+N在同一进程/窗口新建专用未保存“工作簿1”，Sheet1/A1、100%可见，原旧静态工作件仍为另一标签，仍未观察到小帮手/任务窗格/固定5204。旧AX“正在打开文档”文本和稀疏树如实保留，没有继续等待或重做旧样本首显。未遇实际安全提示或工具审批拒绝，不虚构安全门。

当前业务导入0、规则变更0、报告运行0、清洗0、下载0、工作簿内容/格式/尺寸修改0、保存0；新空白簿不是产品空批次证据。四保护对象（large CSV、冻结oracle、旧静态源、已开旧WPS工作件）前后大小/SHA256/mtimeNs/ctimeNs/birthtimeNs共20/20一致；基线在初次激活观察后、菜单操作前，不是文件打开前。旧字体树/列宽/ctime严格FAIL没有重置。真实AX和原始JPEG见03–22状态及截图，27为限定结果，28为实际时间线，30为监听实测。

开放矩阵只读排重没有找到可靠的“从未完成、可在当前Excel旁独立执行”的新业务备选：旧66f555类型组合/blank-only/真实导出已执行，5204缺导出是版本回归缺证；不能凭prepared-not-run旧字段另造新例。下一动作保持BATCH-LARGE-WPS：当前精确窗口 `工作簿1 - WPS Office`（265700），经普通既有“小帮手 → 帮我一下”打开窗格，再点“打开固定验收版本 · 5204d0c7abf0”，实际核host=wps&kind=sheet/production5204后才建立空批次、单次导入并核202/201/30。若当前入口仍不可见，保留该入口门并记录精确可观察限制；不重启/重注册/改安全。新关闭完整S1=0、完整业务分支=0，总验收未完成；保护视图普通编辑保存门等原开放项继续保留。

#### 2026-12-10 BATCH-LARGE-WPS入口续查：恢复服务后既有加载项管理器

独立续接证据 `.local/phase1-wps-large-batch-entry-followup-20261210-r1/`。在同一WPS窗口265700“工作簿1”的工具ribbon，Codex主线程经允许的Computer Use再次打开WPS加载项管理器；真实截图显示OfficeHelperSheet仍为在线/启用/5173-wps-sheet，只有确定、取消、禁用控件，没有刷新/重新加载。未切换禁用/启用，正常点击“确定”关闭对话框后仍未出现“小帮手”tab/任务窗格。该确认是普通已启用项确认，未重启、重注册、改变安全设置或工作簿内容/格式/保存。主入口门继续为BLOCKED_AT_NATIVE_WPS_5204_ENTRY_GATE，产品业务仍0次执行，不判业务FAIL/通过。

同四保护对象续查前后五字段20/20、入口5文件25/25不变；5173指针HTTP200仍完整5204。此前80工件入口门封存独审35/35一致（`phase1-wps-large-batch-5204-preflight-20261210-r1/independent-closeout-review.json`），未改其seal/结果。当前需普通界面协助定位的精确目标是“工作簿1 - WPS Office”265700里的既有“小帮手 → 帮我一下”；若出现窗格再显式打开固定5204。无需用户亲自完成所有可逆点击，DSH经已有授权也可协助；未把入口不可见伪称安全阻挡。取得真实WPS5204和空批次前不导入202行，完整S1/总验收仍未完成。

#### 2026-12-10 17:28:43（Asia/Shanghai） BATCH-LARGE-WPS：DSH单次入口按钮续查增量，入口门保持开放

本次独立补充：`.local/phase1-wps-entry-dsh-increment-20261210-r1/`（result.json、baseline.json、self-check.json及independent-self-check.json）。按`.local/codex-supervised-20261209-r1/instruction-07-wps-entry-followup.txt`接续：DSH助手在持续用户授权下，对精确窗口“工作簿1 - WPS Office”（handle 265700）工具ribbon上的“WPS 加载项”普通按钮点击一次；这次操作不是用户亲自点击，也不是Codex点击。Codex本续接仅查读本地指令/已有截图和文件、补记文档，没有追加界面点击。旧preflight及entry-followup的Codex归属、result/seal、全部历史字节与FAIL保留，本段不追改旧记录。

DSH所供点击前/后真实截图为`phase1-wps-large-batch-5204-preflight-20261210-r1/33-wps-live-after-handoff.png`（87056B；SHA256 af3ae00824d4fcabc6e57913b2e7681fc71a92a35429fb9fdde2d31bc3869d99）和`34-wps-addin-button-result.png`（87418B；SHA256 fb6e39a80bc9dfcd49a4af970e41fe22252eb9cea0be9439bb5718d6395d95c9），本次文件读回匹配。直接查看两图：工作簿1为活动标签、旧readable-candidate工作件仍另开标签，工具ribbon及空白A1网格可见，所截范围未见新增小帮手tab、任务窗格或对话框。点击一次与没有新窗口的事件叙述来源为DSH指令；没有本次AX或精确点击时间，不冒充全桌面枚举、逐像素一致或Codex点击前基线。新两图只由本补充引用，未回写旧封存清单。

DSH同时报告5173/PID20644和完整5204/manifest00532dde…指针仍在线；本补充未重复HTTP探测，该报告不证明原生WPS已运行5204。最新入口状态仍为`BLOCKED_AT_NATIVE_WPS_5204_ENTRY_GATE`：原生固定5204资格与产品空批次均未取得。业务动作0（导入/规则/报告/清洗/下载/内容格式尺寸修改/保存均0）；没有再点加载项、注册、重启或改变安全设置。

有界开放项排重见`open-item-screening.json`：未找到可靠“确实未做且当前可独立执行”的其它子项，未将此只读筛选记作验收通过。最接近的S1-FORMAT-01/03（Word首次Compressed/early Body及无Helper的C0）仍缺新探针入口、首次完整包及非保护视图C0；已有记录是历史观察，未声称今天重新核实Word UI。Word BID边界/两材料/取消、WPS静态、typed report、已有Excel导出/报告均排除重复；Portable已有Node31/31不替代剩余runtime/信任前提。下一具体执行条件是取得允许的原生WPS5204入口和空批次，才可做冻结202/201/30；本指令下停止入口重试。保护视图普通编辑保存/跨簿非空history和undo、FORMAT首次包/C0、Portable发行生命周期等开放门保留。新增完整S1关闭0、完整业务分支关闭0，总验收未完成。

### 2026-12-11（Asia/Shanghai）BATCH-LARGE-WPS：开发路由修复已验证，原生入口门仍开放

本轮只修复Vite开发路由：`vite.config.ts`注册`wpsDevEntryPlugin`；`scripts/wps-dev-entry-plugin.ts`将GET/HEAD `/wps/writer[/]`与`/wps/sheet[/]`改写到各自公开包装页并保留query；其他方法和路径不改。`tests/unit/wps-dev-entry-plugin.test.ts`独立测试20/20通过，`npm exec -- tsc --noEmit`退出0，Prettier检查通过。现存5173服务GET `/wps/writer/`、`/wps/sheet/`、`/wps/sheet`及`/wps/sheet/index.html`均为200、189字节；`/acceptance-current.json`返回buildId `5204d0c7abf0ad81258dc5703bbed4e7773f650e3ae6edc57e28f9d6c6819421`及manifest SHA-256 `00532dde186fcf6ef56da8a5516d2b39bf7ac239409d6af5452d6c0dc2345d29`。这些仅证明开发HTTP路由和资源指针可读，不证明原生WPS已加载5204。

本轮只读进程枚举见WPS PID 17264、窗口句柄265700，标题为`readable-candidate-wps-working.xlsx - WPS Office`；未操作窗口或工作簿，且该标题不证明加载项状态。遵循既有指令，没有再次点击加载项、导入CSV或执行业务动作。BATCH-LARGE-WPS继续`BLOCKED_AT_NATIVE_WPS_5204_ENTRY_GATE`：原生固定版本与产品空批次均未证明；导入、规则、报告、清洗、下载、工作簿更改及保存均为0。本轮新增完整S1关闭0、完整业务分支关闭0，整体验收仍未完成。

#### 2026-12-11（Asia/Shanghai）独立 Codex 复核与未封存截图35

在已打开的 Codex 桌面 `office-helper` 项目会话“审查 WPS 5204 入口证据与复核方案”中下达只读复核，并在同一会话收取结论`DEV_ROUTE_FIX_VERIFIED_NATIVE_GATE_OPEN`。复核报告称源码与20项测试无本次范围内实质问题，Vitest 20/20通过；五个本机入口/指针目标的GET与HEAD均HTTP 200，buildId和manifest与当前5173指针一致。该复核没有改代码或文档，也未操作WPS/Excel；它不提供新的原生宿主证据。

复核目录时发现既有结果文件未引用的`35-wps-round2-current.png`。本轮直接读图：1786x970、105395字节、SHA-256 `4c6f60abc083f016f217b07a124d7f63aadfb9d61baa5d33273d993527f59dac`；画面显示空白`工作簿1`、工具功能区和通用“WPS 加载项”命令，截取范围内未见小帮手任务窗格。文件系统创建/修改时间分别为`2026-12-10T10:06:24.4587173Z`和`2026-12-10T10:06:24.4938284Z`；这些是文件属性时间，不足以证明实际拍摄时刻。该PNG没有与之配套的JSON事件/AX记录，结果JSON中也没有引用它，因此只作未封存的历史截图，不证明全局不存在加载项、当前窗口状态、原生5204或产品空批次。封存的preflight `result.json`仍为4800字节、SHA-256 `cd673f4146dee3abbf3f8051fe9db3170becfc0a161d40a255006f6d590bd227`，未被改写；本轮WPS PID 17264/句柄265700的窗口标题仍为`readable-candidate-wps-working.xlsx - WPS Office`。入口门继续开放，业务动作0，完整S1和完整业务分支新增关闭均为0。

#### 2026-12-11（Asia/Shanghai）路由修复后受限WPS UI复核未到达管理器

本轮获用户重新授权，仅对当前WPS窗口进行一次普通“WPS 加载项”管理器入口尝试；禁止启停、注册、重启、安全设置变更、CSV导入及工作簿编辑/保存。目标窗口原处于最小化，先只读校验句柄265700属于PID 17264，再将其还原。还原后标题为`readable-candidate-wps-working.xlsx - WPS Office`；UIA树453个后代节点仍未暴露可调用的ribbon名称，故依据当前窗口截图定位工具功能区按钮。唯一一次坐标点击没有打开加载项管理器，而使当前选中单元格短暂进入未提交编辑态；未键入字符、未执行确认/保存。随后只向仍为前台的同一WPS窗口发送一次Esc取消该临时编辑态，局部ribbon复核恢复普通状态；不宣称文件级身份或全部内存状态独立核验通过。临时截图曾包含工作表可见内容，未将其归档为业务证据或转录单元格内容。

本次没有出现/读取加载项管理器，未核实登记项，也没有成功验证修复后原生入口；不把错误落点记为产品FAIL或原生入口不存在。没有执行导入、规则、报告、清洗、下载、工作簿保存或业务修改。由于这次唯一授权点击未到达目标且出现未提交编辑焦点，已停止后续WPS交互；再次尝试前须取得用户新的明确授权。`BLOCKED_AT_NATIVE_WPS_5204_ENTRY_GATE`、固定5204未证明、产品空批次未证明及完整验收未完成均保持。

#### 2026-12-11 13:50（Asia/Shanghai）另一次受限入口调用仍未打开管理器

用户在后续轮次另行授权了一次普通“WPS 加载项”入口尝试。只读确认现有WPS目标窗口句柄265700/PID17264响应正常；切到前台后，当前工具ribbon截图与UIA命中区域相符，目标为WPS表格进程`et.exe`的`KToolButton`。13:50:02经UIA `InvokePattern`调用该控件一次，返回成功且无异常；没有使用坐标鼠标或键盘事件。之后只读窗口枚举未见加载项管理器、对话框或菜单；13:52:15的顶部窗口截图仍显示普通工具ribbon，没有出现窗格或弹窗。此尝试未验证登记项或固定5204原生入口，不判产品FAIL或加载项不存在。

本次未在WPS工作表内点击、输入或编辑，未发送Esc，未执行导入、改规则、报告、清洗、下载、业务内容/格式/尺寸修改或保存。三张本轮顶部临时截图原件已从系统Temp删除，未纳入项目证据；没有转录其画面中的单元格内容。该轮唯一获授权入口尝试已用完，后续WPS UI重试仍需新的明确授权。BATCH-LARGE-WPS维持`BLOCKED_AT_NATIVE_WPS_5204_ENTRY_GATE`，空批次未证明，整体验收未完成。

#### 2026-12-11 14:11（Asia/Shanghai）Codex主项目会话只读续验

在已打开的Codex桌面 `office-helper` 会话“完成5204版本及Excel合并验收”提交只读续验并收取实际回复。Codex报告其命令均在项目工作目录、退出状态0；本次子任务没有运行测试、操作WPS/Excel或写文件。其复核认为最新记录与现状大体一致，指出本次GET核验未重新执行HEAD、未从文件重新计算manifest哈希，也没有重跑测试；这些限制保留。本线程另于13:46实际重跑定向Vitest（20/20通过）、`tsc --noEmit`（退出0）和Prettier检查（通过），13:52对五个入口/指针GET得到200，并解析`acceptance-current.json`读得buildId `5204d0c7abf0ad81258dc5703bbed4e7773f650e3ae6edc57e28f9d6c6819421`及manifest SHA-256 `00532dde186fcf6ef56da8a5516d2b39bf7ac239409d6af5452d6c0dc2345d29`；当前轮未新增HEAD探测。

Codex只读复核另确认5173由PID20644的Vite监听、当前服务包装页含`./main.js`且无`/src/main.tsx`；WPS登记项仍指向`http://127.0.0.1:5173/wps/sheet/`。它仅用进程查询核实WPS PID 17264与et.exe，未独立取到句柄265700；本线程在13:47及13:50已另行确认该窗口句柄属PID17264。`35-wps-round2-current.png`及preflight结果的字节数和SHA与记录一致；该历史PNG仍无事件/AX配对。开放项筛选实际位于`.local/phase1-wps-entry-dsh-increment-20261210-r1/open-item-screening.json`，结论限定为审查范围内没有可信的当前独立执行项，且未复核当时的Word或Portable前置状态；不是“不可能继续”的穷尽证明。现有范围内没有应临时执行的产品动作，`BLOCKED_AT_NATIVE_WPS_5204_ENTRY_GATE`、业务动作0、整体验收未完成继续有效。

#### 2026-12-11 14:47（Asia/Shanghai）WPS普通加载项管理器入口已到达，原生5204仍未证明

用户另行授权一次普通“WPS 加载项”按钮点击。点击前核实WPS PID17264、句柄265700、标题`readable-candidate-wps-working.xlsx - WPS Office`且响应正常；按钮点位(809,157)命中WPS表格子进程et.exe的`KToolButton`，管理器按钮截图以外未采样/操作单元格。14:47:01单次普通左键后，UIA读到子进程窗口`WPS 加载项`（KxJSAddinsDlg）；14:49只读选择状态为OfficeHelperSheet选中、OfficeHelperPortableSheet未选中，未点击任何管理器内控件。对话框截图只含管理器区域，9384字节，SHA-256 `c92249f9e1bb65a05b9bd9a154ea9ecd7bb1838e4b95716bf181f9570e1ecd1a`，已存于`.local/phase1-wps-entry-manager-click-20261211-r1/wps-addins-manager.png`，对应结构化记录为同目录`result.json`。截图文字为在线模式、启用状态，登记位置`http://127.0.0.1:5173/wps/sheet`；15:04只读`publish.xml`记录的同一OfficeHelperSheet条目URL有末尾斜线`/wps/sheet/`、enable=`enable_dev`，登记文件632字节、SHA-256 `63ba32357c2e3b34022ed7d83e3d01c3bb81d711e8e75ed16fed651a9c7cd61b`。管理器展示省略尾斜线是显示形式差异；两种URL当时GET均200且返回同一189字节包装页。

本次点击修复脚本缺依赖后才执行一次；14:44:03首次预检失败时鼠标未移动、未点击。14:44:52重新只读核实窗口、前台与控件；随后唯一点击成功打开管理器。对话框及UIA树当前仍可见，但管理器未提供“模式/状态/位置”标签值的UIA文本，在线/启用/URL以管理器专用截图为证。本轮没有改变注册、启用状态、安全设置，未重启WPS，没有触发业务窗格或固定5204；无CSV导入、规则、报告、清洗、下载、工作簿编辑或保存。普通入口门的可见管理器子条件已满足，但固定build 5204在原生WPS加载、任务窗格到达及产品空批次均仍未证明；业务动作0，完整S1/完整业务分支关闭0，整体验收未完成。

### 2026-12-11 17:27（Asia/Shanghai）Word 首包与 C0 仍受保护视图阻挡

[Word gates 记录](../.local/phase1-harness-collaboration-20261211-r1/codex/word-native-gates.json)显示：两份隔离输入副本均为 20,634 B，SHA-256 与冻结原件一致。首包副本处于 Word 受保护视图，独立探针未出现，Compressed 采集与下载均未执行；C0 副本只尝试一次 F12，保存被受保护视图禁用，提示出现后取消，没有输出文件。未启用编辑/保存或改变信任、安全状态，冻结原件和旧 ctime 严格失败保持。S1-FORMAT-01/03 新增完整关闭 0，15 项仍开放。继续前需用户分别决定是否解除两份测试副本的保护；若解除，按既定步骤完成首包 Compressed 采集，再用另一副本做无 Helper C0 另存与结构比较。

Harness 后续只读磁盘复核补充：原件当前九字段与准备基线匹配；两份副本的内容字节数及 SHA-256 与原件一致，但准备基线到当前的 ctime-only 严格身份比较均为 FAIL，其它八字段匹配，原因未知。没有首包 ZIP／观察日志或 C0 另存输出；这次复核不含独立 Office/WPS UI 观察，不增加验收关闭数。

### 2026-12-11 18:12（Asia/Shanghai）Harness 协作：Excel 无规则入口子项通过，完整验收仍开放

[Harness 原报告](../.local/phase1-harness-collaboration-20261211-r1/dsh/results.json)记录 Vitest 2939 项、类型检查、Office manifest、Portable Node 35 项、snapshot／integrity 21 项和固定5204静态24检查通过；Portable 两套 PowerShell 检查仍受未签名执行策略阻挡，格式检查仍报140文件差异。未重复广泛测试或改策略／全仓格式。Word文档复核的两个P2已修复并经独立只读核验，Harness原复核按原时点保留。

[Excel 新增原生结果](../.local/phase1-harness-collaboration-20261211-r1/codex/excel-no-rule-5204/result.json)与[路径更正](../.local/phase1-harness-collaboration-20261211-r1/codex/excel-no-rule-5204/result-addendum.json)：固定production5204、新空批次、CSV→TSV，2来源／5行／Name和Note两业务列；两个清洗规则未勾选、零变化、确认按钮可见且禁用，无清洗下载入口。没有确认、下载、容器编辑或保存。[独立复核](../.local/phase1-harness-collaboration-20261211-r1/codex/excel-no-rule-5204/independent-review.json)通过，同5对象同模式九字段45/45前后保持；不扩大为realPath、完整内存／I/O身份。三个输入历史ctime-only FAIL和旧1464差异保留。此为 `PASS_SUBCHECKPOINT_ONLY`，新增完整S1和完整业务分支关闭均0，15条完整S1仍开放，整体验收未完成。

[Word 当前复核](../.local/phase1-harness-collaboration-20261211-r1/codex/word-protected-view-recheck/result.json)仍为首包副本受保护视图，已置前但未选择“启用编辑”；需用户亲自处理这个提示后续做首包采集，C0保存门独立保留。WPS受限只读日志检查没有得到可解释的当前加载事件，原生5204／空批次门继续开放；不由加密／二进制日志或无明文命中推断产品失败。所有历史基线与FAIL保留，完整S1关闭仍0。

### 2026-12-11 17:51—18:40（Asia/Shanghai）WPS包装页资源路径边界修复，原生入口仍未证明

本轮定位到一项无尾斜杠路径差异：Vite 中间件仅改写服务端 `request.url`，浏览器仍保留原始文档URL，因此 `/wps/sheet` 下的相对 `./main.js` 会解析到 `/wps/main.js`。当时根脚本与Sheet脚本同 SHA-256，故该路径差异本身不能证明它导致既有WPS入口缺失；实际 `publish.xml` 的OfficeHelperSheet登记地址仍带尾斜杠 `/wps/sheet/`。

为使两种入口URL都显式取到各自资源，`public/wps/sheet/index.html` 与 `public/wps/writer/index.html` 改为 `/wps/sheet/main.js` 与 `/wps/writer/main.js`。新增两项包装页回归断言，检查两种slash形式都解析到各自脚本。定向Vitest 22/22、`tsc --noEmit`、Prettier和`git diff --check`均通过；现存5173服务上四个Sheet／Writer入口路径均GET 200，返回URI保留原样，对应脚本URL也均GET 200。结构化结果及只含顶部Ribbon的截图见[入口路径复核](../.local/phase1-wps-entry-url-resolution-20261211-r1/README.zh-CN.md)与[result.json](../.local/phase1-wps-entry-url-resolution-20261211-r1/result.json)。

只读Ribbon截图中没有“小帮手”tab；它不覆盖整个任务窗格区域，也不能确定加载链停在哪一阶段。Codex对照源码与历史记录认为登记项、宿主类型和回调名相符，但当前会话是否重新取资源、执行JS或触发回调仍未知；项目本地 `wps-requests.jsonl` 最新WPS User-Agent记录为12月4日，不含当前PID、响应状态或执行事件。本轮未点击WPS控件，也未注册／启停／重启／改安全设置；业务导入、规则、报告、清洗、下载、工作簿编辑和保存均为0。`BLOCKED_AT_NATIVE_WPS_5204_ENTRY_GATE`继续有效，空批次及202／201／30尚未证明，本轮完整S1和业务分支新增关闭均为0，整体验收未完成。

### 2026-12-11 20:06（Asia/Shanghai）Word 首包真实采集完成，复杂结构门仍未通过

用户亲自解除首包副本保护视图后，Codex在Word普通开发人员加载项中核到独立探针固定3fb428构建、connected／idle及空采集记录，仅采一次。实际ZIP21,910 B及JSON1,831 B均完成下载，同字节证据副本与实际下载路径／长度／SHA完成绑定；报告1片、3调用、10事件，captured、close成功及连续ledger精确核验通过，见[本轮结果](../.local/phase1-word-first-package-20261211-r1/native-execution-20261211-r1/15-result.json)与[独审](../.local/phase1-word-first-package-20261211-r1/native-execution-20261211-r1/12-independent-protocol-structure-review.json)。

真实包从19变22部件，原件19部件无删除、10部件字节变化、3个webextension部件新增；strict结构12/19相等，content14/19相等。12段文字／样式保持，但完整body／表格不保持：首行tblPrEx／tblCellMar由1/1变0/0，全部document由1/2变0/1，第9段新增lastRenderedPageBreak。结论为 `CAPTURE_PROTOCOL_PASS_STRUCTURAL_DIFFERENCES_OBSERVED`；仅定位冻结磁盘至本次Word返回之间的差异，不独归因Helper或某个内部步骤。准备中文摘要乱码已保留，核验直接解析真实DOCX及正确source-baseline。

本轮10保护对象九字段90/90保持，历史原件及两个副本ctime严格FAIL继续有效。首包探针已关闭，独立C0通过普通打开进入另一个目标窗口，未主动挂Helper／probe；[C0当前仍受保护视图](../.local/phase1-word-c0-20261211-r1/native-execution-20261211-r1/03-c0-current-result.json)，没有另存输出，需用户亲自处理该副本“启用编辑”后续做无Helper另存对照。本续轮未重复F12或代点提示。early Body、普通保存复开、全结构／字体／内存及SDK绑定、WPS原生5204入口与Portable信任门等继续开放；完整S1新增关闭0，15条仍开放，整体验收未完成。

### 2026-12-11 20:21（Asia/Shanghai）Harness本轮503，C0用户交接

Harness20:10有界只读复核在5/5重试后明确返回HTTP503，预期审查JSON未生成，见[最终服务失败记录](../.local/phase1-harness-collaboration-20261211-r1/codex/harness-review-final-service-failure-20261211-r1.json)。不声称Harness完成本次复核；既有自动门禁和Codex独立协议／结构／台账复核按原边界有效，未重复测试或采包。

[独立C0当前交接](../.local/phase1-word-c0-20261211-r1/native-execution-20261211-r1/05-c0-human-handoff-current.json)仍为自身保护视图、新另存目标不存在；本续轮未调用Helper／probe／Compressed或F12，10保护对象九字段90/90保持且历史FAIL保留。需用户亲自处理complex-c0-input的“启用编辑”后续做无Helper另存对照。首包协议通过但首行结构缺失的结论不变，15条完整S1仍全部开放，新增完整关闭0。

### 2026-12-11 20:48（Asia/Shanghai）C0真实另存／复开与首包三方比较完成

用户亲自解除C0自身保护视图后，普通F12仅另存一次到全新DOCX，关闭并用精确路径复开观察两页，再只关闭；无Helper／probe／Compressed主动调用、编辑、字段更新或再保存。真实输出20,632 B、SHA-256 8cf650eb59ea871f9d20930915b02844dc65439b4a8001a05573d891ca833587，见[C0主结果](../.local/phase1-word-c0-20261211-r1/native-saveas-execution-20261211-r1/13-result.json)。此记录接续此前PV交接，不改写历史。

[三方独审](../.local/phase1-word-c0-20261211-r1/native-saveas-execution-20261211-r1/05-independent-three-way-structure-review.json)确认19部件均有效，相对原件字节12/19、strict13/19、content15/19相同；首行tblPrEx／tblCellMar仍1/1→0/0、全document1/2→0/1，第9段增加分页标记。文字／样式／字段指令／书签／节保持，但完整body／表格未通过。C0与首包的document根／body／表格／12段在两canonical模式一致，整包仍有差异，不把正文一致扩展为全包一致。无Helper主动调用的C0也出现相同节点缺失，仅缩小差异区间，不独归因某组件或内部步骤，OfficePLUS等被动读取未排除。

保存及复开关闭后的10对象九字段均90/90，输出两个关闭区间各9/9；更早ctime-only严格FAIL仍有效。03旧窗口title已保留并另记陈旧元数据；真实输出由精确路径／截图／fresh窗口清单绑定。准备摘要乱码仍留存，直接解析真实DOCX，不改基线。本轮状态NATIVE_SAVEAS_COMPLETED_STRUCTURAL_DIFFERENCES_OBSERVED，完整S1新增关闭0、15条仍开放。首次Body独立入口正在准备；旧Compressed-first门、其它宿主／保护／生命周期缺口及Harness503限制继续有效，整体验收未完成。

### 2026-12-11 21:09（Asia/Shanghai）首次Body独立探针已发布并登记，仍待原生采集

[新分支主结果](../.local/phase1-word-early-body-20261211-r1/09-ready-for-native.json)：build5cdac34c、独立GUID0a413acf，metadata-only初始化，声明后仅一次Body.getOoxml＋sync、15秒终态锁、原串UTF-8／hash／缓存下载。定向21/21测试、独立只读源码审查、16准备文件／SRI重算、manifest校验及默认系统TLS四资源字节回读通过；fake／静态不算原生通过。初始fixture失败、空r2、HTTP第四项记录格式错误和登记脚本解析期错误均原样保留并新建纠正记录，没有改生产模块或旧Compressed-first门。

[官方单条开发登记](../.local/phase1-word-early-body-20261211-r1/07b-registration-result.json)完成，只新增本GUID映射、原6条保留；未改trust／security／catalog／debug或WPS登记。第三专用副本20,634B／原SHA已准备，源与副本均无命名ADS，没有剥离Zone。17保护对象153/153、新发布文件45/45、新副本9/9保持，历史严格FAIL继续有效。新副本尚未打开，Body／下载／编辑／保存0；只能记录READY_FOR_NATIVE_UI_WINDOW。

桌面检测到用户输入，两次Harness消息输入被拦下，[C0新复核仍待实际发送](../.local/phase1-harness-collaboration-20261211-r1/codex/dsh-word-c0-review-pending-dispatch-20261211-r1.json)，不能声称已复核，旧503保留。待无UI冲突后继续普通打开／加载／单次Body采集与真实结构比较，任何保护／安全提示仍由用户亲自处理。C0和首包结构差异结论不变；本轮完整S1新增关闭0、15条仍开放，整体验收未完成。

### 2026-12-11 21:53（Asia/Shanghai）第三Body副本已打开但自身PV待用户处理，Harness新复核仍503

[第三副本原生打开记录](../.local/phase1-word-early-body-20261211-r1/native-capture-execution-20261211-r1/02-opened-protected-view.json)绑定普通文件对话框精确路径与真实受保护视图；新Body页未加载，Body／其它操作者内容API／XML及JSON下载／编辑／保存均0，准备／发布／新开发登记无需重复。17个本轮既定保护对象九字段153/153；新副本仅ctimeNs变化，8/9、strict FAIL，其余字段与SHA保持，原因未证实。历史FAIL保留，独立只读复算一致。用户需亲自处理complex-early-body-input自身“启用编辑”，[当前交接及终态补记](../.local/phase1-word-early-body-20261211-r1/native-capture-execution-20261211-r1/04-handoff-and-harness-addendum.json)不把先前C0解除保护当本副本已处理。

Harness C0有界请求这次已在原项目chat被接收，但5/5自动重试后HTTP503终止，request id 438c79d4-6669-4932-94c7-4e7c2fb4a00e，预期新复核JSON未生成，见[真实服务终态](../.local/phase1-harness-collaboration-20261211-r1/codex/harness-c0-review-final-service-failure-20261211-r1.json)。没有冒称复核完成，也不据服务错误判产品FAIL／重复广测。后续按[最新步骤](../.local/phase1-harness-collaboration-20261211-r1/codex/next-native-steps-after-body-protected-view-20261211-r1.md)先取Body真实原串并比较，再补可编辑条件下的Excel产物生命周期、非空history跨簿、BID完整live与合格WPS批量；FORMAT-02尚有模板入口／逐属性恢复等实现缺口。C0／首包结构差异及其它宿主、保护、生命周期、SDK／bridge绑定继续开放，完整S1新增关闭0、15条仍开放，整体验收未完成。

### 2026-12-11 22:48（Asia/Shanghai）Body真实采集报告符合，XML下载待人工保留

用户已亲自解除第三Body副本保护。旧进程未发现新开发项后，已普通退出并以新PID27672精确路径复开；未强杀／清缓存／改信任或重启服务，重开后真实新Body页到达，不能据此断言Word必然仅启动时枚举。[采集前记录](../.local/phase1-word-early-body-20261211-r1/native-capture-execution-20261211-r1/12-body-loaded-before-capture.json)绑定精确输入、新进程、真实URL、build5cdac34c及connected／idle／空账本，之后声明并只采一次。首次内容调用主张仅限最新打开序列，不排除OfficePLUS等被动读取。

实际JSON3,319B／SHA44999ecc75e537e489d59db16a667c8ba5d4c4f38cd14db527b978071bdbbd60已完成下载并同字节封存；[主核验](../.local/phase1-word-early-body-20261211-r1/native-capture-execution-20261211-r1/14-capture-report-and-post-identities.json)13/13与[独立报告核验](../.local/phase1-word-early-body-20261211-r1/native-capture-execution-20261211-r1/15-independent-report-review.json)28/28合同检查通过。Word／PC／16.0.20625.20174，captured、11条连续ledger、五调用计数各1、无截断。raw声明82,287B／81,935code units／SHA032aa9dcfc7a00568a8b7a2b5027199bbc92dd8967ac93a3d502c5e8a86dda7f。

XML与JSON各仅请求下载一次；XML被“是否仍要保留”安全提示拦住，未代点或读取临时下载，实际XML文件大小／hash／UTF-16与D／P／C0结构尚未验证。当前仅REPORT_PROTOCOL_CONFORMS_XML_DOWNLOAD_SECURITY_DECISION_PENDING，见[交接](../.local/phase1-word-early-body-20261211-r1/native-capture-execution-20261211-r1/16-human-xml-download-handoff.json)。用户处理既有下载后可核完整文件并启动准备好的独立比较，不刷新或重采。17保护对象153/153、输入最新复开区间9/9，最初ctime-only8/9 strict FAIL继续保留；无编辑／保存或其它内容调用。Harness C0本次503终态不算已审。完整S1新增关闭0、15条仍开放，overallAcceptanceComplete=false。

### 2026-12-11 23:38（Asia/Shanghai）Body XML 已绑定到实际下载；结构差异已复核，Excel 两副本待保护视图处理

[实际XML下载绑定](../.local/phase1-word-early-body-20261211-r1/native-capture-execution-20261211-r1/19-completed-xml-download-binding.json)与[独立复核](../.local/phase1-word-early-body-20261211-r1/native-capture-execution-20261211-r1/20-independent-completed-download-review.json)均通过19/19。实物XML 82,287 B／81,935 UTF-16 code units／SHA-256 032aa9dcfc7a00568a8b7a2b5027199bbc92dd8967ac93a3d502c5e8a86dda7f，UTF-8往返无损、无BOM、无尾换行，并与已下载报告及封存副本字节绑定。该结论是下载绑定，不是结构通过。

[独立结构审查](../.local/phase1-word-early-body-20261211-r1/independent-structure-review-20261211-r1/review-summary.zh-CN.md)显示B为16部件Flat OPC；D/P/C0→B两模式下document/body均不相等：每组完整递归两处差异。B相对D缺首表首行 tblPrEx/tblCellMar并多一个sectPr前空段；相对P/C0少第9段 lastRenderedPageBreak且同样多空段。整包及原始XML部件字节不可观察，因此保持结构差异观察，不写成完整包字节失败，也不写成正文相等。写入保护继续。输入当前序列9/9，初始基线ctime-only 8/9 strict FAIL保留。

Excel生命周期检查器的准备审查发现公式扫描路径漏项，正在修订；空串载体语义正在核对旧冻结合同。两份Excel副本都未完成各自保护视图决定：Merge24当前显示受保护视图，Ctrl+F12提示保存受限后已取消，无编辑／另存；clean18由普通精确路径打开后仍显示受保护视图。[clean18记录](../.local/phase1-clean18-excel-lifecycle-20261211-r1/01-current-protected-view.json)标明本次编辑／保存／SaveAs／产品清洗均0。保护身份72字段仅71/72，clean18工作副本单独ctime变化，其大小与SHA-256未变，严格失败继续保留。两份新输出尚不存在。

当前完整S1仍15项开放，本轮新增完整S1关闭0，整体验收未完成。下一步需用户对两份测试副本分别完成保护视图处理；然后继续B7临时改写／恢复、唯一SaveAs、关闭、精确路径复开检查和差异审计。

#### 2026-12-11 23:53（Asia/Shanghai）Excel 检查器修订自检完成

新版检查器以Content_Types声明枚举worksheet部件并检查关联、孤儿公式；旧冻结verifier的空串严格规则保持原样，缺少v/is载体仅单独诊断。纯内存自检25/25通过，未读实际工作簿或SaveAs结果。[修订绑定](../.local/phase1-merge24-excel-lifecycle-20261211-r1/independent-file-review/01-review-revision.json)固定当前checker／README摘要。真实另存输出和值／ZIP审查仍待执行，两个Excel副本仍需各自处理保护视图；完整S1仍15项开放。

#### 2026-12-12 00:07（Asia/Shanghai）Excel 检查器独立复核完成，原生产物仍待保护视图处理

修订检查器独立复核确认旧空串规则未变，worksheet公式扫描不再依赖目录名；既有两个work-copy均42/42、各14个空串、worksheet 1/1、公式0，纯内存自检25/25。复核发现的重复ZIP成员公式计数边界会被重复成员严格失败条件挡住，不会放行整体验收。[复核记录](../phase1-merge24-excel-lifecycle-20261211-r1/independent-file-review/03-independent-review.json)。

两份Excel SaveAs输出和值审计、包布局审计均未运行；两副本仍待各自处理保护视图，真实生命周期未通过。完整S1仍15项开放。

#### 2026-12-12 00:12（Asia/Shanghai）修正独审记录链接

23:53与00:07新增记录中的部分独审相对链接漏写“.local”，目标无效；以上两记录内容保留，以本段 [独立复核记录](../.local/phase1-merge24-excel-lifecycle-20261211-r1/independent-file-review/03-independent-review.json) 和 [文档绑定](../.local/phase1-merge24-excel-lifecycle-20261211-r1/independent-file-review/04-docs-independent-review-binding.json) 链接为准。修订检查器审查边界及未完成状态不变。

#### 2026-12-12 00:37（Asia/Shanghai）Excel 两工作副本仍处于保护视图

[当前窗口观察](../.local/phase1-merge24-excel-lifecycle-20261211-r1/03-current-window-observation-20261212-r1.json)记录00:37:55只读窗口枚举与可访问性树。merge24明确显示受保护视图和“启用编辑”；clean18虽标题不带保护视图字样，状态仍报告在受保护视图中且撤消／重做禁用。两个目标工作表当前可见B7=`ok`，未以此推断文件身份或基线匹配。本轮无编辑、保存、另存或启用编辑操作；仍需用户分别处理两份副本的提示，之后才可按冻结流程做B7改写恢复、SaveAs、关闭、精确路径复开与全包审计。完整S1新增关闭0，15项仍开放，整体验收未完成。

#### 2026-12-12 01:16（Asia/Shanghai）clean18 完成原生动作与文件审查，严格失败保留；导出失效缺陷已修复

更正00:37对clean18保护状态的推断：实际B7可进入编辑并已完成临时改写／还原、唯一SaveAs、关闭、精确路径复开及不再保存关闭；重开核到A1:F7与B4两行公式栏，[原生结果](../.local/phase1-clean18-excel-lifecycle-20261211-r1/05-native-lifecycle-result-20261212-r1.json)。旧状态栏文字及撤消禁用不能单独判保护状态。merge24仍明确有受保护视图横幅与启用编辑，生命周期未开始。

clean18真实输出9041 B／SHA256 fe962e7728859d968403940eaeef75f8412776b970677bc2a21924d9e30367a3。源／输出各42/42值类型保持、LF与来源保持、公式0；14空字符串仍显式存在但改为共享字符串，冻结str/inlineStr规则0/14，[检查器exit1](../.local/phase1-merge24-excel-lifecycle-20261211-r1/independent-file-review/clean18-actual-saveas-audit-20261212-r1.json)。保护身份仍71/72的历史ctime FAIL，本轮编辑前至关闭后72/72不抵消旧失败。[完整包独审](../.local/phase1-clean18-excel-lifecycle-20261211-r1/independent-package-review-20261212-r1/03-review-conclusions.md)已解释全部10部件；A—F各列宽减少0.03515625字符单位，行7、默认高度与页边距表示改变，不登记版式保真通过。

Office导出异步保存的dispose／身份变化缺陷已修复，阻止继续保存、错误completed与结果资源复活；12个回归先红后绿、tasks126/126及类型／限定格式通过，并经root与独立源码复核，[证据](../.local/phase1-office-export-lifetime-fix-20261212-r1/01-result.json)。已提交文件操作不承诺回滚，尚无真实Office导出或新固定生产包继承结论。完整S1仍15项开放、新增关闭0，整体验收未完成。

#### 2026-12-12 01:35（Asia/Shanghai）四属性 XML helper 及 R1 修复已复核；当前剩余项集中登记

[当前状态与接续入口](phase1-current-status.md)汇总五组15条完整S1、原生模板实现缺口、宿主／构建／生命周期依赖及当前人工安全门。模板单段纯XML四属性转换和逐属性恢复定向124/124、tsc及双文件Prettier通过；Proxy参数快照缺口先红后绿，[独立窄复核](../.local/phase1-template-ooxml-review-20261212-r1/03-post-fix-review.md)确认修复，未重复全套。三项原生权限仍false，未接生产能力，不算FORMAT-02原生交付。Office导出修复126/126继续按01:16源码证据边界有效，未继承为新固定生产包通过。

[merge24](../.local/phase1-merge24-excel-lifecycle-20261211-r1/04-current-protection-and-harness-result-20261212-r1.json)仍有黄色保护视图／启用编辑，已置前、没有编辑或SaveAs、输出不存在；clean18先前实际编辑／保存修正有效。历史71/72身份FAIL与本次72/72稳定分开保留。[Harness新请求](../.local/phase1-harness-collaboration-20261211-r1/codex/clean18-export-lifetime-review-final-service-failure-20261212-r1.json)5/5后502终止，预期新报告未生成、请求11输入仍匹配，无本轮重发；旧503与既有报告保持各自范围。整体验收未完，完整S1新增关闭0、15项仍开放。

### 2026-12-12 02:43（Asia/Shanghai）纯模板层与 A/B/C 整合通过；r4 静态候选已封存，原生门继续开放

[当前状态页](phase1-current-status.md)更新了真实剩余项。descriptor快照修复270/270与后来DOCX37/37为不同运行；[六属性节纯XML](../.local/phase1-template-section-ooxml-20261212-r1/README.zh-CN.md)170/170及63非空子集独审、[Flat OPC段落桥](../.local/phase1-template-native-ooxml-20261212-r1/README.zh-CN.md)194/194分别有效。后者writer始终CARRIER_UNPROVEN，proof包不能直接insertOoxml。

A普通读合同、B注入port owner/lease模型、C完整显式绑定与普通预检现已整合。独审发现JSON.stringify折叠0/-0，已保留真实红运行，再修A摘要与C Object.is属性比较；最新统一运行是A169+B115+C70=354/354，全局tsc0诊断、六文件Prettier通过。主线程核A/B/C独审绑定19/19、12/12、19/19，详见[最终整合](../.local/phase1-template-integration-20261212-r4/README.zh-CN.md)和[C独审](../.local/phase1-template-native-state-20261212-r1/C-independent-review.md)。所有role含全等/仅节仍blocked；all-preserve no-op也只属普通模型，native身份/lease/XML及三权限均false。未改标题状态union或接生产能力。

r4静态候选buildId 7eaa1881f370883d299f7ae3be21c23e4b178dd4e376b616dbe29cfb2fc8e4fb，manifest SHA256 5a9b5b3e1f8673a9a2b4e31b40b823a20ff4af71a6d15486d23cd16e1ddaa4d0，161源/24检查通过、sourceFinalCheck=true；[构建结果](../.local/phase1-template-integration-20261212-r4/build-result.json)明确nativeLoaded=false/completeVersionBinding=false，未发布或改current指针。r2和修负零前r3保留为历史时点。

[merge24 fresh观察](../.local/phase1-merge24-excel-lifecycle-20261211-r1/08-current-protection-after-read-model-20261212-r1.json)仍见黄色保护横幅、启用编辑、B7=ok，已置前，root编辑/另存/关闭/复开0、输出不存在。冻结71/72严格FAIL与本次72/72稳定分别保留。02:15的[Harness新模板整合请求终态](../.local/phase1-harness-collaboration-20261211-r1/codex/template-integration-review-final-service-failure-20261212-r1.json)为5/5后502，21冻结输入匹配，未产新报告；本续轮未重发旧任务。服务失败不是产品失败。下一代码切片为隔离Word只读collector，SDK已核changeTrackingMode需WordApi1.4，尚无真实采集/写入/恢复结论。完整S1仍15项开放、新增关闭0，overallAcceptanceComplete=false。

### 2026-12-12 04:05（Asia/Shanghai）collector 真实只读与 BID 接线已封存；r6 静态通过，原生安全门继续开放

[当前状态页](phase1-current-status.md)和[15项只读核对](../.local/phase1-bid-business-observation-20261212-r1/A-status-audit-r1.md)已同步本轮实际增量。此前“下一步实现collector”的记录属于旧时点：collector r3现已于03:21:42在真实Word DEV读取12段／1节／1表，8113字节原样下载封存；[冻结整合480/480](../.local/phase1-word-template-diagnostic-20261212-r2/report-r2.json)、全局类型／13文件格式及独审有效。paragraph:9字号unavailable/unproven，12段Latin及行距模式仍未证明；旧r2首次失败值未知，原失败不回写。DEV/HMR只读不授予native身份、原子性、directOrigin、carrier或写入／恢复资格，三权限false，不是r5/r6固定production原生通过。

[BID新增业务观察](../.local/phase1-bid-business-observation-20261212-r1/README.zh-CN.md)沿实际表单／prepare／pending／cancel／execute固定host/run token，记录完整材料／关联／真实缓存plan与结果，不额外读取宿主。冻结联合143/143、全局TS、10文件格式通过；A52已包含在143内。[B最终独审](../.local/phase1-bid-business-observation-20261212-r1/B-final-independent-review-r1.md)未见冻结源码阻断、独立6/6组通过，但UI部分只是轻量hooks模型，没有ReactDOM／原生Word/WPS。32事件／累计1000000 UTF16含键／20000 nodes／深度128预算超限整条丢弃；businessIncomplete=false只说明预算未受限，不表示阶段齐全。旧form跨restart发起的新prepare可记录，缺同run表单阶段不得验收。collector480、BID143与B6各按范围分别登记，不求和。

[r6静态独审](../.local/phase1-bid-business-observation-20261212-r1/A-r6-static-audit.json)绑定buildId f130311e003bf3dfae0d3e10912110f7cd44593f5f8adde86845230d0bd108ec、manifest SHA256 0d01c6f791a6f934282e11165b7c716259250dcd8ce13e8fd65320d8d394158f；168源before/after/final一致，构建和独立验证各24/24，7产物／SRI／库存通过。19个DEV BID标记在3个runtime产物中剔除。nativeLoaded=false、completeVersionBinding=false；未发布／改current，旧r4/r5不继承本轮源码或原生资格。

[root当前原生状态与身份核验](../.local/phase1-bid-business-observation-20261212-r1/root-current-native-state-r1.json)核20个源码／快照、73个B绑定、11个r6证据、14个Harness冻结输入全部匹配；没有为封存重跑测试。新Word副本通过普通文件对话框输入精确路径打开，窗口1249632显示word-bid-business-working保护视图与启用编辑，add-in未加载／BID run未开始，操作者内容API／编辑／保存／安全动作0。Excel396098的merge24仍有自身保护视图、B7=ok，编辑／另存／关闭／复开0、预定输出不存在。用户需分别决定这两个副本的安全提示，之后才刷新实际状态继续BID完整链和merge24冻结保存复开流程；没有代点或改信任。新Word打开后ctimeNs相对准备时变化，内容及其余已比较字段保持，严格身份仍失败、原因未证实；旧Word来源ctime失败与历史clean18 71/72不被克隆或后来72/72稳定抵消／解释／重锁。

Harness最新为第15轮14输入read-model独审，自动5/5后终态502、新报告不存在，本轮未重发；旧followup、02:15旧21输入不作此轮已审。服务失败没有产品PASS/FAIL含义。clean18已做真实保存复开，但冻结空串表示0/14、checker exit1、列宽各减9/256与行高／页面差异继续保留。FORMAT-02公开通用模板产品已存在，剩余是原生身份／角色／carrier／写入／读回／恢复及双宿主与保全资格，不再登记为完全未实现。所有业务矩阵、固定构建同次原生／SDK／bridge、内存／I/O、receipt undo和Portable可信生命周期等继续开放。完整S1仍15项开放、新增完整关闭0，overallAcceptanceComplete=false。
