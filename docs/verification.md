# 验证记录

2026-12-16：正式 `v0.2.7` 的源码整合和本轮验证统一记录在 [0.2.7 整合记录](release-v0.2.7.md)。下方带日期的记录保留其原分支、工作树和产物范围，不作为新分支已完成实机验收或新 ZIP 的证据。

更新：2026-12-14（Asia/Shanghai）。以下当前状态只描述本工作树和已存在产物；后续带日期的记录保留当时的证据与结论。

## 历史：2026-12-14 二阶段工作树与产物状态

- 当前工作树通过 Vitest 105 个文件、4,479 项，验收快照与完整性检查 21 项、便携隔离测试 101 项，共 4,601 项自动检查。TypeScript、生产构建、改动源码与配置文件的 Prettier 检查、便携核验脚本 Python 语法检查和 `git diff --check` 通过。当前回归确认语音入口不再显示、OCR 文件工具入口仍存在；构建资源扫描也未找到语音接口或文案。另覆盖 XLSX 字面文本往返、所选范围错误值、批量记录检查缺列保护、DOCX 材料 XML 有界解压及批量拒绝保留旧材料。便携测试使用模拟环境，不代表真实宿主验收。全量改动文件格式检查有 10 个 Markdown／JSON 文件返回提示，这些文件在当前基线内容上也返回提示。
- 当前已有便携包为 `0.2.7`，大小 43,708,149 字节，SHA-256 为 `efafd3673587f61a5d9631377e4ad673e747e5439b570b4fa123fc218aa656ec`，包内 259 项文件核对通过。该 ZIP 未包含当前工作树的后续修改。本轮未用当前工作树重建候选包，也没有核验该候选包所需的完整基线和预封包报告，因此不将脚本核验或便携完整生命周期记为通过。
- 一阶段完整验收仍有 15 个子项开放，由阶段二继续实现和验证。五人用户试用、产品自动更新、商店发布和大模型接入不属于当前阶段的待办或交付门槛。

以下一阶段记录保留其原有版本和验收边界。

更新：2026-12-01（Asia/Shanghai）。当前环境为 Windows、Node.js `v24.18.0`、Office `16.0.20625.20142`、WPS `12.1.0.29690`。本页顶部为本机当前结果；下方不同设备的测试数量、证书状态和同名候选包均作为历史保留，不能套用到当前产物。

## 2026-11-30 接续验收：当前证据及适用范围

**总验收仍为未完成／部分完成。** 下列静态、原生观察和独立文件核验分开记录；历史失败原样保留。逐子项结论见[一阶段验收登记](phase1-acceptance-register.md)。本轮为什么仍未通过：R10 的 Ctrl+S 归档与 before 完全同哈希，未形成保存包；R11 原冻结严格包检只有 16/25 项通过、退出码 1，后续固定样例语义与内容保持复核通过也不能改写该严格结果；其余一阶段缺项仍未完成。

| 证据                                                                                                                                                                                                                                                                                                                                 | 实际结果与范围                                                                                                                                                                                                                                                                                                                                                                                                                             |
| ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| [Excel N0 与批量大结果补登记](../output/verification/native-excel-limits-20261129-r1/OBSERVATIONS.zh-CN.md)                                                                                                                                                                                                                          | 仅补登记2026-11-29已归档原生观察，未重复UI：空批次十一类拒绝后来源0、无结果／下载、历史0；`records-truncated.csv` 扫描202行、重复201、检查器200详情、UI30详情且完整计数正确，清空无残留。N1仍仅文件数／总大小两项通过，其余9类N1、范围／映射、WPS批量大结果与两宿主选区大结果等边界仍待验；不关闭业务组或总验收。                                                                                                                          |
| [WPS 表格接续验收](../output/verification/wps-sheet-native-20261130-cadef0a6f/continuation/README.zh-CN.md)、[事件](../output/verification/wps-sheet-native-20261130-cadef0a6f/continuation/events.json)                                                                                                                             | WPS `12.1.0.29690`、run `cadef0a6fcddd822a7b7d8957687e308`：四项 core／stale、打印恢复冲突与恢复、查重及四定位局部通过。原生预览一页但文字截断。副本／PDF 自动仍为 unsupported；manual-files 后副本核验失败并停止。73事件＝68 passed＋2 unsupported＋1 manual-required＋1 failed＋1 claim。sharedStrings 误拒已修复，186/186 定向测试通过；本轮失败不变，输出未原生重开，整体 incomplete，原38条快照保留。                                 |
| [WPS 表格 751b 新轮文件复核](../output/verification/wps-sheet-native-20261130-751b9a49/README.zh-CN.md)、[事件](../output/verification/wps-sheet-native-20261130-751b9a49/events.json)、[观察](../output/verification/wps-sheet-native-20261130-751b9a49/observation.json)                                                           | 新 run `751b9a491e01460a6a04a66503946c56`，31事件：20 passed、2 unsupported、3 manual-required、4 manual及claim／summary。打印预览／恢复完成；副本和PDF自动仍为guidance。真实sharedStrings副本只读核验及原生重开保留公式、隐藏行、两表和范围外内容。PDF两页含两表但长文字截断；打印／PDF可读性未通过。取消覆盖补证后33事件／5 manual，三文件哈希不变；原31条快照及旧轮失败保留，summary仍incomplete。                                      |
| [WPS 表格 d86 收尾](../output/verification/wps-sheet-source-completion-20261130-d86f74d5/README.zh-CN.md)、[完整事件](../output/verification/wps-sheet-source-completion-20261130-d86f74d5/events.jsonl)                                                                                                                             | run `d86f74d50e346ec5f7458edfc9f05f5f`：90事件＝81 passed＋2 unsupported＋3 manual-required＋2 manual＋claim／summary各1；最终manual-files／incomplete，pending／undo均null。四项核心／stale／冲突与恢复、查重四定位局部通过；XLSX两表48格语义一致但行高及默认打印节点有差异。PDF实见两页，长文字截断，可读性未通过；两自动输出仍guidance。本轮另有三项边界未测。177输入、四夹具及两输出身份一致；不关闭总验收。                           |
| [R10 首次确认与恢复](../output/verification/acceptance-first-confirm-20261130-r10/README.md)、[观察 JSON](../output/verification/acceptance-first-confirm-20261130-r10/first-confirm-observation.json)                                                                                                                               | 普通任务窗格 12 段预览、一次确认应用前三段 Heading 1/2/3、一次恢复；Word 界面成功但未形成磁盘保存。before、apply Ctrl+S 尝试、restore Ctrl+S 尝试三份文件均 20,628 字节、SHA-256 `7fac1827791151f3f29ff77d3ab9b768232051215d241fed3793b985cee3e2e3`；R10 冻结 verifier 未执行，不能记为包检通过。                                                                                                                                          |
| [R11 严格保存包检查](../output/verification/acceptance-first-confirm-20261130-r11/saved-package-check.json)、[补充语义检查](../output/verification/acceptance-first-confirm-20261130-r11/semantic-package-check.json)、[内容保持复核](../output/verification/acceptance-first-confirm-20261130-r11/saved-package-content-check.json) | 原严格 25 项仅 16 项为真、9 项为假，退出码 1，报告保持不变。失败由三个正文目标段及脚注／尾注部件中七个精确 `w14:paraId` 路径差异触发。独立语义检查 25/25、11/11 guard、21/21 内存负例通过；后续内容保持复核 28/28，另含三项比较规则自检（段落 `paraId` 排除、段落 `textId` 检测、非段落同名属性检测）。补充结果只覆盖三份固定样例，不覆盖原严格失败，也不扩展到其他样例或产品行为。                                                        |
| [R11 原生独立重开观察](../output/verification/acceptance-first-confirm-20261130-r11/native-reopen-observations.json)、[R11 记录](../output/verification/acceptance-first-confirm-20261130-r11/README.md)                                                                                                                             | 应用文件从完整路径在窗口 `467240` 独立打开，导航显示 H1/H2/H3 及原有标题；恢复文件在新窗口 `1122432` 打开，导航仅显示原有标题。两窗口均显示已保存，正文、列表、表格、混合格式、批注、目录及交叉引用哨兵可见，无修复／错误对话框；该原生观察未改内容，截图未留档。只覆盖两份 SHA 绑定固定样例。                                                                                                                                             |
| [01:34源码静态快照](../output/verification/acceptance-final-static-20261130-r1/README.zh-CN.md)、[Excel CSV 归档只读复核](../output/verification/acceptance-cleaning-csv-readonly-20261130-r1/README.zh-CN.md)                                                                                                                       | 2026-11-30 01:34 静态快照 47/47 测试文件、1954/1954 测试、typecheck、89 文件 Prettier、diff-check、隔离生产构建通过；149 文件前后 SHA 聚合 `17cc3c792474934546fbc71419e9dea9d13df3459d210d16623e8f5871355c56`。完整便携周期未运行，新候选未构建；00:54 的 Portable 隔离自动套件另列下行。CSV 新增只读校验 16/16，覆盖 50,001 原始记录和 100,002 导出数据行；不重跑或追认历史 Downloads 依赖的 34/34，也不构成重新验收 UI、下载或复开。     |
| [Portable 隔离自动回归](../output/verification/acceptance-portable-static-20261130-r1/README.zh-CN.md)                                                                                                                                                                                                                               | 2026-11-30 00:54:17—00:54:45（Asia/Shanghai）单独执行 `npm run test:portable`，退出码 0；Node 35/35、PowerShell 证书 12/12、控制器 20/20 通过。使用隔离资源与测试替身，未修改真实证书信任／注册配置；该结果与 01:34 源码静态快照分列，不替代真实便携生命周期、新候选打包或原生宿主验收。                                                                                                                                                   |
| [完整静态快照](../output/verification/acceptance-format-fix-20261129-r1/README.zh-CN.md)、[机器摘要](../output/verification/acceptance-format-fix-20261129-r1/summary.json)                                                                                                                                                          | 22:30:08—22:30:31，46/46 测试文件、1644/1644 项，typecheck、原 87 文件清单 Prettier、`git diff --check` 全部退出 0。限定 17 文件修复为排版／行尾变化，16 个结构 AST 等价、JSON 深度相同；147 输入前后 SHA 一致，聚合为 `f11a91b0180cc48873b77a5951b787d25035868d4b9b6062df19a139ebfc4dc2`。这是 Word 首次确认 DEV 安全诊断编辑之前的通过快照，不覆盖后续编辑；诊断不等于修复或原生通过。                                                   |
| [Word 新保存件包检](../output/verification/acceptance-resume-20261129-r1/word-package-check.json)                                                                                                                                                                                                                                    | `word-restored-native-save.docx`，21,946 字节、SHA-256 `9f7bafb3b0627fc0f76b343bd70e8e5d0b3b0810b8a21ac7d04554d16524f54f`。Python 标准库 ZIP/XML 8/8：区别于应用态；应用前三段为标题；恢复后全部段落样式／文本、结构计数、非样式段落属性、表格与节属性匹配写前。只覆盖固定 12 段样例，不声称包逐字节还原。                                                                                                                                 |
| Word 归档独立原生打开，见[本轮原生记录](../output/verification/acceptance-resume-20261129-r1/README.zh-CN.md)                                                                                                                                                                                                                        | root 从归档完整路径打开，窗口 `3218194`、兼容模式、无修复提示；导航只剩写前原有“第二章 已有标题”，前三新增标题无残留。r4 第二次预览应用及本轮恢复保存／重开固定样例局部通过；旧 r4“恢复”归档和应用态同 SHA 的矛盾保留，不能据此确认撤销代码根因。首次确认 stale、完整拒绝／结构／冲突矩阵仍未关闭。                                                                                                                                        |
| Word 首次确认 r1／r2，见[r1 原生记录](../output/verification/acceptance-first-confirm-20261129-r1/README.zh-CN.md)、[r1 完整诊断](../output/verification/acceptance-first-confirm-20261129-r1/first-confirm-observed.txt)及[r2 完整诊断](../output/verification/acceptance-first-confirm-20261129-r2/first-confirm-observed.txt)     | 两轮各新隔离样例，正常窗格第一次预览→第一次确认，无预热／自动重试，均在 runner-pre-execute、host.apply 前拒绝；身份及 12 段 text／style／list／table 相等，xml 5→6、context 4→3，第 0 段从只读 context 变可写。r2 的既有 context 摘要为 14 部件、body 3 子元素、首段 3 个 r；具名部件分类未显示 comments／header／footer，含 1 项 Other，不能据此推定未知部件不存在。已定位分类迁移，准确拒绝 guard 继续诊断；尚未修复，两轮均不记为通过。 |
| [清洗 CSV 全量独立检查](../output/verification/acceptance-resume-20261129-r1/cleaning-log-independent-check.json)、[归档 CSV](../output/verification/acceptance-resume-20261129-r1/cleaning-log-100002.csv)                                                                                                                          | 原生 1 来源／50001 行／2 业务列，双规则预览／确认 100002 变化；结果 XLSX／CSV 按钮可用，日志 XLSX 因含表头安全上限禁用，日志 CSV 实际下载。标准库 CSV 全量 34/34：100002 数据行加表头、每行 8 列、记录 1…50001 的 Name 再 Note、前后值／来源／空工作表和范围／规则全部一致，0 差异。下载与归档均 6,778,014 字节、SHA-256 `d173082b5961729276d3287e77826900930fee50532c819a7f4ab953c80fbbab`，源 SHA 与原清单一致。本组结果文件未下载复开。 |
| Excel N1 两项原生拒绝，见[本轮原生记录](../output/verification/acceptance-resume-20261129-r1/README.zh-CN.md)                                                                                                                                                                                                                        | 空组先导入 `file-count-01.csv`：1 来源／1 行／1 列、Name／Ada。再选 02…11，报“一次最多处理 10 个文件。”；再选六个 `limit-total-size-1…6.csv`，报“所有文件合计不能超过 50 MB。”。两次后原 1／1／1 及 Name／Ada 保持。仅这两项 N1 通过，不外推其余文件／行／列／单元格／映射或 WPS 边界。                                                                                                                                                    |
| [Word BID 七候选报告](../output/verification/overall-acceptance-fix-r3-20261128-d4c9e8/word-bid-final-fixed-observed.txt)、[完整材料查阅](../output/verification/overall-acceptance-fix-r3-20261128-d4c9e8/word-bid-material-full-observed.txt)                                                                                      | 普通 Word 开发窗格实际完成响应／材料人工关联、返回修改、再预览及最终 7 卡报告，固定答案为 2 找到／2 缺失／3 人工核对，段号／UTF-16 范围一致；4934 UTF-16 字符材料的末尾哨兵和 emoji 可见。原文 142 字可见不变且未写／保存；独立包保护、完整范围、长行、全文／材料限额及 WPS 仍未核齐。                                                                                                                                                     |

d86 本轮未重新构建、运行便携检查、封包或发布；现有 `0.2.3` ZIP 未更新。FORMAT-02 缺有来源的单位模板规格且未实现。WPS cadef 旧轮副本严格核验失败、停止及73条事件原样保留。751b 已完成副本／PDF只读文件核验、原生重开、两页范围及五项人工补证（含同名覆盖取消），真实sharedStrings副本误报复测消除；751b 已进入不可逆manual-files。d86 另轮已收尾，最终同为manual-files／incomplete且pending／undo均空；两自动输出仍unsupported/guidance，打印／PDF文字截断，48格语义保持不代表全格式一致。两轮后续原稿补测均须使用新run；d86未执行切文件stale、改数据后定位拒绝及本轮同名覆盖取消。其他宿主入口、标题保留能力、其余业务边界与新候选完整交付仍未完成。22:30的1644项及01:34的1954项分别为历史静态快照，都不覆盖各自之后的编辑，不能代表当前全部变更已回归。

751b 表格[同名覆盖取消补证](../output/verification/wps-sheet-collision-cancel-20261130-751b9a49/README.zh-CN.md)已归档。WPS 文字的 35 条事件及 DOCX 真正关闭后完整路径重开见[文字归档](../output/verification/wps-text-native-20261130-751b9a49/README.zh-CN.md)：四段完整、1/1 页、无修复提示；PDF 四段一页。两自动输出仍 unsupported/guidance，summary 仍 incomplete。Office 两专项矩阵 0 claim／0 case，入口保持 blocked，见[入口归档](../output/verification/office-extended-entry-20261130-751b9a49/README.zh-CN.md)。18766 已装便携 0.2.3 的[Word 通知参数往返](../output/verification/portable-word-notice-return-20261130-751b9a49/README.zh-CN.md)固定样例局部通过，不覆盖当前源码或 3443 专项。

17:06 的 1578 项测试通过而格式失败、其后四文件限定换行修复，以及 22:25 的 1644 项测试通过而 17 文件格式失败，均按原轮次保留；22:30 完整通过另有独立目录，不改写旧失败。[17:06 失败摘要](../output/verification/final-static-20261129-170614-e61840f1/summary.json)与[22:25 失败摘要](../output/verification/acceptance-static-resume-20261129/summary.json)可分别复核。

## 一阶段验收补充范围与跨阶段跟踪（2026-11-28）

总验收新增必需业务清单见[一阶段开发、验收与后续阶段承接计划](phase1-development-acceptance.md)：`S1-BID` 标书要求／响应材料核对、`S1-FORMAT` 全文／模板格式、`S1-MERGE` 批量数据汇总、`S1-DATA` 异常检查及确认后清洗、`S1-RECORDS` 重复／漏填与定位。当前各组存在未开发或未完成实机验收子项，均不能记为全组通过；总验收状态仍为未完成。

2026-11-28 在 WPS 12.1.0.29690 对 `S1-RECORDS-01/02` 固定样本补验：预览、取消、确认、过期与移动选区后拒绝均通过，确认列出 2 条重复行和 2 个漏填格；四次原生定位及名称框分别核对为 `C5`、`D6`、隐藏行 `C9`、`C10`。夹具只读 SHA-256 复核与配置值一致，未编辑或保存。补验报告见[WPS RECORDS 完成补验](../output/verification/overall-acceptance-20261128-8849f478/wps-records-completion-20261128-9da7ff00.json)，事件位于 `output/native/results.jsonl` 第 492–503 行。该固定样本不能替代筛选行、错误值、大结果计数、跨文件数据变化或批量来源定位验收，也不关闭 RECORDS 组。

同日 WPS 表格扩展 run `760071f9e7969784d3392bc16196eed1`（12.1.0.29690）：`sheet.wrap`、`sheet.autofit`、`sheet.header` 的预览／取消／确认／恢复及过期拒绝通过。`sheet.print` 的预览、取消、过期与旧选区拒绝通过；最终确认于 `2026-11-28T04:26:30.930Z` 以 `INVALID_PLAN` 失败，错误为“可能已部分修改，但读回核对未通过”，没有恢复凭证或成功恢复事件。WPS 原生打印设置界面显示“选定工作表”，但没有核验原生分页预览，也没有提交打印。专用工作簿未保存关闭；磁盘夹具 SHA-256 与 run 配置基线一致：`c98a2ab124960a3aa8e2965b046952d97f7a29bba80784639f0509af906d2926`。运行摘要见[WPS 打印补验](../output/verification/overall-acceptance-20261128-8849f478/wps-print-followup-20261128-760071f9.json)，事件在 `output/native/results.jsonl` 第 504–534 行。专用服务 PID `26892` 已停止且 `5173` 无监听；原 run 锁保留，不重放。

历史自动回归于 2026-11-28 12:52（Asia/Shanghai）：`npm test` 的 35 个测试文件、1,209 项全部通过；`npm run typecheck` 通过。当时更新的登记、验证文档和 WPS 结果 JSON 通过 Prettier 检查，`git diff --check` 通过，没有重建生产包或修改产品源码。该轮不再代表当前工作区；后续完整静态快照见顶部，自动检查不替代未完成的原生专项。

2026-11-28 16:23（Asia/Shanghai）继续补验：`npx office-addin-dev-certs verify` 显示 localhost 证书受信任；运行 `npm run setup:office` 注册当前开发清单，`npm run dev:office` 返回 HTTPS 首页 HTTP 200。当前 Excel 实例早于注册启动，任务窗格仍为旧“便携试用版”；没有刷新到开发版，未 claim／执行当前源码业务用例，也未生成输出文件。为保留已打开的工作簿，没有重启 Office。此轮应记为 **入口受阻／未执行**，不能判功能失败或通过。`npm test` 为40个文件、1,229项通过，`npm run typecheck` 通过，`npm run test:portable` 汇总67项通过；这些自动检查不代替 Excel／WPS 原生任务窗格和实际文件核验。开发服务器已停止，5173与3443均无监听；Office 开发清单注册保留。

2026-11-28 16:36（Asia/Shanghai）桌面只读复核：Excel 仍有四个工作簿窗口打开；`OfficeHelper-Sample` 窗格仍显示“办公小帮手（便携试用版）”。另一个 `OfficeHelper-Extended-Test` 窗口显示“扩展诊断 sheet（隔离开发）”窗格，但本次未操作；辅助 API 未返回可访问性文本。当前窗口列表未见 WPS 窗口。未关闭、重启、编辑或保存任何工作簿，未 claim／执行原生用例。Excel 入口仍受阻；需用户保存工作并正常退出、重新打开 Excel 后再继续。本次观察不表示功能失败或通过。

2026-11-28 16:46（Asia/Shanghai）WPS 桌面复核：通过已安装的 WPS 12.1.0.29690 启动器显示主窗口；其已打开的 `OfficeHelper-Extended-Test` 标签可见 run 前缀 `760071f9e79...`，工作簿显示上次非正常关闭并恢复到 12:39 版本的提示。没有保存、关闭、丢弃恢复内容或在该旧 run 上执行用例。端口 3443、5173、18765、18766 均无监听。旧工作簿与 run 保留；继续实测需使用新的隔离 run 和夹具。本次未 claim／执行 WPS 用例，不代表功能失败或通过。

2026-11-28 18:07（Asia/Shanghai）归档 WPS 文字扩展 run `a10f9aeff6d210d5df6bb73c232e6d10`（12.1.0.29690）：副本、PDF、通知的预览／取消／过期及旧选区拒绝通过；副本和 PDF 的唯一一次自动确认均为 `unsupported/guidance`，通知确认通过并核对原稿未改、独立新文稿及完整正文。通知“文字文稿1”保留未保存状态。PDF 实际生成 59,088 字节，已原生打开核对四行完整、1/1 页；DOCX 经原生另存为生成 10,007 字节，保存后四行完整、1/1 页，独立 ZIP／XML 核验正文逐字匹配。已有路径提示中已取消替换，前后副本哈希一致。DOCX 尚未单独从磁盘重新打开。

另存为后通过完整路径重新打开专用原稿，再点只读副本核验，于 `2026-11-28T10:00:57.803Z` 被“原生文件身份已改变”保护拒绝，记 `operation/failed` 并停止会话；服务端 `verify-copy` 未调用，未生成 `manual.copy-file` 或最终 summary，未重试。窗口身份的具体变化字段未记录，不能断言原因是某个窗口句柄，也不能据此判定副本损坏。已记录的四条人工事件保留；后续 DOCX 保存和同名取消观察仅记在独立报告，不补写已停止会话。事件在 `output/native/results.jsonl` 第 535–566 行，见 [WPS 文字补验](../output/verification/overall-acceptance-20261128-8849f478/wps-text-followup-20261128-a10f9aef.json)及[事件快照](../output/verification/overall-acceptance-20261128-8849f478/wps-text-events-20261128-a10f9aef.json)。四份夹具磁盘哈希均与配置基线相同；专用服务 PID `26608` 已停止、5173 无监听，锁与所有宿主文档保留，不重放。人工输出不提升自动 unsupported，本轮不关闭 S1 子项。

为避免旧同名工作簿阻挡新扩展 run，夹具生成器与文件名核验已改为包含完整 run 和矩阵的唯一名称，并严格兼容对应旧固定名；四文件的定向测试 94/94、类型检查和差异空白检查通过。该修改之后没有重跑全量测试；前述 40 文件／1,229 项和 67 项便携检查仍是修改前证据。独立[文件名修复补丁](../output/verification/overall-acceptance-20261128-8849f478/extended-fixture-filename-20261128.patch)及其[基线与验证记录](../output/verification/overall-acceptance-20261128-8849f478/extended-fixture-filename-20261128-evidence.json)已复制到稳定证据目录，TEMP 原件保留。a10 的 WPS 表格矩阵仍为 0 claim／0 case，不能把命名修复当作该矩阵实机通过。

随后修复扩展诊断的人工保存生命周期：原稿测试、取消和恢复完成后，必须再次严格核验原稿身份、正文与选区，再不可逆进入 `manual-files`。转换后释放宿主适配器，禁止继续预览、执行、恢复、定位及打开结果；只允许本地只读文件核验、人工记录与 `incomplete` 汇总。`sourceId` 仍只在初始化赋值，严格身份比较未放宽；转换或核验失败仍停止，已停止旧 run 不能恢复。五文件定向测试 111/111、类型检查及差异检查通过，独立只读复核未发现阻挡项；见[生命周期补丁](../output/verification/overall-acceptance-20261128-8849f478/extended-manual-files-phase-20261128.patch)及[验证与指纹](../output/verification/overall-acceptance-20261128-8849f478/extended-manual-files-phase-20261128-evidence.json)。这不改变 a10 的失败或自动 `unsupported`。

2026-11-28 18:28（Asia/Shanghai）新唯一 run `2c309405c88f2dec3f9f24474085a436` 已通过 WPS 正常 Ctrl+O 打开带完整 run／矩阵名称的夹具，四段正文及 1/1 页可见并已全选；点击“小帮手→帮我一下”没有打开本轮窗格，右侧仍为 a10 已停止的禁用窗格，未操作其控件。正常 JS 调试器仍显示文字入口的主资源内容校验失败，未见新时间戳，不能断言为本轮新错误或缓存根因。未注入脚本、重注册、改缓存或安全设置。新轮四矩阵均为 0 claim／0 case，生命周期转换、Save As、文件核验及重开输出均未执行；见[新轮观察](../output/verification/overall-acceptance-20261128-8849f478/wps-manual-files-followup-20261128-2c309405.json)及[零事件快照](../output/verification/overall-acceptance-20261128-8849f478/wps-manual-files-events-20261128-2c309405.json)。本次服务 PID `32648` 已停止，5173／3443／18765／18766 无监听；日志仍为 232,585 字节且哈希不变，四份夹具及 a10 事件未变，所有文档及新轮启动锁保留。用户处理现有文档并正常退出重开 WPS 后，须另建新 run 继续定向回归，不能重放本轮。

旧 WPS 打印失败的统一捕获覆盖写入、布局读回、身份／内容核对及打印目标核对，原日志不足以定位具体 setter 或缩放兼容原因。当前源码为今后的新 run 增加有界 `printDiagnostic`：保留原 `INVALID_PLAN` 和错误提示，记录失败阶段、当前属性、当前或最近尝试的写入序号、有限错误类别及五项打印属性的 before／desired／安全 actual；序号不表示成功写入数量。每个诊断 getter 独立读取，失败记 `unknown`；打印区域仅记录有界 A1 地址，其他文本和原生对象不进入诊断。开发失败报告只提取经过严格白名单校验的新对象，不序列化原始错误。setter 失败仍立即停止写入，没有自动恢复、打印或预览，既有写入顺序和 fit 页数兼容规则保持。四文件定向测试 282/282（WPS tasks 161、extended session 121）、类型检查、差异检查及保存基线上的增量补丁预检通过，未实际应用补丁；独立只读复核未发现阻挡项。见[打印诊断补丁](../output/verification/overall-acceptance-20261128-8849f478/wps-print-diagnostic-20261128.patch)及[验证与指纹](../output/verification/overall-acceptance-20261128-8849f478/wps-print-diagnostic-20261128-evidence.json)，原件与四文件基线均已逐字归档，TEMP 原件保留。该改动只提高未来失败的可定位性，不证明旧故障根因、兼容性修复或恢复成功；旧 run 和恢复工作簿继续保留，不重放。未新增原生打印回归或全量测试证据。

同日后续 Excel `16.0.20625.20142` 当前开发版任务窗格完成 A/B 固定样本局部补验，入口为 `https://localhost:3443/?host=office`，使用 `output/samples/OfficeHelper-Sample.xlsx`。两工作簿四范围共六条记录、七个业务列；范围为 `A-Q1!A1:F3`、`A-Q2!A1:F2`、`B-Q1!A1:G3`、`B-Q2!A1:G2`。合并、清洗结果及变更台账三份 XLSX 已实际下载并静态逐格核对：合并／清洗结果均为 `A1:K7`，42 个业务位置、24 个来源位置及 11 个表头全部对齐。三文件已分别在 Excel 从磁盘独立打开和抽查，其中两份清洗文件为只读打开；原生观察限于打开和抽查，不称原生逐格核验。证据、输出副本及七份文件哈希见 [Excel 批量固定样本报告](../output/verification/s1-excel-batch-native-r2-20261128/README.md)和[文件身份](../output/verification/s1-excel-batch-native-r2-20261128/file-identities.json)。

清洗结果与合并结果仅有两处文本变化：B3 的 `" alice "` → `"alice"`，E7 的 `" 2026-11-28 "` → `"2026-11-28"`；台账恰有两条记录，来源、原始记录号、列名、原值、新值和规则逐项一致。任务窗格只勾选首尾空格规则时预览两项变化；取消后两规则均未勾选、预览消失，状态显示“已取消清洗；没有生成清洗文件”。重新勾选后预览仍为两项，点击“确认清洗并生成下载”后显示结果／台账的 XLSX／CSV 四个下载按钮及已确认状态，见[文字摘录](../output/verification/s1-excel-batch-native-r2-20261128/ui-confirmation-accessibility.txt)。该次补观察未再次下载；相关下载文件仍仅既有三份且哈希不变。纯空白规则、CSV 及 WPS 清洗未验。

`typed-values.xlsx` 的 `TypedValues!A2:F2` 已在 Excel 只读逐格核对为文本 `00042`、文本 `0013800000000`、数值 0、布尔 TRUE、实际日期时间 `2024-02-29 20:34:56` 及公式 `=C2+1`（显示／缓存 1）；静态日期序列为 `45351.85759259259`。该范围曾加入并移除，加入时为五范围、七行、十三列，有 1 项公式风险且 CSV 下载暂停；本轮未生成或核验 typed 输出。`error-cell.xlsx` 已实见“文件‘error-cell.xlsx · Errors!A1:A2’单元格 A2 含 Excel 错误值，无法安全导入。请先检查原表后重试。”；错误范围未加入批次，移除暂存后仍为四范围、六行、七列。四份输入哈希与修正版夹具基线一致，三份输出副本与下载原件一致；未操作个人工作文件。本轮只补固定样本局部证据，WPS、非 A1、映射修改／歧义、超限、typed 输出、CSV／TSV 边界、其余异常候选及 RECORDS 未验范围继续保留，整体仍未完成。未改产品源码或重跑全量测试；现有 `0.2.3` ZIP 未重建或发布。

现有 `src/dev/extended-check-spec.ts` 的扩展矩阵未覆盖标书候选、全文标题及 CSV／TSV 批量处理的完整验收。后续必须增加对应样本、预期结果、专项清单或执行入口，并在适用的 Word／WPS 文字及 Excel／WPS 表格中验证真实使用流程和实际输出。自动测试、浏览器检查、原生实测及实际文件核对分别记录，不以某一类证据替代其他必需项。

未完成／受阻项保留原编号、原始归属阶段、当前承接阶段、原因、下一步及证据位置，进入阶段二及以后相应的开发与验收计划，直到关闭；已通过项保留相关回归。一阶段范围内的缺口不会因承接到后续阶段而自动通过，当前总状态仍为未完成。

## 2026-11-28：用户确认后的便携与业务补验

当前整体 **candidate / incomplete**。逐子项状态见[一阶段验收登记](phase1-acceptance-register.md)，人工输入、预期及用例与子项映射见[S1样本包](acceptance-fixtures/s1-v1/README.md)。本节保留当时的宿主补验与归档结果；该阶段没有更改冻结产品源码、重建或覆盖0.2.3候选，后续工作区源码变化及其验证范围见上文。

证据根目录为 `output/verification/overall-acceptance-20261128-8849f478/`，下列文件均为本轮新增，授权前的失败和HTTP-only报告保留于原目录。

| 证据                                                                                                                                                                                                                                                           | 本轮实际结果与适用范围                                                                                                                                                                                                                                      |
| -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [本人证书确认](../output/verification/overall-acceptance-20261128-8849f478/user-certificate-confirmation.json)                                                                                                                                                 | 用户在启动器选择Microsoft Word／Excel并亲自确认；Windows PowerShell5.1只读Inspect：有效／受信任、`reason:ready`、不需续期，有效期至`2026-12-27T17:50:44Z`。首次PowerShell7只读Inspect受SYSLIB0057编译警告阻挡，未修改配置，改5.1后成功                      |
| [严格运行核验](../output/verification/overall-acceptance-20261128-8849f478/portable-0.2.3-runtime.json)、[退出码](../output/verification/overall-acceptance-20261128-8849f478/runtime-tls-exit.json)                                                           | `2026-11-27T17:53:07.715Z`新增32项HTTP／HTTPS请求检查通过；包内Node、中文／空格TEMP、仅Windows PATH、严格TLS身份核对、正常退出0、stderr空、端口释放，证书材料及43解压文件未变。核验器显式使用CA，不能单独替代系统信任；系统只读Inspect及真实WebView另有证据 |
| [真实窗格人工观察](../output/verification/overall-acceptance-20261128-8849f478/native-ui-observations.json)                                                                                                                                                    | Word／Excel16.0.20625.20142从包内0.2.3新样本连通。Word只验选区7字符（含段落标记）、18磅；Excel只验B2:B5平均值112.625、4数字、预览取消及结果。启动器停止状态可见。手工UI观察不冒充宿主自动断言或完整功能矩阵                                                 |
| [专项逻辑样本初验](../output/verification/overall-acceptance-20261128-8849f478/s1-fixture-logic-report.json)                                                                                                                                                   | 固定人工oracle执行六项逻辑核对通过，151个冻结输入前后未变；另复现来源保留列同名，不能记该策略通过。格式整理后的最终复核追加独立报告，不覆盖此报告；无原生专项、实际下载／输出打开或缺失功能实现                                                             |
| [原始库存观察](../output/verification/overall-acceptance-20261128-8849f478/session-preservation.json)、[复核及停止归档](../output/verification/overall-acceptance-20261128-8849f478/session-preservation-reviewed.json)                                        | 151输入、23dist、43包内原始文件、四夹具与旧版本六交付物哈希一致；原始库存断言因Office打开样本产生两份 `~$` 占用文件失败，复核单独披露额外文件并保留，不称目录库存纯净。18765／18766／5173／3443无监听，锁所记PID已退出                                      |
| [WPS RECORDS 后续观察](../output/verification/overall-acceptance-20261128-8849f478/wps-records-followup-20261128-9da7ff00.json)                                                                                                                                | WPS 12.1.0.29690 新run已 claim，夹具只读核验通过，显示 `$B$3:$D$6`、portrait、85%、fit宽2／高3。任务窗格和 `sheet.checkRecords` 选项可见，但窗口路由限制使后续业务用例未执行；保留为阻挡阶段观察，不作为最终结论                                            |
| [WPS RECORDS 完成补验](../output/verification/overall-acceptance-20261128-8849f478/wps-records-completion-20261128-9da7ff00.json)                                                                                                                              | 同一 run 未重放；固定样本 preview／cancel／confirm／expire／stale 与四处原生定位通过。SHA-256 与配置值相同，未编辑或保存；仅覆盖 WPS 固定样本，不代表整组通过                                                                                               |
| [WPS 文字补验](../output/verification/overall-acceptance-20261128-8849f478/wps-text-followup-20261128-a10f9aef.json)、[事件快照](../output/verification/overall-acceptance-20261128-8849f478/wps-text-events-20261128-a10f9aef.json)                           | 固定样本三项扩展边界通过、通知确认通过；副本／PDF 自动确认保留 unsupported。PDF 已实开，DOCX 人工另存及包内容核验完成；原稿重新打开后的身份检查失败并停止，副本服务核验与最终汇总未完成。                                                                   |
| [人工保存生命周期新轮](../output/verification/overall-acceptance-20261128-8849f478/wps-manual-files-followup-20261128-2c309405.json)、[零事件快照](../output/verification/overall-acceptance-20261128-8849f478/wps-manual-files-events-20261128-2c309405.json) | 修复已通过 111 项自动测试；新唯一夹具原生打开后入口受阻，四矩阵均未 claim、未执行 case，不能作为生命周期实机通过。服务已停，日志及夹具不变。                                                                                                                |
| [打印诊断验证](../output/verification/overall-acceptance-20261128-8849f478/wps-print-diagnostic-20261128-evidence.json)、[增量补丁](../output/verification/overall-acceptance-20261128-8849f478/wps-print-diagnostic-20261128.patch)                           | 四文件 282 项定向测试、类型与差异检查、保存基线上的补丁预检通过；独立只读复核无阻挡项。仅增加未来失败的有界诊断，未验证原生兼容根因或恢复成功。                                                                                                             |

Word原生状态栏及窗格核对选中“社区活动通知”；Excel原生状态栏平均112.625、计数4、合计450.5，与助手一致。读取和结果没有写回，也没有保存文档／工作簿。启动器“试用”先打开保留的旧用户目录样本，其嵌入版本0.2.1.0不可用；从当前包 `samples/` 打开1.0.2.3样本成功。旧样本未覆盖，启动器旧样本的升级体验仍是开放问题。

WPS12.1.0.29690新run `58dcfba2a4c188cd1b66c2d9099c9a2c`：服务先就绪，专用表格可见对应run前缀；点击“小帮手→帮我一下”未出现任务窗格。`results.jsonl`复核为0事件、0 claim／0 case。此前打开的调试器仍显示 `Main resource content verification failed: http://127.0.0.1:5173/wps/sheet/index.html`，没有新时间戳，只能证明错误仍可见。此项记入口受阻，不能记API不支持、业务失败或通过。服务已人为停止，锁保留，不重放该run；未清缓存、改授权或绕过安全校验。无关未保存的“工作簿2”保留，需要用户处理后正常退出重开WPS。

此后用户已处理“工作簿2”并正常退出WPS。后续新run `9da7ff00bdcb53920d5554362b6f0e2a` 在 WPS 12.1.0.29690 中由正常入口成功 claim；真实任务窗格可见，fixture 通过并读回打印原值，界面显示 `ExtendedData!B3:F10`、第9行隐藏，`sheet.checkRecords` 选项存在。旧观察阶段尝试点选下拉选项时，桌面接口把内嵌菜单命中为 `Chrome Legacy Window` 非目标窗口；单次刷新后重试仍相同。该阻挡及首次无法使用 `Get-FileHash` 的事实保留在[WPS RECORDS 后续观察](../output/verification/overall-acceptance-20261128-8849f478/wps-records-followup-20261128-9da7ff00.json)，不作为功能失败或 unsupported。随后在同一未重放 run 中，已实际执行预览、取消、确认、过期／旧选区拒绝和四项定位，事件与 UI 结果见[完成补验报告](../output/verification/overall-acceptance-20261128-8849f478/wps-records-completion-20261128-9da7ff00.json)。夹具通过只读共享方式复核，SHA-256 与 run 配置相符。补验时桌面观察仍显示 WPS 工作簿窗口打开；没有关闭或保存。WPS 其他业务、行高恢复及 RECORDS 边界案例仍待验；旧启动锁保留。

样本JSON及Markdown格式整理后，再以最终文件哈希执行同一固定oracle，六项逻辑核对仍通过、保留列冲突仍开放，151个冻结源码输入仍一致；独立报告为[格式整理后逻辑复核](../output/verification/overall-acceptance-20261128-8849f478/s1-fixture-logic-report-formatted.json)，不覆盖初验报告。资料复核修正了用例与十五个持久子项的映射，补齐Excel实机版本及准确事件路径；未新增原生通过。

此前的[证据索引及链接复核](../output/verification/overall-acceptance-20261128-8849f478/evidence-index.json)是 `2026-11-27T18:37:34.281Z` 的历史快照，记录当时报告、文档与样本哈希，区分执行时输入与后续补充的样本说明；它不包含此后的 RECORDS、打印及文字补验，也不代表当前文档哈希。本次另建[WPS 文字增量索引](../output/verification/overall-acceptance-20261128-8849f478/evidence-index-wps-text-20261128-a10f9aef.json)，保留旧索引并记录后续报告与最终文档哈希，同时交叉核验人工保存及打印诊断交付、保存基线、原生尝试时输入和当前源码，不混用快照。`portable.md`中五条0.2.2历史报告链接在本机缺失，已单独标明原证据待恢复；不改写旧结果或借用0.2.3报告补足。WPS下一次重启前的[用户文件处理前置观察](../output/verification/overall-acceptance-20261128-8849f478/wps-user-prerequisite.json)仅记录“工作簿2”标签仍可见，未查看其内容或重新断言保存状态。

仍需完成：五组业务中未开发及未实测子项；WPS 的筛选行／错误值／大结果计数、批量来源定位、行高恢复、表格导出及打印失败后的专项恢复；WPS 文字人工另存为生命周期修复的原生回归、DOCX 独立实开、通知返回修改参数路径；Microsoft Word 扩展输出／通知、四宿主完整矩阵、便携重启／迁移／续期等尚未执行的流程。WPS 固定样本的查重漏填与四处定位、文字通知已有局部实机证据，副本／PDF 的人工证据也各有限定范围，不能替代完整业务验收。已通过首次 Office 授权、严格 TLS、新包样本连接和停止服务，也不代表便携全部流程或一阶段总验收通过。

## 历史：2026-11-28 0.2.3 构建时的验收边界

本节保留用户确认前的构建与核验记录；其中缺少便携证书、严格TLS失败及“仍待完成”以当时状态为准。新增通过证据见上方独立目录，未覆盖旧失败。

本轮证据根目录为 `output/verification/candidate-0.2.3-20261128-83c736/`。产物和证据被 Git 忽略，代码迁移不能自动携带它们。当前状态为 **candidate / incomplete**，没有提交、推送或发布 Release。

- 版本已同步到 `package.json`、锁文件、便携说明与版本测试的 `0.2.3`；开发清单不变，生成的便携清单为 `1.0.2.3`。核验脚本增加显式版本、基线、封包前快照、独立报告目录；新版本拒绝隐式消费旧证据，报告排他创建，运行时仍要求真实便携证书及严格 TLS。
- 本轮在版本更新后重新通过 TypeScript、**35 个文件／1,209 项 Vitest**、**67 项便携隔离检查**（Node 35 + 内存证书 12 + 控制器 20）、WPS 入口生成、生产构建、运行核验器语法及 `git diff --check`。`checks-summary.json` 及逐命令 stdout/stderr 保存命令和退出码；`source-before.json`／`source-after.json` 的 **151 个产品／构建／测试输入**逐项相同。文档更新在冻结范围之外，没有重打已生成的 ZIP。
- 候选 ZIP 为 `output/portable/OfficeHelper-0.2.3-win-x64.zip`，**43 个文件、34,825,029 字节**，SHA256 **`3c146c410f6ea198fdcd35e6a62ff2ec4e62b23a9790dac7bb6507f360c6fc2c`**，与同名校验文件一致。内置 Node `v24.18.0`，构建时间 `2026-11-27T17:36:01.045Z`（北京时间 2026-11-28 01:36:01）。`candidate-final-baseline.json`／`prepackage.json` 固定输入、23 个 dist 文件、封包 Node、许可证及旧产物哈希；0.2.1／0.2.2 的目录、ZIP、校验文件共六项未变。
- 静态核验退出码 0，`portable-0.2.3-artifact.json` 核对 ZIP CRC32、安全唯一路径、43 文件与目录一致、23 个站点文件与 9 个 assets、4 个允许的 WPS 变换、build-info、包内 Node、四项依赖许可证、DOCX／XLSX 内容／内部关系／嵌入清单及诊断／源码映射／私钥排除。微软清单校验退出码 0，`manifest.stdout.log` 含 `The manifest is valid.`；不代表接口或宿主实机通过。
- **严格运行核验退出码 1**：缺少 `%LOCALAPPDATA%\OfficeHelperPortable\certificates\manifest.json`，未生成 `portable-0.2.3-runtime.json`。原始错误及退出码保存在 `runtime-tls.stderr.log`／`validator-exit-codes.json`。没有签发／导入证书、变更信任、用开发 3443 证书替代便携证书或关闭 TLS 校验。
- 单独补充 **37 项 HTTP 检查通过**，见 `portable-0.2.3-http-only.json`。从静态核验解压到 TEMP 的中文／空格路径，用包内 Node、仅 Windows 系统 PATH、`office:false` 启动；23 站点文件、3 目录入口、health 及 10 个拒绝路径通过。正常 `stop` 后退出码 0、stderr 为空；43 解压文件及 ZIP 未变，18765 IPv4／18766 IPv4／IPv6 前后可绑定。报告明确为 `verified-http-only-https-unverified`，不替代 HTTPS、启动器或真实任务窗格验收。
- Excel 扩展 run `740f6639bd5422748b460c0a26cb7663` 的查重漏填核心周期已通过，本轮又于 `2026-11-27T17:19:18.338Z`–`17:20:53.054Z` 核对结果与定位：两项重复、两项漏填，C5／D6／C9／C10 正确，C9 的隐藏行保持隐藏。副本在 `17:29:50.699Z`、PDF 在 `17:31:13.509Z` 确认均为 `unsupported/guidance`；未自动保存文件，不重试或覆盖。事件独立存于 `office-sheet-events.json`，原日志保留。
- WPS 新 run `83c736b354f3f0726b858349cec1f54f` 打开了专用表格，但正常入口没有出现任务窗格，调试器显示 `Main resource content verification failed: http://127.0.0.1:5173/wps/sheet/index.html`。该 run **未 claim、未执行 case**，这是入口阻挡，不能记成 API 不支持或功能通过。保留无关未保存工作簿，没有通过注入脚本或更改安全设置绕过。已停止本轮 WPS 及继承的专用 Office 服务，测试注册和打开的样本保留；观察见 `native-observations.json`。

仍待完成：WPS 正常入口恢复及当前行高恢复实机重验、Word 扩展输出／通知、四宿主完整矩阵、便携 18766 HTTPS 和启动器到真实任务窗格的完整流程。下面 Word r7 通过仍是有效的开发源专项证据，不能提升为候选包总验收通过。

## 历史检查点：新包构建前的收尾状态

以下记录对应 0.2.3 构建前；当时的“最新”“尚未构建”及证据目录仅限该阶段，当前产物以上方记录为准。

- 当前 Word／Excel 已可连接，旧登录／授权限制不再是本机阻挡。Word 格式专项 r7 已于 `2026-11-27T17:07:25.970Z` **实机通过**，`word-format-cleanup-verified` 与 `word-format-passed` 均为 `restored:true`；仅覆盖下述 Word 格式专项，不代表 Word 扩展功能或四宿主矩阵已完成。
- Office 打印设置已在最新源码中收紧为**原生指引、不自动写入**：接口可能省略未启用的百分比或适配页数，无法可靠完整恢复。旧 run 的打印 API 投影通过及部分原生恢复观察不是自动打印通过；WPS 的执行边界按其实际能力分别验证。
- 最新源码自动检查记录于 `output/verification/phase1-closeout-20261127/word-native-boundary-20261127T170102562Z-3aa02868/`：`full-unit.stdout.log` 为 **35 个文件、1,209 项通过、0 失败**；`final-validation-commands.json` 记录全量测试、TypeScript、定向格式和差异检查退出码均为 0，时间为 `2026-11-27T17:03:37.388Z`–`2026-11-27T17:03:57.359Z`。本轮未生产构建或封包，不是新包冻结证据。
- 最新便携隔离检查位于 `output/verification/phase1-closeout-20261127/portable-isolation-latest-20261127T170614327Z-2fecbda7/`，运行至 `2026-11-27T17:06:39.478Z`，退出码 0、受测输入前后未变。原始日志及 `portable-summary-reviewed.json` 核对 **67 项通过、0 失败**：Node 35、内存证书生命周期 12、控制器 20；未变更真实注册／系统信任、未使用产品固定端口或启动宿主界面。此前 1,143／1,171 项源码阶段记录保留，不改写为最新计数。
- 当前独立控制副本的原生基线为纵向、85%、未启用 fit 宽 2／高 3；普通打开保存后磁盘 XML 保留这些值。证据为 `output/native/extended/740f6639bd5422748b460c0a26cb7663/control/open-save-control.json`。这只验证普通打开保存，不能证明助手修改后的恢复可靠，也不改变当前 Office 打印仅指引的边界。
- **现有 0.2.2 ZIP 不含上述最新源码修复，0.2.3 尚未构建**。四宿主完整矩阵、便携 18766 HTTPS 与启动器完整流程仍未完成，总收尾保持未完成；下方旧计数、日志及包哈希仅对应各自阶段。

### Word 格式专项 r7 独立复核

真实 Office `16.0.20625.20142` 的 run 为 `office:text:eedf49e2-53a1-46c7-8749-4742e545b890`。原日志第 450–475 行从 `2026-11-27T17:06:47.727Z` 的 claim 到 `2026-11-27T17:07:25.970Z` 的 passed，共 26 条连续事件，没有中途其他 claim 或失败事件；清理和最终通过均为 `restored:true`。事件未逐条带 run 字段，归属依据是该连续 claim→passed 区间及当前诊断控制流，没有跨轮拼接。

逐项记录核对了字号、加粗／取消加粗、10 个整段独立原值恢复场景（居中、5 个倍数行距、4 个磅缩进）、6 个部分选字／独占结束边界场景、3 组过期选区／后续格式／恢复冲突及空选区拒绝。最终 13 项 coverage 与诊断预期完全一致；诊断在每组中核对取消无写入、非目标属性保留、移动选区后恢复与最终原样回读。6 个已修 Word 源码／测试哈希仍与本轮验证基线一致。

独立归档为 `output/verification/phase1-closeout-20261127/word-r7-review-20261127T171015Z-a9a506/`，包含原始事件、`review.json`、控制流摘录、源码哈希、摘要及 SHA256 清单，已读回核验；原日志和旧轮次证据未修改。这不是副本／PDF／通知扩展矩阵、所有复杂文档／Office 版本、便携流程或工程总收尾通过证明。

## 上一轮：2026-11-27 本机检查与 0.2.2 候选包

该轮交付等级为**候选试用，真实宿主总验收未完成**。以下保留原冻结包与当轮实机检查证据；“最终”“当前”和“冻结”均限定于该轮，不代表后续源码。该轮没有提交、推送或发布 Release。候选包证据根目录为 `output/verification/acceptance-20261127-203609-b00c08/`，该目录与候选包均被 Git 忽略，不随代码迁移。

### 上一轮冻结包的自动验证与身份

- TypeScript 严格检查、Vite `7.3.8` 生产构建通过；Vitest **32 个文件、1,111 项通过、0 失败**。构建前后 **146 个源码、测试及构建输入**逐文件 SHA256 一致，HEAD 保持 `cfcdf1919df13d7dc6c38107aa57c62f55984515`。文档编辑不在源码冻结范围内。证据为 `completion-summary.json`、`completion-vitest.json`、`completion-source-before.json`、`completion-source-after.json` 及相应日志。
- 便携隔离检查 **67 项通过**：Node 35 项、内存证书生命周期 12 项、控制器 20 项，三个命令退出码均为 0。PowerShell 仅对子进程使用临时执行策略参数，未改持久策略、真实注册表或系统信任。首份采集报告因未识别 Node 的 `ℹ` 汇总前缀而漏计；保留原报告，以原始日志复核生成的 `completion-portable-summary-reviewed.json` 为最终计数依据，没有重复运行测试或改写日志。
- 新候选包为 `output/portable/OfficeHelper-0.2.2-win-x64.zip`，**34,824,460 字节、43 个文件**；SHA256 为 `9f807e256da200e54cb09427f6e0e342131a4401393dd239ed6f441630a06d36`，与 `.zip.sha256` 一致。包内 Node 为 `v24.18.0`，封包时间 `2026-11-27T13:51:14.248Z`（北京时间 21:51:14）。本轮 `npm.cmd run package:portable` 复用刚通过检查的最终 `dist/`，没有二次构建或覆盖已有产物。
- 静态核验通过：ZIP CRC32、安全唯一路径、解压目录与 ZIP 一致；23 个站点文件、9 个 assets 与最终冻结内容一致，仅允许 4 个 WPS manifest／ribbon 的预期便携变换；`build-info.json` 全部站点哈希匹配。Office 清单 ID 独立、版本 `1.0.2.2`、端口 18766；DOCX 两段内容及格式、XLSX 的 A1:B5、四个数值及 450.5／112.625、嵌入清单均核对通过。未发现诊断入口／令牌、私钥或 source map。证据为 `candidate-final-baseline.json`、`candidate-final-static.json`。
- 包内运行时已从全新中文及空格 TEMP 路径启动，PATH 仅保留 Windows 系统目录，清除外部 Node 注入选项。**37 项 HTTP 请求检查通过**，包括全部站点文件与入口、健康检查、诊断／源码／source map 路径 404；正常 `stop` 后退出码 0、stderr 为空，18765 IPv4 及 18766 IPv4／IPv6 前后均可绑定，43 个解压文件前后未变。**HTTPS 未验证**：没有可复用的现有便携证书，报告为 `verified-http-only-https-unverified`，证书文件比较数为 0；没有签发、续期、修复或改信任，也未启动加载项或办公软件。证据为 `candidate-final-runtime.json`、`candidate-final-runtime.log`。端口可绑定不等于 HTTPS／TLS 验证通过。
- 本机原有 0.2.1 目录、ZIP 和校验文件均未改变；当前保留的旧 ZIP 为 34,743,531 字节、SHA256 `50aa56d6d161ccf57c3ac8c1e7b92575310c67ed21505738402b6d636e216e2d`。下方历史环境的 34,646,677 字节及 `61cc…` 记录不是本机当前文件身份。
- 收口格式检查中，修改文档及 `git diff --check` 通过；3 个已冻结源码文件仅有 CRLF／LF 行尾警告，内存格式比对确认无其他差异，为保持包与源码冻结身份未改写。最终只读复核见 `candidate-final-readback-static.json`；包内进程和端口收尾见 `candidate-final-runtime-readback.json`；最终证据索引、冻结复核和文档哈希见 `completion-final-evidence.json`。

### 上一轮实机通过范围、发现的问题与剩余阻挡

- WPS 文字 run `9e4d9f1be58b6935ea17a2a170cc2327`：通知的 preview、cancel、confirm 通过，生成独立新文稿且原稿未变。另存副本和 PDF 动作返回 `guidance`，不能计为原生完成；PDF 虽实际产生且独立文件核验通过，不重试或覆盖。对应 `wps-text-files.json`，该 run 服务已停止。
- WPS 表格 run `b42399a8572ff2b271d4394fefd65e3d`：列宽自适应的 preview、cancel、confirm、undo 通过，B:F 显示工作表第 2–6 列已实机核对。旧换行 undo 日志只观测 WrapText，未观测行高，不能证明完整恢复。手工另存的异常 XLSX 中第 6／8／10 行为 28.8／57.6／43.2 磅，源文件对应为 15 磅，映射 WrapText 与隐藏状态一致；这是独立保存的 XML 证据，不是实时原始行高快照，也不是 `document.saveCopy` 通过。证据为 `wps-sheet-wrap-coverage-b42399a8.json`、`wps-sheet-wrap-saved-xml-b42399a8.json`，原日志保留。
- 已修复 WPS 换行恢复：记录并核对逐行可观察高度与隐藏状态，恢复可见行原高度，遇到后续行高／隐藏变化整次拒绝，不写隐藏行高度；产品定向 **140/140**。诊断增加 12 行高度／隐藏状态快照和行高冲突检查，**67/67**，旧假阳性回归已被检出。以上计数包含在 1,111 项中，**新修复尚待实机重验**；隐藏行内部高度不在恢复承诺或验证范围内。打印预览 wrapper 识别与 Windows ZIP 路径／拒覆盖保护也已补强并纳入本轮检查。
- 此前 WPS 阶段未执行表头、打印设置／原生预览、查重漏填、表格导出。更早中断的 run `2520c594bb6435c63f987384a1e106a8` 因恢复前选区不符停止，保留 `wps-sheet-interrupted-2520c594.json`，不能记为恢复通过。
- 此前 WPS 行高重验阶段，`sky.launch_app` 返回 `computer-use request budget exhausted` 后已停止该阶段实机操作；为行高重验生成的 run `8de811034e3647342c5cdb2f541a5dbd` 未 claim、未执行任何 case，专项服务已停止，该 run 不得重放。后续需正常重开专用 WPS 表格并生成新 run，避免缓存旧页面。
- Word 当前可编辑，旧登录黑框不是本机阻挡。用户已亲自安装 Office 开发 HTTPS 3443 证书，`office-addin-dev-certs verify` 退出码为 0；真实 Word 已通过 3443 连接并记录 `host-connected`。本轮初次 `HOST_CONNECTION` 后已成功连通，不再作为当前连接阻挡。3443 开发证书与 18766 便携证书独立，后者仍未验证。
- Word 格式专项全选三段正文后已记录 `selection-verified` 与 `claim`，随后在 `word-format-fixture-verified` 之前的只读阶段出现 `ItemNotFound`；尚未进入格式写入验收，专项未通过。
- 最新 Word 只读对照 run 为 `01a56ed7-de65-456b-9eac-ccd24a196c33:paragraph-control-2`，时间为 `2026-11-27T14:36:38.912Z`–`2026-11-27T14:36:39.228Z`。原适配器的第二次读取报 `ItemNotFound`／`ParagraphCollection.getItem`，raw tracked range 的 `.paragraphs` 第二次读取同样失败；fresh `getRange('Whole').paragraphs` 连续三次读取均 `passed`，每次 `count:3`、`textMatches:true`。track／read／compare（`Equal`）／untrack 均通过。
- 该对照仅使用开发源进行只读诊断，日志没有逐项格式值，不能认定格式一致、格式写入或 undo 通过；Word 格式专项仍未通过。最小候选方向是让 writable 读取使用 fresh range，源码冻结，本轮未实施修复。最终证据已追加归档至 `output/verification/office-resume-20261127-2210/`，旧检查点及 `output/native/results.jsonl` 保留，文件与收尾结果见下节。
- Office Excel 平均值只读专项已实机通过：`2026-11-27T14:54:24.675Z` 至 `2026-11-27T14:54:27.020Z` 依次记录 `sheet-average-fixture-verified`、`sheet-average-cancel-verified`、`sheet-average-result-verified`、`sheet-average-passed`。最终值为 `average:112.625`、`total:450.5`、`cells:4`、`cancelled:true`、`canUndo:false`、`readonly:true`；不包含 undo 或写入验收。
- Office Excel 扩展 run `04b9939b8c8468dd894d03c99702ed7d`（`office-sheet`）已 claim；`2026-11-27T15:07:49.963Z` 至 `2026-11-27T15:18:25.704Z` 记录 fixture、`sheet.header` 的 preview／cancel／confirm／undo 和 `sheet.print` 的 preview／cancel／confirm／undo 全部自动 `passed`。表头 confirm 的适配器读回由 `[true,false,false,false,false]` 变为全 `true`；打印 confirm 读回为 `ExtendedData!B3:F10`、`Landscape`、`zoom:false`、`fitWide:1`、`fitTall:0`。这些只证明已执行的局部检查，不是完整矩阵通过。
- 原生打印界面人工观察到打印区域 B3:F10、横向、宽 1 页、高空白（自动），打印预览共 1 页；长备注受原列宽限制截断，**排版质量未通过**。undo 后原生打印区域 B3:D6、纵向、85% 已核对。未启用的 fit 界面字段显示宽 1 页、高空白，与磁盘夹具原宽 2／高 3 不同；缺少操作前原生界面对照，不能归因于本轮功能变更。适配器 before 仅读到 `fitWide:0`、`fitTall:0`，自动 undo `passed` 不足以证明 API 不可见的未启用界面字段完整保留。
- 代码复核确认 Office 恢复凭据保留 API 原始 `zoom`，恢复时写回并比对该原值；snapshot 将 `null`／`undefined` fit 归为 0。上述代码与 API 检查不能替代未启用界面字段的实机对照，**这些字段的完整保留仍未验证**。
- `2026-11-27T15:25:41.041Z` 已记录 `manual.print-preview` 人工补证；`2026-11-27T15:26:41.121Z` 的 `extended-summary` 为 `acceptance:incomplete`、`evidenceCount:12`、`pending:null`、`undo:null`。随后人工停止本 run 后续功能，未设置 session 的 stopped 状态，不应记为 `failed` 或自动 `stopped`；查重漏填／导出未验。下一步须使用独立控制副本和新 run，比较操作前后原生界面与 API，不将本次有限恢复观察升格为全部属性恢复通过。
- Office Word 格式专项尚未通过，Office 扩展完整矩阵仍未验收，便携 18766 HTTPS 未验证；四宿主总结果保持 `incomplete`。源码和候选包继续冻结。

### 上一轮 Office 归档与清理

- 最终目录为 `output/verification/office-resume-20261127-2210/`；本轮最终文件已追加，旧检查点保留。`office-runtime-events-final.jsonl` 含 72 条事件，首条 `2026-11-27T14:09:50.287Z`、末条 `2026-11-27T15:26:41.121Z`；`word-read-probe-final.js` 为 4,497 字节。`final-checkpoint.json`、`cleanup-final.json`、`cleanup-registration-final.json`、`freeze-final.json`、`FINAL-SUMMARY.md` 已回读；最终检查点时间为 `2026-11-27T15:36:01.863Z`，整体仍为 `incomplete`。
- 专用 Excel 样本已正常关闭，保存提示选择“不保存”，并观察到 Excel 空白窗口。本轮隔离 ID `199d1a05-ad34-4254-a752-4909fc25603d`、`5255fea2-f6de-454a-bfcf-acb562862d7f` 已分别注销并复核不存在；普通共享 ID `26b5f5ec-853a-4c06-9c1c-8ac9ea33421a` 保留。自启 session 92800 经 Ctrl+C 停止后，3443 监听数为 0；这是服务清理，不改变扩展 run 的人工停止结论。
- Word 格式、Excel 平均值及本轮 Office 文字／表格两份扩展夹具的磁盘 SHA256 均与原始一致；冻结输入 **146／146**、`dist` **23／23** 全部匹配。0.2.2 ZIP 仍为 **34,824,460 字节**，SHA256 `9f807e256da200e54cb09427f6e0e342131a4401393dd239ed6f441630a06d36`，与上方冻结身份一致。没有修改产品源码、重建产物、提交、推送或发布 Release。

## 历史：2026-11-27 五项扩展收口与旧 0.2.2 候选交付

以下为前期设备的自动化与封包证据，时间按 Asia/Hong_Kong、Node 为 v24.16.0。同名 ZIP 的旧哈希及 HTTPS 通过记录只对应该历史产物，当前结果见本页顶部；当轮未提交、推送或发布 Release。

- 冻结候选包源码记录：TypeScript严格检查通过；Vitest **26个文件、1,035项通过、0失败**；Vite生产构建通过。原生任务专项包括Office90项、WPS129项，WPS打印预览40项；另有扩展诊断与隔离样本57项。1,035是冻结候选包的完整工作区计数，其中包含另一对话的模块测试，不能解释为1,035项均专属这五项功能。后续并行模块的最新源码复核见本节末尾。
- 构建稳定性：最终构建前后对`src/`、`public/`、`manifests/`、`scripts/`、`portable/`逐文件核对SHA256一致，输出`SOURCE_FREEZE_VERIFIED`。生产资源另行记录逐文件哈希。后续说明文档编辑不改变该构建的内容。
- 最终生产浏览器回归：19项通过，涵盖三项表格排版及打印的预览／确认／恢复，重复漏填检查，副本和PDF参数往返，PDF选区／当前表的明确范围，通知完整预览／草稿往返／独立生成。350px大字号的页面宽度与视口均为350，无横向溢出；控制台0错误／0警告；已查看最终截图。测试为浏览器演示，不读写真实文档。
- PDF安全审查补强：保存窗口期间或输出后状态变化时停止或提示核对残件；WPS局部表格导出在保存窗口前、导出前及输出后核对单表选择和归属，不自动取消分组。WPS文字选区要求可确认的正文StoryType并设置仅选区参数；未知区域、页眉／页脚等转原生指引。文字区域加入快照revision，防止同位置同文字跨区域通过。相关边界均有回归测试。
- 便携隔离：**63项通过**，含31项Node测试（27项打包策略、4项静态服务）、12组内存证书生命周期及20项控制器测试。测试没有改动真实注册表、系统证书信任或用户文档；当前进程的测试脚本执行方式不改变持久执行策略。
- 诊断隔离：四宿主使用各自完整路径、RUN／MATRIX标记及内容矩阵核验；普通文件不能执行。WPS正常URL的专用bootstrap仅由显式启动的专项服务临时提供，不改磁盘public入口、发布注册或生产包。报告使用专用令牌，生产包不得包含令牌、诊断入口、私钥或source map。专项服务启动锁禁止重放同一轮。
- **真实宿主状态仍未通过**：本轮未在扩展样本打开后执行五项新增动作，无新增Word、Excel、WPS文字或WPS表格专项passed报告。Excel仍有“未经授权产品／登录以设置Office”提示；桌面工具收到Esc停止信号后已停止输入。没有代操作登录、授权、安全弹窗或系统信任，没有保存、关闭或更改用户真实文件。历史字号／合计／平均值实测不能替代这些新增能力的验收。

### 并行模块最新源码复核

- 当前工作区最新 `npm run check`：TypeScript严格检查通过；Vitest **32个文件、1,073项通过、0失败**；Vite生产构建通过。定向交叉测试覆盖标书候选、CSV／TSV解析、WPS全文样式读取与适配器写入前校验，共98项通过。
- 标书候选模块已覆盖中文编号、否定要求、截止时间优先分类、UTF-16偏移和截短提示；批量表格模块已覆盖引号／嵌入换行、UTF-8／UTF-16LE／UTF-16BE／GB18030、损坏编码拒绝、来源逻辑记录号和公式样式文字检测。
- WPS全文样式适配器已交叉检查运行时扁平／分组枚举、`Normal`／`正文`样式名、文档与段落归属、连续正文范围、列表／表格识别、写入前旧样式校验、写入后回读和恢复冲突保护。浏览器演示页已核对表格环境 `csv` 搜索、批量入口打开和无误导空状态提示。
- 当前代码格式检查仍有仓库原有的全局 Prettier 基线告警；本轮涉及的源文件已做局部格式化，`git diff --check`通过。该结果和以上自动化检查都不能代替真实宿主写入验收。

本地证据：`output/verification/five-gaps-022-vitest.json`、`five-gaps-022-vitest.txt`、`five-gaps-022-typecheck.txt`、`five-gaps-022-build.txt`、`five-gaps-022-source-before.json`、`five-gaps-022-source-after.json`、`five-gaps-022-dist.json`、`five-gaps-022-browser.json`、`five-gaps-022-browser-console.txt`；截图`output/playwright/five-gaps-release022.png`，驱动脚本`output/playwright/verify-five-gaps-release022.js`。这些均为本地产物，不随Git迁移。

主线程独立复核最终`output/portable/OfficeHelper-0.2.2-win-x64.zip`：43个文件、34,715,579字节，全部ZIP条目CRC32通过，SHA256为`e7227eafabc007ca54a5a39f20c1f107ca90d5e52c695ab8473bf6da642d73e2`，与校验文件一致。19个站点文件与冻结dist逐字节匹配；另4个WPS manifest／ribbon仅为打包脚本规定的便携ID与标签重写，逐项核对一致。`build-info.json`的全部站点哈希匹配，Office版本1.0.2.2、内置Node及两类样本存在。复核证据为`output/verification/five-gaps-022-archive-main-review.json`。旧0.2.1 ZIP再次核对仍为`61cc733aba97ee0b0aac89e50d873851e55536a7475dd0c22ac943b8c35fb002`。

实际解包核验：Word样本两段正文的显式单倍行距与零首行缩进、Excel样本A1:B5的5行10格及450.5／112.625、两种样本内嵌Office清单1.0.2.2均通过，微软清单校验结果为valid。ZIP解压到包含中文与空格的独立临时目录，仅使用包内Node、PATH排除系统Node与npm；HTTP首页、WPS入口与资源200，开启证书及主机身份校验的HTTPS正常，诊断／令牌／源码／source map路径404。标准输入停止服务后退出码0，18765、18766及IPv6回环端口可重新绑定。仅只读复用现有便携证书，证书材料前后未变，没有运行注册、信任变更或Office／WPS启动。证据为`output/verification/portable-022-artifact.json`、`portable-022-manifest.txt`及`portable-022-runtime.json`。主线程自己的5181预览服务和测试浏览器已关闭。

候选包的实际归档、SHA256、微软清单校验、样本／资源一致性及中文路径运行证据另见[便携版说明](portable.md)。交付等级为**候选试用**；完整交付仍须逐宿主通过取消／过期／范围／格式恢复／原生打印预览／文件结果／新通知验收。

## 2026-11-27 平均值模块与本机 WPS 实机验收

- 按模块并行实现并交叉复核：公共快照契约／执行器、平均值功能与指令、Office 类型读取、WPS 原生错误识别及只读诊断。交叉审查找出并修正平均值意图解析的高回溯问题，并恢复两个兼容表达。Worker 测试涵盖原始124字符复现和约10万字符输入；长输入以澄清结束，不阻塞。
- 本机 WPS `12.1.0.19770` 使用源码开发注册 `OfficeHelperSheet`、本地5173 HTTPS/HTTP诊断入口及专用测试令牌。首次加载信任由用户在桌面亲自确认。
- 实际打开 `output/native/wps/OfficeHelper-Native-Test.xlsx`，屏幕核对 A1=`OFFICE_HELPER_NATIVE_TEST`，B2:B5=`120、85、45.5、200`，手动选择 B2:B5。真实 WPS 任务窗格的 `sheet-average-passed` 报告：平均值112.625、合计450.5、4格、取消预览有效、`canUndo:false`、`readonly:true`。诊断在每步前后重新读取原生单元格与选区，未写入、未调用写入或恢复接口；结束时专用样本数值未变。
- WPS 测试通过后已停止携带测试令牌的5173服务，并把仅属本项目的开发注册从 `Test` 路由恢复为普通 `/wps/writer/`、`/wps/sheet/`。18765便携节点保留。
- Office 启动试验使用微软程序 `/x` 和专用文件。Excel 新窗口曾显示 `OfficeHelper-Native-Test.xlsx`；本轮再启动时其标题显示“未经授权产品”，并停在“登录以设置 Office”提示。再次尝试启动 Word 未返回可操作窗口，因此尚未在 Excel 任务窗格验收平均值、尚未在 Word 运行新增格式专项、尚未验证便携Office完整界面流程。
- 最新源码自动验证：382项Vitest（16个测试文件）、TypeScript严格检查、Vite生产构建通过；便携隔离测试31项通过（2项服务、12组证书、19项控制器）。新增WPS样本生成器测试覆盖命名空间、注释伪标签、单引号范围属性及`sheetPr`节点顺序；生成到 `.local/` 的独立Excel样本中5个XML部件均可解析，数值120、85、45.5、200及范围A1:B5核对通过。原生平均值诊断是只读流程，不改变原合计路径。此前0.2.1 ZIP未重打包，不包含新功能。

## 2026-11-27 新设备重建与校验

- 环境：Windows、Node `v24.16.0`；检测到Word／Excel `16.0.20625.20108`、WPS `12.1.0.19770`。便携控制器只读检查报告已有证书有效、受信任、无需续期；3443开发证书不受信任。本轮未更改证书信任或Office／WPS注册。
- 本会话259项Vitest和类型检查通过，本轮生产构建与31项便携隔离检查通过。隔离检查为2项服务、12组证书及17项控制器测试，没有修改真实注册表或系统信任。
- 首次重建后的微软清单校验指出 `0.2.1.0` 低于1.0。已将 `scripts/build-portable.mjs` 的便携清单版本改为 `1.<产品版本>`，当前为 `1.0.2.1`，保留产品 `0.2.1`、加载项ID与端口；重新打包后的实际清单通过微软校验。该结果不等于商店发布或真实宿主验收。
- 最终ZIP为 `output/portable/OfficeHelper-0.2.1-win-x64.zip`，40个文件、34,646,677字节；SHA256为 `61cc733aba97ee0b0aac89e50d873851e55536a7475dd0c22ac943b8c35fb002`，与校验文件一致。构建时间为 `2026-11-27T02:29:06.544Z`，本地香港时间10:29:06。
- 实际解包检查Excel样本A1:B5有5行10格，B2:B5为120、85、45.5、200，合计450.5。模板没有可选dimension节点，范围按实际单元格地址核对。Word样本两段正文均显式单倍行距、零首行缩进。7个assets与dist逐文件一致，ZIP的CRC32检查通过，未发现源码、诊断令牌、source map或私钥。
- 最终ZIP解压到中文及空格路径，使用包内Node，PATH仅含Windows系统目录。HTTP首页、WPS两入口与健康检查200；开启证书校验的HTTPS localhost、127.0.0.1和::1健康检查200；诊断页、源码和令牌路径404；通过标准输入停止服务后退出码0，18765与18766均可重新绑定。仅复用已有便携证书，未复制私钥到包内。
- 本地证据为 `output/verification/portable-20261127.json`、`portable-runtime-20261127.json`、`office-manifest-20261127.txt`；产物与证据不随Git迁移，尚未发布Release。新包的启动器点击、WPS样本界面与Office任务窗格未在本机复验，不得套用服务检查结果。
- 用户已同意继续真实Word新格式和便携Office完整流程。桌面操作工具初始化持续报 `CreateProcessWithLogonW failed: 32`，未能连接实际窗口；本轮未运行Word格式专项，没有新增 `word-format-cleanup-verified` 或 `word-format-passed` 报告，没有保存、关闭或改写用户文档。

## 开发接入的原生宿主实测

| 宿主                       | 本机版本              | 结果与范围                                                                                                                  |
| -------------------------- | --------------------- | --------------------------------------------------------------------------------------------------------------------------- |
| Microsoft Word（历史）     | 16.0.20625.20108，x64 | 真实任务窗格读取选中文字，字号 18 → 22 → 恢复 18 磅通过；不包含新增格式验收                                                 |
| Microsoft Excel（历史）    | 16.0.20625.20108，x64 | 真实任务窗格读取 120、85、45.5、200，合计 450.5 通过                                                                        |
| WPS 表格                   | 12.1.0.19770          | 真实任务窗格读取四个数字，合计 450.5 通过                                                                                   |
| WPS 文字                   | 12.1.0.19770          | 真实任务窗格字号 18 → 22 → 恢复 18 磅通过；报告时间 2026-11-26 06:30:05 UTC                                                 |
| WPS 文字（本轮）           | 12.1.0.29690          | 字号 18 → 22 → 18 磅、加粗／取消加粗及两种方向的恢复通过；报告时间 2026-11-26 13:43:49 UTC                                  |
| WPS 文字居中（本轮）       | 12.1.0.29690          | 三段居中／逐段恢复、部分选字及边界保护通过；最终报告 2026-11-26 14:20:04.646 UTC；正常侧栏预览／取消／确认／恢复通过        |
| WPS 行距／首行缩进（本轮） | 12.1.0.29690          | 原生报告 2026-11-26 16:02:32.403 UTC 为 `spacing-indent-passed`，混合原值与边界检查通过；正常侧栏预览／取消／确认／恢复通过 |
| WPS 表格（本轮）           | 12.1.0.29690          | 专用表格 B2:B5 合计 450.5，原生报告 2026-11-26 13:51:35 UTC；正常侧栏预览／取消／查询、大字号与只读行为通过                 |

测试使用专用文件。原生诊断文件与报告位于本地 `output/native/`，正常试用文件位于 `output/samples/`。以上只证明所列版本的最小场景，不代表所有格式、宿主发行版及异常场景都已通过。

前期 Office 接入曾获用户授权安装微软官方 30 天开发证书，HTTPS 服务端口为 3443；该记录不代表当前机器已完成 Office 配置。WPS 开发服务使用 HTTP 5173。本轮 WPS 验证没有更改系统证书信任或安全设置。开发注册与证书卸载方式见 [宿主接入](./host-integration.md)。

## 自动检查状态

- 本轮分别运行 `npm.cmd test -- --configLoader runner`、`npm.cmd run typecheck`、`npm.cmd run build -- --configLoader runner`：259 项 Vitest 测试、严格 TypeScript 检查和 Vite 生产构建通过。
- 此前 `npm run format:check` 有41个既有文件格式告警，未扩大范围统一重排；本次提交前对全部修改及新增的可格式化源码、测试和文档做局部Prettier检查，通过；`git diff --check`通过。
- 前期网络检查：正常HTTP入口返回200；Node使用系统证书库校验HTTPS后返回200。当时curl／PowerShell的Schannel请求出现握手失败，未据此改动系统TLS设置；真实Office WebView的历史验证记录见上表。本轮浏览器只检查本地HTTP生产预览。
- 早期48项包含原有24项和24项适配器回归测试；字号参数与启动修复后为49项，Word格式续开发后为191项，WPS加粗后为214项，居中后为240项。增加行距／首行缩进后共259项，其中WPS适配器43项、段落43项通过。
- 新增覆盖：WPS 独立范围恢复、过期选区、只读／保护文档、后续修改冲突、跨文档误写；Office 只读快照身份与查询执行。
- 回归测试发现的 WPS 跨文档写入问题已修复：写入前再次核对文档身份与 Range 归属，对应测试通过。
- Vite 已忽略 `output/` 和 `.local/` 文件监听，避免 Office 保存时锁定临时文件导致服务退出。正常运行时未启用测试令牌，诊断入口不会执行测试写入。
- `npm run validate:office`：微软清单校验通过；这不等于商店审核或跨平台实机验收。初始 XML 解析与本地静态入口 HTTP 200 检查也通过。

宿主替身测试验证边界行为，不能替代真实客户端操作与安装验收。

## 本轮文字格式续开发

- 新增加粗／取消加粗、段落居中、1–3倍行距及0–144磅首行缩进，已接入注册表、能力检查、演示适配器和 Word 原生适配器。WPS 已开放以上格式，普通正文段落范围内的原生诊断与正常侧栏验收通过；Excel保持只读查询。
- 字号只接受0.5磅精度，倍数行距只接受0.05倍精度；厘米缩进换算并取至0.05磅，预览显示实际磅值。拒绝负数、单位混用、缺值、多个数值、否定、未知附加动作和未经确认的扩大范围。
- 段落预览显示涉及的完整段落、每段原值和目标值。执行前和恢复前比较完整段落正文、所读格式及文档身份；逐段恢复原值，仅写此次要求的属性。新增宿主替身覆盖选区变化、同段未选中文字变化、换文档、混合粗细、固定行距、编号缩进、超限和写入失败。
- Word行距只在可确认显式 `auto` 规则且与原生值一致时开放；继承规则、固定行距、表格及修订包装不能由当前实现可靠恢复，会拒绝修改。WPS使用运行时行距枚举和磅值，支持单倍、1.5倍、双倍及可恢复多倍规则，拒绝固定、未知或不一致规则。最多20个完整段落，合计20,000字符。
- 浏览器演示中，四项新功能的“预览不写入 → 确认效果 → 恢复”通过。读取渲染样式确认行距24px → 36px → 24px、加粗400 → 700 → 400，缩进24磅显示为32px；居中与恢复通过。350px宽度、大界面字号的缩进预览无横向溢出，确认／取消按钮可见。应用控制台当次未发现错误或警告。
- 最终构建后复验：“设置行距／设置首行缩进”按钮聚焦输入框并仅填写操作前缀；缺少数值时澄清，不生成预览。“加粗且删除文字”只给出逐项说明提示，没有修改；“首行缩进1厘米”预览为28.35磅，取消后无变化。应用控制台没有错误或警告。
- 前一设备未在控制器所查注册表与默认Office安装路径检测到 Word／Excel，因此**当轮没有真实 Word 新格式或便携 Office 完整界面通过记录**。新设备与最新便携包状态见本页上方，不能据构建或服务检查认定真实宿主格式验收通过。

本机默认PowerShell脚本执行策略会阻止 `npm run test:portable` 中的两个 `.ps1` 测试。Node服务测试2项通过；随后分别使用仅当前进程的 `powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests/portable/certificates.tests.ps1` 和 `controller.tests.ps1` 运行隔离测试，12组证书与17项控制器测试通过，合计31项。隔离测试未更改持久执行策略、真实注册表或系统证书信任。Vite默认配置加载在文件沙箱中可能遇到esbuild向上读取目录受限；本轮测试和构建使用 `--configLoader runner` 通过。

## 本轮 WPS 续开发

- WPS 12.1.0.29690 文字任务窗格使用专用 `output/native/wps/OfficeHelper-Native-Test.docx`，字号18 → 22 → 18磅、常规 → 加粗 → 恢复常规、加粗 → 取消加粗 → 恢复加粗均通过；最后还原为原始18磅常规文本。正文不变。
- 同版本表格任务窗格使用专用 `.xlsx`，读取 B2:B5 四格得到450.5，界面与本地报告均为 `passed`；没有写回公式或值。首次加载信任提示由用户处理，自动操作未接受权限弹窗。
- 文字快照和恢复增加粗细冲突检查。混合／未知粗细拒绝加粗，缺失粗细接口仍允许原有字号功能。替身测试覆盖仅修改指定属性、两种方向恢复、确认前变化、切换选区／文件、只读／保护、后续编辑，以及部分写入／回读失败后清除旧恢复凭据。
- 控制器优先使用注册表 App Paths，缺失时校验运行中 WPS 进程的现有绝对 `wps.exe` 路径；本机识别到自定义安装目录 `C:\all\WPS Office\12.1.0.29690\office6\wps.exe`。无注册项且 WPS 未运行时仍无法识别，没有硬编码目录或扫描磁盘。
- 以上是当前 5173 开发接入的最小场景，复杂文件、原生撤销交互、多窗口和其他发行版仍需专项验收。v0.2.1 包含这些功能，便携入口另行验收。
- 收尾已将两个开发注册节点恢复到 `/wps/writer/`、`/wps/sheet/`，读回确认地址正确；停止带测试令牌的服务，并启动未设置测试令牌的普通5173服务。首页及两个入口均HTTP200，携带原测试令牌请求报告通道仍返回403，自动诊断已停用。文字与表格日常入口随后均已实际加载并完成下方正常侧栏回归。

## v0.2.0 便携版验收

便携版采用独立注册项、WPS HTTP 18765 和 Office HTTPS 18766。以下为 v0.2.0 历史记录，与上方开发接入及下方 v0.2.1 记录分开，不能替代新增格式验收。

- `npm run test:portable`：2 项静态服务、12 组证书生命周期、12 项控制器测试，共 26 项通过。控制器测试隔离真实注册表、宿主进程与用户目录；证书单元测试使用内存信任存储。
- 新增便携启动回归检查：捕获并验证 Word／Excel 所用程序、带引号的试用文件路径和正常显示模式。控制器使用模拟启动器，因此该检查不等于本机真实 Office 画面验收。
- 当时源码检查为49项单元测试、严格类型检查和Vite构建通过；当前源码检查见上方259项续开发记录。
- 当时新增的明确字号解析尚未在四个宿主真实文档验收；当前已加入加粗、居中、行距、缩进源码，实机状态见上方；新增 Excel 操作仍未实现。
- 原生启动器 `--smoke-wps`：在包含中文和空格的解压路径中，实际 EXE 启动本地 HTTP 服务、健康检查和停止流程通过。这项检查不是 WPS 任务窗格全部操作的验收。
- 独立临时状态目录中的证书创建、当前用户信任、强制续期、旧指纹清理和移除实测通过；Windows 信任提示由用户确认。未修改微软共享开发 CA。
- 已修正 Windows 证书命令的时间参数：按 UTC 计算时限后转本地时间，避免香港时区下少 8 小时。修正后无 Root 信任的独立签发及 HTTPS 校验通过，签发后测得剩余 29.999988 天，符合 30 天有效期。
- HTTPS 测试显式使用刚签发的证书作为信任依据，保持证书验证开启；`localhost`、`127.0.0.1`、`::1` 访问及服务停止后端口释放通过。这不等同于 Office WebView 的新一轮验收。

本机持久启用便携版 Office 的验收未执行：自动审批将授权理解为临时证书测试，拒绝了持久配置操作；未绕过该限制。Office 首次启用留给用户通过启动器完成，便携版完整 Office 界面端到端流程仍待实测。

当时构建产物为 `output/portable/OfficeHelper-0.2.0-win-x64.zip`。该历史 ZIP 在中文与空格路径解压、子进程 PATH 仅含 Windows 系统目录（没有 Node/npm）时，实际 EXE 启动、健康检查与停止通过。压缩包内 41 个文件，扫描未发现私钥、开发源码或诊断入口；便携 Office 清单通过微软校验。当前 EXE 未签名，自动更新和商店发布未完成。

## 2026-11-27 v0.2.1 便携包构建记录（空表样本修复前）

- 当次本地包为 `output/portable/OfficeHelper-0.2.1-win-x64.zip`，共40个文件、34,743,531字节。实际SHA256与校验文件一致：`50aa56d6d161ccf57c3ac8c1e7b92575310c67ed21505738402b6d636e216e2d`。这是修复空表样本之前的旧包，本机当前仍原样保留；另一设备曾重建出上方 `61cc…` 版本，但未替换本机旧包。此旧校验值不适用于本机新的 0.2.2 候选包。产物不随Git同步，尚未发布Release。
- `build-info.json` 记录版本 `0.2.1`、Node `v24.18.0`、构建时间 `2026-11-26T16:33:20.031Z`。包内 Office 清单版本 `0.2.1.0`，使用便携专用 ID 和18766端口；说明已列出本轮新格式。Word 样本两个正文段落均明确 `w:line="240" w:lineRule="auto"` 及 `w:firstLine="0"`。
- 当次ZIP内7个前端assets与当时构建输出的数量及逐文件SHA256一致。路径和文本标记扫描未发现开发源码、`native` 报告、测试令牌、source map、私钥文件或私钥头。`app` 下的 PowerShell／Node 文件为必需运行脚本。
- 259 项 Vitest、31 项便携隔离检查、类型检查和生产构建通过。新包在中文与空格路径解压，子进程 PATH 仅含 Windows 系统目录时，真实 EXE `--smoke-wps` 报告 `started: true`、`healthy: true`、`stopped: true`，不依赖系统 Node/npm。
- 正常启动器的“开始使用”“打开 WPS”按钮通过；Word／Excel 按钮因本机未安装而禁用。界面“停止助手”及关闭启动器均通过，之后 TCP18765 可重新绑定；重新打开启动器并点击“开始使用”成功，HTTP健康检查为200。WPS 原文档没有被关闭或保存。四个WPS开发／便携注册节点的名称与本地URL均已核对正确。

## 2026-11-27 便携侧栏实测与交接

- **便携WPS18765正常文字侧栏通过。** 用户重启WPS并自行确认 `OfficeHelperPortableWriter` 加载信任后，在12.1.0.29690验收字号、加粗／取消加粗、段落居中、倍数行距和首行缩进的预览、取消、确认与恢复。部分选字的1厘米首行缩进作用于完整段落，恢复成功，其他标题不受影响。
- **便携表格侧栏通过。** 专用 `output/native/wps/OfficeHelper-Native-Test.xlsx` 的A1为测试标记，B2:B5为120、85、45.5、200；取消无写入，再预览并确认显示“合计450.5，共4个数字，结果仅显示在这里”。恢复按钮禁用，原值未改。该检查使用专用测试文件，不代表包内空白示例表通过。
- 包内Excel示例为空的根因已定位：微软模板为带命名空间、自闭合的 `x:sheetData`，旧替换表达式未命中。`scripts/build-portable.mjs` 已支持带／不带前缀、自闭合／成对节点，保留前缀和属性，生成5行10格的A1:B5数据范围；缺失或重复节点拒绝构建。实际模板及4种结构变体的XML检查通过，Word正文替换也补了失败断言。当时修复后的ZIP尚未重建或实机验收；最新重建与包内检查见上方。
- **真实Word新格式无通过记录。** 本机没有可用桌面Word／Excel，桌面授权未确认。用户授权上传的专用三段DOCX已上传Word网页版并能阅读，切换编辑时提示无法打开文档。专项清单尚未上传，格式脚本未运行；本地HTTPS仍不受信任，未绕过浏览器提示。报告没有Office专项结果，历史字号18→22→18不能覆盖新增格式。
- Word后续成功标准：真实宿主生成 `word-format-cleanup-verified` 和 `word-format-passed`，两者均 `restored:true`。源码审查未发现三段正文格式的明显结构问题；模板自带自动任务窗格使用桌面Registry来源，是待隔离的兼容因素，尚未确认原因。可先用移除自动加载项关联的相同正文DOCX确认网页编辑，再手动侧载清单。
- 用户决定暂缓真实Word新格式、便携Office完整流程这两项验收，先提交推送、换设备继续。本次没有继续实机操作。提交前重新运行259项Vitest、31项便携隔离检查、类型检查及生产构建，均通过。环境重建和接续分支见 [项目进度](progress.md)。

## 既有浏览器演示检查

- 字号预览不修改示例；确认后 18 → 22 磅，恢复后回到 18 磅。
- 取消无写入；短句匹配可用，未知指令有提示。
- 表格四个数字合计 450.5，不改写单元格，也不启用恢复。
- 360px 宽度及大字号没有横向溢出；原生入口连接失败不回退演示。
- 当次浏览器检查为 0 条错误、0 条警告。

此前截图在本地 `output/playwright/desktop.png`、`sheet-result.png`、`narrow.png`。这些是演示界面证据，不能代替原生任务窗格证据；输出目录不纳入源码版本管理。

## 尚待验证或交付

其他版本／平台兼容、混合格式和保护文档的完整实机矩阵、原生撤销交互、未保存文档／多窗口／重开文档、隐藏行与错误单元格等场景仍需验证。当前 Word 格式专项 r7 已通过本文顶部列出的过期选区、后续格式和恢复冲突场景，不能扩大为所有宿主或文档状态通过。便携WPS正常侧栏已有前一设备通过记录，0.2.3 候选包已构建，但本机便携侧栏与新包完整流程仍待复验。Office Excel 平均值及查重漏填／结果定位已有局部通过，最新源码的打印设置只给原生指引、不自动写入；旧自动打印 API 投影和有限原生观察仍保留为历史证据。完整扩展矩阵、便携 18766 HTTPS 及 Office 完整流程仍待验收。五人用户研究、自动更新和正式分发尚未完成。

## 2026-11-26 续开发补充：WPS 段落居中与正常侧栏

- 自动化累计240项通过，类型检查和生产构建通过。WPS 12.1.0.29690 实测枚举位于 `app.Enum` 平铺结构；实现同时兼容分组结构，不硬编码枚举数值。居中已在正常侧栏开放。
- 专用三段文件生成命令：`node scripts/prepare-wps-fixtures.mjs`（先有 `npm run prepare:native` 生成的基础文件）；输出 `output/native/wps-paragraphs/OfficeHelper-Native-Test.docx`，左／右／左、18磅常规，另生成表格450.5数据。
- 专用三段文件原生诊断于2026-11-26 14:20:04.646 UTC最终 `passed`，记录位于 `output/native/results.jsonl`。通过三段居中及各自左／右／左原值恢复、部分选字作用于完整段落、取消无写入、移动选区后仍恢复原目标、独占结束边界、过期预览拒绝、后续编辑恢复冲突及插入光标拒绝。专用文件最终恢复18磅常规、左／右／左，正文未变。
- 正常文字侧栏通过：空选区提示；第一段部分选字对应1个完整段落的预览；取消保持左对齐；确认居中、恢复左对齐；字号18→22→18；常规→加粗→恢复常规；“看看选中了什么”显示26字符／18磅。专用文件已保存为原始内容与格式。正常侧栏本次未直接输入取消加粗，该方向已有原生诊断通过记录。
- 窄侧栏实机发现预览与错误提示在下方、不易发现；已补显式自动滚动并保留预览标题焦点，提示不抢走参数输入焦点。修复后的正常文字侧栏回归通过：从顶部提交空选区居中请求，错误“请先选中要处理的文字”自动显示；第一段部分选字再点击居中，完整段落预览和确认／取消按钮自动进入视口，取消后保持原对齐和正文。
- 用户自行处理 OfficeHelperSheet 加载信任提示后，正常表格侧栏通过：识别 `$B$2:$B$5`；合计预览自动显示范围及查看结果／先不做按钮；取消无写入；重新预览并查看结果显示“合计450.5，共4个数字，结果仅显示在这里”。查询不启用恢复，四格仍为120、85、45.5、200，文件没有修改标记。
- 表格侧栏大界面字号回归通过：从顶部输入“算一下合计”，预览与两个按钮自动完整显示，确认查询后450.5结果自动可见，无横向溢出；输入“算合计并删除单元格”只给出一次一个操作的澄清提示，没有预览或单元格修改。验收后已恢复默认界面字号。此项确认执行的是只读查询，不涉及实际删除。
- 最终读回已保存专用文件：文字三段正文、左／右／左对齐、18磅常规及表格四个原始值不变；后续滚动回归未执行文字格式写入。加载信任提示均由用户操作，自动操作未点击权限确认。

## 2026-11-26 续开发补充：WPS 行距与首行缩进

- 正常侧栏已开放两项入口。累计259项自动化测试通过，其中WPS段落43项，覆盖运行时非Office枚举、混合原值逐段恢复、缺失接口、固定／不一致规则、写入失败、回读失败及冲突拒绝。字符缩进随字号改变有效磅值的回归也通过；类型检查与生产构建通过。
- 专用三段文件原生诊断最终报告为2026-11-26 16:02:32.403 UTC的 `spacing-indent-passed`、`restored: true`，记录在 `output/native/results.jsonl`。通过1／1.5／2／1.2／3倍行距、0／24／28.35／144磅缩进、单倍／双倍／多倍混合原值与字符／磅缩进恢复；两项各自通过部分选字、独占结束边界、移动选区恢复、过期预览及恢复冲突。字符缩进下字号18→22→18也通过。
- 实机发现仅写 `FirstLineIndent` 会保留原有字符缩进而忽略磅值；实现先将 `CharacterUnitFirstLineIndent` 清零再写磅值，恢复时还原字符值。原生单精度的28.350000381磅与14.400000572磅按twip网格归一化；原始值仍保留用于恢复。
- WPS将1／1.5／2倍规范化为内置单倍／1.5倍／双倍规则。写入、回读与恢复按实际规则处理；异常的“多倍规则但值为12／18／24磅”因无法精确恢复规则而拒绝。文档网格保持原样，视觉行高仍可能受网格影响。
- 正常侧栏通过三段 `行距设为1.5倍` 的完整段落原值／目标值预览、取消无修改、确认后可见行距变化及恢复。入口只填前缀，缺值时提示补充数值。
- 正常侧栏通过第一段部分选字的 `首行缩进1厘米`：预览说明作用于1个完整段落并显示0→28.35磅；取消无修改，确认后首段起点右移，第二／第三段未变；恢复后首段回到原位置。WPS侧栏恢复后偶有版面延迟重绘，点击正文后原布局可见，原生回读也已确认恢复。
- 本次诊断恢复运行前捕获的内存格式：三段左／右／居中、18磅常规、单倍行距、零缩进；它与此前保存样本的左／右／左不同。本次未保存或覆盖已有未保存改动。临时诊断启动代码已移除，普通5173服务不含测试令牌，日常入口HTTP200，报告通道403。上述为开发接入证据；随后 v0.2.1 的重新打包与验收范围见前文。
