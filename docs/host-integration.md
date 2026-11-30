# 宿主接入

本页记录源码开发接入。普通试用用户请按 [便携版说明](./portable.md) 解压并双击启动，无需安装 Node.js。不同阶段的实机结果与产物分别记录，不互相代替；最终产物身份及验证结果见 [验证记录](./verification.md)。

## 2026-11-28：0.2.3 候选包接入边界

- 本机Office `16.0.20625.20142`的Word／Excel已可连接，WPS为`12.1.0.29690`。Office开发3443与便携18766证书独立；本轮用户亲自确认便携Office授权后，5.1只读Inspect显示有效且受信任、`reason:ready`，严格TLS的32项HTTP／HTTPS核验通过。
- Word 格式专项 r7 已于 `2026-11-27T17:07:25.970Z` **实机通过**，清理和最终结果均为 `restored:true`；独立复核覆盖 26 条连续事件、无失败及完整 13 项 coverage，详见 [验证记录](./verification.md)。最新 1,209 项源码测试、TypeScript 和 67 项便携隔离检查通过；这些不代替 Word 扩展矩阵或便携真实界面流程。
- Office 打印接口可能省略未启用的缩放值，无法完整读取并可靠恢复；最新源码已改为**原生指引、不自动写打印设置**。旧 run 的 API 投影通过不能视为自动打印通过，WPS 仍按实际能力分别判断。
- **0.2.3 候选包已包含上述修复**；本轮重新通过类型检查、1,209 项源码测试、67 项便携隔离检查、生产构建、43 文件静态核验、微软清单及 37 项 HTTP 检查。151 个构建输入与旧 0.2.1／0.2.2 产物哈希保持一致，见 [验证记录](./verification.md)。
- Excel 查重漏填及 C5／D6／C9／C10 定位已实机通过，隐藏行保持隐藏；副本与 PDF 确认为指引。WPS 新 run `83c736b354f3f0726b858349cec1f54f` 的正常入口显示 `Main resource content verification failed: http://127.0.0.1:5173/wps/sheet/index.html`，未领取矩阵或执行 case；本轮未绕过校验或关闭无关未保存文件。
- 从0.2.3包内新样本实际连接便携Word／Excel：Word选区7字符／18磅，Excel四数字平均112.625、预览取消及结果正确。旧用户目录样本仍引用0.2.1.0，未覆盖，升级体验另列缺口。启动器停止后18765／18766／5173／3443无监听；证据见`output/verification/overall-acceptance-20261128-8849f478/`和[验证记录](verification.md)。授权前证书缺失／TLS失败是保留的历史，不能继续写成当前阻挡。
- WPS后续run `58dcfba2a4c188cd1b66c2d9099c9a2c`仍未出现任务窗格、0 claim／0 case，原调试器错误无新时间戳。该轮服务停止、锁保留，正常退出重开前需用户处理无关未保存“工作簿2”。四宿主完整矩阵、便携完整流程及[一阶段业务子项](phase1-acceptance-register.md)仍未完成，原测试注册和样本保留。

## 上一轮本机接入检查点（已由上方收尾状态更新）

以下为上一轮检查时的环境和原始结论；其中“源码冻结”“未实施修复”及服务清理状态只描述当时阶段。

- 本机 Office `16.0.20625.20142` 的 Word 当前可编辑，WPS 为 `12.1.0.29690`。下方旧设备登录／授权阻挡及换设备记录属于历史，不是本机当前阻挡。
- 用户已亲自安装 Office HTTPS 3443 开发证书，`office-addin-dev-certs verify` 退出码为 0；真实 Word 已通过 3443 连接并记录 `host-connected`。本轮初次 `HOST_CONNECTION` 后已成功连通，不再作为当前连接阻挡。便携 HTTPS 18766 的证书与开发配置独立，仍未验证。
- Word 格式专项全选三段正文后已记录 `selection-verified` 与 `claim`，随后在 `word-format-fixture-verified` 之前的只读阶段出现 `ItemNotFound`；尚未进入格式写入验收，专项未通过。最新只读对照中，原适配器和 raw tracked range 的第二次段落读取均在 `ParagraphCollection.getItem` 报 `ItemNotFound`；fresh `getRange('Whole').paragraphs` 连续三次读取通过，每次 `count:3`、`textMatches:true`，track／read／compare（`Equal`）／untrack 也通过。
- 上述仅为开发源只读对照，日志没有逐项格式值，不能据此认定格式一致、写入或 undo 通过。最小候选方向是让 writable 读取使用 fresh range；源码保持冻结，本轮未实施修复。本轮最终证据已追加归档到 `output/verification/office-resume-20261127-2210/`，含 72 条最终事件和 4,497 字节只读探针，旧检查点及 `output/native/results.jsonl` 保留；详细文件、run 与时间见 [验证记录](./verification.md)。
- Office Excel 平均值专项于 `2026-11-27T14:54:27.020Z` 实机 `passed`：4 个单元格的平均值为 112.625、合计为 450.5，`cancelled:true`、`canUndo:false`、`readonly:true`；这是只读查询专项，不包含 undo。
- Office Excel 扩展 run `04b9939b8c8468dd894d03c99702ed7d` 的 fixture、表头 preview／cancel／confirm／undo，以及打印 preview／cancel／confirm／undo 已记录自动 `passed`。原生打印界面人工观察到 B3:F10、横向、宽 1 页、高空白（自动），预览共 1 页；长备注受原列宽限制截断，排版质量未通过。undo 后已核对原生打印区域 B3:D6、纵向、85%；未启用的 fit 界面字段为宽 1 页、高空白，与磁盘夹具原宽 2／高 3 不同，缺少操作前界面对照，不能归因于本轮功能变更。API 不可见的未启用字段是否完整保留仍未验证。
- 该 run 的人工打印补证已记录，summary 为 `incomplete`（`evidenceCount:12`、`pending:null`、`undo:null`）。随后人工停止执行后续功能，session 的 stopped 状态未设置，不记作 `failed` 或自动 `stopped`；查重漏填／导出未验。代码复核确认恢复保留、写回并比对 API 原始 `zoom`，snapshot 将 `null`／`undefined` fit 归为 0；这些不能替代原生未启用字段的验证。下一步应使用独立控制副本和新 run 比较操作前后界面及 API。以上为开发源局部结果，不代表完整扩展矩阵或便携包验收通过；详细时间与范围见 [验证记录](./verification.md)。
- 本轮清理已完成：专用 Excel 样本选择“不保存”后正常关闭，观察到 Excel 空白；两个隔离注册已注销并复核，普通共享入口保留。自启 session 92800 经 Ctrl+C 停止，3443 无监听；Word 格式、平均值和本轮两份 Office 扩展夹具的磁盘哈希均与原始一致。冻结输入 146／146、`dist` 23／23 匹配，候选包身份未变。
- WPS 文字通知已实机 `passed`；另存副本和 PDF 动作仍为 `guidance`。PDF 文件虽有独立核验，也不等于助手导出动作已原生完成。
- WPS 表格列宽自适应的 preview、cancel、confirm、undo 已实机 `passed`，B:F 显示工作表第 2–6 列已核对。旧换行撤销日志未观测行高，不能作为完整恢复证据；逐行行高／隐藏状态保护及诊断已补入，产品和诊断定向测试分别 **140/140、67/67**，实机重验仍待完成。只验证可观察行高和隐藏状态，不验证隐藏行内部高度。
- 此前 WPS 阶段未执行表头、打印、查重漏填和表格导出。WPS 行高重验阶段，`sky.launch_app` 报 `computer-use request budget exhausted` 后已停止该阶段实机操作；新 run `8de811034e3647342c5cdb2f541a5dbd` 未 claim，44566 专项服务已停止，该 run 不得重放。
- 最终 TypeScript、生产构建、**1,111 项 Vitest**及**67 项便携隔离检查**通过，新候选包静态与 37 项 HTTP 检查通过。本机无可复用便携证书，**18766 HTTPS 未验证**；3443 开发证书已验证，两者独立。产物身份和完整证据见 [验证记录](./verification.md)；真实宿主总验收仍未完成，没有提交、推送或发布 Release。

| 项目           | 源码开发版                                | Windows 便携版                                            |
| -------------- | ----------------------------------------- | --------------------------------------------------------- |
| WPS 页面       | HTTP 5173                                 | HTTP 18765                                                |
| Office 页面    | HTTPS 3443                                | HTTPS 18766                                               |
| Office 注册 ID | `26b5f5ec-853a-4c06-9c1c-8ac9ea33421a`    | `f5202c69-1f59-4e09-b510-829a3748a31b`                    |
| WPS 节点       | `OfficeHelperWriter`、`OfficeHelperSheet` | `OfficeHelperPortableWriter`、`OfficeHelperPortableSheet` |
| Office 证书    | 微软共享开发证书工具管理                  | 本产品专用、当前用户信任的 30 天叶证书                    |
| 启停与移除     | 下述 npm／PowerShell 命令                 | 启动器内“开始使用”“停止助手”“移除本机配置”                |

两种方式的注册项与证书各自独立。便携版不会卸载微软共享开发 CA；源码开发版的证书卸载命令也不用于移除便携版证书。便携版 Office.js 仍需访问微软 CDN，Office 开发侧载并非商店发布。

## Microsoft Office

1. 安装依赖：`npm ci`。
2. 运行 `npx office-addin-dev-certs verify` 检查开发证书；当前本机已由用户本人安装，验证退出码为 0。若新设备缺少证书，需用户本人运行 `npx office-addin-dev-certs install --days 30` 并自行处理系统信任提示，不得自动安装或更改信任。历史设备的安装记录或便携证书状态不能代替此检查。证书文件位于对应用户的 `.office-addin-dev-certs` 目录；`npm run dev:office` 读取其中的 `localhost.key` 和 `localhost.crt`。
3. 运行 `npm run setup:office` 注册 `manifests/office/manifest.xml`，并生成 `output/samples/OfficeHelper-Sample.docx`、`OfficeHelper-Sample.xlsx`。已有同名试用文件会保留，避免覆盖试用内容。
4. 运行 `npm run dev:office`，保持 https://localhost:3443 服务运行。
5. 用 Word／Excel 打开相应试用文件，从加载项入口使用侧边栏。Word 先选中文字，再预览并确认字号修改；Excel 选中金额区域查看合计。

本机 WPS 可能接管 `.docx` 文件关联和 `Word.Application` COM 名称；双击文件不保证打开 Microsoft Word。可运行 `powershell.exe -NoProfile -File scripts/open-office-samples.ps1 -App Word`（表格用 `-App Excel`），该脚本明确指定常见安装路径下的微软程序；其他安装路径请从对应软件内打开文件。

清单权限为 `ReadWriteDocument`。WordApi 1.1 支持读取，WordApi 1.3 才开放字号修改与恢复；ExcelApi 1.1 支持读取。启动时检测能力，不支持时明确提示。Office.js 仅在 Office 入口从微软官方 CDN 加载。

- `npm run validate:office`：校验开发清单；校验结果不等于商店审核通过。
- `npm run remove:office`：移除本项目的 Office 开发注册。
- `npx office-addin-dev-certs uninstall`：卸载开发证书；与本项目注册分开处理。若其他开发加载项也依赖该证书，卸载后它们也可能需要重新配置。

开发证书和 localhost 地址不能直接用于生产分发。正式发布需受信任的 HTTPS 服务、相应清单 URL 和目标平台分发流程。

## WPS

1. 运行 `npm run setup:wps` 生成文字／表格入口并注册开发加载项。
2. 运行 `npm run dev`，保持 http://127.0.0.1:5173 服务运行。
3. 打开 WPS，使用“小帮手 → 帮我一下”。若之前已运行 WPS，保存自己的工作后重新启动，以加载更新的注册。文字端先选中文字测试放大、加粗／取消加粗，以及普通正文段落居中、倍数行距、首行缩进与恢复。表格端选中区域查看合计或平均值；平均值只计数值单元格，文字／空白／布尔值说明后忽略，错误单元格则拒绝计算，结果只显示在助手中并包含所选隐藏／筛选行。首次加载信任提示由用户自行确认。

两个入口分别为 `/wps/writer/`、`/wps/sheet/`，共用侧边栏分别带 `?host=wps&kind=text`、`?host=wps&kind=sheet`。`CreateTaskPane` 返回任务窗格对象或句柄时，入口分别处理；若返回句柄，再调用 `GetTaskPane`。

注册脚本读取 `%APPDATA%/kingsoft/wps/jsaddons/publish.xml`，仅合并 `OfficeHelperWriter`、`OfficeHelperSheet` 两个节点，保留其他插件。已有配置先备份到项目 `.local/wps-registration-backups/`。`npm run remove:wps` 只移除这两个节点；不会删除其他插件或试用文件。配置结构不符合预期时脚本停止。

WPS 12.1.0.19770 的文字与表格基础链路为历史通过记录；本轮当前12.1.0.29690的文字字号、加粗／取消加粗，以及普通正文段落居中、倍数行距、首行缩进及恢复已通过，表格四格合计450.5的原生诊断也通过。正常文字侧栏的预览、取消、确认及恢复，正常表格侧栏的预览、取消与只读合计均通过；文字错误提示、预览及表格默认／大字号反馈的自动滚动已实机回归。加载信任提示由用户自行处理。段落最多20段／20,000字符，拒绝表格、列表、固定或无法精确恢复的行距；缩进参数接受磅／厘米，不接受字符数。这不代表所有个人版、企业版或发布渠道均兼容。`manifests/wps/publish.example.xml` 是参考结构，不能覆盖用户已有配置。异步 JSAPI 等其他运行时应在适配层单独支持，不扩散到功能模块。

## 演示与实机验证

浏览器直接打开开发服务首页使用内存演示文件；真实用户从办公软件内打开助手。显式请求 Office／WPS 宿主但连接失败时显示错误，不回退演示。

`output/samples/` 是正常试用文件；`output/native/OfficeHelper-Native-Test.docx`、`.xlsx` 和 `native-check.html` 是开发者诊断专用。`npm run prepare:native` 生成一般诊断样本；`node scripts/prepare-native-check.mjs --sheet-average` 为Excel生成平均值专项清单；该专项也准备WPS测试任务窗格，供 WPS 专用 `.xlsx` 使用。它严格要求专用文件名、A1标记及选区B2:B5四个固定数字，并逐步重读原生选区／工作表；只报告平均值与原有合计，不写入表格。报告通道需要本地测试令牌，结果写入 `output/native/results.jsonl`，不用于日常产品流程。

重跑原生测试时，先关闭上次的专用测试文件并停止开发服务，然后生成测试入口，使用 `npx office-addin-dev-settings register .local/office-native-check.xml` 与 `powershell.exe -NoProfile -File scripts/register-wps.ps1 -Action Test` 切换开发注册。在两个服务终端分别设置 `$env:HELPER_NATIVE_TEST_TOKEN = (Get-Content .local/native-token -Raw).Trim()`，再启动 Office／WPS 服务。可在宿主界面手动选中专用标记或 B2:B5；诊断页最多等待选区约5分钟。仓库也保留 `scripts/test-office-native.ps1`、`scripts/test-wps-native.ps1` 作为开发者辅助脚本，Office 脚本若发现 COM 指向 WPS 会停止，需要先明确启动微软程序。本轮 WPS 验证使用界面选区，未运行这两个辅助脚本。测试页只有文件名和内容标记均匹配时才修改字号并恢复；WPS 文字还会测试加粗、取消加粗和各自恢复，最终还原原始粗细。首次加载信任提示必须由用户操作。

段落专项诊断使用 `node scripts/prepare-wps-fixtures.mjs` 生成的 `output/native/wps-paragraphs/` 三段文件，原对齐左／右／左；不可在文件仍打开时重新生成。WPS 文字诊断还覆盖完整段落居中与逐段恢复、部分选字、取消、独占结束边界、移动选区恢复、过期预览和恢复冲突，最终还原原始内容及格式。

行距／首行缩进专项使用同一三段样本，在WPS任务窗格内加载 `/native-check.html?host=wps&kind=text&token=<本地令牌>&check=paragraph-format&run=<本次唯一标识>`，并选中三段完整正文；通过时报告 `spacing-indent-passed`。脚本仅接受专用文件名与精确正文，临时构造混合行距和字符／磅缩进，验证后恢复运行前捕获的状态。报告通道对同一个运行标识只允许一个任务窗格占用；重跑需更换 `run` 或重启测试服务。等待稳定加载后再开始，避免Vite热重载中断诊断；不要把自动运行代码加入日常入口。

Word 新增格式使用独立专项：运行 `node scripts/prepare-native-check.mjs --word-format`，生成 `.local/office-word-format-check.xml` 与 `output/native/word-format/OfficeHelper-Native-Test.docx`，不会重写正在使用的 WPS 样本或更换已有测试令牌。样本三段初始行距为1／1.5／2倍，首行缩进为0／12／−12磅，且左右缩进各不相同；诊断必须核对正文及这些原始格式后才修改。使用携带本地测试令牌的HTTPS开发服务，在真实Word中打开该样本并侧载专项清单，选中完整三段正文。诊断覆盖字号、加粗／取消加粗、居中、倍数行距、首行缩进、取消与恢复，以及部分选字、选区变化、过期预览、恢复冲突和插入光标拒绝；只有 `word-format-passed` 且 `restored:true` 才计为专项通过，普通 `passed` 的 `coverage:font-size-only` 不覆盖这些功能。

历史设备记录：前一设备在2026-11-27无可用桌面Word，桌面授权未确认。用户当时授权上传专用DOCX及测试清单；实际DOCX已上传Word网页版，阅读成功，编辑初始化失败，清单尚未上传、专项未运行。成功标准需同时有 `word-format-cleanup-verified`、`word-format-passed` 且 `restored:true`，该阶段均无记录。当时HTTPS证书仅在工作区 `.local/word-format-certs/` 生成，有效期7天，未安装到系统信任库；临时配置为 `.local/word-format.vite.config.ts`。网页编辑失败可用移除自动加载项关联的相同正文DOCX隔离排查，当时尚未确定原因。

历史换设备记录：同日另一设备检测到 Word／Excel `16.0.20625.20108`，当时已有便携证书有效且受信任，复用于18766打包服务检查，没有重新安装或迁移私钥。该设备开发3443证书不受信任，不能与便携配置混同。Office `/x` 专用样本启动可见窗口试验已有结果，但当时登录／授权提示阻挡新加载项测试；该历史限制不影响当时 WPS 表格平均值专项通过，也不代表本页顶部的本机当前状态。

测试结束只对本次切换过的宿主恢复正常注册（Office 使用 `npm run setup:office`，WPS 使用 `npm run setup:wps`）；移除服务终端的 `HELPER_NATIVE_TEST_TOKEN` 环境变量并重启服务。生产构建不包含诊断页面。

## 后续真实版本验收

- 安装／卸载保留其他插件，重启后能找到入口。
- 空选区、混合字号、只读与保护状态给出清楚提示。
- 单格、多格、公式结果、文本数字、错误值、隐藏／筛选行和超限范围。
- 多文档、未保存文件和多窗口切换；预览后变化应拒绝旧任务。
- 字号修改与恢复、后续编辑冲突、原生撤销交互和保存后的恢复。
- 连接失败、Office.js 加载失败、接口缺失和开发证书失效。
- 320–480px 侧边栏、键盘操作、系统缩放及目标用户独立完成任务。

## 官方资料

- [Office 版本与能力集](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/office-versions-and-requirement-sets)
- [开发加载方式](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)
- [WPS 加载项开发与发布](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/wps-integration-mode/wps-addin-development/wps-addin-development-instructions)
- [WPS 任务窗格](https://open.wps.cn/documents/app-integration-dev/wps365/client/wpsoffice/jsapi/addin-api/TaskPane/task-pane-overview)
