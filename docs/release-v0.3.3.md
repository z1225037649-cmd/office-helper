# 0.3.3 发布说明与验收记录

**v0.3.3 r15 已完成本地验收和打包，尚未对外发布。** 2026-12-30（UTC）复核通过。Windows x64 交付物为 `output/portable/OfficeHelper-0.3.3-win-x64.zip` 和同名 `.zip.sha256`。使用步骤见[便携版说明](portable.md)，验收范围见[实机验收表](v0.3.3-acceptance.md)与[本轮执行清单](release-checklist-v0.3.3.md)。

## 本版变化

- **切换文件后保护原选区。** 切换文档、工作表或工作簿后，旧预览会被拦截。请确认目标，重新点击命令框再输入。工具加载失败时可局部重试。
- **改进 WPS 原生处理。** 文字和表格分别核对窗口与进程归属。原生转换不可用或存在待清理任务时，可以切换到内置工具重新预览。请核对转换后的版式、目录和分页。
- **修复停止清理。** WPS 调整挂载 XML 属性顺序后，启动器仍能识别并移除自己的节点。任务中断时保留恢复记录，原实例安全退出后可重查并回收。遇到隐藏副本或无法识别的记录，按[待清理说明](portable.md#遇到待清理提示时)处理。

范围为 WPS 文字／表格侧栏和 Windows 本机离线文件工具，不加入大模型、语音、Microsoft Office 宿主扩展、商店发布或自动更新。

## r15 冻结与核验（2026-12-30 UTC）

冻结源码为 `818d6f3821f8eeb4ef343e9fb3885047baa7c473`（`fix(portable): recognize WPS mount XML normalization`）。当前 `output/portable/OfficeHelper-0.3.3-win-x64.zip` 为 43,935,980 字节，SHA-256 `53d0754b771cc03ba2429c5ef9ccf3e4ebdc72bd7ddf58c8af5a4b51883b8fd3`；build-info 时间为 `2026-12-30T04:01:48.582Z`，包内 Node 为 `v24.18.0`。726 个构建输入、232 个站点文件、250 个包文件及 13 项历史产物已按 `output/verification/release-0.3.3-r15/` 核验，后续文档提交与冻结 source commit 分开记录。

从 v0.3.2 源码到本轮冻结源码的范围为 `8bd84fb4fca0e832468dcc6e6a9a7dbe4fecdc04..818d6f3821f8eeb4ef343e9fb3885047baa7c473`。已用 Git 核对[全部 33 个提交](../output/verification/release-0.3.3-completion-r15-20261230/final-review/source-range.txt)。其中 30 个截至 r14，随后是两次说明更新 `39cf4c9`、`c87521f` 和本轮修复 `818d6f3`。本次验收文档另行提交，不改变实际封包来源。

- **工程与运行时通过。** 冻结前完成类型检查、测试和生产构建，日志在 `.local/v033-handoff-r15/`。最终复跑格式、类型、103 文件／3,226 项单测、66 项便携测试和 WinPS 51 个隔离场景／345 条断言，均通过。[固定端口报告](../output/verification/release-0.3.3-runtime-r15-fixed/portable-0.3.3-runtime.json)记录中文空格路径下，排除系统 Node／npm 后用包内 Node 在 18765 两种模式完成 50 项 HTTP 检查。服务退出码 0，端口释放，包文件未变。该探针使用控制器替身，原生接口只验证 405／403／400。实际窗口、正式控制器与 WPS 结果单独记录。
- **完整等价审计通过 40 项。** `package-equivalence.json` 实际核对两轮 ZIP、全部文件 CRC／哈希、目录、冻结输入及站点。250 个包文件中 247 个字节相同，变化只有 `Launcher.exe`、`app/controller.ps1`、`build-info.json`；build-info 的语义差异只有 builtAt。全部 232 个站点文件相同，当前 726 个输入与 r15 冻结相符。Launcher 源码及编译输入相同仍不等于新二进制等价，因此另行执行真实新 Launcher 生命周期复测；沿用的焦点、取消恢复、未保存内容保护和局部重试结果限于未变组件，未在 r15 重跑整套矩阵。
- **正式恢复真实重排字段成功。** r15 未修改控制器的 Remove 对真实 r14 遗留挂载返回 `removed=true`／`ok=true`、退出 0。旧字段属性顺序为 WPS 重排后的顺序，与 receipt 的规范顺序不同，完整解码值相同；未手工修改 XML、未终止进程。禁用合成 `AcceptanceBenignRetain` 解码值保留，恢复当刻 9 个既有 WPS／ET 身份及旧 Launcher 均在，随后旧 Launcher 正常退出。早期 11 份状态中的新挂载 XML 顺序保持稳定。随后故障实验开始前，两条 r15 自有挂载也出现属性重排，解码值相同，第一次正常停止即正确移除。
- **实际 Launcher 与双宿主重开通过。** 来宾 preflight 的 250 个实际文件与 r15 artifact 全符；资源管理器双击新 Launcher 后，包内 Node 的父进程、运行时／服务路径、站点参数与 18765 监听均绑定本候选。Writer 拒绝混合粗体选区后，对第三段统一选区完成加粗预览、确认、保存及正常关闭重开，侧栏正确连接且粗体可见保留。Sheet 在两类文档宿主正常关闭后由新进程链重开，连接正确工作簿，单个 D3 的公式 `=B3*C3`／值 30 保留；这次未重做 D2:D3 两格合计。
- **Writer 保存文件独立回读通过 15 项。** `representative-writer-readback.json` 确认四段原文逐字保持，仅第三段 20 个 Unicode 文本字符的有效粗体 false→true（含两个空格，WPS 选区计数 18），标题及其余段粗体状态保留，其他 9 份样本与基线逐字节相同。目标段落标记也带直接粗体。WPS 保存会扩展 OOXML 样式／主题／默认项等结构；原有非粗体运行属性、有效段落属性、纸张与四边距保持，但没有 r15 仅保存对照，不承诺全部格式或字节等价。保存快照早于关闭重开，重开后的持续由截图支持，未另证重开后磁盘哈希相同；取消、恢复和全焦点矩阵仍引用 r14 原证。
- **受影响生命周期独立复核通过 23 项。** `lifecycle-review.json` 逐项绑定 11 份状态、保存样本、观察记录及全部 26 张实际查看的原始截图。正常 Stop 最终 UI22、再 Start UI24、正常 X 最终 UI26 与快照一致；过渡 UI21／25 不作最终结论。恢复、Stop 与 X 后自有两条挂载均不存在，`ownership.wps=null`、`runtime=null`，自有 Node 退出、18765 无监听。ownership 文件和任务根目录保留，直接及递归枚举包含文件和目录、全部为空且无读错误。禁用合成节点在 11 份状态中保持；CEF 6776 在恢复后文档操作期间自然退出，其余 8 个旧身份和最终 Sheet 身份保留，不声称全部 WPS 进程退出或 9 个旧身份全程保留。真实第三方插件运行兼容不在合成节点已证范围。
- **物理断网首次启动通过 7 项。** 用户在本机先断网后启动 r15。全新 Edge 159 配置禁用缓存并绕过 Service Worker，中文、英文、数字 OCR 与导出相符。完成 6 个懒加载模块、13 项功能、14 份下载读回和 6 页 PDF 目视。页面与附加工作线程的 38 个本机 HTTP 响应均匹配候选资源，未见外网请求。13:02:37 记录功能完成，13:02:56 确认服务退出、18765 释放，13:03:20 恢复联网。详见[断网验收及限制](../output/verification/release-0.3.3-completion-r15-20261230/offline-preparation/physical-success-review/acceptance.md)。此前四轮失败另见[实机验收 C 节](v0.3.3-acceptance.md#c-r33-offline清缓存后首次启动即物理断网)，包括[共用截止时间审查](../output/verification/release-0.3.3-completion-r15-20261230/offline-preparation/shared-deadline-failure-review/review.md)和[联网等待到期复核](../output/verification/release-0.3.3-completion-r15-20261230/offline-preparation/online-wait-expiry-review/review.md)。
- **故障后的阻断、回收与重试通过。** 在普通版 WPS 12.1.0.30321 的干净 Windows Sandbox 中，中断负责千页任务的自有 PowerShell 后，私有 WPS 及 4 个文件仍在，新请求返回 503 `cleanup-pending`。第一次停止已移除挂载并提示待清理。实例隐藏，测试人员核实仅有已保存的只读合成副本后通过 COM 协助正常关闭。第二次停止由启动器回收任务。未强制结束 WPS 或手动删除任务。见[故障时序与 24 项复核](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/recovery.md)。
- **原生结果复核通过。** 重启后 7 次实际 POST 均返回 200，四类原生输出、页码回导、故障重试及在途停止均已覆盖。两份千页 PDF 分别逐页匹配，表格金额与长编号正确，目录已更新。页码 DOCX 的 PAGE 缓存仍为 1，WPS 回导 PDF 的实际页脚为“测试 3”。两份单页 PDF 提取时正文双空格折为一个，DOCX 仍保留两个。见[文件与图像回读](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/native-readback.md)。最后 9 个既有 Office 身份及合成禁用节点保留，未发现自有进程、端口监听、目标挂载或任务子项。
- **故障处理的适用范围。** 包内 Node 使用独立任务根和替身实测默认 120 秒超时，先返回 504，重试返回 503，占用进程正常退出后回收成功。[41 个隔离用例](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/isolated-com/review.md)和[9 项 Windows COM 对象检查](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/rcw-review.json)覆盖失败后的引用释放与归属保护。真实 WPS 卡死、RCW、Close、Quit 和属性读取抛错未强制复现。无法确认归属时可能持续保留任务，不能保证后台实例自动退出。

本节新增审计与读回报告相对 `output/verification/release-0.3.3-completion-r15-20261230/`。`package-equivalence.json` SHA-256 为 `4997ecd549e5dc2c4dd9520774924e8ef91422c3c767cabd91e7ce5d15cb4244`，`lifecycle-review.json` 为 `819829eef4e76f8ac5dfac3ef916cea9a9ce9705ec7c0a5240e88c1ab780b0bb`，`representative-writer-readback.json` 为 `98c71c170ba0079d05bffb4cce6ff81781d1544f8a2d88c4ac2ece9bb64e81d9`。r15 baseline／prepackage／artifact 的哈希见[执行清单](release-checklist-v0.3.3.md)。再用原始前置文件独立核验了本轮 ZIP，3 项校验器回归和[最终静态核验](../output/verification/release-0.3.3-completion-r15-20261230/final-review/portable-0.3.3-artifact.json)通过。下文各历史阶段的待办和失败仅反映当时情况。

## r14 历史候选与核验（2026-12-29 UTC）

历史候选包为 `OfficeHelper-0.3.3-win-x64.zip`，冻结源码 `878011925eb515a833b3f0338da93e4c1d0d64f7`，43,935,602 字节，SHA-256 `5416a211b9c35fc74975ac8276ee8bd5fda8abe595ef5f21b72dc1a143978359`。从上个版本源码 `8bd84fb4fca0e832468dcc6e6a9a7dbe4fecdc04` 到冻结提交共 30 个提交。完整候选已归档在 `output/verification/release-0.3.3-r14/preserved-candidate/`，独立环境验收资料位于 `output/v0.3.3-r14-实机验收/`。

- r11（`4c6f51e`）通过隐藏空白窗口核对文字实例。r11 表格导出仍返回 503，注册入口是 wps.exe，窗口属于 et.exe。r12（`a5c3a82`）增加同安装位置、文件身份、公司和产品版本核验。r12 已成功生成四类原生输出，文字工具首次加载失败后重试仍失败。
- r13（`4f6d5f6`）为失败的面板导入递增重试参数，补充段尾回车提示。隔离探针发现表格子工具又请求了失败的父模块。r14（`8780119`）提取共用代码并增加构建依赖检查。r13 原包留在 `output/verification/release-0.3.3-r13/preserved-candidate/`。
- 格式、类型、生产构建和 103 个文件的 3,226 项测试通过。便携测试 66 项，启动器 18 个场景／41 条断言，控制器 16 个场景／95 条断言，校验器 3 项通过。日志在 `.local/v033-handoff-r14/`。08:43 UTC 冻结 726 个输入、232 个站点文件、13 项历史产物。静态核对 250 个文件，固定端口 18765 两种模式共 50 项 HTTP 检查通过。报告位于 `output/verification/` 下的 `release-0.3.3-r14/` 和 `release-0.3.3-runtime-r14-fixed/`。
- 同一 ZIP 的浏览器焦点检查通过 22 组，重试使用 `?retry=1`，未重复请求原始地址。11 项文件工具检查通过，独立读回 13 份下载。报告为 `release-0.3.3-focus-r14/focus-result.json` 和 `release-0.3.3-files-r14/readback.json`。
- 隔离任务目录内无效输入返回 400，四项原生处理成功，停机退出码 0。放入历史回执副本后，四项均为 503 cleanup-pending，保留 1、回收 0，退出码 28。两轮均释放端口。见 `release-0.3.3-wps-r14/session-summary.json`。
- Windows 11 专业版 x64 26200，资源管理器从含中文和空格的目录启动。当前账号下两项 PDF、目录和页码均返回 200，核对表格金额、长编号、目录域、页码起始值和页眉页脚。下载定位返回 204，在资源管理器中找到对应文件。操作前后 WPS 身份一致，挂载时两条 R18 和两条便携节点共存。实机证据见 `output/verification/release-0.3.3-wps-r14-live/`。
- 补充在途停机观察使用同一候选包和隔离任务目录。请求 `toc-input.docx` 后，在任务回执进入 `activating` 时发送 `stop`，请求仍返回 200 和 1 页 PDF。服务以退出码 0 结束，最终回执为 `pendingCount=0`、`recoveredCount=0`，任务目录清空且 stderr 为空。两次独立证据和返回 PDF 保存在 `.local/v033-inflight-stop-20261229/`。该结果覆盖一次在途停止闭环，超时、故障和身份不明路径仍需单独验收。
- 干净环境准备在 Windows 26200.10251 上受阻。沙盒功能已启用，完整 ScanHealth 为 Healthy，SFC 仅校验未发现完整性违规；沙盒商店更新报 `0x803fb017`，经典版报初始化错误 `0x80070002`，最小配置复测一致。客体未启动，未执行客体内 WPS 安装或项目验收，不记为 R33-CLEAN-PC 或 R33-OFFLINE 通过。缺少的具体文件尚未定位，候选包未变；证据见 `output/verification/release-0.3.3-sandbox-r14-20261229/`。

- 后续通过商店日志产品 ID `9NSMXC3NB0HN` 和 `winget show` 核实 Windows Sandbox 官方条目。当次 `0x803fb017` 前的事件明确记录经本机代理连接微软许可证服务失败；当前 curl 根路径连通不等于商店授权成功。未修改代理或安装软件，经典版缺失文件仍未知，B／C 继续受阻；补充证据为同目录 `store-product-followup.json`。

- 2026-12-30 01:23（+08:00）修复补充：用户授权后，使用已核对微软官方元数据哈希和有效微软签名的 Edge 159.0.4402.78 完整 MSI，以 `/passive /norestart` 更新，退出码为 0，未自动重启。更新后 `C:\Program Files (x86)\Microsoft\EdgeUpdate\1.3.329.19\EdgeUpdate.dat` 存在，大小为 12,288 字节。同一 `Offline.wsb` 随后启动成功、退出码为 0，客体 ID 为 `6f21a9ea-f1bf-4396-9227-7a3a22d56ae4`。修复前失败快照保留；新证据为上述沙盒证据目录中的 `edge-installation.json`、`edge-post-install-state.json`、`sandbox-retest.json`。
- 同次客体安装前基线为独立 `WDAGUtilityAccount`、Windows build 26100，未发现 Microsoft Office、WPS 或开发用 Node，未发现网络适配器，`C:\Kit`、`C:\Setup`、`C:\Results` 三个映射目录均存在，见同目录 `guest-baseline.json`。普通版 WPS 安装正在进行，B 的真实操作与清理闭环仍未完成。虚拟网卡禁用不能代替 C 的物理断网，A／C／D 仍未签收，候选包与未发布状态不变。

- 2026-12-30 01:53（+08:00）局部验收补充：客体已通过核验过签名与哈希的普通版 WPS 完整安装包完成安装，实际注册版本为 12.1.0.30321；见上述沙盒证据目录 `guest-wps-installed-prelaunch.json`。相同哈希 r14 ZIP 在桌面“办公小帮手 r14 验收”中文空格路径解压，经资源管理器双击 Launcher、点击“开始使用”后启动并挂载，界面与实际服务一致。独立干净环境和双击启动两项已记录通过，B 其余整行条件仍待验收。
- 客体专用 Edge 配置中的 OCR、PDF、DOCX、XLSX 代表任务及内置 PDF 转换完成，三个 OCR TXT 六行精确匹配，中文／英文／数字置信度为 90%／91%／90%。独立 Python 读回通过 6 项检查并保存 6 页 PDF 渲染，核对 PDF 提取／反序、DOCX 正文与关键格式、合并 XLSX 数值类型／长编号／安全公式文本及两份转换 PDF 实际文字。表格 PDF 长编号换行但完整；内置转换重新排版，不代表原版式等价。本轮无客体 WPS 原生导出输出，不能关闭包含该能力的文件工具验收整行。记录为同目录 `files-cdp/` 各阶段 `result.json` 和 `files-independent-readback/readback.json`。
- 两条无在途任务的启动器生命周期路径完成局部观察：直接关闭后 Launcher PID 4184／Node PID 7236 退出，18765 无监听，`ownership.wps=null`，`publish.xml` 为 `<jsplugins></jsplugins>`，任务目录为空；再次双击 Launcher（PID 9848）并开始使用可重新挂载，点击“停止并清理”后 Node 退出、端口释放、挂载清空。两轮均保留 WPS PID 3552／6044 的原启动时间身份。证据为同目录四份 `lifecycle-*.json` 及对应 netstat 和截图；在途停止、未保存文档及其他插件共存等条件未因此签收。
- WPS 首次加载 `OfficeHelperPortableWriter`（`http://127.0.0.1:18765/wps/writer/`）的信任提示和拼音输入法的必应建议提示均已由使用者亲自处理。2026-12-30 02:10—02:43（+08:00）继续真实 Writer 侧栏局部测试：连接到 `文字验收.docx`，真实按键标记、拼音空格选字、组合态回车不提交、系统复制粘贴及普通回车提交均已观察；命令未见进入可见正文。第三段选区读到 20 个字符、12 磅，清理标点空格预览后点击“先不做”，原逗号和双空格可见保留。取消后已保存并复制 10 份合成样本，尚未独立读回，不据此认定内容与格式完全一致。
- 此阶段 UI 截图、逐步观察及取消后快照位于 `output/r14-Sandbox/Results/ui-20261230/`，归档 `session-summary.json` 的等待信任状态也仅代表此前暂停点。当时 Writer 确认／恢复／格式闭环、Sheet 真实交互与保存重开复核待完成；这些子项已由下节后续证据补齐，历史失败和暂停记录保留。

### 2026-12-30 r14 同包历史补充验收

**r14 历史失败记录**：用户处理合成节点提示后，UI64–65 观察到新 Writer 打开 `文字验收.docx` 且侧栏已连接，state10 记录 Writer PID 9968。随后 UI66 正常停止提示“挂载记录与WPS状态不一致，已保留现有配置，请检查后重试”。`output/r14-Sandbox/Results/completion-20261230/lifecycle/11-stop-mount-inconsistency/state.json` 确认 Node 退出、端口释放，但自有两条挂载及 ownership 保留。原因为 WPS 重排 `jspluginonline` 属性后，控制器的 `OuterXml` 比较误判；当时 B 失败／未签收。下列早期成功和暂停点按各自时段保留，修复及 r15 受影响复测结果见上节。

**历史工程修复阶段**：控制器改为比较完整空元素及完整解码属性集合，仅容许属性重排／等价 XML 拼写，保留值、命名空间、子节点、重复节点、固定归属及原始共享文件竞态保护。独审 `output/verification/release-0.3.3-completion-20261230/issue-mount-normalization-review.json`（SHA-256 `6c52895e983ba0c0aa952bc11110c0aaba9dab0a47b668a1f02362d74579077d`）及同名 `.md` 无阻断发现；独审未运行 guest 或回归。之后工程执行者完整 WinPS 回归 51 个隔离 WPS 生命周期场景／345 条断言、`npm run check` 均退出 0。r14 产物已完整归档到 `output/verification/release-0.3.3-r14/preserved-candidate/`，`preservation.json` SHA-256 为 `63d53825f4e7911ebddd97c849f284c1ecce8f79aa19e6c4147305083d3ccbf2`。当时 r15 尚未冻结；后续冻结、新包正式恢复与实际生命周期复测见上节，不以工程回归替代实机结果。

以下证据相对 `output/verification/release-0.3.3-completion-20261230/`，不更换冻结源码、ZIP、构建时间或包内文件。

- **Writer 代表闭环通过。** `live-readback/writer-cycle-summary.json` 的 11 项检查均通过：标点／空格清理只改变第三段目标文本，恢复后内容及原生保存格式／结构一致；加粗取消时 10 份样本字节不变，确认只改变第三段有效粗体，恢复后内容／有效格式／结构一致。保存关闭重开阶段磁盘未再变化，其他 9 份样本始终字节一致。真实标记、拼音、系统粘贴、普通回车及正文／侧栏切换有操作与截图记录；不声称全部视觉分页或字体回退等价。
- **Sheet 代表闭环及目标切换保护通过。** `live-readback/sheet-cycle-summary.json` 的 14 项检查均通过：D2:D3 合计 55，公式及缓存 25／30、长编号保留；金额转换取消时 10 份样本字节不变，确认仅修改 B2:B3 值／类型、两项格式和 B 列自动列宽，恢复及重开后的内容、有效格式、结构和维度与原生保存基线一致。原生保存对照复现首次存盘格式变化，不能归因为助手改写。工作表及工作簿切换后旧预览均被拦截。真实输入及操作见 `live-ui/observations.jsonl` 与截图 01–42。
- **客体四类原生输出通过。** `guest-native/readback.json` 的 33 项检查覆盖真实 HTTP 200 的 `word-pdf`（78,715 字节）、`excel-pdf`（31,751 字节）、`contents`（10,311 字节）和 `pages`（11,756 字节）。PDF 已渲染核对，表格完整长编号在同一行；目录由 STALE 更新为 ChapterAlpha／第 1 页，并保留 TOC／PAGEREF。页码 DOCX 记录起始页 3、页眉“验收”、页脚“测试”和 PAGE 域，缓存文本仍为 1。随后仅用独立上传副本真实导出一次 PDF，`pages-render-readback.json` 的 9 项检查与 `pages-render-visual-review.json` 确认实际页脚为“测试 3”。最初补充脚本因 WinPS 5.1 对无 BOM UTF-8 的解码失败，发生在 HTTP 前；失败原件保留，修复脚本编码后才执行该一次请求。补充期间消失的无标题 PID 6944 已核对为 kdevops 加载辅助进程，退出原因未归因，文档承载进程保留；不据此声称产品关闭用户文档。
- **正常／在途生命周期子流程通过。** `lifecycle-readback/report-01-06.json` 的 8 项顶层检查均通过。120 页任务先于点击停止完成，仅计正常停止；1000 页任务的停止截图早于 safe 回执和 HTTP 200，1120 页逐页标记均读回。停止后自有自动化／Node、监听、任务文件、ownership 和便携节点清理，两次重启与正常关窗一致，预存 11 个 WPS／et 身份保留。合成工作簿未保存的 A1=8 经这些路径仍在，之后另存 XLSX 独立读回数值 8。其他插件证据仅为禁用合成 XML 节点保留，不证明真实插件运行兼容；任务文件清空也不独立证明无空目录。忙碌时有进度条及按钮禁用，旧“已启动”文字暂留，无专用等待文案，最终显示清理成功。
- **离线准备完成，物理验收未完成。** `offline-preparation/preparation-summary.md` 记录 13／13 功能流程、14／14 独立读回、6 个实际懒加载模块、38／38 包内资源正文哈希匹配、页面／worker 外网请求 0 和 6 页 PDF 视觉核对。250 个包文件不变，自有 Edge／服务退出、18866 释放。该 smoke 未操作物理网络、真实 WPS 或 Launcher，不能替代 C 的清缓存物理断网首次启动。
- **A 列明的目标／焦点矩阵补齐。** `focus-final-review/review.zh-CN.md` 确认 r14 本机懒加载失败→重试→主命令安全输入及未聚焦提示；后续 `writer-document-switch-review.json` 6 项检查通过，跨到另一空白 Writer 后旧加粗预览被拒绝，显式重新点击命令框后真实 9 仅在侧栏，正文可见空白，前后 10 份保存样本哈希／长度相同。操作与截图 51–55 支持这些结果，不证明自动保持焦点或全部输入法／迟到竞态。
- **C8 列明场景补齐。** `focus-final-review/local-error-continuity-review.json` 的 7 项检查及 UI58–62 支持：正常停止服务后首次展开 FileTools 出现局部加载失败，不重启／重载／重试而完成原生合计 55／2 个数字，回看错误仍在；正常 Start 后仅局部 Retry 恢复控件，显式重新点击命令框后真实 9 仅在框内。连续操作记录与前后截图绑定，并非同屏错误与结果；未在该重试步另选文件处理或完整读回工作簿，不外推所有模块和自动焦点。配套 `local-error-continuity-source-binding.json` 的 6 项检查将观察日志原字节冻结为只读快照，原报告／截图未变，后续实时日志追加不影响复现。
- **用户处理提示前的故障与 B 边界。** `fault-review/report.md` 支持 C4–C7 按明确工程边界通过。最终只读 `fault-review/final-boundary-assessment.md`／`.json` 进一步区分：C1 正常／在途停止已证，新已认领实例故障后保留→503 阻断→精确实例退出→安全回收仍无真实全链；主验收不以降低恢复承诺关闭 C1。C2／C3 仅记录工程与正常路径，真实 RCW／Close／Quit／getter 异常未测，不保证所有异常均可清空副本或自动恢复。`lifecycle-readback/host-restart-07-08-review.json` 已证旧文档宿主退出、Sheet 新进程链及正确侧栏连接；PID 4800 复用按启动时间／路径区分，未要求所有辅助进程退出。Writer 重开随后出现合成 `AcceptanceBenignRetain` 信任提示，UI63 当时为暂停请用户亲自处理；后续结果由本节顶部 UI64–66 接续，不能把该节点称为从未尝试加载或真实第三方插件执行通过。
- **当时空闲 task-root 补查。** `output/r14-Sandbox/Results/completion-20261230/lifecycle/09-post-c8-idle-task-root/task-root.json` 在 03:43:56 UTC 直接／递归枚举文件及目录均为空、无读错误、无修改，已证当时无空任务子目录。此时服务在 C8 Stop／Start 后运行、Writer 信任仍待处理；该空闲读点不能替代最终 Stop 后同步清理快照。

这些 r14 结果补齐当轮 A 列明矩阵和旧暂停点的已完成子项，当时 B／C／D 及整体仍未签收，工程采用 `.local/v033-handoff-r14/` 既有 3,226 项单测及封包／静态／运行时记录。r15 的完整结论见上文。

## r10 历史候选与核验（2026-12-29 UTC）

本轮冻结源码为 `0c1697d5b46925b47054afcc9cb38d3855dcf4f7`，从 `8bd84fb4fca0e832468dcc6e6a9a7dbe4fecdc04` 到本次冻结共 25 个提交。当前包为 `output/portable/OfficeHelper-0.3.3-win-x64.zip`，43,933,128 字节，SHA-256 `6c132a29c9668cbda45f1a5cc7374a4978d97673dc054d848d6ae69afb49d3e4`。r9 的目录、ZIP 和校验文件已按原始报告核验并归档至 `output/verification/release-0.3.3-r9/preserved-candidate/`。

- 下载定位仅调用 Windows 资源管理器，独立创建并清理自己的设置文件。其他四项 WPS 操作继续检查待清理任务。确认写入进程退出后重新比对完整任务回执，删除前再次比对回执和自动化状态。探测期间发现身份变化时保留任务。
- 工程检查通过 103 个文件／3,223 项测试、类型检查和生产构建。便携测试 63 项通过，新增下载定位、回执变更、自动化身份变更三项。另通过控制器 16 个场景／95 条断言、格式检查和校验器 3 项回归。日志在 `.local/v033-handoff-r10/`。
- 封包前冻结 724 个输入、231 个 dist 文件及 13 项历史产物。首次编译 Launcher 遇到 CS0016 拒绝访问，保留 `.local/v033-handoff-r10/partial-CS0016/`，改用本轮独立 TEMP／TMP 后封包成功。静态检查核对 249 个文件。固定端口 18765 上 config 和 files 两种启动模式共 50 项 HTTP 检查通过，均正常退出。见 `output/verification/release-0.3.3-r10/portable-0.3.3-artifact.json` 和 `output/verification/release-0.3.3-runtime-r10-fixed/portable-0.3.3-runtime.json`。
- 隔离浏览器中两类侧栏共 22 组焦点探针、11 项文件工具检查及 13 份下载独立读回通过。中、英、数字 OCR 样本置信度分别为 90、91、90，六行识别文本匹配。见 `output/verification/release-0.3.3-focus-r10/focus-result.json` 与 `output/verification/release-0.3.3-files-r10/readback.json`。
- 包内服务实测空任务目录下文字三项预检返回 `503 native-unavailable`。隔离放入 r6 回执副本后，四项原生请求返回 `503 cleanup-pending`。下载定位查找特意缺失的文件得到预期 404，未覆盖资源管理器成功选中文件。服务保留旧任务，以 28 退出，释放端口。见 `output/verification/release-0.3.3-wps-r10/session-summary.json` 和同目录 `reveal.json`。
- r10 包内站点文件与 r9 逐项比对一致。下方真实 WPS 挂载、文字和表格操作来自 r9，r10 仍需按[实机验收表](v0.3.3-acceptance.md)验证同包完整流程。

## r9 历史候选与核验

从 v0.3.2 源码到本轮冻结源码，已按 `git log 8bd84fb4fca0e832468dcc6e6a9a7dbe4fecdc04..7a8631bc1e586103a8dba3dd7c0605371096764c` 核对 23 个提交，涵盖输入保护、懒加载恢复、启动器与 COM 生命周期、便携核验及选区绑定。后续验收文档单独记录。

- 源码冻结为 `7a8631bc1e586103a8dba3dd7c0605371096764c`，分支 `v0.3.3`。r9 将 WPS 预览、报告定位及失败重试绑定到原选区，并在 COM 清理期间重新核验私有实例归属。文档 Close 抛错时保留临时副本和回执。
- r9 ZIP 归档为 `output/verification/release-0.3.3-r9/preserved-candidate/OfficeHelper-0.3.3-win-x64.zip`，43,932,992 字节，SHA-256 `3f5cb2016b4f9cd78508ac5ec75082a0473648b0d5d2b2630188e03519480dd4`。同名 `.sha256` 与实测哈希一致。包内构建时间为 `2026-12-26T05:03:32.663Z`，运行时为 Node `v24.18.0`，共 249 个文件。静态报告 `output/verification/release-0.3.3-r9/portable-0.3.3-artifact.json` 核对了冻结输入、目录与 ZIP、历史产物、许可证及含中文和空格的解压路径。
- 完整工程检查通过，覆盖 103 个测试文件／3,223 项单测、TypeScript 和生产构建。便携测试 60 项通过，含 18 个启动器场景／41 条断言，另有 16 个控制器隔离场景／95 条断言。格式检查及校验器 3 项回归通过。日志位于 `.local/v033-handoff-r9/`。
- 首轮运行时报告 `output/verification/release-0.3.3-runtime-r9/portable-0.3.3-runtime.json` 在隔离端口 18838 验证配置启动及 25 项 HTTP 检查，固定端口的 `--files` 模式未执行。随后用同一 ZIP 在 18765 复跑，两种模式共 50 项 HTTP 检查通过，均正常退出并释放端口。完整报告为 `output/verification/release-0.3.3-runtime-r9-fixed/portable-0.3.3-runtime.json`。启动器按钮标签通过 IL 核对，四个控制器调用使用 TEMP 替身。
- 隔离焦点报告 `output/verification/release-0.3.3-focus-r9/focus-result.json` 覆盖文字和表格各 11 组。浏览器焦点切换、合成粘贴和输入法组合事件、普通回车预览及加载失败重试均通过。真实 WPS 的普通回车结果见下文，系统剪贴板与输入法组合仍待复测。
- 使用包内 Node 和全新隔离 Chrome 上下文执行 11 项浏览器文件工具检查。OCR、PDF 提取和编辑、DOCX 预览及取消、模板恢复、标书核查、XLSX 合并和导出以及局部重试通过，13 份下载经独立工具读回。合并样本保留长编号和公式文本，尚未验证可计算公式。证据为 `output/verification/release-0.3.3-files-r9/browser-result.json` 和 `readback.json`。物理断网冷启动仍待执行。

### r9 本机挂载与原生预检

本机 WPS 12.1.0.30321 的注册类型库中，文字缺少应用级 `Hwnd` 读取属性，表格声明了该属性。包内服务用空的隔离任务目录收到无效文件时返回 400，收到有效 DOCX 的保版式导出、目录及页码请求时返回 `503 native-unavailable`。隔离目录放入 r6 回执副本后，恢复报告为待清理 1、回收 0，新请求返回 `503 cleanup-pending`。保留回执副本的服务以 28 退出，两轮服务都释放了 18765。详情见 `output/verification/release-0.3.3-wps-r9/session-summary.json`。

同一 ZIP 在 Documents 的中文空格路径中解压，249 个文件均与静态报告相符。真实启动器挂载后，包内 Node 监听 18765，实际 `publish.xml` 保有两条 R18 节点，并新增文字、表格便携节点。打开合成文字和表格副本后的快照中，三个样本和 r6 三份任务文件的哈希与基线一致。`ownership.json` 的句柄指向 MSIX 重定向视图，实际归属记录仍待核对。12 月 26 日当轮辅助功能树未提供便携按钮和命令框，未执行命令输入。快照位于 `output/verification/release-0.3.3-wps-r9-live/`。

### 2026-12-29 同包复测（UTC）

Windows 11 专业版、WPS 12.1.0.30321。使用 Documents 中文空格路径的 r9 解压副本，复核 724 个构建输入、231 个 dist 文件和 249 个解压文件。重跑工程检查、便携测试和校验器回归均通过。以下证据均相对 `output/verification/release-0.3.3-wps-r9-live/`。

- 文字和表格分别用短标记 9 和 7 确认命令框接收输入，随后替换为中文命令。普通回车进入预览。文字第三段选到末尾句号之前，取消后原文保留，确认后半角逗号转为中文逗号，汉字间双空格移除，半角句点保留。助手恢复后保存、关闭并重开，独立读回四段正文逐字一致，第三段文本运行拆分，文件哈希改变。见 `writer-*.jpg`、`writer-readback-20261229.json`。
- 表格“合成验收”D2:D3 显示 25 和 30，侧栏给出合计 55、共 2 个数字。再次预览后选中 B2 再查看结果，助手提示范围变化并要求重新预览。关闭后独立核对原始哈希、两条乘法公式和文本编号 `00123456789012345678`。见 `sheet-*.jpg`、`sheet-readback-20261229.json`。
- 在启动器管理的服务上，文字及表格转 PDF、目录和页码各一次原生请求返回 `503 cleanup-pending`。手动切换内置预览后独立读回四份输出，核对正文、金额、长编号、两个目录书签及 PAGEREF、起始页码 7 和 PAGE 域。见 `browser-zdtfxq/browser-result.json`、`browser-zdtfxq/independent-readback.json`。本机文字类型库仅在窗口上提供句柄，打开文档前无法用应用句柄确认独立实例。
- 关闭启动器窗口后提示保留待清理记录，选择保留并退出。包内 Node 和 Launcher 退出，18765 释放，实际 `publish.xml` 恢复原哈希，仅余两条 R18。r6 的三份文件与基线逐一相符，旧任务仍待清理。见 `before-stop-20261229.json`、`closing-20261229.json`、`after-close-20261229.json`。12 月 26 日按钮停机证据见 `after-button-stop.json`。物理 ownership、在途 COM 释放和成功回收仍待核实。

## r8 历史候选与核验

r8 继承了 WPS 原生操作的注册和类型库预检。缺少可核对的 `Application.Hwnd` 无参读取属性或注册信息无法确认时，返回 `503 native-unavailable`（工作进程退出码 29），不激活 WPS。带有 `cleanup-pending` 的 503／504 会保留清理提示，允许使用者改用内置工具重新预览。切换不会自动重试 WPS 或清除旧记录，内置转换可能重排版式。

- 冻结提交 `cba5ba66b75582a3b9da222c62815aa2f792eb8c`，分支 `v0.3.3`。本轮构建输入在封包前冻结，产物报告位于 `output/verification/release-0.3.3-r8/`。
- 产物 `output/portable/OfficeHelper-0.3.3-win-x64.zip` 及同名 `.sha256` 已核对。ZIP 为 43,931,962 字节，SHA-256 `98431b1e5ee67c0f0f26327479ebc6c6816695f2ac2795970cb3912725e57ec4`，包内 249 个文件，构建元数据为 Node `v24.18.0`。
- 工程检查通过。Node `v24.18.0`、npm `11.16.0`、103 个测试文件／3,204 项单测、生产构建、56 项便携测试、启动器 18 个生命周期场景／41 条断言、控制器 16 个隔离场景／95 条断言、校验器 3 项和 `git diff --check` 均通过。单测仍有 PDF.js 标准字体告警，最大 JS chunk 仍为 XLSX 491.69 kB。
- `output/verification/release-0.3.3-r8/portable-0.3.3-artifact.json` 核对 ZIP、校验文件、包目录、许可证、运行时、历史产物和中文空格路径。`output/verification/release-0.3.3-runtime-r8/portable-0.3.3-runtime.json` 通过包内 Node、WinPS 启动器标签／控制器替身和 25 项本地 HTTP 检查。该运行时检查没有启动真实 WPS，也没有执行真实 COM 转换。
- 隔离焦点探针报告 `output/verification/release-0.3.3-focus-r8/focus-result.json` 覆盖文字／表格各 11 组，共 22 组。合成事件验证了失焦锁定、迟到粘贴、回车与 IME 确认拦截、重新点击恢复和懒加载失败重试不抢焦点。它不能代替真实 WPS 键盘路由、系统剪贴板或输入法验收。

### r8 本机启动器与旧记录复核

r8 候选包在本机完成两轮启动器挂载、停止和再次挂载复核。服务端口 18765 在停止后释放，原有 R18 插件节点、用户 WPS 会话和既有待清理任务均保留，第二轮只新增本轮文字和表格节点。退出时选择“保留记录并退出”，未把未确认归属的 WPS 进程当作助手资源结束。证据位于 `output/verification/release-0.3.3-wps-r8-live/`，包括 `mounted.json`、`remounted.json`、`after-button-stop.json` 和 `after-retained-exit.json`。

本机真实 WPS 仍有历史待清理记录。r8 复核确认任务、输入副本、ownership 和 `publish.xml` 的哈希未被改写，不能据此声称成功原生导出、完整 COM Close／Quit 或所有资源已回收。

## r4 历史源码基线与变更

仍未完成 R33-FOCUS 的完整输入矩阵、R33-CLEAN-PC 的干净普通版 WPS、R33-OFFLINE 的清缓存物理断网冷启动。

- 上个版本收尾基线：`8bd84fb4fca0e832468dcc6e6a9a7dbe4fecdc04`（v0.3.2）。
- 历史 r4 候选的源码、资源及校验器冻结提交：`2273ab3d86a78a8177b0f44ff9240978d86c51f0`。冻结时源码／构建输入已提交且干净；后续开发与验收记录不改变构建输入。
- 原 r2 候选冻结提交为 `85eee69f20cf86ea03b56c1671d29ed8d398b058`，已保留原包和证据，不能与 r4 混用。
- 核对范围：`git log 8bd84fb4fca0e832468dcc6e6a9a7dbe4fecdc04..2273ab3d86a78a8177b0f44ff9240978d86c51f0`。文档自身提交由 Git 日志单独追踪，不将尚未生成的文档提交号写作 source commit。

| 提交                                       | 行为                                                                                                                  |
| ------------------------------------------ | --------------------------------------------------------------------------------------------------------------------- |
| `01a3e24ec0b57761839ca891037b95f925ccf10e` | 版本元数据切到 0.3.3，拆出命令输入及懒加载恢复组件，增加焦点与局部恢复回归                                            |
| `ed5f381aae357b742d8ea77879cf2534c6ed45ad` | Prepare 输出损坏／崩溃后检查归属并回滚；服务就绪后退出能更新状态；保护本轮挂载归档的时间与保留                        |
| `6a65de878bfbef5f0118ff3102257c8baef07363` | 完成 UI 合入，补明确的待清理恢复指引与回归，包内文字说明更新到 0.3.3                                                  |
| `416c6bf630283bbf8cb12ca1b17ede040615691e` | 并发停机等待完整在途处理；跟踪子 COM 引用；实例归属无法确认时保守失败；超时明确保留临时副本                           |
| `8303387a879a10bc95981016f09fed26b782cd9f` | 防止 PowerShell 自动展开 COM 集合；释放失败时保留跟踪并重试；修正分页 range 释放                                      |
| `e065d1aed8e72d3296ec0fa7056514bd630df2b2` | 快速上手 SVG／PNG 改为通用版本说明，避免新包带入旧版本号；源图与包内 PNG 同步                                         |
| `85eee69f20cf86ea03b56c1671d29ed8d398b058` | 修正发布校验器过宽的 ribbon 标识替换，保留通用 UI ID；新增 Writer／Sheet 三项回归                                     |
| `2273ab3d86a78a8177b0f44ff9240978d86c51f0` | 持久化 COM 任务与进程身份，安全恢复副本；停机传播待清理状态，确认服务与挂载已停止后允许保留记录退出；隔离测试数据目录 |

WPS 命令框默认只读，用户点击后同时取得窗口和输入框焦点才可输入；输入框失焦、窗口失焦、页面隐藏或进入任务忙碌状态后重新锁定。中文输入法组合期间的回车不提交命令。r5 在 WPS 12.1.0.30321 的文字和表格侧栏观察到真实拼音候选、空格选字及组合态回车不提交，测试字符仅进入命令框。该结果只覆盖已执行路径，完整焦点切换、粘贴、普通回车提交和懒加载失败重试仍须按 R33-FOCUS 实测，不能据此认定原生按键路由全面修复。

懒加载失败只影响对应工具，可重新导入并恢复焦点。若用户在加载期间切回 WPS、隐藏页面或转到其他输入位置，加载结束不再自动抢焦点。

停机共享整个关闭流程的 Promise。客户端已经断开但 COM 仍在处理时，所有并发停止请求都等待在途任务结束。任务副本与 receipt 改存 `%LOCALAPPDATA%\OfficeHelperWpsPortable\local-office-tasks`，记录 Node writer 与 WPS 的 PID／精确启动时间，PowerShell 原子更新激活阶段。跨进程恢复先证明原 writer 已退出，再重读最新状态；当前 writer 仅能回收自身已结束的任务。只回收可证明安全的自有目录，不按进程名结束 WPS。普通 Close／Quit／release 失败和超时都会保留副本。

服务停机与独立 `--recover-only` 返回待清理数量，存在 pending 时退出码为 28。启动器在启动、正常停止和重试时复核；待清理不显示成功。“保留记录并退出”仅在本轮服务与自有挂载均已确认停止后出现，下次启动继续核对。恢复不再使用 30 秒总 kill，每项进程身份探针有自己的 10 秒截止。

COM 激活在取得可信 WPS 身份前中断、receipt 损坏、路径异常或进程身份无法确认时，记录会继续保留。该保守边界不能等同于“所有故障无残留”；真实 COM 退出和回收时序仍须实机证明。历史没有 receipt 的系统临时副本不会被新版认领。

## r4 历史自动化验证

环境：Windows x64，Node v24.18.0，npm 11.16.0，Vite 7.3.8，esbuild 0.28.2。使用仓库锁定依赖，没有安装或升级依赖。

| 检查                                  | 本轮结果                                                                                |
| ------------------------------------- | --------------------------------------------------------------------------------------- |
| `npm run format:check`                | 通过；最终文档变更后再次执行                                                            |
| `npm run check`                       | 通过：TypeScript、103 个测试文件／3,189 项单测、生产构建                                |
| `npm run test:portable`               | 通过：51 项 Node 测试，16 个控制器隔离场景／95 条断言                                   |
| C# 启动器行为测试                     | 包含在便携测试中：18 个生命周期场景／41 条断言                                          |
| 输入／懒加载 UI 定向回归              | 16 项通过；其中新增输入策略 9 项、懒加载恢复 5 项                                       |
| `git diff --check`                    | 通过                                                                                    |
| `build:portable`／`verify-release.py` | 通过；当轮候选为 r4，237 个站点文件／255 个包文件                                       |
| `verify-release-tests.py`             | 3 项回归通过；不依赖已存在的候选包                                                      |
| 完整 `verify-release-runtime.mjs`     | r4 通过：WinPS 5.1 加载、四按钮 IL、控制器参数 TEMP stub 与包内 HTTP                    |
| 包内 Node／HTTP 检查                  | 25 项通过，正常退出并释放隔离端口 18835；该自动探针轮未执行固定 18765 的 `--files` 模式 |

本次接手后已在本轮产品实现上重跑完整工程检查，103 个测试文件／3,189 项单测通过。随后补类型声明和说明、测试环境隔离及启动器挂载确认回归；最终 TypeScript、51 项便携测试、控制器测试和封包均通过。前端 dist 未变。文档修改后另行重跑格式检查和 diff 检查。

首次完整检查的单测通过，但构建时 esbuild 删除系统临时文件遇到 `Access is denied`。独立大文本转换复现了同一错误；将本轮测试子进程的 `TEMP`／`TMP` 指到仓库内专用目录后，完整检查和便携测试均通过，没有更改系统设置或依赖。默认临时目录的根因尚未确认，不能将首次失败删去或视为代码回归已经证明。

历史日志保留在 `.local/v033-engineering-r1/` 至 `r3/`。本次日志位于 `.local/v033-handoff-r4/`：`check.log` 保留默认 TEMP 构建删除失败；`check-workspace-temp.log` 为完整成功轮次；`portable.log` 保留首次两项失败，`portable-final.log` 为 51 项与控制器完整通过。构建子进程使用 `.local/v033-handoff-r4/temp/`，不更改系统 TEMP。静态和完整运行时核验使用真正用户 TEMP。这些工程日志与冻结包报告分别保存。单测仍有 PDF.js 标准字体配置告警；最大 JS chunk 为 XLSX 491.69 kB。

首次便携测试的两项失败由 Codex MSIX 文件系统虚拟化触发：默认 LOCALAPPDATA 逻辑路径与 realpath 不同，被产品路径保护拒绝；没有真实遗留任务。将 server 测试改为独立 APPDATA／LOCALAPPDATA 后通过，保留产品的真实路径守卫。只读诊断在 `.local/v033-runtime-agent/default-task-root-readonly.json`，隔离单跑 9／9、与 recovery 并行 10／10 的日志同目录。

图片及历史产物引用审计已完成：当前 312 个被 Git 跟踪的 output/ 文件（约 5.87 MB）均列入 `docs/verification-artifacts/commit-evidence-manifest.json`，未发现可直接删除的无引用图片。保留这些历史验收证据；新增 output/ 产物继续由忽略规则排除。快速上手源图已去除固定版本文字并重新生成 PNG，核对了中文文字、六步流程及排版。

## r4 历史候选包与封包证据

| 字段           | 本轮记录                                                                                                   |
| -------------- | ---------------------------------------------------------------------------------------------------------- |
| 历史候选       | `output/verification/release-0.3.3-r4/preserved-candidate/OfficeHelper-0.3.3-win-x64.zip` 及同名 `.sha256` |
| 源码冻结       | `2273ab3d86a78a8177b0f44ff9240978d86c51f0`                                                                 |
| 构建时间       | 2026-12-23 01:05:45 +08:00（包内 `builtAt`：`2026-12-22T17:05:45.142Z`）                                   |
| ZIP 字节数     | 43,933,896                                                                                                 |
| ZIP SHA-256    | `e54ad0b32153da6a4e15773e9679ea93e071d2d8a38daf3808e0f5d50daa823c`                                         |
| r4 证据目录    | `output/verification/release-0.3.3-r4/`                                                                    |
| 封包前证据     | `baseline.json`（725 项输入、237 项 dist 文件）及 `prepackage.json`，均在封包前独立生成                    |
| 静态报告       | `portable-0.3.3-artifact.json`：目录／ZIP／校验文件、允许的 WPS 变换、许可证、运行时、旧产物保护全部通过   |
| 完整运行时报告 | `output/verification/release-0.3.3-runtime-r4/portable-0.3.3-runtime.json`；同目录保留原始日志             |

前置快照核对了 13 项旧发布目录、ZIP 或校验文件，封包后字节保持不变。本机 Node 安装缺少相邻 `LICENSE`，因此先从构建脚本使用的官方版本 URL `https://raw.githubusercontent.com/nodejs/node/v24.18.0/LICENSE` 取得许可证、记录原始哈希与获取时间，并纳入前置输入；随后验证包内许可证完全一致。此联网行为属于开发封包，运行时不读取该 URL。

r1 首次核验报 `Site mismatch: wps/sheet/ribbon.xml`：校验器把通用 `OfficeHelperTab` 等 UI ID 也改名，而构建仅替换对应组件插件名和显示标签。独立逐文件对比确认 237 项站点文件符合构建规则；修正校验器并增加回归后，重新冻结和封包为 r2。r1 的前置证据、失败日志、目录、ZIP 和校验文件保存在 `output/verification/release-0.3.3-r1/`，没有覆盖旧证据。

原 r2 候选为 43,929,008 字节，SHA-256 `c3b24f7aa01475459d413ecde2722672c5b94cc49d047c2322a0a43f95345208`。在生成 r4 前，将其目录、ZIP 和校验文件完整移入 `output/verification/release-0.3.3-r2/preserved-candidate/`，逐项复核 255 个文件与原 ZIP 哈希，记录于 `preservation.json`，没有覆盖历史证据。

旧 r2 的 WinPS 5.1／CLR 4.0 `Assembly.LoadFile` CAS 失败由仓库 Desktop 下 TEMP 的执行区域造成。将相同旧 ZIP 解压到真正用户 TEMP、核对 CRC 和全部文件哈希后，原探针无需修改即可通过。该迁移输入及来源记录保存在 `output/verification/release-0.3.3-runtime-localtemp-r3/`，明确标记为 derived-from-static，不冒充对新源码的静态核验。r4 已直接以真正用户 TEMP 完成新的静态核验与完整运行时检查。没有调整系统信任或替换反射加载方法。

完整自动运行时检查不构造真实启动器窗口，四按钮使用 IL 检查，Inspect／Prepare／Remove／OpenWps 仅调用 TEMP stub；该探针轮没有执行真实 WPS、COM 或用户挂载。此前另一次 UI 观察确认旧 r2 启动器能够打开并正常退出；r4 当时停在“打开文件 - 安全警告／未知发布者”，原始截图保留在 r4 静态证据目录的 `windows-security-prompt.png`。

2026-12-23 使用者手动处理安全提示后，r4 Launcher 能够显示。“开始使用”在状态目录 `%LOCALAPPDATA%\OfficeHelperWpsPortable` 的 `Directory.CreateDirectory` 处返回 Access denied，失败发生于写入 ownership 或改变 WPS 挂载之前。只读令牌查询观察到当轮 Launcher PID 10696 为 Low integrity，Explorer 与诊断 PowerShell 为 Medium。随后一次有界 `icacls` 只读检查发现，workspace `office-helper` 有显式可继承 Low mandatory label，`output`、`output/portable`、包目录及 `Launcher.exe` 均继承 Low 标签；这条继承链解释了当轮低完整性启动器无法写入普通 LocalAppData 状态目录。最初由谁或哪个工具设置 workspace 标签尚未查明，不能推断其他普通 Windows／WPS 电脑均会失败。没有修改 ACL、完整性标签、token 或安全设置，也没有改用其他状态目录绕过。r4 当轮的本机真实 WPS 验收因此受阻；r5 在 Documents 下由使用者重新解压的同包副本已成功启动挂载。最初诊断与后续文件标签证据分别保存在 `.local/v033-runtime-agent/launcher-low-integrity-diagnosis.md` 和 `launcher-low-integrity-file-label-check.md`，副本均归入下述 r4 实机证据目录。

本轮实机证据位于 `output/verification/release-0.3.3-wps-r4/`。`baseline/` 保留合成 DOCX／XLSX 原件、`working/` 为可丢弃副本；`inputs.json` 的 prepared-only 保留为样本创建时快照，后续执行结果另存。浏览器环境为 ChatGPT in-app browser，使用启动器“本机文件工具”打开的 `http://127.0.0.1:18765/?host=files`，不是 WPS WebView。局部结果如下：

- DOCX 清洗已完成预览、取消、再次预览和确认下载。下载文件独立解析后，仅第三段变为“验收文本，保留原句.这里有两个空格。”，其余三段符合预期。
- XLSX 已完成 A1:D4 导入、映射、批次预览、下载及页面内建回读核对。独立解析确认数值类型和长编号 `00123456789012345678` 保留；两个公式表达式按工具说明导出为文本，没有可执行公式。检测到两处公式风险时，CSV 下载被禁用。上述 DOCX／XLSX 的 baseline 和 working 文件哈希均未改变，详见 `local-files-artifact-verification.json`。
- 两页合成 PDF 已读取并导出 TXT，两页文字及顺序正确；页面按 `2,1` 排序后导出 PDF，独立解析确认两页顺序准确。产品快速上手 PNG 的本地中英文 OCR 已运行，界面显示置信度 87%，主要中文标题、Windows／10/11／x64 等字段存在；输出包含错字，不能记为逐字正确。PDF、TXT 与 OCR 输出已读回并留存于 `downloaded/`，详见 `pdf-ocr-artifact-verification.json`。
- 通过启动器“停止并清理挂载”正常停止，界面显示“已停止服务并清理挂载。”，随后正常关闭窗口。2026-12-23 02:24:37 +08:00 只读复查确认 18765 无监听、该候选启动器和 server 进程均已退出；诊断进程可见的 ownership／publish.xml 与开始快照一致，ownership.wps 为 null，两个既有 R18 节点保留，任务目录为空，WPS 进程仍保留。见 `after-live-stop.json`；其中明确记录 MSIX 路径视图的限制。

以上 r4 结果仅证明本机浏览器文件工具与无成功挂载时的正常停机路径可用，不能替代原生 WPS、COM、干净电脑或物理断网冷启动；原生 WPS 的后续局部结果单列如下。没有触碰用户正式文档。

### r5 本机真实 WPS 局部验收

2026-12-23 使用 `C:\Users\user\Documents\OfficeHelper-r4\OfficeHelper-0.3.3-win-x64` 执行。255 个文件的相对路径、大小和 SHA-256 与冻结 r4 静态报告逐项一致，未改产品源码或重新封包。启动器与 Explorer 均为 Medium integrity；同一默认状态目录已能正常使用，没有改权限或信任设置。环境为 Windows 11 专业版 x64、10.0.26200、WPS 12.1.0.30321；WPS 进程实际加载的 CEF 为 Chromium 104.0.5112.102，没有把系统 Edge WebView2 版本作为侧栏内核。WPS 发行渠道及侧栏 user agent 未独立核实。

本轮只使用 `Documents/OfficeHelper-r4/验收样本-r5/` 的合成副本；原件保留在 r4 的 `baseline/`。启动器成功启动并挂载，两类侧栏连接到正确文件。证据位于 `output/verification/release-0.3.3-wps-r5/`，入口为 `session-summary.json`；包对比、文档独立复核及原始样本快照一并保留。实际结果：

- 文字选区 `验收文本,保留原句` 完成预览、取消、再次预览、确认、保存、助手恢复、保存和重开。独立解析确认确认件仅将目标英文逗号改为中文逗号，句点、双空格、其他段落及数字保留；恢复件四段正文与原文一致。已核对的字体、字号、粗细和段落属性保持，确认件与恢复件忽略文本后的 document XML 树一致。见 `after-native-punctuation.json`、`after-native-restore.json` 和 `r5-native-artifact-review.json`。
- 初次较大选择可能包含段末回车，返回“这个格式参数暂不支持，请重新说明具体要求。”，正文未见变化；精确控制字符没有独立采集，不能断定回车是唯一原因。缩小选择后成功。整段、句点和双空格清理及其他格式操作未记为通过，通用错误提示的清晰度仍有限。
- 表格 `合成验收!$D$2:$D$3` 的两个公式结果为 25 和 30。预览后点击“查看结果”，显示“合计 55，共 2 个数字。结果仅显示在这里。”。独立读回确认文件 SHA-256 仍为 `e8b02caf3a38a50ab18d8fb40af8c65461f819bfd7398ba5145e1769145c63ad`，与原始副本逐字节一致；`B2*C2`／`B3*C3` 和文本长编号 `00123456789012345678` 保留。见 `after-native-sum.json`。
- 文字和表格侧栏均用真实按键 `n`、`i` 显示系统拼音候选窗，空格将“你”提交到命令框；再次组合 `ni` 时按回车，输入框显示“你ni”，没有提交命令。随后清空探针，两份样本正常关闭且没有保存询问，磁盘文件与恢复稿／表格基线一致。该探针未使用 Unicode 文本直输；输入法品牌、版本、其他输入法及完整切换／粘贴矩阵未验证。见 `after-native-ime-and-close.json`。
- 通过“停止并清理挂载”正常停止，UI 显示“已停止服务并清理挂载。”。18765 已释放，本轮 Node PID 11604 退出，两个便携挂载节点移除，既有 R18 两节点和 WPS PID 10776 的同一会话保持；随后正常关闭 Launcher，确认其 PID 8440 退出。上述身份均结合路径和精确启动时间核对，见 `before-normal-stop.json`、`after-normal-stop.json` 和 `after-launcher-close.json`。服务运行时直接关闭启动器的独立路径仍未验证。

WPS 保存正常化了样式 ID、run 切分及部分 OOXML 默认项／元数据；本轮没有原生重存的操作前基线，不能单独归因每项序列化差异，也不能声称完整 OOXML 或原文件逐字节恢复。未做页面渲染和分页等价验证。

观察者读取逻辑 LocalAppData 时，句柄实际落在 Codex MSIX LocalCache；Roaming 的 publish.xml 则是真实路径。因而 `after-mount.json` 中 `ownership.wps=null` 与四个插件节点并存，不能据此判原生归属损坏，空任务目录也不能证明原生任务为空。上述停机结论限于 UI、真实 publish、端口和精确进程；原生物理 ownership／任务目录一致性仍证据不足，r5 当轮未执行真实 COM 生命周期，不能记为“所有自有资源无残留”。

### r6 原生导出受阻与保留记录退出

2026-12-23 至 24 日（+08:00）继续使用同一 Documents 包。重新打开时再次出现“打开文件 - 安全警告／未知发布者”；`restart-security-gate.json` 保留当时尚未运行的历史状态。使用者回复“已运行”后，启动器 PID 22396 已显示，点击“开始使用”成功启动本轮 Node PID 20588 并挂载。没有操作安全提示或更改信任设置，也没有修改产品或重打包。证据目录为 `output/verification/release-0.3.3-wps-r6/`，入口为 `session-summary.json`。

- 25 字节合成无效文件请求 `word-pdf` 返回 400，提示“请选择有效的 DOCX 或 XLSX 文件。”；这只覆盖进入 COM 前的输入校验。
- 合成 DOCX 的真实 `word-pdf` 请求完整返回 503，响应头为 `X-Office-Helper-Error: cleanup-pending`，HTTP 耗时 2,007 ms；响应为错误文本，没有返回 PDF。该耗时不能记作 120 秒超时路径。请求前后原始 DOCX SHA-256 一致；未自动重试，也未继续表格导出、目录或页码请求。见 `native-api/` 两份 `evidence.json` 与原始响应。
- 原生 Explorer 显示任务 `task-f6d06cef10d781e8c6199e1164417c73`，通过 Explorer 复制到 `native-receipts-ui-copy/`。副本 `task.json` 的 action 为 `word-pdf`，writer 为 PID 20588／启动 ticks `639336367814364096`；`automation.json` 为 `pending`、`processId=0`、`processStartTicks=null`，输入副本与原始 DOCX 哈希一致。这说明未成功记录有效 WPS 身份，不能证明激活成功、私有实例归属或执行过 Close／Quit。复制时未核实来源句柄，重启后的逐文件复查见下文。
- 请求后出现 WPS PID 22760／18392，未取得可操作窗口，也未与任务回执建立身份对应，因此保留且未结束它们。正常停止后，Node PID 20588 退出、18765 释放、便携两节点移除，既有 R18 两节点与用户 WPS PID 10776 的原身份保留；UI 明确显示临时副本尚未确认回收。随后选择“保留记录并退出”，Launcher PID 22396 退出；两个未归属 WPS 身份仍存活。上述身份均按路径与精确启动 ticks 核对，见 `before-normal-stop.json`、`after-normal-stop.json` 和 `after-launcher-close.json`。
- 退出后重新查看 Explorer，任务仍显示 automation、输入 DOCX 和 task 三项；保留原始任务和恢复记录，没有删除或改写。见 `after-stop-native-task-ui-observation.json`。服务与挂载停止不能算作 COM 任务清理完成。r6 的 Writer 格式／完整输入切换未继续执行，其他未覆盖项保持待验。

12 月 24 日 09:16（+08:00）电脑随后重启。10:31 复查时，前述五个进程的原身份均已消失，另有 WPS PID 8984；不能把重启后的变化归功于助手。18765 无监听，真实 `publish.xml` 仅有原 R18 两项。通过 `GetFinalPathNameByHandle` 和同一句柄读流，逐一确认原生任务的三份文件仍在，哈希与 Explorer 导出副本完全相同，最后写入时间均在有效请求期间。`ownership.json` 的句柄仍指向 MSIX LocalCache，不能据其推断原生归属。见 `post-reboot-files.json`。

重新核对 Documents 候选的全部 255 个文件后，使用冻结包恢复逻辑对独立副本回放，只运行 `recover-owner`，未激活 WPS。原 writer 已退出，结果仍为待清理 1、回收 0，三份文件原样保留。r4 每次原生操作前都会先核对遗留任务，该记录会继续阻挡下一次转换。详见 `post-reboot-recovery-verification.json`。`final-integrity-verification.json` 和 `evidence-manifest.json` 记录交叉核验及 23 份证据的大小和哈希。

本机 32 位注册视图中，`KWPS.Application` 和 `KET.Application` 分别关联 `wpsapi.dll` 和 `etapi.dll`；只读加载的库 ID 与注册值相符。文字的 `_Application` 未声明 `Hwnd`，只有 `Window.Hwnd`（39）；表格声明了 `_Application.Hwnd`（1950）。r4 在打开文件前统一依赖 `Application.Hwnd` 识别进程，这一差异符合现场未能记录身份的现象。但库内 Application 类 ID 与两个注册类 ID 分别不同，静态声明也不能证明运行时动态接口的行为。见 `wps-registered-types.json`。仍需独立实机验证具体失败阶段、成功导出及安全回收；不得凭进程名或出现时间认领 WPS。

## 本地交付结论

| 项目            | 2026-12-30（UTC）技术复核                                                                                                 |
| --------------- | ------------------------------------------------------------------------------------------------------------------------- |
| R33-FOCUS       | 按显式重新聚焦策略通过。r14 完整矩阵与 r15 代表操作分别留证。                                                             |
| R33-CLEAN-PC    | 干净 Windows Sandbox、普通版 WPS 12.1.0.30321、挂载恢复、文档重开、原生输出和停机清理通过。第三方节点仅测禁用的合成节点。 |
| R33-OFFLINE     | 本机全新 Edge 配置冷启动通过。备用 PDF 资源仅核对打包和寻址，范围不含全系统流量或个人缓存。                               |
| R33-CLEAN       | 实测正常和在途停止、故障阻断、实例退出后的安全回收与恢复。隐藏实例有外部协助，特定异常采用隔离验证。                      |
| R33-ENGINEERING | 工程回归、冻结、ZIP 和校验文件、站点、许可、运行时与发布材料核对通过。                                                    |

具体证据见[实机验收表](v0.3.3-acceptance.md)和[本地交付清单](release-checklist-v0.3.3.md)。本轮未上传、推送、创建 Git 标签或对外发布。
