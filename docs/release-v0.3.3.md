# 0.3.3 开发与验收记录

状态：**开发中／未发布／r7 工程核验通过／实机未签收**。正式开发分支为 `v0.3.3`。当前候选 r7 已在本机验证文字原生操作的预检降级和 r6 旧任务的保留路径。r4 的侧栏实测与原生导出受阻记录仅作历史证据。原任务仍待清理，完整 A／B／C／D 仍未签收。

范围为 WPS 文字／表格侧栏和 Windows 本机离线文件工具，不加入大模型、语音、Microsoft Office 宿主扩展、商店发布或自动更新。

## r7 当前候选与核验

r7 在文件校验通过后、写入 `activating` 之前，按操作分别读取 `KWPS.Application` 或 `KET.Application` 的本机注册和同目录类型库（`LoadTypeLibEx`，`REGKIND_NONE`）。缺少可核对的 `Application.Hwnd` 无参读取属性或注册信息无法确认时，返回 `503 native-unavailable`（工作进程退出码 29），不激活 WPS。此时副本仍为 `prepared`，按原有归属规则回收。此策略也会拒绝仅在运行时动态提供句柄的版本。

预检通过仍须核对窗口对应进程、注册程序路径、启动时间、激活前进程快照、可见性及文档数。若激活或身份探测失败且记录待清理，额外记录固定的失败阶段和 HRESULT，不记录原始异常文本。旧记录继续按原规则处理。对带 `cleanup-pending` 的 503／504，PDF、目录、页码界面保留清理提示，允许使用者主动改用内置工具重新预览。切换不会自动重试 WPS 或清除旧记录。内置转换可能重排版式。

- 冻结提交 `38bf93ac6f6d6f923967075224354529eaf1c546`，分支 `v0.3.3`，构建输入提交后工作区干净。范围 `8bd84fb4fca0e832468dcc6e6a9a7dbe4fecdc04..38bf93ac6f6d6f923967075224354529eaf1c546`；r4 至 r7 之间的验收文档提交为 `1e9ad5d`、`677cf1d`、`0487253`、`d200470`、`a682da4`。
- 产物 `output/portable/OfficeHelper-0.3.3-win-x64.zip` 及同名 `.sha256`，43,936,027 字节，SHA-256 `e491e291c5f5bc11518eb97a923f77e3bf28aff9d05678f48f9d8cfb21266d79`；包内构建时间 `2026-12-24T03:23:21.189Z`（北京时间 11:23:21）。
- 工程检查：Node v24.18.0、npm 11.16.0、Python 3.12.14。格式、TypeScript、103 个文件／3,193 项单测、生产构建、55 项便携 Node 测试、启动器 18 场景／41 断言、控制器 16 场景／95 断言、校验器 3 项、`git diff --check` 均通过。单测仍有 PDF.js 标准字体告警，最大 JS chunk 为 XLSX 491.69 kB。检查与构建子进程使用 `.local/v033-handoff-r7/temp/`，日志位于其上级目录。
- `output/verification/release-0.3.3-r7/` 的 `baseline.json`、`prepackage.json` 于封包前生成，冻结 726 项输入、237 个站点文件和 13 项历史交付物。`portable-0.3.3-artifact.json` 核对 255 个文件、ZIP、校验文件、许可证、运行时、历史产物及中文空格路径解压结果。r4 原目录、ZIP 和校验文件完整归档在 `output/verification/release-0.3.3-r4/preserved-candidate/`，逐项对照旧报告并在移动后复核，见 `preservation.json`。
- `output/verification/release-0.3.3-runtime-r7/portable-0.3.3-runtime.json` 通过。静态解压和运行时使用用户 TEMP，执行 WinPS 5.1 启动器加载、四按钮 IL、TEMP 控制器替身、包内 Node 与 25 项 HTTP 检查，隔离端口 18837 已释放。

### r7 本机预检与旧记录隔离回放

另用静态核验解压出的包内 Node、`--files`、18765、独立 APPDATA／LOCALAPPDATA 和 r6 合成样本，读取本机 WPS 12.1.0.30321 真实注册信息。文字预检未通过，表格声明了所需属性；没有据此判定表格可成功导出。实际执行结果见 `output/verification/release-0.3.3-wps-r7/session-summary.json` 及同目录响应和清单。

- 无遗留任务时：无效输入返回 400；有效 DOCX 的 `word-pdf`、`contents`、`pages` 均返回 `503 native-unavailable`，提示未启动自动处理。每次检查后任务目录为空，服务停止返回 0，18765 已释放。此为预检降级通过，未生成原生输出。
- 将 r6 三份原始证据的逐字节副本放入隔离目录后，`--recover-only` 返回 28、待清理 1、回收 0。有效 DOCX 请求返回 `503 cleanup-pending`；服务停止返回 28，18765 再次释放，副本三项哈希均保持。未移除或改写用户目录中的原任务。
- 再核对包内全部 255 项、合成输入及原有 `publish.xml` 哈希一致。开始和结束时 WPS 的 PID 与启动时间一致。这组测试使用隔离的任务目录，不覆盖新版真实挂载、WPS 侧栏、成功 COM 导出或实际 Close／Quit。

## r4 历史源码基线与变更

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

## 继续推进的门槛

- R33-FOCUS：r5 使用 r4 包完成文字小选区逗号闭环、表格只读合计及两类侧栏的真实拼音局部探针；完整焦点／文件／工作表切换、粘贴、普通回车提交、整段空格清理、格式操作与懒加载失败重试仍待实机验证。
- R33-CLEAN-PC：另一台仅普通版 WPS 的干净 Windows 电脑全流程仍未执行。
- R33-OFFLINE：清缓存、首次启动前物理断网的 OCR 和全部懒加载面板仍未执行。
- R33-CLEAN：持久恢复、writer 存活／退出、PID 复用、状态竞态、异常路径、junction 与未知激活保留均有隔离自动化覆盖。r5、r6 均使用 r4 包；r5 验证正常停机，r6 真实请求返回待清理，随后停止服务、移除挂载并保留记录退出。r7 隔离回放仍保留这项旧任务的副本。原生 ownership 与任务目录的一致性、HWND／PID 归属探测、真实子 COM 释放和退出时序仍待实机验证。
- R33-ENGINEERING：通用快速上手图、版本断言、格式和引用审计已收口，r7 封包、静态和完整运行时核验通过。r5、r6 在 Documents 正常挂载的是 r4 副本。r7 尚未通过真实 Launcher 启动挂载或验证 WPS 侧栏。若系统提示安全警告，仍由使用者手动处理。旧 workspace 的 Low mandatory label 继承链已留证，最初的标签设置者仍未确认。

后续使用同一 r7 候选包重新确认受影响的功能，并补齐[实机验收表](v0.3.3-acceptance.md)中 A 的剩余路径，以及独立干净环境、物理断网冷启动和真实 COM 退出／恢复证据。当前本机有历史 R18，不能替代干净电脑条件；普通拼音探针也不能替代完整输入矩阵。任何产品代码／封包资源修复都须重新冻结候选并核验。
