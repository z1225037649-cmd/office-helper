# v0.3.3 发布执行清单

**本地验收完成，可本地交付。尚未对外发布。** 本文件是[通用发布检查清单](release-checklist.md)的 v0.3.3 执行记录。2026-12-30（UTC）由 Codex 在 r15 上进行技术复核。实测结果、历史失败与未覆盖范围见[实机验收表](v0.3.3-acceptance.md)。

交付给 Windows x64 用户的文件为 [OfficeHelper-0.3.3-win-x64.zip](../output/portable/OfficeHelper-0.3.3-win-x64.zip) 和[同名校验文件](../output/portable/OfficeHelper-0.3.3-win-x64.zip.sha256)。验收记录留在本地，未装入用户包。

## 冻结候选身份

| 字段                 | 本轮记录                                                                                           |
| -------------------- | -------------------------------------------------------------------------------------------------- |
| 版本／分支           | `0.3.3`／`v0.3.3`                                                                                  |
| 上版 source commit   | `8bd84fb4fca0e832468dcc6e6a9a7dbe4fecdc04`                                                         |
| 本轮 source commit   | `818d6f3821f8eeb4ef343e9fb3885047baa7c473`；`fix(portable): recognize WPS mount XML normalization` |
| documentation commit | 仅更新本轮说明与验收表，实际提交号另记于 `final-review/delivery.json`。构建仍绑定上行源码          |
| ZIP                  | `output/portable/OfficeHelper-0.3.3-win-x64.zip`                                                   |
| 字节数／SHA-256      | 43,935,980／`53d0754b771cc03ba2429c5ef9ccf3e4ebdc72bd7ddf58c8af5a4b51883b8fd3`                     |
| build-info           | `2026-12-30T04:01:48.582Z`；Node `v24.18.0`；win32-x64                                             |
| 冻结／产物数量       | 726 个构建输入、232 个站点文件、250 个包文件、13 项历史发布产物                                    |
| 元数据               | package 与 lock 为 `0.3.3`；保留 `private: true`；Launcher 为版本中性标题，以冻结文件哈希绑定      |
| 交付／发布           | 2026-12-30 UTC 完成本地封包、技术验收和材料整理。未外发                                            |

## 工程、封包与运行时

- [x] 核对冻结 source、实际 726 个构建输入、232 个站点文件及 250 个包文件；旧 r14 全包按原身份完整归档，不重写旧冻结证据。
- [x] 封包前的类型、测试及生产构建日志在 `.local/v033-handoff-r15/`。最大 JS 分块为 XLSX 491.69 kB。最终复跑[格式检查](../output/verification/release-0.3.3-completion-r15-20261230/final-review/format-check.log)、[类型检查](../output/verification/release-0.3.3-completion-r15-20261230/final-review/typecheck.log)、[103 文件／3,226 项单测](../output/verification/release-0.3.3-completion-r15-20261230/final-review/unit.log)和[便携回归](../output/verification/release-0.3.3-completion-r15-20261230/final-review/test-portable.log)，均通过。便携回归覆盖 66 项 Node 测试、51 个 WinPS 场景及 345 条断言。
- [x] 最终核对使用 Node v24.18.0、npm 11.16.0、Python 3.12.14 和 Windows PowerShell 5.1。单测与便携测试仅在测试子进程中使用 `.local/v033-handoff-r15/` 下各自的临时目录。原生输出复算使用独立目录的 pypdfium2 5.13.0，项目依赖及包内文件未改。
- [x] 封包前 baseline／prepackage 保持原件，来源为 `output/verification/release-0.3.3-r15/`；不以验收后盘点重写封包前证据。
- [x] `release-0.3.3-r15/portable-0.3.3-artifact.json` 核对 ZIP、校验文件、目录、许可证、冻结输入与 13 项历史产物，250 个文件／232 个站点文件一致。
- [x] `release-0.3.3-runtime-r15-fixed/portable-0.3.3-runtime.json` 使用包内 Node，在中文空格路径、排除系统 Node／npm 条件下，实际 18765 两模式共 50 项 HTTP 检查通过，退出码 0、端口释放、包文件不变。该报告使用 TEMP 控制器替身，未构造真实窗口、执行正式控制器或启动 WPS；原生接口仅验证 405／403／400，不证明成功 COM 转换。真实窗口与生命周期另见下节。
- [x] `package-equivalence.json` 的 40 项独立检查通过：r14／r15 实际 ZIP、目录、冻结输入及站点逐项核对，247／250 个包文件字节相同，仅 Launcher、控制器及 build-info 变化；232 个站点文件全同。Launcher 二进制变化已由实际生命周期复测覆盖，未将源码相同写成二进制或语义等价。
- [x] 再用原始 baseline、prepackage 和校验器运行 [3 项校验器回归](../output/verification/release-0.3.3-completion-r15-20261230/final-review/verifier-tests.log)与[最终静态核验](../output/verification/release-0.3.3-completion-r15-20261230/final-review/portable-0.3.3-artifact.json)。原报告及冻结文件保留。

以上 `release-*` 报告路径相对 `output/verification/`。r15 baseline SHA-256 为 `cf89cfc02c20fdf3058f434d05c68415eddea04732e65f9a5714070f0af2578a`，prepackage 为 `6ba21cf315458c6accc881cec804d882eba7ec3ed7b4bbce56ed02cebdcd3812`，artifact 为 `3c0f17fc6f9e62a273c6ccef314950d828b991235e4af5d8713872b6cbe3258e`。本轮等价审计、生命周期复审及 Writer 回读 JSON 的 SHA-256 分别为 `4997ecd549e5dc2c4dd9520774924e8ef91422c3c767cabd91e7ce5d15cb4244`、`819829eef4e76f8ac5dfac3ef916cea9a9ce9705ec7c0a5240e88c1ab780b0bb`、`98c71c170ba0079d05bffb4cce6ff81781d1544f8a2d88c4ac2ece9bb64e81d9`。

## 同一候选实机与离线验收

当前新增报告相对 `output/verification/release-0.3.3-completion-r15-20261230/`；明确标注 r14 的历史报告相对 `output/verification/release-0.3.3-completion-20261230/`。历史失败、前置环境修复及暂停点保留在[开发记录](release-v0.3.3.md)，不能用后续通过改写当时结果。

- [x] **r15 正式恢复与实际 Launcher：** 来宾候选 250 个文件与冻结 artifact 全符；正式未修改控制器成功移除真实 r14 属性重排的遗留挂载，未手工编辑 XML 或终止进程。资源管理器双击新 Launcher 后正确启动、挂载，包内 Node 的父进程、路径、站点参数和 18765 监听与候选绑定。
- [x] **r15 代表操作／宿主重开：** Writer 混合粗体保护、第三段加粗确认保存及关闭重开通过；`representative-writer-readback.json` 的 15 项检查确认四段原文保持、仅目标 20 个 Unicode 文本字符有效粗体变化、其他 9 份样本字节不变。无本轮仅保存对照，不承诺所有 OOXML／格式相同或重开后磁盘哈希相同。Sheet 经正常关闭后由新宿主重开并连接正确工作簿，单个 D3 的公式 `=B3*C3`／值 30 可见保留，没有把它写成两格合计验证。
- [x] **r15 受影响生命周期：** `lifecycle-review.json` 的 23 项检查、11 份状态和全部 26 张原截图复核通过，正常 Stop、再 Start、正常 X 最终状态一致。恢复、Stop 及 X 后自有挂载不存在，`ownership.wps=null`、运行时记录为 null，自有 Node 退出、端口释放，任务根目录直接及递归文件／目录枚举均空且无错；ownership 文件和任务根目录本身保留。恢复时既有 9 个 WPS／ET 身份均保留，其后 CEF 6776 自然退出，其余 8 个及最终 Sheet 身份保留；禁用合成节点在全 11 份状态中保持解码值。这 11 份快照中的新挂载顺序未变。D 阶段观测到两条新挂载的属性重排，实际 Stop 已正确移除。
- [x] **r15 离线准备 smoke：** `offline-preparation/preparation-summary.md`／`.json` 确认实际 Documents 候选 250 个文件及 232 个站点文件全符；13／13 功能、14／14 独立读回、6 个 worker、6 个懒加载模块、38／38 资源响应哈希匹配和外网请求 0，6 页 PDF 已目视。包及构建输入未变，自有 Edge／服务退出、18866 释放。该 smoke 未操作真实 Launcher／WPS、18765 或物理网络；报告时物理计划未武装、未执行，此项只作预检。后续物理断网结果单独列于下方。

下列历史子项均绑定 r14 原件。按 40 项等价审计和受影响复测规则，仅沿用未变组件的对应结论。

- [x] **真实环境／启动子项：** 独立干净 Windows Sandbox 安装普通版 WPS 12.1.0.30321；安装前无 Microsoft Office、WPS、开发用 Node／npm、历史助手挂载或预热缓存。同哈希 ZIP 从中文空格路径经资源管理器双击 Launcher 启动并挂载。
- [x] **真实输入及代表修改子项：** Writer／Sheet 实际短标记、IME、系统粘贴、回车、正文或单元格／侧栏切换；Writer 清理／加粗取消确认恢复、Sheet 合计／金额转换恢复、保存重开语义复核通过。`live-readback/writer-cycle-summary.json` 11 项、`sheet-cycle-summary.json` 14 项通过；其他 9 份样本始终字节不变。原生保存造成的 OOXML 存储变化使用对照基线解释。
- [x] **真实目标及局部重试子项：** Sheet 工作表／工作簿切换后旧预览拦截；r14 本机懒加载失败重试后返回主命令框并安全输入、未聚焦提示及重新锁定已观察。证据边界见 `focus-final-review/review.zh-CN.md`，不外推所有面板字段及竞态。
- [x] **真实文件／原生输出子项：** 客体 OCR、PDF、DOCX／XLSX 代表任务与独立读回通过；`guest-native/readback.json` 33 项覆盖四类真实 HTTP 200 原生输出，`pages-render-readback.json` 9 项及视觉复核确认起始页 3 的实际页脚。
- [x] **真实生命周期子项：** `lifecycle-readback/report-01-06.json` 8 项顶层检查通过；120 页任务计正常停止，1000 页任务确为在途停止，1120 页逐页标记读回。停止、两次重启和正常关窗后自有自动化／Node、端口、任务文件、ownership 和便携节点一致；预存 11 个 WPS／et 身份、未保存合成 A1=8 及禁用合成 XML 节点保留。后续另存 XLSX 独立确认 A1 数值 8。
- [x] **A 列明矩阵：** `focus-final-review/writer-document-switch-review.json` 的 6 项检查补齐 Writer 跨不同文档旧预览拒绝、显式重新点击聚焦后输入留在侧栏；10 份保存样本哈希／长度不变。结合上述已完成双宿主路径，A 列明矩阵通过；未保存空白文档可见状态以截图为据，不外推自动焦点或全部输入法／迟到竞态。
- [x] **C8 列明实机场景：** `focus-final-review/local-error-continuity-review.json` 7 项通过；局部 FileTools 错误驻留期间原生合计完成 55／2，回看错误仍在，正常 Start 后仅局部 Retry 恢复控件，显式重点击后 9 仅在命令框。操作记录与前后截图绑定，不是同屏错误与结果；未在该重试步另选文件处理、全工作簿读回或证明自动焦点。同时引用 `local-error-continuity-source-binding.json`（6 项通过）及只读观察源快照 `local-error-continuity-observations-snapshot.jsonl`，不依赖后续追加的实时日志仍保持旧哈希。

## r15 受影响复测与最终结果

- [x] **A 输入与目标保护。** 沿用上列完整 r14 焦点矩阵，r15 复测两类侧栏连接及重开、文字输入和保存。使用明确点击命令框重新聚焦的策略，未覆盖所有输入法。
- [x] **B 干净普通版 WPS。** r14 正常停止失败原件保留在 `output/r14-Sandbox/Results/completion-20261230/lifecycle/11-stop-mount-inconsistency/state.json`。r15 完成旧挂载恢复及新挂载清理。复测四类原生输出、页码回导、故障重试和 1000 页在途停止。7 次 HTTP 200，两份千页 PDF 均逐页对应。见[原生读回](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/native-readback.md)。
- [x] **C 物理断网 7/7。** 会话 `20261230T130021267Z` 的两份完成文件均在复网前生成。全新 Edge 配置下 13 项功能、14 项下载读回、6 个模块、6 个工作线程、38 个本机响应的哈希与 6 页 PDF 目视均通过。44 项时序、23 项功能复核、9 项延时检查及 20 项交叉检查通过。见[实机结论及 91 份原件索引](../output/verification/release-0.3.3-completion-r15-20261230/offline-preparation/physical-success-review/acceptance.md)。
- [x] **D 真实故障及恢复。** 中断精确归属的任务进程后保留 4 个文件，新请求返回 503。首次 Stop 提示待清理。测试人员协助隐藏私有 WPS 正常退出，第二次 Stop 由启动器回收任务，原生功能恢复。末态保留 9 个既有 Office 身份和合成节点。见[恢复复核](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/recovery.md)。
- [x] **D 工程边界。** C1 默认 120 秒超时隔离实测返回 504，随后 503，模拟占用退出后成功回收。C2／C3 通过 41 个隔离用例和 9 项真实 Windows COM 对象检查。C4–C7 确定性回归与 C8 实机场景见[验收 D 节](v0.3.3-acceptance.md#d-工程与故障路径回归)。未让真实 WPS 卡死或强制触发 RCW、Close、Quit、Visible 或 Count 失败。归属不明的记录可能持续阻断原生处理，不能保证隐藏实例自动退出。

| r15 本地复核记录                                                                                                                     | SHA-256                                                            |
| ------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------ |
| [断网结论](../output/verification/release-0.3.3-completion-r15-20261230/offline-preparation/physical-success-review/acceptance.json) | `c93e4ea0e93f579e9188bb8223f60aa20ec7f8adb46130ba7e960f8071c6ad8d` |
| [故障恢复](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/recovery.json)                                  | `d645f801be7af3671319308e5db1aeb54119e8d8d862f01c80dbaeeb82faade0` |
| [原生输出](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/native-readback.json)                           | `268594bd88dcc1d0685cd542ef467f7517b9b5aa98285c01a362175f8b48ab81` |
| [隔离 COM 故障](../output/verification/release-0.3.3-completion-r15-20261230/fault-resume/isolated-com/review.json)                  | `6ab9d6e52ff6e6e3d659adcd1d98b1d51edbd0403a9e2add2a53124035030921` |

## 本地交付核对

- [x] 核对[完整 33 个提交](../output/verification/release-0.3.3-completion-r15-20261230/final-review/source-range.txt)和冻结源码，区分封包来源与后续说明提交。没有修改构建输入或再次封包。
- [x] 对照 [README](../README.md)、[便携版说明](portable.md)、包内 `使用说明.txt`、[快速上手 SVG](office-helper-quick-start.svg) 和 [PNG](office-helper-quick-start.png)。六步操作、兼容性和恢复说明已核对。包内快速上手 PNG 与源码图 SHA-256 均为 `54153ef967a26171ff2fb22241a9da83d9e628a2e94f596ab4bb10eaf91d0f91`。
- [x] 核查[历史证据清单](verification-artifacts/commit-evidence-manifest.json)。312 个 Git 跟踪的 output 路径均有记录，310 个仍是原始字节。其余两份的历史摘要匹配 `f7188e1`，内容在 `fe582bc` 已更新，v0.3.2 至本次冻结期间没有变化。历史原件和勘误保留，新增取证文件仅留本机。
- [x] 核对[发布说明](release-v0.3.3.md)、[实机验收表](v0.3.3-acceptance.md)、交付路径与摘要。技术复核仅覆盖上述范围，未代用户签署外发授权。

## 对外发布

- [ ] 外部上传、推送、打标签和发布均未执行，不属于本次本地交付。后续如修改产品代码或打包资源，须重新冻结、封包并复测受影响用例。
