# 便携版发布检查清单

适用于 WPS 专用、本机离线的 Windows 便携包。每次复制本清单到本轮记录并逐项填写；发布范围见[版本路线图](version-roadmap.md)，v0.3.3 使用[实机验收表](v0.3.3-acceptance.md)。完成封包不代表完成实机验收。

## 1. 冻结源码与发布范围

- [ ] 结束并行代码写入，记录上个发布的源码提交和本轮完整 source commit；源码／构建输入没有未提交变更。不要为取得干净状态覆盖他人的工作。
- [ ] package.json、锁文件、启动器版本、说明和构建元数据一致；通用图片不写死版本，包测试从版本元数据取值，避免新增写死的版本断言。
- [ ] 快速上手源图使用 docs/office-helper-quick-start.png，核对包内“快速上手.png”、README 和文档链接；SVG 源图与 PNG 内容同步。
- [ ] 图片与 output/ 产物先做引用审计。参考 docs/verification-artifacts/commit-evidence-manifest.json，保留或迁移仍被引用的历史证据；不整目录删除历史记录。
- [ ] 为本轮选定新的证据目录和候选身份；已有候选目录、ZIP、校验文件和报告不覆盖。需重做时先保留失败证据，再明确处置同名候选。

## 2. 自动检查全部通过

在仓库根目录运行，记录 Node／npm／Python 版本、起止时间和日志。PowerShell 中每个原生命令都检查退出码，前一项失败就停止，不继续封包。

```powershell
npm run format:check
if ($LASTEXITCODE -ne 0) { throw 'format:check failed' }
npm run check
if ($LASTEXITCODE -ne 0) { throw 'check failed' }
npm run test:portable
if ($LASTEXITCODE -ne 0) { throw 'test:portable failed' }
git diff --check
if ($LASTEXITCODE -ne 0) { throw 'git diff --check failed' }
```

- [ ] 检查均通过，任何修复均重新纳入冻结源码，按受影响范围重跑检查。
- [ ] 记录实际测试数量与构建警告，不沿用上次发布的数字。

本机曾在 esbuild 删除系统临时文件时遇到 `Access is denied`，详见 [0.3.3 开发记录](release-v0.3.3.md)。可在当前 PowerShell 子进程将 `TEMP`／`TMP` 指向本轮独立的仓库内临时目录后重跑检查，并保留失败与成功日志；记录所用目录和环境，不能将重跑结果当作默认环境也通过。不要因此调整系统权限、关闭安全软件或修改共享依赖。

## 3. 封包前冻结独立基线

verify-release.py 校验的是**已经存在的包**，不会生成前置证据。当前仓库尚无通用的一键基线生成器；按[校验器定义](../tests/portable/verify-release.py)准备以下文件，缺少时不能把后置盘点写成“封包前已冻结”。

- [ ] 在上一步构建后的 dist 与构建输入稳定时，先生成 baseline.json 和 prepackage.json，再开始封包。记录生成时间和对应源码提交。
- [ ] baseline.json 含下表字段，路径使用相对路径，哈希为实际文件的 SHA-256。

| baseline.json 字段    | 必需内容                                                                                                                                |
| --------------------- | --------------------------------------------------------------------------------------------------------------------------------------- |
| schema / kind         | 1 / portable-candidate-file-baseline                                                                                                    |
| version / packageName | 本轮版本 / OfficeHelper-版本-win-x64                                                                                                    |
| dist                  | dist 内相对路径到文件哈希的完整映射                                                                                                     |
| inputs                | 冻结的源码、构建脚本及输入文件映射，必须包括 docs/office-helper-quick-start.png                                                         |
| buildRuntime          | 将封入 runtime/node.exe 的 node 版本与 sha256                                                                                           |
| licenseInputs         | 六个包内许可证的哈希：Node、react、react-dom、scheduler、lucide-react 的 LICENSE.txt，以及 THIRD-PARTY.txt；键与包内 licenses/ 路径一致 |
| preservedReleases     | 旧版本目录完整清单和文件哈希，以及独立旧 ZIP／校验文件的大小与哈希，按校验器结构记录                                                    |

- [ ] prepackage.json 含 schema: 1、相同 version、相同 dist 与 preservedReleases，以及 distManifestSha256（baseline.json **原始字节**的哈希）。
- [ ] 两份证据及旧产物快照均在封包前取得；不能从新包反推前置基线，也不能封包后修改旧基线以消除差异。

## 4. 构建便携包并核验

```powershell
npm run build:portable
if ($LASTEXITCODE -ne 0) { throw 'build:portable failed' }
```

- [ ] build:portable 会重新构建 dist；若与冻结基线不一致，先调查差异，重新建立候选及前置证据，不修改旧证据掩盖变化。
- [ ] 确认实际输出目录、ZIP 与 .sha256 齐全，版本正确，无覆盖旧发布。
- [ ] 使用 Python 3.12 或更高版本，不能传 -O。下例证据目录必须已存在且包含本轮两份输入文件；portable-版本-artifact.json 报告必须尚不存在。r1 已使用时改用新的轮次路径。

```powershell
python tests/portable/verify-release-tests.py
if ($LASTEXITCODE -ne 0) { throw 'release verifier regression failed' }
$releaseVersion = node -p "require('./package.json').version"
if ($LASTEXITCODE -ne 0) { throw 'read release version failed' }
$releaseVersion = $releaseVersion.Trim()
$releaseEvidence = "output/verification/release-$releaseVersion-r1"
python tests/portable/verify-release.py `
  --version $releaseVersion `
  --baseline "$releaseEvidence/baseline.json" `
  --prepackage "$releaseEvidence/prepackage.json" `
  --report-directory $releaseEvidence
if ($LASTEXITCODE -ne 0) { throw 'verify-release failed' }
```

- [ ] 静态报告通过，记录实际 ZIP 的 SHA-256 与字节数；确认候选目录与 ZIP 内容、许可证、运行时和旧产物保护核验均通过。
- [ ] 如需包内运行时／HTTP 冒烟，先查看 `node tests/portable/verify-release-runtime.mjs --help`，按当前脚本参数执行并单独留证。该检查不能证明真实 WPS／COM 操作成功。

运行时探针需要 Windows PowerShell 5.1 加载启动器程序集。本机已观察到仓库 Desktop 下的自定义 TEMP 会触发 CLR CAS 加载异常；静态解压与后续运行时探针应使用真正用户 TEMP 并核对来源和哈希，不通过修改系统信任或反射方法消除失败。详见 [r4 与历史证据记录](release-v0.3.3.md)。

## 5. 对同一候选包执行实机验收

- [ ] 按本轮范围完成真实 WPS 和本机输出读回；v0.3.3 必须关闭焦点、干净普通版 WPS 电脑、清缓存物理断网三项门槛。
- [ ] 启动、在途停止、失败回滚和退出清理均有证据；保留用户已有 WPS 会话、文档和其他插件挂载。
- [ ] 明确区分自动化通过、实机通过、降级、失败、未测。静态核验、手动指引或历史其他版本通过不能代替本轮能力通过。

## 6. 发布说明与提交同步

- [ ] 新增／更新 docs/release-版本.md，写入具体行为、源码完整提交号、上个发布到本轮的提交范围、ZIP 哈希／大小、检查结果、实机环境、证据位置和剩余限制。
- [ ] 用 `git log <previous-source-commit>..<source-commit>` 核对完整范围，包括最后的修复和资源变更，避免漏记提交。
- [ ] source commit 指实际构建输入；后续仅更新说明的 documentation commit 单独记录，不要求文档写入它自身尚未生成的提交号。若后续代码／构建输入改变，重新冻结和核验。
- [ ] 对照真实产物复核 README、上手说明和验收结论，保留未通过项；记录交付路径。发布、上传等外部动作按当次任务授权执行，本清单不自动触发。
