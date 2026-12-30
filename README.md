# 办公小帮手

办公小帮手面向 WPS 文字、WPS 表格和本机文件处理。常用任务先显示处理范围与预览，经确认后执行；原生写入提供会话内撤回。界面支持大字号，文档、财务和 PDF／图片工具可以在本机运行。

**v0.3.3 已完成本地验收和打包，尚未对外发布。** 本版改进了侧栏输入保护、WPS 原生任务恢复和停机清理，修复了 WPS 调整挂载属性顺序后无法正常清理的问题。详见 [0.3.3 发布说明](docs/release-v0.3.3.md)、[实机验收表](docs/v0.3.3-acceptance.md)和 [0.3.2 记录](docs/release-v0.3.2.md)。

## 三个办公场景

- **当前 WPS 快修**：文字字号、加粗、段落格式；表格合计、平均值、列宽与查重定位；向导生成 SUMIFS、COUNTIFS、INDEX+MATCH 和查重公式，预览后写入当前单元格；将选区文本金额转换为数值并统一千分位格式。
- **标书与 Word 工具**：DOCX 洗版、标点与空格清理、表格跨页表头和防拆行、文档合并拆分、个人模板、固定格式基准核查、占位符及旧项目残留扫描、金额与证书等交标核对。
- **财务清洗与对账**：CSV／TSV／XLSX 导入、字段清洗及逐行变更台账、长编号文本保护、本地银行流水分类规则、两表对账，以及 XML／OFD／文本 PDF 发票提取。

![办公小帮手 0.3.2 功能总览（功能参考）](docs/office-helper-v0.3.2-feature-overview.svg)

“PDF、图片识别与文件处理”折叠面板提供 PDF 合并拆分、排版导出、OCR，以及 PDF 旋转、统一 A4、中文水印与页码、印章、区域打码和图片化压缩。编辑结果输出为新文件；打码页转为图片并清理原始内容。压缩候选较小时采用图片化基底，印章等保持独立图层；若反而变大，则保留较小的完整编辑副本，并提示仍可保留未打码页的文字层。OCR 语言包、Worker 和 WASM 随包提供。

公式写入仅接受单个结果单元格，拒绝合并单元格和受保护工作表。金额清洗保留公式与长编号。写入前保存原值、公式、格式和相关列宽，撤回时检查后续编辑冲突。不同 WPS 版本的 API 能力可能不同，实际可用范围由运行时检查决定。

## 便携版

![办公小帮手 WPS 便携版快速上手图](docs/office-helper-quick-start.svg)

Windows 10／11 x64 用户请完整解压 `OfficeHelper-0.3.3-win-x64.zip`，再双击 `Launcher.exe`。保留整个目录，使用时保持启动器运行。服务监听 `http://127.0.0.1:18765`，无需证书或 Microsoft Office 侧载。压缩包及同名 `.zip.sha256` 校验文件位于本地 `output/portable/`。

解压目录中附带“快速上手.png”，可按图完成六步操作。

1. 点击“开始使用”，启动本机 HTTP 服务并临时挂载 WPS 加载项。首次挂载后，若 WPS 已打开，请先保存文件并重新打开；若尚未打开，直接启动 WPS，再从“小帮手（便携版）”打开侧栏。
2. “打开 WPS”打开本机已安装的 WPS。“本机文件工具”打开浏览器文件工具，也可独立使用。
3. 切换文件、工作表或回到侧栏后，先确认目标和选区，重新点击命令框再输入。目标变化时请重新预览。
4. 用完后点击“停止并清理挂载”或正常关闭启动器。若提示有待清理任务，请保留恢复记录，按[便携版清理说明](docs/portable.md#遇到待清理提示时)操作。

使用者无需安装 Node.js、npm、证书或安装程序。挂载记录保存在 `%LOCALAPPDATA%\OfficeHelperWpsPortable`，WPS 配置使用当前用户的 `publish.xml`；同名但无法确认归属的插件不会覆盖。旧版配置、证书和用户文件不自动迁移或删除。详见 [便携版使用与构建](docs/portable.md)。

本机 WPS 保留原版式导出 PDF、刷新动态目录和按实际分页设置页码依赖 `KWPS.Application`／`KET.Application`。启动自动处理前，助手会核对注册类型库，并通过文字隐藏空白文档的窗口句柄或表格应用窗口句柄确认实际进程归属。无法安全核对时，助手会停止自动处理。接口不可用或有待清理任务时，批量转 PDF 可改用助手内置 DOCX/PDF 工具，动态目录和页码可继续用内置文档工具处理。使用内置工具后请重新核对版式和分页。

## 源码开发

需要满足 `package.json` 要求的 Node.js（>=22.12.0）。便携封包另需 Windows x64、Windows PowerShell 5.1 和 .NET Framework C# 编译器。

```powershell
npm ci
npm run dev
```

浏览器打开 `http://127.0.0.1:5173` 为演示模式。WPS 开发接入：

```powershell
npm run setup:wps
npm run dev
# 保存文件并重新打开 WPS，从“小帮手”功能区进入
npm run remove:wps
```

`?host=wps&kind=text`／`?host=wps&kind=sheet` 明确要求真实 WPS；连接失败显示错误，不切换演示。`?host=files` 打开本机文件模式。旧的 `?host=office` 不再支持。

```powershell
npm run check
npm run test:portable
npm run build:portable
```

最终命令生成独立的 `output/portable/OfficeHelper-0.3.3-win-x64.zip` 与 `.zip.sha256`。已有同版本目录、ZIP 或校验文件会阻止重打，避免覆盖旧交付物。PowerShell 命令仅在当前子进程使用执行策略参数，不修改用户或机器策略；组织组策略仍然优先。

## 目录与边界

```text
src/core/              宿主契约、选区快照、执行计划与撤回规则
src/adapters/mock/     演示与测试适配器
src/adapters/wps/      WPS JSAPI 读取、受控写入和撤回
src/features/          文字、标书、表格、财务与文件处理
src/services/          本地指令与本机文件服务
src/ui/                三个场景的界面与表单
public/wps/            WPS 功能区与任务窗格入口
portable/              Windows 启动器、HTTP 服务和 WPS 挂载控制器
tests/portable/        便携服务、打包规则与挂载生命周期隔离测试
docs/                  架构、使用说明和版本验证记录
```

自动化测试检查执行边界与文件转换规则，真实 WPS 验证只代表记录中的版本和样本。固定模板审计目前依据文档显式 XML 属性，样式继承项需要复核；发票提取、分类规则和标书核查均需用户核对结果。没有模型请求、遥测或语音功能，当前不安排自动更新、商店发布和大模型接入。

- [架构与执行约束](docs/architecture.md)
- [WPS 宿主接入与验证](docs/host-integration.md)
- [便携版使用与构建](docs/portable.md)
- [0.3.0 改造记录](docs/release-v0.3.0.md)
- [0.2.7 整合记录](docs/release-v0.2.7.md)及[旧便携说明](docs/portable-history-v0.2.7.md)
- [GitHub 参考项目](docs/references.md)

本项目独立编写，参考仓库仅用于研究，未整仓复制、运行其安装脚本或导入其业务代码。第三方依赖许可证随便携包提供；本项目尚未决定对外发布许可证。
