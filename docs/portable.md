# Windows 便携版 0.3.3（开发中）

本页描述当前候选包的目标使用流程；本轮已生成 0.3.3 待验候选并完成静态核验，尚未发布或完成实机签收。候选身份、检查限制与剩余门槛见 [0.3.3 开发记录](release-v0.3.3.md)。既有 0.3.2 包的验证结论见 [0.3.2 记录](release-v0.3.2.md)。

此版仅接入 WPS 文字和 WPS 表格。便携服务监听 `http://127.0.0.1:18765`，无 HTTPS、证书安装和 Microsoft Office 侧载。历史 0.2.7 及更早包的证书、清单和测试记录见[旧版说明](portable-history-v0.2.7.md)，不能用于判断当前版本。

## 开始使用

1. 将 `OfficeHelper-0.3.3-win-x64.zip` 完整解压到普通本机目录，可包含中文和空格。不要在压缩包内启动或单独移动 EXE。
2. 双击 `Launcher.exe`，点击“开始使用”。首次挂载后，保存文件并重新打开 WPS，在“小帮手（便携版）”打开侧栏。
3. “打开 WPS”启动本机已有的 WPS；“本机文件工具”启动浏览器中的 DOCX、表格、PDF／OCR 工具。文件工具也可以在未挂载 WPS 时使用。
4. 保持启动器运行。“停止并清理挂载”或正常关闭窗口会停止本工具启动的服务，重新核对并清理本工具拥有的挂载记录，不关闭正在编辑的文档。清理失败时保留状态以便重试，不显示成功。

使用环境为 Windows 10／11 x64、.NET Framework、Windows PowerShell 5.1；原生侧栏另需兼容 JS 加载项的 WPS。包内自带 Node 运行时及前端资源，日常运行无需安装 npm、开发工具或下载 CDN 脚本。

## 四个操作

| 操作           | 行为                                                      |
| -------------- | --------------------------------------------------------- |
| 开始使用       | 检查 WPS 与包结构，登记当前用户加载项，启动本机 HTTP 服务 |
| 打开 WPS       | 从 App Paths 或已运行 WPS 的已验证程序路径启动            |
| 本机文件工具   | 启动本机服务并用默认浏览器打开 `?host=files`              |
| 停止并清理挂载 | 停止自己的服务，移除具有精确归属记录且未被修改的 WPS 节点 |

端口占用会阻止启动，不终止其他程序。未找到 WPS 时仍可使用文件工具。WPS 安装在自定义位置且 App Paths 缺失时，可以先正常打开 WPS，再重试。

## 配置、归属和清理

- 当前状态与备份：`%LOCALAPPDATA%\OfficeHelperWpsPortable`。
- WPS 配置：`%APPDATA%\kingsoft\wps\jsaddons\publish.xml` 的 `jsplugins` 根节点。
- 专用节点：`OfficeHelperPortableWriter`、`OfficeHelperPortableSheet`，使用 18765 端口。
- 开发版节点：`OfficeHelperWriter`、`OfficeHelperSheet`，使用 5173 端口。

控制器用实例标识、包路径及节点 XML 记录归属，写入前备份配置，采用原子替换并串行处理本用户配置。配置路径异常、XML 损坏、包不完整、外来同名节点或归属不一致时停止并提示。清理时保留被修改的节点和无关插件，报告冲突，不按名称盲删。

0.3.0 不接管旧 `%LOCALAPPDATA%\OfficeHelperPortable`，不删除旧证书、样本和用户配置。旧版若留有同名 WPS 挂载，新版会报告归属冲突；应先用对应旧版的清理功能处理，或在核对备份后由用户处理。

移动整个解压目录后，先正常停止旧实例，再在新位置启动。若程序异常退出而残留其拥有的挂载，可重新打开同一份启动器并使用“停止并清理挂载”。删除文件夹本身不会清理用户配置。

## 本机文件与 COM

纯前端文件工具使用随包资源。DOCX／XLSX 保留原版式导出、动态目录刷新和按实际分页设置页码使用 WPS 的 `KWPS.Application`／`KET.Application`。缺少 COM 时，批量转 PDF 可一键改用助手内置 DOCX/PDF 工具，Word 动态目录和页码可一键改用内置文档工具重新预览。内置 PDF 转换会重排正文、表格和图像，内置页码按已有分页标记定位。发现正在编辑的现有文档或接口调用不支持时显示原错误和可用的替代操作；不会关闭用户已有文档。COM 只处理上传后建立的临时副本。

本机文件服务限制来源、文件类型、大小与操作队列。所有 HTTP 响应带离线 CSP：

```text
default-src 'self'; connect-src 'self'; img-src 'self' data: blob:; style-src 'self' 'unsafe-inline'; script-src 'self' 'wasm-unsafe-eval'; worker-src 'self' blob:;
```

CSP 放在便携服务响应头，开发页面不加这一限制以支持 Vite HMR。发票图像页、信息缺失或多义字段应人工复核；OCR 和提取不会自动证明发票真实性。

## 构建与产物

先在最终源码上完成：

```powershell
npm ci
npm run check
npm run test:portable
npm run build:portable
```

构建需要 Windows x64、满足项目要求的 Node、PowerShell 5.1 以及 .NET Framework C# 编译器。Node 许可证优先取自本机运行时；缺失时构建脚本联网读取相同版本许可证。

输出为 `output/portable/OfficeHelper-0.3.3-win-x64/`、同名 `.zip` 与 `.zip.sha256`。任意已有同版本输出都会阻止封包，不自动删除或覆盖。构建失败留下的目录应先检查并保留证据，再决定如何处理。

目录包含 `Launcher.exe`、`使用说明.txt`、`快速上手.png`、运行时、`app/`、`site/`、许可证和构建信息，不含开发源码、诊断入口、Office 清单、证书或微软示例模板。站点采用文件白名单、内容检查和逐文件 SHA-256 校验。最终 ZIP 使用标准斜杠路径，拒绝目录联接和输出覆盖。

## 验证范围

隔离测试、模拟宿主和本机 WPS 记录分别列出；本机安装了其他软件，不能宣称已在只有 WPS 的全新电脑或所有个人版 WPS 上通过。历史验证见 [0.3.0 改造记录](release-v0.3.0.md)。

自 0.3.2 起，PDF 压缩先生成完整、安全的编辑结果，再比较图片化候选。若图片化后更大，返回较小的编辑结果并说明，仍保留打码、旋转和印章；不会退回未经处理的原件。印章、页码和水印在压缩基底后叠加，以免清晰印章再次经过 JPEG 压缩。低 DPI 仍可能降低原始文档文字或图像的画质。
