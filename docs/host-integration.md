# WPS 宿主接入

0.3.0 支持 `mock` 和 `wps` 两种宿主。Microsoft Office 适配器、Office.js 加载、Office 诊断页面和注册脚本已移除。[0.2.7 接入历史](host-integration-history-v0.2.7.md)单独留存。

## 开发接入

```powershell
npm ci
npm run setup:wps
npm run dev
```

开发服务在 `http://127.0.0.1:5173`。先保存文件，再重新打开 WPS，从“小帮手 → 帮我一下”进入。注册脚本只修改 `publish.xml` 中的 `OfficeHelperWriter` 和 `OfficeHelperSheet`，修改前备份到 `.local/wps-registration-backups/`。

```powershell
npm run remove:wps
```

上述命令用于源码开发；便携版有独立启动器、节点和 18765 端口，见[便携说明](portable.md)。开发注册和移除不清理便携版节点。

## 入口语义

| URL 参数               | 结果                         |
| ---------------------- | ---------------------------- |
| 无宿主参数             | 浏览器演示，使用 MockAdapter |
| `?host=wps&kind=text`  | 要求真实 WPS 文字桥接        |
| `?host=wps&kind=sheet` | 要求真实 WPS 表格桥接        |
| `?host=files`          | 本机文件工具                 |
| `?host=office`         | 明确报告不支持，不回落演示   |

WPS 连接失败时显示错误；不能把演示模式下的成功操作作为原生验收。

## 原生能力与恢复

文字支持小范围字号、加粗、普通段落居中、倍数行距、首行缩进及会话内撤回。段落操作核对完整段落和原值，混合／未知格式、修订、表格、列表或受保护环境根据具体能力拒绝。字号 8–72 磅；行距 1–3 倍；首行缩进 0–144 磅，厘米参数换算为磅。

表格读取有大小限制，合计与平均值只读。列宽、换行、首行加粗按运行时接口开放；公式向导 `sheet.writeFormula` 使用当前单元格，金额清洗 `sheet.cleanValues` 使用连续选区。写入前检查工作簿、工作表、范围、合并及保护状态，保存原值、公式、格式与相关列宽；执行与撤回再次比较快照，避免覆盖后续编辑。原生撤销、外部编辑和多窗口情况仍需按实际客户端验证。

公式文本由本地模板生成，不执行用户脚本。金额清洗保护公式和长编号，不能恢复早已被表格软件舍入的编号。批量文件工具先预览，确认后输出新文件并可导出变更台账。

## WPS COM 文件处理

本机副本转换使用 `KWPS.Application` 和 `KET.Application`，不调用 `Word.Application`／`Excel.Application`。代码对缺少 COM、已有可见或有文档的会话、接口不支持分别返回可理解的提示。文件服务不关闭用户编辑会话。

本机 WPS `12.1.0.29690` 已实际运行 DOCX → PDF、XLSX → PDF、分页及目录更新。具体输出检查和完整测试以 [0.3.0 记录](release-v0.3.0.md)为准，不将 COM 成功等同于 JSAPI 侧栏全功能成功。

## 验证顺序

1. `npm run check`：类型、单元测试和生产构建。
2. `npm run test:portable`：HTTP、资源白名单、打包保护及隔离用户目录中的挂载生命周期。
3. 在独立样本中打开真实 WPS 侧栏，检查预览、取消、执行、撤回、过期预览与后续编辑冲突。
4. 用最终 ZIP 验证中文空格目录启动、挂载／停止、资源离线加载、文件导出和端口释放。

不要关闭用户未保存的文档、终止已有 WPS 进程，或用 MockAdapter 和替身测试代替实机结果。
