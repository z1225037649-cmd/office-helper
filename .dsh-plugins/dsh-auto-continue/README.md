# 原对话自动压缩（90 步）

在「插件」中启用后，主对话每完成 90 个模型步骤，会在下一步开始前自动压缩较早的上下文。最近 6 步的原文、工具调用及结果会保留，后续工作在同一对话继续。第 90 步恰好完成任务时，插件会等到下次实际执行才压缩，空闲对话不会被唤醒。

生成摘要时会有短暂等待，默认 90 秒超时，期间无需再次发送「继续」。成功后聊天中会显示 DSH 的压缩记录。

## 使用和计数

- 一个模型步骤按 DSH 的 `step/end` 计数。同一组并行工具只算一步。主对话跨轮累计，子代理和分支继承的历史步数不计入。
- 成功压缩后重新计数，包括手动 `/compact` 和 DSH 因上下文紧张而提前生成的摘要。仅裁剪工具输出时继续计数。
- DSH 预设的压缩服务使用额外模型请求处理较早的历史，可能消耗额度。可在原对话查看先前记录，摘要可能遗漏细节。DSH 自带的上下文保护仍会独立运行。
- 摘要失败或超时时，插件放行原来的下一步，首次失败后隔 5 步再试。若仍失败，后续每隔 90 步再试。不会创建新对话、切换页面、转交目标或代发「继续」。
- 用户停止、等待确认、网络故障、模型服务的请求限制和目标轮数上限仍然有效。压缩无法重置服务端配额。停用插件后仍可使用 DSH 自带的压缩功能。

## 升级

适用于 DSH 0.2.2-rc.5 桌面版。手动升级时，在「插件 → 已安装」中卸载同名旧版 `dsh-auto-continue`，再用「添加插件」输入新版目录的绝对路径，安装后选择「立即启用」。若管理器要求重启，请等正在运行的工作结束后，完全退出并重新打开应用。在插件列表核对「原对话自动压缩（90 步）」版本为 2.0.0 且已启用。安装使用本地目录链接，请保留该目录。

已因旧版交接而暂停的工作不会自动启动。先确认最后有进展的对话，避免两边重复执行，再在该对话发送「继续上次未完成的任务」。

## 设置

`enabled` 默认开启。`maxSteps` 默认 90，最低为 2。短间隔下最多保留间隔减 1 步。`summaryTimeoutMs` 默认 90000 毫秒，只传给摘要请求。旧版 `autoSwitch` 和 `summaryTokens` 已停用，摘要由当前预设控制。

## English quick start

Enable **Auto-compact in place (90 steps)** in Plugins. DSH summarizes the older history before the next step and keeps the last 6 steps in the same chat. Wait for the summary without resending your request. It uses an extra model call with a 90-second timeout by default. A failed summary leaves the next step free to run. A successful manual or automatic summary resets the counter. To resume a task paused by the previous version, send “Continue” once in the chat with the latest progress. Keep the linked plugin directory in place.
