# Portable 隔离自动回归：2026-11-30 R1

**本轮自动回归通过，范围限于隔离测试。** 执行 `npm run test:portable`，退出码为 0。运行时间为 2026-11-29 16:54:17.075–16:54:45.217 UTC（Asia/Shanghai：2026-11-30 00:54:17.075–00:54:45.217），见 [command.json](command.json)。

- Node 测试 35/35 通过，失败、取消、跳过、待办均为 0。覆盖 ZIP、打包策略、manifest、样本填充、隔离服务器及无 npm 的 CLI 启停等自动测试；其中临时文件、回环网络和子进程使用真实隔离资源。
- PowerShell 证书测试 12/12 通过。信任存储边界由内存替身提供，未修改系统证书信任；PEM、密钥和证书校验仍执行真实逻辑。
- PowerShell 控制器测试 20/20 通过。注册表、证书 API、应用发现与端口探测使用测试替身，文件写入独立临时目录，未修改真实注册表、证书信任或 Office／WPS 注册配置。
- 完整原始输出为 [test-portable.stdout.log](test-portable.stdout.log)；[test-portable.stderr.log](test-portable.stderr.log) 为 0 字节。以下身份来自本轮结束后的独立原始字节 SHA-256 核对。

| 文件                       |  字节 | SHA-256                                                            |
| -------------------------- | ----: | ------------------------------------------------------------------ |
| `command.json`             |   265 | `b0e0f0f992dc210ea191ea97e0fa1798dfd9fc634de0602f5f7829385efa5de3` |
| `test-portable.stdout.log` | 4,903 | `a7f9aef8e905ec8e34c3bd286e86881234ca11690cf0f147bf70de834d197a66` |
| `test-portable.stderr.log` |     0 | `e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855` |

本轮没有构建或生成新版候选交付包，没有运行 `verify-release.py` 或 `verify-release-runtime.mjs`，也没有对候选包执行真实安装、证书信任、Word／Excel／WPS 加载、移动后运行、移除及残留检查。它不能替代候选包生命周期验收、Word 首次预览→首次确认验收，或恢复／保存／重新打开的原生证据，不能据此宣称新版交付通过。
