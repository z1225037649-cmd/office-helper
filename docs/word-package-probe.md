# Word 完整包只读采集

这是独立的开发验收工具，用于观察 Word `getFileAsync(Compressed)` 的实际返回。入口不加载普通助手 App、adapter 或 runtime。页面加载只连接 Office SDK 和确认 Word 宿主；点击采集后才开始读取包。

当前固定构建为 `public/word-package-probes/20261207-r2/`，构建 ID 为 `3fb428d7b7210a21ec2acb403f3841fa0e7df273721b4ab3009e43cc29098bf7`。r1 是补入根 tsconfig 来源绑定前的构建，保留作历史，不用于新实测。独立 Word 清单为 [word-package-probe.xml](../manifests/office/word-package-probe.xml)，只申请 `ReadAllDocument`。

## 使用

1. 保持本项目已受信的 Office HTTPS 开发服务运行于 `https://localhost:3443`。在 Word 的开发人员加载项中选择“Word 完整包只读采集（独立验收）”，直接进入独立页。
2. 如需调查首次序列化，在本轮专用副本中先打开此工具，再执行其它助手读取、准备、格式写入或原生保存。记录真实操作顺序；此页不能证明同一 Word 会话内其它加载项此前从未读取。
3. 核对可见构建 ID 后，点击“采集完整包（只读，一次）”。一页最多发起一次采集；失败后需要新页面开始新观察。
4. 分别下载原始 ZIP 和调用记录。核对实际下载件大小与 SHA-256，再检查 ZIP 内的目标节点。下载按钮触发不等于实际下载件已核对。

ZIP 含完整文档。调用记录只含固定错误码、调用序号、分片索引、长度、时间、构建 ID 和散列，不含正文或包字节。不通过报告服务上传包。

采集上限为 64 MiB、1024 片；顺序和长度不符、无效字节、超时、关闭失败或散列失败时均不提供完整包下载。已获得的文件句柄会尝试关闭一次。打开回调在超时后到达时，返回值仍是失败，迟到句柄异步关闭；失败时冻结的调用记录不会追记之后的清理。

此工具取得的是 Word 序列化表示，不能单凭成功采集证明原始 DOCX 或全部内存格式保持，也不能自行解释历史 `tblPrEx/tblCellMar` 丢失。原生打开、采集、下载件核对及其来源顺序仍需实际执行。

## 构建与检查

源码入口为根 `word-package-probe.html`。普通产品构建不包含此开发页；独立构建命令为：

```powershell
node scripts/build-word-package-probe.mjs --out-dir public/word-package-probes/<全新目录> --work-dir .local/<全新中间目录>
npx vitest run src/dev/word-package-probe.test.ts src/dev/word-package-probe-session.test.ts src/dev/word-package-probe-page.test.ts
npm run typecheck -- --pretty false
```

输出目录及中间目录必须均不存在，父目录需已存在。构建只允许三个运行时 TS 模块，绑定 HTML、三个 TS、构建脚本、package/lock、根 tsconfig、构建配置及实际工具版本。输出 HTML 用 SRI 引用唯一 JS，文件大小和 SHA-256 记录在 `build-manifest.json`；Office CDN SDK 与宿主原生 bridge 不由该清单绑定。

修改后须构建全新路径，并更新独立清单的 `SourceLocation`。不要覆盖现有固定构建，也不要沿用旧构建的原生验收结论。
