# S1 R3 批量边界 UI 执行单

本目录只含人工固定答案和隔离输入；生成文件、单元测试或普通浏览器结果均不代表 Excel／WPS 原生验收通过。所有 UI 项初始状态为 not-run。使用已授权的专用测试工作簿承载加载项，每组先关闭并重开批量工具，避免混入上一组。不要打开工作文件。记录宿主／版本／入口／每步实见、下载文件名、字节数、SHA-256；每次下载改名留存，不覆盖旧证据。

## 1. 非 A1 范围、映射、来源和异常

选 boundary-offset.xlsx。Offset Data 改范围 B3:G7 后读取。先把前两列都映射“客户”，加入应拒绝且批次不增加；把第二列恢复“编号”，第一列保留“客户”，加入。再加 Reordered!D5:J8，将其“姓名”映射“客户”，其它列保持原名后加入。

应有 2 来源、7 行、7 业务列；顺序及逐格值见 oracle.json.offset.rows（null 表示缺失来源列）。输出 A1:K8，来源字段为“来源文件（工具生成）／来源工作表／来源范围／原始记录号”；原“来源文件”的 user-owned-* 不变。原始行号为 4,5,6,7,6,7,8；包含隐藏行 Offset Data!5；三个范围外哨兵不进入输出。7 条异常：5 条行级地址和2条金额混合类型，精确地址在 oracle。下载合并 XLSX 后独立打开核对并静态检查，0、false、true 保留类型，前导零文本、N/A 和非法日期不变。

另开一组读取 Duplicate Headers!B2:C4。默认 Code/Code 加入拒绝；显式改成 Code/Other code 后应为2列2记录。Missing Header!D2:E3 应缺表头拒绝。异常范围 oracle.rangeRejection 逐项拒绝，不应增加批次。

## 2. 批量 RECORDS 与来源变化

在第1组7行批次选“客户+联系方式”复合判重和这两列必填，开启忽略首尾空格及大小写，表头不参与。应扫描7行、重复3行/2组、漏填2格/1行、空键跳过1行；5条详情顺序和来源见 oracle.offset.records。0、false、true 不算漏填。源行能按文件名/工作表/行号人工核对；此工具当前没有直接打开源文件导航，勿将这项记为已实现。

另开一组一次选 schema-first.csv 和 schema-second.csv（按此顺序）。判重 Name、必填 Status、忽略大小写：先为重复2、漏填1。移除 schema-first.csv 后应保持 Name 判重和 Status 必填，变为重复1、漏填0，重复指向 schema-second.csv 逻辑记录2；不应换列或崩溃。移除另一个来源后无结果。再单独选 records-truncated.csv，Name 判重，应扫描202行、重复201、检查器200条详情、界面前30条，并显示完整总数。

## 3. 清洗规则、取消和独立输出

用第1组7行批次，只选纯空白清空应仅1变化（Offset Data!G5）。只选去首尾空格应4变化。两规则都选仍4变化，纯空白一条的规则名为“将仅含空格的文本清为空字符串”。先取消：规则/预览清除、没有下载；重新选两规则，确认前不应有清洗输出。确认后分别下载结果及变更记录 XLSX，亦可 CSV。独立打开两个 XLSX：结果 A1:K8，日志 A1:H5；4条精确前后值、原始行、列及规则见 oracle.offset.cleaning.bothChanges；输入和原合并数据不变，N/A/非法日期/数值/布尔/前导零不变。日志数量不以当前前30项预览替代。可另选 limit-cleaning-log.csv，两规则产生100002变化，提前说明日志 XLSX 的100000行限制、禁用该按钮，完整CSV仍可下载。

## 4. 类型化输出和公式文本

单独选 boundary-typed.xlsx，Typed Boundary!C4:H7，默认映射加入。应3行6业务列，含隐藏原始行6，CSV因3个公式风险单元格暂停，XLSX可下载。输出 A1:J4：三行原始行号5/6/7，ID和Phone必须为文字，Count为数字含0/-2，Active为布尔含false；日期精确为2024-02-29 12:34:56、2026-11-28 07:08:09、2024-03-01 00:00:00（本样本按UTC日历字段读取）。原E5+1公式导出文字“=E5+1”，另外两段风险文字逐字不变；输出所有工作表的公式节点为0。仅看到数值1或把它重新计算均不合格。boundary-errors.xlsx 的 Errors!E7:F8 应在F8具体报错并拒绝加入。

## 5. 真实 CSV/TSV 编码、列顺序和冲突

按 boundary-utf8.csv、boundary-utf16be.tsv、boundary-gb18030.csv 顺序导入。应3来源4记录6业务列，值见 oracle.delimited.rows；带换行字段占一条逻辑记录，逻辑记录号1/2/1/1；“甲\t乙”保留实际制表符，中文完整。6业务列之后4来源列中，工具源文件列应是“来源文件（工具生成 2）”，两列业务同名内容保留。输出A1:J5，缺列为空且可回溯。CSV的0/false仍为文字。可下载CSV并用字节或解析器核对换行、引号和UTF-8 BOM；若宿主自动转换前导零，不能据此声称CSV保留原始类型。

## 6. 拒绝输入与限额

在空批次和已有小批次各核对拒绝后状态不增加：duplicate-headers.csv、unclosed-quote.csv、mislabelled.xlsx、damaged.xlsx；两种XLSX范围失败见第1/4组。limit-input-columns.csv 超过200输入列；limit-output-columns.csv 虽197业务列但追加来源后超过200总列；limit-input-rows.csv 为100001记录；limit-output-cells.csv 为66666记录11业务列，加来源和表头后1000005格。应给具体错误且已有批次不变。一次选11个 file-count-*.csv 应在读取前拒绝。

单文件/总字节限制需额外生成大文件（约64 MB，不在默认组内）：在项目根目录执行 node scripts/prepare-s1-boundary-fixtures.mjs output/s1-boundary-r3-limits-20261128 --large。该目录必须是全新目录。limit-file-size.csv 为10485761字节，单个应拒绝；6个 limit-total-size-*.csv 各9437184字节（低于单文件限额），合计56623104字节，应因50 MB总量拒绝。先读该目录 identities.json 核对精确身份。

## 记录规则

oracle.json 是固定预期，identities.json 是本次生成文件的字节身份。只有实际完成的宿主项才记录 passed；未做/失败/受入口阻塞分别记录 not-run/failed/blocked。直接导航原文件当前未实现，保留为功能限制。不要改写原有R1/R2样本、旧输出或旧记录，也不要据此更新既有0.2.3发布包的验收结论。
