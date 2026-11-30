# Excel 剩余原生验收：最短执行预期

日期：2026-11-29。状态：**静态预期已复核；以下原生步骤仍待实际执行，不能据此登记 passed。**

依据：[UI 执行单](../../s1-boundary-r3-limits-20261129/UI-CHECKLIST.md)、[固定 oracle](../../s1-boundary-r3-limits-20261129/oracle.json)、[文件身份](../../s1-boundary-r3-limits-20261129/identities.json)。本轮只读复核相关 30 个文件的字节数和 SHA-256，均与 identities 一致。`includeLargeFiles:true`，大文件已齐全；不要执行执行单中指向旧日期目录的重新生成命令。

## 1. 最短分组与可多选规则

1. 每组关闭并重新打开批量工具。只使用隔离测试文件，不打开工作文件。
2. **schema 两次分别选文件**：先 `schema-first.csv`，再 `schema-second.csv`。不要依赖一次多选时对话框的排序。
3. **truncated 单独空组**：只选 `records-truncated.csv`。
4. 拒绝案例各执行两遍：空组 N=0；另空组先选 `file-count-01.csv`，形成 N=1、1 行、1 业务列的基线。每次拒绝后保持 0→0 或 1→1，原值、来源、行列不变。
5. **可合并为一次文件选择**的拒绝项只有：空组一次选 `file-count-01.csv`…`file-count-11.csv`；已有 01 基线时一次选 02…11；以及一次选 6 个 `limit-total-size-*.csv`。其他拒绝文件逐个选，避免首个错误掩盖后续案例。
6. 合法 XLSX 文件读取后出现的工作簿/范围卡片属于草稿，**不等于已加入批次来源**。范围或映射失败时草稿可保留，已加入来源仍应为 N；但文件数上限计算包含草稿。
7. 同次选择的文件只有全部解析及批次限额通过后才提交；失败时不应部分导入。文件数、扩展名、单文件字节、总字节检查早于解析。

## 2. schema：来源变化后按列名保持选项

默认表头参与设置为“有表头”，表头本身不参与记录检查；去首尾空格默认开，忽略大小写默认关。导入后设判重 `Name`、必填 `Status`、开启忽略英文大小写。

| 阶段 | 来源 / 数据行 / 业务列 | 列顺序 | 预期检查 |
|---|---|---|---|
| 先选 `schema-first.csv`（25 bytes） | 1 / 1 / 2 | Legacy, Name | Name 判重 0；Status 尚不存在 |
| 再选 `schema-second.csv`（34 bytes） | 2 / 3 / 3 | Legacy, Name, Status | 重复 2 行 / 1 组；漏填 1 格 / 1 行；共 3 条详情 |
| 移除 first | 1 / 2 / 2 | Name, Status | 仍按 Name 判重、Status 必填；重复 1，漏填 0；重复指向 second 的原始逻辑记录 2 |
| 移除 second | 0 | 无 | plan/report 消失，无残留结果 |

first 内容为 `Legacy,Name` / `old,Ada`；second 为 `Name,Status` / `Ada,0` / `ADA,false`。CSV 的 `0`、`false` 是非空文字。合并时缺失的 Status 才是该 1 格漏填。可选导出范围：两来源 `A1:G4`；仅 second `A1:F3`（均含 4 个来源列）。反序会产生 Name,Status,Legacy 的列序，不能替代主案例。

实现：[列合并](../../../src/features/sheet-batch/consolidate.ts)、[记录列名映射](../../../src/features/sheet-batch/records.ts)、[UI 保留选项](../../../src/ui/SheetBatchTool.tsx)。

## 3. records-truncated：30 / 200 / 201 的区别

`records-truncated.csv`：1218 bytes；1 列 Name，202 条均为 `same`。空组加入后 1 来源、202 行、1 业务列，Name 判重。

- 扫描 202；错误 0 行 / 0 格；实际检查 202；重复 **201 行 / 1 组**；漏填 0 格 / 0 行；空键跳过 0 行。
- 检查器返回前 **200** 条详情，对应原始逻辑记录 2…201。
- UI 显示前 **30** 条详情，对应原始逻辑记录 2…31。
- 原始逻辑记录 202 虽未返回详情，仍须计入 **201** 总重复数；首条记录不算重复。
- UI 提示：`列表显示前 30 条；检查器最多返回 200 条详细结果，完整数量见上方汇总。`
- 检查器截断说明：`共 201 条结果，仅显示前 200 条；计数已覆盖全部 202 行数据。`
- 默认合并预览前 8 行与检查详情截断无关。可选导出为 `A1:E203`。

实现：[RECORDS 检查器](../../../src/features/check-records/feature.ts)、[UI](../../../src/ui/SheetBatchTool.tsx)。

## 4. 逐项拒绝：空组 / 已有基线均保持 N

下表每项独立选入。已有基线指上文 `file-count-01.csv`，不是 schema、truncated 或 offset 的残留。

| 文件 | 固定输入尺寸 | 应见错误原文 |
|---|---|---|
| duplicate-headers.csv | 19 bytes；2 列、1 记录 | `Source "duplicate-headers.csv" has a duplicate header: Code` |
| unclosed-quote.csv | 26 bytes；2 列、未闭合引号 | `CSV 引号没有闭合，请检查文件格式。` |
| mislabelled.xlsx | 20 bytes；实际为 CSV 文本 | `文件“mislabelled.xlsx”不是有效的 XLSX 工作簿，请另存为 XLSX 后重试。` |
| damaged.xlsx | 5 bytes；损坏 ZIP 开头 | `无法读取工作簿“damaged.xlsx”；文件可能已损坏。请另存为 XLSX 后重试。` |
| limit-input-columns.csv | 901 bytes；201 列、0 记录 | `文件“limit-input-columns.csv”的列数超过 200 列。` |
| limit-output-columns.csv | 1276 bytes；197 业务列、1 记录；空组含来源共 201 列 | `合并后的输出列数含 4 个来源追踪列，最多允许 196 个业务列。请缩小范围或核对列映射。` |
| limit-input-rows.csv | 200008 bytes；1 列、100001 记录 | `文件“limit-input-rows.csv”的数据记录数超过 100000 条。` |
| limit-output-cells.csv | 1466687 bytes；11 业务列、66666 记录；空组 (66666+1)×15=1000005 格 | `XLSX 输出超过本工具的行数或单元格安全上限（含表头）。` |
| limit-file-size.csv | 10485761 bytes；单文件大于 10 MiB | `单个文件不能超过 10 MB。` |
| file-count-01.csv…11.csv 一次选择 | 11 个，每个 9 bytes；各 1 列、1 记录 | `一次最多处理 10 个文件。` |
| limit-total-size-1.csv…6.csv 一次选择 | 每个 9437184 bytes；合计 56623104 bytes，大于 50 MiB | `所有文件合计不能超过 50 MB。` |

已有 Name 基线时，output-columns 候选为 198 业务列、202 总列；output-cells 候选为 66667 数据行、12 业务列加 4 来源列，(66667+1)×16=1066688 格。错误相同，不要继续沿用空组的 1000005 格。六大文件加基线候选为 56623113 bytes。文件数已有 01 时选 02…11；不要先加入 10 个再找第 11 个入口，达到 10 个时选择按钮禁用。

实现：[文件预检与原子提交](../../../src/ui/SheetBatchTool.tsx)、[CSV 解析](../../../src/features/sheet-batch/delimited.ts)、[限额](../../../src/features/sheet-batch/limits.ts)、[输出校验](../../../src/features/sheet-batch/validate.ts)。

## 5. XLSX 范围 / 映射拒绝

`boundary-offset.xlsx`：12005 bytes。每项读取/加入失败后，已加入来源仍保持 N。

| 工作表 / 输入范围 | 阶段与预期 |
|---|---|
| Missing Header!D2:E3 | 2 列、1 数据行；读取时报 `选定范围的第 2 列没有表头，请选择包含完整表头的范围。` |
| Duplicate Headers!B2:C4 | 2 列、2 数据行；读取可成功，默认映射加入时报 `输出列名重复，无法明确映射：“Code”。`；显式改 Code / Other code 后可加入 |
| Offset Data!B3:G7 前两列都映射客户 | 加入时报 `输出列名重复，无法明确映射：“客户”。` |
| B3 | `请输入一个矩形范围，例如 A1:F20。` |
| G7:B3、A0:F3（分别测试） | `范围格式无效；请使用从左上到右下的单一矩形范围，例如 A1:F20。` |
| A1:A100002 | `选定范围超过 100,000 条数据记录。` |
| A1:GS2 | `选定范围超过 200 列。` |
| A1:DX10001 | 128×10001=1280128 格；`选定范围超过 1,000,000 个单元格。` |

千位分组由宿主 `toLocaleString()` 生成，区域设置可能改变分隔符，不改变限额。范围在当前工作表测试，不需要为每个非法范围重复选择文件。

`boundary-errors.xlsx`：8888 bytes，Errors!E7:F8，2 列、1 数据行。F8 报错：`文件“boundary-errors.xlsx · Errors!E7:F8”单元格 F8 含 Excel 错误值，无法安全导入。请先检查原表后重试。`

CSV 的 duplicate header 在解析即拒绝；XLSX 的重复表头允许显式映射消歧，不能混为一项。

实现：[范围与错误单元格](../../../src/features/sheet-batch/xlsx.ts)、[映射唯一性](../../../src/features/sheet-batch/xlsx-mapping.ts)。

## 6. 清洗日志限额：输入应成功

`limit-cleaning-log.csv`：400018 bytes；2 业务列、50001 记录。单独空组加入应成功（1 来源、50001 行、2 业务列）。选两条清洗规则产生 **100002** 条变化；结果本身可以输出，日志 8 列、100002 记录超过 100000 数据行限制，只禁用**变更记录 XLSX**，完整 CSV 仍可下载。

应见：`变更记录 XLSX 暂停下载：XLSX 输出超过本工具的行数或单元格安全上限（含表头）。请减少批次；无公式风险时仍可下载完整 CSV 记录。`

不要将该项记为输入拒绝，也不要用前 30 条预览代替完整日志数量。

## 7. 原生留证最小字段

每组记录宿主版本/入口、文件名、操作顺序、实际来源/行列/计数、错误文字、截图或观察；有下载时记录独立文件名、字节数、SHA-256 并独立打开核对。未执行为 not-run，入口受阻为 blocked，实际不符为 failed；只有实际符合的原生项才为 passed。此报告没有修改夹具、oracle、原登记或旧证据。