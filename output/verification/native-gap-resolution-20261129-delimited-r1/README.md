# 三编码真实导出、Excel 复开及 CSV 兼容边界（2026-11-29）

时区：Asia/Shanghai。当前工作区开发版；未重建或发布既有 0.2.3 包。

## 输入与真实下载

在隔离 `OfficeHelper-Sample.xlsx` 的 Excel 开发任务窗格中结束上一组批量工具，再打开空批次，依次实际选择：

1. `output/s1-boundary-r3-limits-20261129/boundary-utf8.csv`
2. 同目录 `boundary-utf16be.tsv`
3. 同目录 `boundary-gb18030.csv`

界面显示 3 来源范围、4 数据行、6 业务列、0 条异常候选。实际点击两个下载按钮，下载列表分别新增以下文件；本目录副本未改变字节：

| 文件 | 真实下载路径 | 归档副本 | 字节数 | SHA-256 |
| --- | --- | --- | ---: | --- |
| XLSX | `C:\Users\user\Downloads\合并结果 (5).xlsx` | `Excel-delimited-real-download.xlsx` | 9583 | `e338337fb471a9dca6260d750a7cfbfe3ffe0fbedaefacfec68599fcaea59474` |
| CSV | `C:\Users\user\Downloads\合并结果.csv` | `Excel-delimited-real-download.csv` | 380 | `5e522600423f35be532d8cb6eb86027bf3360a620e138c79c2e1a82811a6971d` |

## 独立文件核验

见 [static-check.json](static-check.json)。独立 .NET ZIP/XML 读取 XLSX，严格状态机解析 CSV，不调用产品读取或导出代码。

- XLSX：`合并结果!A1:J5` 的 50 个逻辑单元格值／类型全部吻合 `oracle.delimited`，0 差异、0 公式节点。8 个缺失 XML 单元格按空值核验。
- CSV：UTF-8 BOM `EF BB BF`；5 逻辑行（含表头）×10 列、50/50 字段吻合；记录分隔 CRLF 与引号内 LF 分开处理。带逗号字段、实际 LF／TAB、中文、前导零及 `0`／`false` 文本均完整。
- 两个业务来源列原样保留，工具生成列为 `来源文件（工具生成 2）`；逻辑来源记录号为 `1/2/1/1`。
- JSON 的 `nativeUiVerified:false` 仅表示这份独立静态报告没有执行原生 UI，原生观察单独记在下文。

## Excel 独立打开 XLSX

从 Excel 的打开对话框输入真实下载完整路径，独立打开 `合并结果 (5) - Excel`，没有通过系统默认关联启动 WPS。

- `合并结果` 工作表中四条记录可见；编号 `0001/0002/0003/0007`、姓名、中文部门及三个真实来源文件可见。
- 两个业务来源列与消歧后的生成来源列同时存在。
- 名称框定位 `J2:J5`，原始记录号实际为 `1/2/1/1`，状态栏计数 4、求和 5。
- 选中 C3 并展开公式栏，实际显示 `first`、`second` 两行；网格未自动换行时会连排显示，不能据网格外观断言 LF 丢失。C4 实际 TAB 的逐字符保留以独立文件核验为准。

以上为主线程 Computer Use 直接观察，工具已在会话中展示截图，未另存 PNG。没有编辑或保存该真实 XLSX。

## CSV 的两条原生读取路径

### 旧版文本导入向导：未通过换行兼容核验

从 Excel 打开对话框输入同一 CSV 的完整路径，实际出现三步文本导入向导。编码为 65001 UTF-8，取消 TAB 分隔、选择逗号分隔，文本识别符为双引号；首列设为文本，其余列保持常规。

完成后，新窗口 `合并结果 - Excel` 将 `first\nsecond` 拆为两条工作表行，出现额外的 `second"` 行及错列；共显示 5 条数据行，而原始文件只有 4 条逻辑记录。此路径记为兼容失败，不能登记为 CSV 原生无损通过。首列按文本保留前导零，不能掩盖换行失败。

### 现代“从文本/CSV”：解析与自动类型推断分别记录

另外新建未保存的隔离 `工作簿1`，使用“数据→获取数据→来自文件→从文本/CSV”读取同一真实 CSV。UTF-8／逗号预览正确识别 4 条逻辑记录，加载后“查询和连接”实见已加载 4 行。默认类型检测把编号转换为数字 `1/2/3/7`。

只读查看 Power Query 编辑器：`更改的类型` 步骤明确是类型转换；选择其前面的 `提升的标题` 步骤后，编号仍为 `0001/0002/0003/0007`，备注 `first`／`second` 在同一记录中分两行显示，底部为 10 列、4 行。证明该路径能够解析引号内 LF，而前导零变化来自类型推断。

本轮未完成“不检测数据类型”设置后的最终加载与全部字段核对，因此现代路径也不登记为完整无损通过。未修改或保存 CSV；没有保存该新建隔离工作簿。编辑器已关闭，隔离工作簿和真实输出窗口保留。

### 后续补验：移除自动类型转换后完成加载与保存核对

2026-11-29 后续在同一隔离 `工作簿1` 中重新编辑该查询，移除自动生成的“更改的类型”步骤，仅保留源和“提升的标题”，再实际点击“关闭并上载”。工作表实际加载四条记录，编号 `0001/0002/0003/0007` 保留，十列表头、两条业务来源列、生成来源列、三来源文件和记录号 `1/2/1/1` 可见。定位 C3 后，展开的公式栏实际显示 `first`、`second` 两行。

随后通过 Excel“另存为”生成新的隔离核验副本 `Excel-modern-csv-text-loaded.xlsx`，18,764 bytes，SHA-256 `263d3b72f28d117c5e3d7fd9ff4d28a72c8afb60589d18e15a57e67474b5cb54`。该副本是 Excel 查询最终加载后的保存结果，不是产品重新导出的原始 XLSX，也不替代原 CSV。

独立核验见 [modern-load-static-check.json](modern-load-static-check.json)：`合并结果!A1:J5` 共 50/50 值及文本类型一致，0 差异；编号、C3 逻辑 LF、C4 实际 TAB、来源消歧和文本记录号均保留。两个工作表均无公式节点，额外空白 `Sheet1` 不作为 CSV 记录计算。已解析实际保存的 DataMashup 内 `Formulas/Section1.m`，只有 UTF-8／`QuoteStyle.Csv` 的 `Csv.Document` 与 `Table.PromoteHeaders`，没有自动类型转换步骤。

因此，本三编码样本的 Excel 现代导入路径在移除自动类型转换后，已完成最终加载、原生重点读回和保存副本逐格核验；上段“未完成”保留为前一次尝试的历史状态。旧版向导的拆行失败仍成立，不能据此宣布所有 Excel CSV 打开方式无损；WPS 未因此通过。原 CSV 与产品真实 XLSX 下载未修改。

## 最小产品提示及回归

`src/ui/SheetBatchTool.tsx` 现有说明段新增 CSV 不保存类型、需要保留前导零／日期类型／字段内换行时建议 XLSX、Excel 旧版向导可能拆行错列的提示。提示适用于合并结果、清洗结果和变更记录。没有修改序列化字节、归一化字段或禁用全部 CSV 下载。

- `npm test -- src/features/sheet-batch`：6 文件，42/42，通过。
- UI 提示补丁后 `npm test -- src/features/sheet-batch/delimited.test.ts tests/unit/bid-checklist-form.test.ts`：2 文件，10/10，通过。
- `npm run typecheck`：通过。
- 定向 `git diff --check`：通过；Git 提示既有文件下次写入时的 LF／CRLF 转换，不是差异检查失败。

收尾使用共享只读流重算两个 Downloads 原件的大小及 SHA-256，均与上表和归档副本相同。普通 `Get-FileHash` 先因 Excel 打开占用而无法读取，没有为此关闭文件或改变锁；共享只读读取成功。整个过程没有打开、修改、保存或关闭个人工作文件。

当前相关源码 SHA-256：

- `src/features/sheet-batch/xlsx.ts`：`ad7e6a338368e7711179e33d0666c66807f70647fdc088a1485d52ecd0d5969c`
- `src/features/sheet-batch/xlsx.test.ts`：`97b19c6575c42d8ee0d38cef74b3d5a61806f8d87e7977b8e11cc93aaa520ab6`
- `src/ui/SheetBatchTool.tsx`：`fad18fb48601ba761c1bcd189f43cd617a6a3cd70df8f3a681a28f8fb4eabdde`

## 限定结论

该三编码样本已完成 Excel 真实导入和双格式下载、独立文件逐字段核验，以及 XLSX 独立复开局部核验。现代 CSV 导入移除自动类型转换后，也已实际加载四行、完成原生重点读回及保存副本50/50逐格核验；CSV 旧向导兼容失败与默认类型推断差异均保留。WPS、本组以外的拒绝／限额、清洗、RECORDS、BID、复杂 Word 内容保护和单位模板不因此通过。整体仍为未完成／部分完成。
