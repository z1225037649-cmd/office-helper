# R4 非 A1 范围导出补充验收（2026-11-29，Asia/Shanghai）

## 结论

`R3-offset-boundary-export-20261129.xlsx` 的导出及独立静态核对通过。Excel 中独立打开结果的抽查未完成：在 Excel 文件选择框中选择该导出后，目标窗口的可访问状态丢失，后续窗口清单未出现该导出对应的 Excel 工作簿。因此本记录只关闭本轮导出和静态核验，不代表 R3 整组或整体验收通过。

## 范围与身份

- 宿主：Microsoft Excel 16.0.20625.20142，专用工作簿 `OfficeHelper-Sample.xlsx`，开发版任务窗格 `https://localhost:3443/?host=office`。
- 已按用户确认重排临时批次：`Offset Data!B3:G7` 在前，`Reordered!D5:J8` 在后。
- 固定夹具 `boundary-offset.xlsx`：12,005 字节，SHA-256 `b5bd040bba156858ed1455933b03b5a45249f1bd0261cce5594881c9f8cd626e`，与 `identities.json` 中身份一致。
- `oracle.json`（SHA-256 `888f7ef19933f4c765d9119c59877684ca28214b9e18d5d54fa5f96bf34ac705`）及 `identities.json`（SHA-256 `a34220ea953226b3eeeb17d8b934f3e18ee184d65e74a7cd8788d1b9ca681a20`）保持不变。

## 导出及静态核对

输出文件：[R3-offset-boundary-export-20261129.xlsx](R3-offset-boundary-export-20261129.xlsx)

- 文件大小：9,892 字节；SHA-256：`72f8fd8eb443238ab33719b1122b5aeebc14414c6bc0b643d36e1f88dc9373df`。
- ZIP/OOXML 完整性检查通过；唯一结果工作表区域为 `A1:K8`。
- 逐格比较固定 oracle 的 8×11 共 88 个单元格全部相符：7 行、7 个业务列及 4 个来源追踪列。
- 来源记录号为 `4, 5, 6, 7, 6, 7, 8`。工具生成的来源文件／工作表／范围列分别保留两段输入的来源；原业务字段“来源文件”中的 `user-owned-*` 值不变。
- 类型检查确认金额 `0` 是数字，`false`／`true` 是布尔值；前导零编号、日期文本、`N/A`、空值和其他文本逐值匹配 oracle。
- 工作簿中公式节点为 0。

## 独立打开抽查

在 Excel 的打开对话框中选择本记录列出的确切输出文件并执行“打开”后，Excel 目标窗口状态不可读取；重新枚举窗口时未出现该导出名称的 Excel 工作簿。窗口清单同时显示 WPS 有一个同名结果窗口，但该窗口在本次尝试前已存在，因此不能据此认定 Excel 已打开结果，也不将 WPS 记录为本项 Excel 抽查。没有对结果工作簿作任何编辑。

状态：导出和静态逐格核验 **通过**；Excel 独立打开抽查 **受阻／未完成**。本记录仅支持 S1-MERGE-02、S1-MERGE-03 的非 A1 导出局部证据，固定清单中的 RECORDS、清洗、typed、CSV/TSV、拒绝及限额用例仍需逐项验收。

## 后续 Excel 打开证据（2026-11-29）

之前的打开受阻状态已由后续原生观察解决。用户在 Excel 中打开 `R3-offset-boundary-export-20261129.xlsx` 后，目标 Excel 窗口标题、`合并结果` 工作表及 `A1:K8` 数据网格已由只读 UI 检查确认；表头、7 条记录和来源追踪值可读。独立打开及可见内容抽查通过。详见 [R4 Excel 独立打开抽查](R4-excel-opened-check-20261129.md)。当前列宽使部分长文本显示截断，另记为导出可读性问题；没有改动或保存这份工作簿。

随后在导出实现中加入有界自动列宽，并重新生成隔离文件。R5 的静态结果、列宽节点和 Excel 只读抽查见 [R5 导出可读性修复](R5-export-width-20261129.md)。
