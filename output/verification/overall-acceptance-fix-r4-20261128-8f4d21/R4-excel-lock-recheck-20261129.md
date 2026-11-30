# R4 Excel 锁定窗口复核（2026-11-29，Asia/Shanghai）

## 复核范围

- 仅检查隔离导出 `R3-offset-boundary-export-20261129.xlsx` 的 Excel 窗口与锁定提示；没有打开、编辑或保存个人工作文件。
- 复核前保留了已确认的临时批次顺序：`Offset Data!B3:G7` 在前，`Reordered!D5:J8` 在后。

## 观察结果

- Excel 窗口树仍出现“文件正在使用”对话框，明确显示 `R3-offset-boundary-export-20261129.xlsx` 处于锁定状态，提示以只读方式打开或通知。
- 同一次窗口清单没有出现标题为 `R3-offset-boundary-export-20261129.xlsx` 的 Excel 工作簿；可见的 Excel 工作簿是其他夹具或工作簿（例如 `工作簿1`、`OfficeHelper-Sample`、`typed-values`、`合并结果`）。
- 因此本次仍不能证明该隔离导出已在 Excel 中独立打开。按约定停止重试，不点击只读、不处理锁文件、不保存任何工作簿。
- WPS 中已有的同名导出观察仅作为有限补充，不能替代 Excel 独立打开证据；WPS 观察未改变本项状态。

## 结论

Excel 独立打开抽查继续记为 **受阻／未完成**。R4 导出文件的静态 oracle、类型、来源、OOXML 和零公式核对仍按 [R4 执行报告](R4-offset-boundary-export-20261129.md) 记为通过；本复核不把宿主受阻项升级为通过。

## 后续状态更新（2026-11-29）

本记录写成后，用户关闭 WPS 对该文件的占用并在 Excel 中打开了目标导出。后续独立检查确认 Excel 窗口标题、`合并结果` 工作表及 `A1:K8` 网格，故该先前阻塞已解决；见 [R4 Excel 独立打开抽查](R4-excel-opened-check-20261129.md)。锁定复核只保留为当时观察，不再代表当前 R4 状态。
