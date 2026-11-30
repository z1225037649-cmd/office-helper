# R5 导出可读性修复（2026-11-29，Asia/Shanghai）

## 变更

在 `serializeSheetBatchXlsx` 中为每个输出列写入有界的 `!cols` 宽度：按表头和数据最长文本估算，最小 10、最大 32 个字符宽度。该改动只影响导出显示宽度，不改变单元格值、顺序、来源字段或类型。

## 静态验证

- 新隔离文件：[R5-offset-boundary-export-20261129.xlsx](R5-offset-boundary-export-20261129.xlsx)。
- 文件大小：10,149 字节；SHA-256：`68434d7bf74ecba51b771ce59dbb3326e62ab5d8fff4052a95acd7300a196ab6`。
- 工作表区域仍为 `A1:K8`，7 条记录、11 列；与 R4 结果 88 个单元格逐格比较，0 个值不一致。
- OOXML `sheet1.xml` 含 11 个自定义列宽节点，范围约为 10.83–22.83，长表头和来源字段不再使用默认窄列宽。
- `src/features/sheet-batch/xlsx.test.ts` 与 `tests/unit/prepare-s1-boundary-fixtures.test.mjs`：16/16 通过；`npm run typecheck` 通过。

## 宿主范围

随后在 Excel 16.0.20625.20142 中独立打开 R5 隔离文件，窗口标题为 `R5-offset-boundary-export-20261129 - Excel`，工作表 `合并结果` 可见，表头和 7 条记录在加宽后的列中显示；未编辑、未保存。R4 的 Excel 原生打开与可见内容抽查仍作为原始值和来源证据保留。
