# S1 原生样本 v1

这些文件由 `node scripts/prepare-s1-fixtures.mjs` 首次从固定人工预期生成。经 Word 打开检查发现两份 DOCX 均因 `word/document.xml` 的 relationship 前缀 `r` 未声明而被拒绝打开；当前请使用[修正版样本目录](../native-r2-20261128/README.md)，不要将本目录用于宿主验收。原文件保留，不覆盖。

| 样本 | 用途与预期 |
| --- | --- |
| `bid-requirements.docx` | 正文来自 `../bid-requirements.txt`，另含表格及页眉／页脚哨兵；候选要求仍按 `../oracle.json` 的十行预期核对。只读正文扫描不应把页眉、页脚、表格之外的内容误报为已扫描。 |
| `format-case-complex.docx` | 前八段与 `../format-case.json` 一致；仅第 1–3 段应预览为 Heading 1–3。另含已有标题、自定义样式、原生列表、表格、页眉／页脚、分页、目录和交叉引用字段、批注及混合字符格式，供恢复后逐项比较。 |
| `merge-workbook-a.xlsx` | 工作表 `A-Q1` 和 `A-Q2` 各选其带表头范围，映射到 oracle 的 A 文件三条记录。列顺序不同、首零、文本电话、无效日期、逗号与字段内换行按原值保留。 |
| `merge-workbook-b.xlsx` | 工作表 `B-Q1` 和 `B-Q2` 各选其带表头范围，映射到 oracle 的 B 文件三条记录。需验证额外“部门”列及日期、金额保持原生输入值。 |
| `typed-values.xlsx` | 单独验证文本编号／电话、数值零、布尔值、Excel 日期和未计算的公式文本。公式不得执行或被当成普通安全文本导出。 |
| `error-cell.xlsx` | 含带公式的 `#DIV/0!` 错误缓存；导入必须明确拒绝并指出 `Errors!A2`。 |

以上夹具只建立可重复的输入，不表示任何宿主实测通过。Word/WPS 文字、Excel/WPS 表格分别使用隔离副本验收；输出文件使用新目录，打开后按 oracle 逐格／逐段核对。单位模板规格仍须有可核实的具体模板来源，不能把标题整理样本当成模板通过。

两份失败 DOCX 的原始 SHA-256：`bid-requirements.docx` 为 `869e2749a7f0061e42dfdf15f5ac5bf0a505955db6cfcbc80c55578c378d418f`，`format-case-complex.docx` 为 `fd988645e25c2a99f91377f65cbb3b5a556a24ecf13aec0184be39ff60be52f4`。文件打开失败属于夹具生成缺陷，不记作产品通过或失败。
