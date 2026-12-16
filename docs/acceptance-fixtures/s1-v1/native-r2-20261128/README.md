# S1 原生样本修正版

本目录由修正后的 `node scripts/prepare-s1-fixtures.mjs native-r2-20261128` 生成。输出参数是新的独立目录；脚本拒绝覆盖已有目录或样本。DOCX 的 `word/document.xml` 在根节点声明 relationship 命名空间。Microsoft .NET XML 解析器确认两份 DOCX 的全部 XML／关系部件均格式良好；这项静态检查不代替 Word 实际打开和内容核对。

| 样本                       | 用途与预期                                                                                                                                                         | SHA-256                                                            |
| -------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------ |
| `bid-requirements.docx`    | 正文来自 `../bid-requirements.txt`，另含表格及页眉／页脚哨兵。                                                                                                     | `68919ff5d10815e31b57a29820378d7e34bceb1f13ed0ec1eb1d80f9fafe1101` |
| `format-case-complex.docx` | 前八段与 `../format-case.json` 一致；前 3 段应预览为 Heading 1–3。另含已有标题、自定义样式、列表、表格、页眉／页脚、分页、目录与交叉引用字段、批注和混合字符格式。 | `f495789d663e27a0cb0400e19b35dbb3142e326b0115c7154dbd7b52dab78be2` |
| `merge-workbook-a.xlsx`    | A-Q1、A-Q2 两表及不同列序、前导零、文本电话、无效日期、逗号和字段内换行。                                                                                          | `bb43d21ea1619a065c15259dcb464c10c9952ae1f5932463c957403c70b74d69` |
| `merge-workbook-b.xlsx`    | B-Q1、B-Q2 两表，含额外“部门”列、空值、日期和文本金额。                                                                                                            | `364ae104ad5d5cea2f514c39e2b93b50cf9e45b6327b69e02278a61a44de6efb` |
| `typed-values.xlsx`        | 文本编号 `00042`／电话 `0013800000000`、数值零、布尔 TRUE、日期序列 `45351.85759259259`（实际 `2024-02-29 20:34:56`）及公式 `=C2+1`（缓存 1）。                    | `744cc6399f682f049d8a31ca1ed8c2d85d68843220b7150cfefffdce48730423` |
| `error-cell.xlsx`          | 含带公式的 `#DIV/0!` 错误缓存，预期指出 `Errors!A2` 并拒绝导入。                                                                                                   | `adbb12cd23225b645cf6de186e612078d91a133725fb33c46a26bfb8454a8d23` |

修正后的 DOCX 不会覆盖早先生成的 `native/` 样本。旧版 `format-case-complex.docx` 的 SHA-256 为 `fd988645e25c2a99f91377f65cbb3b5a556a24ecf13aec0184be39ff60be52f4`；其 `word/document.xml` 使用未声明的 `r` 前缀，Microsoft Word 拒绝打开。该失败是夹具生成错误，不是产品功能失败，旧文件仅作历史留存。

所有内容均为虚构隔离数据。分别在 Word／WPS 文字及 Excel／WPS 表格验收时使用新副本，并将新输出保存到不同文件名。文件创建和 XML 可解析不代表任何宿主或业务用例通过；用户单位的专用模板仍须单独提供并核验来源。本轮 Excel 固定样本的实际覆盖及剩余范围见[验证记录](../../../verification.md)、[验收登记](../../../phase1-acceptance-register.md)及[本轮证据](../../../../output/verification/s1-excel-batch-native-r2-20261128/README.md)；本表仅记录夹具身份与预期。
