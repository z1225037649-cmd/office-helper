# S1 边界夹具文件层与纯函数补验（2026-11-29，Asia/Shanghai）

命令：`npm exec -- vitest run tests/unit/prepare-s1-boundary-fixtures.test.mjs`

- 测试文件：1 passed
- 测试用例：8 passed
- 覆盖范围：非 A1 oracle、RECORDS 纯函数与清洗日志、typed XLSX 类型／公式文字、UTF-8／UTF-16BE／GB18030 分隔文件、固定拒绝输入／范围拒绝、夹具身份生成与防覆盖、可选大文件精确字节限额。
- 该补验为文件层／纯函数验证，不执行 Excel 或 WPS 原生 UI，因此不改变 `hostUiStatus=not-run`，也不关闭任何宿主验收缺口。
