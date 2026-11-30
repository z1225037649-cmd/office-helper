# S1 边界限额夹具静态身份复核（2026-11-29，Asia/Shanghai）

- 隔离目录：`output/s1-boundary-r3-limits-20261129/`
- `identities.json` 声明 38 项；逐项实际文件大小与 SHA-256 核对 **38/38 通过，0 mismatch**。
- `limit-file-size.csv` 实际大小为 **10,485,761 bytes**。
- `limit-total-size-1.csv` 至 `limit-total-size-6.csv` 共 6 个文件，各 **9,437,184 bytes**，合计 **56,623,104 bytes**。
- `identities.json` 的 `hostUiStatus` 为 `not-run`。

本记录只证明隔离夹具身份与大小静态一致；尚未进行 Excel 或 WPS 原生限额操作，因此单文件、总量、行列、输出单元格及文件数限额场景仍为 **not-run**，不能记为宿主通过。
