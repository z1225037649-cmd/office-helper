# 清洗变更 CSV 归档：独立只读复核 R1

**本轮归档内容复核 16/16 通过，退出码为 0。** 本轮使用新增的参数化脚本，完整解析 50,001 条原始记录与 100,002 条变更记录，未抽样。执行时间为 2026-11-29 17:09:47.387–17:09:47.688 UTC（Asia/Shanghai：2026-11-30 01:09:47.387–01:09:47.688），详见 [command.json](command.json) 与 [readonly-check.json](readonly-check.json)。

- 输入为原始 [cleaning-log-100002.csv](../acceptance-resume-20261129-r1/cleaning-log-100002.csv)、[limit-cleaning-log.csv](../../s1-boundary-r3-limits-20261129/limit-cleaning-log.csv) 和对应 [identities.json](../../s1-boundary-r3-limits-20261129/identities.json)。归档 CSV 含 UTF-8 BOM，表头外有 100,002 条数据记录，共 100,003 条逻辑记录。
- [verify_cleaning_csv_readonly.py](verify_cleaning_csv_readonly.py) 仅使用 Python 标准库，以 `csv.reader(strict=True)` 全量检查原始两列、导出八列表头、记录数量、每条记录的列数、值与先后顺序；并核对原始 CSV／fixture 的字节数和 SHA-256、fixture 清单中唯一对应条目的身份，以及各输入与脚本在执行前后的字节身份和修改时间。
- 脚本只读输入并向标准输出打印 JSON，不读取 Downloads，不调用产品代码或 Office UI，不写文件。本轮外层采集器只在新证据目录写入命令、标准输出和标准错误。命令退出码为 0，[stderr.log](stderr.log) 为 0 字节。
- 在独立临时副本上另做两项负例：将一处 `Name` 改为 `Namo`，以及删除末尾一整条数据记录。两者均以退出码 1 拒绝，分别命中身份与逐行值核验、身份与记录数核验；详情在命令记录的 `negativeChecks`。临时副本已删除，原始归档、fixture、identities、历史脚本和历史报告的原始字节均未改动。

从仓库根目录可使用安装好的 Python 3 重放归档内容复核：

```powershell
python output/verification/acceptance-cleaning-csv-readonly-20261130-r1/verify_cleaning_csv_readonly.py --csv output/verification/acceptance-resume-20261129-r1/cleaning-log-100002.csv --fixture output/s1-boundary-r3-limits-20261129/limit-cleaning-log.csv --identities output/s1-boundary-r3-limits-20261129/identities.json
```

本次实际使用的 Python 路径和参数保存在命令记录中。后续运行的时间、绝对路径和文件修改时间可能不同，应检查退出码及 `passed`／`checks`，无需让整份 JSON 与本轮逐字节相同。

本轮新增文件的独立原始字节身份如下：

| 文件                              | 字节  | SHA-256                                                            |
| --------------------------------- | ----: | ------------------------------------------------------------------ |
| `verify_cleaning_csv_readonly.py`   | 7,249 | `a98db7dad4a839914461f45c8a4d4588866e84234abc72017f18d6f6b77f1f7f` |
| `command.json`                    | 2,696 | `0b7b15f8df9401afff4e7cb3965483c53b1380eafb3c2d7c74f28bdfc5086351` |
| `readonly-check.json`             | 4,669 | `030577d7846c0434e3d27c0bf55e6bdfb2c912dd8be0c3194d33f3f6c5581eff` |
| `stderr.log`                      |     0 | `e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855` |

原归档 CSV 为 6,778,014 字节，SHA-256 为 `d173082b5961729276d3287e77826900930fee50532c819a7f4ab953c80fbbab`；原始 fixture 为 400,018 字节，SHA-256 为 `06dcf387b121e61b847f136839c47bc1580a0b41257df2cfe0e27594bf817779`。完整输入身份见本轮原始 JSON。

历史 [verify_cleaning_log.py](../acceptance-resume-20261129-r1/verify_cleaning_log.py) 仍依赖外部 `C:\Users\user\Downloads\批量清洗变更记录 (1).csv`，运行时可能创建归档且会写历史报告；本轮未执行它。历史 [cleaning-log-independent-check.json](../acceptance-resume-20261129-r1/cleaning-log-independent-check.json) 的 34/34 保留为原观察，本轮 16/16 是新增的归档内容复核，不替换或追认该历史执行。本轮未重新验收原生 UI、候选交付包或 Word 首次预览→首次确认。
