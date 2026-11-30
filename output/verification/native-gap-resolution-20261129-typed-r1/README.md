# typed XLSX 真实导出与日期显示修复（2026-11-29，Asia/Shanghai）

## 执行范围

仅操作隔离的 `OfficeHelper-Sample.xlsx` 开发任务窗格及隔离输出；没有打开、改写或保存个人工作文件。本轮 Excel 观察与独立 ZIP/XML 核验分别登记，不替代 WPS 或其他边界流程。

开发入口为 `https://localhost:3443/?host=office`。首次打开隔离样本出现“开发过程中插入的加载项仅在 Visual Studio 中调试时可用”的旧进程入口错误；正常启动新的 Excel 窗口后，从明确路径打开相同隔离样本，任务窗格恢复连接。没有重装、改注册、改信任或改安全设置；该恢复不证明旧进程错误的根因。

## 真实流程及修复前结果

在 Excel 开发任务窗格的“批量合并与数据检查”中，选择 `output/s1-boundary-r3-limits-20261129/boundary-typed.xlsx`，读取 `Typed Boundary!C4:H7`，保留 ID／Phone／Count／Active／Created／Formula 六列映射并加入独立批次。界面显示 1 来源范围、3 数据行、6 业务列、3 个公式风险单元格；CSV 下载暂停，XLSX 保留文本类型。

点击实际“下载合并结果 XLSX”后，浏览器下载列表新增 `C:\Users\user\Downloads\合并结果 (3).xlsx`。其相同字节副本为本目录 `Excel-typed-real-download.xlsx`，9,623 bytes，SHA-256：

`f769e9482c4d8ed5353d52c92f6ac1e5a081474ca5a40f47f4763e20970e4c91`

独立 ZIP/XML 对照 `oracle.json.typed`：A1:J4 的 40/40 单元格值与类型一致，0 差异，所有工作表公式节点为 0。E2:E4 的完整日期时间值正确，但引用短日期 `numFmtId=14`。在 Excel 独立打开该真实下载后，E2 网格显示 `2024/2/29`，选中 E2 的公式栏显示 `2024/2/29 12:34:56`，确认是可见格式隐藏了时间，日期值未丢失。该原始失败输出保留。

## 最小代码修复与自动验证

`src/features/sheet-batch/xlsx.ts` 的 Date 分支显式设置格式：整秒 `yyyy-mm-dd hh:mm:ss`，存在毫秒时 `yyyy-mm-dd hh:mm:ss.000`。不改变值、类型、风险文本处理或列宽逻辑。

`xlsx.test.ts` 新增整秒、午夜、`.007` 和 `23:59:59.999` 四个真实序列化／读取回归，检查值、类型、实际有效格式、显示文本及再次导入。修复前新增四例均失败，修复后本文件 12/12 通过；`npm run typecheck` 通过。毫秒边界目前只有自动证据，未在原生 Excel 中单独实测。

## 修复后的真实重新下载

在同一实际任务窗格再次点击下载，浏览器列表新增 `C:\Users\user\Downloads\合并结果 (4).xlsx`；没有修改或另存旧输出。副本为本目录 `Excel-typed-dateformat-fixed-real-download.xlsx`。两文件均为 9,620 bytes，SHA-256：

`45e47e4bb43492ee72ab12b2349533d67e9fb9694a46205530788c7831124579`

独立核验见 [fixed-static-check.json](fixed-static-check.json)：40/40 值和类型一致；28 文本、6 数字、3 布尔、3 日期；来源行 5／6／7 正确，隐藏源行 6 未漏；F4 的真实 U+0009 前导 TAB 原样保留；公式节点 0。E2:E4 的 `s=1` 均实际指向 `numFmtId=60`、格式 `yyyy-mm-dd hh:mm:ss`、`applyNumberFormat=1`，不是只有未使用的格式声明。

## Excel 原生独立复开

从 Excel“打开”对话框输入修复后真实下载的完整路径，独立打开窗口 `合并结果 (4) - Excel`，没有使用系统默认关联启动 WPS，没有编辑或保存该输出。

- 工作表 `合并结果`，表头和三条记录可见；ID `00042/00043/00044`、Phone 前导零、数字 `0/-2/1` 和布尔 `FALSE/TRUE/FALSE` 可见。
- E2:E4 网格直接完整显示 `2024-02-29 12:34:56`、`2026-11-28 07:08:09`、`2024-03-01 00:00:00`，不再只显示日期。
- 公式样文本在网格保持文字；逐字内容、前导 TAB 和无公式节点以独立文件核验为准。
- 名称框定位 `J2:J4` 后，右侧四来源列可见：`boundary-typed.xlsx`、`Typed Boundary`、`C4:H7`、原始记录号 `5/6/7`；状态栏计数 3、求和 18。

以上是本轮直接 Computer Use 观察，截图由工具在会话内展示，未另存 PNG。文件层逐格核验与原生可见观察共同构成该 typed 样本的 Excel 局部证据。

## 验收边界

本轮关闭了“该 typed 样本缺真实下载／Excel 复开”与“导出日期时间可见格式”两处局部缺口；不关闭跨宿主 S1-MERGE-02／03 或 S1-DATA 业务组。WPS、纯空白清洗、映射拒绝与限额、RECORDS 其余样本、BID、复杂文档保护及单位模板仍按验收登记保留未完成。后续三编码真实 CSV/TSV 补验另见 [delimited 专项](../native-gap-resolution-20261129-delimited-r1/README.md)，其中 CSV 旧向导兼容失败与现代类型推断限制没有记为无损通过。
