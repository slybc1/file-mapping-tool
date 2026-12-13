# AIX 文件匹配与分类工具 v1.3.2

工具读取一张 Excel 映射表，在指定的源目录和所有子目录中查找附件，按年份、业务类型和编号归档。两种运行方式共用同一个 Java 8 兼容的 JAR。**同一批附件只选择一种方式执行。**

| 我想做什么 | 从哪里开始 |
| --- | --- |
| 直接运行 JAR，在每条命令中指定路径 | [Java JAR 详细指南](JAR-Guide.md) |
| 把常用路径写入配置文件，用短命令执行 | [Shell Script 详细指南](Shell-Guide.md) |
| 下载程序、对照版本号 | [v1.3.2 下载目录](https://github.com/slybc1/file-mapping-tool/tree/main/AIX-Java/downloads/v1.3.2) |

先运行只读预检查，再核对匹配数、未找到数、无效行和冲突行。Java 的 `--apply` 和 Shell 的 `apply` 都会重新扫描并移动已匹配的附件。运行账号要能读输入、写目标和报表，并能删除已归档的源文件。目标目录和报表目录放在源目录之外。

## 一次归档示例

假设 `map.xlsx` 第一张工作表有以下两条记录，第一行是列名。示例中的编号特意采用不同的值，便于核对文件夹名称和业务用户看到的编号。

| GC_CTX_TYPE_CD | BUSINESS_NUMBER | CTX_ID | ORIGINAL_FILE_NAME | STORED_FILE_NAME | FILE_CREATE_DATETIME |
| --- | --- | --- | --- | --- | --- |
| WO | WO-001 | 1001 | Report.pdf | a01.pdf | 2025-01-01 08:00:00 |
| PM | PM-002 | 1002 | Notes.txt | b02.txt | 2026-02-01 09:15:00 |

如果源目录中有 `a01.pdf` 和 `test2/b02.txt`，预检查应显示匹配 2 个文件、2 行和 2 个目标文件夹。正式执行后，归档目录如下。

```text
testresult/
├── 2025/WO/1001/a01.pdf
└── 2026/PM/1002/b02.txt
```

在用户表中，业务编号分别为 `WO-001` 和 `PM-002`。在结果工作簿中查看每行是否归档成功，在 CSV 操作日志中查找最终文件路径。

## 正式执行后的三份文件

指定 `--result /data/file-mapping/reports/batch01.xlsx` 时，以下文件都位于 `/data/file-mapping/reports`。

| 终端提示 | 文件 | 用途 |
| --- | --- | --- |
| `Mapping table:` | `batch01_mapping_table.xlsx` | 发给业务用户的五列附件对照表 |
| `Result:` | `batch01.xlsx` | 内部核对每条记录的 `Mapping Status` 和 `Failure Reason` |
| `Log:` | `batch01_log.csv` | 内部追踪源路径、实际目标路径、操作状态和错误原因 |

省略 `--result` 时，程序以 `file-mapping-result-YYYYMMDD-HHMMSS-SSS` 为文件名前缀，默认保存在输入表旁。输入表位于源目录内时，三份文件保存到目标目录。结果表保留原工作表及单元格显示值，格式和公式保留在原始工作簿中。每次执行请使用新的结果文件名。

## 用户版 Mapping Table

正式执行会从选定的输入工作表自动生成独立文件，例如 `batch01.xlsx` 对应 `batch01_mapping_table.xlsx`。向用户提供这一份即可。工作簿只有一张 `Mapping Table` 工作表，首行可筛选，固定输出五列。

| 用户看到的列 | 数据来源 |
| --- | --- |
| 业务类型 | `GC_CTX_TYPE_CD`，例如工单、PM 资产或设备对应的类型代码。 |
| 业务编号 | `BUSINESS_NUMBER`，例如工单号、PM 资产号或设备号。旧表缺少整列时使用归档编号列。 |
| 附件原名 | `ORIGINAL_FILE_NAME`，为空时依次取 `UPLOADED_FILE_NAME`、`DISPLAY_FILE_NAME`、`FILE_NAME`。 |
| 服务器文件名 | `STORED_FILE_NAME`。旧表缺少整列时使用匹配文件名列。 |
| 文件创建时间 | `FILE_CREATE_DATETIME`，保留 Db2 时间戳文本及小数秒。 |

程序按表头找列，按输入顺序保留重复记录和未匹配、无效的记录，跳过五项都为空的行。导出的名称是数据库记录的名称，归档重名产生的 `_2`、`_3` 后缀仅体现在实际目标路径与内部日志中。结果 Excel 和 CSV 供内部核对执行情况。若用户表已存在，程序会在移动附件前停止，请换一个新的 `--result` 文件名。

## Excel 和归档规则

- 输入为 `.xlsx`，第一行为表头。默认使用第一张工作表，可用 `--sheet "Data"` 指定。
- 文件名列优先使用 `STORED_FILE_NAME`，也支持 `File Name`、`FILE_NAME`、`FILENAME`、`附件名称` 等表头。使用 `--file-column STORED_FILE_NAME` 或 `--file-column R` 可手动指定。
- `FILE_CREATE_DATETIME` 与 `GC_CTX_TYPE_CD` 同时存在时，程序自动按 `年份/业务类型/编号` 归档。日期支持 Excel 日期、如 `2025-12-31 23:59:59` 的日期文本，以及如 `2025-02-07-08.09.10.123456` 的 Db2 导出格式。类型取自表格，支持 `PM`、`WO`、`EQ` 等值。
- 分组表优先使用 `CTX_ID`。缺少该列时，可用 `--id-column WO_NO` 指定编号列，或让程序识别常见表头，例如 `WO_NO`、`Work Order Number` 或 `编号`。两个分类列都缺少时采用旧表的单层编号目录。只缺一个分类列时，预检查会提示缺少的表头。
- 同一年、同一类型、同一编号只建一个文件夹。该编号的不同附件归入同一目录。在其他年份或业务类型出现的相同编号会各自归档。
- 默认扫描源目录及所有子目录，跳过符号链接。按完整文件名和扩展名匹配，严格区分大小写。不同位置同名的源文件都会保留，目标重名按 `_2`、`_3` 编号。
- 同一附件名要归入多个目录时，每个目录获得独立副本。全部分发成功后，程序才移除源附件。

## 核对结果与重试

| 结果状态 | 含义与处理 |
| --- | --- |
| `Mapped` | 对应附件已归档。实际文件名以 CSV 中的目标路径为准。 |
| `Not found` | 检查完整文件名、扩展名、大小写和源目录。 |
| `Move failed` | 查看原因列。常见原因有无效日期、编号为空、权限不足或无法删除源文件。 |
| `Mapping conflict` | 不同分类仅大小写有别，目标文件夹可能冲突。核对类型和编号。 |

同一源目录一次只运行一个任务。对照表来自输入记录，生成时间早于实际移动。请结合终端退出码和内部结果表判断本批是否完成。出现部分失败或运行中断时，先对照 CSV 核实已写入的目标和剩余的源文件，再对待处理记录重新预检查。直接重跑整批可能产生带编号的重复副本。

| 退出码 | 含义 |
| --- | --- |
| `0` | 执行成功。未找到的附件标记为 `Not found`。 |
| `1` | 程序出错，或正式执行中存在 `Move failed`、`Mapping conflict` 的行。请检查终端输出和已生成的日志。 |
| `2` | 命令参数无效。可运行 `--help` 查看用法。 |

该版本以 Java 8 为兼容基线。正式归档前，请在实际 AIX 服务器上用测试目录验证预检查、归档、结果表和日志。

## 从源码构建

在装有 JDK 和 Maven 的开发机上，从仓库根目录运行 `mvn -f AIX-Java/pom.xml clean package`。构建产物为 `AIX-Java/target/file-mapping-aix.jar`。
