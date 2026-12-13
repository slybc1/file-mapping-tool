# AIX 上直接运行文件匹配工具 JAR（v1.3.2）

在 AIX 终端用 Java 8 或更高版本运行。JAR 已包含 Excel 读写依赖，直接启动时无需准备 Shell 脚本或配置文件。

## 1. 下载并放入测试目录

- 下载 JAR 后，将本地文件名改为 `file-mapping-aix.jar`。[下载 v1.3.2 JAR](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Java/downloads/v1.3.2/file-mapping-aix-v1.3.2.jar)
- 也可以下载 ZIP，解压后取出同名 JAR。[下载 v1.3.2 AIX Java 运行包](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Java/downloads/v1.3.2/FileMappingTool-v1.3.2-AIX-Java.zip)

以 `/data/file-mapping` 为例。将 JAR 和测试表 `map.xlsx` 上传到 `test`，把可移动的测试附件放进 `test1` 和它的子目录 `test2`。归档文件会放在同级的 `testresult` 中。JAR 和 Excel 请用二进制方式传输。

```text
/data/file-mapping/
├── test/
│   ├── file-mapping-aix.jar
│   └── map.xlsx
├── test1/
│   └── test2/
│       └── Report.pdf
└── testresult/
```

运行账号需要能读取 JAR、Excel 和源目录内的文件，并能进入各级目录。正式归档还需要能写入目标目录和报表目录，以及删除已归档的源文件。目标和报表须放在源目录之外。

## 2. 检查 Java 和 JAR

以下每个命令框都是一条完整命令。将示例中的 `/data/file-mapping` 换成自己的测试根目录。先在终端进入 `test` 目录，后续示例都从这里运行。

```sh
cd /data/file-mapping/test
```

```sh
java -version
```

```sh
java -jar file-mapping-aix.jar --help
```

版本号中的 `1.8.0` 代表 Java 8。帮助信息中应包含 `Usage: java -jar file-mapping-aix.jar` 和 `mapping table`。若只看到旧版帮助，请核对刚上传的 JAR 名称和当前目录。

如果系统中的 `java` 指向旧版本，可改用服务器上已安装的 Java 的绝对路径，例如 `/usr/java8_64/bin/java`。后续命令也使用这一实际路径。

```sh
/usr/java8_64/bin/java -jar file-mapping-aix.jar --help
```

## 3. 先预检查，再正式归档

输入文件使用 `.xlsx`，第一行是表头。默认读取第一张工作表，优先用 `STORED_FILE_NAME` 匹配服务器上的文件名。源目录及其子目录都会扫描。

例如，测试表可填一行如下。与示例目录中的 `Report.pdf` 匹配后，文件将归档到 `testresult/2025/WO/1001/Report.pdf`。

| `GC_CTX_TYPE_CD` | `CTX_ID` | `BUSINESS_NUMBER` | `ORIGINAL_FILE_NAME` | `STORED_FILE_NAME` | `FILE_CREATE_DATETIME` |
| --- | --- | --- | --- | --- | --- |
| `WO` | `1001` | `WO-1001` | `检查报告.pdf` | `Report.pdf` | `2025-02-07-08.09.10.123456` |

先运行预检查。它在终端显示匹配结果，附件和报表目录此时保持原状。

```sh
java -jar file-mapping-aix.jar --excel map.xlsx --source ../test1 --target ../testresult --result batch01.xlsx
```

核对 `Matched` 的文件数和行数、`Not found` 的未找到行数、`Invalid` 的无效行数，以及 `Conflicts` 的冲突行数。同一个附件在表中出现多次时，附件数和行数可能不同。

**核对结果后，再使用相同的路径和选项加上 `--apply`。** 程序会重新扫描并实际归档。一个源文件对应多个目标时，各目录分别保存一份，全部写入成功后才从源目录移除该文件。存在无效行或未找到的行时，程序仍会处理其他有效记录。

```sh
java -jar file-mapping-aix.jar --excel map.xlsx --source ../test1 --target ../testresult --result batch01.xlsx --apply
```

### 指定文件名列或工作表

如果服务器文件名在 R 列，可以用列字母指定。也可以把 `R` 换成真实表头，例如 `STORED_FILE_NAME`。下面是预检查命令。

```sh
java -jar file-mapping-aix.jar --excel map.xlsx --source ../test1 --target ../testresult --result batch01.xlsx --file-column R
```

确认 R 列预检查结果后，正式执行这一条。

```sh
java -jar file-mapping-aix.jar --excel map.xlsx --source ../test1 --target ../testresult --result batch01.xlsx --file-column R --apply
```

如果数据在名为 `Export Data` 的工作表，使用 `--sheet`。含空格的工作表名或路径用双引号括起。

```sh
java -jar file-mapping-aix.jar --excel map.xlsx --source ../test1 --target ../testresult --result batch01.xlsx --sheet "Export Data" --file-column R
```

使用哪条预检查命令，就在同一条命令末尾加 `--apply` 执行。例如，上一个命令对应的正式归档命令如下。每组示例任选一种执行，并为每次正式运行使用新的结果文件名。

```sh
java -jar file-mapping-aix.jar --excel map.xlsx --source ../test1 --target ../testresult --result batch01.xlsx --sheet "Export Data" --file-column R --apply
```

## 4. 查看三份输出

示例中的 `--result batch01.xlsx` 会将三份报表写到当前 `test` 目录。终端会显示各文件的实际路径。

| 终端标签 | 文件 | 用途 |
| --- | --- | --- |
| `Mapping table:` | `batch01_mapping_table.xlsx` | 提供给业务用户的五列对照表。只有一张 `Mapping Table` 工作表，首行可筛选。 |
| `Result:` | `batch01.xlsx` | 内部逐行核对。保留原工作簿各工作表和单元格显示值，在匹配工作表末尾追加 `Mapping Status` 和 `Failure Reason`。 |
| `Log:` | `batch01_log.csv` | 内部核对实际归档操作、源路径、目标路径和失败原因。 |

用户版对照表固定包含以下五列，按输入顺序保留重复、未匹配或无效的记录。五项均为空的行会跳过。

| 输出列 | 来源 |
| --- | --- |
| 业务类型 | `GC_CTX_TYPE_CD` |
| 业务编号 | `BUSINESS_NUMBER`，没有该列时使用归档编号列。 |
| 附件原名 | 依次取 `ORIGINAL_FILE_NAME`、`UPLOADED_FILE_NAME`、`DISPLAY_FILE_NAME`、`FILE_NAME` 中第一个非空值。 |
| 服务器文件名 | `STORED_FILE_NAME`，没有该列时使用实际匹配列。 |
| 文件创建时间 | `FILE_CREATE_DATETIME`。Db2 时间戳文本及小数秒会保留。 |

实际归档因重名添加的 `_2`、`_3` 后缀可在内部日志的目标路径中查看。原始 Excel 保留公式与格式。若省略 `--result`，程序会自动生成带时间戳的文件名，通常写到输入表旁。输入表在源目录内时，报表会写入目标目录。

## 5. 检查结果与退出码

Java 命令结束后，立即在同一个终端运行以下命令查看退出码。

```sh
echo $?
```

| 退出码 | 处理方式 |
| --- | --- |
| `0` | 命令正常完成。正式归档仍可能有 `Not found` 行，可在结果表中筛选核对。 |
| `1` | 程序或文件操作出错，或者正式归档存在 `Move failed` 或 `Mapping conflict` 的行。查看终端错误和已经生成的内部报表。 |
| `2` | 参数或表头选择有误。先查看错误提示，再调整路径、工作表或列选项，重新预检查。 |

- `Not found`。核对服务器上的文件名和扩展名，包括大小写。例如表中填 `Report.pdf`，目录中只有 `report.PDF` 时会标记为未找到。
- `Mapping conflict`。同一年出现 `WO` 和 `wo` 这样的不同类型写法可能造成目录冲突。先核对业务数据，再修正表格并重新预检查。
- `Move failed`。检查结果表中的原因。例如创建时间有误、无法写入目标目录或无法删除源文件。中断或部分失败后，先核对源目录、目标目录和 CSV，再决定如何重试。
- 报表已存在。将 `--result` 改成未使用的新文件名，再重新预检查和执行。归档时保留已有的同名目标附件，并用 `_2`、`_3` 等编号保存新文件。

如出现 `Could not detect a column`，先按终端提示指定列。文件名可用 `--file-column R`，编号可用 `--id-column WO_NO`。当日期、类型和 `CTX_ID` 三列同时存在时，程序优先用 `CTX_ID` 建目录，用户表中的业务编号优先来自 `BUSINESS_NUMBER`。

完整归档规则见 [README.md](README.md)。如需保存常用路径，请参阅 [Shell Script 指南](Shell-Guide.md)。
