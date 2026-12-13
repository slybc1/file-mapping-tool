# AIX Shell 脚本使用指南

适用于 AIX 文件匹配与分类工具 v1.3.2。脚本通过 Java 读取 Excel、扫描目录并归档文件。目标服务器需要 Java 8 或更高版本。

## 1. 下载并摆放文件

下载 [v1.3.2 AIX Shell 部署包](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Java/downloads/v1.3.2/FileMappingTool-v1.3.2-AIX-Shell.zip)。解压后，将 `run-file-mapping.sh`、`file-mapping-aix.jar` 和 `mapping.conf` 放到 AIX 的同一个目录。可以先在本机解压，再用 SFTP 上传。传输时保留 JAR 的二进制内容和脚本的 Unix LF 换行。

下面以 `/data/file-mapping/test` 作为脚本目录。请自行放入 `map.xlsx` 和用于测试的附件。`test2` 是 `test1` 的子目录，脚本会一起扫描。`testresult` 是归档目录，可以提前建好。

```text
/data/file-mapping/
├── test/
│   ├── run-file-mapping.sh
│   ├── file-mapping-aix.jar
│   ├── mapping.conf
│   └── map.xlsx
├── test1/
│   ├── Report.pdf
│   └── test2/
│       └── Notes.txt
└── testresult/
```

将示例中的 `/data/file-mapping` 换成自己的测试根目录，用 AIX 终端进入脚本目录。每个命令框都是一条完整命令，可单独粘贴执行。

```sh
cd /data/file-mapping/test
```

```sh
ls -l run-file-mapping.sh file-mapping-aix.jar mapping.conf map.xlsx
```

运行账号需要读取脚本、JAR、配置、Excel 和源附件，并能遍历源目录。正式归档时，还需要向归档及报表目录写入，以及从源目录删除已成功归档的文件。使用 `sh` 调用时，脚本本身有读取权限即可。

## 2. 检查 Java 和 JAR

```sh
sh run-file-mapping.sh check
```

终端会显示实际调用的 Java、JAR 路径、Java 版本以及脚本配置的输入和输出路径。`1.8.0` 表示 Java 8。看到 `Java and JAR startup OK` 后，即可预检查 Excel 和附件。`check` 只检查启动，实际文件匹配由下一步完成。

若服务器装了多个版本，可在同一条命令中指定 Java 完整路径。下面是示例，请使用服务器上的实际路径。

```sh
JAVA_CMD=/usr/java8_64/bin/java sh run-file-mapping.sh check
```

若以后每次都要使用这个 Java，把路径填入 `mapping.conf` 的 `JAVA_CMD=` 即可。

## 3. 预检查，再正式归档

**先预检查。** 默认读取脚本旁的 `map.xlsx`，扫描 `../test1` 及其所有子目录。程序按完整文件名匹配，大小写和扩展名都要一致。Excel 第一行须为表头，默认读取第一张工作表，并优先使用 `STORED_FILE_NAME` 匹配。

```sh
sh run-file-mapping.sh preview
```

如果已在 Excel 中确认 R 列保存服务器上的文件名，可显式指定 R 列。

```sh
sh run-file-mapping.sh preview --file-column R
```

预检查只显示计数，源文件和报表目录在这一步保持原样。核对 `Scanned`（扫描文件）、`Matched`（匹配文件及表格行）、`Not found`（未找到）、`Invalid`（无效行）和 `Conflicts`（冲突行）。一个源文件可对应多行，所以 `Matched` 的文件数和行数可能不同。

**确认源目录、目标目录及匹配结果后，再正式执行。** 如果预检查使用了 `--file-column R`，正式执行也要带上它。下面的命令把结果写入当前目录，使用一个新的报表名称。

```sh
sh run-file-mapping.sh apply --file-column R --result batch01.xlsx
```

如果预检查用的是自动识别列，正式运行可使用以下命令。

```sh
sh run-file-mapping.sh apply --result batch01.xlsx
```

以上两条 `apply` 命令按实际情况选一条。日常自动识别列和自动命名报表时，只需运行 `sh run-file-mapping.sh apply`。`apply` 会重新扫描并归档，目标文件重名时会自动加 `_2`、`_3` 等序号。一个源文件需要交给多个目标目录时，各目录分别保存一份，全部保存成功后程序才删除源文件。同一源目录同一时间只运行一个任务。

## 4. 查看和交付结果

以上示例将附件存到 `/data/file-mapping/testresult`。输入表同时包含 `FILE_CREATE_DATETIME` 和 `GC_CTX_TYPE_CD` 时，归档目录按 `年份/业务类型/编号` 建立，例如 `testresult/2025/WO/1001/Report.pdf`。

| 文件 | 用途 |
| --- | --- |
| `batch01_mapping_table.xlsx` | 给最终用户查看的附件对照表。终端显示 `Mapping table:` 及文件路径。 |
| `batch01.xlsx` | 内部检查用，包含每行的匹配状态和失败原因。终端显示 `Result:` 及文件路径。 |
| `batch01_log.csv` | 内部操作日志，记录源和目标路径、状态及原因。终端显示 `Log:` 及文件路径。 |

用户对照表只有一张可筛选的 `Mapping Table` 工作表，表头固定为以下五列。

| 列名 | 含义 |
| --- | --- |
| 业务类型 | 业务类型代码，例如 `WO`、`PM`、`EQ`。 |
| 业务编号 | 工单号、PM 资产号或设备号等业务编号。 |
| 附件原名 | 文件上传前的名称，缺失时按可用的原名字段补充。 |
| 服务器文件名 | 数据库记录的存储名称。归档时因重名追加的编号可在操作日志的目标路径中核对。 |
| 文件创建时间 | Excel 中的文件创建时间，Db2 时间文本保留原有格式和小数秒。 |

用户表按输入顺序保留重复、未找到和无效记录。要确认某一行是否成功归档，请查看内部结果的 `Mapping Status`。省略 `--result` 时，报表默认写到输入 Excel 旁，名称带本次时间戳。若输入 Excel 位于源目录中，报表写到归档目录。

## 5. 自定义配置与命令参数

部署包附带的 `mapping.conf` 如下。保留默认目录结构时，可以直接使用。

```text
JAVA_CMD=
EXCEL=map.xlsx
SOURCE=../test1
TARGET=../testresult
```

- 每行写一个 `名称=值`，等号两侧紧贴名称和值。带空格的路径直接写在等号后。空行和以 `#` 开头的整行可用于分隔或注释。
- 配置文件按字面读取。填写实际路径或相对路径，引号、`~`、`$JAVA_HOME` 等字符会按原样处理。`EXCEL`、`SOURCE`、`TARGET` 的相对路径以脚本目录为起点。
- `JAVA_CMD` 可以留空。Java 查找顺序为同一条命令中指定的 `JAVA_CMD`、配置中的 `JAVA_CMD`、`$JAVA_HOME/bin/java`、`PATH` 中的 `java`。在配置中指定 Java 时，填写一个可执行文件的绝对路径。
- 命令行参数优先于对应配置。命令行相对路径以终端当前目录为起点，带空格的参数用双引号包住。结果位置必须在源目录之外，且应选择一个尚未使用的文件名。

临时指定工作簿、源目录、目标目录、工作表和匹配列时，可以参考以下命令。正式执行时沿用相同的路径和列，将 `preview` 换成 `apply`。

```sh
sh run-file-mapping.sh preview --excel "/data/file-mapping/test/Batch A.xlsx" --source /data/file-mapping/test1 --target /data/file-mapping/testresult --sheet "Export" --file-column STORED_FILE_NAME
```

## 6. 排查常见问题

| 现象 | 检查方式 |
| --- | --- |
| `Java not found`、`Cannot run` 或版本低于 Java 8 | 确认可用的 Java 可执行文件及权限，再用正确路径设置 `JAVA_CMD`，重新运行 `check`。 |
| 提示找不到或无法读取 JAR | 将名为 `file-mapping-aix.jar` 的新版 JAR 放到脚本旁，并检查读取权限。 |
| `Invalid setting in .../mapping.conf` | 检查每行是否以支持的四个键之一开头。变量名之前、名称和等号之间都不加空格。 |
| 找不到 Excel、源目录或工作表 | 先运行 `check` 核对路径，再核对 `--sheet` 的拼写。使用预检查验证文件和表格确实可读。 |
| 扫到了文件，但匹配数为零 | 检查预检查读取的是哪张表和哪一列。打开 Excel 核对 `STORED_FILE_NAME` 或 R 列里的完整文件名、大小写和扩展名。 |
| 提示输出文件已存在 | 用新的 `--result` 文件名重新执行。归档前程序会检查旧报表，保留已有表格。 |
| 部分失败或运行中断 | 先核对内部结果 Excel、CSV 和当前源目录，再决定重跑范围。重跑可能产生新的编号副本。 |

命令结束后，立即在同一终端执行 `echo $?` 查看退出码。`0` 表示执行成功，未找到的附件仍会标记为 `Not found`。`1` 表示运行出错或正式执行中存在失败、冲突行。`2` 表示选项或配置无效。需要查看帮助时运行以下命令。完整匹配规则也可查阅随包的 [README.md](README.md)。

```sh
sh run-file-mapping.sh --help
```
