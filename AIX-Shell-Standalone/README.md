# AIX 独立 Shell v1.7 使用说明

[下载 v1.7 压缩包](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.7/FileMappingTool-v1.7-AIX-Shell-Standalone.zip) · [脚本](file-mapping.sh) · [配置模板](mapping.config) · [纯文字版](使用说明.txt)

**只想检查哪些文件能匹配？运行 `preview`，打开新生成的 Excel 就可以了。** 预览不修改原表，不移动附件，也不会生成正式归档结果或操作日志。

## 1. 准备文件

- **从 v1.6 升级**　等旧任务结束，替换 `file-mapping.sh` 即可。保留原表、日志和自己的 `mapping.config`。v1.7 沿用原配置，不要用压缩包里的示例路径覆盖实际路径。
- **从 v1.5 或 v1.5.1 升级**　保留原配置里的三个路径。可按下面的配置示例加上 `TEMP_DIR` 和 `HEARTBEAT_SECONDS` 两行。
- **第一次使用**　解压 ZIP，先用几份附件的副本测试。假设下面三个文件夹在同一个目录下。

| 文件夹 | 放什么 |
| --- | --- |
| `Test` | `file-mapping.sh`、`mapping.config` 和原表 `map.xlsx` |
| `test1` | 待整理的附件。脚本也会查找所有子文件夹。 |
| `testresult` | 正式归档后接收附件的文件夹。 |

下面是 `mapping.config` 的默认内容。**这五行写在配置文件里，不要当作命令执行。**

```text
EXCEL=map.xlsx
SOURCE=../test1
TARGET=../testresult
TEMP_DIR=.
HEARTBEAT_SECONDS=30
```

`EXCEL` 是原表，`SOURCE` 是待整理目录，`TARGET` 是接收目录。按实际路径修改等号右边，不要加引号。配置文件中的 `.` 表示脚本所在目录，`../` 表示上一级。也可以写完整路径，例如 `SOURCE=/data/attachments`。

目标目录、临时目录和预览报表都要放在源目录外面。建议把原表也放在外面。仅有旧配置 `mapping.conf` 时仍可使用。两个配置文件都存在时，脚本优先读取 `mapping.config`。

## 2. 进入脚本目录，先自检

以下命令一次只运行一行，等它结束再继续。把示例中的 `/data/Test` 换成自己的脚本目录，注意大小写。

```sh
cd /data/Test
```

```sh
sh file-mapping.sh check
```

核对版本为 `v1.7`，确认 `Excel/CSV`、`Source`、`Target`、`Temp root` 路径正确，看到 `Check passed.` 再继续。自检只使用临时样例，下一步预览才会读取原表并查找附件。

- 读取 Excel 需要 `unzip: OK`，生成 Excel 需要 `zip: OK`。
- 如果缺少 `unzip`，先把要处理的工作表另存为 UTF-8 逗号分隔文件 `map.csv`，再把配置第一行改成 `EXCEL=map.csv`。
- 服务器同时具备这两个命令时，确认自检显示 `Preview workbook (2 worksheets): OK`，说明两张预览表都已通过样例写入和回读测试。
- 自检失败时，先保留从第一行错误开始的完整提示，暂停后续操作。

## 3. 生成预览 Excel

```sh
sh file-mapping.sh preview
```

等到 `Preview finished. No files were moved.` 出现，找到终端中 `Preview report:` 后面的完整路径。默认在原表旁生成一份 `file-mapping-preview-时间-进程号.xlsx`。把这个文件下载到电脑，用 Excel 打开。

如果想指定保存位置，或原表放在源目录内，改用下面的命令。请换成源目录外的可写路径和一个新文件名。

```sh
sh file-mapping.sh preview --result /data/Test/review.xlsx
```

已有同名文件时请换个名字，例如 `review02.xlsx`。未安装 `zip` 时，默认预览会生成两份 UTF-8 CSV。也可以主动选择 CSV。

```sh
sh file-mapping.sh preview --result review.csv
```

这条命令会生成 `review.csv` 和 `review_source_files.csv`，依次对应下面两张工作表。命令行中的相对路径从当前目录算起。

## 4. 打开 Excel，筛选需要检查的记录

### 第一张表 Mapping Preview　从原表找问题

每行对应原表的一条记录，按原顺序排列，跳过空白行。点击 **B 列 Status** 的筛选箭头，先选 `Invalid`，看 **C 列 Remark** 的原因，再按 **A 列 Excel Row** 回到原表对应行检查。然后分别查看其余状态。

| B 列状态 | 含义 | 下一步 |
| --- | --- | --- |
| `Invalid` | 该行数据不符合要求 | 按 C 列提示检查编号、文件名、创建时间或业务类型。 |
| `Conflict` | 目标目录命名有冲突 | 检查业务类型或编号是否只差大小写。 |
| `Not found` | 没找到完全同名的附件 | 核对源目录与 D 列文件名，检查扩展名和大小写。 |
| `Matched` | 找到了可匹配的附件 | 核对 E 列文件数和 K 列预计目录。此时附件仍在原处。 |

| 列 | 英文表头 | 用途 |
| --- | --- | --- |
| A–C | Excel Row、Status、Remark | 原表行号、预览状态和说明 |
| D–E | Match File Name、Source Count | 实际拿来匹配的文件名、匹配到的源文件数 |
| F–H | Business Type、Business Number、Folder ID | 业务类型、业务编号、用来建目录的编号 |
| I–J | Original File Name、File Creation Time | 附件原名和创建时间 |
| K–L | Planned Folder、First Source Path | 预计归档目录和首个匹配文件的路径 |

如果 E 列大于 1，用 D 列文件名到下一张表筛选，查看全部来源。K 列是预计目录，正式归档还取决于当时的附件、权限和可用空间。

### 第二张表 Source Files　从文件夹找问题

每个扫描到的源文件占一行，包括子目录里的文件。点击 **A 列 Status** 的筛选箭头，选 `Unmatched` 查看没有匹配到有效原表记录的文件，选 `Matched` 查看已找到对应记录的文件。

| 列 | 英文表头 | 用途 |
| --- | --- | --- |
| A–C | Status、File Name、Source Path | 匹配状态、完整文件名和实际路径 |
| D–F | Matching Rows、Destination Folders、Remark | 匹配的原表行数、涉及的目标目录数和说明 |

例如原表一行填写了 `a01.pdf`，两个子目录里各有一个同名文件。第一张表中这行的 `Source Count` 为 2，第二张表里会看到两条不同路径。反过来，同一个文件也可以对应原表多行。因此匹配文件数与匹配行数可能不同。

**发现问题时，请修改原表、配置或源文件，再重新预览。** 编辑预览 Excel 不会改变下一次匹配。预览表包含服务器路径，请留给核对人员。只想检查就到这里结束。

## 5. 确认后再正式移动

只有准备移动附件时，才运行下面这行。程序会重新读取原表和扫描源目录。归档前如果表格或附件有变化，请先重新预览。

```sh
sh file-mapping.sh apply
```

看到 `Archive finished.` 后，核对 `Rows` 汇总和目标目录。成功归档的附件会离开源目录。一个附件对应多个目标时分别保存，同一目标目录下重名时自动编号，避免覆盖。不要把已归档的文件放回去重复运行。

- **交给业务用户**　文件名含 `_mapping_table` 的表，前五列为业务类型、业务编号、原附件名、服务器文件名和创建时间。F 列 `remark` 成功时写 `mapped`，其余写明原因。
- **管理员保留**　内部结果表、原表和该批次的 `_log.csv` 操作日志。操作日志列出文件的实际去向。

## 大表、后台运行和中断

### 临时空间与进度

`TEMP_DIR` 要选已有且可写的目录。若脚本在 NAS 上，`TEMP_DIR=.` 会在脚本目录下创建本次任务的临时文件夹。解压、排序和生成报表都需要空间，请给临时目录与报表目录留足空间。正常退出会清理本次任务的临时文件。

选择临时目录时，命令行 `--temp-dir` 优先，其次是配置文件 `TEMP_DIR`、环境变量 `TMPDIR`，最后是脚本目录。只想在本次预览用已有的 `/data/work`，可运行下面这一行。

```sh
sh file-mapping.sh preview --temp-dir /data/work
```

`[Stage]` 表示进入新阶段。`[Running]` 默认每 30 秒显示时间、进程号和当前阶段。读取、校验和匹配时约每 10,000 行更新计数，归档时约每 100 个源文件更新计数。扫描和排序时可能只有阶段名。提醒只能说明进程仍在运行，不能保证存储或网络持续有进展。

`HEARTBEAT_SECONDS` 可以填 1 到 3600 的整数，不加前导零。填 `0` 只显示阶段变化。若回退到 v1.5 或 v1.5.1，请同时恢复该版本的配置。

### 可选的后台预览

长任务可在脚本目录用以下命令代替普通预览。不要同时启动两份任务。

```sh
nohup sh file-mapping.sh preview </dev/null >>preview-run.log 2>&1 &
```

重新登录后先进入脚本目录，再查看最后几行。上面的后台命令会向同一日志追加内容，注意查看最新一次的结果。

```sh
tail preview-run.log
```

后台预览可降低退出终端造成中断的风险。服务器重启、存储空间耗尽或网络故障仍可能中断任务。`preview-run.log` 是终端输出记录，包含路径，请妥善保管。

### 中断后怎么办

出现 `[Interrupted]` 表示进程收到了中断信号。强制终止或断电时可能没有提示。

- `preview` 中断后，确认旧进程已经结束，再用新文件名重新预览。
- `apply` 中断后，**不要直接重跑**。部分文件可能已经移走，也可能两边都有。请核对源目录、目标目录及 `_log.csv`，特别检查最后几条。程序不会自动回滚或断点续传。
- 如果残留临时目录或 `.file-mapping.lock`，先确认相关进程都已退出，再由管理员核对处理。不要清空整个临时目录。

### 附件已归档，只需补正式报表

确认归档已完成后，保留该批次的原表和 `_log.csv`。把命令里的 `map.xlsx` 和 `batch_log.csv` 换成实际文件名。如果原来指定了工作表或匹配列，沿用相同参数。

```sh
sh file-mapping.sh report --excel map.xlsx --log "batch_log.csv" --result recovered.xlsx
```

看到 `Reports rebuilt. No files were moved.` 后，打开 `recovered_mapping_table.xlsx`。另一份 `recovered.xlsx` 留给管理员。补表只用原表和操作日志，不扫描、不移动附件。不要用预览 Excel 或 `preview-run.log` 代替操作日志。日志中缺少转移记录的行，无法据此判断文件当前位置。

## 原表样例

第一行是表头，默认读取第一个工作表。按 `STORED_FILE_NAME` 完整文件名匹配，区分大小写，包含扩展名。年份取自 `FILE_CREATE_DATETIME`，业务类型取自 `GC_CTX_TYPE_CD`，目录编号取自 `CTX_ID`。用户表优先显示 `BUSINESS_NUMBER`，没有这一列时使用目录编号。

```csv
GC_CTX_TYPE_CD,BUSINESS_NUMBER,CTX_ID,ORIGINAL_FILE_NAME,STORED_FILE_NAME,FILE_CREATE_DATETIME
WO,WO-001,1001,Report.pdf,a01.pdf,2025-12-31 23:59:59
PM,PM-002,1002,Notes.txt,b02.txt,2026-01-01 00:00:00
```

在默认配置下，第一份文件预计归到 `testresult/2025/WO/1001/a01.pdf`，第二份文件预计归到 `testresult/2026/PM/1002/b02.txt`。
