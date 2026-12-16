# AIX 独立 Shell v1.6 使用说明

[下载 ZIP](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.6/FileMappingTool-v1.6-AIX-Shell-Standalone.zip) · [脚本](file-mapping.sh) · [配置模板](mapping.config) · [纯文字版](使用说明.txt)

## 从 v1.5 或 v1.5.1 升级

等正在运行的任务结束后再替换 `file-mapping.sh`。**保留原表、日志和原来的 `mapping.config`。不要用下载包的示例配置覆盖实际路径。** 保留原有的 `EXCEL`、`SOURCE`、`TARGET`，在配置文件末尾增加下面两行。已有同名设置时直接修改。

```text
TEMP_DIR=.
HEARTBEAT_SECONDS=30
```

`.` 表示脚本目录。程序会在这里创建本次任务专用的临时目录。也可指定已有、可写、位于源目录之外的绝对路径。升级后在脚本目录运行 `sh file-mapping.sh check`，核对版本为 `v1.6`、`Temp root` 正确并显示 `Check passed.`，再运行 `sh file-mapping.sh preview`。

`[Stage]` 表示阶段变化，`[Running]` 默认每 30 秒显示一次进程号和当前阶段。扫描、排序时可能没有计数。

### 选择临时目录和提醒间隔

脚本在解压 Excel、排序和生成报表时使用临时文件，以降低内存占用。大表解压后可能比原表大得多。请给临时目录预留空间，正常退出后脚本会清理本次任务的临时文件。

- 临时目录依次优先使用命令行 `--temp-dir`、配置文件 `TEMP_DIR`、环境变量 `TMPDIR`、脚本目录。
- 配置文件的相对路径从脚本目录算。命令行中的相对路径从当前工作目录算。例如，只想让本次预览使用已有目录 `/data/work`，运行 `sh file-mapping.sh preview --temp-dir /data/work`。
- `HEARTBEAT_SECONDS` 可填 1 到 3600 的整数，不加前导零。填 `0` 时只提示阶段变化。大表读取、校验和匹配时约每 10,000 行更新计数，归档时每处理 100 个源文件更新计数。提醒表示进程仍在运行，无法证明磁盘或网络持续有进展。
- 旧版无法识别新增配置项。如需回退，请一起恢复旧配置。

### 自检成功的标志

服务器安装了 `zip` 和 `unzip` 时，除了版本号、源目录、目标目录和临时目录，还应看到以下输出。

```text
AWK XLSX reader: OK
XLSX write and read-back (2 workbooks): OK
Check passed. Run preview to check your files.
```

自检只用临时样例测试。预览才会读取实际原表、扫描附件。这两步都不会移动附件。

## 后台预览与中断处理

长任务可在脚本目录运行下一行来代替前台预览。不要同时启动两份任务。日志包含文件路径，请保存在受控目录。

```sh
nohup sh file-mapping.sh preview </dev/null >>preview-run.log 2>&1 &
```

重新登录后进入同一目录，用下面的命令查看最后几行。每次运行会在同名日志末尾追加内容。

```sh
tail preview-run.log
```

- 看到 `Preview finished. No files were moved.` 表示预览完成。终端的 `Result` 仅显示计划路径，预览不会生成正式报表。
- `[Interrupted]` 表示收到中断信号。后台运行可降低断线造成中断的风险。强制终止、重启、空间耗尽或网络故障仍可能导致任务中断，甚至来不及显示提示。
- 预览中断后先确认旧进程已经退出，再重新运行。正式归档中断后，先核对源目录、目标目录和该批次的 `_log.csv`，尤其是最后几条记录。部分附件可能已移动，也可能两边都有。请勿直接重跑 `apply`。程序不会自动回滚或断点续传。
- 确认归档已经完成但报表缺失时，用下方 `report` 补表。它需要操作日志 `_log.csv`，不能使用 `preview-run.log`。强制终止后若有残留锁或临时目录，请让管理员核对后再处理。

## 选择任务

一次只运行一行命令。**附件已经移动，只想补表，选第一种。整理新附件，选第二种。**

## 第一种　附件已移动，补出报表

1. 只替换 `file-mapping.sh`。保留当时的原表、配置和文件名以 `_log.csv` 结尾的日志。**不要再次运行 `apply`。**
2. 在终端进入放脚本的文件夹。下面用 `/data/Test` 举例，请换成自己的路径，注意大小写。

```sh
cd /data/Test
```

3. 检查版本。看到 `v1.6` 和 `Check passed.` 再继续。

```sh
sh file-mapping.sh check
```

4. 把下面的 `batch_log.csv` 换成那一次的日志名。原表名称不同也要替换。若原来指定过工作表或列，请沿用原参数。

```sh
sh file-mapping.sh report --excel map.xlsx --log "batch_log.csv" --result recovered.xlsx
```

看到 `Reports rebuilt. No files were moved.` 后，打开 `recovered_mapping_table.xlsx`。另一份 `recovered.xlsx` 留给管理员。补表不会查找或移动附件，也不改旧日志。若提示 `Output already exists`，把命令里的 `recovered.xlsx` 换成一个新名字。

补表只依据所选日志。旧日志里没有对应操作的行会写明没有转移记录，不能据此判断文件现在在哪里。

## 第二种　整理新附件

### 1. 放好文件

解压 ZIP。第一次测试请用几份附件的副本。下面三个文件夹放在同一个目录下。

| 文件夹 | 放什么 |
| --- | --- |
| `Test` | `file-mapping.sh`、`mapping.config` 和原表 `map.xlsx` |
| `test1` | 待整理的附件，子文件夹也会查找 |
| `testresult` | 整理好的附件，开始时可以为空 |

这些名字与实际路径一致时，配置不用改。不同就打开 `mapping.config`，把等号右边换成自己的路径。下面是压缩包里的默认值。

```text
EXCEL=map.xlsx
SOURCE=../test1
TARGET=../testresult
TEMP_DIR=.
HEARTBEAT_SECONDS=30
```

`EXCEL` 指原表，`SOURCE` 指待整理目录，`TARGET` 指接收目录。目标目录必须放在源目录外面。相对路径从脚本所在文件夹算起，`../` 表示上一级。也可以写完整路径，例如 `SOURCE=/data/attachments`。不要给配置值加引号。

升级时保留已改好的配置。只有旧文件 `mapping.conf` 时也能使用。两份都在时优先读 `mapping.config`。命令行参数优先于配置文件。

### 2. 检查脚本

把示例目录换成实际目录，运行下面这一行。

```sh
cd /data/Test
```

然后运行自检。

```sh
sh file-mapping.sh check
```

确认版本是 `v1.6`，路径正确，最后显示 `Check passed.`。要读写 Excel，还要看到 `unzip: OK` 和 `zip: OK`。只有 `unzip` 时默认输出 CSV。如果没有 `unzip`，把工作表另存为 UTF-8 逗号分隔的 `map.csv`，配置第一行改成 `EXCEL=map.csv`。

### 3. 预览，不移动文件

```sh
sh file-mapping.sh preview
```

核对 `Source` 和 `Target`。看 `Matched` 匹配了多少，`Not found` 有多少行找不到文件，`Invalid` 有多少行数据有误，`Conflicts` 有多少行目录冲突。例如原表有 23 行，只放了与其中两行匹配的两个附件，另外 21 行显示未找到就符合预期。数字不符合预期就先停下检查。**只想检查，做到这里就可以了。**

`Matched` 分别统计源文件数与表格行数。同名文件可能位于不同子目录，一个源文件也可能对应多行。两项不必相等。`Destination folders` 是预计使用的目录数。

若 `Not found` 很多，先检查源目录是否只有部分附件，再比对 `STORED_FILE_NAME` 的完整名称、扩展名和大小写。若 `Invalid` 大于零，检查编号、文件名、创建时间和业务类型是否为空或格式无效。预览只给汇总，不能根据汇总判断某一行的具体原因。

### 4. 确认后移动一次

已归档的附件放回源目录后重新运行，可能生成带编号的副本。只想补表时，请按第一种方式操作。

```sh
sh file-mapping.sh apply
```

看到 `Archive finished.` 后，在目标目录查看附件。按默认设置，报表都放在 `Test`。如果中途报错，先查看日志，不要直接重跑。

## 用户要看哪个文件

交给用户的是文件名含 `_mapping_table` 的表。内部结果表和 `_log.csv` 留给管理员。用户表按原表顺序显示，不会把同一业务编号下的多行合并。

| 列 | 英文表头 | 内容 |
| --- | --- | --- |
| A | Business Type | 业务类型 |
| B | Business Number | 业务编号 |
| C | Original File Name | 原附件名称 |
| D | Server File Name | 服务器文件名 |
| E | File Creation Time | 文件创建时间 |
| F | remark | 成功写 `mapped`，其余写明未找到、数据有误、目录冲突或转移失败的原因 |

## 原表样例

第一行是表头。系统按 `STORED_FILE_NAME` 匹配，包括大小写和扩展名。年份取自 `FILE_CREATE_DATETIME`，类型取自 `GC_CTX_TYPE_CD`，目录编号取自 `CTX_ID`。用户表优先展示 `BUSINESS_NUMBER`，没有这一列时显示目录编号。

```csv
GC_CTX_TYPE_CD,BUSINESS_NUMBER,CTX_ID,ORIGINAL_FILE_NAME,STORED_FILE_NAME,FILE_CREATE_DATETIME
WO,WO-001,1001,Report.pdf,a01.pdf,2025-12-31 23:59:59
PM,PM-002,1002,Notes.txt,b02.txt,2026-01-01 00:00:00
```

按默认配置，第一份文件归到 `testresult/2025/WO/1001/a01.pdf`，第二份归到 `testresult/2026/PM/1002/b02.txt`。文件名相同但目标不同的，分别保存。同一目录有重名文件时自动编号，不覆盖。
