# AIX 独立 Shell v1.5.1 使用说明

[下载 ZIP](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.5.1/FileMappingTool-v1.5.1-AIX-Shell-Standalone.zip) · [脚本](file-mapping.sh) · [配置模板](mapping.config) · [纯文字版](使用说明.txt)

## 从 v1.5 升级后先自检

只替换 `file-mapping.sh`，保留原有 `mapping.config`、原表和日志。在放脚本的文件夹运行下面这一行。

```sh
sh file-mapping.sh check
```

确认版本是 `v1.5.1`。服务器具备 `zip` 和 `unzip` 时，应看到下列三行。

```text
AWK XLSX reader: OK
XLSX write and read-back (2 workbooks): OK
Check passed. Run preview to check your files.
```

自检用临时样例读取和写出两份 Excel。预览才会核对你的原表和附件。这两步都不移动附件。自检失败时请先停下，保留从第一行错误开始的完整提示。

## 选择任务

一次只运行一行命令。**附件已经移动，只想补表，选第一种。整理新附件，选第二种。**

## 第一种　附件已移动，补出报表

1. 只替换 `file-mapping.sh`。保留当时的原表、配置和文件名以 `_log.csv` 结尾的日志。**不要再次运行 `apply`。**
2. 在终端进入放脚本的文件夹。下面用 `/data/Test` 举例，请换成自己的路径，注意大小写。

```sh
cd /data/Test
```

3. 检查版本。看到 `v1.5.1` 和 `Check passed.` 再继续。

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

确认版本是 `v1.5.1`，路径正确，最后显示 `Check passed.`。要读写 Excel，还要看到 `unzip: OK` 和 `zip: OK`。只有 `unzip` 时默认输出 CSV。如果没有 `unzip`，把工作表另存为 UTF-8 逗号分隔的 `map.csv`，配置第一行改成 `EXCEL=map.csv`。

### 3. 预览，不移动文件

```sh
sh file-mapping.sh preview
```

核对 `Source` 和 `Target`。看 `Matched` 匹配了多少，`Not found` 有多少行找不到文件，`Invalid` 有多少行数据有误，`Conflicts` 有多少行目录冲突。例如原表有 23 行，只放了与其中两行匹配的两个附件，另外 21 行显示未找到就符合预期。数字不符合预期就先停下检查。**只想检查，做到这里就可以了。**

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
