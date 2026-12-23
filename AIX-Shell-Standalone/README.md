# AIX 独立 Shell v1.9 使用说明

[下载 v1.9 压缩包](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.9/FileMappingTool-v1.9-AIX-Shell-Standalone.zip) · [脚本](file-mapping.sh) · [配置模板](mapping.config) · [纯文字版](使用说明.txt)

**先运行 `check`，再运行 `preview`。只想检查时，到预览这一步就可以停下。只有 `apply` 会移动附件。**

## 1. 从 v1.8 或 v1.8.1 升级

等旧任务结束，替换 `file-mapping.sh`。保留原来的 `mapping.config`、原表和操作日志。新版本沿用原配置。

正式用户表 `_mapping_table` 新增了 C 列 `Source Business Number`。B 列仍是文件夹编号 `CTX_ID`。原来的 C 至 G 列向右移动一列，备注在 G 列，文件路径在 H 列。

- 当 `GC_CTX_TYPE_CD` 为 COC 或 Term WO order 时，C 列显示同一行的 `BUSINESS_NUMBER`。即使附件未匹配，仍显示这个编号。
- 其他类型的 C 列一律留空。原表没有 `BUSINESS_NUMBER` 这一列或该行没有值时，C 列也留空。
- 识别这两种类型时忽略大小写，兼容 `Term WO order`、`TERM_WO_ORDER` 和 `TERM_WORK_ORDER`。普通 `WORK_ORDER` 的 C 列留空。原有目录名和文件名匹配规则不变。

已经完成归档的批次，直接按第 6 节用原表和操作日志运行 `report` 即可。不要为了补表再次执行 `apply`。

从 v1.7 或更早版本升级，还需留意以下规则。

- **改用业务创建时间分年。** 按年份、业务类型和编号归档时，原表要同时有 `BUSINESS_CREATE_DATETIME` 和 `GC_CTX_TYPE_CD` 两列。旧表若只有文件时间列 `FILE_CREATE_DATETIME`，先从数据源补入业务创建时间列，再预览或归档。
- **空日期有自己的目录。** 有业务时间列，但单元格为空、只有空白，或填了 `NULL`（大小写不限）时，附件归到 `NULL_DATE/业务类型/目录编号/`。程序不会用文件时间填补业务年份。非空日期无法识别时，预览标为 `Invalid`，该行不执行归档。
- **预览不创建归档目录。** 正式归档时，空日期行找不到附件就不会为该行建目录。如果所有空日期行都没有匹配，连 `NULL_DATE` 目录也不会新建。

## 2. 准备原表

第一行写列名。默认读取第一个工作表。下面三行可以用来测试，先用附件副本。

```csv
GC_CTX_TYPE_CD,BUSINESS_NUMBER,CTX_ID,ORIGINAL_FILE_NAME,STORED_FILE_NAME,FILE_CREATE_DATETIME,BUSINESS_CREATE_DATETIME
COC,WO-001,1001,Report.pdf,a01.pdf,2026-01-03 09:00:00,2025-12-31 23:59:59
Term WO order,T-002,1002,Notes.txt,b02.txt,2026-01-04 10:00:00,
EQ,EQ-003,1003,Check.pdf,c03.pdf,2026-01-05 11:00:00,2025-02-30
```

假设目标目录是 `/data/testresult`，三个文件均存在，目标目录中还没有同名文件。

| 服务器文件名 | 预期结果 |
| --- | --- |
| a01.pdf | 业务日期在 2025 年，放到 /data/testresult/2025/COC/1001/a01.pdf |
| b02.txt | 业务日期为空，放到 /data/testresult/NULL_DATE/Term WO order/1002/b02.txt |
| c03.pdf | 2 月 30 日无效，预览显示 Invalid。请先修正业务日期。 |

程序在源目录和全部子目录中查找 `STORED_FILE_NAME`，按完整文件名匹配，区分大小写和扩展名。`FILE_CREATE_DATETIME` 可省略，省略后报表中的文件创建时间留空。

第一行是 COC，正式用户表 B 列显示 `1001`，C 列显示 `WO-001`。第二行是 Term WO order，B 列显示 `1002`，C 列显示 `T-002`。第三行是 EQ，B 列显示 `1003`，C 列留空。预览表列顺序保持不变，G 列仍显示业务编号，H 列显示目录编号。

原有的两列 CSV 仍可使用。例如表头是 `CTX_ID,STORED_FILE_NAME`，只按编号建目录，不加年份和业务类型层级。

## 3. 放好文件和配置

已配置好的用户可以保留原路径，直接到第 4 步。首次使用时，把三个目录放在一起，示例如下。

| 示例目录 | 放什么 |
| --- | --- |
| /data/Test | file-mapping.sh、mapping.config 和 map.xlsx |
| /data/test1 | 需要整理的附件，可包含子目录 |
| /data/testresult | 正式归档的目标目录 |

以下五行是 `mapping.config` 的默认内容。要改路径，请编辑配置文件中等号右边的值，不要加引号。不要把配置当命令运行。

```text
EXCEL=map.xlsx
SOURCE=../test1
TARGET=../testresult
TEMP_DIR=.
HEARTBEAT_SECONDS=30
```

`EXCEL` 是原表，`SOURCE` 是源目录，`TARGET` 是目标目录。`TEMP_DIR` 是已有且可写的临时目录。`.` 代表脚本目录，`../` 代表上一级。也可以填绝对路径。目标目录、临时目录和报表要放在源目录以外，建议原表也放在外面。

## 4. 自检与预览

把示例路径换成你的脚本目录。一次执行一行，等上一行结束后再继续。

```sh
cd /data/Test
```

```sh
sh file-mapping.sh check
```

核对版本为 `v1.9`，原表、源目录、目标目录和临时目录路径正确。看到 `Check passed.` 再继续。自检只使用临时样例。读取 Excel 需要 `unzip`，生成 Excel 需要 `zip`。如果没有 `unzip`，将工作表另存为 UTF-8 逗号分隔的 `map.csv`，修改配置为 `EXCEL=map.csv`。

```sh
sh file-mapping.sh preview
```

等到 `Preview finished. No files were moved.` 出现，找到 `Preview report:` 后的完整路径。默认在原表旁生成 `file-mapping-preview-时间-进程号.xlsx`，不改原表、不移动附件。若原表在源目录内，使用下面这行指定源目录外的新文件名。

```sh
sh file-mapping.sh preview --result /data/Test/review.xlsx
```

已有同名报表时换个新名字。没有 `zip` 时默认输出两份 CSV。也可用以下命令生成 `review.csv` 和 `review_source_files.csv`。

```sh
sh file-mapping.sh preview --result review.csv
```

### 在预览 Excel 中筛选

打开第一张表 `Mapping Preview`，按原表顺序检查。点击 B 列 `Status` 的筛选箭头，查看 C 列 `Remark`，再按 A 列 `Excel Row` 找到原表对应行。

| 状态 | 检查方法 |
| --- | --- |
| Invalid | 查看 C 列原因，核对编号、文件名、业务创建时间和业务类型。 |
| Conflict | 检查目录编号或业务类型是否只差大小写。 |
| Not found | 对照 D 列的匹配文件名，核对大小写、扩展名和源目录。 |
| Matched | 核对 E 列匹配数量和 K 列预计目录。此时附件仍在原处。 |

**检查分年时，看 M 列 `Business Creation Time` 和 K 列 `Planned Folder`。** J 列 `File Creation Time` 仅展示文件创建时间。要检查已匹配的空日期记录，可在 K 列筛选包含 `/NULL_DATE/` 的路径。

若 E 列大于 1，L 列只显示第一个源路径。到第二张表 `Source Files` 按 B 列文件名筛选，可在 C 列查看全部来源。按 A 列筛选 `Unmatched` 可以找到没有对应有效记录的源文件。

核对有误时，修改原表、配置或源文件后重新预览。编辑预览报表不会改变归档规则。

## 5. 确认后归档

**以下命令会移动附件。** 确认原表及预览结果无误后，只运行一次。归档时程序会重新读取原表、扫描源目录。

```sh
sh file-mapping.sh apply
```

完成后查看终端的 `Rows` 汇总及 `Mapping table:` 后的路径。文件名含 `_mapping_table` 的表供用户核对。请保留原表、内部结果和本次 `_log.csv` 操作日志。

| 用户表列 | 内容 |
| --- | --- |
| A | 业务类型 |
| B · Business Number | 归档目录编号，取自 `CTX_ID` |
| C · Source Business Number | 仅 COC 和 Term WO order 取同一行的 `BUSINESS_NUMBER` |
| D–E | 附件原名、服务器文件名 |
| F · File Creation Time | 来自 FILE_CREATE_DATETIME，缺少该列或没有值时留空 |
| G · remark | 成功时为 mapped，其他情况写明原因 |
| H · Final File Path | 实际成功写入的绝对路径，含最终文件名 |

例如目标目录原有 `a01.pdf`，新文件可能保存为 `a01_2.pdf`，H 列会显示 `/data/testresult/2025/COC/1001/a01_2.pdf`。同一条记录对应多个成功路径时，H 列在同一单元格内分行列出，可展开行高查看。没有成功写入时 H 列为空。若部分操作失败，H 列仍显示已写入的路径，务必同时看 G 列和日志。

## 6. 只补报表，不重复移动

已确认归档完成且只需重新生成报表时，用当时的原表和对应的 `_log.csv`。下面的文件名请换成自己的，输出请选择一个新名字。若曾指定工作表或匹配列，沿用当时的参数。

```sh
sh file-mapping.sh report --excel map.xlsx --log "batch_log.csv" --result recovered.xlsx
```

只有旧日期列 `FILE_CREATE_DATETIME` 的旧表，补表时自动按旧规则还原。**如果在 v1.7 或更早版本中按文件创建时间归档，且原表有两种日期列**，用下面这一行按文件创建时间对应旧日志。此选项仅用于 `report`。

```sh
sh file-mapping.sh report --legacy-file-date --excel map.xlsx --log "batch_log.csv" --result recovered.xlsx
```

看到 `Reports rebuilt. No files were moved.` 后打开 `recovered_mapping_table.xlsx`。H 列来自原日志中记录的实际去向。补表不会扫描或移动附件，无法确认文件后来是否被改名或移走。日志没有记录的行不能凭预计目录推算实际路径。

## 7. 大表进度与中断

解压、排序和生成 Excel 需要临时空间。临时目录优先使用 `--temp-dir` 指定的路径，然后依次为配置中的 `TEMP_DIR`、环境变量 `TMPDIR`、脚本目录。正常退出后程序清理本次临时文件。

`[Stage]` 表示阶段变化。`[Running]` 默认每 30 秒显示时间、进程号和当前阶段。读取、校验和匹配大表时约每 10,000 行更新计数，归档时约每处理 100 个源文件更新计数。扫描和排序可能只有阶段名。配置中的 `HEARTBEAT_SECONDS` 可设为 1 到 3600 的整数，设为 0 仅提示阶段变化。

如需后台预览，在脚本目录用下一行代替普通预览，不要重复启动两份任务。

```sh
nohup sh file-mapping.sh preview </dev/null >>preview-run.log 2>&1 &
```

重新登录后回到脚本目录，查看最新输出。

```sh
tail preview-run.log
```

后台运行可降低退出终端造成中断的风险。服务器重启、空间不足或网络故障仍可能中断任务。`preview-run.log` 只记录终端输出，不能用来补表。

- **预览中断**　确认旧进程已退出，再重新预览。
- **正式归档中断**　不要直接重跑 `apply`。先对照源目录、目标目录和操作日志，尤其核对最后几条。部分附件可能已转移，或源目录和目标目录中都有副本。程序不会自动回滚或续传。
- **留下临时文件或锁**　请管理员确认相关进程已经退出，再核对并处理本次任务的临时目录或 `.file-mapping.lock`。不要清空整个临时目录。
