# 文件匹配与分类工具 v1.9

**[下载 AIX 独立 Shell v1.9 压缩包](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.9/FileMappingTool-v1.9-AIX-Shell-Standalone.zip)** · [使用说明](AIX-Shell-Standalone/README.md) · [配置模板](AIX-Shell-Standalone/mapping.config) · [更新记录](CHANGELOG.md)

工具在 AIX 上递归查找附件，按完整文件名精确匹配，区分大小写。先运行 `preview` 生成 Excel，对照原表和源文件检查结果。只有 `apply` 会移动附件。

## v1.9 用户表新增 C 列

在正式用户表 `_mapping_table` 中，B 列 `Business Number` 仍显示归档文件夹编号 `CTX_ID`。新增的 C 列 `Source Business Number` 只为 COC 和 Term WO order 显示原表同一行的 `BUSINESS_NUMBER`。支持 `Term WO order`、`TERM_WO_ORDER` 和 `TERM_WORK_ORDER` 三种写法。其他类型、原表缺列或该行未填写时，C 列留空。

| 业务类型 | 原表 CTX_ID | 原表 BUSINESS_NUMBER | 用户表 B 列 | 用户表 C 列 |
| --- | --- | --- | --- | --- |
| COC | 1001 | WO-001 | 1001 | WO-001 |
| Term WO order | 1002 | T-002 | 1002 | T-002 |
| EQ | 1003 | EQ-003 | 1003 | 留空 |

`preview` 的列顺序保持不变。已有归档的批次可用原表和对应的操作日志运行 `report` 生成新版用户表，无需再次运行 `apply`。

## 归档规则

按年归档时，原表必须同时包含 `BUSINESS_CREATE_DATETIME` 和 `GC_CTX_TYPE_CD`。脚本用业务创建年份、业务类型和目录编号建立文件夹。文件创建时间 `FILE_CREATE_DATETIME` 仅供报表展示。

| 业务日期和匹配情况 | 正式归档结果 |
| --- | --- |
| 业务日期为 2025 年，匹配到附件 | 例如 `2025/WO/1001/a01.pdf` |
| 业务日期为空、仅有空白或为 `NULL`，匹配到附件 | 例如 `NULL_DATE/WO/1002/b02.pdf` |
| 业务日期为空，未匹配到附件 | 不为该行建目录。所有空日期行都未匹配时，不新建 `NULL_DATE`。 |
| 业务日期非空但格式无效 | 预览标记为 `Invalid`，该行不归档。 |

## 升级与预览

压缩包内有 `file-mapping.sh`、`mapping.config` 和中文说明。无需 Java 或 Python。**从 v1.8 或 v1.8.1 升级只需替换脚本，保留自己的 `mapping.config`。** 若从 v1.7 或更早版本升级，请先确认原表有 `BUSINESS_CREATE_DATETIME` 列。如果是旧表，请从数据源补入这一列，再预览或归档。从 v1.5.1 或更早版本升级时，可在原配置末尾添加以下两行。第一行让程序在脚本目录下创建临时工作目录，第二行把提醒间隔设为 30 秒。

```text
TEMP_DIR=.
HEARTBEAT_SECONDS=30
```

第一次使用请先设置配置中的 `EXCEL`、`SOURCE` 和 `TARGET`。默认从脚本旁的 `map.xlsx` 读表，查找 `../test1` 及其子目录，正式归档到 `../testresult`。源目录、目标目录和临时目录的设置详见[使用说明](AIX-Shell-Standalone/README.md)。

进入脚本目录运行自检。核对路径，看到 `Check passed.` 后再预览。

```sh
sh file-mapping.sh check
```

```sh
sh file-mapping.sh preview
```

看到 `Preview finished. No files were moved.` 后，打开 `Preview report:` 后面的文件。默认会在原表旁生成一份 `file-mapping-preview-时间-进程号.xlsx`，不会覆盖原表、移动附件或生成正式操作日志。

| 工作表 | 查看方法 |
| --- | --- |
| **Mapping Preview** | 在 B 列筛选 `Invalid`、`Conflict` 或 `Not found`，在 C 列查看原因，再按 A 列行号回到原表。对 `Matched` 行核对 M 列业务创建时间与 K 列预计目录。预览不会创建归档目录。 |
| **Source Files** | 每个实际文件占一行。按 A 列筛选 `Unmatched`，检查尚未对应到有效记录的附件。按文件名筛选可检查不同子目录的同名文件。 |

`Matched` 代表预览时能找到文件。正式运行会重新读取原表和扫描附件。**只检查就停在这里。** 预览表包含服务器路径，供核对人员使用。

读取 Excel 需要 `unzip`，生成 Excel 需要 `zip`。没有 `zip` 时预览输出两份 UTF-8 CSV。需要指定新的报告文件名时，可用 `sh file-mapping.sh preview --result review.xlsx`。如原表在源目录内，请指定源目录外的报表路径。

## 确认后正式归档

确认无误后运行一次 `sh file-mapping.sh apply`。脚本按年份、业务类型和编号建目录，例如 `2025/WO/1001/a01.pdf`。同目录重名文件自动编号，多个目标分别保存。业务用户使用 `_mapping_table` 表，G 列 `remark` 标注 `mapped` 或具体原因。H 列 `Final File Path` 列出实际保存的绝对路径，包含自动改名后的文件名。多个路径在同一单元格内分行显示。没有写入成功的文件时，H 列留空。管理员保留内部结果和 `_log.csv`。

若中途中断，请先核对源目录、目标目录和操作日志。确认归档完成且仅需补正式报表时，可用 `sh file-mapping.sh report --excel map.xlsx --log "batch_log.csv"`，替换为实际文件名。该命令不移动附件。如果在 v1.7 或更早版本中按文件创建时间归档，且原表同时含两种日期列，请按[使用说明](AIX-Shell-Standalone/README.md)为补表命令添加 `--legacy-file-date`。

## 维护范围

从 v1.5 起仅维护 [AIX 独立 Shell 版](AIX-Shell-Standalone/)。[Java v1.3.2 和依赖 JAR 的 Shell 启动器](AIX-Java/)作为历史版本保留。Windows Python 版已于 v1.4 停止维护。
