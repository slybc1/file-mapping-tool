# 文件匹配与分类工具 v1.6

**[下载 AIX 独立 Shell v1.6 压缩包](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.6/FileMappingTool-v1.6-AIX-Shell-Standalone.zip)** · [使用说明](AIX-Shell-Standalone/README.md) · [配置模板](AIX-Shell-Standalone/mapping.config) · [更新记录](CHANGELOG.md)

用 Excel 或 CSV 把附件按年份、业务类型和编号归档。压缩包带有 `file-mapping.sh`、`mapping.config` 和中文使用说明。在 AIX 上直接用 `sh` 运行，无需 Java 或 Python。

## 从 v1.5 或 v1.5.1 升级

等正在运行的任务结束后再替换 `file-mapping.sh`。**保留原表、日志和原来的 `mapping.config`。不要用下载包的示例配置覆盖实际路径。** 保留原有的 `EXCEL`、`SOURCE`、`TARGET`，在配置文件末尾增加下面两行。已有同名设置时直接修改。

```text
TEMP_DIR=.
HEARTBEAT_SECONDS=30
```

`.` 表示脚本目录。程序会在这里创建本次任务专用的临时目录。也可指定已有、可写、位于源目录之外的绝对路径。升级后在脚本目录运行 `sh file-mapping.sh check`，核对版本为 `v1.6`、`Temp root` 正确并显示 `Check passed.`，再运行 `sh file-mapping.sh preview`。

`[Stage]` 表示阶段变化，`[Running]` 默认每 30 秒显示一次进程号和当前阶段。扫描、排序时可能没有计数。详见[临时目录、后台预览与中断处理](AIX-Shell-Standalone/README.md)。

## 附件已移动，但生成 Excel 时报错

**请保留原表和本次的 `_log.csv`，不要再次运行 `apply`。** v1.5 修复了连续生成两份 Excel 时临时目录无法清理的问题。

进入脚本所在目录，把下面的 `batch_log.csv` 换成这次的实际日志文件名。原表如果不叫 `map.xlsx`，也要改成对应名称。

```sh
sh file-mapping.sh report --excel map.xlsx --log "batch_log.csv"
```

看到 `Reports rebuilt. No files were moved.` 表示已生成新的用户表和内部结果表。这个命令只根据原表和日志补表，不扫描或移动附件。旧日志没有记录的行会注明缺少转移记录。

## 新的一批附件

1. 把脚本、配置和 `map.xlsx` 放在同一个目录。在 `mapping.config` 中填写原表、待整理目录和目标目录的路径。
2. 在这个目录运行 `sh file-mapping.sh check`，确认显示 `v1.6` 和 `Check passed.`。
3. 运行 `sh file-mapping.sh preview` 核对路径、匹配数和未找到的行数。只检查就停在这里。
4. 确认要移动附件后运行一次 `sh file-mapping.sh apply`。完成后将文件名含 `_mapping_table` 的表交给用户。

默认查找 `../test1` 及所有子目录，按完整文件名匹配，区分大小写。默认归档到 `../testresult`，例如 `2025/WO/1001/a01.pdf`。同目录重名时自动编号，多个目标分别保存。读取 Excel 需要 `unzip`，写入 Excel 需要 `zip`。也可以使用 UTF-8 CSV。

用户表保留输入顺序，A 至 F 列为 `Business Type`、`Business Number`、`Original File Name`、`Server File Name`、`File Creation Time` 和 `remark`。成功写 `mapped`，其他行写明原因。管理员保留内部结果表和操作日志。

## 维护范围

从 v1.5 起仅维护 [AIX 独立 Shell 版](AIX-Shell-Standalone/)。[Java v1.3.2 和依赖 JAR 的 Shell 启动器](AIX-Java/)作为历史版本保留。Windows Python 版已于 v1.4 停止维护。
