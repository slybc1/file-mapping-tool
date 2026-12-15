# 文件匹配与分类工具 v1.4.1

在 AIX 上按映射表归档附件。工具递归扫描源目录及所有子目录，按完整文件名精确匹配并区分大小写。先用 `preview` 核对路径和数量，再用 `apply` 移动成功匹配的附件。

**[下载独立 Shell v1.4.1（ZIP，含中文说明）](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.4.1/FileMappingTool-v1.4.1-AIX-Shell-Standalone.zip)** · [四步使用说明](AIX-Shell-Standalone/README.md) · [更新记录](CHANGELOG.md)

## 在 AIX 上运行独立 Shell 版

如果 v1.4 在读取 Excel 时提示 `row_ended` 第 186 行语法错误，请换成 v1.4.1。保留原来的表格和配置，只替换 `file-mapping.sh`。

1. 把脚本和 `map.xlsx` 或 `map.csv` 放进同一个文件夹，在终端进入这个文件夹。首次测试请用附件副本。
2. 运行 `sh file-mapping.sh check`。确认第一行有 `v1.4.1`，最后一行有 `Check passed.`。
3. 运行 `sh file-mapping.sh preview`。核对源目录、目标目录和匹配数量。**只想检查就停在这里。**
4. 确认要移动附件后，运行一次 `sh file-mapping.sh apply`。中断后先查看操作日志。

默认在 `../test1` 中查找文件，整理后放在 `../testresult`。读取 Excel 需要 `unzip`，输出 Excel 需要 `zip`。UTF-8 CSV 模式仅需系统命令。

## 归档规则和报表

映射表包含 `FILE_CREATE_DATETIME` 和 `GC_CTX_TYPE_CD` 时，按年份、业务类型和编号建立目录，例如 `2025/WO/1001/a01.pdf`。同一目标下的重名文件自动编号。一个附件对应多个目标时，全部保存成功后才删除源文件。

业务用户使用 `*_mapping_table.xlsx` 或 `*_mapping_table.csv`，仅含业务类型、业务编号、附件原名、服务器文件名和文件创建时间。对照表保留未匹配的行。请使用内部结果表和 CSV 操作日志核对归档状态。

## Java 版 v1.3.2

已有 Java 作业可继续使用原来的 JAR 或 Shell 启动器。以下两个运行包使用同一个 Java 归档程序。

| 运行方式 | 适用场景 | 下载 | 详细说明 |
| --- | --- | --- | --- |
| Java JAR v1.3.2 | 每次在命令中指定路径，或已有 Java 作业 | [单独下载 JAR](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Java/downloads/v1.3.2/file-mapping-aix-v1.3.2.jar) 或 [Java ZIP](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Java/downloads/v1.3.2/FileMappingTool-v1.3.2-AIX-Java.zip) | [JAR 部署与执行](AIX-Java/JAR-Guide.md) |
| Java 版 Shell 启动器 v1.3.2 | 用 `run-file-mapping.sh` 启动 JAR，沿用 Java 配置 | [Shell ZIP（含 JAR）](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Java/downloads/v1.3.2/FileMappingTool-v1.3.2-AIX-Shell.zip) | [Shell 配置与执行](AIX-Java/Shell-Guide.md) |

自 v1.4 起停止维护 Windows Python 版。历史发行记录保留。
