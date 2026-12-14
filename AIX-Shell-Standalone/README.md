# AIX 文件归档工具 · 独立 Shell 版 v1.4

[下载 v1.4 ZIP（脚本和中文说明）](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.4/FileMappingTool-v1.4-AIX-Shell-Standalone.zip) · [查看脚本](file-mapping.sh) · [完整使用说明](使用说明.txt) · [Java v1.3.2](../AIX-Java/README.md)

运行时只需上传 `file-mapping.sh`，无需 Java、JAR 或 Python。原来的 `run-file-mapping.sh` 仍用于启动 Java 版。**同一批附件只用一个版本执行归档。**

## 1. 准备测试文件

在电脑上解压 ZIP。按二进制模式将脚本上传到 AIX，保留 Unix LF 换行。第一次测试请用附件副本。新建三个平级目录，把脚本和映射表放在 `test` 中。

```text
temp/
├── test/
│   ├── file-mapping.sh
│   └── map.csv          也可使用 map.xlsx
├── test1/
│   ├── a01.pdf
│   └── test2/
│       └── b02.txt
└── testresult/
```

以下内容可保存成 UTF-8 编码、逗号分隔的 `map.csv`。第一行是表头，`STORED_FILE_NAME` 填写服务器上的完整文件名，含扩展名，区分大小写。

```csv
GC_CTX_TYPE_CD,BUSINESS_NUMBER,CTX_ID,ORIGINAL_FILE_NAME,STORED_FILE_NAME,FILE_CREATE_DATETIME
WO,WO-001,1001,Report.pdf,a01.pdf,2025-12-31 23:59:59
PM,PM-002,1002,Notes.txt,b02.txt,2026-01-01 00:00:00
```

## 2. 检查环境和目录

从独立 Shell 旧版升级时，只需替换 `file-mapping.sh`，保留原来的映射表和配置。进入脚本目录，执行下面的命令，确认显示 `v1.4`。

```sh
sh file-mapping.sh --version
```

再检查系统命令和路径。

```sh
sh file-mapping.sh check
```

核对输入表、源目录和目标目录。默认源目录是 `../test1`，会递归扫描子目录。默认目标目录是 `../testresult`。如果脚本旁有旧的 `mapping.conf`，程序会读取其中的路径设置。命令行指定的路径优先。

检测到 `unzip` 时，脚本会用内置样例试运行 Excel 读取程序。看到 `AWK XLSX reader: OK` 后再做预检查。旧脚本在部分 AIX 环境中会报 `0602-521 [] imbalance`。请更换脚本，保留原映射表。错误中的行号指向脚本内的 awk 程序。

| 环境检查结果 | 输入与输出 |
| --- | --- |
| 基础命令正常，缺少 `unzip` | 将需要处理的工作表另存为 CSV UTF-8，使用 `map.csv` |
| 有 `unzip`，缺少 `zip` | 可以读 `map.xlsx`，默认生成 CSV 报表 |
| `unzip` 和 `zip` 均可用 | 可直接读写 `.xlsx`，也可用 CSV |

## 3. 先预检查，再移动

先执行只读预检查。若同时放了两种表，程序优先读取 `map.xlsx`。要指定文件可在预检查和正式命令末尾都加上 `--excel map.csv`。

```sh
sh file-mapping.sh preview
```

使用上面的示例应匹配 2 个文件、2 行、2 个目标文件夹。先检查 `Not found`、`Invalid` 和 `Conflicts` 的计数。预检查不会移动附件或生成正式报表。

**确认路径和数量无误后再执行下一条命令。** 它会重新扫描并移动有效匹配的附件。即使有其他行无法归档，有效行也会执行。

```sh
sh file-mapping.sh apply
```

## 4. 核对归档和交付文件

示例归档后应能找到 `testresult/2025/WO/1001/a01.pdf` 和 `testresult/2026/PM/1002/b02.txt`。目录编号取自 `CTX_ID`，用户对照表中的业务编号分别为 `WO-001` 和 `PM-002`。

| 文件 | 用途 |
| --- | --- |
| `*_mapping_table.csv` 或 `*_mapping_table.xlsx` | 交给业务用户，仅含业务类型、业务编号、附件原名、服务器文件名和文件创建时间 |
| 结果 CSV 或 Excel | 内部核对每行的 `Mapping Status` 和 `Failure Reason` |
| `*_log.csv` | 查看源路径、实际目标路径、重名编号和操作结果 |

对照表保留未匹配记录。判断移动是否成功请查内部结果和操作日志。Excel 输出只保留所选工作表的值，不保留格式、公式和其他工作表，原始表保持不变。

指定 R 列、切换工作表、更改目录和排查中断的方法见[完整使用说明](使用说明.txt)。首次部署到 AIX 时请用以上样例确认本机命令和文件权限。
