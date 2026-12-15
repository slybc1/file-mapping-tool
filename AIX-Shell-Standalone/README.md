# AIX 独立 Shell v1.4.1 四步使用说明

[下载 v1.4.1 压缩包](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.4.1/FileMappingTool-v1.4.1-AIX-Shell-Standalone.zip) · [查看脚本](file-mapping.sh) · [纯文字说明](使用说明.txt)

一次只运行一行命令，等它结束再继续。**只想检查文件，做到第 3 步就停。第 4 步会移动附件。**

## 1. 放好文件

**已在用旧版？** 只替换 `file-mapping.sh`，保留原来的表格和配置。遇到 `row_ended` 第 186 行报错时，无需修改 Excel。

第一次使用时，解压下载的 ZIP，在服务器上把三个文件夹放在一起。先用几份附件的副本试一试。

| 文件夹 | 放什么 |
| --- | --- |
| `Test` | `file-mapping.sh` 和 `map.xlsx` 或 `map.csv` |
| `test1` | 需要整理的附件。程序也会查找子文件夹。 |
| `testresult` | 整理后的附件。开始时可以为空。 |

在 AIX 终端进入放脚本的文件夹。假设它是 `/data/Test`，就运行下面这一行。路径不同请换成自己的路径，注意大小写。

```sh
cd /data/Test
```

## 2. 检查脚本

```sh
sh file-mapping.sh check
```

第一行要有 `v1.4.1`。核对 `Source` 是要找文件的目录，`Target` 是接收文件的目录。用 Excel 时还要看到 `AWK XLSX reader: OK`。

最后看到 **`Check passed.`** 再继续。如果报错，先停下并截图。

## 3. 先看能找到多少文件

```sh
sh file-mapping.sh preview
```

看到 `No files were moved.` 表示文件都还在原处。看 `Matched` 后面的数字，核对匹配数量。

- `Not found` 表示没找到文件。
- `Invalid` 表示表格里的数据有问题。
- `Conflicts` 表示目录有冲突。

这三项中只要有一项大于 0，就先停下核对。

## 4. 确认后再移动

**只运行一次。** 成功归档的附件会从 `test1` 移到 `testresult`。

```sh
sh file-mapping.sh apply
```

看到 `Archive finished.` 后，到 `testresult` 看整理好的附件。按上面的默认设置，报表在 `Test` 里。

- 文件名含 `_mapping_table` 的表交给业务用户。
- 另一份结果表告诉你每一行是否成功。文件的实际去向记录在 `_log.csv` 中。

如果中途报错或断开连接，先看操作日志，不要马上重跑。

<details>
<summary>查看 Excel 和 CSV 的要求及测试样例</summary>

读取 Excel 需要 `unzip`，写出 Excel 需要 `zip`。只有 `unzip` 时，默认生成 CSV 报表。没有 `unzip` 时，把要处理的工作表另存为 UTF-8 逗号分隔的 `map.csv`，只放这一份输入表。

第一行是表头。`STORED_FILE_NAME` 要和服务器上的完整文件名一致，包括大小写和扩展名。

```csv
GC_CTX_TYPE_CD,BUSINESS_NUMBER,CTX_ID,ORIGINAL_FILE_NAME,STORED_FILE_NAME,FILE_CREATE_DATETIME
WO,WO-001,1001,Report.pdf,a01.pdf,2025-12-31 23:59:59
PM,PM-002,1002,Notes.txt,b02.txt,2026-01-01 00:00:00
```

把 `a01.pdf` 放在 `test1`，把 `b02.txt` 放在它的子文件夹。预览应匹配 2 个文件和 2 行。正式运行后，分别在 `testresult/2025/WO/1001/` 和 `testresult/2026/PM/1002/` 找到它们。

</details>
