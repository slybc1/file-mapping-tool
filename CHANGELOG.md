# v1.9 · AIX 独立 Shell 版

- 正式用户表新增 C 列 `Source Business Number`，仅为 COC 和 Term WO order 显示同一行的 `BUSINESS_NUMBER`。其他类型、缺列或空值时留空。
- B 列保持为归档目录编号，原 C 至 G 列顺延为 D 至 H 列。备注在 G 列，最终路径在 H 列。
- `apply` 和 `report` 都生成新版用户表。预览、文件匹配和归档规则不变，可沿用 v1.8.1 配置。
- [下载 v1.9](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.9/FileMappingTool-v1.9-AIX-Shell-Standalone.zip) · [使用说明](AIX-Shell-Standalone/README.md) · [配置模板](AIX-Shell-Standalone/mapping.config)

# v1.8.1 · AIX 独立 Shell 版

- 正式用户表 B 列 `Business Number` 使用归档目录编号 `CTX_ID`，与实际文件夹名称一致。用 `report` 补表时也按此规则填写。
- 预览表仍分别展示业务编号和目录编号。文件匹配、归档路径、内部结果和日志规则保持不变。
- 可沿用 v1.8 配置。[下载 v1.8.1](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.8.1/FileMappingTool-v1.8.1-AIX-Shell-Standalone.zip) · [使用说明](AIX-Shell-Standalone/README.md) · [配置模板](AIX-Shell-Standalone/mapping.config)

# v1.8 · AIX 独立 Shell 版

- 分年归档改用 `BUSINESS_CREATE_DATETIME`。业务日期为空时，只有匹配到附件才会在 `NULL_DATE` 下建立对应的类型和编号目录。
- 预览表 M 列增加业务创建时间，便于核对 K 列预计目录。J 列仍显示附件创建时间。
- 正式 Mapping Table 的 G 列 `Final File Path` 记录实际保存路径，包含最终文件名。若保存了多个副本，按行列出全部成功路径。
- 支持从旧操作日志补表。旧批次的输入表若含两列日期，可在 `report` 中使用 `--legacy-file-date`，按旧规则还原。
- v1.7 的配置可继续使用。[下载 v1.8](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.8/FileMappingTool-v1.8-AIX-Shell-Standalone.zip) · [使用说明](AIX-Shell-Standalone/README.md) · [配置模板](AIX-Shell-Standalone/mapping.config)

# v1.7 · AIX 独立 Shell 版

- `preview` 完成后自动生成可筛选的两页 Excel，无需执行 `apply`。原表和源附件保持不变。
- `Mapping Preview` 按原行号列出匹配、未找到、无效和目录冲突等结果，显示原因、源文件数和预计目录。`Source Files` 列出扫描到的每个文件、完整路径、匹配行数和对应目录数。
- `check` 增加预览样例验证。具备 `zip` 和 `unzip` 时会写出、重新打开并核对两个工作表。
- 支持 `--result` 指定新路径，已有文件不会被覆盖。没有 `zip` 或指定 CSV 输出时生成两份 CSV。
- 沿用 v1.6 配置和正式归档逻辑。[下载 v1.7](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.7/FileMappingTool-v1.7-AIX-Shell-Standalone.zip) · [查看使用说明](AIX-Shell-Standalone/README.md)

# v1.6 · AIX 独立 Shell 版

- 支持通过 `TEMP_DIR` 和 `--temp-dir` 选择临时目录。新模板使用脚本目录，排序也使用指定的临时空间。
- 增加阶段提示和可配置的定时提醒。默认每 30 秒显示一次当前阶段，部分阶段会显示实际处理计数。
- 捕获中断时提示当前阶段。归档已经开始时提示核对操作日志。补充后台预览和中断核对说明。
- 沿用原有匹配、归档和用户表规则。升级时保留原配置中的三个路径，仅增加两项新设置。
- [下载 v1.6](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.6/FileMappingTool-v1.6-AIX-Shell-Standalone.zip) · [配置模板](AIX-Shell-Standalone/mapping.config) · [使用说明](AIX-Shell-Standalone/README.md)

# v1.5.1 · AIX 独立 Shell 版

- 针对 `preview` 能读取原表、`check` 却报告 `AWK XLSX reader: FAILED` 的情况，自检现在与预览一样从临时文件读取 XML，并显示出错阶段和详细原因。
- 分别在独立临时目录核对两份示例工作簿。两份均验证通过时，输出 `XLSX write and read-back (2 workbooks): OK`。
- 文件匹配、归档规则、六列用户表和配置格式保持不变。升级只需替换 `file-mapping.sh`。
- [下载 v1.5.1](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.5.1/FileMappingTool-v1.5.1-AIX-Shell-Standalone.zip) · [查看使用说明](AIX-Shell-Standalone/README.md)

# v1.5 · AIX 独立 Shell 版

- 修复 AIX 连续写两份 XLSX 时无法删除当前工作目录的问题。现在先退出打包目录再清理。写 Excel 前会用样例连续生成两份表，具备 unzip 时重新读取并核对。
- 用户表改用六列英文表头。F 列 `remark` 在归档完成后写入 `mapped` 或具体原因。用户表与内部结果、操作日志使用同一批转移结果。
- 新增 `report --log`，使用原始输入表和对应批次的旧日志补出两份报表，不移动附件。旧日志没有记录的行会标明未记录转移。
- [下载 v1.5](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.5/FileMappingTool-v1.5-AIX-Shell-Standalone.zip)，内含脚本、[mapping.config](AIX-Shell-Standalone/mapping.config) 和[使用说明](AIX-Shell-Standalone/README.md)。仍兼容旧的 `mapping.conf`。
- 后续只维护独立 Shell。保留 Java 和依赖 JAR 的历史版本。

# v1.4.1 · AIX 独立 Shell 版

- 修复部分 AIX 环境下 `awk` 在 `row_ended` 第 186 行报语法错误的问题。脚本先确定分隔符，再交给 `printf` 输出。
- `check` 使用内置样例测试文件名匹配和结果生成。有 `unzip` 时测试 Excel 读取，有 `zip` 和 `unzip` 时还会写出并重读示例报表。
- [下载 v1.4.1](https://raw.githubusercontent.com/slybc1/file-mapping-tool/main/AIX-Shell-Standalone/downloads/v1.4.1/FileMappingTool-v1.4.1-AIX-Shell-Standalone.zip) 后只需替换脚本，按[四步说明](AIX-Shell-Standalone/README.md)操作。原有表格和配置可以继续使用。

# v1.4 · AIX 独立 Shell 版

- 用 `sh file-mapping.sh --version` 核对脚本版本。`check` 和 `--help` 也会显示版本号。
- 从本版起停止维护 Windows Python 版。主分支移除 Python 源码、依赖清单和构建脚本。历史版本继续保留，Java v1.3.2 及其 Shell 启动器不变。

- 修正工作簿路径中的斜杠处理，解决部分 AIX 环境运行 `preview` 时出现的 `awk: 0602-521 [] imbalance` 错误。
- 检测到 `unzip` 时，`sh file-mapping.sh check` 会用内置样例测试 Excel 读取程序。看到 `AWK XLSX reader: OK` 后，再执行 `sh file-mapping.sh preview` 核对实际数据。
- 更新时只需替换 [file-mapping.sh](AIX-Shell-Standalone/file-mapping.sh)，保留原映射表和配置文件。详见[独立 Shell 使用指南](AIX-Shell-Standalone/README.md)。
- 支持 UTF-8 CSV 输入和输出。服务器具备 `unzip` 和 `zip` 时也可读写 Excel 工作簿。

# v1.3.2

- AIX 的 Java 和 Shell 两种方式在正式执行时自动生成独立的 `*_mapping_table.xlsx`。用户表只包含业务类型、业务编号、附件原名、服务器文件名、文件创建时间。内部结果工作簿与 CSV 日志另存。
- 业务编号优先使用 `BUSINESS_NUMBER`。归档文件夹继续按原有的编号规则创建。对照表按输入顺序保留重复和未匹配的记录。
- Shell 启动脚本支持 `check`、`preview`、`apply`，可通过 `mapping.conf` 设置 Java 和数据路径，并兼容原有参数。
- 新增 [AIX Java JAR 指南](AIX-Java/JAR-Guide.md) 和 [AIX Shell Script 指南](AIX-Java/Shell-Guide.md)。

# v1.3.1

- AIX 版自动优先识别 `STORED_FILE_NAME`。显式指定 `--file-column` 时使用指定的列。
- 支持 `FILE_CREATE_DATETIME` 中的 Db2 时间戳，避免把有效的归档记录判为无效。

# v1.3.0

- 新增 AIX Java 命令行版。运行包内含 Excel 读写依赖，使用 Java 8 或更高版本启动。
- 默认递归扫描源目录及所有子目录，按完整文件名匹配，并按原有的年份、业务类型和编号规则归档。
- 支持只读预检查、同名文件自动编号、结果 Excel 和 CSV 日志。

# v1.2.0

- 自动读取 `FILE_CREATE_DATETIME` 和 `GC_CTX_TYPE_CD`，按年份、业务类型和编号建立目录。工作表有 `CTX_ID` 时自动使用该列，否则使用界面选择的编号列。
- 同一年、同一类型、同一编号的多行共享一个目录。跨年份或类型的相同编号各自归档。
- 旧表仍支持按编号平铺。分组列缺失一列或重复时预检查会报错。无效日期、类型或编号写入结果 Excel。
- 没有可移动文件时可单独生成结果 Excel，便于排查未匹配或无效的行。

# v1.1.0

2026-10-27 发布，包含 2026-09-29 的核心修复和新增的 Python 运行版。

- 新增 Python 运行版 ZIP，提供独立环境安装、双击启动、离线依赖安装和诊断日志。
- 新增 SOURCE_EDITION.md，说明安装步骤、IT 部署和常见故障处理。

- 文件名匹配固定为严格区分大小写，包括扩展名。
- 同一附件名对应多个 WO 时，分发独立副本到每个 WO 文件夹，全部成功后删除源文件。
- 修复多个来源同名文件仅处理第一份的问题；每个来源都会处理。
- 目标文件采用排他创建或硬链接创建，已有文件自动编号保留，禁止覆盖。
- 按 WO 和完整文件名分别汇总处理结果；失败或取消保留尚未完成分发的源文件。
- Windows 下仅大小写不同的 WO 编号视为目录冲突，预检查会阻止这些行。
- 取消后需重新预检查；已完成的文件保留，重新运行时会自动编号，请先核对日志。

验证：4 项核心回归测试、PySide6 界面 smoke test。

下载 Windows ZIP 后先解压，再运行 FileMappingTool.exe。
