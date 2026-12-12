# Excel 拆表工具

按关键列拆分数据行，或按关键行拆分数据列。每个关键字生成一个独立的 `.xlsx` 文件，或合并为一个工作簿中的多个工作表。表头、表尾、左右固定列会复制到每个结果里，单元格格式、公式、合并单元格和打印设置随保留的行列一起调整。

程序是单个可执行文件，不依赖 Python。Windows 与 macOS 的安装包由 CI 在对应系统上编译。

## 图形界面

直接运行程序（不带参数）打开中文界面：

- 左侧选择源文件、工作表和输出目录，设置拆分方式、固定行列数和关键行列。
- 右侧预览表格。按列拆分时单击列标题设为关键列；按行拆分时单击某一行设为关键行。右键可把该行或该列设成表头、表尾或左右固定列的分界。
- “拆分对象”里勾选要输出的分组，支持全选、全不选、反选。列表里的文件名或工作表名与实际写入一致：输出目录里已经有同名文件时会自动编号。
- 输出方式可选“每个对象一个文件”，或“合并为一个工作簿”（`源文件名_拆分.xlsx`，每个对象一个以关键字命名的工作表）。
- 文件命名规则默认为 `{文件名}_{关键字}`，可用 `{文件名}`、`{关键字}`、`{序号}`、`{工作表}`。
- 读取、预览和拆分在后台进行，可取消。取消或失败不会留下这一次的输出文件。
- 界面记住拆分方式、行列参数、输出方式、命名规则和上次打开的文件夹，位置与旧版相同：Windows 为 `%APPDATA%\ExcelSplitter\settings.json`，macOS 为 `~/Library/Application Support/ExcelSplitter/settings.json`。
- 快捷键：Ctrl+O（macOS 为 Command+O）打开文件，F5 重新读取，Ctrl+Enter（macOS 为 Command+Enter）开始拆分，Esc 取消。

自动识别的表头会复制到所有分组。拆分前请在预览中确认表头不含首条业务数据。修改源路径或拆分规则后，需要等新预览完成才能开始拆分。如果预览后用 Excel 或 WPS 修改了源文件，程序会停止拆分并提示按 F5 重新读取。

固定行列数可以为 0，关键行列序号从 1 开始。空白关键字单独成组。文字两端空格会忽略，数字与相同文字、`3.0` 与 `3` 归为同组，日期关键字按 `2026-09-25` 分组和命名。

## 命令行

参数与原来的 Python 版相同。命令行缺少必要参数时返回错误（退出码 2），不会打开界面。拆分失败退出码为 1。

按关键列拆分：

```text
excel-splitter --input "分配表.xlsx" --sheet "分配" --header-rows 3 --footer-rows 1 --key-column 7
```

按关键行拆分：

```text
excel-splitter --input "季度统计.xlsx" --mode row --header-cols 1 --footer-cols 1 --key-row 2
```

只列出分组、只输出部分分组、自定义文件名，或合并为一个工作簿：

```text
excel-splitter --input "分配表.xlsx" --header-rows 3 --key-column 7 --list-groups
excel-splitter --input "分配表.xlsx" --header-rows 3 --key-column 7 --group 财务科 --group 预算科 --name-template "{序号}_{关键字}_2026Q3"
excel-splitter --input "分配表.xlsx" --header-rows 3 --key-column 7 --single-workbook
```

| 参数 | 含义 |
| --- | --- |
| `--input` | 输入文件；命令行运行必须提供 |
| `--sheet` | 工作表名称；默认第一个数据工作表 |
| `--mode` | `column` 拆数据行（默认），`row` 拆数据列 |
| `--header-rows` / `--footer-rows` | column 模式的固定表头、表尾行数；表尾默认 0 |
| `--key-column` | column 模式的分组关键列 |
| `--header-cols` / `--footer-cols` | row 模式的左右固定列数；右侧默认 0 |
| `--key-row` | row 模式的分组关键行 |
| `--output-dir` | 输出目录；默认源文件旁的 `split_output` |
| `--group` | 只输出该关键字，可重复；关键字不存在时报错 |
| `--name-template` | 文件命名规则，默认 `{文件名}_{关键字}` |
| `--single-workbook` | 合并为一个工作簿；不能与 `--name-template` 同时使用 |
| `--list-groups` | 只列出拆分对象及其行列数，不生成文件 |

## 输出和保留范围

输出一律是真正的 `.xlsx`。只包含选中的工作表，隐藏的源表在输出中改为可见。

直接读取 `.xlsx`、`.xltx`，以及不含 VBA 的 `.xlsm`、`.xltm`，还有 xlsx 内核（本身是 zip）的 `.et`。模板会转成普通工作簿。

`.xls` 和不是 xlsx 内核的 `.et` 不会直接解析。程序会调用本机 LibreOffice（`soffice`），在 Windows 上若没有 LibreOffice 再尝试 Excel 或 WPS 的 COM 接口，把文件转成 `.xlsx` 之后再拆。转换后的保真度取决于转换器，复杂的旧格式文件请对照原件。

保留并随拆分调整的内容：

- 单元格字体、填充、边框、对齐、保护、数字格式和富文本。每个输出文件的共享字符串表只收录该文件实际使用的条目。
- 批注、行高列宽、隐藏和分组、工作表保护、主题、1900/1904 日期系统。批注只保留实际使用的作者，未使用的自定义数字格式代码替换为通用格式。
- 合并区域随保留行列收缩；起始单元格被删掉时，文字和格式挪到剩余区域的左上角
- 打印区域、打印标题、冻结窗格、分页符、筛选范围和筛选列。按关键列拆分行时，普通筛选列表仅保留输出区域内能匹配的值。日期分组、自定义筛选条件等规则仍保留。
- 普通条件格式和数据验证，公式按保留行列调整
- 公式中的 A1 引用、绝对引用、整行整列引用，以及输出里用到的命名区域。文字和函数名不会被改掉。单独指向已删除单元格的引用写成 `#REF!`

合并为一个工作簿时，工作表用关键字命名：去掉 `\ / ? * [ ] :`，截断到 31 个字符，重名自动编号。公式里的原工作表名改成新工作表名，用到的名称改成工作表级名称。打开时只有第一个工作表处于选中状态。

指向本表的超链接随保留行列调整，指向被删单元格的显示 `#REF!`。指向其他工作表的超链接原样保留，不会因此中断整批拆分（输出工作簿不含那张表，链接不会跳转）。这是仓库里尚未合并的 [#2](https://github.com/lyfhc0305/excel-splitter/pull/2) 所报告的问题，本版已按该结论处理。拆分对象列表里的文件名也会把输出目录中已有文件算进去，避免预览名和实际文件名不一致。

**公式结果由 Excel 或 WPS 打开文件后重算。本程序不计算公式，也不保留旧的计算缓存。**

遇到下面的内容会说明原因并停止本次输出，避免静默丢掉：

- 分组关键单元格是公式或错误值
- 公式引用其他工作表、外部工作簿，或使用无法解析的名称、结构化引用、`INDIRECT` / `OFFSET`
- 分组关键字或保留区域涉及数组公式、数据表公式（包括只保留部分结果的情况）
- VBA 宏，或选中工作表中的图表、图片、数据透视表、Excel 表对象
- 只写在扩展标记里、程序无法随行列改写的条件格式或数据验证

## 自己编译

需要 Rust 1.100（仓库里的 `rust-toolchain.toml` 会选定版本）。

```text
cargo build --release
```

生成的文件是 `target/release/excel-splitter`（Windows 上为 `excel-splitter.exe`）。在 macOS 上如需打包为可直接双击且带图标的原生 `.app` 应用包（无 Terminal 黑框），可运行：

```bash
./scripts/build_macos_app.sh
# 产物：dist/Excel 拆表工具.app 与 dist/excel-splitter-v*-macOS-app.zip
```

Linux 上编译界面需要 `pkg-config`、GTK 3 和 xkbcommon 的开发包。Windows 目标会静态链接 C 运行库，不需要另装 VC++ 运行库。macOS 使用系统自带的窗口框架。

中文界面使用随程序打包的 Droid Sans Fallback 字体，不依赖系统里某一种中文字体文件。

## 测试

```text
cargo test
cargo clippy --all-targets -- -D warnings
python -m pip install openpyxl==3.1.5
python tests/parity_with_python.py
python tests/output_regressions.py
```

`cargo test` 覆盖公式改写、命名、分组、日期关键字，以及一份带样式和公式的样例表。`tests/parity_with_python.py` 用 openpyxl 生成带中文、多行表头、合并单元格、边框、数字格式、批注、超链接、条件格式和数据验证的表，分别用旧的 Python 实现和本程序拆分，再逐项对照结果。

`tests/output_regressions.py` 在两种输出模式下分别检查带函数的范围引用、动态引用和数组公式拦截、XML 命名空间、批注作者与筛选值隔离，以及多区域条件格式和数据验证。

CI 会运行上述测试和 clippy，并在 Windows、macOS 上分别打出单文件程序作为构建产物。

## 旧的 Python 代码

Python 实现保留在 [`legacy/python`](legacy/python)，没有删除。对照测试还要用它生成基准结果，短期也可以对照旧行为。日常使用请改用本目录的 Rust 程序。旧版的审阅记录仍见 [REVIEW.md](REVIEW.md)，变更摘要见 [CHANGELOG.md](CHANGELOG.md)。
