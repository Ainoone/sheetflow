# sheetflow

`sheetflow` 是一套由 Excel 工作表驱动的办公自动化工具：从工作表级命名区域读取数据，选择 Word 或 Excel 模板，生成工商登记、税务申报、个税、报表填充及发票报表。

项目由 Python 包 `sheetflow`、五个 Excel 入口脚本和内置模板组成。Excel 提供数据录入与运行入口；Python 负责数据转换、周期划分、模板渲染、输出目录、归档及发票报表生成。

## 五条业务流程

五条流程共享底层能力，但不穿过一个总管道：工商由 `pipeline.process_sheet` 串联；税务与数据分析按各自规则组织；发票入口不读命名区域，直接取调用者工作簿交给纯函数层。

### 1. 创建命名区域

`namedrange.xlsx → namedrange.main → build_named_range_map → create_sheet_named_ranges → 保存输入工作簿`

配置表提供 `Named`、`Range`、`Sheet_Name`；名称与地址数量一致，名称按不区分大小写查重。覆盖已有名称时，新定义失败会尝试恢复原定义；批量创建不是事务，入口只在全部成功后保存。

### 2. 工商 Word 文档

`工商.xlsx → 工商.main → process_sheet（读取命名区域 → 数据与模板预检 → RecordSet → render_docx）`

`Template` 选择 Word 模板，其余命名区域作为模板字段。字段全为标量时生成一份文档；全为等长列表时按行生成多份文档。文件名由 `CN` 生成，例如 `公司名称.docx`。流程先检查工作表、数据形状、模板与批次文件名，再创建输出目录；列式数据只跳过所有字段都为 `None` 的行，可选字段为空的记录仍保留。

### 3. 税务 Word 与个税压缩包

`税务.xlsx → 税务.main → generate_period_range → 按 Template 分流`

普通模板名搜索同名 Word 模板，把公共字段与每期 `start`、`end` 组合成记录，文件名为 `CN 前六个字符_结束年份年结束月份月.docx`。`个税压缩包` 调用 `generate_personal_income_tax`：起始年份小于 2019 用 `2018.xls`，否则用 `2019.xls`；生成 `YYYY_MM.xls` 后压缩为同名 ZIP、移到年份目录并删除已归档的 `.xls`。入口先校验日期与频率；Word 分支在创建目录前预检模板、非空 `CN` 与文件名；个税分支在启动 Excel 前检查周期开始年月不重复。

### 4. Excel 报表填充

`数据分析.xlsx → 数据分析.main → NamedRangeDict → require_template → write_template_fields → 保存输出工作簿`

`Template` 选择 `.xlsx` 模板；可选 `Sheet` 指定目标工作表，默认首表。其余字段逐一写入同名区域或对应单元格地址，任一字段写入失败都不保存正式输出。成功时生成 `DONE_模板名.xlsx`。如果运行时停留在 `named range` 配置表，入口会切换到第一个非配置表；业务表必须有工作表级 `Template`。

### 5. 发票报表（公司汇总 + 发票明细）

`invoice.xlsx → invoice.main → read_invoice_base → plan_invoice_report → create_output_dir_for_workbook → write_clean_invoice_report`

- **输入**：一份「全量发票查询」导出（`.xlsx`），固定表 `信息汇总表`、`发票基础信息`，专项表可选并留在底稿；分析只读 `发票基础信息`，末行必须是 `合计行`。
- **方向**：只由识别号唯一性判定：购方识别号 1 种、销方多种 → 取得；销方 1 种、购方多种 → 开具；其余报 `ERR_INVOICE_DIRECTION`。
- **输出**：在源目录的时间戳子目录生成只含 `公司汇总`、`发票明细` 的干净交付版；文件名 `{公司}_{取得|开具}_发票汇总.xlsx`；源工作簿只读、字节不变，作为底稿。
- **限制**：只有 1 张发票或 1 个对手方时方向不可判；输入只接受 `.xlsx`。

## 架构与目录

```mermaid
flowchart TD
    A[Excel 工作簿：活动表与命名区域] --> B[xlwings Run main]
    B --> C[py_script：五个入口]
    C --> D[named_ranges / records / time_period]
    C --> I[invoice：读取调用者工作簿]
    I --> R[invoice_report：方向与报表计划]
    R --> W[invoice_workbook：渲染交付版]
    W --> T[invoice_template / generator / excel 原语]
    D --> E[Word：pipeline / tax_documents / render]
    D --> F[Excel：excel_template / personal_income_tax / autozip]
```

```text
sheetflow/
├── src/sheetflow/        # Python 包：流程模块与内置模板
├── py_script/            # 五个 Run main 入口
├── scripts/              # 仓库工具
├── tests/                # 模块行为与入口测试
├── README.md
└── pyproject.toml / uv.lock
```

源码目录与业务工作目录可以分开；业务输入工作簿不属于包内模板，不会因安装 wheel 自动创建。

## 安装与 Run main

需要 Python 3.11+、uv、以及可由 xlwings 操作的本地安装的 Microsoft Excel。

### xlwings 配置

xlwings 按「工作簿配置表 → 同目录 `xlwings.conf` → 用户配置文件」的顺序读取。用户配置文件不存在时创建；`<项目绝对路径>` 替换成项目实际绝对路径。

**Windows**

```text
"SHOW CONSOLE","False"
"INTERPRETER_WIN","<项目绝对路径>\.venv\Scripts\python.exe"
"PYTHONPATH","<项目绝对路径>\py_script"
```

**macOS**

```text
"SHOW CONSOLE","False"
"INTERPRETER_MAC","<项目绝对路径>/.venv/bin/python"
"PYTHONPATH","<项目绝对路径>/py_script"
```

迁移目录后同步调整这两条路径。`PYTHONPATH` 用于定位 Run main 入口，`sheetflow` 包本身由所选 Python 环境提供。

### 在 Excel 中运行

1. 保存工作簿，文件名主名与入口脚本相同；发票入口必须精确 `invoice.xlsx`。
2. 激活提供配置或业务数据的工作表；发票入口不读命名区域。
3. 点击 xlwings 功能区的 **Run main**。加载项导入与工作簿同名的 Python 模块并调用 `main()`。
4. 根据业务流程检查生成文件，或检查命名区域是否创建成功。

| 工作簿主名 | 入口 | 必需配置及数据 |
| --- | --- | --- |
| `namedrange` | `py_script/namedrange.py` | `Named`、`Range`、`Sheet_Name` |
| `工商` | `py_script/工商.py` | `Template`、用于文件名的 `CN`、所选模板的业务字段 |
| `税务` | `py_script/税务.py` | `Template`、`start`、`end`、`freq`，以及所选流程的业务字段；Word 分支使用 `CN` |
| `数据分析` | `py_script/数据分析.py` | `Template` 和待写入字段；可选 `Sheet` |
| `invoice` | `py_script/invoice.py` | 无命名区域；工作簿自身就是一份「全量发票查询」导出，主名必须是 `invoice.xlsx` |

**文件名必须精确。** `invoice (1).xlsx`、`invoice - 副本.xlsx` 这类副本名会让 Run main 导入失败：加载项按主名找 `invoice.py`，主名带后缀就找不到同名模块。

避免在工作簿目录和配置的脚本目录同时放置不同版本的同名入口模块，以免导入到意外版本。入口依赖 Excel caller 上下文，直接执行 `python 工商.py` 不等同于点击 Run main。

## 数据与输出约定

- `NamedRangeDict` 只读取当前工作表的工作表级名称，不读工作簿级全局名称；Excel 日期转 `datetime.date`，空单元格读 `None`。
- 税务 `freq`：`M` 自然月、`Q` 自然季度、`Y` 自然年、`N` 整段；起止顺序颠倒自动交换；`M/Q/Y` 扩展到覆盖输入区间的完整自然周期。
- `Template` 填不含扩展名和路径分隔符的纯模板名，例如 `企业所得税`；从包内 `Template/` 递归按完整文件名精确匹配；缓存最多保存 128 组成功结果。
- 输出目录由 `RunDirectoryManager` 创建：通常以工作簿所在目录为基础；直接子项达到默认阈值 5 时优先系统桌面；目录权限或磁盘错误报 `ERR_OUTPUT_DIR`。
- Word 输出名按 Windows 规则检查非法字符、路径分隔符、保留名称及结尾空格或句点；批量处理不承诺整体回滚。

## 错误与限制

`user_errors.py` 统一错误码与文本格式；入口返回带 `ERR_*` 前缀的 ASCII-safe 文本，并在 `CN_ESCAPED:` 后附中文说明。其他异常由 `run_main` 包装为 `ERR_RUN_MAIN_FAILED`。

下表是全部已注册错误码，新增或删除错误码时必须同步更新本表（测试会校验）。

| 错误码 | 含义 |
| --- | --- |
| `ERR_MISSING_NAMED_RANGE` | 缺少必需命名区域 |
| `ERR_NAMED_RANGE_MAP` | Named/Range 长度不一致、名称不是文本或名称重复 |
| `ERR_NAMED_RANGE_PARTIAL` | 命名区域批量创建部分失败，入口未保存工作簿 |
| `ERR_NAMED_RANGE_RESTORE_FAILED` | 命名区域覆盖失败且旧定义恢复失败 |
| `ERR_NO_NAMED_RANGES` | 当前工作表没有命名区域（工商流程） |
| `ERR_TEMPLATE_NOT_FOUND` | 找不到模板 |
| `ERR_TEMPLATE_NAME` | 模板名为空、包含路径或不是有效的纯模板名 |
| `ERR_TEMPLATE_TYPE` | Word 渲染收到不支持的模板文件类型 |
| `ERR_TEMPLATE_WRITE_FAILED` | Excel 模板字段写入失败 |
| `ERR_PERMISSION_DENIED` | 读取 Word 模板字节时遇到权限异常 |
| `ERR_INVALID_PATH` | 指定目录路径无效，或工作簿没有绝对保存路径 |
| `ERR_FILE_NOT_FOUND` | 指定文件不存在 |
| `ERR_NOT_A_FILE` | 指定路径不是文件 |
| `ERR_SEARCH_PATH` | 模板搜索路径无效 |
| `ERR_OUTPUT_DIR` | 无法创建输出目录，或归档流程收到无效目录 |
| `ERR_OUTPUT_PATH` | 输出路径无效、批内重名，或输出文件已存在 |
| `ERR_MIXED_RECORD_SHAPE` | 记录集同时混用了列表字段和标量字段 |
| `ERR_RECORD_DATA_TYPE` | 记录集输入不是映射 |
| `ERR_RECORD_KEY_TYPE` | 记录集列名不是字符串 |
| `ERR_RECORD_COLUMN_TYPE` | 记录集列值不是列表 |
| `ERR_RECORD_LENGTH_MISMATCH` | 记录集各列长度不一致 |
| `ERR_ARCHIVE_PARTIAL` | 批量压缩失败或多个源文件对应同一压缩包 |
| `ERR_INVOICE_COLUMNS` | 发票基础信息缺少必需列 |
| `ERR_INVOICE_EMPTY` | 扣除合计行后没有发票数据 |
| `ERR_INVOICE_DIRECTION` | 无法由识别号唯一性判定取得/开具 |
| `ERR_INVOICE_RECON` | 合计行金额/税额非法、对账不一致，或金额列无法数值化 |
| `ERR_SOURCE_SHEET` | 找不到「发票基础信息」源工作表，或无法读取源工作簿 |
| `ERR_RUN_MAIN_FAILED` | Run main 捕获到未格式化异常 |

已知限制：

- 只有 1 张发票或 1 个对手方时，购方与销方识别号都只有一种，方向判不出来，报 `ERR_INVOICE_DIRECTION`。
- 抬头异常只覆盖**本公司名称**维度；识别号错误的票不在导出文件中，错误名称若成为众数也无法识别。
- 输入只接受 `.xlsx`；旧式 `.xls` 先另存为 `.xlsx`。
- 发票报表不做税务合规判断、不校验发票真伪。
