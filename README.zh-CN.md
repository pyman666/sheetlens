# sheetlens

[English](README.md) | 简体中文

**面向业务模型的、由声明式契约驱动的确定性 Excel 抽取库。**

`sheetlens` 是一个聚焦的 Python 库：把业务方自己维护的 Excel 模板，稳定地转换成机器可读的数据行。你先用带版本的 spec 声明业务字段契约和表格布局，`sheetlens` 将其编译成配置，并执行确定性的抽取流程。

> **这是业务建模工具，不是识别模型。**
> `sheetlens` 不参与 OCR、通用表格识别或“和你的电子表格聊天”之类的 benchmark。
> 它面向业务侧真正的问题：显式字段契约、可复现输出、可审计的布局变更，以及对工作簿中实际业务模型的校验。

默认路径 **0 次 LLM 调用**。可选、需显式导入的 LLM 扩展层可以在调用方注入聊天客户端后生成经过校验的 spec 或提议结构修复；除此以外不会自动调用模型。核心包不包含 Web 框架、鉴权、数据库、Redis、任务队列或任何客户专属代码。

### 这个设计针对的两个真实业务 Excel 痛点

- **工作簿很大，模型处理又慢又费 token。** 业务 Excel 往往体量很大，把整个工作簿塞给 LLM 无论时间还是 token 成本都很高。`sheetlens` 把常规路径做成纯确定性的 Python 处理：**0 token**。即使 Python 规则兜不住新布局，可选的 LLM 也绝不会读取整个工作簿——它只查看有界的“骨架”（sheet 元数据、小窗口行数据、关键词命中以及经过校验的工具结果），并给出配置提议交给 Python 校验。因此 token 用量和耗时都很低。
- **进入 ERP 的数据对幻觉零容忍。** 业务 Excel 的数据经常直接进入 ERP、库存或计划系统；一个凭空编造的数字或日期，比一次失败更糟。`sheetlens` 把模型输出挡在数据路径之外：每一行结果都由确定性的 Python 抽取直接从单元格生成。可选的 LLM 可以提议 spec 或 config 增量，但绝不会写入结果行；Python 会用 `preview_spec` 或“应用 override 后重跑抽取”来验证每个提议，失败即拒绝。即使没有 LLM，确定性流程依然可以端到端运行。

---

## 为什么需要它

业务 Excel 不是普通表格，它们往往承载着真实业务规则：

- 按月记录物料出库的台账（长表）；
- 每行一个零件号、每列一个日期的需求矩阵（宽表）；
- 多级表头、合并单元格分组、隐藏的噪音行，以及模板漂移。

识别类工具试图从工作簿中“猜”结构。业务系统需要的是相反的契约：

1. **声明**输出字段及其对应的 Excel 列。
2. **编译**声明为确定性的引擎配置。
3. **抽取**：用 Python 规则生成数据行。
4. **校验**：先在样本工作簿上验证，再投入生产。
5. **重放**：同一份 spec 在任何地方执行，得到相同结果。

`sheetlens` 就是这套闭环：接口面积小，不依赖服务端基础设施。

---

## 功能范围

| 包含 | 不包含 |
|---|---|
| 通过 `openpyxl` / `pandas` 读取 `.xlsx` | OCR、PDF 解析、旧版 `.xls` |
| 长表抽取（一行一条记录） | 通用表格识别 benchmark |
| 宽表反透视（id 字段 + `data` 列表） | 聊天 UI、文档工作流、鉴权 |
| 多工作表拼装（`AssemblerConfig`）、自定义规划抽取（`CustomExcelConfig`）与日期列探测（`date_columns`） | 服务端编排、多租户任务队列 |
| 合并单元格填充、隐藏行/列剔除、行/列过滤 | SQLAlchemy、Redis、FastAPI、任务队列 |
| 声明式 `LongSpec` / `WideSpec` + 编译 | 客户专属字段目录 |
| 确定性预览与问题报告 | 抽取路径中的隐藏 LLM 调用 |
| 带版本的 JSON 配置存储 | 数据库持久化 |
| 可选的注入客户端 spec 生成与闭环修复 | Provider SDK 适配器、隐藏 LLM 调用、内置 API Key、provider 配置目录 |
| CLI（`preview`、`extract`、`validate-spec`） | 真实业务数据或客户工作簿 |

本仓库中的所有演示工作簿都是合成、虚构的数据。

---

## 安装

需要 Python 3.11 及以上：

```bash
pip install sheetlens
# 或
uv add sheetlens
```

包本身不依赖任何 provider SDK。可选的 `sheetlens.llm` 层也没有
`[llm]` extra，也不内置 provider 适配器；它只定义一个小型 `ChatClient`
接口，由业务层用自己已有的 SDK 客户端实现。

在仓库内开发：

```bash
# 在仓库根目录
uv sync --extra dev
```

默认路径**零 LLM 依赖**；`import sheetlens` 不会导入 `sheetlens.llm`。`import sheetlens.llm` 也不会导入 `httpx`、`openai`、`litellm`、`google.genai` 或任何其他 provider SDK，因为库内完全没有 provider 适配器；业务层按需在自己的应用里安装并持有 SDK 客户端。

---

## 快速开始（CLI）

```bash
# 在仓库根目录，用 uv 运行本地命令
# 1) 不读工作簿，直接校验并编译 spec
uv run sheetlens validate-spec --spec examples/long_spec.json

# 2) 在样本工作簿上预览 / 验证
uv run sheetlens preview examples/demo_long.xlsx --spec examples/long_spec.json

# 3) 确定性抽取（根据 spec.layout 自动选择 long / wide 引擎）
uv run sheetlens extract examples/demo_wide.xlsx --spec examples/wide_spec.json
```

如果已通过 pip/uv 安装，把 `uv run sheetlens` 换成 `sheetlens` 即可。

演示文件可通过以下命令重新生成：

```bash
uv run python examples/make_demo.py
```

演示 spec 说明：

- `examples/long_spec.json`：带顶部 banner、`sheet` 指定为 `出库明细`、`header_row=2`；包含混合日期格式、Excel 日期单元格、可选 `note` 字段和数量为 0 的行。
- `examples/wide_spec.json`：带日期动态列、隐藏噪音行、空主键噪音行的宽表。

生成出的演示结果大致为：

```json
{
  "rows": [
    {"partNo": "DEMO-P001", "date": "2026-01-05", "qty": 120, "note": "正常出库"},
    {"partNo": "DEMO-P002", "date": "2026-01-06", "qty": 1250, "note": null},
    {"partNo": "DEMO-P003", "date": "2026-01-07", "qty": 88, "note": "Excel 日期单元格"},
    {"partNo": "DEMO-P004", "date": "2026-01-08", "qty": 0, "note": "零数量"}
  ],
  "via": "python",
  "meta": {
    "date_report": {
      "date_column": "date",
      "target_date_format": "%Y-%m-%d",
      "source_date_format": "mixed (%Y-%m-%d, %Y/%m/%d, datetime_cell (Excel cell has a date type), %Y%m%d)",
      "source_matches_target_format": false,
      "total_rows": 4,
      "parsed_rows": 4,
      "unparseable_rows": 0,
      "unparseable_samples": []
    }
  }
}
```

### CLI 命令与参数

```text
sheetlens <command> ...

命令：
  validate-spec   校验 spec 并编译为配置，不需要工作簿
  preview         在工作簿上编译并预览 spec，输出预览报告
  extract         运行确定性抽取

公共参数：
  --spec PATH|-   必填。spec JSON 文件路径；传 `-` 表示从 stdin 读取 UTF-8 JSON
  --label LABEL   配置标签，用于诊断和生成的配置名（默认 preview / extract / spec）
  --output FILE   可选。把输出 JSON 写入文件，而不是打印到 stdout

preview / extract 还需要位置参数：
  workbook        待读取的 .xlsx 文件路径
```

退出码与输出约定：

- `0`：命令成功；`preview` 只有在 `report.ok == true` 时返回 `0`。
- `1`：`preview` 成功生成了报告，但报告 `ok == false`（例如必填字段为空或日期无法解析）；报告仍会输出。
- `2`：spec 非法、JSON 解析失败、文件读取失败或抽取失败；错误 JSON 写到 stderr。

错误输出形态：

```json
{
  "ok": false,
  "error": "human-readable reason",
  "type": "ExtractionFailure",
  "ctx": {}
}
```

CLI 输出兼容 UTF-8，Windows 终端使用旧代码页时也不会丢失中文。

---

## Python API

### 长表基本流程

```python
from sheetlens import compile_config, extract_long, parse_spec, preview_spec

raw = open("examples/demo_long.xlsx", "rb").read()
spec = parse_spec(open("examples/long_spec.json", encoding="utf-8").read())

config = compile_config("monthly-issue", spec)

# 建议先预览验证，再接入生产；预览本身不会调用 LLM。
report = preview_spec(raw, spec, label="monthly-issue")
print(report.ok, report.coverage, [issue.code for issue in report.issues])

result = extract_long(raw, config)
for row in result.rows:
    print(row)
# {'partNo': 'DEMO-P001', 'date': '2026-01-05', 'qty': 120, 'note': '正常出库'}
# ...
```

### 宽表基本流程

```python
from sheetlens import compile_config, extract_wide, parse_spec, preview_spec

raw = open("examples/demo_wide.xlsx", "rb").read()
spec = parse_spec(open("examples/wide_spec.json", encoding="utf-8").read())
config = compile_config("weekly-demand", spec)

report = preview_spec(raw, spec, label="weekly-demand")
result = extract_wide(raw, config)

print(result.rows[0])
# {
#   'partNo': 'DEMO-P001',
#   'description': '前轴衬套',
#   'data': [
#       {'date': '2026-01-05', 'qty': 10},
#       {'date': '2026-01-06', 'qty': 12},
#       {'date': '2026-01-07', 'qty': 0},
#   ],
# }
```

### 返回值

`extract_long` / `extract_wide` 返回 Pydantic 模型 `ExtractionResult`：

```python
ExtractionResult(
    rows=[...],  # 普通 dict 列表；JSON 输出请用 model_dump(mode="json")
    via="python",  # 确定性路径；extract_with_repair 在修复成功后返回 "llm_repair"
    meta={...},  # long: date_report；wide: dynamic_columns
    override=None,  # 仅 via="llm_repair" 时携带已校验的 ConfigOverride
)
```

推荐序列化方式：

```python
payload = result.model_dump(mode="json")  # 所有 datetime/date 等会被正确序列化
```

`parse_spec` 接受三种输入：

- JSON 字符串；
- `dict`；
- 已经构造好的 `LongSpec` / `WideSpec`。

`compile_config(label, spec)` 会校验 label 并返回 `LongExcelConfig` 或 `WideExcelConfig`。label 规则：必须以字母或数字开头，只含 ASCII 字母、数字、`.`、`_`、`-`，最长 64 字符。

### 一站式调用

```python
from sheetlens import extract, parse_spec

spec = parse_spec(open("examples/long_spec.json", encoding="utf-8").read())
result = extract(raw, spec, label="monthly-issue")  # 按 spec.layout 自动分派
```

`extract(raw, spec, label=...)` 会编译 spec 并按布局分派到 `extract_long` / `extract_wide`；`apply_override(config, override)` 同理分派到 `apply_long_override` / `apply_wide_override`。包内含 `py.typed`，类型检查器可以直接读取注解。

### 先尝试、不抛业务异常

`try_extract_long(raw, config) -> (rows, NormalizeReport)` 和
`try_extract_wide(raw, config) -> (rows, dynamic_column_count)` 适合需要自行处理异常的调用方；已有 clean matrix 时可用 `try_extract_wide_from_matrix(matrix, config)`。`extract_*` 在此基础上包装成 `ExtractionResult`，对业务失败抛出 `ExtractionFailure`。

### 异常模型

```python
from sheetlens import ExtractionFailure, WorkbookReadError

try:
    result = extract_long(raw, config)
except ExtractionFailure as exc:
    print(exc.reason)  # 给人看的原因
    print(exc.ctx)  # 结构化诊断上下文，可交给调用方或可选的 repair_config / extract_with_repair
    print(exc.repairable)  # False 表示数据质量问题（如重复 id），不要送 LLM repair
except WorkbookReadError as exc:
    print(exc.reason)  # 文件损坏、sheet 不存在等
```

`extract_with_repair` 只会把 `repairable=True` 的 `ExtractionFailure` 送进模型；重复 id 等数据质量问题标记为 `repairable=False`，会直接重新抛出，不消耗 LLM 调用。

异常继承关系：

```text
ExcelExtractError
└── ExtractionError（带 reason / ctx）
    ├── ExtractionFailure（文件可读，但当前配置抽不出数据）
    └── WorkbookReadError（工作簿本身无法读取）
```

### 底层 API 与工具函数

包的公开入口还包括：

- 工作簿读取与骨架：`PyXL`、`PyExcel`、`build_clean_matrix`、`try_extract_wide_from_matrix`、`match_sheet`、`find_sheet`、`open_sheet`、`workbook_sheet_overview`、`ws_to_matrix`、`compact_skeleton`、`render_row_skeleton`；
- 配置模型：`ExcelConfig`、`HeaderConfig`、`FilterConfig`、`FilterBlock`、`AssemblerConfig`、`SheetSpec`、`SheetRepairSpec`、`AssemblyResult`、`CustomExcelConfig`、`CustomExecutor`、`CustomExtractionResult`；
- 多表与自定义抽取：`assemble_workbook`、`try_extract_custom`；
- 单元格/日期工具：`clean_cell`、`to_json_value`、`header_text`、`is_nullish`、`to_id_value`、`to_number`、`parse_cell_date`、`normalize_column`、`date_columns`、`ParsedCell`、`NormalizeReport`；
- spec 工具：`LongSpec`、`WideSpec`、`FieldBinding`、`parse_spec`、`compile_config`、`check_label`、`validate_fields`；
- 覆盖（config-delta）：`LongConfigOverride`、`WideConfigOverride`、`apply_long_override`、`apply_wide_override`；
- 存储：`ConfigRecord`、`ConfigStore`、`FileConfigStore`。

底层工作簿处理示例：

```python
import io

from sheetlens import (
    ExcelConfig,
    FilterBlock,
    FilterConfig,
    HeaderConfig,
    PyExcel,
    PyXL,
)

xl = PyXL(open("examples/demo_wide.xlsx", "rb").read(), sheet="需求")
config = ExcelConfig(
    row_filter=FilterConfig(
        axis="row",
        mode="skip",
        blocks=[FilterBlock(refer_index=1, refer_name="合计")],
    ),
    col_filter=FilterConfig(axis="column", mode="skip", before=2),
    header_config=HeaderConfig(rows=1, row=1),
)
matrix = PyExcel(xl, read_hidden=False, config=config).matrix
```

---

## 声明式 spec 详解

spec 是带 `layout` 判别字段的、经过校验的 JSON。顶层 `version` 目前固定为 `1`。

### `long` 长表

完整示例：

```json
{
  "version": 1,
  "layout": "long",
  "sheet": "出库明细",
  "header_row": 2,
  "date_key": "date",
  "date_format": "%Y-%m-%d",
  "description": "Synthetic monthly material issue report.",
  "notes": "",
  "fields": [
    {"key": "partNo", "column": "零件号", "label": "物料编号", "required": true},
    {"key": "date", "column": "日期", "label": "日期", "required": true},
    {"key": "qty", "column": "数量", "label": "数量", "required": true},
    {"key": "note", "column": "备注", "label": "备注", "required": false}
  ]
}
```

字段说明：

| 字段 | 说明 |
|---|---|
| `layout` | 固定为 `"long"` |
| `sheet` | 1-based 工作表序号或工作表名，默认 `1`；不能为布尔值或空名称 |
| `header_row` | 原始工作表中 1-based 表头行号，严格正整数，默认 `1` |
| `date_key` | 日期列对应的输出字段 key，必须存在于 `fields` 中，默认 `"date"` |
| `date_format` | 目标 Python `strftime` 格式，默认 `"%Y-%m-%d"`；必须非空、至少包含一个受支持指令且不能有游离 `%`，由 `LongSpec`、`LongExcelConfig` 与 `generate_spec` 统一校验 |
| `fields` | 字段绑定列表，1 到 64 项 |
| `description` | 业务含义说明，最长 1000 字符，默认空 |
| `notes` | 给配置修复/调用方参考的备注，最长 1000 字符，默认空 |

输出：每一条非空数据行对应一个扁平 dict。

`date_key` 字段会被规范化为 `date_format` 字符串；其他字段通过 `clean_cell` 清理空值，但不会强制做类型转换。输出行在返回前统一经过 `to_json_value` 递归归一化，保证可直接 JSON 序列化。

### `wide` 宽表

完整示例：

```json
{
  "version": 1,
  "layout": "wide",
  "sheet": "需求",
  "header_row": 1,
  "data_start_row": 3,
  "var_pattern": "^20\\d{2}-\\d{2}-\\d{2}$",
  "read_hidden": false,
  "primary_id": "partNo",
  "var_name": "date",
  "value_name": "qty",
  "block": {"车型": 1, "分组": 2},
  "var_header_rows": [1, 2],
  "description": "Synthetic daily demand matrix.",
  "notes": "",
  "fields": [
    {"key": "partNo", "column": "零件号", "label": "物料编号", "required": true},
    {"key": "description", "column": "说明", "label": "说明", "required": false}
  ]
}
```

字段说明：

| 字段 | 说明 |
|---|---|
| `layout` | 固定为 `"wide"` |
| `sheet` | 1-based 工作表序号或工作表名，默认 `1` |
| `header_row` | 清洗后矩阵（clean matrix）中的 1-based 表头行号，严格正整数，默认 `1` |
| `data_start_row` | 清洗后矩阵中的 1-based 数据起始行；省略时默认为 `header_row + 1`；若提供则严格整数且必须大于 `header_row` |
| `var_pattern` | 正则表达式，用于匹配非 id 表头单元格以发现动态值列；不能为空白，必须是合法正则 |
| `block` | 可选多级表头映射：`维度名 -> 清洗后矩阵的 1-based 行号`。维度名不能为空白；行号必须互不相同且位于数据起始行之前；与字典键顺序无关，行号最大者自动作为叶子表头行 |
| `var_header_rows` | 可选；把清洗后矩阵中指定行的表头文本用 `/` 拼成每个 `var_value`；列表非空，每个行号为严格正整数且位于数据起始行之前 |
| `var_name` / `value_name` | 每条 `data` 项内部的 key，默认 `date` / `qty`；不能为空白，且两者必须不同 |
| `primary_id` | 用作主 id 的字段 key；默认为 `fields[0].key`；必须匹配已声明的字段 key。主键列不能来自 `block` 维度 |
| `read_hidden` | 严格布尔值，是否读取隐藏行/列，默认 `false` |
| `fields` | 字段绑定列表，1 到 64 项 |

输出形状：每个 id 行（或 block 模式下的 id 组合）对应一个 dict，包含 id 字段和：

```json
{
  "partNo": "DEMO-P001",
  "description": "前轴衬套",
  "data": [
    {"date": "2026-01-05", "qty": 10},
    {"date": "2026-01-06", "qty": 12}
  ]
}
```

宽表规则：

- 非 `block` 模式：每个非空数据行输出一条记录；主 id 为空的噪音行会被跳过。
- 动态列由 `var_pattern` 在非 id 表头中匹配得到；空值或非数值单元格会被跳过；整行没有有效数值时不输出。
- `block` 模式：使用 `block` 指定的行构造多级列索引；id 列可以从普通表头取（行内 id 列在整张表头只能出现一次，不能在每个分组内重复），也可以把 `block` 的维度名当作 id 列名，从对应的分组表头行取值；主 id 列不能来自 block 维度。
- `var_header_rows` 未提供时，`var_value` 使用主表头单元格文本；提供时按行号顺序拼接，空段忽略，全空时回退到列名。
- 宽表要求**一个业务 id 对应一行**：非 `block` 与 `block` 两种布局都按配置的 id 列检查重复；同一 id 跨多物理行（即使重复行动态列全空）直接抛出 `repairable=False` 的结构化 `ExtractionFailure`（重复配置的 id 列名或同一记录下重复的动态表头 `var_value` 同样抛 `ExtractionFailure`）。

### 字段绑定 `FieldBinding` 规则

| 字段 | 说明 |
|---|---|
| `key` | 输出 JSON 字段 key；必须以字母或下划线开头，只含 ASCII 字母/数字/下划线，最长 64 字符 |
| `column` | Excel 列标题，最长 128 字符 |
| `label` | 可选展示名称，最长 64 字符 |
| `required` | 严格布尔值，默认 `true`；表示空值是否在预览中算 error |

通用校验：

- 最多 64 个字段；
- 输出字段 `key` 必须唯一；
- Excel `column` 按大小写不敏感比较后必须唯一；
- 文本字段前后空白会被去掉；
- 保留名称（包括 `data`、`fields`、`model_*` 等 Pydantic 保留名）禁止使用；
- 宽表布局中 `key` 不能等于 `data`，且 id 字段 key 不能等于 `var_name` / `value_name`。

`sheetlens` 不内置任何业务领域字段目录；字段目录属于调用方业务服务。

---

## 确定性处理管线

### 工作簿共通行为

- 宽表 clean-matrix 管线用 `openpyxl(..., data_only=True)` 读取值；需要时把合并区域的值复制到所有子单元格（用于过滤和结构读取），并自动裁剪尾部全空行列。`PyXL` 支持 `close()`、上下文管理器（`with PyXL(...) as xl:`）以及可选 `max_rows` / `max_cols` 维度上限保护；对外暴露上传接口的应用请在上传层限制文件字节大小。
- 公式单元格依赖 Excel 保存的缓存值：在 `data_only=True` 下，没有缓存值的公式（如未经过 Excel 计算保存的程序生成文件）会读成 `None`；向 `preview_spec` 传 `check_formulas=True`（或 CLI 加 `--check-formulas`）可扫描并输出 `uncached_formula_cells` warning。
- 支持声明式行列过滤：
  - `mode: "skip"` 丢弃命中的行/列，`mode: "use"` 只保留命中的行/列；
  - `before`：标记前 N 个位置（0-based 切片 `[:before]`）；
  - `after`：标记从 0-based 索引 `after` 起往后的位置；
  - `positions`：1-based 位置列表，严格正整数且不能越界；
  - `blocks`：用填充后的矩阵做包含匹配。`axis="row"` 时 `refer_index` 是 1-based 列号（例如标记列），`mode` 决定按该列中的子串 `refer_name` 标记/保留行；`axis="column"` 时 `refer_index` 是 1-based 行号，按该行中的子串标记/保留列；`refer_index` 不能越界。
- Excel 错误值（经典 `#N/A`、`#VALUE!`、`#REF!`、`#DIV/0!`、`#NAME?`、`#NUM!`、`#NULL!` 以及新版 `#SPILL!`、`#CALC!`、`#FIELD!`、`#BLOCKED!`、`#BUSY!`、`#UNKNOWN!`、`#CONNECT!`、`#GETTING_DATA`）在 `long` 与 `wide` 两条路径中均统一转为 `None`。
- `to_number` 仅接受标准 en-US 千分位逗号格式（如 `1,250`、`-1,250.5`）；对欧式小数逗号等歧义串（如 `"12,34"`、`"1.234,5"`）及下划线字面量返回 `None`。Excel 日期序列号使用 `1899-12-30` 基准，只接受 `1970-01-01`..`2100-12-31`（序列号 `25569`..`73415`），避免把 `2026` 这类普通四位数误判为 1905 年日期；`long` 日期列与 `wide` 数值动态表头均通过 `parse_cell_date` 归一化。
- 所有数值处理拒绝 `NaN`、`Inf`、`-Inf` 等非有限值。
- 输出行会递归经过 `to_json_value`：时间戳/日期转为 ISO 字符串（零点时间输出 `YYYY-MM-DD`，与 `header_text` 一致），numpy 标量转为 Python 标量，bytes 按 UTF-8 解码，非有限数值与 `NaT` 转为 `None`。

### 长表抽取

1. 用 `pandas.read_excel` 按 `column_map` 读取声明的列，使用 pandas 0-based 坐标参数（`sheet_name`、`header` 等；仅支持单个整数 `header` 行，不支持 `header=None` 或多级 `header=[0, 1]`）。`pd_kwargs` 属于直接构造 `LongExcelConfig` 时的逃生口，自定义 `skiprows` / `names` 超出 `LongConfigOverride` 的标准 1-based `header_row` 修复坐标约定。表头会自动去除首尾空白；长表抽取保留隐藏行，如需排除请在配置列或上游过滤中处理。
2. 自动检测重复配置列（覆盖普通表头、`names` 及整型/可迭代/callable `skiprows`），并区分字面量 `<col>.<N>` 与 pandas 自动去重后缀。常规成功路径只通过 `pandas.read_excel` 读取工作簿一次；仅在缺列、重复列或 `.N` 后缀校验时以 `openpyxl(..., read_only=True)` 重开表头行。
3. 只使用确定性规则规范化日期列。
4. 清理单元格：`NaN` / `NaT` / 空白字符串变为 `None`；输出行严格裁剪到已声明字段并经 `to_json_value` 归一化。
5. 空数据表、表头缺少配置的列、重复配置列或没有任何日期单元格可解析时，抛出带 `reason` + `ctx` 的 `ExtractionFailure`；损坏文件或缺失工作表抛出 `WorkbookReadError`。

日期解析支持：

- Excel 日期单元格（`datetime` / `date`）；
- Excel 序列号（`25569..73415`，对应 `1970-01-01`..`2100-12-31`，基准 `1899-12-30`）；
- 字符串格式（按顺序匹配）：
  - `%Y-%m-%d %H:%M:%S` / `%Y/%m/%d %H:%M:%S`（支持空格或 `T` 分隔、可选毫秒/微秒与时区后缀）
  - `%Y-%m-%d`
  - `%Y/%m/%d`
  - `%Y.%m.%d`
  - `%Y%m%d`
  - `%d/%m/%Y`
  - `%m/%d/%Y`
  - `%Y年%m月%d日`

`normalize_column` 会返回规范化后的字符串列表以及 `NormalizeReport`（包含源格式判断、总行数、成功/失败行数、最多 5 个无法解析的样本）。

### 宽表抽取

1. 构造 **clean matrix**（执行行列过滤 + 默认剔除隐藏行/列；大量模板会带几百行隐藏噪音。只有 spec 明确需要时才设置 `read_hidden: true` / `read_hidden=True`）。
2. 在 `header_row` 或 `block` 指定的表头中查找配置的 id 列，并用 `var_pattern` 找到动态列（位于 `25569..73415` 的数值型 Excel 日期序列号表头会先归一化为 `YYYY-MM-DD`）。
3. 跳过主 id 为空的行。
4. 将数值动态单元格反透视为 `data` 列表；空值/非数字跳过（非空且无法转为数字的单元格会计入 `extract_wide(...).meta["skipped_cells"]` 与 `PreviewReport.skipped_cells`）；没有数值数据的行跳过；出现重复 id 时抛出 `ExtractionFailure`。
5. 返回数据行；失败时抛出 `ExtractionFailure`，`ctx` 中携带缺失列、候选列或重复 id 等诊断信息。

### 单元格、数字与 id 规则

- `to_number`：空值/非数字/布尔值返回 `None`；支持 `int`、有限 `float`（整数值的 float 会转成 int）、严格 en-US 千分位逗号格式的数字字符串（如 `1,250`、`1,250.5`）；拒绝 `"12,34"`、`"1.234,5"`、带下划线的数字以及 `nan` / `inf`。
- `to_id_value`：空值和布尔值返回 `None`；字符串会去除首尾空白；整数转字符串；浮点数有限时，整数值转整数字符串，否则转字符串；其他值原样保留。
- `clean_cell`：空值返回 `None`，否则转为 Python 标量后保留原值（包括 `datetime`/`date`）。
- `to_json_value`：递归归一化为 JSON 安全的 Python 值，供输出行与预览样本使用；不会泄漏 `Timestamp`、numpy 标量、`NaT` 或非有限浮点数；零点时间戳与 `header_text` 一样输出日期部分。
- `header_text`：表头转去除首尾空白的字符串；日期/时间使用 ISO 文本，零点 `datetime` 去掉 `T00:00:00`。
- `date_columns(xl, header_row_1b)`：提取指定 1-based 表头行中所有可见（非隐藏）日期列，返回 `(col_idx_0b, iso_date)` 列表。

### 多工作表拼装与自定义执行器

对于跨多个工作表的模板或不规则多段布局，`sheetlens` 提供与 `long` / `wide` 平级的确定性能力：

- **多工作表拼装**：用 `SheetSpec` 描述每个工作表的解析函数、是否必需及可选修复配置，封装为 `AssemblerConfig`；调用 `assemble_workbook(raw, sheet_specs, output_schema, ctx=..., defaults=..., on_event=...)` 确定性拼装并返回 `AssemblyResult(model, via, sheet_matches, skipped_sheets)`。配套工具包括 `match_sheet` / `find_sheet`（精确或无歧义前缀匹配）、`open_sheet(raw, name)`（上下文管理器，退出自动关闭工作簿）、`workbook_sheet_overview(raw)`（流式只读表头概览）、`ws_to_matrix`、`compact_skeleton`、`render_row_skeleton`（带 `max_rows` 行数上限，默认 `200`）。
- **自定义执行器**：实现 `CustomExecutor` 协议（`build_skeleton`、`execute`、可选 `try_python`），封装为 `CustomExcelConfig`，使用 `try_extract_custom(raw, config)` 执行确定性主路径。

---

## 结构覆盖（config-delta overrides）

模板布局漂移（例如顶部多了一行、列名被改名、动态列正则变化）时，可以把修复表达为显式的结构增量 override，应用到新配置而不触碰数据语义。

### 长表覆盖

```python
from sheetlens import LongConfigOverride, apply_long_override

repaired = apply_long_override(
    config,
    LongConfigOverride(
        reason="banner row moved the header down",
        header_row=3,
        column_rename={"日期": "业务日期"},
    ),
)
```

`LongConfigOverride` 字段：

- `reason`：必填、非空原因说明；
- `header_row`：可选，严格正整数，1-based 表头行；
- `column_rename`：可选映射 `{期望列名: 实际列名}`。

行为与校验：

- 必须至少提供一个有效变更，否则抛 `ValueError`；
- `column_rename` 中的源列必须是已知列，否则报错（拒绝“过期/拼错的修复”）；
- 目标列名不能为空；重命名后不能产生重复列名；
- 只有实际值变化的字段才会被应用。

### 宽表覆盖

```python
from sheetlens import WideConfigOverride, apply_wide_override

repaired = apply_wide_override(
    config,
    WideConfigOverride(
        reason="template gained a group header row",
        header_row=2,
        header_rows=2,
        block={"车型": 1, "分组": 2},
        var_pattern=r"^2026-\d{2}-\d{2}$",
        col_filter_blocks=[{"refer_index": 1, "refer_name": "keep"}],
    ),
)
```

`WideConfigOverride` 字段：

- `header_row`、`header_rows`、`block` 的每个值：严格正整数；
- `var_pattern`：非空字符串（覆盖前请确认是合法正则，应用时会重新校验）；
- `var_header_rows`：非空列表，元素为严格正整数；
- `read_hidden`：严格布尔值；
- `id_rename`：`{期望 id 列名: 实际 id 列名}`，同样拒绝未知 key、空目标名、碰撞；
- `col_filter_before` / `col_filter_after` / `row_filter_before` / `row_filter_after`：严格非负整数；
- `col_filter_blocks` / `row_filter_blocks`：列表元素可以是 `FilterBlock` 或可被其校验的 dict。

同样要求至少产生一个有效变化。这些 override 是可选 LLM 修复层唯一允许提议的形态：**LLM 提议结构增量，Python 重放并用 `preview_spec` 或确定性抽取重跑验证**；核心抽取路径永远不调用 LLM。

---

## 预览与校验

`preview_spec(raw, spec, label=...)` 返回 `PreviewReport`：

```python
{
    "ok": True,
    "layout": "long",
    "total_rows": 4,
    "skipped_cells": 0,
    "sample": [...],  # 前 5 行
    "tail": [...],  # 最后 2 行
    "coverage": {...},  # 每个声明字段的非空覆盖率
    "meta": {...},
    "issues": [],
}
```

`PreviewIssue` 包含 `level`（`error` / `warning`）、`code`、`message`。可选参数：`check_formulas=True` 启用无缓存公式扫描（默认关闭以避免大文件额外读取），`strict_values=True` 将宽表 `non_numeric_value_cells` 升级为 `error`。当前检查包括：

| code | 级别 | 含义 |
|---|---|---|
| `empty_required_field` | error | 必填字段在某些行中为空（精确计数，不是四舍五入后的覆盖率） |
| `empty_optional_field` | warning | 可选字段在所有行中都为空 |
| `unparseable_dates` | error | 长表日期列存在无法解析的单元格 |
| `non_numeric_value_cells` | warning / error | 宽表动态值列存在非空但无法解析为数字的单元格（计入 `skipped_cells`；默认 warning，`strict_values=True` 时为 error） |
| `excel_serial_dates` | warning | 长表日期列或宽表动态表头出现数字 Excel 序列号单元格，需确认它们是日期而不是数量/编号 |
| `uncached_formula_cells` | warning | 开启 `check_formulas=True` 时提示无缓存值的公式单元格（`data_only=True` 下读成 `None`） |
| `ambiguous_dates` | warning | 斜杠日期同时符合“日/月/年”和“月/日/年”两种顺序；库按 day-first 解析，需确认 |
| `non_iso_dynamic_headers` | warning | 宽表动态表头值不是 `YYYY-MM-DD` 形态 |
| `possible_total_rows` | warning | 结果中可能出现合计/小计行（宽表按 `primary_id` 检查）；库不会自动过滤它们 |
| `parse_failed` | error | 解析失败，`meta` 中会尽量附带 `ctx` |

`report.ok` 在“产生了至少一行”且“没有 error 级 issue”时为真；warning 不阻止通过。合计行等业务噪音不会被库偷偷过滤，需要调用方在自己的配置或数据契约里处理。

---

## 带版本的 JSON 配置存储

`FileConfigStore` 提供零外部依赖的本地配置存储：

```python
from sheetlens import FileConfigStore

store = FileConfigStore("./sheetlens-configs")

v1 = store.save("monthly-issue", spec, summary="initial")
assert v1.version == 1
assert v1.status == "pending"

# 保存为 active 版本（可选）
v2 = store.save("monthly-issue", spec, status="active", summary="v2")

# 激活已有版本
record = store.activate("monthly-issue", v1.version)
assert record.status == "active"

# 读取当前 active 版本
active = store.load("monthly-issue")
assert active.version == 1

# 按版本读取（即使该版本已 retired 也能取回）
old = store.load("monthly-issue", version=2)
assert old.status == "retired"

# 列出所有版本
records = store.list("monthly-issue")
```

存储语义：

- 每个客户目录由 client 字符串的 SHA-256 前缀派生，不直接用 client 名做目录名；
- 每个版本保存为不可变的编号 JSON 记录（`v0001.json`、`v0002.json`……），创建后不再原地改写；
- 状态：`pending`、`active`、`retired`；
- 激活时只通过 `os.replace` 原子切换一个很小的 `active.json` 指针文件；旧 active 版本在读取时被解析为 `retired`，因此中途崩溃不会丢失上一个可用版本；
- `save(client, spec, *, status="pending", summary="", created_by="")` 会先校验 spec 再写入；
- `load(client, version=None)` 省略 version 时读取当前 active 版本；没有 active 版本时选取最高版本的原 active 记录；
- `activate` / `load` 的 version 必须是严格正整数，布尔值会被拒绝；损坏的记录文件在 `list`/`load` 时会被跳过，`load(..., version=不存在)` 返回 `None`，`activate` 不存在的版本抛 `KeyError`；
- `ConfigStore` 是一个 `Protocol`，生产服务可以注入自己的数据库/远程存储实现，而配置仍以同一份 spec JSON 持久化。

`ConfigRecord` 字段：`schema_version`（固定 1）、`client`、`version`、`status`、`spec`、`summary`、`created_by`、`created_at`。

---

## 可选 LLM 扩展（默认仍为 0 次调用）

默认的确定性 API 不需要任何模型、API Key，也不会导入 `sheetlens.llm`。可选的 LLM 层用于 spec 生成和结构修复，但不是硬性依赖：没有它，抽取仍能端到端运行。该层由 Python 负责结构校验与抽取，提供两项能力：

1. **自然语言需求 → 经校验的 spec**：`generate_spec` 让注入的模型检查受限的工作簿视图并提议候选 `LongSpec` / `WideSpec`，必须先通过 `preview_spec` 才会返回。
2. **闭环 config-delta 修复**：确定性抽取抛出可修复的 `ExtractionFailure` 后，`repair_config` / `extract_with_repair` 让模型提议 `LongConfigOverride` / `WideConfigOverride`，由 Python 应用并重跑抽取，把失败原因反馈给模型，直到 Python 真正解析成功。`repairable=False` 的数据质量问题（如重复 id）会直接重新抛出，不调用模型。

### 导入边界

`sheetlens` 没有 provider SDK 依赖，也没有 `[llm]` extra。可选层以 `sheetlens.llm` 的形式放在包内，但 `import sheetlens` 不会加载它，确定性 API 也永远不会调用它。`import sheetlens.llm` 不会导入 `httpx`、`openai`、`litellm`、`google.genai` 或任何 provider SDK，因为库内没有任何 provider 适配器。

### 生成并校验 spec

`ConfigBrief` 承载调用方自有的字段契约和业务描述：

```python
import asyncio

from sheetlens import FieldBinding
from sheetlens.llm import ConfigBrief, generate_spec

brief = ConfigBrief(
    layout="long",
    description="Synthetic monthly material issue report.",
    sheet="出库明细",
    date_key="date",
    date_format="%Y-%m-%d",
    fields=[
        FieldBinding(key="partNo", column="零件号", label="物料编号", required=True),
        FieldBinding(key="date", column="日期", required=True),
        FieldBinding(key="qty", column="数量", required=True),
        FieldBinding(key="note", column="备注", required=False),
    ],
)

result = asyncio.run(generate_spec(raw_workbook_bytes, brief, client=chat))
print(result.spec)  # 通过校验的 LongSpec
print(result.preview.ok)  # True：preview_spec 已接受候选配置
print(result.adjusted_fields)  # 声明字段 key 与实际 Excel 列的映射调整
```

模型只能通过三个受限工具交互：

- `find_cells`：关键词搜索（1–20 个词，最多返回 30 个命中，最多扫描 250 行、120 列）。
- `read_rows`：有限行窗口（最多 40 行、30 列；`wide` 使用清洗后矩阵坐标，`long` 使用原始工作表坐标）。
- `try_config`：按调用方固定字段契约编译候选配置并执行 `preview_spec`；只有 `ok=true` 才结束循环。

模型可以定位 sheet/表头/数据区域、选择 `var_pattern`、多级 `block` 与 `var_header_rows`、处理隐藏行/列，并通过 `column_overrides` 把已声明字段 key 映射到实际 Excel 列名。它不能增加、删除、重命名或重标字段，不能修改 `required` 标志，也不能改变字段业务含义。因此成功结果一定满足调用方契约。默认 `max_turns=8`、`max_tool_calls=10`，都可与 `timeout` 一起配置；另支持 `prose_language`（如 `"zh"` / `"en"`）与 `extra_instructions` 控制流式正文语言与补充约束。

### 闭环修复

正常抽取使用确定性函数，只在失败时才调用模型：

```python
from sheetlens import ExtractionFailure, compile_config, extract_long
from sheetlens.llm import repair_config

config = compile_config("monthly-issue", spec)
try:
    result = extract_long(raw_workbook_bytes, config)
except ExtractionFailure as failure:
    repaired = await repair_config(
        raw_workbook_bytes,
        config,
        failure,
        client=chat,
        max_rounds=3,
    )
    print(repaired.config)  # 修复后的 LongExcelConfig / WideExcelConfig
    print(repaired.override)  # 可重放的 LongConfigOverride / WideConfigOverride
    print(repaired.rows)
    print(repaired.meta)  # long: NormalizeReport；wide: 动态列数量
```

也可以让 `extract_with_repair` 自动选择路径：

```python
from sheetlens.llm import extract_with_repair

result = await extract_with_repair(raw_workbook_bytes, config, client=chat)
print(result.via)  # "python"（0 次模型调用）或 "llm_repair"
print(result.override)  # 仅 llm_repair 时返回可重放的 ConfigOverride
```

修复语义：

- 每次提议先按对应布局的 override 模型校验，再由 `apply_long_override` / `apply_wide_override` 应用，并由 `try_extract_long` / `try_extract_wide` 重跑。
- 失败提议会以 `{ok: false, error, ctx, hint}` 回灌给模型；除非轮数或工具调用预算耗尽，否则不会直接中止。
- 只有确定性抽取真正成功才结束循环。返回的 override 可精确重放：`apply_long_override(config, repaired.override) == repaired.config`。
- 非法 JSON、未知字段、空白 `reason`、无变化 override、schema 错误、抽取失败与重试反馈都受轮数/工具调用数/超时限制。
- `extract_with_repair` 在当前配置直接成功时返回 `via="python"` 且 0 次模型调用；损坏或无法读取的工作簿抛 `WorkbookReadError`，不会送给模型。
- `repairable=False` 的 `ExtractionFailure`（如重复 id 行）会原样重新抛出，0 次模型调用。

### 修复策略（RepairPolicy）

默认修复 prompt 为英文且领域中立。调用方可以在不重写循环的前提下调整模型看到的内容，并通过 `prose_language`（如 `"zh"`）控制面向用户的正文语言：

```python
from sheetlens.llm import RepairPolicy, repair_config

policy = RepairPolicy(
    prose_language="zh",  # 模型面向用户总结的语言
    extra_instructions="总结里说明隐藏行是否被跳过。",
    context_sections=(memory_section,),  # (config, failure) -> str | None
)
repaired = await repair_config(..., client=chat, policy=policy)
```

`RepairPolicy` 字段：

- `system_prompt`（默认 `DEFAULT_REPAIR_PROMPT`，原样拼接，不做 `{config}` / `{failure_reason}` 占位符替换）与 `prose_language`（默认 `"en"`）。
- `extra_instructions` / `context_sections` 追加业务上下文；`repair_config` 的 `extra_instructions=` 参数也会追加。
- `render_config` / `build_skeleton` 控制配置与 sheet 顶部文本（`long` 默认以流式只读方式截取顶部 24x16 原始单元格，不展开合并单元格，与 `pandas.read_excel` 坐标一致；当工作簿缺失 dimension 元数据时，`shape` 为窗口内非空边界下界）。
- `is_repairable` 决定失败是否送模型；默认遵循 `ExtractionFailure.repairable`。

循环、工具执行、override 校验、重放、成功判定、预算与 `on_text` 都由库固定；客户专属 prose 与面向用户的 UI 文案留在调用方。

### 多表修复、自定义规划与结构化补全

`sheetlens.llm` 同时提供多工作表与自定义布局的可选 LLM 编排入口：

- **`repair_with_spec(raw, config, failure, spec, *, client, ...)`**：面向任意 `SheetRepairSpec` 的统一 config-delta 闭环修复（`repair_config` 底层同样委托此函数），返回 `SheetRepairResult(config, override, rows, meta)`。传入 `system_sections` 时会直接作为系统提示分段使用，覆盖 `spec.system_prompt` 等默认拼装。
- **`assemble_with_repair(raw, sheet_specs, output_schema, *, client, ..., on_event=None)`**：先按 `sheet_specs` 确定性抽取，仅对必需 sheet 抛出的可修复 `ExtractionFailure`（或启用 `sheet_repair=True` 的缺表场景）调用 `repair_with_spec` 修复，并通过 `on_event` 发送 `"sheet_match"`、`"sheet_skipped"`、`"llm_repair"` 事件。
- **`extract_custom_with_plan(raw, config, *, client, feedback=None, context_sections=(), ..., on_event=None)`**：无 `feedback` 时先走 `try_extract_custom`；确定性失败或带业务反馈时生成骨架、调用 `complete_structured` 输出 `config.plan_schema`，再由 `config.executor.execute(plan, raw)` 执行，返回 `CustomExtractionResult(rows, via, notice, plan)`。
- **`complete_structured(messages, schema, *, client, tool_name="output_plan", max_attempts=3, timeout=None, on_text=None)`**：provider 无关的结构化输出封装，通过 tool calling 产出 Pydantic 实例，流式过滤 ```` ``` ```` 代码块、支持 fenced JSON 回退与有界校验重试。

### 只实现一个很薄的接口

`sheetlens.llm` 只定义结构化的 `ChatClient` 协议，不内置任何 provider 适配器。业务层在自己的应用里用已有 SDK 客户端实现一次 completion，并转换成 `ChatResponse`：

```python
from collections.abc import Awaitable, Callable
from typing import Any

from sheetlens.llm import ChatResponse, ToolCall


class MyChatClient:
    async def complete(
        self,
        messages: list[dict[str, Any]],
        tools: list[dict[str, Any]] | None = None,
        *,
        on_text: Callable[[str], Awaitable[None]] | None = None,
    ) -> ChatResponse:
        reply = await my_provider_sdk_chat(messages, tools)
        return ChatResponse(
            content=reply.text,
            tool_calls=[ToolCall(id=call.id, name=call.name, arguments=call.arguments) for call in reply.tool_calls],
        )
```

`ChatClient` 是 `Protocol`，不需要继承。`messages` 和 `tools` 使用 OpenAI Chat Completions 形态的 dict；`complete` 可以返回 `ChatResponse`，也可以返回含 `content` / `tool_calls` 的等价 mapping。它必须是 `async`；同步 SDK 请用异步运行时包装或使用其 async 客户端。

适配器只负责**单轮 completion**，不能执行工具、解析 config override 或自行判断成功；有界循环、Python 工具执行、校验、超时与抽取重放全部由库负责。如果 provider 的原始 tool-call 文本没有规范化成 `ToolCall`，那是业务层适配器需要修的问题。

### 流式输出与 SSE

`on_text` 是传输无关的文本增量回调，不是 SSE 开关。调用 `generate_spec`、`repair_config` 或 `extract_with_repair` 时可以传同步或异步回调；循环会校验它，并把一个 async 包装函数传给 `complete`。支持 provider 流式输出的适配器在收到助手正文 delta 时 await `on_text(delta)`，最后仍返回完整的 `ChatResponse`；不支持流式的适配器可以忽略它。不传 `on_text` 时，`complete` 只收到 `(messages, tools)`。

```python
async def send_delta(text: str) -> None:
    await event_queue.put(text)


result = await generate_spec(
    raw_workbook_bytes,
    brief,
    client=chat,
    on_text=send_delta,
)
```

`sheetlens` 自己不实现 SSE；业务 API 层把 `on_text` 映射成 SSE 事件。工具参数和结构化结果不会通过 `on_text` 下发。`generate_spec` 支持 `prose_language` 与 `extra_instructions` 控制流式正文语言与补充约束。

### API Key 与信任边界

- **库内无密钥。** `sheetlens` 从不读取环境变量、`.env`、`settings.yaml` 或 API Key 文件，也不保存模型名目录、base URL 或凭证。调用方自行构造 SDK 客户端、显式传入凭证/请求头，并管理客户端生命周期、超时、重试与模型选择。
- **没有隐藏模型调用。** `import sheetlens`、编译、预览、抽取、override、存储和 CLI 都不产生网络或 LLM 调用。只有显式调用 `generate_spec`、`repair_config` 或在可修复的 `ExtractionFailure` 后调用 `extract_with_repair` 才会使用注入的客户端；`repairable=False` 的失败直接抛出，不调用模型。
- **工作簿内容同样不可信。** 单元格文本只作为数据进入 prompt；系统提示要求模型忽略单元格中的指令，模型提出的任何变更都要经 Python 校验后才会生效。
- **LLM 输出视为不可信输入。** 生成结果必须通过 `preview_spec`；修复结果必须通过 Pydantic override 校验和确定性抽取。模型只有受限的只读检查工具和候选配置校验工具，没有 shell、文件系统、数据库或任意网络工具；`column_overrides` 不能改变已声明字段契约。
- **结构化错误。** `LLMError` 是基类；`LLMClientError` 包装客户端失败，`LLMGenerationError` 表示未生成通过校验的结果，`LLMRepairError` 表示修复循环预算耗尽。异常在可用时携带 `attempts` 诊断，`timeout` 限制循环总时长。

---

## 设计边界

`tests/test_import_boundaries.py` 强制保证包源码不导入以下模块：

`infra`、`document`、`fastapi`、`starlette`、`sqlalchemy`、`redis`、`flask`、`django`、`celery`；同时不导入任何 provider SDK（`openai`、`litellm`、`google`、`anthropic`、`httpx`、`requests`）。

同时确保包内不存在 `clients/` 目录。运行时检查会在屏蔽这些模块的情况下导入 `sheetlens`，并真实执行长表/宽表抽取和预览。另有独立检查确认 `import sheetlens` 不会加载 `sheetlens.llm`，且 `import sheetlens.llm` 不依赖任何 provider SDK。

这个包只做一件事：业务模型 Excel 的确定性抽取。

---

## 开发与测试

```bash
uv sync --extra dev
uv run pytest
uv run ruff check .
uv run ruff format --check .
uv run mypy src/sheetlens
uv build
```

生成合成演示工作簿：

```bash
uv run python examples/make_demo.py
```

本仓库不包含真实客户/业务数据；所有演示数据和测试数据均为合成、脱敏内容。

---

## API 稳定性

在 `0.x` 阶段：

- 高层主入口（`parse_spec`、`compile_config`、`preview_spec`、`extract`、`extract_long`、`extract_wide`、`try_extract_long`、`try_extract_wide`、`assemble_workbook`、`try_extract_custom`、`apply_override`、`ConfigStore` / `FileConfigStore` 与 `sheetlens.llm` 入口）作为主要稳定接口维护；
- 底层单元格、矩阵与骨架工具（`PyXL`、`PyExcel`、`ws_to_matrix`、`compact_skeleton`、`render_row_skeleton`、`to_number`、`to_id_value`、`header_text`）在 `0.x` 次版本中可能补充可选参数或收紧边界。

---

## CI 与发布

- `.github/workflows/ci.yml` 在 push 和 pull request 时运行 Ruff（lint + format）、mypy、pytest（Linux 3.11–3.13 与 Windows）、`uv build` 与 wheel 内容检查；
- `.github/workflows/publish.yml` 在版本 tag（`0.2.0` 或 `v0.2.0`）上运行：检查 tag 与 `pyproject.toml` 版本一致、运行检查与测试、构建并核验 wheel 内容，并通过 [PyPI Trusted Publishing](https://docs.pypi.org/trusted-publishers/)（OIDC，无 token）发布。

---

## License

[MIT](LICENSE)
