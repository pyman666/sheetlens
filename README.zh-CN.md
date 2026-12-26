# sheetlens

[English](README.md) | 简体中文

**把业务方五花八门的 Excel 模板，稳定抽成 ERP / 数据库能直接吃的干净 JSON —— 默认纯 Python（0 token、0 幻觉），模板变了再可选请 LLM 修配置。**

如果你经常要对接供应商、客户或业务部门发来的 `.xlsx`（出库台账、周/日需求矩阵、排产表、多 Sheet 报表），并且需要把它们稳定灌进 ERP、库存系统或数据库，`sheetlens` 就是干这件事的。

---

## 先说清楚：它不是什么

- **不是 OCR，也不是通用表格识别模型。** 你手里本来就是 `.xlsx` 电子表，不需要拿视觉模型去“猜”格子，也不需要和“和你的表格聊天”这类 AI 工具比跑分。
- **不是另一个 pandas。** `pandas.read_excel` 擅长把规整的二维表读成 DataFrame；但真实业务 Excel 到处是脏活：表头上面插了两三行公告横幅、合并单元格分组、几百行隐藏垃圾行、日期横着铺了几十列的宽表、混在一起的日期和千分位格式，而且客户下个月可能顺手改个列名或加一行标题。`sheetlens` 基于 `openpyxl` 和 `pandas`，把“模板映射、清洗、反透视、上线前验收、模板漂移修复”收拢成一套可复用的配置和校验流程。
- **不是 AI 套壳框架。** 核心包不含任何 LLM SDK、Web 框架、数据库或任务队列。没有 LLM，整个抽取流程也能完整跑通。

---

## 为什么做它：真实业务 Excel 的三个痛点

1. **Excel 太大，整本喂给 LLM 又慢又塞不下。**
   业务表动辄几千行、几十上百列，还带一堆隐藏行和公式。把整个工作簿塞给大模型不仅慢，而且很容易超上下文或截断丢行。
2. **进 ERP / 库存 / 计划系统的数据，幻觉容忍度是 0。**
   聊天摘要写错两个字没人注意，但 ERP 里编出一个料号、多一个零、错一个日期，直接就是业务事故。在 `sheetlens` 里，**每一条输出数据都由纯 Python 代码直接从单元格抽取**；就算启用了可选的 LLM 能力，模型也**只许改配置，绝不碰数据**，每次改动都必须由 Python 重新抽取并验收通过。
3. **每次解析都调模型，烧 token 烧不起。**
   同一个客户或供应商的模板每周、每月都在发，99% 的时候结构根本没变，没理由每次都交大模型税。`sheetlens` 默认路径 **0 次 LLM 调用、0 token**。只有遇到新模板，或者某天客户改了表头导致 Python 抽不出来时，才可选地请 LLM 看一眼**几十行的表头骨架**来生成或修补配置，省钱又快。

---

## 它能抽什么

最常见的两类业务表开箱即用（另外还支持多 Sheet 拼装和自定义解析器）：

**1. 长表（台账 / 明细）**：一行一条记录，自动跳过顶部横幅、统一混乱的日期格式（`2026-01-05`、`2026/01/06`、`20260107`、Excel 日期单元格等）、清理空值与 Excel 错误值（`#N/A`、`#REF!` 等）。

```json
{"partNo": "DEMO-P001", "date": "2026-01-05", "qty": 120, "note": "正常出库"}
```

**2. 宽表（需求矩阵 / 排产表）**：左边是零件号等主键列，右边按日期或周次横着铺开；自动剔除隐藏噪音行、展开合并表头、跳过空主键行，把动态列反透视成结构化明细：

```json
{
  "partNo": "DEMO-P001",
  "description": "前轴衬套",
  "data": [
    {"date": "2026-01-05", "qty": 10},
    {"date": "2026-01-06", "qty": 12},
    {"date": "2026-01-07", "qty": 0}
  ]
}
```

---

## 安装与 1 分钟上手

需要 Python 3.11+。核心只依赖 `numpy`、`openpyxl`、`pandas`、`pydantic`。

```bash
pip install sheetlens
# 或
uv add sheetlens
```

### Python 用法

准备一份 JSON 配置（描述表名、表头在哪一行、你要哪些字段、分别对应 Excel 里哪一列），先在样本文件上预览检查，没问题就直接抽取：

```python
from sheetlens import extract, parse_spec, preview_spec

raw = open("examples/demo_long.xlsx", "rb").read()
spec = parse_spec(open("examples/long_spec.json", encoding="utf-8").read())

# 1. 上线前先拿样本文件检查一遍（纯 Python，不调 LLM）
report = preview_spec(raw, spec, label="monthly-issue")
print(report.ok, report.coverage, [i.code for i in report.issues])

# 2. 抽取数据（按 spec.layout 自动走长表或宽表引擎）
result = extract(raw, spec, label="monthly-issue")
for row in result.rows:
    print(row)
# {'partNo': 'DEMO-P001', 'date': '2026-01-05', 'qty': 120, 'note': '正常出库'}
```

如果你需要复用已编译的配置对象，也可以显式调用 `compile_config` + `extract_long` / `extract_wide`：

```python
from sheetlens import compile_config, extract_wide, parse_spec

raw = open("examples/demo_wide.xlsx", "rb").read()
spec = parse_spec(open("examples/wide_spec.json", encoding="utf-8").read())
config = compile_config("weekly-demand", spec)

result = extract_wide(raw, config)
print(result.rows[0])
```

`result` 是 Pydantic 模型 `ExtractionResult`，包含：

- `rows`：可直接 JSON 序列化的普通 `dict` 列表（序列化时可用 `result.model_dump(mode="json")`）；
- `via`：`"python"`（正常路径）或 `"llm_repair"`（通过 `extract_with_repair` 自动修复后）；
- `meta`：长表附带日期解析报告 `date_report`，宽表附带动态列数与跳过的非数字单元格数；
- `override`：仅在 `via == "llm_repair"` 时附带本次生效的配置补丁，方便存档复用。

### CLI 用法

本仓库自带合成的演示文件和配置（可用 `uv run python examples/make_demo.py` 重新生成，不含任何真实业务数据）：

```bash
# 校验一份配置 JSON 是否合法（不需要 Excel 文件）
sheetlens validate-spec --spec examples/long_spec.json

# 在样本 Excel 上预览检查（退出码：0 通过，1 有 error 级问题，2 读取/格式失败）
sheetlens preview examples/demo_long.xlsx --spec examples/long_spec.json

# 执行抽取并输出 JSON（也支持 --output out.json 或 --spec - 从 stdin 读配置）
sheetlens extract examples/demo_wide.xlsx --spec examples/wide_spec.json
```

`preview` 还支持 `--check-formulas`（检查无缓存值的公式单元格）和 `--strict-values`（把宽表里非数字动态值当作错误而非警告）。

---

## 配置怎么写

一份配置就是一个带 `layout` 字段的 JSON。字段映射规则完全通用，`sheetlens` 不硬编码任何行业字段名。

### 长表（`layout: "long"`）

```json
{
  "version": 1,
  "layout": "long",
  "sheet": "出库明细",
  "header_row": 2,
  "date_key": "date",
  "date_format": "%Y-%m-%d",
  "fields": [
    {"key": "partNo", "column": "零件号", "label": "物料编号", "required": true},
    {"key": "date", "column": "日期", "required": true},
    {"key": "qty", "column": "数量", "required": true},
    {"key": "note", "column": "备注", "required": false}
  ]
}
```

- `sheet`：工作表名或 1-based 序号（默认 `1`）。
- `header_row`：表头在原始工作表中的 1-based 行号。
- `date_key` / `date_format`：指定哪个字段按日期清洗以及输出格式（默认 `"date"` / `"%Y-%m-%d"`）。支持 Excel 日期单元格、标准序列号（1970–2100 范围内，避免把 `2026` 这类普通四位数误当日期）、常见中英文与 ISO 日期字符串。
- `fields`：每个字段声明输出 `key`（ASCII 标识符）、Excel `column` 表头名、可选 `label` 和 `required`。

### 宽表（`layout: "wide"`）

```json
{
  "version": 1,
  "layout": "wide",
  "sheet": "需求",
  "header_row": 1,
  "data_start_row": null,
  "var_pattern": "^20\\d{2}-\\d{2}-\\d{2}$",
  "read_hidden": false,
  "fields": [
    {"key": "partNo", "column": "零件号", "required": true},
    {"key": "description", "column": "说明", "required": false}
  ]
}
```

- **隐藏行/列默认跳过**（`read_hidden: false`）：很多供应商模板里藏着几百行废弃数据，默认直接剔除，除非显式打开。`header_row`、`data_start_row`、`block` 都是剔除隐藏与过滤后的 1-based 行号。
- `var_pattern`：用正则在非主键表头里匹配动态列（比如所有日期列）。数值型 Excel 日期序列号表头会自动先转成 `YYYY-MM-DD` 再匹配。
- `var_name` / `value_name`：每条 `data` 明细里的键名，默认 `date` / `qty`。
- `primary_id`：主键字段 `key`（默认取第一个字段），主键为空的行视为噪音行跳过。
- **多级合并表头**：支持 `block`（如 `{"车型": 1, "date": 2}`，行号最大的一行自动作为叶子表头，且可以把分组维度名当作字段列）和 `var_header_rows`（把多行表头用 `/` 拼成 `var_value`）。

### 几个真实项目里容易踩的坑（内置处理方式）

- **公式单元格**：Excel 值以 `data_only=True` 读取，依赖 Excel 保存时的缓存值。如果文件是程序生成、没在 Excel 里计算保存过，公式会读成 `None`。上线检查时给 `preview_spec(..., check_formulas=True)` 就能扫出来。
- **重复主键直接报错**：宽表要求一个业务 ID 只对应一行。同一主键出现在多行时，直接抛出 `ExtractionFailure(repairable=False)`，属于数据质量问题，不会被误送去让 LLM“修”。
- **千分位与错误值**：`#N/A`、`#VALUE!`、`#REF!`、`#DIV/0!`、`#SPILL!` 等 Excel 错误值统一转为 `None`；数字清洗支持标准英文千分位（如 `1,250.5`），拒绝歧义格式（如 `"12,34"`）以及 `NaN` / `Inf`。
- **合计/小计行**：`preview_spec` 会给出 `possible_total_rows` 警告，但库不会擅自帮你删行，避免误伤正常数据；如需跳过，通过行列过滤器（`FilterConfig` / `FilterBlock`）显式配置。

---

## 上线前验收与模板漂移修复

### 1. 预览验收（`preview_spec`）

`preview_spec(raw, spec, label=...)` 返回 `PreviewReport`，包含 `ok`、`total_rows`、`skipped_cells`、前 5 行 `sample`、后 2 行 `tail`、每个字段的 `coverage`（非空覆盖率）以及结构化 `issues`：

- **error 级**（会导致 `ok=False`）：`empty_required_field`（必填字段有空值）、`unparseable_dates`（日期无法解析）、`parse_failed`（整表解析失败）、开启 `strict_values=True` 时的 `non_numeric_value_cells`。
- **warning 级**（不阻塞 `ok`，提示人工确认）：`empty_optional_field`、`non_numeric_value_cells`、`excel_serial_dates`、`uncached_formula_cells`、`ambiguous_dates`（如 `03/04/2026`，默认按日/月/年解析）、`non_iso_dynamic_headers`、`possible_total_rows`。

### 2. 模板小改时打“配置补丁”（`ConfigOverride`）

客户下个月在表头上面加了一行通知，顺手把“日期”改成了“业务日期”？不用改业务代码，打一个可审计、可重放的结构补丁即可：

```python
from sheetlens import LongConfigOverride, apply_override

repaired = apply_override(
    config,
    LongConfigOverride(
        reason="顶部多了一行横幅，日期列改名",
        header_row=3,
        column_rename={"日期": "业务日期"},
    ),
)
```

宽表对应 `WideConfigOverride`（支持调整 `header_row`、`header_rows`、`block`、`var_pattern`、`var_header_rows`、`read_hidden`、`id_rename` 以及行列过滤参数）。无效补丁（空白 `reason`、没有实际变化、引用了不存在的列名或重命名冲突）会被直接拒绝。

### 3. 异常区分得很清楚

- `WorkbookReadError`：文件损坏、不是合法 `.xlsx` 或找不到指定工作表。
- `ExtractionFailure`：文件能读，但当前配置抽不出合规数据（带 `reason`、结构化诊断 `ctx` 和 `repairable` 标记）。需要自行接管异常的低层调用方也可以用 `try_extract_long` / `try_extract_wide`。

---

## 可选 LLM 能力（`sheetlens.llm`）

不用 LLM 完全可以正常使用 `sheetlens`：`import sheetlens` 不会加载 `sheetlens.llm`，核心抽取路径永远 0 token。

当你确实想省掉人工配表或人工修表头的时间，再按需导入 `sheetlens.llm`：

- **不绑定任何厂商 SDK**：库内没有 `openai`、`litellm`、`anthropic`、`google-genai`、`httpx` 等依赖，也没有任何内置 API Key、环境变量读取或模型目录。
- **你只需要写一个 10 行的适配器**：实现 `ChatClient` 协议的单轮 `complete(messages, tools, *, on_text=None) -> ChatResponse`，把你项目里现成的 SDK 客户端包一层即可。有界工具循环、校验、重试、超时都由 `sheetlens` 负责。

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
        reply = await my_sdk_chat(messages, tools)
        return ChatResponse(
            content=reply.text,
            tool_calls=[
                ToolCall(id=c.id, name=c.name, arguments=c.arguments)
                for c in reply.tool_calls
            ],
        )
```

### 场景 A：给字段清单，让模型自动配好表（`generate_spec`）

你把业务系统要的字段固定写在 `ConfigBrief` 里，模型通过三个受限的只读/试跑工具（`find_cells`、`read_rows`、`try_config`）查看表头骨架并试配。模型**只能定位工作表、表头行、正则和列名映射，不能增删改你的业务字段**，而且必须通过 `preview_spec` 验收才会返回结果：

```python
import asyncio
from sheetlens import FieldBinding
from sheetlens.llm import ConfigBrief, generate_spec

brief = ConfigBrief(
    layout="long",
    description="月度物料出库明细表",
    sheet="出库明细",
    fields=[
        FieldBinding(key="partNo", column="零件号", required=True),
        FieldBinding(key="date", column="日期", required=True),
        FieldBinding(key="qty", column="数量", required=True),
        FieldBinding(key="note", column="备注", required=False),
    ],
)

gen = asyncio.run(generate_spec(raw, brief, client=MyChatClient()))
print(gen.spec)             # 通过 preview_spec 验收的 LongSpec
print(gen.adjusted_fields)  # 哪些字段映射到了不同的 Excel 列名
```

### 场景 B：常规纯 Python 跑，坏了才自动修配置（`extract_with_repair`）

```python
from sheetlens.llm import extract_with_repair

result = await extract_with_repair(raw, config, client=MyChatClient())
print(result.via)       # 配置没问题时是 "python"（0 次模型调用）；修复后是 "llm_repair"
print(result.override)  # 修复生效的 ConfigOverride，可保存下来供下次纯 Python 复用
```

执行逻辑很直接：
1. 先跑纯 Python 抽取，成功就直接返回 `via="python"`，**0 次 LLM 调用**。
2. 遇到 `WorkbookReadError` 或 `repairable=False` 的数据错误（如重复主键），直接抛异常，不调模型。
3. 遇到可修复的结构漂移失败，把表头骨架和报错上下文发给模型；模型提一个 `LongConfigOverride` / `WideConfigOverride`，Python 校验并重跑抽取，失败原因回灌，直到真正抽成功或达到轮数/超时上限（底层也可单独调 `repair_config` / `repair_with_spec`）。

### 流式输出与自定义策略

- **流式进度**：`generate_spec`、`repair_config`、`extract_with_repair` 都接受可选的 `on_text` 回调（同步或异步均可），把模型解释性文字增量推给你的业务层（例如再转成 SSE）。库本身不绑 Web/SSE 传输。
- **自定义提示与语言**：通过 `prose_language="zh"`、`extra_instructions` 或 `RepairPolicy`（含 `context_sections`、`render_config`、`build_skeleton`、`is_repairable`）注入业务背景，无需重写修复循环。
- **安全边界**：工作簿单元格内容仅作为不可信数据传入，系统提示要求忽略单元格中的指令；模型除了有界读窗和试跑配置外没有任何文件、Shell 或网络工具权限。

---

## 进阶能力

### 多工作表拼装与自定义布局

当一个工作簿里有多个相互关联的 Sheet，或者页面布局完全不规则时，可以直接用底层确定性积木：

- **多表拼装**：用 `SheetSpec` 声明各表的匹配规则与解析函数，封装为 `AssemblerConfig`，调用 `assemble_workbook(...)` 拼装成指定的 Pydantic `output_schema`（需要时可换成 `sheetlens.llm.assemble_with_repair`，只对必需且失败的表触发单表配置修复）。配套工具包括 `match_sheet`、`find_sheet`、`open_sheet`、`workbook_sheet_overview`、`ws_to_matrix`、`compact_skeleton`、`render_row_skeleton`、`date_columns`。
- **自定义执行器**：实现 `CustomExecutor` 协议并封装进 `CustomExcelConfig`，先走确定性的 `try_extract_custom`；必要时再用 `sheetlens.llm.extract_custom_with_plan`（基于 provider 无关的 `complete_structured`）生成结构化解析计划并交由 Python 执行。
- **底层矩阵清洗**：需要精细控制合并填充、行列过滤时，可直接使用 `PyXL`（支持 `with` 上下文关闭和 `max_rows` / `max_cols` 防大表内存打爆）、`PyExcel`、`ExcelConfig`、`FilterConfig`、`FilterBlock`。

### 本地版本化配置存储

不想为了存几份模板 JSON 就上数据库，可以直接用内置的 `FileConfigStore`：

```python
from sheetlens import FileConfigStore

store = FileConfigStore("./sheetlens-configs")
v1 = store.save("monthly-issue", spec, summary="初始版本")
store.activate("monthly-issue", v1.version)

active = store.load("monthly-issue")
pinned = store.load("monthly-issue", version=1)
```

每个版本写为不可变的编号 JSON（`v0001.json`、`v0002.json`……），切换生效版本时通过 `os.replace` 原子更新指针，旧版本自动归为 `retired` 仍可回溯。如果你的服务已经用数据库存配置，实现 `ConfigStore` 协议即可无缝替换。

---

## 边界说明

| 包含 | 不包含 |
|---|---|
| `.xlsx` 读取（长表、宽表反透视、多表拼装、自定义执行器） | OCR、PDF 解析、旧版 `.xls` |
| 合并单元格填充、隐藏行列剔除、行列过滤、日期与数字清洗 | 通用表格识别 benchmark 或对话 UI |
| 配置校验、样本预览报告、可重放配置补丁、本地版本化存储 | Web 框架、鉴权、数据库、Redis、任务队列 |
| 极薄 `ChatClient` 协议与可选的 spec 生成 / 闭环配置修复 | 内置 LLM SDK 适配器、API Key 管理 |
| CLI（`validate-spec`、`preview`、`extract`） | 客户专属字段目录或真实业务数据 |

---

## 本地开发

```bash
uv sync --extra dev
uv run pytest
uv run ruff check .
uv run ruff format --check .
uv run mypy src/sheetlens
uv build
```

---

## License

[MIT](LICENSE)
