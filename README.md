# 自动点检系统

面向 Excel 报表的点检自动化工具：上传模板与数据源，一键完成**数据合并 → 公式重算 → 排序 → 点评文字生成 → 截图导出 → 结果归档**，替代「手工粘表、对数、写通报、截图存档」的重复劳动。

> 多后端 + 单前端 · Flask · openpyxl · xlwings · 多模板位 · Windows + 本机 Excel

## 目录

- [功能一览](#功能一览)
- [快速开始](#快速开始)
- [1. 整体架构](#1-整体架构)
- [2. 目录结构](#2-目录结构)
- [3. 核心处理流程](#3-核心处理流程)
- [4. 核心模块](#4-核心模块)
- [5. 系统配置（示例数据点检）](#5-系统配置示例数据点检)
- [6. 文字生成规则](#6-文字生成规则)
- [7. 截图导出](#7-截图导出)
- [8. 运行环境与依赖](#8-运行环境与依赖)
- [9. 启动与停止](#9-启动与停止)
- [10. 扩展与约定](#10-扩展与约定)
- [11. 工程细节](#11-工程细节)
- [许可](#许可)

## 功能一览

| 能力 | 说明 |
|---|---|
| 多数据源合并 | 上传的数据按配置写入模板指定列区间，支持附加源合并、空值过滤、同前缀表名匹配 |
| 公式重算 | 调用本机 Excel 重算模板内 SUMIFS / VLOOKUP 等公式，保证结果可取数 |
| 文字生成 | 按规则读取结果表，自动输出多段点评文字（排名、破零、并列扩展、分组点评） |
| 截图导出 | 按主题区域把关键表渲染成 PNG，支持拆列、筛选、隐藏行列处理、列宽补救 |
| 归档下载 | 结果与截图按日期命名存档，并支持浏览器下载 |
| 多模板位 | 一个入口挂多个模板，数据只传一次，分别写入各模板并各自出文字/截图 |

## 快速开始

```bash
pip install -r requirements.txt
python launcher.py start     # 启动前后端，浏览器打开 http://127.0.0.1:5000
python launcher.py stop      # 停止并清理残留的 Excel 进程
```

Windows 下也可双击 `启动系统.bat` / `停止服务.bat`。

> 运行需要 Windows + 本机 Microsoft Excel（公式重算与截图依赖 COM）。仓库自带 `examples/` 示例模板与示例数据源，按 [`examples/README.md`](examples/README.md) 的步骤即可走通「上传模板 → 上传数据 → 生成文字 → 导出截图 → 下载结果」整条链路。示例模板的点评表使用静态数值，文字与截图不依赖公式重算即可体验。

## 1. 整体架构

**多后端 + 单前端**。每套点检系统是一个独立的 Flask 后端（独立端口、模板、数据映射、文字规则），共用一套浏览器前端；前端侧边栏列出系统注册表，点击即把请求切到对应后端。

```
浏览器 http://127.0.0.1:5000
 │ GET /api/systems → frontend/systems.json（系统注册表）
 │
 └─ 示例数据点检 (office) → http://127.0.0.1:5001
```

后端路由全部由 `create_app(CONFIG)` 工厂生成，配置驱动；新增一套系统主要是编写配置与文字生成函数，不必另写一套后端。仓库内注册了 `office` 一套系统。

## 2. 目录结构

```
auto-check-system/
├── frontend/                  统一前端（端口 5000）
│   ├── app.py                 页面托管 + /api/systems 注册表
│   ├── systems.json           系统注册表 [{id, name, backend_url, description}]
│   ├── templates/index.html   页面：侧边栏 + 分步流程
│   └── static/                script.js / style.css
├── common/                    公共能力（各后端复用）
│   ├── app_base.py            create_app 应用工厂：全部 API 路由
│   ├── excel_processor.py     Excel 读写 / 重算 / 排序 / 截图导出
│   ├── text_helpers.py        数值与日期格式化工具
│   └── xl_lock.py             Excel COM 进程锁
├── systems/
│   └── office/                示例数据点检（端口 5001）
│       ├── config.py          模板位 / 数据映射 / 排序规则 / 截图区域
│       ├── text_generator.py  点评文字生成规则
│       ├── app.py             入口 = create_app(CONFIG)
│       └── uploads/           上传文件与产物（运行时生成）
├── examples/                  示例模板与示例数据
├── launcher.py                一键启动 / 停止（单窗口 + Job 对象）
├── backup_snapshot.py         快照备份脚本
├── 启动系统.bat / 停止服务.bat / 备份快照.bat
├── requirements.txt
└── README.md
```

## 3. 核心处理流程

处理链路拆成 **4 个可独立触发的步骤**，另有一个一键入口把它们串起来：

| 步骤 | 接口 | 做什么 | 耗时 |
|---|---|---|---|
| ① 合并数据 | `POST /api/merge` | 复制 working→result、合并数据源、Excel 重算、按 `sort_rules` 排序、校验 | 约 30s |
| ② 生成文字 | `POST /api/texts` | 读 result.xlsx 调 `generate_texts` 并缓存 | 约 5s |
| ③ 生成截图 | `POST /api/screenshots` | 渲染 PNG（主表 8 张 + 产品B 表 1 张） | 约 60~100s |
| ④ 下载文件 | `GET /api/download` | 存到本地存档目录 + 浏览器下载（`?force=1` 强制重出截图） | 秒级 |
| **一键点检** | `POST /api/process` | ①②③ 串联（截图失败只警告不阻断），前端随后请求 ④ | 约 140s |

分步与一键调用同一批后端函数（`_step_merge` / `_step_texts` / `_generate_screenshots`），只有一套逻辑。

②③④ 可以直接触发：当没有 `result.xlsx`（或模板比结果新）时，`_ensure_result` 会先把当前模板复制成 result.xlsx 再处理，因此仅上传模板与数据也能直接出文字、出截图、下载；执行过 ① 之后，②③④ 使用的就是合并好的结果。① 会清空截图标记 `shots_at`，④ 检测到截图已是最新时跳过重渲染，一键点检因此不会重复截图。结果文件被上一次下载短暂占用时，① 会自动重试（最多 8 次 × 0.35s）并给出提示。未上传的数据源只在界面提示、不阻断生成。

## 4. 核心模块

### 4.1 common/app_base.py —— 应用工厂

`create_app(config)` 根据传入的 config 字典生成完整后端。路由一览：

| 路由 | 作用 |
|---|---|
| `GET /api/config` | 返回前端所需配置（系统信息、模板位、数据源列表、必要分表） |
| `POST /api/upload_template` | 上传模板（表单带 `slot` 指定模板位，缺省 `main`）→ 校验该模板位的 required_sheets → 生成对应的 `template_*.xlsx` 与 `working*.xlsx` |
| `POST /api/upload_data/<sheet_key>` | 上传单个数据源文件（存为 `data_<key>.xlsx`） |
| `POST /api/merge` | ① 合并数据（复制 + 合并 + 重算 + 排序） |
| `POST /api/texts` | ② 生成点检文字 |
| `POST /api/screenshots` | ③ 生成截图（只输出 PNG） |
| `POST /api/process` | 一键点检：①+②+③ 串联（见第 3 节） |
| `GET /api/download` | ④ 下载结果 + 存本地（截图已新鲜则跳过重渲染，`?force=1` 强制重出） |
| `GET /api/status` | 当前状态（模板 / 数据 / 结果 / 文字缓存） |
| `POST /api/reset` | 重置状态（删数据文件与结果、清文字缓存） |

**设计要点**：状态保存在进程内 `session_data` 字典（单例），重启即清空。上传文件上限 100MB；`JSON_SORT_KEYS=False` 保证点检文字段落按 dict 顺序返回。多模板位接口统一带 `slot`：上传模板读表单字段，下载读查询参数。

### 4.2 common/excel_processor.py —— Excel 处理核心

| 函数 | 作用 |
|---|---|
| `validate_workbook` | ZIP 结构 + load_workbook 双重校验，并检查必要分表 |
| `replace_columns_in_workbook` / `replace_columns_batch` | 把数据文件整块写入模板指定列区间（先清空区间，只写值） |
| `merge_linked_result` | 从上游结果表按名称匹配写入目标表指定列（可选机制，由 config 的 `linked_result` 驱动） |
| `recalc_with_excel` | xlwings 调用本机 Excel 重算公式（全局 `_RECALC_LOCK`） |
| `_apply_sort_rules` | 使用 SortFields 对象式 API 按 config 规则降序排序 |
| `export_screenshot_tables` | 渲染 PNG（拆表、筛选、隐藏行列处理、列宽补救）；中间工作簿写入系统临时目录，出图后删除，`keep_doc=True` 可保留 |

排序通过 `ws.api.Sort` 的 SortFields + SetRange + Apply 调用；xlwings 未封装 `Range.sort`，直接写 Sort 对象更稳妥。整行区间整体移动，Excel 会自动保持行内相对引用与 SUM 合计公式正确。

截图相关辅助函数：`_parse_cell_range` / `_xl_filter_rows` / `_xl_bake_values` / `_xl_copy_rect` / `_xl_export_filter` / `_xl_target_range`，配合 `_XL_LOCK` 完成「复制粘贴 + 逐行筛选 + 公式回写计算值」。

### 4.3 systems/office/text_generator.py —— 文字生成

约定导出 `generate_texts(result_path) -> dict`，返回「段落标题 → 段落文字」。多模板位时，每个模板位在配置里用 `text_gen` 指定自己的入口函数，后端对各模板位分别执行后合并成一个 dict：

- 主表 `generate_texts` → `点评表A` / `点评表B`
- 产品B 表 `generate_texts_rgb100` → `活动B战报`

其他约定：

- 门店全称 → 简称映射表 `STORE_SHORT_NAMES`，点评表B 用简称输出
- 完成率双格式兼容：`rate_display`（>2 视为百分数，否则按小数倍数 ×100）与 `format_percent`；相关工具与 `safe_value` / `rate_to_percent` / `get_report_date` 统一收在 `common/text_helpers.py`

具体生成规则见第 6 节。

## 5. 系统配置（示例数据点检）

### 5.1 基本项与模板位

| 项 | 值 |
|---|---|
| 系统 ID / 名称 | `office` / 示例数据点检（端口 5001） |
| 模板位（templates） | **2 个**：`main` 示例重点指标点评表（点评表A / 点评表B / 点评表C）；`rgb100` 活动B（办事处销量完成率）（点评表D）。一个入口挂两个模板位：数据只传一次（上传数据步骤），合并时同一批文件分别写入两个工作簿，各自重算、出文字、出截图、下载 |
| 必要分表（required_sheets） | 主表：点评表A、点评表B、点评表C；产品B 表：点评表D |
| 存档根目录 save_root | `桌面\点检\示例重点指标` |
| 下载文件名 | 主表：`{year}年{month}月{day}日示例重点指标点评表.xlsx`；产品B 表：`{year}年{month}月{day}日活动B办事处销量完成率.xlsx` |
| 文字入口（text_gen） | 主表 `generate_texts` / 产品B 表 `generate_texts_rgb100` |

### 5.2 数据源映射（data_mappings）

每个数据源上传后，其内容被整块覆盖到结果文件对应分表的指定列区间；`start_row` 是写入起始行，**起始行以上按表头 / 标题行保护**：既不清空也不覆盖，始终保持模板原样。

| 数据源（上传标识） | 目标分表 | 替换列区间 | 起始行 | 说明 |
|---|---|---|---|---|
| 数据源1 | 数据源1 | `J` ~ `AN`（31 列） | 2 | 前 9 列（A:I）是模板公式列；源表（SAP ZDEMO 1001）第 1 行是空行 |
| 数据源2 | 数据源2 | `I` ~ `ED`（126 列） | 2 | 前 8 列（A:H）是模板公式列；源表（SAP ZDEMO 1002）第 1 行是空行 |
| 数据源3 | 数据源3 | `M` ~ `AN`（28 列） | 1 | 前 12 列（A:L）是模板公式列；源表第 1 行是日期区间，第 2 行字段名 |
| 数据源4 | 数据源4 | `F` ~ `AC`（24 列） | 1 | 前 5 列是模板公式列 |
| 数据源5 | 数据源5 | `E` ~ `BO`（63 列） | 1 | 前 4 列是模板公式列 |

五个数据源均为 `required: True`（未上传只提示、不阻断）。

**为什么起点不是 A 列**：这五张分表的前部都有一批「维度公式列」（VLOOKUP / XLOOKUP 按物料型号算出的办事处分组、是否产品D 等），由模板维护、数据源里并没有，写成 `A` 会把模板表头和整片公式一起覆盖。前导空行会被自动跳过；`start_row` 对两份 SAP 发货表配 **2**（源表第 1 行是空行，配 1 时行号不推进，第 1 条数据会落到第 1 行抹掉模板表头），营销平台三份配 **1**（R1 日期标题 / R2 字段名，正好与模板的 R1 标题 / R2 表头 / R3 起数据对齐）。

**产品B 模板位（rgb100）的映射**：复用同一批上传文件，写入另一份工作簿。表名按**唯一前缀匹配** —— 配置写 `数据源1` 可命中模板里的 `数据源1示例月`，换月份不必改配置（同前缀命中多张表时直接报错，不做猜测）：

| 数据源（同一个上传位） | 产品B 模板里的分表 | 替换列区间 | 起始行 | 说明 |
|---|---|---|---|---|
| 数据源1 | 数据源1示例月 | `C` ~ `AG`（31 列） | 2 | 前 2 列（A办事处 / B是否产品B）是公式列 |
| 数据源2 | 数据源2示例月 | `C` ~ `EA`（129 列） | 2 | 前 2 列是公式列；`BJ` = 订单数量 |
| 数据源3 | 口径B | `D` ~ `AE`（28 列） | 1 | 前 3 列（A办事处 / B是否产品B / C求和用口径B）是公式列 |

产品B 模板使用上述 3 份数据（它没有数据源4 / 数据源5 的分表），其余结果由表内公式计算：`点评表D` 的口径A = `SUMIFS(数据源1示例月!G:G,…)` / `SUMIFS(数据源2示例月!BJ:BJ,…)` + `L` 列「示例区间口径A」；口径B = `SUMIFS(口径B!C:C,…)`。

### 5.3 排序规则（sort_rules）

重算后在同一 Excel 会话内逐条降序排序（`end_row` 省略则到表内最后使用行）：

| 分表 | 起始行 | 结束行 | 排序列 |
|---|---|---|---|
| 点评表A | 5 | 11 | `N`（总体收入完成率） |
| 点评表B | 4 | —（到末尾） | `H`（产品A完成率） |
| 点评表C | 3 | 8 | `F` |
| 点评表C | 14 | 19 | `F` |

排序区间为 `A{start_row}:{末列}{end_row}`，整行移动。合计行、标题 / 表头行与渠道明细等边界行不参与排序：点评表A 第 4 行（总体合计）与第 12 行起、点评表C 分组边界都排除在区间外。

**产品B 模板位不排序（`sort_rules: []`）**：`点评表D` 的合计公式 `E3=SUM(E4:E12)`、`L3=SUM(L4:L15)` 依赖行位置，整段排序会把「零售渠道A / 事业部A」换进合计区间导致合计变化；需要排序时先调整模板的合计公式。排序区间内也不能出现合并单元格，否则 Excel 抛 `DISP_E_EXCEPTION`。

## 6. 文字生成规则

**段落组成**：**主表**（`generate_texts`）输出 2 段：点评表A / 点评表B；**产品B 表**（`generate_texts_rgb100`）输出 1 段：活动B战报。后端对各模板位分别执行文字生成后合并返回，页面展示顺序为 点评表A → 点评表B → 活动B战报。`config['paused_text_sections']` 可按段落键名屏蔽指定段落。

### 6.1 点评表A

读「点评表A」表，标题【X月X日重点指标战报】。开篇读 `N4`（产品A·总体收入完成率）、`W4`（产品B完成率）。

随后遍历 6 个产品维度（列 → 标签）：

| 列 | `D` | `S` | `W` | `AA` | `AI` | `AP` |
|---|---|---|---|---|---|---|
| 标签 | 产品A | 产品D | 产品B | 产品C | 产品E | 产品F |

每个维度取第 5~11 行的 A 列办事处名与对应列数值，降序取前二与后二。**前二 / 后二均按并列扩展**：第 2 名（或倒数第 2 名）出现同值时，并列的一并列出。

破零句式：完成率 ≤0 记为未破零。全部未破零 → 「所有办事处均未破零」；破零 ≤2 家 → 「除X外，其余办事处均未破零」；否则按未破零家数分支 —— 超过 2 家时列出前二并注明未破零家数，0~2 家时同时输出后二句与未破零句。

### 6.2 点评表B

读「点评表B」表。开篇汇总行读 `G3/H3`（产品A 台数 / 完成率）、`N3/O3`（产品B 台数 / 完成率）、`R3/S3`（产品C 台数 / 完成率）。

模板列位：`F:H` 产品A全品（任务 / 完成 / 完成率）、`J:L` 产品A老品、`M:P` 产品B、`Q:S` 产品C（任务 / 完成 / 完成率）、`T` 是否促销。

从第 4 行起按 C 列分组（S → S组、A → A组、B → B组），D 列门店名经 `get_store_short_name` 转简称，分别读取 H 列产品A完成率、O 列产品B完成率、S 列产品C完成率。每组按产品A / 产品B / 产品C 三个维度输出点评（共用 `_promotion_product_part`，任务完成判定 = 完成率 ≥ 100%）。数据行覆盖到第 90 行，合计行在第 3 行。

末尾按需追加【有促破零】：取「点评表A」第 22~27 行（产品A）、第 33~38 行（产品B）的 F 列破零率，各取倒数两名；区间内没有有效数值时该段不输出。

### 6.3 活动B战报

读独立工作簿的「点评表D」表：

| 位置 | 含义 |
|---|---|
| `A` | 办事处（11 行：7 个办事处 + 示例品牌电视 / 渠道A / 零售渠道A / 事业部A） |
| `B` | 办事处整体任务（末尾「零售渠道A」「事业部A」为 `-`） |
| `C` / `D` | 口径B / 完成率 |
| `E` / `F` | 口径A / 完成率 |
| `G` / `H` | 当月口径B预测 / 预测完成率（不参与点评） |
| `L` | 示例区间口径A（取数辅助列，不进文字也不进截图） |

开篇读合计行 `F3`（口径A完成率）、`D3`（口径B完成率）；「口径A」按 `F` 列、「口径B」按 `D` 列，各从第 4 行取到表尾按完成率降序，输出前二、后二（同样支持并列扩展），不判未破零。B 列为 `-` 的行完成率也为 `-`，非数值自动跳过。

输出示例：

```
【X月X日活动B战报】
截止X月X日，口径A完成率51%，口径B完成率13%。
【口径A】示例品牌电视、示例经营部甲位列前二；渠道A、示例办戊位列后二。
【口径B】示例品牌电视、示例经营部甲位列前二；示例办丁、示例经营部乙位列后二。
```

## 7. 截图导出

点「③ 生成截图」（或一键点检、下载）时，`export_screenshot_tables` 在 `桌面\X年X月X日示例截图\` 生成 **9 张 PNG**：主表 **8 张** + 产品B 表 **1 张**，按主题命名。渲染 PNG 用的中间工作簿写在系统临时目录，出图后随目录一起删除；需要保留时在 `config.py` 的 `screenshot_tables` 里加 `'keep_doc': True`。

| 表 | 来源 / 筛选方式 | PNG 主题名 |
|---|---|---|
| 点评表A_产品A | 点评表A split 拆表（keep `A` + `B:O` = 产品A，含产品G） | 点评表A_产品A.png |
| 点评表A_产品D产品B产品C规格A | 点评表A split 拆表（keep `A` + `P:S` + `T:W` + `X:AA` + `AF:AI`；夹在中间的「品类X」`AB:AE` 不保留） | 点评表A_产品D产品B产品C规格A.png |
| 点评表A_产品H规格A销售额销量 | 点评表A split 拆表（keep `A` + `AJ:AU`） | 点评表A_产品H规格A销售额销量.png |
| 点评表A_全表 | 点评表A 整表，直接复制 `A1:AU18`（标题行 + 表头行 + 7 家办事处 + 合计行，47 列） | 点评表A_全表.png |
| S组 | 点评表B，表头 `A1:S3` + C 列 = S | S组.png |
| A组 | 点评表B，表头 `A1:S3` + C 列 = A | A组.png |
| B组 | 点评表B，表头 `A1:S3` + C 列 = B | B组.png |
| 点评表C | 点评表C 直接复制 `A1:I31`（产品A / 产品B / 产品C 三个板块） | 点评表C.png |
| 活动B | 产品B 模板位（rgb100）的「点评表D」表，直接复制 `A1:F14`（标题 + 表头 + 合计 + 11 行；G/H 预测列与 L 辅助列不进图） | 活动B.png |

**为什么用 Excel 复制粘贴来渲染**：模板里的颜色绝大部分来自条件格式（如点评表A 有 70 条规则），openpyxl 逐格复制不会携带条件格式。xlwings 的 `Range.copy → paste` 可一次带过条件格式、行高、列宽、合并单元格与数字格式；粘贴后 `_xl_bake_values` 把公式回写为计算值，避免截图文档引用源文件。PNG 通过 `Range.to_png` 渲染（失败时回退 `CopyPicture` 或可见窗口重截）。

**隐藏行列与筛选的处理**：模板中被隐藏的行 / 列（如点评表A 的 `AB`/`AC`/`AE`、点评表B 的 `E`）不会出现在 PNG 中。跨表复制 Range 不携带 Hidden 属性，因此复制时会逐列 / 逐行补设 `Hidden`，列宽自适应也会跳过隐藏列；S/A/B 组筛选通过 `_xl_filter_rows` 读取 `EntireRow.Hidden` 批量判断。

**筛选生效状态下的兜底**：当模板表带着 AutoFilter 且处于已筛选状态（`FilterMode = True`）时，Excel 会拒绝复制含合并单元格的区域（报「无法对合并单元格执行此操作」）。代码在复制前调用 `_xl_disable_filter` 关闭源表筛选（源表只读、不回存）并快照隐藏行；选区与合并区不一致时，`_xl_relax_merges` 临时拆开该合并区，复制后再恢复。保存模板时建议先清除表的筛选状态。

**工作表激活**：截图前用原生 COM `ws.api.Activate()` 激活目标工作表，而不是 xlwings 的 `ws.activate()`：后者会校验 `apps.active`，本机开着其它 Excel 实例时可能抛 `Could not activate App`。原生调用只切换活动表，失败也不致命；`printer` 外观失败时会自动回退 `to_png`。

**拆表 / 排序 / 合计 / 列宽**：

- **split 拆表**：点评表A 按产品列拆成 3 张子表（A 列办事处固定最左），避免单图过宽；`keep` 支持多段非连续区间与开放区间（如 `'AJ:'`，按第 3 行表头最后一列展开），模板右侧增删列不必改配置。
- **sort_col 降序**：S/A/B 组筛选表写入时按完成率列降序，可在配置里用 `sort_col` 覆盖排序列。
- **合计行沿用**：点评表B 第 3 行合计跨簿复制会因公式未重算落 0，因此从源表读回真实计算值写回。
- **列宽补救**：xlwings 保存时不写入缺失的列维度，重新打开时按 `StandardWidth` 渲染会让表格横向拉宽。保存后用 openpyxl 回写真实列宽与 `StandardWidth`，PNG 渲染用第二个 Excel 实例重新打开。

## 8. 运行环境与依赖

| 项 | 值 |
|---|---|
| 运行解释器 | `python`（Python 3.12）—— `启动系统.bat` 使用 PATH 中的 `python` |
| 依赖包 | `flask` / `flask-cors` / `openpyxl` / `xlwings` |
| 公式引擎 | Microsoft Excel（xlwings 调用，仅 Windows） |

依赖直连 PyPI 下大包容易超时，可用国内镜像：`python -m pip install -i https://pypi.tuna.tsinghua.edu.cn/simple <包名>`。

## 9. 启动与停止

**一键启动**：双击 `启动系统.bat` → 执行 `python launcher.py start`：检查依赖 → 后台启动各后端与前端（单窗口）→ 自动打开浏览器 `http://127.0.0.1:5000`。日志实时写入 `logs\`。已在运行的服务会因端口占用自动跳过。窗口内**按回车**即停止并退出。服务进程放入「关闭即终止」的 Job 对象，launcher 退出时自动清理。

**停止**：`停止服务.bat` → `python launcher.py stop`：结束监听端口的进程、所有 `app.py` 进程（含 Flask reloader 父子进程）与残留的 `EXCEL.EXE`。文件夹被占用时优先执行它。

## 10. 扩展与约定

- **新增系统**：复制 `systems/office/` → 修改 `config.py` → 实现 `text_generator.py`（约定 `generate_texts(result_path)`）→ 在 `frontend/systems.json` 注册。
- **下游通报系统**：配置 `linked_result`（source_path / source_sheet / source_match_col / source_data_cols / target_*），合并时由 `merge_linked_result` 按名称匹配写列；可复用 `systems.office.text_generator` 的简称映射。
- **uploads 目录三件套**：`template_master.xlsx`（原始模板）→ `working.xlsx`（工作副本）→ `result.xlsx`（结果）。启动时会清理残留的 `data_*.xlsx`。
- **文字段落顺序**：依赖后端 `JSON_SORT_KEYS=False` 与前端 `preferredFirst=['点评表A']`，调整顺序时注意这两处。
- **完成率兼容**：`rate_display` 对 >2 的数值按百分数处理，其余按小数倍数 ×100；点评函数内部分组点评统一按小数倍数解释（×100 换算百分数），避免 >200% 被误判。
- **段落开关**：文字段（`paused_text_sections`）、排序（`sort_rules.enabled`）、截图（`screenshot_tables.enabled`）三处各自独立，停用某板块时需一起设置。
- **改代码前**可运行 `备份快照.bat`（`backup_snapshot.py` → `backup/<时间戳>/`，跳过 uploads / logs / backup）。

## 11. 工程细节

- **合并写入用 openpyxl 逐格处理**：xlwings 大区间写入可能静默丢数据或行错位，且会把字符串重新解析；写入前保护表头与公式列，只覆盖数据区间。
- **xlwings 单实例独占**：公式重算用全局 `_RECALC_LOCK` 串行化；截图导出用 `_XL_LOCK`。
- **模板外部链接**：带外部链接的模板通过 openpyxl 保存可能损坏链接引用，默认按无外部链接处理并仅告警，不阻断流程。
- **表名解析**：先精确匹配，再尝试唯一前缀；多个同前缀表存在时直接报错，不做猜测。
- **结果文件占用**：下载后结果文件可能被 Excel 短暂占用，合并前会多次重试并给出明确提示。
- **编码**：批处理脚本为 GBK + CRLF，其余源码为 UTF-8。

## 文档

- 示例数据使用说明见 [`examples/README.md`](examples/README.md)
- 示例模板与示例数据位于 `examples/templates/` 与 `examples/data/`

## 许可

个人学习与展示用途。
