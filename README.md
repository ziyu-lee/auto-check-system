# 自动点检系统

把 Excel 报表的日常点检流程自动化：**多来源数据合并 → 公式重算 → 点评文字生成 → 截图导出 → 归档下载**。  
替代「每天手工粘表、对数、写通报、截图存档」的重复劳动，一份配置就能驱动一整套点检流程。

📄 **项目介绍页**：<https://ziyu-lee.github.io/auto-check-system/>（仓库 `index.html`，开启 GitHub Pages 即可访问）

## 功能一览

| 能力 | 说明 |
|---|---|
| 多数据源合并 | 上传的数据按配置写入模板指定列区间，支持附加源合并、空值过滤、同前缀表名匹配 |
| 公式重算 | 调用本机 Excel 重算模板内 SUMIFS / VLOOKUP 等公式，保证结果可取数 |
| 文字生成 | 按规则读取结果表，自动输出多段点评文字（排名、破零、并列扩展、分组点评） |
| 截图导出 | 按主题区域把关键表渲染成 PNG，支持拆列、筛选、隐藏行列处理、列宽补救 |
| 归档下载 | 结果与截图按日期命名存档，并支持浏览器下载 |
| 多模板位 | 一个入口挂多个模板，数据只传一次，分别写入各模板并各自出文字/截图 |

## 架构

```
浏览器 http://127.0.0.1:5000
 │  GET /api/systems  →  frontend/systems.json（系统注册表）
 │
 └─ 示例数据点检 (office) → http://127.0.0.1:5001
```

- **多后端 + 单前端**：每套点检系统是一个独立的 Flask 后端，路由全部由 `create_app(CONFIG)` 工厂生成，新增系统主要改配置。
- **处理链路 4 步 + 一键串联**：`/api/merge` → `/api/texts` → `/api/screenshots` → `/api/download`；`/api/process` 一键点检（②③④ 不要求先跑 ①，没有结果文件时自动用模板当前内容）。
- **双模板位**：`CONFIG['templates']` 挂 `main`（3 张点评表 + 5 张数据表）和 `rgb100`（1 张点评表）两个模板位；同一批上传数据分别粘进两个工作簿，各自出 2 段 / 1 段文字、8 张 / 1 张截图。

## 技术栈

- Python 3.12 + Flask（前端 5000 / 业务服务 5001）
- openpyxl：合并写入、维度修正、列宽补救
- xlwings + Excel COM：公式重算、区域截图（`Range.copy` / `to_png`）
- HTML / CSS / 原生 JS：无框架前端

## 快速开始

```bash
pip install -r requirements.txt
python launcher.py start     # 启动前后端，浏览器打开 http://127.0.0.1:5000
python launcher.py stop      # 停止并清理残留的 Excel 进程
```

Windows 下也可双击 `启动系统.bat` / `停止服务.bat`。

**示例数据**：仓库自带 `examples/`，含两个示例模板和 5 份示例数据源。按 [`examples/README.md`](examples/README.md) 的步骤操作，即可在无业务系统的环境下跑通「上传模板 → 上传数据 → 生成文字 → 导出截图 → 下载结果」的完整流程。

> 运行需要 Windows + 本机 Microsoft Excel（重算与截图依赖 COM）。示例模板的点评表使用静态数值，文字与截图不依赖公式重算即可体验。

## 目录结构

```
frontend/               统一前端（页面 + 上传/点检交互）
common/
  app_base.py           create_app 应用工厂：全部 API 路由
  excel_processor.py    Excel 合并、排序、截图引擎
  text_helpers.py       数值/日期格式化工具
  xl_lock.py            Excel COM 进程锁
systems/office/
  config.py             系统配置：模板位、数据映射、排序、截图区域
  text_generator.py     点评文字生成规则
  app.py                服务入口
examples/               示例模板与示例数据
index.html              项目介绍页（完整技术文档）
launcher.py             一键启动 / 停止
```

## 工程细节

- **合并用 openpyxl 逐格写入**：xlwings 大区间写入会静默丢数据、行错位；写入前保护表头与公式列，只覆盖数据区间。
- **截图前先关筛选、再拆合并区**：Excel 对「筛选生效 + 合并单元格」的区域拒绝复制；代码内置两步兜底并恢复源表原状。
- **表名按唯一前缀解析**：配置只写逻辑表名，模板表名带月份时自动匹配，换月不用改配置。
- **板块启停三处独立开关**：文字段（`paused_text_sections`）、排序（`sort_rules.enabled`）、截图（`screenshot_tables.enabled`）。
- **排序后合计行不被破坏**：指定排序区间，合计行等边界行不参与排序。

## 文档

- 完整架构、配置与规则说明见 [`index.html`](index.html)（在线：<https://ziyu-lee.github.io/auto-check-system/>）
- 示例数据使用说明见 [`examples/README.md`](examples/README.md)

## 许可

个人学习与展示用途。
