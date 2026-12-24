# 自动点检系统

一个面向 Excel 报表流程的自动化工具集：把多来源数据合并进模板、重算公式、生成点评文字、导出截图并归档。适用于需要按日汇总多份报表、自动生成通报文字与截图的企业点检场景。

## 技术栈

- Python 3.12 / Flask（前端 5000、Office 服务 5001）
- openpyxl：逐格写入合并、列宽补救、维度修正
- xlwings + Excel COM：公式重算、区域截图（`CopyPicture`）
- HTML / CSS / 原生 JS：无框架前端

## 功能结构

```
frontend/           Flask 前端，上传模板/数据、生成文字、下载结果
common/
  app_base.py       服务基类：上传、合并、文字、截图、下载 API（按模板位隔离）
  excel_processor.py Excel 合并引擎：维度修正、列宽补救、截图导出
  text_helpers.py    数值格式化、日期解析
  xl_lock.py         Excel COM 进程锁
systems/office/     业务系统实例：列位映射、排序规则、点评文字生成
```

### 双模板位架构

`CONFIG['templates']` 挂多个模板位，数据只上传一次，按映射自动分发：

| 模板位      | 用途    | 文字段 | 截图  |
| -------- | ----- | --- | --- |
| `main`   | 主点检表  | 2 段 | 8 张 |
| `rgb100` | 独立活动表 | 1 段 | 1 张 |

新增模板位只需：在 `config.py` 配 `data_mappings / sort_rules / screenshot_tables`，  
再写 `generate_texts_<key>` 函数，前端会自动渲染上传位与下载按钮。

### 关键工程细节

- **合并默认用 openpyxl 逐格写入**：xlwings 在大表（>3 万格）会静默丢数据。
- **截图前关闭筛选、临时拆合并区**：Excel 对「筛选生效 + 合并单元格」区域拒绝复制。
- **表名按前缀解析**：配置写逻辑名，实际表名带月份时按唯一前缀匹配。
- **排序规则可单独启停**：暂停板块时文字 / 排序 / 截图三处开关独立控制。

## 运行

```bash
pip install -r requirements.txt
python launcher.py start     # 启动前端 + Office 服务
python launcher.py stop      # 停止并清理残留 Excel 进程
```

说明：

1. 完整运行需要 Windows + Microsoft Excel（公式重算与截图依赖 COM）。
2. `examples/` 提供了一套可直接使用的模板与数据，按 `examples/README.md` 的步骤即可跑通完整流程。
