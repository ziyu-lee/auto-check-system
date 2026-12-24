"""
点检文字生成器共用的小工具。

集中放在 common 下，避免每个系统的 text_generator.py 重复定义
safe_value / format_percent，以及与完成率换算相关的两个函数。
被 importlib 动态加载的 text_generator.py 也能直接用
`from common.text_helpers import ...`（后端入口已把项目根加入 sys.path）。
"""

from datetime import datetime, timedelta


def get_report_date(now=None):
    """生成文字所用的「截止日期」。

    日期判定规则（仅对周一做特殊回退）：
    - 周一 12:00 前：周一数据尚未纳入，展示前一天（周日）；
    - 周一 12:00 及之后：展示当天（周一）；
    - 其余星期：直接展示当天。

    :param now: 可注入的"当前时间"，便于测试；默认取 datetime.now()
    :return: datetime 日期（用于推导 月/日）
    """
    if now is None:
        now = datetime.now()
    if now.weekday() == 0 and now.hour < 12:
        return now - timedelta(days=1)
    return now


def safe_value(cell):
    """单元格安全取值：缓存公式结果优先，非常规类型转字符串，其余原样返回。"""
    val = cell.value
    if hasattr(val, 'result'):
        return val.result
    if not isinstance(val, (int, float, str, bool, type(None))):
        try:
            return str(val)
        except Exception:
            return None
    return val


# 完成率存储格式约定（彻底修复「超过 100% 显示成 1%」类问题的关键）：
# 本项目点检表里「完成率」绝大多数是「小数倍数」(0.85=85%、1.05=105%、2.5=250%)，
# 仅个别汇总单元格（如 office 连锁渠道 E17=123）是以「百分数」存储。
# 纯数值无法可靠区分两者（1.05 与 85 都"合理"），任何单一阈值/范围都必然有盲区。
# 因此改由「调用处显式声明格式」：format_percent 等默认按小数倍数(×100)解释，
# 确为百分数的单元格由调用处传 style='percent'。这样无论完成率是否超过 100%/200%，
# 都能精确换算，不再靠猜。

def _to_percent(value, style):
    """完成率数值 → 百分数数值。

    style: 'decimal'(默认, 按小数倍数 ×100) | 'percent'(按百分数原值) | None(默认 decimal)。
    非数值返回 None。
    """
    if not isinstance(value, (int, float)):
        return None
    if style == 'percent':
        return value
    return value * 100  # 默认按小数倍数


def format_percent(value, style=None):
    """任意数值/字符串 → 百分数字符串。

    style: 'decimal' | 'percent' | None(默认 decimal)。见模块顶部约定。
    """
    if value is None:
        return ""
    if isinstance(value, (int, float)):
        p = _to_percent(value, style)
        return f"{round(p)}%" if p is not None else ""
    if isinstance(value, str):
        try:
            return format_percent(float(value), style)
        except (ValueError, TypeError):
            return value
    return str(value)


def rate_to_percent(value, style=None):
    """完成率数值 → 百分比数值。style 同上。"""
    return _to_percent(value, style)


def rate_display(value, style=None):
    """完成率数值 → 百分数字符串。style 同上。"""
    if value is None:
        return ""
    p = _to_percent(value, style)
    if p is None:
        return str(value)
    return f"{round(p)}%"
