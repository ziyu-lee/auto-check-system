from openpyxl import load_workbook
from common.text_helpers import safe_value, format_percent, rate_display, get_report_date
# 点评表B：门店全称 → 简称
STORE_SHORT_NAMES = {
    '示例城市A示例门店一号专卖店': '门店A',
    '示例城市A示例门店二号专营店': '门店B',
    '示例城市B示例门店三号体验店': '门店C',
    '示例城市B示例门店四号旗舰店': '门店D',
    '示例城市C示例门店五号加盟店': '门店E',
}


def get_store_short_name(full_name):
    """门店全称 → 简称；未收录的全称原样返回。"""
    if full_name is None:
        return full_name
    return STORE_SHORT_NAMES.get(str(full_name), str(full_name))




def generate_texts(result_path):
    """① 示例重点指标点评表 的文字（主模板）。"""
    wb = load_workbook(result_path, data_only=True)
    texts = {
        '点评表A': generate_office_review(wb),
        '点评表B': generate_promotion_review(wb),
    }
    # 活动B 从主模板独立出去，由 generate_texts_rgb100 生成；
    # 主模板即使还带着那张 sheet 也不再输出这段（避免同一份通报里出现两遍 产品B）。
    # 「活动A」已过期：新模板不再包含这张 sheet。
    # 只有表还在（旧模板 / 旧结果文件）时才生成这一段，避免凭空产出
    # 「【活动A】工作表不存在」这种垃圾段落。
    # 表在时生成的这段仍会被 config['paused_text_sections'] 过滤掉（保持暂停）。
    if '活动A' in wb.sheetnames:
        texts['活动A点评'] = generate_double11_review(wb)
    wb.close()
    return texts


def generate_texts_rgb100(result_path):
    """② 活动B（独立模板）的文字。

    独立工作簿的 sheet = 点评表D / 数据源1示例月 / 数据源2示例月 / 口径B / 产品B型号 / 对应表，
    只有「点评表D」表参与文字生成；数据表只负责被公式引用。
    """
    wb = load_workbook(result_path, data_only=True)
    try:
        texts = {}
        if '点评表D' in wb.sheetnames or '活动B' in wb.sheetnames:
            texts['活动B战报'] = generate_rgb_100_review(wb)
        return texts
    finally:
        wb.close()


def generate_office_review(wb):
    if '点评表A' not in wb.sheetnames:
        return "【点评表A】工作表不存在"
    ws = wb['点评表A']
    lines = []
    today = get_report_date()
    date_str = f"{today.month}月{today.day}日"
    lines.append(f"【{date_str}重点指标战报】")
    # 10 月新模板列位（该表从 AZ 列 52 列缩到 AU 列 47 列，产品分组重排）：
    #   产品A B:O（B产品A收入 C达成 D完成率 / E产品A销额 F达成 G完成率 /
    #               H产品G收入 I达成 J完成率 / K产品G销额 L达成 M完成率 /
    #               N总体收入完成率 O总体销售额完成率）
    #   产品D P:S(S)  产品B T:W(W)  产品C X:AA(AA)  新品类 AB:AE(AE)
    #   产品E AF:AI(AI)  产品H规格A销售额 AJ:AM(AL)  产品F AN:AQ(AP)  产品H销售额 AR:AU(AT)
    # 开篇：产品A完成率取 N4（总体收入完成率），产品B 完成率取 W4
    laser_rate = format_percent(safe_value(ws['N4']))
    rgb_rate = format_percent(safe_value(ws['W4']))
    lines.append(f"截止{date_str}，产品A完成率{laser_rate}，产品B完成率{rgb_rate}。")

    # 各品类「完成率」所在列（模板：产品G已并入「产品A」，故由 7 个维度降为 6 个；
    # 表里的「新品类」AB:AE 未纳入点评，如需要加 ('AE','新品类') 即可）
    # 办事处数据行固定取第 5~11 行（第4行为全渠道合计，第12行起为其它口径合计）
    product_config = [('D','产品A'),('S','产品D'),('W','产品B'),
                      ('AA','产品C'),('AI','产品E'),('AP','产品F')]
    for col, label in product_config:
        items = []
        for r in range(5, 12):
            val = safe_value(ws[f'{col}{r}'])
            name = safe_value(ws[f'A{r}'])
            if name is None:
                continue
            if val is not None and isinstance(val, (int, float)):
                items.append((val, name))
        if not items:
            continue
        positive = [(v,n) for v,n in items if v > 0]
        zero = [(v,n) for v,n in items if v <= 0]
        sorted_items = sorted(items, key=lambda x: x[0], reverse=True)
        top2 = _top_names(sorted_items)
        bottom2 = _bottom_names(sorted_items)
        def join_names(lst):
            """lst 可能是 [(值, 名称)] 也可能是 [名称]，统一转成名称列表。"""
            return '、'.join([n for _, n in lst] if lst and isinstance(lst[0], tuple) else lst)
        if not positive:
            lines.append(f"【{label}】所有办事处均未破零。")
        elif len(positive) <= 2:
            lines.append(f"【{label}】除{join_names(positive)}外，其余办事处均未破零。")
        else:
            # 破零/未破零的句式沿用原逻辑：未破零超过 2 家时不再报后二（那几家往往正排在末位，
            # 一起报会让同一批名字在一行里出现两次）；1 家未破零时后二句与未破零句都输出。
            if zero:
                if len(zero) > 2:
                    lines.append(f"【{label}】{join_names(top2)}位列前二；{join_names(zero)}等{len(zero)}家办事处未破零。")
                else:
                    lines.append(f"【{label}】{join_names(top2)}位列前二；{join_names(bottom2)}位列后二。{join_names(zero)}等{len(zero)}家办事处未破零。")
            else:
                lines.append(f"【{label}】{join_names(top2)}位列前二；{join_names(bottom2)}位列后二。")
    return "\n".join(lines)

def generate_promotion_review(wb):
    if '点评表B' not in wb.sheetnames:
        return "【点评表B】工作表不存在"
    ws = wb['点评表B']

    today = get_report_date()
    month_str = f"{today.month}月"
    date_str = f"{today.month}月{today.day}日"

    # ---- 总览行 ----
    # 模板列位（该表当前 A~T，合并标题 A1:S1；T=是否促销）：
    #   F=产品A全品任务 G=完成 H=完成率 I=预激励
    #   J=产品A老品任务 K=完成 L=完成率
    #   M=产品B任务 N=完成 O=完成率 P=预激励
    #   Q=产品C任务 R=完成 S=完成率      ← 新增产品C点评（原销售额 Q~U 已撤）
    #   T=是否促销
    # ⚠️ 用户要求「点评表B的销售额生成功能去除」：Q~U 的销售额块已不再读；
    #    模板把这段换成了产品C Q:S，现按原产品A/产品B 逻辑加回产品C点评。
    laser_count = safe_value(ws['G3'])
    laser_rate = rate_display(safe_value(ws['H3']))
    rgb_count = safe_value(ws['N3'])
    rgb_rate = rate_display(safe_value(ws['O3']))
    guimi_count = safe_value(ws['R3'])       # 产品C完成台数（合计行）
    guimi_rate = rate_display(safe_value(ws['S3']))
    lines = [f"【{month_str}促销门店销售竞赛点评】"]
    lines.append(
        "截止" + date_str + "，各门店销售产品A" + str(laser_count) + "台，任务完成率" + laser_rate + "；"
        "产品B销售" + str(rgb_count) + "台，任务完成率" + rgb_rate + "；"
        "产品C销售" + str(guimi_count) + "台，任务完成率" + guimi_rate + "。"
    )

    # ---- 按组收集门店完成率（第 4 行起）----
    # 10 月新模板只有 S/A/B 三组（C 组兜底保留，无门店时该组自动跳过不输出）
    groups = {'S组': ['S'], 'A组': ['A'], 'B组': ['B'], 'C组': ['C']}
    group_stores = {g: [] for g in groups}
    for r in range(4, ws.max_row + 1):
        group_val = safe_value(ws.cell(row=r, column=3))    # C 列：分组 S/A/B
        name = safe_value(ws.cell(row=r, column=4))         # D 列：门店名称
        if not name:
            continue
        laser_rate_v = safe_value(ws.cell(row=r, column=8))    # H 列：产品A全品完成率
        rgb_rate_v = safe_value(ws.cell(row=r, column=15))     # O 列：产品B 完成率（旧模板在 L 列）
        guimi_rate_v = safe_value(ws.cell(row=r, column=19))   # S 列：产品C完成率（原销售额列，模板换成产品C）
        store = {
            'name': get_store_short_name(name),
            'laser': laser_rate_v if isinstance(laser_rate_v, (int, float)) else None,
            'rgb': rgb_rate_v if isinstance(rgb_rate_v, (int, float)) else None,
            'guimi': guimi_rate_v if isinstance(guimi_rate_v, (int, float)) else None,
        }
        for gname, vals in groups.items():
            if group_val in vals:
                group_stores[gname].append(store)
                break

    # ---- 分组点评（产品A / 产品B / 产品C）----
    for gname in ['S组', 'A组', 'B组', 'C组']:
        stores = group_stores[gname]
        if not stores:
            continue  # 该组无门店，忽略该组点评行
        parts = []
        laser_part = _promotion_product_part(stores, 'laser', '产品A')
        if laser_part:
            parts.append(laser_part)
        rgb_part = _promotion_product_part(stores, 'rgb', '产品B')
        if rgb_part:
            parts.append(rgb_part)
        # 产品C 按用户要求加回（与产品A/产品B 同一套 _promotion_product_part 逻辑）
        guimi_part = _promotion_product_part(stores, 'guimi', '产品C')
        if guimi_part:
            parts.append(guimi_part)
        # 销售额那段（_promotion_product_part(stores, 'sale', '销售额')）已按用户要求取消（）
        if parts:
            lines.append(f"【{gname}】{'；'.join(parts)}；")

    # ---- 有促破零（依赖“点评表A”表，在 C 组之后输出）----
    if '点评表A' in wb.sheetnames:
        ws_office = wb['点评表A']
        parts = []
        laser_bottom2 = _bottom_two_names(ws_office, 22, 27)
        if laser_bottom2:
            parts.append("、".join(laser_bottom2) + "产品A破零率位列后二")
        rgb_bottom2 = _bottom_two_names(ws_office, 33, 38)
        if rgb_bottom2:
            parts.append("、".join(rgb_bottom2) + "产品B破零率位列后二")
        if parts:
            lines.append("【有促破零】" + "；".join(parts) + "！")

    return "\n".join(lines)


def _bottom_two_names(ws_office, a_start, a_end):
    """
    取“点评表A”表中某行区间内，按 F 列破零率倒数两名的 A 列办事处名称。
    :param ws_office: “点评表A”工作表
    :param a_start: 起始行号
    :param a_end: 结束行号
    :return: 破零率最低的两名办事处名称列表（不足两名则返回实际数量）
    """
    rows = []
    for r in range(a_start, a_end + 1):
        name = safe_value(ws_office.cell(row=r, column=1))
        rate = safe_value(ws_office.cell(row=r, column=6))
        if name and isinstance(rate, (int, float)):
            rows.append((rate, name))
    rows.sort(key=lambda x: x[0])
    return [n for _, n in rows[:2]]


def fmt_amount(value):
    """销售额（万元）显示：保留 1 位小数，去掉无意义的尾随 0（66.10→66.1，100.0→100）。

    ⚠️ 点评表B不再输出销售额，本函数目前**没有调用点**；
    恢复销售额点评时继续用它格式化 R3 的销售额合计。
    """
    if value is None:
        return ""
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return str(value)
    s = f"{round(float(value), 1):.1f}"
    return s.rstrip('0').rstrip('.') if '.' in s else s


def _top_names(items, n=2):
    """降序取前 n 名；第 n 名出现并列时，并列的一并列出（都算「前二」）。"""
    if not items:
        return []
    picked = list(items[:n])
    i = n
    while i < len(items) and items[i][0] == picked[-1][0]:
        picked.append(items[i])
        i += 1
    return [name for _, name in picked]


def _bottom_names(items, n=2):
    """降序取后 n 名；并列的一并列出。

    例：产品F里示例办甲与示例办戊完成率都是 0.1429（并列第 5），
    后二会输出「示例办甲、示例办戊、示例办丙」三家而不是只取倒数两名。
    """
    if not items:
        return []
    k = min(n, len(items))
    picked = list(items[-k:])
    i = len(items) - k - 1
    while i >= 0 and items[i][0] == picked[0][0]:
        picked.insert(0, items[i])
        i -= 1
    return [name for _, name in picked]


def _rank_top_bottom(ws, rows, col, name_col='A'):
    """按 col 列完成率对指定行区间降序排序，返回 (前二名单, 后二名单)。

    非数值（如 '-'）的行自动跳过；不足 2 行时前二/后二就是全部行；
    前二/后二均按 _top_names / _bottom_names 的规则处理并列。
    """
    items = []
    for r in rows:
        name = safe_value(ws[f'{name_col}{r}'])
        if name is None:
            continue
        val = safe_value(ws[f'{col}{r}'])
        if val is not None and isinstance(val, (int, float)):
            items.append((val, name))
    if not items:
        return [], []
    items.sort(key=lambda x: x[0], reverse=True)
    return _top_names(items), _bottom_names(items)


def generate_rgb_100_review(wb):
    """活动B：读独立模板的「点评表D」表（用户独立出来的新表）。

    表结构（10 月版主模板里的旧 产品B 表已废弃，这里以新表为准）：
      R1 标题（A1:F1 合并）
      R2 表头：A办事处 B办事处整体任务 C口径B D完成率 E口径A F完成率
              （G 当月口径B预测 / H 预测完成率 / L 区间口径A 均不参与点评）
      R3 合计：C3/E3 是 SUM，D3=C3/B3、F3=E3/B3
      R4~R14 十一家（末尾「零售渠道A」「事业部A」的 B 列是 '-'，完成率显示 '-'）
    开篇读合计行 F3（口径A完成率）、D3（口径B完成率）；
    两个维度各按完成率降序，输出前二、后二（不判未破零）。
    ⚠️ 与旧表列序相反：旧表 C=口径A / E=口径B，新表 C=口径B / E=口径A，
       所以财务看 F 列、市场看 D 列，别照旧代码抄。
    非数值（'-'）自动跳过，所以 B 列为 '-' 的两行不会进排名。
    """
    if '点评表D' in wb.sheetnames:
        ws = wb['点评表D']
        fin_col, mkt_col = 'F', 'D'          # 新表：财务=F，市场=D
        rows = range(4, ws.max_row + 1)      # 行数随模板增减自动跟随
    elif '活动B' in wb.sheetnames:
        # 兼容旧主模板那张表（D=财务完成率、F=市场完成率，行 4~10）
        ws = wb['活动B']
        fin_col, mkt_col = 'D', 'F'
        rows = range(4, 11)
    else:
        return "【活动B】工作表不存在"

    today = get_report_date()
    date_str = f"{today.month}月{today.day}日"
    lines = [f"【{date_str}活动B战报】"]

    fin_rate = format_percent(safe_value(ws[f'{fin_col}3']))
    mkt_rate = format_percent(safe_value(ws[f'{mkt_col}3']))
    lines.append(f"截止{date_str}，口径A完成率{fin_rate}，口径B完成率{mkt_rate}。")

    for col, label in [(fin_col, '口径A'), (mkt_col, '口径B')]:
        top2, bottom2 = _rank_top_bottom(ws, rows, col)
        if not top2:
            continue
        lines.append(f"【{label}】{'、'.join(top2)}位列前二；{'、'.join(bottom2)}位列后二。")
    return "\n".join(lines)


def generate_double11_review(wb):
    """活动A点评（新增）：读取「活动A」表。

    表结构（19 行 17 列，单位：万）：
      R1 标题 | R2 表头：A办事处 B全品类 C总达成 D达成率
              E电视 F达成 G达成率 | H产品A I达成 J达成率
              K产品G L达成 M达成率 | N产品I O达成 P达成率 | Q同期
      R3 合计（由 R11/R14/R19 渠道行汇总，不是各办事处相加）
      R4~R8 五家办事处（取数范围）| R9 示例部门A | R10 其它（全 '-'）| R11~R19 渠道明细
    开篇读合计行 D3（整体达成率）；四个维度取 4~8 行按达成率降序，输出前二、后二。

    ⚠️ 两条口径（用户确认）：
      1) **取数范围均不包含「示例部门A」**（第 9 行），四个维度一视同仁。
         该口径只作用于取数，**文字里不再标注**「（不包含示例部门A）」
         （用户要求删除该字样，取数范围不变）；
      2) 维度与表头的对应关系：样本里的「产品H」↔ 表头「电视」(G 列)——
         表里没有「产品H」列，用「产品G」(M 列) 对不上样本的前二/后二，
         用「电视」则完全吻合（用户已确认此理解）；「产品I」↔「产品I」(P 列)。
         「产品G」(M 列) 未纳入点评。
    """
    if '活动A' not in wb.sheetnames:
        return "【活动A】工作表不存在"
    ws = wb['活动A']
    today = get_report_date()
    date_str = f"{today.month}月{today.day}日"
    lines = [f"【{date_str}活动A点评】"]

    total_rate = format_percent(safe_value(ws['D3']))
    lines.append(f"截止{date_str}，整体达成率{total_rate}。")

    # 取数范围统一为第 4~8 行（五家办事处），**均不包含「示例部门A」**（第 9 行）；
    # 该口径只作用于取数，生成文字里不再出现「（不包含示例部门A）」标注。
    # 第 10 行「其它」全为 '-' 也不参与。R11~R19 是渠道明细，只进截图不进文字。
    dims = [('D', '全品类'), ('G', '产品H'), ('J', '产品A'), ('P', '产品I')]
    for col, label in dims:
        top2, bottom2 = _rank_top_bottom(ws, range(4, 9), col)
        if not top2:
            continue
        lines.append(f"【{label}】{'、'.join(top2)}位列前二；{'、'.join(bottom2)}位列后二。")
    return "\n".join(lines)


def _promotion_product_part(stores, key, label):
    """
    生成某组某产品的点评文字（任务完成判定 = 完成率 >= 100%）。
    产品A / 产品B / 产品C三句共用本函数，只是 key 与 label 不同。
    销售额那段 取消（要恢复就补回 store 的 'sale' 完成率再传 key='sale'）。
    :param stores: [{'name':..., 'laser':..., 'rgb':..., 'guimi':...}]
    :param key: 'laser' / 'rgb' / 'guimi'（原还有 'sale'）
    :param label: '产品A' / '产品B' / '产品C'（原还有 '销售额'）
    :return: 点评文字；该产品无任何门店数据时返回 ''
    """
    items = []
    for s in stores:
        v = s[key]
        if v is not None:
            items.append((s['name'], v))
    if not items:
        return ""

    # 完成率为「小数倍数」：0.85=85%、1.05=105%、2.725975=272.6%，统一 ×100 换算成百分数。
    # 不能用「最大值 > 2 视为百分数」的启发式：完成率本就可能 > 200%
    # （如 2.725975 = 272.6%），会被误判为 2.7%，导致本该「完成任务」的门店被识别成
    # 「完成 3%，暂列第一」。本项目完成率统一按小数倍数解释（与 common/text_helpers 约定一致）。
    rated = [(n, v * 100) for n, v in items]
    rated.sort(key=lambda x: x[1], reverse=True)

    completed = [(n, p) for n, p in rated if p >= 100]
    if not completed:
        # 情况A：无门店完成任务，取完成率最高者，显示完成率
        top_name, top_p = rated[0]
        return top_name + label + "任务完成" + str(round(top_p)) + "%，暂列第一"

    # 情况B：有门店完成任务（完成率降序，≤2 全列，>2 前两名加“等”，不显示完成率）
    done_names = [n for n, _ in completed]
    if len(done_names) <= 2:
        return f"{'、'.join(done_names)}完成{label}任务"
    return f"{'、'.join(done_names[:2])}等完成{label}任务"
