import os
import re
import time
import zipfile
from contextlib import contextmanager
from datetime import datetime
from datetime import date as _dt_date, time as _dt_time, timedelta as _dt_timedelta
from decimal import Decimal as _Decimal
from openpyxl import Workbook, load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter
from openpyxl.utils.exceptions import InvalidFileException
import xlwings as xw
from common.text_helpers import safe_value
from common.xl_lock import CrossProcessLock

def validate_workbook(file_path, required_sheets=None):
    if not os.path.exists(file_path):
        return False, f"文件不存在: {file_path}"
    if os.path.getsize(file_path) == 0:
        return False, "文件大小为0"

    try:
        with zipfile.ZipFile(file_path, 'r') as zf:
            if '[Content_Types].xml' not in zf.namelist():
                return False, "不是有效的 .xlsx 文件"
    except zipfile.BadZipFile:
        return False, "文件损坏（BadZipFile）"
    except Exception as e:
        return False, f"ZIP检查失败: {e}"

    try:
        wb = load_workbook(file_path, read_only=True)
        sheets = wb.sheetnames
        wb.close()
    except InvalidFileException as e:
        return False, f"无效文件: {e}"
    except OSError as e:
        return False, f"系统错误: {e}"
    except Exception as e:
        return False, f"未知错误: {e}"

    if required_sheets:
        missing = [s for s in required_sheets if s not in sheets]
        if missing:
            return False, f"缺少工作表: {', '.join(missing)}"
    return True, None

def _is_blank_row(row_vals):
    """整行为空（None / 空串）判定：用于跳过源表的前导空行。"""
    if not row_vals:
        return True
    for v in row_vals:
        if v is None:
            continue
        if isinstance(v, str) and not v.strip():
            continue
        return False
    return True


@contextmanager
def _open_data_rows(data_file):
    """流式打开数据源：read_only 模式边读边给，不把整张表读进内存。

    数据源2这类源表有 100+ 列、上万行，原来一次性 list() 出来是上百万个
    Python 对象，峰值内存几百 MB；read_only 只读当前行，内存基本恒定。

    注意：有些导出工具写出的 xlsx 里 <dimension ref="A1"/> 与实际数据不符
    （如示例品牌营销平台导出的数据源3/数据源4/数据源5），openpyxl 只读
    模式会拿它当 max_row/max_col，结果只读到第 1 行 1 列 —— 表现为「数据没
    合并上」。这里先 reset_dimensions() 置空上限，强制按 XML 实际内容流式读。
    """
    wb = load_workbook(data_file, read_only=True, data_only=True)
    try:
        ws = wb.active
        try:
            ws.reset_dimensions()
        except AttributeError:  # 老版本 openpyxl 没有该接口，退化为按声明维度读
            pass
        yield ws.iter_rows(values_only=True)
    finally:
        wb.close()


def concat_data_files(data_files, out_path, drop_if_filled=None, log=None):
    """把多个结构相同的数据源首尾拼接成一个临时 xlsx（值 / 类型保持源表原样）。

    用途：SAP 1002 与同结构的客户 1003 两份导出，行数据要合并进同一张表
    再一次性粘贴（模板里只有一个「数据源2」分表装它们）。

    三个要点：
      · 每个源表的**前导空行**都丢掉。SAP 导出的两份文件第 1 行都是空行，
        如果原样拼接，第 2 份的空行会落在中间变成一条空数据 —— 而
        replace_columns_batch 只在「起始行」跳过空行，中间的不会跳。
        丢掉之后合并文件第 1 行就是第 1 条数据，配 start_row=2 正好从第 2 行
        开始写，与单份源表的行为完全一致。
      · 逐行 append，不经过 Excel，字符串前导零（如 0152188018）不会丢。
      · 可按列做「只保留该列为空的行」过滤（见 drop_if_filled）。

    :param data_files: 源文件路径列表，顺序即拼接顺序（主源在前）
    :param out_path: 输出的临时 xlsx 路径
    :param drop_if_filled: 与 data_files 等长的列表，元素为列字母或 None。
        给列字母时，**该列有值的行会被丢弃**，只保留该列为空的行。
        为什么需要：SAP 的 1003 导出只按客户过滤、没按分公司过滤，
        分公司（N 列）有值的行本来就包含在 1002 那份里，合并时留着会重复计数。
    :param log: 可选的日志函数，用于打印每个源保留了/跳过了多少行
    :return: 实际写入的数据行数汇总
    """
    filters = list(drop_if_filled or [])
    wb = Workbook(write_only=True)
    ws = wb.create_sheet('Sheet1')
    total = 0
    for idx, path in enumerate(data_files):
        letter = filters[idx] if idx < len(filters) else None
        col_idx = None
        if letter:
            col_idx = column_index_from_string(str(letter).upper()) - 1
        kept = dropped = 0
        with _open_data_rows(path) as rows:
            started = False
            for row_vals in rows:
                if not started:
                    if _is_blank_row(row_vals):
                        continue
                    started = True
                if col_idx is not None:
                    v = row_vals[col_idx] if col_idx < len(row_vals) else None
                    if not (v is None or (isinstance(v, str) and not v.strip())):
                        dropped += 1
                        continue
                ws.append(list(row_vals))
                total += 1
                kept += 1
        if log and (dropped or col_idx is not None):
            log('     %s：保留 %d 行%s' % (
                os.path.basename(path), kept,
                '，跳过 %s 列（分公司）有值的 %d 行' % (letter, dropped) if dropped else
                ('（%s 列全为空）' % letter if col_idx is not None else '')))
    if total == 0:
        try:
            wb.close()
        except Exception:
            pass
        raise Exception('合并数据源时没有读到任何数据行：%s'
                        % ', '.join(os.path.basename(p) for p in data_files))
    wb.save(out_path)
    wb.close()
    return total


def replace_columns_in_workbook(target_path, data_file, sheet_name, start_col_letter, end_col_letter,
                                 start_row=1):
    """单数据源替换（保留给单独调用的场景），内部走批量版。"""
    return replace_columns_batch(
        target_path, [(data_file, sheet_name, start_col_letter, end_col_letter, start_row)])[0]


# 会被 Excel「输入解析」改写成数字/日期的字符串形态。
# xlwings 写入字符串走的是 Excel 的输入解析：'00123' 会变成 123（丢前导零）、
# '2026-01-02' 会变成日期、'1.50' 会变成 1.5。编码类字段（门店 CIS 编码、物料组…）
# 一旦被改写，模板里的 VLOOKUP/XLOOKUP 就匹配不上，整张表的公式会全崩。
_NUMERIC_LIKE = re.compile(r'^\s*[-+]?\d{1,3}(,\d{3})+(\.\d+)?\s*$'      # 1,234 / 1,234.5
                           r'|^\s*[-+]?\d+(\.\d+)?([eE][-+]?\d+)?\s*$'   # 123 / 1.5 / 1e3
                           r'|^\s*[-+]?\d+(\.\d+)?%\s*$'                 # 50%
                           r'|^\s*[-+]?\d+/\d+\s*$')                     # 3/4
_DATE_LIKE = re.compile(r'^\s*\d{4}\s*[-/年]\s*\d{1,2}\s*[-/月]\s*\d{1,2}\s*日?\s*$'
                        r'|^\s*\d{1,2}\s*[-/]\s*\d{1,2}\s*[-/]\s*\d{2,4}\s*$')


def _com_safe(v):
    """把 win32com 转不成 COM VARIANT 的 Python 类型换成 Excel 认的等价形式。

    openpyxl 读到「时间格式」单元格会给 datetime.time、「时长」格式给 datetime.timedelta，
    这两个类型 xlwings 写入时直接抛
    `TypeError: Objects of type 'datetime.time' can not be converted to a COM VARIANT`。
    Excel 自己的时间就是「1899-12-30 起算的小数天」，按这个换算即可无损落回原样式。
    """
    if isinstance(v, _dt_time):
        return datetime.combine(_dt_date(1899, 12, 30), v)
    if isinstance(v, datetime):          # 必须在 date 之前判断（datetime 是 date 的子类）
        return v
    if isinstance(v, _dt_date):
        return datetime(v.year, v.month, v.day)
    if isinstance(v, _dt_timedelta):
        return v.total_seconds() / 86400.0
    if isinstance(v, _Decimal):
        return float(v)
    if isinstance(v, (bytes, bytearray)):
        return v.decode('utf-8', 'replace')
    return v


def _looks_parseable(s):
    """字符串被 Excel 写入时会不会被重新解析成数字/日期。"""
    if not isinstance(s, str):
        return False
    t = s.strip()
    if not t:
        return False
    return bool(_NUMERIC_LIKE.match(t) or _DATE_LIKE.match(t))


def _preset_text_format(ws, matrix, start_row, start_col):
    """把「源里是文本、但 Excel 会当成数字/日期」的单元格预先设成文本格式。

    必须在写入之前调用：Excel 只有在单元格已经是文本格式时才会原样保留这类字符串。
    按列把连续行合并成区间再设格式，避免逐格 COM 调用。
    """
    by_col = {}
    for ri, row in enumerate(matrix):
        for ci, v in enumerate(row):
            if _looks_parseable(v):
                by_col.setdefault(ci, []).append(ri)

    def set_text(r1, r2, col):
        try:
            ws.range((r1, col), (r2, col)).api.NumberFormat = "@"
        except Exception:
            pass

    for ci, ris in by_col.items():
        col = start_col + ci
        run_start = prev = ris[0]
        for r in ris[1:]:
            if r == prev + 1:
                prev = r
            else:
                set_text(start_row + run_start, start_row + prev, col)
                run_start = prev = r
        set_text(start_row + run_start, start_row + prev, col)


def _excel_serial(v):
    """把 datetime 换算成 Excel 日期序列值（1899-12-30 记作 0），用于和读回的 float 比对。"""
    if isinstance(v, datetime):
        d = v - datetime(1899, 12, 30)
        return d.days + (d.seconds + d.microseconds / 1e6) / 86400.0
    return None


def _val_same(a, b):
    """比较写入期望值与读回值是否一致（容忍数字/文本数字/日期序列值之间的形态差异）。"""
    a_empty = a is None or (isinstance(a, str) and a.strip() == '')
    b_empty = b is None or (isinstance(b, str) and b.strip() == '')
    if a_empty and b_empty:
        # Excel 写空字符串会落成空单元格，None 与 '' 视为等价
        return True
    if isinstance(a, str) and isinstance(b, str):
        return a == b
    if isinstance(a, datetime) and isinstance(b, datetime):
        return a == b
    # 时间/日期写入后读回来可能是 float（Excel 序列值），需要换算后再比
    sa, sb = _excel_serial(a), _excel_serial(b)
    if sa is not None and isinstance(b, (int, float)):
        return abs(sa - float(b)) <= 1e-6
    if sb is not None and isinstance(a, (int, float)):
        return abs(sb - float(a)) <= 1e-6
    try:
        return abs(float(a) - float(b)) <= 1e-6
    except (TypeError, ValueError):
        return str(a) == str(b)


def _row_written(ws, row, c1, c2, expect):
    """读回目标行的 c1~c2 列，逐列与期望值比对，确认 Range 赋值真的落地了。"""
    got = ws.range((row, c1), (row, c2)).value
    if not isinstance(got, list):
        got = [got]
    if len(got) < len(expect):
        got = got + [None] * (len(expect) - len(got))
    for idx, (g, e) in enumerate(zip(got, expect)):
        if not _val_same(g, e):
            print("        [校验] 第%d行 第%d列 期望=%r 实际=%r" % (row, idx + 1, e, g))
            return False
    return True


def _has_external_links(path):
    """模板里是否存在外部链接（有公式引用了其它工作簿）。"""
    try:
        with zipfile.ZipFile(path) as z:
            return any('externalLink' in n for n in z.namelist())
    except Exception:
        return False


def _resolve_sheet_name(sheetnames, name):
    """按配置里的分表名找出工作簿里真实的表名，返回实际名字。

    有的模板数据表名带月份后缀（如「数据源1示例月」「数据源2示例月」），
    用户每个月会把表名改一次。配置里只写主名（'数据源1'），这里做：
      精确匹配 → 前缀唯一匹配 → 报错（多张同前缀时要求改表名，绝不猜）。
    """
    if name in sheetnames:
        return name
    hits = [s for s in sheetnames if str(s).startswith(name)]
    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        raise Exception(f'模板中有多张以「{name}」开头的分表（{"、".join(hits)}），'
                        f'无法确定写哪一张，请把表名改成唯一')
    raise Exception(f'模板中不存在分表：{name}（现有分表：{"、".join(sheetnames)}）')


def replace_columns_batch(target_path, tasks):
    """把多个数据源整表搬到目标模板的对应位置：先清空目标区间，再逐格写入。

    用 openpyxl 逐格写，是「原样搬运」最忠实的方式 —— 值、类型、前导零、空字符串
    都保持源表原样（Excel 的 Range 赋值会把"看起来像数字的文本"重新解析成数字，
    大区块赋值还会被静默丢弃，就是这么出的事）。

    ⚠️ 模板**含外部链接**时 openpyxl 保存可能把文件写坏（事故：它会把
    workbook.rels 里写法不规范的外部链接关系丢掉、却仍保留公式对它的引用 → 悬空引用
    → Excel 拒绝打开）。按用户要求默认视作"无外部链接"，这种情况只告警、不阻断。

    :param tasks: [(data_file, sheet_name, start_col_letter, end_col_letter[, start_row]), ...]
                  start_row：数据写到目标表的起始行，缺省 1。
                  起始行以上属于表头/标题行，既不清空也不写入，始终保持模板原样
                  （数据源1、数据源2这类第 1 行就是表头的源表必须配 2）。
    :return: 每个任务写入的行数列表（顺序与 tasks 一致）
    """
    if _has_external_links(target_path):
        # 按用户要求，默认视作"没有外部链接"：这里只告警、不阻断流程。
        # 那次带外部链接的模板，openpyxl 保存后 Excel 打不开，属偶发情况；
        # 真遇到打不开时，按下面提示在 Excel 里断开链接再重新上传即可。
        print('[replace] 警告：模板含外部链接，写回后 Excel 可能打不开。'
              '若确实打不开，请在 Excel 里「数据 → 编辑链接 → 断开链接」后重新上传模板。')

    wb = load_workbook(target_path)
    try:
        counts = []
        for task in tasks:
            data_file, sheet_name, start_col_letter, end_col_letter = task[:4]
            start_row = int(task[4]) if len(task) > 4 and task[4] else 1
            resolved_sheet = _resolve_sheet_name(wb.sheetnames, sheet_name)
            ws = wb[resolved_sheet]
            start_col = column_index_from_string(start_col_letter)
            end_col = column_index_from_string(end_col_letter)
            last_row = ws.max_row

            def clear_row(r):
                for c in range(start_col, end_col + 1):
                    ws.cell(row=r, column=c).value = None

            r = start_row
            with _open_data_rows(data_file) as rows:
                for row_vals in rows:
                    # 源表前导空行直接丢弃：既不占目标行、也不清空目标表头
                    # （营销平台导出的发货表第 1 行是空行，以前会把表头抹掉）
                    if _is_blank_row(row_vals) and r == start_row:
                        continue
                    clear_row(r)
                    if not _is_blank_row(row_vals):
                        for c_idx, val in enumerate(row_vals):
                            col = start_col + c_idx
                            if col > end_col:
                                break
                            ws.cell(row=r, column=col).value = val
                    r += 1

            # 源表比上一轮短时，把多余的行清干净
            for tail in range(r, last_row + 1):
                clear_row(tail)

            written = r - start_row
            if written == 0:
                # 一行都没读到 = 数据源有问题（空表、选错表、或 dimension 异常），
                # 静默通过会得到一个"看似生成成功但没数据"的结果，这里直接报错暴露
                raise Exception(
                    f'数据源未读到任何数据行：{os.path.basename(data_file)} → {sheet_name}')
            counts.append(written)
        wb.save(target_path)
        return counts
    finally:
        wb.close()


def merge_linked_result(target_path, lr, system_id=''):
    """从上游结果表按名称匹配，把指定源列值写入目标表指定列。

    用于「下游通报」类系统：数据不来自用户上传，而是自动从上游系统
    （如 office）生成的 result.xlsx 拉取。由 config 的 linked_result 驱动，
    当前无系统配置该项（原 promo_zero 系统已于 删除）。
    lr 结构：
      source_path / source_sheet / source_match_col(名称匹配列)
      source_data_cols: {目标列: 源列}
      target_sheet / target_match_col(名称匹配列) / start_row / end_row
    名称匹配不上时该行保持模板原值；源表不存在时抛异常让流程明确失败。

    注意：目标模板常含条件格式等 openpyxl 不完全支持的部件，用 openpyxl 重新
    保存会丢弃这些部件并损坏文件（Excel/xlwings 将无法再打开）。因此目标表写入
    走 xlwings 原生 API 以保留模板全部部件；源表仅用 openpyxl 只读、不保存。
    """
    source_path = lr['source_path']
    if not os.path.exists(source_path):
        raise Exception(f"上游结果表不存在: {source_path}（请先在生成点评表的系统跑一次生成）")

    src = load_workbook(source_path, data_only=True)
    try:
        if lr['source_sheet'] not in src.sheetnames:
            raise Exception(f"上游结果表缺少工作表: {lr['source_sheet']}")
        sws = src[lr['source_sheet']]
        smc = column_index_from_string(lr['source_match_col'])
        src_map = {}
        for r in range(1, sws.max_row + 1):
            name = sws.cell(row=r, column=smc).value
            if name is None:
                continue
            n = str(name).strip()
            if not n or n in ('门店名称', '合计'):
                continue
            src_map[n] = {
                tc: sws.cell(row=r, column=column_index_from_string(sc)).value
                for tc, sc in lr['source_data_cols'].items()
            }
    finally:
        src.close()

    # ---- 写目标表（xlwings 原生，保留模板全部部件，避免 openpyxl 保存损坏）----
    import xlwings as xw
    from openpyxl.utils import column_index_from_string as _cifs
    app = None
    wb = None
    try:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        wb = app.books.open(target_path)
        if lr['target_sheet'] not in [s.name for s in wb.sheets]:
            raise Exception(f"目标表缺少工作表: {lr['target_sheet']}")
        tws = wb.sheets[lr['target_sheet']]
        tmc = _cifs(lr['target_match_col'])
        start = lr.get('start_row', 3)
        end = lr.get('end_row')
        if not end:
            used = tws.api.UsedRange
            end = used.Row + used.Rows.Count - 1
        matched = 0
        for r in range(start, end + 1):
            name = tws.range((r, tmc)).value
            if name is None:
                continue
            n = str(name).strip()
            if n in src_map:
                for tc, v in src_map[n].items():
                    tws.range((r, _cifs(tc))).value = v
                matched += 1
        wb.save()
        wb.close(); wb = None
        app.quit(); app = None
    except Exception as e:
        if wb:
            try: wb.close()
            except Exception: pass
        if app:
            try: app.quit()
            except Exception: pass
        raise e
    print(f"[{system_id}] linked_result: 匹配写入 {matched} 家门店")
    return matched


def recalc_with_excel(file_path, sort_rules=None):
    app = None
    wb = None
    try:
        try:
            with open(file_path, 'r+b'):
                pass
        except IOError:
            time.sleep(0.5)
            try:
                with open(file_path, 'r+b'):
                    pass
            except IOError:
                raise Exception("文件被其他程序占用，请关闭所有 Excel 窗口")

        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        wb = app.books.open(file_path)
        app.calculate()
        if sort_rules:
            _apply_sort_rules(wb, sort_rules)
        wb.save()
        wb.close()
        wb = None
        app.quit()
        app = None
        time.sleep(0.3)
    except Exception as e:
        if wb:
            try:
                wb.close()
            except:
                pass
        if app:
            try:
                app.quit()
            except:
                pass
        raise e


def _apply_sort_rules(wb, sort_rules):
    """在已打开的 Excel 工作簿上按配置规则做降序排序。

    每条规则：{'sheet': 表名, 'start_row': 起始行, 'end_row': 结束行(可省略=到表内最后使用行),
               'column': 排序列字母}
    整行区间整体移动，Excel 会自动保持行内相对引用公式正确、合计公式(SUM区间)不变。
    工作表不存在则跳过；其余异常向上抛出（让流程以明确错误失败，避免静默生成未排序文件）。
    """
    for rule in sort_rules or []:
        if rule.get('enabled') is False:
            print(f"[sort] 跳过：{rule.get('sheet')} 已暂停（enabled=False）")
            continue
        sheet_name = rule['sheet']
        start_row = rule['start_row']
        end_row = rule.get('end_row')
        col = rule['column']
        try:
            ws = wb.sheets[sheet_name]
        except Exception:
            print(f"[sort] 跳过：工作表 {sheet_name} 不存在")
            continue
        used = ws.api.UsedRange
        last_col = used.Column + used.Columns.Count - 1
        if not end_row:
            end_row = used.Row + used.Rows.Count - 1
        rng = ws.range((start_row, 1), (end_row, last_col))
        key_rng = ws.range(f'{col}{start_row}:{col}{end_row}')
        # xlwings 0.36 已移除 Range.sort，且 Range.Sort 旧式调用参数易报 E_INVALIDARG，
        # 改用 SortFields + SetRange + Apply 对象式排序：
        # Order=2(xlDescending), Header=2(xlNo), Orientation=1(xlTopToBottom), SortMethod=1(xlPinYin)
        srt = ws.api.Sort
        srt.SortFields.Clear()
        srt.SortFields.Add(Key=key_rng.api, SortOn=0, Order=2, DataOption=0)
        srt.SetRange(rng.api)
        srt.Header = 2
        srt.MatchCase = False
        srt.Orientation = 1
        srt.SortMethod = 1
        srt.Apply()
        print(f"[sort] {sheet_name} 行{start_row}~{end_row} 按 {col} 列降序排序完成")


# ---------- 截图用表格导出（xlwings / Excel 复制粘贴） ----------
# 改用 Excel 复制粘贴：一次性带过条件格式、行高、列宽、合并单元格、数字格式，
# 解决 openpyxl 逐格复制丢色 + 筛选表数据行行高/默认列宽丢失的问题。
# 系统本就依赖本机 Excel 做公式重算，导出多花几秒属预期。

def _parse_cell_range(ref):
    """'A1:AT18' -> (min_row, min_col, max_row, max_col)"""
    from openpyxl.utils.cell import range_boundaries
    min_col, min_row, max_col, max_row = range_boundaries(ref)
    return min_row, min_col, max_row, max_col


def _xl_autofit_range(ws, range_ref):
    """按内容自动拉宽列，避免数据位数变多后列宽不足显示成 ####。

    用 Excel 原生 AutoFit（按内容真实渲染宽度计算，自动处理百分比/千分位/小数/CJK，
    在不可见窗口下也可靠），且仅「按需加宽」：原列宽已够则保持模板设计，
    不够才扩到能完整显示（留 0.5 余量，单个列宽封顶 60，避免个别超长内容把截图拉爆）。
    """
    min_row, min_col, max_row, max_col = _parse_cell_range(range_ref)
    ncols = max_col - min_col + 1
    # 记录自适应前各列宽（保留模板特意设计的较宽列，不被 AutoFit 收窄）与隐藏状态
    before = {}
    hidden = {}
    for ci in range(ncols):
        c = min_col + ci
        try:
            hidden[c] = bool(ws.api.Columns(c).Hidden)
        except Exception:
            hidden[c] = False
        try:
            w = ws.api.Columns(c).ColumnWidth
        except Exception:
            w = 8.43
        before[c] = w if (w and w >= 1) else 8.43
    try:
        ws.range(range_ref).api.Columns.AutoFit()
    except Exception:
        pass
    # 仅加宽、不收窄：target = max(原设计宽, AutoFit宽+0.5)，封顶 60
    for ci in range(ncols):
        c = min_col + ci
        if hidden.get(c):
            # 隐藏列不参与自适应 —— AutoFit 和「设列宽」都会把它重新显示出来，
            # 这里保持隐藏（否则用户特意隐藏的列又会在截图里露头）
            try:
                ws.api.Columns(c).Hidden = True
            except Exception:
                pass
            continue
        try:
            after = ws.api.Columns(c).ColumnWidth
        except Exception:
            after = before[c]
        target = max(before[c], (after or 0) + 0.5)
        target = min(target, 60.0)
        try:
            ws.api.Columns(c).ColumnWidth = target
        except Exception:
            pass


# 跨进程锁：与 app_base 的重算锁同名，保证同一时刻只有一次 Excel 自动化操作
# （各系统后端是独立进程，threading.Lock 管不到别的进程）
_XL_LOCK = CrossProcessLock('xl_excel')


def _xl_disable_filter(ws):
    """关掉该表的筛选（AutoFilter），并返回「被隐藏的行号集合」（1 基绝对行号）。

    为什么必须关：工作表处于「筛选生效」状态（FilterMode=True）时，Excel 会拒绝
    复制任何含合并单元格的区域，直接抛「无法对合并单元格执行此操作」
    —— 的新模板「点评表B」带着 AutoFilter 保存（AutoFilterMode=False
    但 FilterMode=True 的组合也试过），10 张截图全挂就是这么来的。
    源表只做读取、从不回存，所以这里关筛选只影响内存里那份副本，磁盘文件不动。

    返回隐藏行集合是为了让分组表（S/A/B）继续「跳过隐藏行」——
    筛选可能真的隐藏了行，先快照再关，语义与之前读实时 Hidden 一致。
    """
    hidden = set()
    try:
        u = ws.api.UsedRange
        first = int(u.Row)
        last = first + int(u.Rows.Count) - 1
        hid = ws.range((first, 1), (last, 1)).api.EntireRow.Hidden
        hid = list(hid) if isinstance(hid, (list, tuple)) else [hid]
        for i, h in enumerate(hid):
            if h:
                hidden.add(first + i)
    except Exception:
        pass
    try:
        if ws.api.AutoFilterMode:
            ws.api.AutoFilterMode = False
            print(f"[截图] {ws.name}：源表带筛选，已临时关闭（仅内存，不改源文件）")
    except Exception as e:
        print(f"[截图] {ws.name}：关闭筛选失败，复制可能报合并单元格错误: {e}")
    return hidden


def _xl_filter_rows(src_ws, header_end_row, tpl, hidden_rows=None):
    """按 config 的 groups / store_names，从源表(点评表B)返回需复制的源行号列表。
    - store_names: filter_col 列值匹配的门店行，按 store_names 给定顺序输出
    - groups: filter_col 列值属于 groups 的行，保持源顺序
    hidden_rows: 预先快照的隐藏行号集合（关筛选前取的）。None 时读实时 Hidden。
    """
    fc = column_index_from_string(tpl.get('filter_col', 'C'))
    last = src_ws.api.UsedRange.Row + src_ws.api.UsedRange.Rows.Count - 1
    if last <= header_end_row:
        return []
    raw = src_ws.range((header_end_row + 1, fc), (last, fc)).value
    vals = raw if isinstance(raw, list) else [raw]
    # 被用户隐藏的数据行整行跳过（截图跳过隐藏内容）。
    # 读一次整段的 Hidden 属性，比逐行 COM 调用快得多；读不到就退化为「不跳过」。
    if hidden_rows is not None:
        hid_idx = {r - (header_end_row + 1) for r in hidden_rows}
        hid = [i in hid_idx for i in range(len(vals))]
    else:
        try:
            hid = src_ws.range((header_end_row + 1, 1), (last, 1)).api.EntireRow.Hidden
            hid = list(hid) if isinstance(hid, (list, tuple)) else [hid]
        except Exception:
            hid = []

    def _visible(idx):
        return not (idx < len(hid) and hid[idx])

    store_names = tpl.get('store_names')
    if store_names:
        order = {str(n).strip(): i for i, n in enumerate(store_names)}
        matched = []
        for idx, v in enumerate(vals):
            if v is None or not _visible(idx):
                continue
            name = str(v).strip()
            if name in order:
                matched.append((order[name], header_end_row + 1 + idx))
        matched.sort(key=lambda x: x[0])
        return [r for _, r in matched]
    groups = {str(g).strip() for g in tpl.get('groups', [])}
    return [header_end_row + 1 + idx for idx, v in enumerate(vals)
            if v is not None and _visible(idx) and str(v).strip() in groups]


def _xl_bake_values(src_ws, dst_ws, min_row, min_col, max_row, max_col):
    """把目标区域公式替换为源表计算值（保留条件格式/数字格式/合并）：
    直接读源表计算值写回目标，避免跨工作簿复制后公式未重算导致落 0。

    Excel 复制默认带公式，跨工作簿粘贴会让公式引用回源文件；
    截图文档应是独立数值，故读源表缓存值再写回，公式随之消除，CF/格式不动。
    """
    vals = src_ws.range((min_row, min_col), (max_row, max_col)).value
    dst_ws.range((min_row, min_col), (max_row, max_col)).value = vals


def _xl_relax_merges(src_ws, dst_ws, min_row, min_col, max_row, max_col):
    """处理「只被复制区域覆盖一部分」的合并单元格。

    Excel 的硬限制：选区如果只盖住某个合并区域的一部分，`Range.Copy` 直接报
    「无法对合并单元格执行此操作」。典型例子：点评表B第 1 行是 A1:U1 的整行合并，
    但要截的只有 A:P（需求），一复制就炸。

    做法：源表里把这类合并**临时拆开**（源表只读、从不回存，磁盘文件不受影响），
    复制完成后立刻复原；同时在目标表按「裁剪到选区内的那一段」重新合并，
    让标题行看起来仍是一整条（A1:P1）。

    返回需要复原的源合并地址列表（已复原的为复原后的地址）。
    """
    broken = []      # [(addr, (a_min_row, a_min_col, a_max_row, a_max_col))]
    seen = set()
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            try:
                addr = src_ws.range((r, c)).api.MergeArea.Address
            except Exception:
                continue
            if not addr or addr in seen:
                continue
            seen.add(addr)
            a = _parse_cell_range(addr.replace('$', ''))
            # 单格（非合并）时 MergeArea 就是自己，跳过
            if a == (r, c, r, c) or (a[0] == a[2] and a[1] == a[3]):
                continue
            if a[0] < min_row or a[1] < min_col or a[2] > max_row or a[3] > max_col:
                broken.append((addr, a))
    for addr, _a in broken:
        try:
            src_ws.range(addr.replace('$', '')).api.UnMerge()
        except Exception as e:
            print(f"[截图] 临时拆分合并单元格失败({addr}): {e}")
    return broken


def _xl_restore_merges(src_ws, dst_ws, broken, min_row, min_col, max_row, max_col):
    """把 _xl_relax_merges 临时拆开的合并复原，并在目标表按选区裁剪后重建。"""
    for addr, a in broken:
        # 源表复原（源表只读，拆开只是为了绕过 Copy 的限制）
        try:
            src_ws.range(addr.replace('$', '')).api.Merge()
        except Exception as e:
            print(f"[截图] 复原源表合并失败({addr}): {e}")
        # 目标表：把合并区裁剪到选区内的那一段，重建同款外观
        r1, c1 = max(a[0], min_row), max(a[1], min_col)
        r2, c2 = min(a[2], max_row), min(a[3], max_col)
        if r2 < r1 or c2 < c1:
            continue
        try:
            if (r1, c1) != (r2, c2):
                dst_ws.range((r1, c1), (r2, c2)).api.Merge()
        except Exception as e:
            print(f"[截图] 目标表重建合并失败({addr}): {e}")


def _xl_copy_rect(src_ws, dst_ws, range_ref):
    """整块复制（值+条件格式+合并+字体边框填充），并显式带过行高、列宽与隐藏状态。

    ⚠️ 跨表复制 Range **不会**带「隐藏」属性——隐藏是整行/整列的属性、
    不属于 Range 的格式，所以用户特意隐藏的行列复制过来后会「复活」。
    这里逐列/逐行补设 Hidden，让截图与截图文档都跳过它们。
    """
    min_row, min_col, max_row, max_col = _parse_cell_range(range_ref)
    src_rng = src_ws.range((min_row, min_col), (max_row, max_col))
    dst_rng = dst_ws.range((min_row, min_col))
    broken = []
    try:
        src_rng.copy(dst_rng)
    except Exception as e:
        if '合并单元格' not in str(e):
            raise
        # 两种成因，依次排掉：
        # ① 源表处于「筛选生效」状态 → 关掉筛选
        # ② 选区只盖住某个合并区的一部分（如 A1:U1 却只截 A:P）→ 临时拆开再抄
        _xl_disable_filter(src_ws)
        try:
            src_rng.copy(dst_rng)
        except Exception:
            broken = _xl_relax_merges(src_ws, dst_ws,
                                      min_row, min_col, max_row, max_col)
            if not broken:
                raise
            src_rng.copy(dst_rng)
            _xl_restore_merges(src_ws, dst_ws, broken,
                               min_row, min_col, max_row, max_col)
    _xl_bake_values(src_ws, dst_ws, min_row, min_col, max_row, max_col)
    for c in range(min_col, max_col + 1):
        try:
            dst_ws.api.Columns(c).ColumnWidth = src_ws.api.Columns(c).ColumnWidth
        except Exception:
            pass
        try:
            dst_ws.api.Columns(c).Hidden = src_ws.api.Columns(c).Hidden
        except Exception:
            pass
    for r in range(min_row, max_row + 1):
        try:
            dst_ws.api.Rows(r).RowHeight = src_ws.api.Rows(r).RowHeight
        except Exception:
            pass
        try:
            dst_ws.api.Rows(r).Hidden = src_ws.api.Rows(r).Hidden
        except Exception:
            pass


def _xl_export_filter(src_ws, dst_ws, tpl, hidden_rows=None):
    """表头整块复制 + 逐行复制筛选数据行（每行自带条件格式），行高列宽一并带过。
    数据行按 sort_col（默认 H=产品A完成率）降序；合计行(行3)直接沿用原大表合计值
    （从源表读回行3真实计算值写回，不按分组重算）。
    hidden_rows: 关筛选前快照的隐藏行号集合（见 _xl_disable_filter）。
    """
    header_range = tpl.get('header_range', 'A1:M3')
    min_row, min_col, max_row, max_col = _parse_cell_range(header_range)
    _xl_copy_rect(src_ws, dst_ws, header_range)
    # 合计行(原大表行3)直接沿用原大表合计值：跨簿复制会把公式求值单元格落 0，
    # 故从源表读回行3真实计算值写回（与数据行同样的规避方式），不按分组重算
    total_vals = src_ws.range((max_row, min_col), (max_row, max_col)).value
    dst_ws.range((max_row, min_col), (max_row, max_col)).value = total_vals
    rows = _xl_filter_rows(src_ws, max_row, tpl, hidden_rows)
    # 按 sort_col 降序（指标列，完成率高的门店排前）
    sort_col = column_index_from_string(tpl.get('sort_col', 'H'))
    def _key(r):
        v = src_ws.range((r, sort_col)).value
        return v if isinstance(v, (int, float)) else float('-inf')
    rows = sorted(rows, key=_key, reverse=True)
    start = max_row + 1
    for i, r in enumerate(rows):
        dst_r = start + i
        src_ws.range((r, min_col), (r, max_col)).copy(
            dst_ws.range((dst_r, min_col)))
        # 用源值整行覆盖：xlwings 整行 copy 会把部分列(G/H 完成/完成率)值置 0，
        # 改为读源值写回规避该坑；条件格式等单元格格式由上面的 copy 带入，写值不删格式
        vals = src_ws.range((r, min_col), (r, max_col)).value
        dst_ws.range((dst_r, min_col), (dst_r, max_col)).value = vals
        try:
            dst_ws.api.Rows(dst_r).RowHeight = src_ws.api.Rows(r).RowHeight
        except Exception:
            pass
    # 合计行(行3)沿用原大表合计值：header_range 复制时已从源表带入，不重算


def _xl_target_range(src_ws, tpl, hidden_rows=None):
    """返回该表在目标工作簿里应被截图的精确范围（A1 表示法）。

    - range 表：直接用原范围（复制时坐标不变）；
    - 筛选表：表头(header_range) + 逐行追加的筛选数据行，按实际命中行数收尾，
      避免 used_range 带来的空白边距；
    - split 表：保留列按升序重排后，左上角 A 到最后一保留列。
    """
    if tpl.get('split'):
        min_row, min_col, max_row, max_col = _parse_cell_range(tpl.get('range', 'A1:AT18'))
        eff_max = _xl_last_header_col(src_ws, min_col, max_col)
        keep = _expand_cols(tpl.get('keep', ['A']), max_col=eff_max)
        return f"A{min_row}:{get_column_letter(len(keep))}{max_row}"
    if tpl.get('range'):
        return tpl['range']
    min_row, min_col, max_row, max_col = _parse_cell_range(tpl.get('header_range', 'A1:M3'))
    n = len(_xl_filter_rows(src_ws, max_row, tpl, hidden_rows)) if src_ws is not None else 0
    return f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row + n}"


def _xl_last_header_col(src_ws, min_col, max_col, header_row=3):
    """返回源表表头行（默认第 3 行）最后一个非空列号。

    用于 keep 里的开放区间（如 'AK:' = AK 到表头最后一列）：模板版本变化时
    右侧新增/删减列都能自动跟随，不会把空列一起截进图片。
    src_ws 为空或读取失败时回退 max_col。
    """
    if src_ws is None:
        return max_col
    try:
        vals = src_ws.range((header_row, min_col), (header_row, max_col)).value
        if not isinstance(vals, (list, tuple)):
            return max_col
        last = max_col
        for i, v in enumerate(vals):
            if v is not None and str(v).strip() != '':
                last = min_col + i
        return last
    except Exception:
        return max_col


def _expand_cols(specs, max_col=None):
    """把 keep 列描述展开成升序去重的 1-based 列号列表。
    specs 元素支持：'A'（单字母）/ 'B:R'（含两端的连续区间）/
    'AK:'（开放区间，AK 到 max_col；max_col 缺省时按表头最后一列）。
    """
    idxs, seen = [], set()
    for s in specs:
        if s.endswith(':') and max_col:
            lo = column_index_from_string(s[:-1])
            for c in range(lo, max_col + 1):
                if c not in seen:
                    idxs.append(c); seen.add(c)
            continue
        if ':' in s:
            a, b = s.split(':')
            lo, hi = column_index_from_string(a), column_index_from_string(b)
            for c in range(min(lo, hi), max(lo, hi) + 1):
                if c not in seen:
                    idxs.append(c); seen.add(c)
        else:
            c = column_index_from_string(s)
            if c not in seen:
                idxs.append(c); seen.add(c)
    return sorted(idxs)


def _xl_copy_split(src_ws, dst_ws, tpl):
    """把一个源表按 keep 列拆成子表：A列(办事处)固定在最左，其后按 keep 顺序保留产品列块。

    实现：整块复制源表 → 显式带过行高/列宽 → 从右往左删除不在 keep 的列 →
    重合并标题行与「办事处」表头（Excel 删列可能拆散合并）。
    返回 {dst_列号: src_列号} 映射，供列宽补救阶段按目标坐标写回。
    """
    min_row, min_col, max_row, max_col = _parse_cell_range(tpl.get('range', 'A1:AT18'))
    # 1) 整块复制（值+条件格式+合并+字体边框填充）
    src_ws.range((min_row, min_col), (max_row, max_col)).copy(
        dst_ws.range((min_row, min_col)))
    _xl_bake_values(src_ws, dst_ws, min_row, min_col, max_row, max_col)
    # 2) 行高 + 列宽 + 隐藏状态（用源表真实渲染宽度，避免 None 列按 StandardWidth 拉宽）
    #    隐藏状态必须在这里补设：跨表复制 Range 不带「隐藏」；删除列发生在其后，
    #    隐藏列若不在 keep 里会顺带被删掉，在 keep 里则保持隐藏、不会出现在截图里。
    for r in range(min_row, max_row + 1):
        try:
            dst_ws.api.Rows(r).RowHeight = src_ws.api.Rows(r).RowHeight
        except Exception:
            pass
        try:
            dst_ws.api.Rows(r).Hidden = src_ws.api.Rows(r).Hidden
        except Exception:
            pass
    for c in range(min_col, max_col + 1):
        try:
            dst_ws.api.Columns(c).ColumnWidth = src_ws.api.Columns(c).ColumnWidth
        except Exception:
            pass
        try:
            dst_ws.api.Columns(c).Hidden = src_ws.api.Columns(c).Hidden
        except Exception:
            pass
    # 3) 删列（从右往左，避免位移影响已删列）
    #    keep 里的开放区间（'AK:'）按表头最后一列展开，模板右侧列变化时自动跟随
    eff_max = _xl_last_header_col(src_ws, min_col, max_col)
    keep = set(_expand_cols(tpl.get('keep', ['A']), max_col=eff_max))
    for c in range(max_col, min_col - 1, -1):
        if c not in keep:
            try:
                dst_ws.api.Columns(c).Delete()
            except Exception:
                pass
    # 4) 删除后 dst 列按 keep 升序重排：第 i 列对应源列 keep[i-1]
    keep_sorted = sorted(keep)
    col_map = {i + 1: keep_sorted[i] for i in range(len(keep_sorted))}
    last = get_column_letter(len(keep_sorted))
    # 5) 重合并标题行与「办事处」表头（删列可能拆散合并）
    try:
        dst_ws.range(f'A{min_row}:{last}{min_row}').merge()
        dst_ws.range(f'A{min_row}:{last}{min_row}').api.HorizontalAlignment = -4108  # xlCenter
    except Exception:
        pass
    try:
        dst_ws.range(f'A{min_row + 1}:A{min_row + 2}').merge()  # 办事处表头 A2:A3
    except Exception:
        pass
    return col_map


def export_screenshot_tables(result_path, spec, out_dir):
    """从 result_path 提取多张表格并渲染成 PNG 截图。

    默认**不再产出「结果截图文档.xlsx」**：这份 xlsx 只是渲染 PNG 的
    中间产物（要它才能带上条件格式/列宽），用户不需要它。做法是把中间文档写到系统临时
    目录，PNG 出完后连目录一起删掉；配置里加 'keep_doc': True 可恢复旧行为（留文档）。

    返回 dict：{'image_dir': PNG 所在目录, 'png_count': 成功张数,
                'doc_path': 保留文档时的路径，否则 None}
    """
    keep_doc = bool(spec.get('keep_doc'))
    # 暂停的板块（'enabled': False）不出图 —— 这里兜一层，避免调用方传进来未过滤的配置
    tables = [t for t in (spec.get('tables') or []) if t.get('enabled') is not False]
    spec = dict(spec)
    spec['tables'] = tables
    if not tables:
        return {'image_dir': spec.get('image_dir') or out_dir, 'png_count': 0, 'doc_path': None}
    tmp_dir = None
    if not keep_doc:
        import tempfile
        tmp_dir = tempfile.mkdtemp(prefix='dj_shotdoc_')
    try:
        return _export_screenshot_tables_impl(
            result_path, spec, out_dir, tmp_dir, keep_doc)
    finally:
        if tmp_dir:
            import shutil as _sh
            _sh.rmtree(tmp_dir, ignore_errors=True)


def _export_screenshot_tables_impl(result_path, spec, out_dir, doc_dir, keep_doc):
    """实际干活那层：复制表格 → 写中间 xlsx → 渲染 PNG。doc_dir 为 None 时文档写 image_dir。"""
    import xlwings as xw
    from openpyxl.utils import get_column_letter as _L
    now = datetime.now()
    # image_dir 优先级：image_dir 直接指定 > image_dir_tpl(含日期占位) > 传入的 out_dir
    image_dir = spec.get('image_dir')
    if not image_dir:
        image_dir_tpl = spec.get('image_dir_tpl')
        if image_dir_tpl:
            image_dir = image_dir_tpl.format(
                year=now.year, month=now.month, day=now.day)
        else:
            image_dir = out_dir
    # 中间文档目录：留文档时与 PNG 同目录，否则在临时目录里（PNG 出完就删）
    doc_dir = doc_dir or image_dir
    os.makedirs(image_dir, exist_ok=True)
    os.makedirs(doc_dir, exist_ok=True)
    filename = (spec.get('file_tpl') or '截图用表格.xlsx').format(
        year=now.year, month=now.month, day=now.day)
    out_path = os.path.join(doc_dir, filename)
    if os.path.exists(out_path):
        try:
            os.remove(out_path)
        except Exception:
            pass

    # 收集：源表里 col_dimensions 缺失的列（xlsx 未存宽度）在 Excel 实际渲染时的列宽。
    # xlwings 设的 api.Columns(c).ColumnWidth 在 xlsx 里不会为缺失列写入 <col> 条目，
    # 再次打开时这些列按 StandardWidth 渲染，整张表被横向拉宽，截图右侧出现大片空白。
    col_widths = {}   # source_sheet -> {letter: api_width}
    std_widths = {}    # source_sheet -> StandardWidth
    hidden_cols = {}   # source_sheet -> {被隐藏的列字母}（跨表复制不带隐藏，补救阶段要显式写回）
    hidden_rows = {}   # source_sheet -> {被隐藏/被筛选掉的行号}（关筛选前的快照）

    with _XL_LOCK:
        app = xw.App(visible=False, add_book=False)
        app.display_alerts = False
        app.screen_updating = False
        # 工作簿缓存：path -> book，支持从不同结果文件取表
        # （表格配置里的 source_path 可指向别的系统的结果文件）
        src_books = {}

        def get_src_book(path):
            if path not in src_books:
                src_books[path] = app.books.open(path)
            return src_books[path]

        dst = app.books.add()
        default_sheet = dst.sheets[0].name
        try:
            # 先收集（src 仍开时读最快）
            for tpl in spec['tables']:
                sn = tpl['source_sheet']
                if sn in col_widths:
                    continue
                try:
                    sws = get_src_book(tpl.get('source_path') or result_path).sheets[sn]
                except Exception:
                    continue
                d = {}
                hd = set()
                try:
                    max_c = sws.api.UsedRange.Column + sws.api.UsedRange.Columns.Count - 1
                except Exception:
                    max_c = 60
                for c in range(1, max_c + 1):
                    letter = _L(c)
                    try:
                        if sws.api.Columns(c).Hidden:
                            hd.add(letter)
                    except Exception:
                        pass
                    try:
                        w = sws.api.Columns(c).ColumnWidth
                    except Exception:
                        continue
                    if w:
                        d[letter] = w
                col_widths[sn] = d
                hidden_cols[sn] = hd
                # 先快照隐藏行、再关掉筛选：筛选生效状态下 Excel 拒绝复制含合并单元格的
                # 区域（事故），且关筛选会让被筛掉的行重新可见，必须留快照
                try:
                    hidden_rows[sn] = _xl_disable_filter(sws)
                except Exception:
                    hidden_rows[sn] = set()
                try:
                    std_widths[sn] = sws.api.StandardWidth
                except Exception:
                    pass

            target_names = set()
            col_maps = {}   # name -> {dst_idx: src_idx}（仅 split 表有）
            for tpl in spec['tables']:
                name = tpl['sheet']
                target_names.add(name)
                try:
                    s_ws = get_src_book(tpl.get('source_path') or result_path).sheets[tpl['source_sheet']]
                except Exception:
                    continue
                try:
                    d_ws = dst.sheets[name]
                except Exception:
                    d_ws = dst.sheets.add(name)
                # 源表默认列宽（8.89/9.64 这类）→ 写入目标表，避免落 openpyxl 默认 8.43
                try:
                    d_ws.api.StandardWidth = s_ws.api.StandardWidth
                except Exception:
                    pass
                if tpl.get('split'):
                    col_maps[name] = _xl_copy_split(s_ws, d_ws, tpl)
                elif tpl.get('range'):
                    _xl_copy_rect(s_ws, d_ws, tpl['range'])
                else:
                    _xl_export_filter(s_ws, d_ws, tpl,
                                      hidden_rows.get(tpl['source_sheet']))
            # 删除未使用的默认空表（仅当工作簿还有其他表时才删；
            # 否则 Excel 会报「工作簿内至少含有一张可视工作表」并中断后续 PNG 渲染）
            sheet_names = [s.name for s in dst.sheets]
            if default_sheet in sheet_names and default_sheet not in target_names:
                if any(n != default_sheet for n in sheet_names):
                    try:
                        dst.sheets[default_sheet].delete()
                    except Exception as e:
                        print(f"[截图] 删除默认空表失败（不影响结果）: {e}")
            dst.save(out_path)
        finally:
            dst.close()
            for _b in src_books.values():
                try:
                    _b.close()
                except Exception:
                    pass
            app.quit()

    # === 列宽补救：把源表 None 列的真实 API 列宽 + StandardWidth 写入 out_path 的 <col> ===
    # 必须在 xlwings save 之后、再次 xlwings 打开截图之前做，否则 None 列仍会按 StandardWidth 渲染。
    try:
        import openpyxl
        wb = openpyxl.load_workbook(out_path)
        for tpl in spec['tables']:
            sn, dn = tpl['source_sheet'], tpl['sheet']
            if dn not in wb.sheetnames:
                continue
            # split 表在 xlwings 阶段已按真实渲染宽度逐列设好，无需补救（且列已重排，按同字母写会错位）
            if dn in col_maps:
                continue
            dw = wb[dn]
            # ⚠️ 只补写「该表实际用到的列」以右的列宽。col_widths 收的是**源表整张
            # UsedRange** 的列宽（源表常比截图范围宽，比如活动A源表用到 Q 列、
            # 截图只要 A:P），若全量写回，目标表右侧会凭空多出一列带列宽的空白列，
            # Excel 的 UsedRange 随之扩到那一列 —— 表现为截图文档/截图右边多一条空白。
            try:
                limit = _parse_cell_range(
                    tpl.get('range') or tpl.get('header_range') or 'A1')[3]
            except Exception:
                limit = None
            for letter, w in (col_widths.get(sn) or {}).items():
                if limit:
                    try:
                        if column_index_from_string(letter) > limit:
                            continue
                    except Exception:
                        pass
                try:
                    dw.column_dimensions[letter].width = w
                except Exception:
                    pass
            # openpyxl 往返会丢 hidden 标记，这里按源表隐藏列显式写回，
            # 保证「结果截图文档.xlsx」里用户隐藏的列同样是隐藏的
            for letter in (hidden_cols.get(sn) or ()):
                if limit:
                    try:
                        if column_index_from_string(letter) > limit:
                            continue
                    except Exception:
                        pass
                try:
                    dw.column_dimensions[letter].hidden = True
                except Exception:
                    pass
            if sn in std_widths:
                try:
                    dw.sheet_format.defaultColWidth = std_widths[sn]
                except Exception:
                    pass
        wb.save(out_path)
        wb.close()
    except Exception as e:
        print(f"[列宽补救] 失败（不影响主流程）: {e}")

    # 可选：把每张表渲染成 PNG，存到桌面的「当日示例截图」文件夹（按主题命名）
    # 重新打开 out_path，让 openpyxl 补救后的 <col> 条目生效
    image_tpl = spec.get('image_tpl')
    if not image_tpl:
        # 「不需要图片时把 image_tpl 留空即可」——表格复制与列宽补救都已完成，
        # 直接返回，不必为了截图再开一次 Excel（否则会拿空文件名去 to_png，
        # 报 unknown file extension 且白等一轮）
        return {'image_dir': image_dir, 'png_count': 0,
                'doc_path': out_path if keep_doc else None}
    # image_dir 已在函数开头算好（= PNG 目录），中间文档可能在临时目录
    os.makedirs(image_dir, exist_ok=True)
    png_count = 0

    def _shot_nonblank(path):
        """to_png 用 CopyPicture(appearance=screen) 截屏：若 Excel 不可见且
        screen_updating=False，区域不会被绘制，会截出纯白空白图（且不报错）。
        用非白像素数判断是否空白，作为「切到可见窗口重截」的兜底依据。"""
        try:
            from PIL import Image
            im = Image.open(path).convert("产品B")
            return sum(1 for p in im.getdata() if p != (255, 255, 255)) >= 50
        except Exception:
            return False

    def _copy_range_to_png(ws_range, path):
        """把 Excel 区域导出为 PNG。
        主方案 CopyPicture(appearance=printer)：按打印/页面布局渲染，不依赖屏幕
        绘制，Excel 窗口即使不可见也能截到正确内容——根治原 screen 外观在
        screen_updating=False 时截出纯白空白图的问题。
        回退方案：xlwings 内置 to_png（screen 外观）。"""
        try:
            from PIL import ImageGrab
            # Appearance=2(xlPrinter)  Format=2(xlBitmap)
            ws_range.api.CopyPicture(Appearance=2, Format=2)
            im = ImageGrab.grabclipboard()
            if im is not None:
                im.save(path)
                return True
        except Exception as e:
            print(f"  [截图] printer 外观失败，回退 to_png: {e}")
        try:
            ws_range.to_png(path)
            return True
        except Exception as e:
            print(f"  [截图] to_png 回退也失败: {e}")
            return False

    def _activate_sheet(ws, name):
        """用原生 COM 激活工作表，绕开 xlwings 的 App 级激活校验。

        为什么不能用 xlwings 的 ws.activate()：它内部会走 App.activate()，
        而后者激活后会断言「自己 == apps.active」，只要本机还开着别的 Excel
        （例如用户手动打开了一份报表），断言就失败并抛
        「Could not activate App! Try to instantiate the App with visible=True.」
        —— 一张图都出不来（实际踩到，10 张全挂）。
        原生 Activate() 只切活动表，不做那层校验；失败也不致命。
        """
        try:
            ws.api.Activate()
        except Exception as e:
            print(f"[{os.path.basename(result_path)}] {name} 激活目标表失败（继续截图）: {e}")

    with _XL_LOCK:
        app2 = xw.App(visible=False, add_book=False)
        app2.display_alerts = False
        # 修复空白截图：必须打开 screen_updating，否则区域不被绘制 -> 纯白空白图
        app2.screen_updating = True
        # 工作簿缓存：path -> book，支持从不同结果文件取表
        src_books2 = {}

        def get_src2(path):
            if path not in src_books2:
                src_books2[path] = app2.books.open(path)
            return src_books2[path]

        dst2 = app2.books.open(out_path)       # 截图目标（已含正确 <col>）
        try:
            for tpl in spec['tables']:
                name = tpl['sheet']
                theme = tpl.get('theme', name)
                try:
                    d_ws = dst2.sheets[name]
                except Exception:
                    continue
                try:
                    s_ws = get_src2(tpl.get('source_path') or result_path).sheets[tpl['source_sheet']]
                except Exception:
                    s_ws = None
                ref = _xl_target_range(s_ws, tpl, hidden_rows.get(tpl['source_sheet']))
                # 自动适配列宽：数据位数增加时原列宽不足会显示成 ####，
                # 这里按内容把列拉宽到能完整显示（已够宽则不动），修复截图 #### 问题
                try:
                    _xl_autofit_range(d_ws, ref)
                except Exception as e:
                    print(f"[{os.path.basename(result_path)}] {name} 列宽自适应失败（不影响截图）: {e}")
                img_name = image_tpl.format(
                    year=now.year, month=now.month, day=now.day,
                    sheet=name, theme=theme)
                img_path = os.path.join(image_dir, img_name)
                try:
                    _activate_sheet(d_ws, name)     # 激活目标表，确保区域被绘制
                    ok = _copy_range_to_png(d_ws.range(ref), img_path)
                    if ok and _shot_nonblank(img_path):
                        png_count += 1
                        print(f"[{os.path.basename(result_path)}] 截图已保存: {img_path}")
                    else:
                        # 没截成（printer 与 to_png 都失败），或截出纯白空白：
                        # 临时切到可见窗口用 screen 外观再试一次（窗口闪一下）。
                        # 不可见的 Excel 在某些状态下不绘制区域，两种外观都会中招。
                        reason = '首次截到空白' if ok else '首次截图失败'
                        print(f"[{os.path.basename(result_path)}] {name} {reason}，改用可见窗口重截")
                        app2.visible = True
                        try:
                            _activate_sheet(d_ws, name)
                            d_ws.range(ref).to_png(img_path)
                        except Exception as e2:
                            print(f"[{os.path.basename(result_path)}] 可见窗口重截失败({name}): {e2}")
                        finally:
                            app2.visible = False
                        if _shot_nonblank(img_path):
                            png_count += 1
                            print(f"[{os.path.basename(result_path)}] 截图已保存(可见兜底): {img_path}")
                        else:
                            print(f"[{os.path.basename(result_path)}] 截图失败({name})："
                                  f"printer / screen 两种外观都截不出内容，"
                                  f"请确认没有别的 Excel 卡在弹窗（保存提示、恢复窗格）上")
                except Exception as e:
                    print(f"[{os.path.basename(result_path)}] 截图失败({name}): {e}")
        finally:
            # 把自适应后的列宽写回截图文档。只有要留文档（keep_doc）时才值得存一次：
            # 不留文档时这份 xlsx 出完 PNG 就被临时目录一起删掉，白存一遍浪费时间
            if keep_doc:
                try:
                    dst2.save(out_path)
                except Exception as e:
                    print(f"[{os.path.basename(result_path)}] 写回列宽失败（不影响已生成的 PNG）: {e}")
            dst2.close()
            for _b in src_books2.values():
                try:
                    _b.close()
                except Exception:
                    pass
            app2.quit()
    return {'image_dir': image_dir, 'png_count': png_count,
            'doc_path': out_path if keep_doc else None}
