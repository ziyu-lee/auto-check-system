"""
示例数据点检 —— 系统配置。

新增一个点检系统 = 复制本目录结构，修改本文件配置 +
实现自己的 text_generator.py（文字生成规则）。

⚠️ 本系统支持**一份入口挂多个模板**（config['templates']）：
   一次上传数据（Tab2），同一批数据会分别粘进每个已上传模板的对应分表，
   各自重算 / 出文字 / 出截图 / 下载。当前两个模板位：
     · main   = 示例重点指标点评表（点评表A / 点评表B / 点评表C）
     · rgb100 = 活动B（用户 从主模板里独立出去的单表）
   主模板的「活动B」sheet 与「活动A」sheet 都已不再要求存在，
   多出来的表不会报错，只是不参与点检。

按 10 月新模板整体更新过列位，改动集中在：
  - data_mappings 五个源全部按「模板维度列之后」校准写入区间（见下方注释）
  - 「数据源4」源表已改名「数据源4」
  - 点评表A全表从 AZ 列(52) 缩到 AU 列(47)，产品A/产品B 等完成率列位全变
  - 点评表B从 19 列(S) 扩到 22 列(V)，产品B/销售额完成率右移
  具体列位见同目录 text_generator.py 各函数开头的注释。
"""
import os

SYSTEM_ID = 'office'
SYSTEM_NAME = '示例数据点检'
BACKEND_PORT = 5001

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
# 当前用户的桌面目录：存档/截图路径一律基于它拼接，
# 不写死具体用户名，换电脑或换账号登录都不会静默保存到不存在的位置
DESKTOP_DIR = os.path.join(os.path.expanduser('~'), 'Desktop')
# 两个模板的产物都存到同一个当日文件夹，方便一起发
SAVE_ROOT = os.path.join(DESKTOP_DIR, '点检', '示例重点指标')
# 截图目录（按日期建子文件夹），两个模板的 PNG 都落在这里，靠 theme 区分文件名
SHOT_DIR_TPL = os.path.join(DESKTOP_DIR, '{year}年{month}月{day}日示例截图')


CONFIG = {
    'system_id': SYSTEM_ID,
    'system_name': SYSTEM_NAME,
    'port': BACKEND_PORT,
    'upload_dir': os.path.join(BASE_DIR, 'uploads'),
    # 结果存档根目录（两个模板共用）
    'save_root': SAVE_ROOT,
    # 暂停的点检文字段（按各模板 text_gen 返回的键名匹配）。
    # 用户要求「暂停活动A任务的点检功能」：
    # 文字段在这里停，排序 / 截图各自看对应配置条目的 'enabled': False。
    # 恢复：把 '活动A点评' 从列表里删掉（三处要一起恢复）。
    'paused_text_sections': ['活动A点评'],

    # ==================================================================
    # 模板位列表：每个元素 = 一个可上传的模板 + 它自己的取数/排序/截图规则
    #   key                 文件名前缀（uploads/template_<key>.xlsx；main 沿用 template_master.xlsx）
    #   name                界面上显示的名字
    #   required_sheets     上传时校验必须存在的分表（缺表直接拒收，别拖到合并才报错）
    #   data_mappings       数据源 → 本模板的替换位置（key 必须与 Tab2 上传位一致，
    #                       这样同一份上传文件能同时喂给多个模板）
    #   sort_rules          重算后按列降序排序
    #   screenshot_tables   截图（PNG）配置
    #   download_name_tpl   下载/存档文件名
    #   text_gen            text_generator.py 里生成本模板文字的入口函数名
    # ==================================================================
    'templates': [
        # ---------------- ① 示例重点指标点评表 ----------------
        {
            'key': 'main',
            'name': '示例重点指标点评表',
            'short_name': '主表',
            'text_gen': 'generate_texts',
            # 模板中必须存在的工作表。
            # 「点评表C」被 sort_rules 和截图配置引用，原先漏在校验外，
            # 缺这张表时不会在上传时报错，而是拖到排序/截图才失败，补上以便提前暴露。
            # 「活动A」已过期（模板不再带这张表）、
            # 「活动B」已独立成单独的模板（见下面 rgb100）——两者都移出必检清单。
            # 旧模板（还带这两张表的）上传也不会报错，多出来的表只是不参与点检。
            'required_sheets': ['点评表A', '点评表B', '点评表C'],
            # 数据源 → 模板中的替换位置（每个模板各不相同，数量任意 0~N）
            # start_col~end_col：源表数据写进模板的列区间；start_row：写到模板的第几行开始
            #
            # ⚠️ 这些源表的前部都有一批「维度公式列」（VLOOKUP / XLOOKUP 按物料型号算出的
            # 办事处分组、是否产品D、是否产品A新品…）。这些列由模板自己维护，**下载的报表里
            # 没有**，所以 start_col 必须落在维度列之后 —— 写成 A 会把模板表头连同整片公式覆盖掉。
            # 维度列宽度 / 数据区起点 / 源表宽度（用真实报表逐列对照实验确认）：
            #   数据源1  维度 A:I ( 9 列) → J:AN   源 31 列  （SAP ZDEMO 1001）
            #   数据源2      维度 A:H ( 8 列) → I:ED   源 126 列 （SAP ZDEMO 1002）
            #   数据源3    维度 A:L (12 列) → M:AN   源 28 列
            #   数据源4  维度 A:E ( 5 列) → F:AC   源 24 列
            #   数据源5      维度 A:D ( 4 列) → E:BO   源 63 列
            # ⚠️ 「1003」不是第 6 张分表：它与 1002 同结构（126 列），合并阶段追加到
            #    「数据源2」已有数据后面，共用 I:ED 这段区间，所以这里列出的仍是 5 张表。
            # 三个营销平台源的前部各新增了一列「产品A新品」，数据区整体后移一列：
            #   数据源4 E→F、数据源3 L→M、数据源5 D→E（end_col 数据源4/数据源5不变，
            #   数据源3由 AO 收敛到 AN —— AO 是上版多算的空列）。
            #
            # start_row：SAP 导出的两份发货表第 1 行是空行（表头在模板里），必须配 2 ——
            #   配 1 时那条空行虽被跳过，但行号不推进，第 1 条数据会落到第 1 行把模板表头抹掉；
            #   营销平台三份报表第 1 行是日期区间标题、第 2 行才是字段名，配 1 正好与模板的
            #   「R1 标题 / R2 表头 / R3 起数据」逐行对齐。
            'data_mappings': {
                '数据源1': {'sheet': '数据源1', 'start_col': 'J', 'end_col': 'AN', 'start_row': 2, 'required': True, 'note': ''},
                '数据源2': {'sheet': '数据源2', 'start_col': 'I', 'end_col': 'ED', 'start_row': 2, 'required': True, 'note': ''},
                # 用户要求停用 1003（数据源不再需要）。配置整条保留，
                # 只加 'enabled': False —— 前端上传位 / 合并 / 未上传检查都会跳过它。
                # 需要恢复时删掉 enabled 这行即可。
                '1003': {'sheet': '数据源2', 'start_col': 'I', 'end_col': 'ED', 'start_row': 2,
                            'enabled': False,
                            'required': False, 'merge_into': '数据源2',
                            # ⚠️ 只合并「N 列（分公司）为空」的行：1003 导出只按客户过滤、
                            # 没按分公司过滤，分公司有值的行本来就包含在 1002 那份里，
                            # 合并留着会重复计数。配置项见 merge_all_data_files。
                            'only_blank_col': 'N',
                            'note': '（已停用）与 1002 合并后写入数据源2'},
                '数据源3': {'sheet': '数据源3', 'start_col': 'M', 'end_col': 'AN', 'start_row': 1, 'required': True, 'note': ''},
                '数据源4': {'sheet': '数据源4', 'start_col': 'F', 'end_col': 'AC', 'start_row': 1, 'required': True, 'note': ''},
                '数据源5': {'sheet': '数据源5', 'start_col': 'E', 'end_col': 'BO', 'start_row': 1, 'required': True, 'note': ''},
            },
            # 结果文件行区间降序排序规则（重算后自动应用）：
            # sheet 表名 | start_row 起始行 | end_row 结束行(省略=到表内最后使用行) | column 排序列字母
            # 排序范围 = A{start_row} : {最后列}{end_row}，整行一起移动；标题/表头（1~3 行）与合计行不动。
            # ⚠️ 排序区间内不能有合并单元格，否则 Excel 排序会抛 DISP_E_EXCEPTION ——
            #    下面几张表的合并单元格都在第 1~2 行标题上，排序区间从第 4/5 行起，安全。
            'sort_rules': [
                # 点评表A：按 N 列（总体收入完成率）降序，行 5~11 共 7 家办事处
                {'sheet': '点评表A', 'start_row': 5, 'end_row': 11, 'column': 'N'},
                # 点评表B：按 H 列（产品A完成率）降序，第 4 行起至表尾
                {'sheet': '点评表B', 'start_row': 4, 'column': 'H'},
                # 点评表C：两段各按 F 列降序
                {'sheet': '点评表C', 'start_row': 3, 'end_row': 8, 'column': 'F'},
                {'sheet': '点评表C', 'start_row': 14, 'end_row': 19, 'column': 'F'},
                # 活动A：按 D 列（全品类达成率）降序，行 4~8 共 5 家办事处
                # （行 9 示例部门A、行 10 其它、行 11~19 渠道明细不参与排序）
                # ⚠️ 用户要求「暂停活动A任务的点检功能」→ enabled False 即跳过排序；
                #    文字段与截图分别见 paused_text_sections / screenshot_tables 里的 enabled 标记。
                #    恢复：把这一行的 enabled 改成 True（或删掉 enabled 键）。
                {'sheet': '活动A', 'start_row': 4, 'end_row': 8, 'column': 'D', 'enabled': False},
            ],
            'download_name_tpl': '{year}年{month}月{day}日示例重点指标点评表.xlsx',
            # 截图配置：默认只出 PNG，不再产出「结果截图文档.xlsx」（用户要求）
            'screenshot_tables': {
                # 输出目录：桌面（PNG 落在下面的 image_dir_tpl 子文件夹里）
                'out_dir': DESKTOP_DIR,
                # 中间文档文件名。只有 keep_doc=True 时这份 xlsx 才会留下来；
                # 默认 False → 文档写在系统临时目录，PNG 出完连目录一起删掉
                'file_tpl': '{year}年{month}月{day}日结果截图文档.xlsx',
                # True = 保留「结果截图文档.xlsx」（旧行为）；False/不写 = 只出图片
                'keep_doc': False,
                # 同时把 8 张表各自渲染成 PNG（由 xlwings 的 to_png 直接调用 Excel 导出，无需 Pillow）：
                # 点评表A按产品列拆成 3 张子表（A列+对应产品列块）+ 1 张整表，
                # 点评表B按 C 列分组筛 3 张，另点评表C 1 张。
                # （活动B 移到 rgb100 模板；活动A  enabled False）
                # 存到桌面的「当日示例截图」文件夹（image_dir_tpl 按日期建子文件夹），
                # 文件名按主题命名（如「点评表A_产品A产品B」「S组」）。
                # 不需要图片时把 image_tpl 留空即可。
                'image_dir_tpl': SHOT_DIR_TPL,
                'image_tpl': '{theme}.png',
                'tables': [
                    # 点评表A：按产品列拆成 3 张子表，A列(办事处)固定在最左，标题头与 15 行办事处均保留
                    # 10 月新模板该表缩到 AU 列(47 列)、18 行，产品分组与完成率列位全变：
                    #   产品A B:O（B收入 C达成 D完成率 / E销额 F达成 G完成率 /
                    #               H产品G收入 I达成 J完成率 / K产品G销额 L达成 M完成率 /
                    #               N总体收入完成率 O总体销售额完成率）
                    #   产品D P:S(S=完成率)  产品B T:W(W)  产品C X:AA(AA)  品类X AB:AE(AE)
                    #   产品E AF:AI(AI)  产品H规格A销售额 AJ:AM(AL)
                    #   产品F AN:AQ(AP)      产品H销售额 AR:AU(AT)
                    # 用户重排拆法，共 3 张（A 列固定最左）：
                    #   第 1 张 = 产品A B:O
                    #   第 2 张 = 产品D P:S + 产品B T:W + 产品C X:AA + 产品E AF:AI
                    #            （夹在中间的「品类X」AB:AE 不保留）
                    #   第 3 张 = 产品H规格A销售额 AJ:AM + 产品F AN:AQ + 产品H销售额 AR:AU
                    # 另有第 4 张整表（不拆列）。
                    {'sheet': '点评表A_产品A', 'source_sheet': '点评表A', 'split': True,
                     'range': 'A1:AU18', 'keep': ['A', 'B:O'],
                     'theme': '点评表A_产品A'},
                    # 第 2 张：产品D(P:S) + 产品B(T:W) + 产品C(X:AA) + 产品E(AF:AI)
                    # keep 支持多段非连续区间（展开成列集合后删非保留列、按源列升序重排），
                    # 所以夹在产品C与 规格A 中间的「品类X」(AB:AE) 被自然跳过、不进这张图。
                    {'sheet': '点评表A_产品D产品B产品C规格A', 'source_sheet': '点评表A', 'split': True,
                     'range': 'A1:AU18', 'keep': ['A', 'P:S', 'T:W', 'X:AA', 'AF:AI'],
                     'theme': '点评表A_产品D产品B产品C规格A'},
                    # 第 3 张：产品H规格A销售额 + 产品F + 产品H销售额（AJ:AU）—— 内容与本次调整前一致，仅主题名改得更贴合
                    {'sheet': '点评表A_产品H规格A销售额销量', 'source_sheet': '点评表A', 'split': True,
                     'range': 'A1:AU18', 'keep': ['A', 'AJ:AU'],
                     'theme': '点评表A_产品H规格A销售额销量'},
                    # 第 4 张：点评表A整表全内容（不拆列），A1:AU18 = 标题行 + 表头行 + 7 家办事处 + 合计行
                    {'sheet': '点评表A_全表', 'source_sheet': '点评表A',
                     'range': 'A1:AU18', 'theme': '点评表A_全表'},
                    # S/A/B 组：点评表B按分组筛选后的内容（表头 A1:S3 + 筛选数据行）
                    # 用户要求扩到 A~S 列（原 A~P）：把 Q 产品C任务 / R 完成 / S 产品C完成率
                    # 三列纳入截图；T「是否促销」及之后的列仍不进图。
                    # 由 A~U 收到 A~P（P=产品B 预激励，Q 起销售额相关列不进图）。
                    # ⚠️ 第 1 行是 A1:U1 整行合并、选区只到 P 会触发 Excel「无法对合并单元格执行
                    # 此操作」→ _xl_relax_merges 临时拆合并绕过。现合并标题已是 A1:S1，与选区恰好对齐，
                    # 理论上不再触发；兜底逻辑保留，遇同类情况仍能自愈。
                    # 隐藏列（B 门店编码、E 销售人员）与隐藏行都不进截图（Hidden 会带过 + 分组跳过隐藏行）。
                    # 行数=表头3行 + C列分组(S / A / B)命中行数，源表数据到第 90 行，三组加总覆盖第 4~90 行。
                    {'sheet': 'S组', 'source_sheet': '点评表B', 'header_range': 'A1:S3', 'filter_col': 'C', 'groups': ['S'], 'theme': 'S组'},
                    {'sheet': 'A组', 'source_sheet': '点评表B', 'header_range': 'A1:S3', 'filter_col': 'C', 'groups': ['A'], 'theme': 'A组'},
                    {'sheet': 'B组', 'source_sheet': '点评表B', 'header_range': 'A1:S3', 'filter_col': 'C', 'groups': ['B'], 'theme': 'B组'},
                    # 点评表C：用户要求从 A1:I20 扩到 A1:I31（多覆盖 11 行明细）
                    {'sheet': '点评表C', 'source_sheet': '点评表C', 'range': 'A1:I31', 'theme': '点评表C'},
                    # 活动A：新增。A1:P19 = 标题 + 表头 + 合计 + 6 家办事处 + 其它 + 渠道明细 9 行
                    # （用户要求截到 P 列即可：表内实际内容到 P「达成率」结束，Q 列是空白残留）
                    # ⚠️ 暂停：enabled False → 这张图不再生成（其余 8 张照常）
                    {'sheet': '活动A', 'source_sheet': '活动A', 'range': 'A1:P19',
                     'theme': '活动A', 'enabled': False},
                ],
            },
        },

        # ---------------- ② 活动B（从主模板独立出来） ----------------
        # 用户自己维护的独立工作簿：sheet = 点评表D / 数据源1示例月 / 数据源2示例月 / 口径B / 产品B型号 / 对应表
        # 结构要点（用真实报表逐列对照确认）：
        #   点评     R1 标题(A1:F1 合并) / R2 表头 / R3 合计 / R4~R14 十一家
        #            A办事处 B办事处整体任务 C口径B D完成率 E口径A F完成率
        #            G当月口径B预测 H预测完成率 | L(区间口径A，辅助列)
        #            ⚠️ 与旧主模板那张 产品B 表列序不同：旧表 C=口径A/E=口径B，新表刚好反过来
        #    数据表前部只保留实际用到的公式列，所以起始列比主模板靠左：
        #           数据源1示例月  A办事处 B是否产品B → C:AG  源 31 列（1001）
        #           数据源2示例月      A办事处 B是否产品B → C:EA  源 129 列（1002）
        #           口径B          A办事处 B是否产品B C求和用口径B → D:AE 源 28 列（数据源3）
        #    ⚠️ 数据表名带月份后缀（示例月），合并时按「前缀匹配」找表：配 '数据源1' 能命中
        #       '数据源1示例月'，下个月改叫别的月份 也不用动配置。
        {
            'key': 'rgb100',
            'name': '活动B（办事处销量完成率）',
            'short_name': '产品B表',
            'text_gen': 'generate_texts_rgb100',
            'required_sheets': ['点评表D'],
            # 数据源 key 与主模板保持一致 → 同一批上传文件同时喂给两个模板，不用传两遍
            'data_mappings': {
                '数据源1': {'sheet': '数据源1', 'start_col': 'C', 'end_col': 'AG', 'start_row': 2, 'note': ''},
                '数据源2': {'sheet': '数据源2', 'start_col': 'C', 'end_col': 'EA', 'start_row': 2, 'note': ''},
                '数据源3': {'sheet': '口径B', 'start_col': 'D', 'end_col': 'AE', 'start_row': 1, 'note': ''},
            },
            # 不排序：本表合计行 E3=SUM(E4:E12)、L3=SUM(L4:L15) 是按行位置写死的，
            # 一旦把 11 行整体排序，「零售渠道A/事业部A」会被换进 4~12 区间，
            # 合计当场变数。要排序必须先改模板的合计公式。
            'sort_rules': [],
            'download_name_tpl': '{year}年{month}月{day}日活动B办事处销量完成率.xlsx',
            'screenshot_tables': {
                'out_dir': DESKTOP_DIR,
                'file_tpl': '{year}年{month}月{day}日产品B截图文档.xlsx',
                'keep_doc': False,
                'image_dir_tpl': SHOT_DIR_TPL,
                'image_tpl': '{theme}.png',
                'tables': [
                    # A1:F14 = 标题 + 表头 + 合计 + 11 行（用户确认截到 F 列即可：
                    # G/H 是「当月口径B预测/预测完成率」，L 是辅助取数，都不进图）
                    {'sheet': '点评表D', 'source_sheet': '点评表D', 'range': 'A1:F14', 'theme': '活动B'},
                ],
            },
        },
    ],
}
