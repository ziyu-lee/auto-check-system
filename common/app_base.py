"""
公共后端应用工厂。

每个点检系统通过 config 生成一个功能完整、可独立部署的 Flask 后端。
所有业务路由（上传模板/上传数据/合并/重算/生成文字/下载/状态）
均从 config 读取，新增系统只需提供配置 + 文字生成器，无需重写后端逻辑。

支持「一个入口挂多个模板位」（config['templates']）：
  一批上传数据（Tab2 只传一次）会分别粘进每个已上传模板的对应分表，
  各自重算 / 出文字 / 出截图 / 各自下载；状态也按模板位分别上报。
  没配 config['templates'] 的老系统自动按「单模板」跑，行为与改造前一致。
"""
import json
import os
import shutil
import sys
import time
from datetime import datetime

from flask import Flask, jsonify, request, send_file
from flask_cors import CORS

from common import excel_processor as ep
from common.xl_lock import CrossProcessLock


# ---------- Windows 控制台输出容错（GBK / cp936 编码） ----------
# 本机控制台默认 GBK，print 含 • / — / 智能引号 等非 GBK 字符时会抛
# UnicodeEncodeError，进而让整个请求（如 /api/download）崩成 500。
# 这里把 stdout / stderr 包一层：编码失败时以 '?' 替换，绝不中断程序。
# 这样截图/保存失败本就非致命，会正常降级为「下载成功 + 提示」而非 500。
class _SafeStream:
    def __init__(self, raw):
        self._raw = raw

    def write(self, s):
        try:
            self._raw.write(s)
        except UnicodeEncodeError:
            if isinstance(s, str):
                s = s.encode('gbk', 'replace').decode('gbk')
                try:
                    self._raw.write(s)
                except Exception:
                    pass
            else:
                raise
        return len(s) if isinstance(s, str) else 1

    def flush(self):
        try:
            self._raw.flush()
        except Exception:
            pass

    def __getattr__(self, name):
        return getattr(self._raw, name)


if not isinstance(sys.stdout, _SafeStream):
    sys.stdout = _SafeStream(sys.stdout)
if not isinstance(sys.stderr, _SafeStream):
    sys.stderr = _SafeStream(sys.stderr)

# 全局 Excel 操作锁：xlwings 依赖本机 Excel（单实例独占），并发重算会互相冲突。
# 各系统后端是独立进程（office 5001 / 其它系统各自一个端口），必须跨进程互斥才有效。
_RECALC_LOCK = CrossProcessLock('xl_excel')

ALLOWED_EXTENSIONS = {'xlsx'}

# text_generator 模块缓存：按「文件路径 + 文件修改时间」缓存已加载的模块，
# 避免每次生成点检文字都重新 importlib.exec 整个文件（含大量模板字符串拼接）。
# 文件被改动后 mtime 变化，自动失效重新加载。
_TEXT_GEN_CACHE = {}


def _allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS


def _load_text_generator(text_gen_path, system_id):
    mtime = os.path.getmtime(text_gen_path)
    cached = _TEXT_GEN_CACHE.get(text_gen_path)
    if cached and cached[0] == mtime:
        return cached[1]
    import importlib.util
    spec = importlib.util.spec_from_file_location(f'{system_id}_text_generator', text_gen_path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    _TEXT_GEN_CACHE[text_gen_path] = (mtime, mod)
    return mod


def _normalize_templates(config, system_name):
    """把配置里的模板位整理成一个列表（统一字段与默认值）。

    新写法：config['templates'] = [{key, name, required_sheets, data_mappings, ...}, ...]
    旧写法（单模板）：这些字段直接写在 config 顶层 → 整理成一个 key='main' 的模板位，
        文件路径也沿用 template_master.xlsx / working.xlsx / result.xlsx，
        改造前就在用的模板不用重传。
    """
    raw = config.get('templates')
    if not raw:
        raw = [{
            'key': 'main',
            'name': system_name,
            'required_sheets': config.get('required_sheets') or [],
            'data_mappings': config.get('data_mappings') or {},
            'sort_rules': config.get('sort_rules') or [],
            'screenshot_tables': config.get('screenshot_tables'),
            'download_name_tpl': config.get('download_name_tpl') or 'result.xlsx',
            'save_name_tpl': config.get('save_name_tpl'),
            'save_folder_tpl': config.get('save_folder_tpl'),
            'save_root': config.get('save_root') or '',
            'text_gen': 'generate_texts',
        }]

    out = []
    seen = set()
    for i, item in enumerate(raw):
        d = dict(item)
        key = str(d.get('key') or ('main' if i == 0 else f'tpl{i}'))
        if key in seen:
            raise ValueError(f'模板位 key 重复：{key}')
        seen.add(key)
        d['key'] = key
        d['name'] = d.get('name') or key
        d['required_sheets'] = d.get('required_sheets') or []
        d['data_mappings'] = d.get('data_mappings') or {}
        d['sort_rules'] = d.get('sort_rules') or []
        d['screenshot_tables'] = d.get('screenshot_tables') or None
        # 文件 / 存档名：模板位没配就沿用顶层配置
        d['download_name_tpl'] = (d.get('download_name_tpl')
                                  or config.get('download_name_tpl') or 'result.xlsx')
        d['save_name_tpl'] = d.get('save_name_tpl') or config.get('save_name_tpl')
        d['save_folder_tpl'] = d.get('save_folder_tpl') or config.get('save_folder_tpl')
        d['save_root'] = d.get('save_root') or config.get('save_root') or ''
        d['text_gen'] = d.get('text_gen') or 'generate_texts'
        out.append(d)
    return out


def create_app(config):
    """根据系统配置生成独立 Flask 后端。config 字段见 systems/office/config.py 示例。"""
    system_id = config['system_id']
    system_name = config.get('system_name', system_id)
    upload_dir = config['upload_dir']
    TEMPLATES = _normalize_templates(config, system_name)

    # 暂停的点检板块（）：文字段按这个列表跳过；排序 / 截图各自看
    # 对应模板位配置里的 'enabled': False。三处是独立开关，恢复时记得一起打开。
    paused_text_sections = set(config.get('paused_text_sections') or [])

    def _active_sort_rules(tpl):
        """过滤掉 sort_rules 里 enabled False 的条目（暂停的板块不参与排序）。"""
        return [r for r in (tpl.get('sort_rules') or [])
                if r.get('enabled') is not False]

    def _active_screenshot_spec(tpl):
        """返回剔除了 enabled False 条目的截图配置副本（暂停的板块不出图）。"""
        st = tpl.get('screenshot_tables')
        if not st:
            return None
        spec = dict(st)
        spec['tables'] = [t for t in (st.get('tables') or [])
                          if t.get('enabled') is not False]
        return spec

    def _strip_paused_texts(texts):
        """去掉暂停板块的文字段（缓存里可能还留着停用前生成的旧段落）。"""
        if not texts:
            return texts
        return {k: v for k, v in texts.items() if k not in paused_text_sections}

    os.makedirs(upload_dir, exist_ok=True)

    def _slot_paths(tpl):
        """模板位对应的三个文件（模板 / 工作副本 / 结果）。

        key='main' 沿用历史文件名（template_master / working / result），
        其它模板位加后缀，互不覆盖。
        """
        key = tpl['key']
        if key == 'main':
            return {
                'template': os.path.join(upload_dir, 'template_master.xlsx'),
                'working': os.path.join(upload_dir, 'working.xlsx'),
                'result': os.path.join(upload_dir, 'result.xlsx'),
            }
        return {
            'template': os.path.join(upload_dir, f'template_{key}.xlsx'),
            'working': os.path.join(upload_dir, f'working_{key}.xlsx'),
            'result': os.path.join(upload_dir, f'result_{key}.xlsx'),
        }

    # 点检文字的本地缓存文件（每个系统各自一份，天然互相隔离）。
    # session_data['texts'] 只活在当前后端进程的内存里：服务一重启、或在本系统
    # 重新上传模板/点重置，文字就没了；切到别的系统再切回来也常常取不到。
    # 落盘后 status 可以据此恢复，跨系统、跨重启都不丢。
    TEXTS_CACHE_PATH = os.path.join(upload_dir, 'texts_cache.json')

    def _save_texts_cache(texts):
        try:
            with open(TEXTS_CACHE_PATH, 'w', encoding='utf-8') as f:
                json.dump({'system_id': system_id,
                           'generated_at': datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
                           'texts': texts}, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f'[{system_id}] 点检文字缓存写入失败（不影响本次结果）: {e}')

    def _load_texts_cache():
        """读本机缓存的上一轮点检文字，异常一律当作没有缓存。"""
        if not os.path.exists(TEXTS_CACHE_PATH):
            return None, None
        try:
            with open(TEXTS_CACHE_PATH, encoding='utf-8') as f:
                data = json.load(f)
            return data.get('texts'), data.get('generated_at')
        except Exception as e:
            print(f'[{system_id}] 点检文字缓存读取失败: {e}')
            return None, None

    def _clear_texts_cache():
        session_data['texts'] = None
        try:
            if os.path.exists(TEXTS_CACHE_PATH):
                os.remove(TEXTS_CACHE_PATH)
        except Exception as e:
            print(f'[{system_id}] 删除点检文字缓存失败: {e}')

    # 本系统会话状态（last_warning：最近一次下载时自动保存/截图的失败提示，供前端弹出）
    # slots：按模板位分别记「上传的文件名 / 本次是否已出过截图」
    session_data = {'data_files': {}, 'texts': None, 'last_warning': None, 'slots': {}}
    for _tpl in TEMPLATES:
        session_data['slots'][_tpl['key']] = {'template_name': None, 'shots_at': None}

    # 启动清理：删除本系统历史数据文件
    if os.path.exists(upload_dir):
        for filename in os.listdir(upload_dir):
            if filename.startswith('data_') and filename.endswith('.xlsx'):
                try:
                    os.remove(os.path.join(upload_dir, filename))
                    print(f"[{system_id}] 已删除历史数据文件: {filename}")
                except Exception as e:
                    print(f"[{system_id}] 删除 {filename} 失败: {e}")
    session_data['data_files'] = {}

    # ---------- 模板位辅助 ----------
    def _slot(key):
        for tpl in TEMPLATES:
            if tpl['key'] == key:
                return tpl
        return None

    def _slot_uploaded(tpl):
        return os.path.exists(_slot_paths(tpl)['working'])

    def _active_slots():
        """已上传模板的模板位 —— 只有这些参与合并 / 文字 / 截图。"""
        return [t for t in TEMPLATES if _slot_uploaded(t)]

    def _download_list():
        """可下载的模板位（结果文件已存在的），前端据此渲染下载按钮。"""
        out = []
        for tpl in TEMPLATES:
            if os.path.exists(_slot_paths(tpl)['result']):
                out.append({'key': tpl['key'],
                            'name': tpl['name'],
                            'short_name': tpl.get('short_name') or tpl['name'],
                            'url': f'/api/download?slot={tpl["key"]}'})
        return out

    def _all_data_sources():
        """所有模板位用到的数据源（同名只出现一次），供前端渲染上传位。"""
        seen = {}
        for tpl in TEMPLATES:
            for key, mapping in (tpl.get('data_mappings') or {}).items():
                if mapping.get('enabled') is False:
                    continue
                if key not in seen:
                    seen[key] = mapping
        return [{'key': k, 'name': k, 'note': m.get('note', '')} for k, m in seen.items()]

    app = Flask(system_id)
    app.config['MAX_CONTENT_LENGTH'] = 100 * 1024 * 1024
    # 保持 JSON 键顺序（点检文字段落的显示顺序依赖后端 dict 顺序，不能被 jsonify 按字母排序打乱）
    app.config['JSON_SORT_KEYS'] = False
    try:
        app.json.sort_keys = False
    except Exception:
        pass
    # 允许跨端口访问（前端单入口页面 → 各系统独立后端）
    CORS(app)

    # ---------- 根路径 ----------
    @app.route('/')
    def index():
        return jsonify({
            'service': system_name,
            'message': '独立后端服务，请通过统一前端页面使用。',
            'endpoints': [
                '/api/config', '/api/status', '/api/upload_template',
                '/api/upload_data/<sheet_key>', '/api/merge', '/api/texts',
                '/api/screenshots', '/api/process', '/api/download', '/api/reset'
            ]
        })

    # ---------- 系统配置（供前端动态渲染） ----------
    @app.route('/api/config')
    def api_config():
        return jsonify({
            'system_id': system_id,
            'system_name': system_name,
            'data_sources': _all_data_sources(),
            # 模板位列表：前端按这个渲染 N 个模板上传位
            'templates': [
                {'key': tpl['key'], 'name': tpl['name'],
                 'short_name': tpl.get('short_name') or tpl['name'],
                 'required_sheets': tpl['required_sheets']}
                for tpl in TEMPLATES
            ],
            # 兼容旧前端：单模板时就是第一位的必检清单
            'required_sheets': TEMPLATES[0]['required_sheets'],
        })

    # ---------- 上传模板 ----------
    @app.route('/api/upload_template', methods=['POST'])
    def upload_template():
        try:
            slot_key = request.form.get('slot') or TEMPLATES[0]['key']
            tpl = _slot(slot_key)
            if tpl is None:
                return jsonify({'error': f'未知的模板位: {slot_key}'}), 400
            paths = _slot_paths(tpl)
            if 'file' not in request.files:
                return jsonify({'error': '未找到文件'}), 400
            file = request.files['file']
            if file.filename == '':
                return jsonify({'error': '文件名为空'}), 400
            if not _allowed_file(file.filename):
                return jsonify({'error': '仅支持 .xlsx 格式文件'}), 400

            file.save(paths['template'])
            valid, msg = ep.validate_workbook(paths['template'], tpl['required_sheets'])
            if not valid:
                os.remove(paths['template'])
                return jsonify({'error': f"{tpl['name']} 模板无效: {msg}"}), 400

            shutil.copy2(paths['template'], paths['working'])
            session_data['slots'][slot_key]['template_name'] = file.filename
            session_data['slots'][slot_key]['shots_at'] = None

            if os.path.exists(paths['result']):
                os.remove(paths['result'])
            _clear_texts_cache()

            return jsonify({'message': f"{tpl['name']} 模板上传成功",
                            'filename': file.filename, 'slot': slot_key})
        except Exception as e:
            return jsonify({'error': str(e)}), 500

    # ---------- 上传数据文件 ----------
    @app.route('/api/upload_data/<sheet_key>', methods=['POST'])
    def upload_data(sheet_key):
        try:
            # key 必须至少被一个模板位用到（不同模板位共用同一批上传文件）
            mapping = None
            for tpl in TEMPLATES:
                m = (tpl.get('data_mappings') or {}).get(sheet_key)
                if m is not None:
                    mapping = m
                    break
            if mapping is None:
                return jsonify({'error': '无效的数据文件标识'}), 400
            if mapping.get('enabled') is False:
                return jsonify({'error': f'{sheet_key} 数据源已停用，无需上传'}), 400
            if 'file' not in request.files:
                return jsonify({'error': '未找到文件'}), 400
            file = request.files['file']
            if file.filename == '':
                return jsonify({'error': '文件名为空'}), 400
            if not _allowed_file(file.filename):
                return jsonify({'error': '仅支持 .xlsx 格式文件'}), 400

            data_file_path = os.path.join(upload_dir, f'data_{sheet_key}.xlsx')
            file.save(data_file_path)
            session_data['data_files'][sheet_key] = {
                'path': data_file_path,
                'name': file.filename
            }
            return jsonify({'message': f'{sheet_key} 数据文件上传成功', 'filename': file.filename})
        except Exception as e:
            return jsonify({'error': str(e)}), 500

    # ---------- 数据合并：按当前模板位的 data_mappings 逐项替换 ----------
    def _uploaded_data(key):
        info = session_data.get('data_files', {}).get(key)
        return bool(info) and os.path.exists(info['path'])

    def merge_all_data_files(tpl, target_path):
        data_mappings = tpl.get('data_mappings') or {}
        # 「附加源」：mapping 里配了 merge_into 的条目，自己不占一个写入任务，
        # 而是把行数据追加到 merge_into 指向的那个主源后面，一起粘贴。
        # 用途：SAP 1002 与客户 1003 两份导出同结构、模板只有一张数据源2表。
        # enabled=False 的数据源（已停用）整条跳过 —— 不进上传校验、也不参与合并。
        aux_keys = {k for k, m in data_mappings.items()
                    if m.get('merge_into') and m.get('enabled') is not False}
        aux_of = {}
        for k in aux_keys:
            aux_of.setdefault(data_mappings[k]['merge_into'], []).append(k)

        tasks, keys, temp_files = [], [], []
        for key, mapping in data_mappings.items():
            if key in aux_keys or mapping.get('enabled') is False:
                continue
            if not _uploaded_data(key):
                # 附加源传了、主源没传：只提示，不阻断（缺的那份照样算未上传）
                if any(_uploaded_data(a) for a in aux_of.get(key, [])):
                    print(f"[{system_id}] 警告：{key} 未上传，其附加源"
                          f"（{', '.join(aux_of[key])}）无法合并，本次忽略")
                continue
            data_path = session_data['data_files'][key]['path']
            partners = [a for a in aux_of.get(key, []) if _uploaded_data(a)]
            if partners:
                merged_path = os.path.join(upload_dir, f'_merged_{tpl["key"]}_{key}.xlsx')
                src_files = [data_path] + [session_data['data_files'][a]['path']
                                          for a in partners]
                # 每个源都可按列过滤：mapping 配了 only_blank_col 时，
                # 只保留该列为空的行（1003 配的是 'N' 分公司 —— 分公司有值的行
                # 本来就包含在 1002 那份里，合并时留着会重复计数）
                drop_cols = [mapping.get('only_blank_col')] + [
                    data_mappings[a].get('only_blank_col') for a in partners]
                total = ep.concat_data_files(src_files, merged_path,
                                             drop_if_filled=drop_cols,
                                             log=print)
                print(f"[{system_id}] {tpl['name']} {key} 已与附加源 "
                      f"{'、'.join(partners)} 合并（合计 {total} 行）")
                temp_files.append(merged_path)
                data_path = merged_path
            tasks.append((data_path, mapping['sheet'],
                          mapping['start_col'], mapping['end_col'],
                          mapping.get('start_row', 1)))
            keys.append(key)
        # 所有数据源一次性替换完再保存：目标工作簿只加载/保存一次，
        # 原来每个数据源都要把整个工作簿读写一遍（5 个源 = 5 次全量读写）
        try:
            if tasks:
                for key, n in zip(keys, ep.replace_columns_batch(target_path, tasks)):
                    print(f"[{system_id}] {tpl['name']} 已替换 {key}：{n} 行")
        finally:
            # 合并出来的临时文件用完即删，避免下次误用旧数据
            for p in temp_files:
                try:
                    os.remove(p)
                except Exception:
                    pass
        # 可选：从上游结果表按名称匹配拉数据（由 config 的 linked_result 配置驱动，
        # 用于「下游通报」类系统；当前无系统配置该项）
        lr = tpl.get('linked_result') or config.get('linked_result')
        if lr:
            ep.merge_linked_result(target_path, lr, system_id)

    # ---------- 生成点检文字：动态加载本系统 text_generator ----------
    def generate_result_texts(tpl):
        """读取该模板位的结果文件并生成文字；结果不存在时返回 None。"""
        result_path = _slot_paths(tpl)['result']
        if not os.path.exists(result_path):
            return None
        text_gen_path = os.path.join(os.path.dirname(upload_dir), 'text_generator.py')
        text_gen_mod = _load_text_generator(text_gen_path, system_id)
        fn = getattr(text_gen_mod, tpl['text_gen'], None)
        if fn is None:
            raise Exception(f"text_generator.py 里没有 {tpl['text_gen']}() 函数")
        return fn(result_path)

    # ---------- 分步动作：合并 / 文字 / 截图（一键点检 = 全跑） ----------
    # 原来只有一个 /api/process 一次做完「合并→重算→文字」，截图藏在 /api/download 里。
    # 现在拆成 3 个可单独触发的步骤 + 1 个下载，前端各给一个按钮；
    # 一键点检串起来调**同一批函数**，保证「分步」与「一键」不会出现两套逻辑。
    # 多模板位时每个步骤都是「对每个已上传模板各跑一遍」，汇总结果一起返回。
    def _remove_result(tpl, tries=8, delay=0.35):
        """删掉旧结果文件。下载响应还没结束时文件是被占用的，重试几次再放弃 ——
        分步执行后「点完下载马上又点合并」很常见，直接 os.remove 会 WinError 32。"""
        result_path = _slot_paths(tpl)['result']
        for _ in range(tries):
            try:
                if os.path.exists(result_path):
                    os.remove(result_path)
                return True
            except OSError:
                time.sleep(delay)
        return False

    def _move_result(tpl, src, tries=8, delay=0.35):
        """把重算后的临时文件挪到 result，同样带重试。"""
        result_path = _slot_paths(tpl)['result']
        for _ in range(tries):
            try:
                shutil.move(src, result_path)
                return True
            except OSError:
                time.sleep(delay)
        return False

    def _ensure_result(tpl):
        """备好某个模板位的「结果文件」，让文字/截图/下载可以脱离「① 合并」单独跑。

        规则：
        - 已有 result 且不比 working 旧 → 直接用（合并过的那份才是真数据）；
        - 没有 result，或比 working 旧（刚上传的新模板）→ 把工作模板复制成
          result 再继续。这样「只上传模板、不合并」也能出文字和截图。
        返回 (ok, error_msg)。
        """
        paths = _slot_paths(tpl)
        working_path, result_path = paths['working'], paths['result']
        if not os.path.exists(working_path):
            return False, f"请先上传「{tpl['name']}」模板"
        need_copy = True
        if os.path.exists(result_path):
            try:
                need_copy = os.path.getmtime(working_path) > os.path.getmtime(result_path) + 1
            except Exception:
                need_copy = False
        if not need_copy:
            return True, None
        for _ in range(8):
            try:
                shutil.copy2(working_path, result_path)
                break
            except OSError:
                time.sleep(0.35)
        else:
            return False, '结果文件被占用，无法准备（请关闭正在打开的结果文件后重试）'
        # 从模板复制来的这份还没出过截图/文字，标记清掉避免误判「已是最新」
        session_data['slots'][tpl['key']]['shots_at'] = None
        _clear_texts_cache()
        print(f"[{system_id}] {tpl['name']} 结果文件不存在或模板已更新：已用当前模板准备结果文件")
        return True, None

    def _merge_one(tpl):
        """单个模板位的合并：写数据 → Excel 重算（含排序）→ result。"""
        paths = _slot_paths(tpl)
        working_path = paths['working']
        if not os.path.exists(working_path):
            return False, {'error': f"请先上传「{tpl['name']}」模板"}
        valid, msg = ep.validate_workbook(working_path, tpl['required_sheets'])
        if not valid:
            return False, {'error': f"{tpl['name']} 工作模板文件无效: {msg}"}

        # 未上传的数据源仅提示，不阻止生成（仅上传模板也可出文字）
        # 已停用（enabled=False）的源不算「未上传」
        not_uploaded = [k for k, m in (tpl.get('data_mappings') or {}).items()
                        if m.get('enabled') is not False
                        and not _uploaded_data(k)]

        if not _remove_result(tpl):
            return False, {'error': f"{tpl['name']} 结果文件正被其它程序占用"
                                    f"（可能上一次下载还没结束），请稍后重试"}
        try:
            shutil.copy2(working_path, paths['result'])
        except OSError as e:
            return False, {'error': f"{tpl['name']} 写入结果文件失败（文件被占用？）：{e}"}
        time.sleep(0.2)

        # 注：WORKING 已在上方校验过，RESULT 是字节级副本，无需再校验一次
        # （校验要 read_only 重开整个工作簿，大模板上是纯开销）。
        # 真正需要再校验的是 Excel 重算之后（recalc 有可能把文件写坏）。
        merge_all_data_files(tpl, paths['result'])

        temp_result = paths['result'] + ".temp"
        shutil.copy2(paths['result'], temp_result)
        with _RECALC_LOCK:
            try:
                ep.recalc_with_excel(temp_result, sort_rules=_active_sort_rules(tpl))
            except Exception as e:
                if os.path.exists(temp_result):
                    os.remove(temp_result)
                return False, {'error': f"{tpl['name']} Excel重算失败: {str(e)}"}

        temp_xlsx = temp_result + ".xlsx"
        if os.path.exists(temp_xlsx):
            os.remove(temp_xlsx)
        os.rename(temp_result, temp_xlsx)

        valid, msg = ep.validate_workbook(temp_xlsx, tpl['required_sheets'])
        if not valid:
            if os.path.exists(temp_xlsx):
                os.remove(temp_xlsx)
            return False, {'error': f"{tpl['name']} 重算后文件损坏: {msg}"}

        if not _remove_result(tpl):
            return False, {'error': f"{tpl['name']} 结果文件被占用，无法写入"
                                    f"（请关闭正在打开的结果文件后重试）"}
        if not _move_result(tpl, temp_xlsx):
            if os.path.exists(temp_xlsx):
                os.remove(temp_xlsx)
            return False, {'error': f"{tpl['name']} 保存结果文件失败：文件被占用，请稍后重试"}

        # 结果换了：之前生成的截图与文字都作废
        # （截图靠 shots_at 标记，文字缓存必须清掉，否则刷新页面又会显示上一版文字）
        session_data['slots'][tpl['key']]['shots_at'] = None
        _clear_texts_cache()

        tip = ('（未上传数据源: ' + ', '.join(not_uploaded) + '）') if not_uploaded else ''
        return True, {'message': '合并完成' + tip, 'not_uploaded': not_uploaded}

    def _step_merge():
        """1) 逐个模板位合并数据源 + Excel 重算（含排序）→ 各自的 result。"""
        active = _active_slots()
        if not active:
            return False, {'error': '请先上传模板'}
        msgs, errors, not_uploaded = [], [], []
        for tpl in active:
            try:
                ok, payload = _merge_one(tpl)
            except Exception as e:
                ok, payload = False, {'error': str(e)}
            if ok:
                msgs.append(f"{tpl['name']}：{payload.get('message', '合并完成')}")
                for k in payload.get('not_uploaded') or []:
                    if k not in not_uploaded:
                        not_uploaded.append(k)
            else:
                errors.append(f"{tpl['name']}：{payload.get('error')}")
        if errors:
            return False, {'error': '；'.join(errors),
                           'message': '；'.join(msgs),
                           'not_uploaded': not_uploaded}
        return True, {'message': '；'.join(msgs), 'not_uploaded': not_uploaded}

    def _step_texts():
        """2) 逐个模板位生成点检文字并合并缓存。不要求先合并（自动用模板内容）。"""
        active = _active_slots()
        if not active:
            return False, {'error': '请先上传模板'}
        merged, errors = {}, []
        for tpl in active:
            ok, err = _ensure_result(tpl)
            if not ok:
                errors.append(f"{tpl['name']}：{err}")
                continue
            try:
                texts = generate_result_texts(tpl)
            except Exception as e:
                errors.append(f"{tpl['name']}：{e}")
                continue
            if not texts:
                continue
            for key, val in texts.items():
                merged[key] = val
        merged = _strip_paused_texts(merged)      # 去掉暂停板块（如活动A）的段落
        if not merged:
            return False, {'error': '；'.join(errors) if errors else
                                    '没有可生成的文字段（相关板块已全部暂停）'}
        session_data['texts'] = merged
        _save_texts_cache(merged)
        payload = {'message': '点检文字已生成', 'texts': merged}
        if errors:
            payload['warning'] = '；'.join(errors)
        return True, payload

    def _screenshots_fresh(tpl):
        """该模板位本次结果是否已经生成过截图（结果文件之后没被重新合并过）"""
        at = session_data['slots'][tpl['key']].get('shots_at')
        result_path = _slot_paths(tpl)['result']
        if not at or not os.path.exists(result_path):
            return False
        try:
            return float(at) >= os.path.getmtime(result_path) - 1
        except Exception:
            return False

    def _generate_screenshots(out_dir=None, only_tpl=None):
        """3) 逐个模板位生成 PNG 截图（不再产出「结果截图文档.xlsx」）。
        不要求先合并：没有结果文件时自动用模板当前内容。
        only_tpl：只出这一份模板的图（下载单个文件时用，避免顺带把另一份也渲染一遍）。"""
        active = [only_tpl] if only_tpl is not None else _active_slots()
        jobs = [(tpl, _active_screenshot_spec(tpl)) for tpl in active]
        jobs = [(tpl, spec) for tpl, spec in jobs if spec and spec.get('tables')]
        if not jobs:
            return False, {'error': '没有可截图的模板（未上传，或相关板块都已暂停）'}
        dirs, total, errors = [], 0, []
        for tpl, spec in jobs:
            ok, err = _ensure_result(tpl)
            if not ok:
                errors.append(f"{tpl['name']}：{err}")
                continue
            target = out_dir or spec.get('out_dir') or tpl.get('save_root')
            try:
                res = ep.export_screenshot_tables(_slot_paths(tpl)['result'], spec, target)
            except Exception as e:
                errors.append(f"{tpl['name']}：生成截图失败：{e}")
                continue
            session_data['slots'][tpl['key']]['shots_at'] = time.time()
            n = res.get('png_count') or 0
            total += n
            if res.get('image_dir'):
                dirs.append(res['image_dir'])
            print(f"[{system_id}] {tpl['name']} 截图已生成 {n} 张 → {res.get('image_dir')}"
                  + (f"（截图文档: {res.get('doc_path')}）" if res.get('doc_path')
                     else "（不生成截图文档）"))
        if not dirs and errors:
            return False, {'error': '；'.join(errors)}
        payload = {'message': f'截图已生成（{total} 张）',
                   'image_dir': dirs[0] if dirs else None,
                   'png_count': total,
                   'out_path': None}
        if errors:
            payload['warning'] = '；'.join(errors)
        return True, payload

    def _run_step(fn, label):
        """统一包一层异常处理，省得每个路由重复写 try/except"""
        try:
            ok, payload = fn()
        except Exception as e:
            import traceback
            traceback.print_exc()
            return False, {'error': f'{label}失败: {e}'}, 500
        return ok, payload, (200 if ok else 500)

    @app.route('/api/merge', methods=['POST'])
    def api_merge():
        """只合并数据（含重算与排序），不生文字、不出截图。"""
        ok, payload, code = _run_step(_step_merge, '合并数据')
        return jsonify(payload), code

    @app.route('/api/texts', methods=['POST'])
    def api_texts():
        """只生成点检文字（读各模板位的 result）。"""
        ok, payload, code = _run_step(_step_texts, '生成文字')
        return jsonify(payload), code

    @app.route('/api/screenshots', methods=['POST'])
    def api_screenshots():
        """只生成截图（PNG；不产出截图文档）。"""
        ok, payload, code = _run_step(_generate_screenshots, '生成截图')
        return jsonify(payload), code

    # ---------- 一键点检：合并 + 文字 + 截图（文件下载由前端接着请求 /api/download） ----------
    @app.route('/api/process', methods=['POST'])
    def process():
        ok, payload, code = _run_step(_step_merge, '合并数据')
        if not ok:
            return jsonify(payload), code
        ok2, p2, _ = _run_step(_step_texts, '生成文字')
        texts = p2.get('texts') if ok2 else None
        # 截图失败不阻断整体（此前下载阶段的截图失败也只提示、不让下载失败）
        ok3, p3, _ = _run_step(_generate_screenshots, '生成截图')
        warnings = []
        if p2.get('warning'):
            warnings.append(p2['warning'])
        if p3.get('warning'):
            warnings.append(p3['warning'])
        if not ok3:
            warnings.append(p3.get('error') or '生成截图失败')
        warning = '；'.join([w for w in warnings if w]) or None
        if warning:
            session_data['last_warning'] = warning
            print(f"[{system_id}] {warning}")
        return jsonify({
            'message': payload.get('message', '处理成功'),
            'not_uploaded': payload.get('not_uploaded') or [],
            'texts': texts,
            'warning': warning,
            'downloads': _download_list(),
            'download_url': '/api/download'
        })

    # ---------- 下载（自动保存到本地） ----------
    @app.route('/api/download')
    def download():
        slot_key = request.args.get('slot') or TEMPLATES[0]['key']
        tpl = _slot(slot_key)
        if tpl is None:
            return jsonify({'error': f'未知的模板位: {slot_key}'}), 400
        result_path = _slot_paths(tpl)['result']
        # 没合并过也能下载：自动用模板当前内容准备一份结果文件
        ok, err = _ensure_result(tpl)
        if not ok:
            return jsonify({'error': err}), 400
        # ?force=1：即使本次已生成过截图也重新渲染一遍
        force_shots = request.args.get('force') == '1'

        now = datetime.now()
        download_name = tpl['download_name_tpl'].format(year=now.year, month=now.month, day=now.day)
        # 未配置 save_name_tpl 时沿用下载文件名（直接保存在 save_root）
        save_name = (tpl['save_name_tpl'].format(year=now.year, month=now.month, day=now.day)
                     if tpl['save_name_tpl'] else download_name)

        # 存档目录：未配置 save_folder_tpl → 不建子文件夹，结果直接保存到 save_root
        save_root = tpl['save_root']
        if tpl['save_folder_tpl']:
            folder = tpl['save_folder_tpl'].format(year=now.year, month=now.month, day=now.day)
            save_dir = os.path.join(save_root, folder)
        else:
            save_dir = save_root

        # 自动保存失败必须让用户看见：以前只 print 到后端日志，
        # 浏览器照常下载成功，用户以为已存档，实际本地根本没有文件
        warnings = []
        try:
            os.makedirs(save_dir, exist_ok=True)
            shutil.copy2(result_path, os.path.join(save_dir, save_name))
        except Exception as e:
            msg = f"{tpl['name']}已下载，但自动保存到本地失败：{e}（目标位置 {save_dir}）"
            print(f"[{system_id}] {msg}")
            warnings.append(msg)

        # 可选：下载前预处理钩子（由 config 的 pre_screenshot 提供函数，当前无系统配置）。
        # 钩子可返回字符串 / 字符串列表，表示需要让用户看见的警告（如附加导出失败）；
        # 统一并入 warnings，最终经 /api/status 的 last_warning 弹出——
        # 以前这里失败只 print 到后端日志，用户以为已经存好了。
        pre = config.get('pre_screenshot')
        if callable(pre):
            try:
                extra_warn = pre(result_path)
                if isinstance(extra_warn, str):
                    extra_warn = [extra_warn]
                if extra_warn:
                    warnings.extend(str(w) for w in extra_warn)
            except Exception as e:
                msg = f'下载前预处理失败：{e}'
                print(f"[{system_id}] {msg}")
                warnings.append(msg)

        # 可选：下载时顺带出截图。若本次已经单独点过「生成截图」就跳过（一次渲染约 1 分钟）。
        # 暂停的板块（enabled False）不会出图。多模板位时只出当前这个模板的图。
        shot_spec = _active_screenshot_spec(tpl)
        if shot_spec and shot_spec.get('tables') and (force_shots or not _screenshots_fresh(tpl)):
            ok_shot, shot = _generate_screenshots(shot_spec.get('out_dir') or save_dir,
                                                  only_tpl=tpl)
            if not ok_shot:
                msg = f"{tpl['name']}已下载，但生成截图失败：{shot.get('error')}"
                print(f"[{system_id}] {msg}")
                warnings.append(msg)

        session_data['last_warning'] = '；'.join(warnings) if warnings else None

        return send_file(result_path, as_attachment=True, download_name=download_name)

    # ---------- 状态 ----------
    @app.route('/api/status')
    def status():
        # 点检文字：内存优先，内存没有时读本系统的本地缓存自动回填，
        # 这样切换系统、刷新页面、甚至服务重启后文字都还在。
        texts = session_data.get('texts')
        generated_at = None
        if texts is None:
            texts, generated_at = _load_texts_cache()
            if texts:
                session_data['texts'] = texts
        # 暂停的板块即便缓存里还留着（停用前生成的），也不再返回给前端
        texts = _strip_paused_texts(texts)

        tpl_status = []
        for tpl in TEMPLATES:
            paths = _slot_paths(tpl)
            uploaded = os.path.exists(paths['working'])
            result_ready = os.path.exists(paths['result'])
            tpl_status.append({
                'key': tpl['key'],
                'name': tpl['name'],
                'short_name': tpl.get('short_name') or tpl['name'],
                'uploaded': uploaded,
                'template_name': session_data['slots'][tpl['key']].get('template_name'),
                'result_ready': result_ready,
                # 本次结果是否已经出过截图（结果重新合并后会回到 False）
                'screenshots_fresh': _screenshots_fresh(tpl),
            })
        downloads = _download_list()

        first = tpl_status[0]
        return jsonify({
            'system_id': system_id,
            'system_name': system_name,
            # 多模板位状态（前端按这个渲染上传位与下载按钮）
            'templates': tpl_status,
            'downloads': downloads,
            # 兼容旧前端的扁平字段：取第一个模板位
            'template_uploaded': first['uploaded'],
            'template_name': first['template_name'],
            'data_files_uploaded': {
                k: v['name'] for k, v in session_data.get('data_files', {}).items()
                if os.path.exists(v['path'])
            },
            'result_ready': any(t['result_ready'] for t in tpl_status),
            'screenshots_fresh': bool([t for t in tpl_status if t['result_ready']]) and all(
                t['screenshots_fresh'] for t in tpl_status if t['result_ready']),
            'texts': texts,
            'texts_generated_at': generated_at,
            'last_warning': session_data.get('last_warning')
        })

    @app.route('/api/reset', methods=['POST'])
    def reset():
        for info in session_data.get('data_files', {}).values():
            if os.path.exists(info['path']):
                os.remove(info['path'])
        session_data['data_files'] = {}
        for tpl in TEMPLATES:
            result_path = _slot_paths(tpl)['result']
            if os.path.exists(result_path):
                os.remove(result_path)
            session_data['slots'][tpl['key']]['shots_at'] = None
        _clear_texts_cache()
        session_data['last_warning'] = None
        return jsonify({'message': '已重置'})

    return app
