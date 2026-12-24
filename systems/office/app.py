# -*- coding: utf-8 -*-
"""
示例数据点检 —— 独立后端入口（端口 5001）。

启动方式：python app.py 或双击 start.bat
"""
import importlib.util
import os
import sys

SYSTEM_DIR = os.path.dirname(os.path.abspath(__file__))
ROOT_DIR = os.path.abspath(os.path.join(SYSTEM_DIR, '..', '..'))

# 系统目录优先、项目根目录其次（根目录仅用于导入公共库 common/）。
# 不依赖运行目录/全局搜索顺序，确保每个系统只加载本系统的 config.py，杜绝跨系统同名模块冲突。
sys.path.insert(0, ROOT_DIR)
sys.path.insert(0, SYSTEM_DIR)

# 直接按文件路径加载本系统的 config.py（不依赖 sys.path）
_config_spec = importlib.util.spec_from_file_location(
    f'{os.path.basename(SYSTEM_DIR)}_config',
    os.path.join(SYSTEM_DIR, 'config.py'))
_config_mod = importlib.util.module_from_spec(_config_spec)
_config_spec.loader.exec_module(_config_mod)
CONFIG = _config_mod.CONFIG

from common.app_base import create_app

app = create_app(CONFIG)

if __name__ == '__main__':
    print(f"启动 {CONFIG['system_name']} 后端...")
    print(f"访问 http://127.0.0.1:{CONFIG['port']}")
    # 默认关闭 debug / reloader：reloader 会多起一个子进程，停止服务时容易残留进程、
    # 持续占用项目文件夹。需要调试时先设环境变量 FLASK_DEBUG=1 再启动。
    _debug = os.environ.get('FLASK_DEBUG') == '1'
    app.run(debug=_debug, use_reloader=_debug, port=CONFIG['port'])
