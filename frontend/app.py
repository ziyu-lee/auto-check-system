"""
统一前端入口（端口 5000）。

提供浏览器单入口页面，并从 systems.json 返回系统注册表，
前端据此切换请求到各独立后端。
"""
import json
import os

from flask import Flask, jsonify, render_template

app = Flask(__name__)

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SYSTEMS_FILE = os.path.join(BASE_DIR, 'systems.json')


@app.route('/')
def index():
    return render_template('index.html')


@app.route('/api/systems')
def systems():
    try:
        with open(SYSTEMS_FILE, encoding='utf-8') as f:
            data = json.load(f)
        return jsonify(data)
    except Exception as e:
        return jsonify({'error': str(e)}), 500


if __name__ == '__main__':
    print("启动统一前端入口...")
    print("访问 http://127.0.0.1:5000")
    # 与各后端一致：默认关闭 debug / reloader，避免多出的子进程残留并占用项目文件夹。
    # 需要调试时先设环境变量 FLASK_DEBUG=1 再启动。
    _debug = os.environ.get('FLASK_DEBUG') == '1'
    app.run(debug=_debug, use_reloader=_debug, port=5000)
