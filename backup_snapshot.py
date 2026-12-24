# -*- coding: utf-8 -*-
"""
创建项目修改前快照：把当前代码备份到 backup/<时间戳>/ 目录。
用法：双击「备份快照.bat」或执行 python backup_snapshot.py
回退时：把 backup/<时间戳>/ 里的对应文件复制回项目对应位置即可。
"""
import os
import shutil
from datetime import datetime

ROOT = os.path.dirname(os.path.abspath(__file__))
BACKUP_ROOT = os.path.join(ROOT, 'backup')

# 跳过不参与备份的目录
IGNORE_DIRS = {
    'uploads',          # 用户上传的模板/数据，属于业务数据不是代码
    '__pycache__',      # 字节码缓存
    'logs',             # 运行日志
    'backup',           # 备份自身，避免套娃
    'store_profile',    # 浏览器持久会话（体积大且含登录态）
    'node_modules',
    '.git',
    '.workbuddy',
    'legacy', 'results', 'saved_results',
}

# 跳过含明文账号密码的文件（不把凭据复制进快照，恢复后重新填写即可）
IGNORE_FILES = {'accounts.json'}

# 要备份的目录
DIRS = ['common', 'systems', 'frontend']
# 要备份的根目录文件
FILES = ['launcher.py', 'backup_snapshot.py', 'requirements.txt', 'README.md',
         '启动系统.bat', '停止服务.bat', '备份快照.bat', '.gitignore']


def main():
    ts = datetime.now().strftime('%Y%m%d_%H%M%S')
    dest = os.path.join(BACKUP_ROOT, ts)
    os.makedirs(dest, exist_ok=True)

    def ignore(directory, names):
        return [n for n in names
                if n in IGNORE_DIRS or n in IGNORE_FILES or n.endswith('.pyc')]

    for d in DIRS:
        src = os.path.join(ROOT, d)
        if os.path.isdir(src):
            shutil.copytree(src, os.path.join(dest, d), ignore=ignore)
            print(f'  已备份目录: {d}')

    for f in FILES:
        src = os.path.join(ROOT, f)
        if os.path.isfile(src):
            shutil.copy2(src, os.path.join(dest, f))
            print(f'  已备份文件: {f}')

    print(f'\n✅ 快照已保存到: {dest}')


if __name__ == '__main__':
    main()
