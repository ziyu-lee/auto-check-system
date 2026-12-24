# -*- coding: utf-8 -*-
"""
自动点检系统 - 一键启动/停止工具（单窗口）

用法：
    python launcher.py start    # 安装依赖 + 后台启动所有服务 + 打开浏览器（仅一个窗口）
    python launcher.py stop     # 停止所有服务
"""
import os
import re
import subprocess
import sys
import time
import webbrowser
import ctypes
from ctypes import wintypes

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SYSTEMS_DIR = os.path.join(BASE_DIR, 'systems')
FRONTEND_DIR = os.path.join(BASE_DIR, 'frontend')
FRONTEND_PORT = 5000
REQUIREMENTS = os.path.join(BASE_DIR, 'requirements.txt')
LOG_DIR = os.path.join(BASE_DIR, 'logs')

# Windows: 后台运行子进程且不显示窗口
CREATE_NO_WINDOW = 0x08000000

# ------------------------------------------------------------------ Job Object
# 把服务进程放进“关闭即终止”的 Job：launcher 窗口无论正常还是直接关闭，
# 服务进程都会随之终止，避免残留进程占用文件夹。
_JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000
_JOB = None


class _JOBOBJECT_BASIC_LIMIT_INFORMATION(ctypes.Structure):
    _fields_ = [
        ('PerProcessUserTimeLimit', ctypes.c_longlong),
        ('PerJobUserTimeLimit', ctypes.c_longlong),
        ('LimitFlags', ctypes.c_uint32),
        ('MinimumWorkingSetSize', ctypes.c_size_t),
        ('MaximumWorkingSetSize', ctypes.c_size_t),
        ('ActiveProcessLimit', ctypes.c_uint32),
        ('Affinity', ctypes.c_size_t),
        ('PriorityClass', ctypes.c_uint32),
        ('SchedulingClass', ctypes.c_uint32),
    ]


class _IO_COUNTERS(ctypes.Structure):
    _fields_ = [
        ('ReadOperationCount', ctypes.c_uint64),
        ('WriteOperationCount', ctypes.c_uint64),
        ('OtherOperationCount', ctypes.c_uint64),
        ('ReadTransferCount', ctypes.c_uint64),
        ('WriteTransferCount', ctypes.c_uint64),
        ('OtherTransferCount', ctypes.c_uint64),
    ]


class _JOBOBJECT_EXTENDED_LIMIT_INFORMATION(ctypes.Structure):
    _fields_ = [
        ('BasicLimitInformation', _JOBOBJECT_BASIC_LIMIT_INFORMATION),
        ('IoInfo', _IO_COUNTERS),
        ('ProcessMemoryLimit', ctypes.c_size_t),
        ('JobMemoryLimit', ctypes.c_size_t),
        ('PeakProcessMemoryUsed', ctypes.c_size_t),
        ('PeakJobMemoryUsed', ctypes.c_size_t),
    ]


def _ensure_kill_on_close_job():
    """创建“关闭即终止”的 Job 对象（模块级单例）"""
    global _JOB
    if _JOB is not None:
        return _JOB
    try:
        k32 = ctypes.WinDLL('kernel32', use_last_error=True)
        job = k32.CreateJobObjectW(None, None)
        if not job:
            return None
        info = _JOBOBJECT_EXTENDED_LIMIT_INFORMATION()
        info.BasicLimitInformation.LimitFlags = _JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        ok = k32.SetInformationJobObject(
            job, 9, ctypes.byref(info), ctypes.sizeof(info))
        if not ok:
            k32.CloseHandle(job)
            return None
        _JOB = job
    except Exception:
        _JOB = None
    return _JOB


def _assign_process_to_job(pid):
    """把指定 PID 的进程加入 Job（尽力而为，失败不阻塞）"""
    job = _ensure_kill_on_close_job()
    if job is None:
        return
    try:
        k32 = ctypes.WinDLL('kernel32', use_last_error=True)
        # PROCESS_SET_QUOTA | PROCESS_TERMINATE
        handle = k32.OpenProcess(0x0100 | 0x0001, False, pid)
        if handle:
            k32.AssignProcessToJobObject(job, handle)
            k32.CloseHandle(handle)
    except Exception:
        pass


# ---------------------------------------------------------------- 端口/系统探测
def get_system_ports():
    """扫描 systems/ 下所有系统，返回 {系统名: 端口}"""
    ports = {}
    if not os.path.isdir(SYSTEMS_DIR):
        return ports
    for name in os.listdir(SYSTEMS_DIR):
        app_py = os.path.join(SYSTEMS_DIR, name, 'app.py')
        config_py = os.path.join(SYSTEMS_DIR, name, 'config.py')
        if os.path.isfile(app_py):
            ports[name] = read_port(config_py)
    return ports


def read_port(config_py):
    """从 config.py 中读取 BACKEND_PORT / 'port'"""
    if not os.path.isfile(config_py):
        return None
    try:
        with open(config_py, encoding='utf-8') as f:
            content = f.read()
    except Exception:
        return None
    m = re.search(r'BACKEND_PORT\s*=\s*(\d+)', content)
    if m:
        return int(m.group(1))
    m = re.search(r"'port'\s*:\s*(\d+)", content)
    if m:
        return int(m.group(1))
    return None


def port_in_use(port):
    """检查端口是否有进程监听（Windows netstat）"""
    try:
        out = subprocess.check_output(
            f'netstat -ano -p tcp | findstr ":{port} " | findstr LISTENING',
            shell=True, text=True
        )
        return bool(out.strip())
    except subprocess.CalledProcessError:
        return False


def start_service_background(name, workdir):
    """后台启动服务（无窗口），日志实时写入 logs/ 目录，返回 subprocess 对象。
    使用脚本的绝对路径 + 以项目根为工作目录，避免锁定系统子目录。
    服务进程加入“关闭即终止”的 Job，launcher 退出时自动清理。

    注：本机 Python 为可移植版（embeddable），标准库在 python312.zip 中，
    由同目录的 python312._pth 定位，不依赖 PYTHONHOME，也不受中文目录名影响；
    因此子进程直接继承父进程环境即可，无需额外设置。"""
    os.makedirs(LOG_DIR, exist_ok=True)
    log_path = os.path.join(LOG_DIR, f'{name}.log')
    # 使用系统默认编码，保证中文日志在记事本中可读
    log_file = open(log_path, 'a')
    proc = subprocess.Popen(
        [sys.executable, '-u', os.path.join(workdir, 'app.py')],
        cwd=BASE_DIR,
        stdout=log_file,
        stderr=subprocess.STDOUT,
        creationflags=CREATE_NO_WINDOW,
    )
    _assign_process_to_job(proc.pid)
    return proc


# ---------------------------------------------------------------- 依赖 / 端口探测
def _deps_satisfied():
    """探测 requirements.txt 里的包是否都已可 import；是则无需重装。"""
    names = []
    try:
        with open(REQUIREMENTS, encoding='utf-8') as f:
            for line in f:
                line = line.split('#', 1)[0].strip()
                if not line or line.startswith('-'):
                    continue
                # 取包名（去掉 >= ~= == 等版本约束），连字符归一为下划线
                m = re.match(r'^([A-Za-z0-9_\-]+)', line)
                if m:
                    names.append(m.group(1).replace('-', '_'))
    except Exception:
        return False
    if not names:
        return False
    import importlib
    try:
        for n in names:
            importlib.import_module(n)
        return True
    except Exception:
        return False


def _wait_port_open(port, timeout=30):
    """轮询本地端口直到有进程监听（最多等 timeout 秒），就绪即返回 True。"""
    import socket
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with socket.create_connection(('127.0.0.1', port), timeout=1):
                return True
        except OSError:
            time.sleep(0.3)
    return False


# ---------------------------------------------------------------- 启动
def action_start():
    print('=' * 54)
    print('        自动点检系统 - 一键启动（单窗口）')
    print('=' * 54)

    # 1. 安装公共依赖（已装齐则跳过，避免每次启动都跑一遍 pip）
    print('\n[1/4] 检查公共依赖...')
    if _deps_satisfied():
        print('  依赖已就绪，跳过安装')
    else:
        print('  安装公共依赖...')
        try:
            subprocess.run([sys.executable, '-m', 'pip', 'install', '-q',
                            '--disable-pip-version-check', '-r', REQUIREMENTS],
                           check=False)
            print('  依赖安装完成')
        except Exception as e:
            print(f'  安装依赖失败（继续尝试启动）: {e}')

    # 2. 后台启动各系统后端
    print('\n[2/4] 启动各系统后端（后台运行）...')
    system_ports = get_system_ports()
    started = []
    if not system_ports:
        print('  未发现任何系统（systems/ 下没有 app.py）')
    for name, port in system_ports.items():
        if port is None:
            print(f'  [跳过] {name}：无法识别端口')
            continue
        if port_in_use(port):
            print(f'  [跳过] {name}：端口 {port} 已被占用（可能已启动）')
            continue
        proc = start_service_background(f'backend-{name}-{port}',
                                        os.path.join(SYSTEMS_DIR, name))
        started.append((name, port, proc.pid))
        print(f'  已启动 {name}（端口 {port}，PID {proc.pid}）')

    # 3. 后台启动前端
    print('\n[3/4] 启动前端（后台运行）...')
    if port_in_use(FRONTEND_PORT):
        print(f'  [跳过] 前端：端口 {FRONTEND_PORT} 已被占用（可能已启动）')
    elif not os.path.isfile(os.path.join(FRONTEND_DIR, 'app.py')):
        print('  未找到 frontend/app.py，请检查目录')
    else:
        proc = start_service_background('frontend', FRONTEND_DIR)
        print(f'  已启动前端（端口 {FRONTEND_PORT}，PID {proc.pid}）')

    # 4. 打开浏览器（轮询前端端口就绪即开，不再固定等 5 秒）
    print('\n[4/4] 等待服务就绪后打开浏览器...')
    if _wait_port_open(FRONTEND_PORT, timeout=30):
        try:
            webbrowser.open('http://127.0.0.1:5000')
            print('  浏览器已打开')
        except Exception as e:
            print(f'  自动打开浏览器失败: {e}')
            print('  请手动访问 http://127.0.0.1:5000')
    else:
        print('  前端端口 30 秒内未就绪，跳过自动打开')
        print('  请手动访问 http://127.0.0.1:5000')

    print()
    print('=' * 54)
    print('  全部服务已在后台运行（本窗口为唯一窗口）。')
    print('  浏览器:  http://127.0.0.1:5000')
    print('  日志目录: logs\\（服务日志写入其中）')
    print()
    print('  按回车键 = 停止所有服务并退出（推荐）')
    print('  请勿直接关闭本窗口，否则服务会残留并占用文件夹')
    print('  （若已直接关闭，运行 停止服务.bat 可彻底释放）')
    print('=' * 54)

    # 等待回车：停止所有服务并退出（测试可设 LAUNCHER_NO_WAIT=1 跳过）
    if os.environ.get('LAUNCHER_NO_WAIT') != '1':
        try:
            input('')
        except (EOFError, KeyboardInterrupt):
            pass
        action_stop()
        print('\n已停止全部服务，窗口即将关闭。')
        time.sleep(2)
    else:
        print('\n（LAUNCHER_NO_WAIT=1：保持后台运行，本窗口可安全关闭）')


# ---------------------------------------------------------------- 停止
def action_stop():
    print('=' * 54)
    print('        自动点检系统 - 停止服务')
    print('=' * 54)

    system_ports = get_system_ports()
    ports = [FRONTEND_PORT] + [p for p in system_ports.values() if p]

    # 1. 找出监听目标端口的进程
    listening_pids = set()
    for port in ports:
        try:
            out = subprocess.check_output(
                f'netstat -ano -p tcp | findstr ":{port} " | findstr LISTENING',
                shell=True, text=True
            )
            for line in out.strip().splitlines():
                parts = line.split()
                if len(parts) >= 5:
                    listening_pids.add(parts[4])
        except subprocess.CalledProcessError:
            continue

    if not listening_pids:
        # 兜底：可能只残留 reloader 父进程（不监听端口）
        print('  未发现监听中的服务，尝试清理残留进程...')

    # 2. 结束监听进程 + 所有本项目 python app.py 进程
    #    （后端默认已关闭 reloader，这里是兜底：若有人用 FLASK_DEBUG=1 启动，
    #     只杀 worker 的话 reloader 会自动重启它，父子必须一起结束）
    killed = []
    if listening_pids:
        for pid in sorted(listening_pids, key=int):
            try:
                r = subprocess.run(['taskkill', '/F', '/PID', pid],
                                   capture_output=True, text=True)
                if r.returncode == 0:
                    killed.append(pid)
                    print(f'  已结束 PID {pid}')
            except Exception as e:
                print(f'  结束 PID {pid} 失败: {e}')

    ps_cmd = (
        "Get-CimInstance Win32_Process -Filter \"Name='python.exe'\" | "
        "Where-Object { $_.CommandLine -match 'app\\.py' } | "
        "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue; "
        "Write-Host ('  已结束 PID ' + $_.ProcessId) }"
    )
    try:
        out = subprocess.run(['powershell', '-NoProfile', '-Command', ps_cmd],
                             capture_output=True, text=True)
        for line in out.stdout.strip().splitlines():
            if line.strip():
                print(line.strip())
    except Exception as e:
        print(f'  清理进程失败: {e}')

    # 3. 结束可能残留的 Excel 进程（xlwings 公式重算启动的隐藏实例，会锁定文件）
    print('\n[检查] 残留 Excel 进程...')
    try:
        r = subprocess.run(['taskkill', '/F', '/IM', 'EXCEL.EXE'],
                           capture_output=True, text=True)
        if r.returncode == 0:
            print('  已结束残留的 EXCEL.EXE（xlwings 重算实例）')
        else:
            print('  未发现残留的 EXCEL.EXE')
    except Exception as e:
        print(f'  检查 EXCEL 失败: {e}')

    # 4. 验证端口已释放
    time.sleep(1)
    still = [p for p in ports if port_in_use(p)]
    if still:
        print(f'  警告：以下端口仍被占用: {", ".join(str(p) for p in still)}')
    else:
        print('  全部服务已停止，文件夹占用已释放。')


def main():
    cmd = sys.argv[1] if len(sys.argv) > 1 else 'start'
    if cmd == 'stop':
        action_stop()
    else:
        action_start()


if __name__ == '__main__':
    main()

