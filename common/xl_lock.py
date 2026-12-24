"""
Excel 操作的跨进程互斥锁。

背景：xlwings 依赖本机的 Excel 实例，同一时刻只应有一次 Excel 自动化操作。
各点检系统后端是独立进程（office 5001 / 其它系统各自一个端口），
原先的 threading.Lock 只在单个进程内有效，两个系统同时重算就会互相打架，
表现为 Excel 弹窗、公式没重算、文件被占用等随机故障。

实现：进程内用 RLock 串行化本进程线程，进程间用文件锁互斥。
锁文件放在系统临时目录，所有进程共享同一个名字即共享同一把锁。
"""
import os
import sys
import tempfile
import threading
import time

if os.name == 'nt':  # Windows: msvcrt 字节范围锁
    import msvcrt

    def _lock_nb(fh):
        fh.seek(0)
        msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)

    def _unlock(fh):
        try:
            fh.seek(0)
            msvcrt.locking(fh.fileno(), msvcrt.LK_UNLCK, 1)
        except OSError:
            pass
else:  # macOS / Linux: flock
    import fcntl

    def _lock_nb(fh):
        fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)

    def _unlock(fh):
        try:
            fcntl.flock(fh.fileno(), fcntl.LOCK_UN)
        except OSError:
            pass


# 同进程内多个线程共用一把 RLock（不同锁名各自独立）
_LOCAL_LOCKS = {}
_LOCAL_LOCKS_GUARD = threading.Lock()


def _local_lock(name):
    with _LOCAL_LOCKS_GUARD:
        lock = _LOCAL_LOCKS.get(name)
        if lock is None:
            lock = threading.RLock()
            _LOCAL_LOCKS[name] = lock
        return lock


class CrossProcessLock:
    """跨进程互斥锁，支持 with 语法。

    :param name: 锁名，同名即同一把锁（跨进程共享）
    :param timeout: 最长等待秒数，超时抛 TimeoutError，避免卡死请求
    """

    def __init__(self, name='xl', timeout=900, poll=0.5):
        self._path = os.path.join(tempfile.gettempdir(), f'autodianjian_{name}.lock')
        self._timeout = timeout
        self._poll = poll
        self._local = _local_lock(name)
        self._fh = None

    def acquire(self):
        deadline = time.time() + self._timeout
        # 1) 本进程内串行：拿到才去争文件锁，避免同进程多线程互相抢文件锁
        if not self._local.acquire(timeout=self._timeout):
            raise TimeoutError(f'等待 Excel 操作锁超时（>{self._timeout}s，本进程内排队）')
        try:
            while True:
                try:
                    self._fh = open(self._path, 'a+')
                    _lock_nb(self._fh)
                    # 记录持锁进程，便于排查卡死时是谁没释放
                    self._fh.seek(0)
                    self._fh.truncate()
                    self._fh.write(f'pid={os.getpid()} time={time.strftime("%H:%M:%S")}')
                    self._fh.flush()
                    return True
                except (OSError, IOError):
                    if self._fh:
                        try:
                            self._fh.close()
                        except Exception:
                            pass
                        self._fh = None
                    if time.time() >= deadline:
                        raise TimeoutError(
                            f'等待 Excel 操作锁超时（>{self._timeout}s）：{self._path} 被其他进程占用')
                    time.sleep(self._poll)
        except Exception:
            self._local.release()
            raise

    def release(self):
        if self._fh:
            try:
                _unlock(self._fh)
            finally:
                try:
                    self._fh.close()
                except Exception:
                    pass
                self._fh = None
        self._local.release()

    def __enter__(self):
        self.acquire()
        return self

    def __exit__(self, exc_type, exc, tb):
        self.release()
        return False
