"""BI看板Pro Launcher - 坚固版
专为 pythonw.exe 无控制台环境设计，绝不使用 input()/print()
- 所有状态写入 launcher.log
- 所有错误用 MessageBox 弹窗显示
- stdout/stderr 重定向到 server.log
"""
import os
import sys
import time
import socket
import subprocess
import webbrowser
import traceback
from datetime import datetime

# ============================================================
# 配置
# ============================================================
APP_DIR = os.path.dirname(os.path.abspath(__file__))
EMBED_PYTHONW = os.path.join(APP_DIR, "python_embed", "pythonw.exe")
EMBED_PYTHON = os.path.join(APP_DIR, "python_embed", "python.exe")
APP_PY = os.path.join(APP_DIR, "app.py")

# 日志写到用户可写目录（LOCALAPPDATA），避免 Program Files 权限问题
_DATA_DIR = os.path.join(os.environ.get("LOCALAPPDATA", APP_DIR), "BI看板Pro")
os.makedirs(_DATA_DIR, exist_ok=True)
LAUNCHER_LOG = os.path.join(_DATA_DIR, "launcher.log")
SERVER_LOG = os.path.join(_DATA_DIR, "server.log")
PORT = 5100
STARTUP_TIMEOUT = 5  # 秒，等待 Flask 启动


def log(msg):
    """写入日志文件（追加模式）"""
    try:
        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with open(LAUNCHER_LOG, "a", encoding="utf-8") as f:
            f.write(f"[{ts}] {msg}\n")
    except Exception:
        pass


def show_error(title, message):
    """用 Windows MessageBox 显示错误弹窗"""
    log(f"ERROR_DIALOG: {title} | {message}")
    try:
        import ctypes
        ctypes.windll.user32.MessageBoxW(0, message, title, 0x10 | 0x0 | 0x40000)
    except Exception as e:
        log(f"MessageBox failed: {e}")


def kill_leftover_processes():
    """杀掉残留的 Flask 进程（通过端口查找）"""
    log("Killing leftover Flask processes...")
    my_pid = os.getpid()
    pids_to_kill = set()

    # 通过 netstat 找出占用端口的 PID
    try:
        result = subprocess.run(
            ["netstat", "-ano", "-p", "tcp"],
            capture_output=True, text=True, timeout=5,
            creationflags=0x08000000,
            encoding="gbk", errors="replace"
        )
        if result.stdout:
            for line in result.stdout.split('\n'):
                if f":{PORT}" in line and 'LISTENING' in line.upper():
                    parts = line.split()
                    if parts:
                        try:
                            pid = int(parts[-1])
                            if pid != my_pid:
                                pids_to_kill.add(pid)
                                log(f"Found process on port {PORT}: PID={pid}")
                        except ValueError:
                            pass
    except Exception as e:
        log(f"netstat scan failed: {e}")

    # 执行 kill
    for pid in pids_to_kill:
        try:
            subprocess.run(
                ["taskkill", "/f", "/pid", str(pid)],
                capture_output=True, timeout=5,
                creationflags=0x08000000
            )
            log(f"Killed PID={pid}")
        except Exception as e:
            log(f"Kill PID={pid} failed: {e}")

    time.sleep(1)
    log("Kill leftover processes done")


def check_files():
    """检查关键文件是否存在"""
    if not os.path.exists(EMBED_PYTHONW):
        msg = f"找不到 Python 解释器:\n{EMBED_PYTHONW}\n\n请重新安装 BI看板Pro。"
        show_error("BI看板Pro - 启动失败", msg)
        return False
    if not os.path.exists(APP_PY):
        msg = f"找不到应用主程序:\n{APP_PY}\n\n请重新安装 BI看板Pro。"
        show_error("BI看板Pro - 启动失败", msg)
        return False
    log(f"Files OK: pythonw={EMBED_PYTHONW}, app={APP_PY}")
    return True


def start_flask():
    """启动 Flask 服务"""
    try:
        os.remove(SERVER_LOG)
    except Exception:
        pass

    log(f"Starting Flask: {EMBED_PYTHONW} {APP_PY}")
    try:
        log_fd = open(SERVER_LOG, "w", encoding="utf-8")
        proc = subprocess.Popen(
            [EMBED_PYTHONW, APP_PY],
            cwd=APP_DIR,
            stdout=log_fd,
            stderr=subprocess.STDOUT,
            creationflags=0x08000000,  # CREATE_NO_WINDOW
            close_fds=True
        )
        log(f"Flask process started, PID={proc.pid}")
        return True, proc
    except Exception as e:
        log(f"Failed to start Flask: {traceback.format_exc()}")
        show_error("BI看板Pro - 启动失败", f"无法启动 Flask 服务:\n{e}")
        return False, None


def wait_for_port():
    """等待端口就绪"""
    log(f"Waiting for port {PORT} (up to {STARTUP_TIMEOUT}s)...")
    deadline = time.time() + STARTUP_TIMEOUT
    while time.time() < deadline:
        try:
            sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
            sock.settimeout(1)
            result = sock.connect_ex(("127.0.0.1", PORT))
            sock.close()
            if result == 0:
                log(f"Port {PORT} is OPEN")
                return True
        except Exception as e:
            log(f"Port check exception: {e}")
        time.sleep(0.5)
    log(f"Port {PORT} NOT ready after {STARTUP_TIMEOUT}s")
    return False


def capture_startup_error():
    """Flask 启动失败时，读取 server.log 显示错误"""
    err_msg = "(无日志输出)"
    try:
        with open(SERVER_LOG, "r", encoding="utf-8", errors="replace") as f:
            content = f.read().strip()
            if content:
                err_msg = content
    except Exception as e:
        err_msg = f"(读取日志失败: {e})"

    if len(err_msg) > 800:
        err_msg = err_msg[:800] + "\n...(更多请查看 server.log)"

    show_error(
        "BI看板Pro - 启动失败",
        f"Flask 服务启动失败，可能原因:\n"
        f"1. 缺少 Visual C++ 运行库\n"
        f"2. 端口 {PORT} 被占用\n"
        f"3. 依赖文件损坏\n\n"
        f"错误详情:\n{err_msg}\n\n"
        f"日志文件: {SERVER_LOG}"
    )


def main():
    log("=" * 50)
    log("BI看板Pro Launcher START")
    log(f"APP_DIR={APP_DIR}")
    log(f"sys.executable={sys.executable}")

    if not check_files():
        log("File check failed, exit")
        return 1

    kill_leftover_processes()

    ok, proc = start_flask()
    if not ok:
        return 1

    if wait_for_port():
        log("Flask started successfully, opening browser...")
        try:
            webbrowser.open(f"http://127.0.0.1:{PORT}")
            log("Browser opened")
        except Exception as e:
            log(f"Browser open failed: {e}")
        log("Launcher END (success)")
        return 0
    else:
        log("Flask failed to start, capturing error...")
        capture_startup_error()
        log("Launcher END (failure)")
        return 1


if __name__ == "__main__":
    sys.exit(main())
