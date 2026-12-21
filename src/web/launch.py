# -*- coding: utf-8 -*-
"""双击启动用的入口（给 PyInstaller 打的 exe 用；源码也能直接跑）。

和 `python server.py` 的区别只有三点：
  1. 端口被占用时自动往后找一个能用的（默认还是 8765）；
  2. 服务起来后自动打开浏览器；
  3. 控制台打印的是给人看的提示，日志压到 warning。

退出：关掉这个控制台窗口，或在窗口里按 Ctrl+C。
"""
from __future__ import annotations

import ctypes
import os
import socket
import sys
import threading
import time
import urllib.request
import webbrowser

DEFAULT_PORT = 8765
PORT_TRIES = 20          # 8765 被占了就顺序试到 8785，再不行交给系统随机分配


def pick_port(host: str, want: int) -> int:
    """从 want 开始找一个能 bind 的端口。"""
    for port in range(want, want + PORT_TRIES):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind((host, port))
                return port
            except OSError:
                continue
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind((host, 0))
        return s.getsockname()[1]


def set_title(title: str) -> None:
    try:
        ctypes.windll.kernel32.SetConsoleTitleW(title)
    except Exception:
        pass


def wait_ready(url: str, seconds: float = 40.0) -> bool:
    """轮询 /healthz 直到服务应答；返回是否在超时前就绪。"""
    deadline = time.time() + seconds
    while time.time() < deadline:
        try:
            with urllib.request.urlopen(url + "/healthz", timeout=1) as r:
                if r.status == 200:
                    return True
        except Exception:
            time.sleep(0.25)
    return False


def open_browser_when_ready(url: str) -> None:
    """等服务真的能应答了再开浏览器，避免打开一个「无法访问」。"""
    wait_ready(url)
    try:
        webbrowser.open(url)
    except Exception:
        pass


def main() -> int:
    host = os.environ.get("GLYCO_HOST", "127.0.0.1").strip() or "127.0.0.1"
    try:
        want = int(os.environ.get("GLYCO_PORT", DEFAULT_PORT))
    except ValueError:
        want = DEFAULT_PORT

    port = pick_port("0.0.0.0" if host in ("0.0.0.0", "") else host, want)
    # server.py 在 import 时读 GLYCO_PORT，先定好端口再 import
    os.environ["GLYCO_PORT"] = str(port)

    import uvicorn                                     # noqa: E402

    import server                                      # noqa: E402

    url = f"http://{'127.0.0.1' if host == '0.0.0.0' else host}:{port}"
    set_title(f"多糖鉴别 - {url}")

    try:                                               # PDF 导出靠 reportlab，缺了只影响这一项
        from report import _RL_ERR as _rl_err
    except Exception:
        _rl_err = None

    print()
    print("  多糖鉴别平台（本地服务）")
    print(f"  地址：{url}")
    print(f"  谱库：{server.DB_PATH}")
    if port != want:
        print(f"  提示：{want} 端口被占用，已自动改用 {port}")
    if _rl_err is not None:
        print(f"  提示：PDF 导出不可用（{_rl_err}），Excel 导出不受影响")
    print("  关闭本窗口 = 停止服务")
    print()

    threading.Thread(target=open_browser_when_ready, args=(url,), daemon=True).start()

    config = uvicorn.Config(server.app, host=host, port=port,
                            log_level="warning", access_log=False)
    try:
        uvicorn.Server(config).run()
    except KeyboardInterrupt:
        pass
    print("  服务已停止，窗口关闭后进程退出。")
    time.sleep(1.5)
    return 0


if __name__ == "__main__":
    if __package__ in (None, ""):
        # 源码直跑（python web/launch.py）时把 web/ 放进搜索路径
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    raise SystemExit(main())
