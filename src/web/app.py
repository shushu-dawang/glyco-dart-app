# -*- coding: utf-8 -*-
"""桌面版入口：本地服务 + 一个原生应用窗口（WebView2），不弹浏览器。

给 PyInstaller 的 `--windowed` 包用。和 `launch.py` 的区别：
  * 不开浏览器，而是用系统自带的 WebView2 内核开一个独立窗口（无地址栏 / 无标签页）；
  * 没有控制台，出错只能弹消息框 + 写日志，所以这里把异常兜得很严；
  * 关掉窗口 = 关掉服务 = 进程退出。

源码试跑：`py -3 web/app.py`
"""
from __future__ import annotations

import ctypes
import os
import pathlib
import sys
import threading
import time
import traceback
import webbrowser

TITLE = "多糖鉴别平台"
WIN_W, WIN_H = 1320, 900
MIN_W, MIN_H = 1040, 700


def _app_dir() -> pathlib.Path:
    if getattr(sys, "frozen", False):
        return pathlib.Path(sys.executable).resolve().parent
    return pathlib.Path(__file__).resolve().parent


def _fatal(msg: str) -> None:
    """windowed 模式没有控制台：写日志 + 弹框，别让程序「闪一下就没了」。"""
    try:
        (_app_dir() / "启动错误.log").write_text(msg, encoding="utf-8")
    except Exception:
        pass
    try:
        ctypes.windll.user32.MessageBoxW(0, msg[:1500], TITLE + " - 启动失败", 0x10)
    except Exception:
        pass


def _message(msg: str) -> None:
    try:
        ctypes.windll.user32.MessageBoxW(0, msg[:1500], TITLE, 0x40)
    except Exception:
        pass


def main() -> int:
    # windowed 打包后 sys.stdout / sys.stderr 是 None，logging 一 emit 就炸，
    # 先塞个黑洞顶住（uvicorn / fastapi 都会写日志）。
    for name in ("stdout", "stderr"):
        if getattr(sys, name) is None:
            setattr(sys, name, open(os.devnull, "w", encoding="utf-8"))

    from launch import DEFAULT_PORT, pick_port, wait_ready

    host = os.environ.get("GLYCO_HOST", "127.0.0.1").strip() or "127.0.0.1"
    try:
        want = int(os.environ.get("GLYCO_PORT", DEFAULT_PORT))
    except ValueError:
        want = DEFAULT_PORT

    port = pick_port("0.0.0.0" if host in ("0.0.0.0", "") else host, want)
    os.environ["GLYCO_PORT"] = str(port)          # server.py 在 import 时读它

    import uvicorn                                  # noqa: E402

    import server                                   # noqa: E402

    url = f"http://{'127.0.0.1' if host == '0.0.0.0' else host}:{port}"
    config = uvicorn.Config(server.app, host=host, port=port,
                            log_level="warning", access_log=False, log_config=None)
    srv = uvicorn.Server(config)
    threading.Thread(target=srv.run, name="uvicorn", daemon=True).start()

    if not wait_ready(url, 40):
        _fatal("本地服务没能在 40 秒内启动。\n\n库文件：" + str(server.DB_PATH))
        return 1

    try:
        import webview
    except Exception as e:                          # 没有 pywebview 就退回浏览器
        webbrowser.open(url)
        _message(f"窗口组件不可用（{e}），已改用浏览器打开：\n{url}\n\n关闭本提示后会继续提供服务。")
        while True:
            time.sleep(2)

    webview.settings["ALLOW_DOWNLOADS"] = True      # 导出报告要能落盘
    webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True

    window = webview.create_window(
        TITLE, url, width=WIN_W, height=WIN_H, min_size=(MIN_W, MIN_H),
        text_select=True,
    )
    try:
        webview.start(gui="edgechromium")
    except Exception as e:
        # WebView2 运行时缺失 / 初始化失败：留一条退路，别让人卡在「双击没反应」
        msg = "窗口组件启动失败：\n" + "".join(
            traceback.format_exception_only(type(e), e)).strip() + f"\n\n已改用浏览器打开：{url}"
        _message(msg)
        try:
            webbrowser.open(url)
        except Exception:
            pass
        while True:
            time.sleep(2)

    srv.should_exit = True
    del window
    return 0


if __name__ == "__main__":
    if __package__ in (None, ""):
        sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    try:
        raise SystemExit(main())
    except SystemExit:
        raise
    except BaseException:
        _fatal(traceback.format_exc())
        raise SystemExit(1)
