# -*- coding: utf-8 -*-
"""桌面窗口入口：用 WebView2 打开本地服务，不弹出浏览器。"""
import socket
import threading
import time

import webview

import app as appmod

HOST = "127.0.0.1"


def pick_port(preferred=8686):
    for port in [preferred] + list(range(8687, 8700)):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            try:
                s.bind((HOST, port))
            except OSError:
                continue
            return port
    raise RuntimeError("没有可用端口")


def wait_ready(port, timeout=20):
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            with socket.create_connection((HOST, port), timeout=0.5):
                return True
        except OSError:
            time.sleep(0.2)
    return False


def main():
    port = pick_port()
    threading.Thread(
        target=lambda: appmod.app.run(
            host=HOST, port=port, debug=False, use_reloader=False, threaded=True
        ),
        daemon=True,
    ).start()
    if not wait_ready(port):
        raise RuntimeError("本地服务启动超时")
    webview.create_window(
        "夜雨谷子管理工作台",
        "http://%s:%d" % (HOST, port),
        width=1440,
        height=900,
        min_size=(1024, 700),
    )
    webview.start()


if __name__ == "__main__":
    main()
