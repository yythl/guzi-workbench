# -*- coding: utf-8 -*-
"""桌面窗口入口：无边框 WebView2 窗口，不弹出浏览器。"""
import ctypes
import os
import shutil
import socket
import sys
import threading
import time
from datetime import datetime
from pathlib import Path

import webview

import app as appmod

HOST = "127.0.0.1"


def app_icon_path():
    """返回打包或源码运行时的窗口图标路径。"""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / "static" / "favicon.ico"


class WindowApi:
    """页面内的窗口控制按钮调用这些方法。"""

    def __init__(self):
        self.maxed = False
        self.fullscreen = False

    def minimize(self):
        webview.windows[0].minimize()

    def toggle_max(self):
        win = webview.windows[0]
        if self.maxed:
            win.restore()
        else:
            win.maximize()
        self.maxed = not self.maxed
        return self.maxed

    def toggle_fullscreen(self):
        """ESC 键在全屏与窗口模式之间切换。"""
        self.fullscreen = not self.fullscreen
        webview.windows[0].toggle_fullscreen()
        return self.fullscreen

    def close(self):
        webview.windows[0].destroy()

    def open_url(self, url):
        """用系统默认浏览器打开外部链接。"""
        url = str(url or "")
        if not url.startswith("https://"):
            return {"error": "链接错误"}
        os.startfile(url)
        return {"ok": True}

    def move_to(self, x, y):
        webview.windows[0].move(int(x), int(y))

    def resize_to(self, x, y, width, height):
        """按拖动边框的结果同时调整窗口位置与大小（参数为逻辑像素）。"""
        native = webview.windows[0].native
        width = max(int(width), 1024)
        height = max(int(height), 700)
        hwnd = native.Handle.ToInt64()
        scale = ctypes.windll.user32.GetDpiForWindow(hwnd) / 96.0
        SWP_NOZORDER = 0x0004
        SWP_SHOWWINDOW = 0x0040
        ctypes.windll.user32.SetWindowPos(
            hwnd,
            0,
            int(x * scale),
            int(y * scale),
            int(width * scale),
            int(height * scale),
            SWP_NOZORDER | SWP_SHOWWINDOW,
        )

    def save_template(self):
        """把内置 Excel 模板另存到用户选择的位置。"""
        target = self._ask_save_path("导入模板.xlsx", "Excel 表格 (*.xlsx)", ".xlsx")
        if target is None:
            return {"cancelled": True}
        src = appmod.template_path()
        if not src.is_file():
            return {"error": "内置模板文件缺失"}
        try:
            shutil.copyfile(str(src), str(target))
        except OSError as exc:
            return {"error": "保存失败：%s" % exc}
        return {"path": str(target)}

    def export_zip(self):
        """生成导出压缩包并保存到用户选择的位置。"""
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        target = self._ask_save_path("夜雨谷子导出_%s.zip" % ts, "ZIP 压缩包 (*.zip)", ".zip")
        if target is None:
            return {"cancelled": True}
        try:
            tmp = appmod.create_export_zip()
        except Exception as exc:
            return {"error": "导出失败：%s" % exc}
        try:
            shutil.copyfile(str(tmp), str(target))
        except OSError as exc:
            return {"error": "保存失败：%s" % exc}
        finally:
            Path(tmp).unlink(missing_ok=True)
        return {"path": str(target)}

    @staticmethod
    def _ask_save_path(default_name, file_type, suffix):
        result = webview.windows[0].create_file_dialog(
            webview.FileDialog.SAVE,
            save_filename=default_name,
            file_types=(file_type,),
        )
        if not result:
            return None
        target = Path(result[0])
        if target.suffix.lower() != suffix:
            target = target.with_suffix(suffix)
        return target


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
        frameless=True,
        easy_drag=False,
        js_api=WindowApi(),
    )
    webview.start(icon=str(app_icon_path()))


if __name__ == "__main__":
    main()
