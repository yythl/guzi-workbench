# -*- coding: utf-8 -*-
"""桌面窗口入口：无边框 WebView2 窗口，不弹出浏览器。"""
import shutil
import socket
import threading
import time
from datetime import datetime
from pathlib import Path

import webview

import app as appmod

HOST = "127.0.0.1"


class WindowApi:
    """页面内的窗口控制按钮调用这些方法。"""

    def __init__(self):
        self.maxed = False

    def minimize(self):
        webview.windows[0].minimize()

    def toggle_max(self):
        win = webview.windows[0]
        if self.maxed:
            win.restore()
        else:
            win.maximize()
        self.maxed = not self.maxed

    def close(self):
        webview.windows[0].destroy()

    def move_to(self, x, y):
        webview.windows[0].move(int(x), int(y))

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
    webview.start()


if __name__ == "__main__":
    main()
