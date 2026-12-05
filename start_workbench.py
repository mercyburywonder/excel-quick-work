"""启动 DataForge 本地工作台，并自动打开浏览器。"""
from __future__ import annotations

import threading
import webbrowser

from app.server import app


def open_browser() -> None:
    webbrowser.open("http://127.0.0.1:5000")


if __name__ == "__main__":
    print("\nDataForge · Excel 数据工作台")
    print("http://127.0.0.1:5000\n")
    threading.Timer(1.2, open_browser).start()
    app.run(host="127.0.0.1", port=5000, debug=False, threaded=True, use_reloader=False)
