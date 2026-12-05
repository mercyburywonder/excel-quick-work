"""DataForge 桌面启动器：本地服务 + 原生窗口，Excel 仍是主分析界面。"""
from __future__ import annotations

import argparse
import ctypes
import json
import logging
import os
import socket
import subprocess
import sys
import threading
import time
import traceback
import urllib.request
import webbrowser
from pathlib import Path

APP_TITLE = "DataForge · Excel 数据工作台"
APP_DIR_NAME = "DataForge"


def base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def local_data_dir() -> Path:
    base = os.environ.get("LOCALAPPDATA") or str(Path.home() / "AppData" / "Local")
    return Path(base) / APP_DIR_NAME


def prepare_environment() -> tuple[Path, Path]:
    root = base_dir()
    if not getattr(sys, "frozen", False) and str(root) not in sys.path:
        sys.path.insert(0, str(root))
    workspace = Path(os.environ.get("DATAFORGE_WORKSPACE") or local_data_dir())
    workspace.mkdir(parents=True, exist_ok=True)
    os.environ["DATAFORGE_WORKSPACE"] = str(workspace)
    os.environ["DATAFORGE_DESKTOP"] = "1"
    return root, workspace


def emit(text: str) -> None:
    """Print only when a console exists; windowed PyInstaller sets stdout to None."""
    try:
        if sys.stdout:
            print(text, flush=True)
    except (OSError, ValueError):
        pass


def setup_logging(workspace: Path) -> Path:
    log_path = workspace / "desktop.log"
    logging.basicConfig(
        filename=str(log_path),
        level=logging.INFO,
        format="%(asctime)s %(levelname)s %(message)s",
        encoding="utf-8",
    )
    return log_path


def show_error(message: str, log_path: Path | None = None) -> None:
    text = message
    if log_path:
        text += f"\n\n日志：{log_path}"
    try:
        ctypes.windll.user32.MessageBoxW(0, text, APP_TITLE, 0x10)
    except Exception:
        print(text, file=sys.stderr)


class InstanceLock:
    """A process-lifetime Windows byte-range lock; stale files do not block startup."""

    def __init__(self, path: Path):
        self.path = path
        self.info_path = path.with_name("instance.json")
        self.file = None
        self.acquired = False
        try:
            import msvcrt

            self.file = open(path, "a+", encoding="utf-8")
            self.file.seek(0)
            msvcrt.locking(self.file.fileno(), msvcrt.LK_NBLCK, 1)
            self.acquired = True
        except Exception:
            if self.file:
                self.file.close()
                self.file = None

    def write(self, payload: dict) -> None:
        text = json.dumps(payload, ensure_ascii=False)
        self.info_path.write_text(text, encoding="utf-8")
        if not self.file:
            return
        self.file.seek(0)
        self.file.truncate()
        self.file.write(text)
        self.file.flush()

    def release(self) -> None:
        if not self.file:
            return
        try:
            import msvcrt

            self.file.seek(0)
            msvcrt.locking(self.file.fileno(), msvcrt.LK_UNLCK, 1)
        except Exception:
            pass
        try:
            self.file.close()
        except Exception:
            pass
        self.file = None
        try:
            self.path.unlink(missing_ok=True)
            self.info_path.unlink(missing_ok=True)
        except Exception:
            pass


def read_instance(workspace: Path) -> dict:
    try:
        return json.loads((workspace / "instance.json").read_text(encoding="utf-8"))
    except Exception:
        return {}


def activate_existing(workspace: Path) -> bool:
    info = read_instance(workspace)
    try:
        hwnd = ctypes.windll.user32.FindWindowW(None, APP_TITLE)
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 5)
            ctypes.windll.user32.SetForegroundWindow(hwnd)
            return True
    except Exception:
        pass
    url = info.get("url")
    if url:
        webbrowser.open(url)
        return True
    return False


def wait_health(url: str, timeout: float = 90.0) -> bool:
    # Localhost must bypass system HTTP proxies (common with Clash/VPN tools).
    opener = urllib.request.build_opener(urllib.request.ProxyHandler({}))
    end = time.time() + timeout
    while time.time() < end:
        try:
            with opener.open(url + "/api/health", timeout=1.0) as resp:
                if resp.status == 200:
                    return True
        except Exception:
            time.sleep(0.25)
    return False


def find_edge() -> Path | None:
    candidates = [
        Path(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")) / "Microsoft/Edge/Application/msedge.exe",
        Path(os.environ.get("PROGRAMFILES", r"C:\Program Files")) / "Microsoft/Edge/Application/msedge.exe",
    ]
    for p in candidates:
        if p.exists():
            return p
    return None


def run_edge_window(url: str, workspace: Path) -> int:
    edge = find_edge()
    if not edge:
        webbrowser.open(url)
        return 0
    profile = workspace / "edge-profile"
    profile.mkdir(parents=True, exist_ok=True)
    proc = subprocess.Popen(
        [
            str(edge),
            f"--app={url}",
            f"--user-data-dir={profile}",
            "--no-first-run",
            "--no-default-browser-check",
            "--window-size=1440,920",
        ]
    )
    logging.info("edge window pid=%s", proc.pid)
    return proc.wait()


def run_window(url: str, workspace: Path) -> int:
    try:
        import webview

        webview.settings["ALLOW_DOWNLOADS"] = True
        webview.settings["OPEN_EXTERNAL_LINKS_IN_BROWSER"] = True
        webview.create_window(
            APP_TITLE,
            url,
            width=1440,
            height=920,
            min_size=(1080, 700),
            background_color="#0B1220",
            confirm_close=False,
            text_select=True,
        )
        webview.start(
            debug=False,
            private_mode=False,
            storage_path=str(workspace / "webview"),
        )
        return 0
    except Exception:
        logging.exception("pywebview failed; falling back to Edge app window")
        return run_edge_window(url, workspace)


def main() -> int:
    parser = argparse.ArgumentParser(description="DataForge desktop launcher")
    parser.add_argument("--smoke", action="store_true", help="start server, verify health, exit")
    parser.add_argument("--serve", action="store_true", help="start server only and keep running")
    args = parser.parse_args()

    root, workspace = prepare_environment()
    log_path = setup_logging(workspace)
    logging.info("starting root=%s workspace=%s frozen=%s", root, workspace, getattr(sys, "frozen", False))

    lock = InstanceLock(workspace / "instance.lock")
    if not lock.acquired:
        logging.info("another instance is running")
        if not activate_existing(workspace):
            show_error("DataForge 已经在运行，请查看任务栏窗口。", log_path)
        return 0

    server = None
    try:
        from werkzeug.serving import make_server

        from app.server import app

        server = make_server("127.0.0.1", 0, app, threaded=True)
        port = server.server_port
        url = f"http://127.0.0.1:{port}/"
        thread = threading.Thread(target=server.serve_forever, name="dataforge-server", daemon=True)
        thread.start()
        if not wait_health(f"http://127.0.0.1:{port}"):
            raise RuntimeError("本地服务启动超时，请查看日志。")

        lock.write({"pid": os.getpid(), "port": port, "url": url})
        logging.info("server ready url=%s", url)

        # Excel task pane: trusted local HTTPS, started with the desktop app.
        if not args.smoke:
            try:
                from addin_server import start_background as start_addin
                start_addin(app, port=5443)
                logging.info("add-in HTTPS ready https://localhost:5443/static/addin/taskpane.html")
            except Exception:
                logging.exception("add-in HTTPS server not started")

        if args.smoke:
            emit(url)
            logging.info("smoke ok")
            return 0

        if args.serve:
            emit(url)
            logging.info("serve mode")
            while True:
                time.sleep(1)

        result_code = run_window(url, workspace)
        return result_code
    except Exception as exc:
        logging.exception("desktop startup failed")
        show_error(f"DataForge 启动失败：{exc}", log_path)
        return 1
    finally:
        if server is not None:
            try:
                server.shutdown()
            except Exception:
                pass
        lock.release()


if __name__ == "__main__":
    raise SystemExit(main())

