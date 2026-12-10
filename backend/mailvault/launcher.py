"""Standalone desktop entrypoint for PyInstaller-packaged MailVault (.app / .exe).

Single-instance friendly:
If MailVault is already running on port 9958 (or nearby), clicking the desktop icon again
simply opens the browser tab instead of launching a duplicate server.
"""

from __future__ import annotations

import socket
import threading
import urllib.request
import webbrowser

import uvicorn

from mailvault.api import create_app
from mailvault.config import resolve_data_dir


def _is_mailvault_running(host: str, port: int) -> bool:
    try:
        with urllib.request.urlopen(f"http://{host}:{port}/api/system/info", timeout=0.6) as resp:
            return resp.status == 200
    except Exception:
        return False


def _find_available_port(host: str = "127.0.0.1", start_port: int = 9958, max_tries: int = 20) -> int:
    for port in range(start_port, start_port + max_tries):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
            if sock.connect_ex((host, port)) != 0:
                return port
    return start_port


def main() -> None:
    host = "127.0.0.1"

    # If MailVault is already running, just open the browser and exit cleanly
    for p in range(9958, 9965):
        if _is_mailvault_running(host, p):
            webbrowser.open(f"http://{host}:{p}")
            return

    port = _find_available_port(host, start_port=9958)
    data_dir = resolve_data_dir()
    url = f"http://{host}:{port}"

    print(f"MailVault 敦陽科技 已啟動：{url}")
    print(f"資料存放目錄：{data_dir}")
    print("（請保持此視窗開啟；關閉此視窗即結束 MailVault）")

    threading.Timer(0.9, lambda: webbrowser.open(url)).start()
    app = create_app(data_dir=data_dir)
    uvicorn.run(app, host=host, port=port, log_level="warning")


if __name__ == "__main__":
    main()
