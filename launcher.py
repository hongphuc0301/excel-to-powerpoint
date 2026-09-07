from __future__ import annotations

import socket
import sys
import threading
import time
import webbrowser
from pathlib import Path


def _resource_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS")).resolve()
    return Path(__file__).resolve().parent


def _find_free_port() -> int:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as sock:
        sock.bind(("127.0.0.1", 0))
        return int(sock.getsockname()[1])


def _open_browser(url: str, delay: float = 1.0) -> None:
    time.sleep(delay)
    webbrowser.open(url)


def _run_frozen(app_path: Path, port: int) -> None:
    from streamlit.web import bootstrap

    threading.Thread(
        target=_open_browser,
        args=(f"http://127.0.0.1:{port}",),
        daemon=True,
    ).start()
    flag_options = {
        "global_developmentMode": False,
        "server_address": "127.0.0.1",
        "server_port": port,
        "server_headless": True,
        "browser_serverAddress": "127.0.0.1",
        "browser_serverPort": port,
        "browser_gatherUsageStats": False,
        "server_fileWatcherType": "none",
    }
    bootstrap.load_config_options(flag_options)
    bootstrap.run(
        str(app_path),
        is_hello=False,
        args=[],
        flag_options=flag_options,
    )


def _run_source(app_path: Path, port: int) -> None:
    import os
    import subprocess

    environment = os.environ.copy()
    environment["PYTHONPATH"] = str(app_path.parent.parent) + os.pathsep + environment.get("PYTHONPATH", "")
    process = subprocess.Popen(
        [
            sys.executable,
            "-m",
            "streamlit",
            "run",
            str(app_path),
            "--server.address=127.0.0.1",
            f"--server.port={port}",
            "--server.headless=true",
            "--browser.gatherUsageStats=false",
        ],
        cwd=app_path.parent.parent,
        env=environment,
    )
    threading.Thread(
        target=_open_browser,
        args=(f"http://127.0.0.1:{port}",),
        daemon=True,
    ).start()
    try:
        raise SystemExit(process.wait())
    except KeyboardInterrupt:
        process.terminate()
        process.wait()


def main() -> None:
    app_path = _resource_root() / "src" / "app.py"
    if not app_path.exists():
        raise FileNotFoundError(f"Khong tim thay app: {app_path}")

    port = _find_free_port()
    if getattr(sys, "frozen", False):
        _run_frozen(app_path, port)
    else:
        _run_source(app_path, port)


if __name__ == "__main__":
    main()
