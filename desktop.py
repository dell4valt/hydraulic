"""Локальное окно Hydraulic для Windows и macOS."""

from contextlib import contextmanager
from hashlib import sha256
from http.client import HTTPConnection, HTTPException
import os
from pathlib import Path
import socket
import subprocess
import sys
import time

ROOT = Path(__file__).resolve().parent
HOST = "127.0.0.1"


def serve(port: int):
    if getattr(sys, "frozen", False):
        # PyInstaller задаёт временный MPLCONFIGDIR даже для сборок onedir.
        # Пути к встроенным шрифтам стабильны в пределах одной установки.
        cache = (Path(os.environ["LOCALAPPDATA"]) if sys.platform == "win32"
                 else Path.home() / "Library" / "Caches")
        installation = sha256(os.fsencode(ROOT)).hexdigest()[:16]
        os.environ["MPLCONFIGDIR"] = str(cache / "Hydraulic" / installation / "matplotlib")

    from streamlit.web import cli

    cli.main(args=[
        "run", str(ROOT / "streamlit_app.py"),
        f"--server.address={HOST}", f"--server.port={port}",
        "--server.headless=true", "--server.fileWatcherType=none",
        "--browser.gatherUsageStats=false", "--global.developmentMode=false",
    ])


@contextmanager
def local_server():
    with socket.socket() as sock:
        sock.bind((HOST, 0))
        port = sock.getsockname()[1]
    command = [sys.executable]
    if not getattr(sys, "frozen", False):
        command.append(str(ROOT / "desktop.py"))
    process = subprocess.Popen([*command, "--serve", str(port)], cwd=ROOT)
    try:
        deadline = time.monotonic() + 60
        while time.monotonic() < deadline:
            if process.poll() is not None:
                raise RuntimeError(f"Сервер Hydraulic завершился с кодом {process.returncode}")
            connection = HTTPConnection(HOST, port, timeout=1)
            try:
                connection.request("GET", "/_stcore/health")
                response = connection.getresponse()
                if response.status == 200 and response.read() == b"ok":
                    break
            except (OSError, HTTPException):
                pass
            finally:
                connection.close()
            time.sleep(0.1)
        else:
            raise TimeoutError("Сервер Hydraulic не ответил за минуту")
        yield f"http://{HOST}:{port}"
    finally:
        process.terminate()
        try:
            process.wait(timeout=5)
        except subprocess.TimeoutExpired:
            process.kill()
            process.wait()


def main():
    import webview

    icon = ROOT / "hydraulic" / "ui" / "brand" / ("Hydraulic.ico" if sys.platform == "win32" else "Hydraulic.icns")
    webview.settings["ALLOW_DOWNLOADS"] = True
    with local_server() as url:
        webview.create_window("Hydraulic", url, width=1280, height=850, min_size=(760, 520),
                              confirm_close=True)
        webview.start(icon=str(icon), localization={
            "global.quitConfirmation": "Закрыть Hydraulic? Несохранённые изменения будут потеряны.",
            "global.quit": "Закрыть", "global.cancel": "Отмена",
        })


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--serve":
        serve(int(sys.argv[2]))
    else:
        main()
