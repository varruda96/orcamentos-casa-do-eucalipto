import os
import shutil
import socket
import subprocess
import sys
import time
import webbrowser

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
PORT = 8501
URL = f"http://localhost:{PORT}"


def porta_ativa(port):
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.3)
        return s.connect_ex(("127.0.0.1", port)) == 0


def encontrar_navegador_app():
    candidatos = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Google\Chrome\Application\chrome.exe"),
    ]
    for path in candidatos:
        if os.path.exists(path):
            return path
    return shutil.which("msedge") or shutil.which("chrome")


def iniciar():
    if not porta_ativa(PORT):
        python_exe = sys.executable
        if python_exe.lower().endswith("pythonw.exe"):
            py_cli = python_exe[:-11] + "python.exe"
            if os.path.exists(py_cli):
                python_exe = py_cli

        creation_flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
        subprocess.Popen(
            [
                python_exe,
                "-m",
                "streamlit",
                "run",
                os.path.join(BASE_DIR, "app_orcamentos.py"),
                "--server.port",
                str(PORT),
                "--server.headless",
                "true",
                "--browser.gatherUsageStats",
                "false",
            ],
            cwd=BASE_DIR,
            creationflags=creation_flags,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )

        for _ in range(50):
            if porta_ativa(PORT):
                break
            time.sleep(0.25)

    browser = encontrar_navegador_app()
    if browser:
        profile_dir = os.path.join(BASE_DIR, ".app_profile")
        os.makedirs(profile_dir, exist_ok=True)
        subprocess.Popen(
            [
                browser,
                f"--app={URL}",
                f"--user-data-dir={profile_dir}",
                "--window-size=1320,860",
            ],
            cwd=BASE_DIR,
        )
    else:
        webbrowser.open(URL)


if __name__ == "__main__":
    iniciar()
