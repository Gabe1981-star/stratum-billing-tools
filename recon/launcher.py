"""
Stratum Billings Recon Tool – standalone launcher.
Runs Streamlit in-process and opens the browser once the server is ready.
"""
import os
import sys
import time
import socket
import threading
import webbrowser


def find_free_port(preferred=8501):
    for port in range(preferred, preferred + 20):
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(('127.0.0.1', port)) != 0:
                return port
    return preferred


def wait_and_open_browser(port, timeout=30):
    deadline = time.time() + timeout
    while time.time() < deadline:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            if s.connect_ex(('127.0.0.1', port)) == 0:
                webbrowser.open(f'http://localhost:{port}')
                return
        time.sleep(0.4)
    # Fallback: open anyway
    webbrowser.open(f'http://localhost:{port}')


def resource_path(relative):
    base = getattr(sys, '_MEIPASS', os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relative)


if __name__ == '__main__':
    # Must be set before any streamlit import – prevents the frozen-exe
    # path from triggering dev mode, which blocks server.port config.
    os.environ['STREAMLIT_GLOBAL_DEVELOPMENT_MODE'] = 'false'

    port = find_free_port(8501)
    app_path = resource_path('recon_app.py')

    # Open the browser once Streamlit is ready (runs in background thread)
    t = threading.Thread(target=wait_and_open_browser, args=(port,), daemon=True)
    t.start()

    # Point sys.argv at our app so Streamlit's CLI picks it up
    sys.argv = [
        'streamlit', 'run', app_path,
        '--global.developmentMode=false',
        f'--server.port={port}',
        '--server.headless=true',
        '--browser.gatherUsageStats=false',
        '--server.fileWatcherType=none',
    ]

    # Run Streamlit in-process (blocks until the server exits)
    from streamlit.web import cli as stcli
    stcli.main(standalone_mode=True)
