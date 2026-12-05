"""
Desktop entry point for Purchase Bill AI Agent.

Starts Streamlit, keeps a console window open for debugging, and opens the
default browser automatically.
"""

from __future__ import annotations

import os
import sys
import threading
import time
import webbrowser


def _resource_dir() -> str:
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


def _app_home() -> str:
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def _open_browser(url: str, delay_sec: float = 2.5) -> None:
    time.sleep(delay_sec)
    try:
        webbrowser.open(url)
    except Exception as exc:
        print(f"Could not open browser automatically: {exc}")
        print(f"Open this URL manually: {url}")


def main() -> None:
    home = _app_home()
    os.chdir(home)

    # Keep console logs useful while we are still testing the Windows build.
    os.environ.setdefault("STREAMLIT_BROWSER_GATHER_USAGE_STATS", "false")
    os.environ.setdefault("STREAMLIT_SERVER_HEADLESS", "true")
    os.environ.setdefault("STREAMLIT_GLOBAL_DEVELOPMENT_MODE", "false")

    app_path = os.path.join(_resource_dir(), "app.py")
    if not os.path.isfile(app_path):
        print(f"ERROR: app.py not found at: {app_path}")
        input("Press Enter to exit...")
        sys.exit(1)

    port = os.getenv("PURCHASE_BILL_PORT", "8501").strip() or "8501"
    url = f"http://127.0.0.1:{port}"

    print("=" * 60)
    print(" Purchase Bill AI Agent")
    print("=" * 60)
    print(f" App folder : {home}")
    print(f" Opening    : {url}")
    print(" Keep this window open while using the app.")
    print(" Close this window to stop the application.")
    print("=" * 60)

    threading.Thread(target=_open_browser, args=(url,), daemon=True).start()

    from streamlit.web import cli as stcli

    sys.argv = [
        "streamlit",
        "run",
        app_path,
        f"--server.port={port}",
        "--server.address=127.0.0.1",
        "--server.headless=true",
        "--browser.gatherUsageStats=false",
        "--global.developmentMode=false",
        "--server.fileWatcherType=none",
    ]
    sys.exit(stcli.main())


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nStopped.")
    except Exception as exc:
        print(f"\nFatal error: {exc}")
        input("Press Enter to exit...")
        sys.exit(1)
