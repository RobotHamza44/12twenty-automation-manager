from __future__ import annotations

import sys
import traceback
from pathlib import Path

APP_DIR = Path(__file__).resolve().parent
LOG_DIR = APP_DIR / "run_logs"


def show_error(message: str) -> None:
    try:
        import tkinter as tk
        from tkinter import messagebox

        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("12twenty Automation Manager", message)
        root.destroy()
    except Exception:
        pass


try:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    if str(APP_DIR) not in sys.path:
        sys.path.insert(0, str(APP_DIR))

    from app import main

    main()
except Exception:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    log_path = LOG_DIR / "launcher_error.log"
    with log_path.open("a", encoding="utf-8", errors="replace") as f:
        f.write("\n" + "=" * 80 + "\n")
        traceback.print_exc(file=f)

    show_error(f"Could not start 12twenty Automation Manager.\n\nDetails were written to:\n{log_path}")
