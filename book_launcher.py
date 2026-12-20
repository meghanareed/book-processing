"""
Book Tools Launcher v2.1
-------------------------
Single window that runs all reading-workflow scripts with configurable settings
and the ability to stop running processes.
"""

from __future__ import annotations

import glob
import json
import os
import shutil
import subprocess
import sys
import threading
import tkinter as tk
import webbrowser
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
# SCRIPT_DIR holds the code (and launcher_config.json); DATA_DIR holds the
# spreadsheets and logs.  They are the same folder in the old layout and
# separate once the code is cloned out of OneDrive.
SCRIPT_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(r"C:\Users\megha\OneDrive\Documents\Reading")

# Default folders books.py works with.  These must match the fallbacks in
# books.py so the Settings dialog shows what the script would actually use.
DATA_ROOTS = {
    "incoming":    Path(r"C:\Users\megha\OneDrive\Pictures\Samsung Gallery\DCIM\Books"),
    "sync_source": Path(r"C:\Users\megha\OneDrive\Pictures\Samsung Gallery\DCIM\Books 2.0"),
    "data":        DATA_DIR,
}

CONFIG_FILE = SCRIPT_DIR / "launcher_config.json"

TOOLS = [
    {
        "label": "Process Screenshots",
        "subtitle": "Run books.py — extract titles from screenshots",
        "script": "books.py",
        "packages": ["openai", "pandas", "openpyxl", "pillow"],
        "post_install": [],
    },
    {
        "label": "Update Amazon Owned",
        "subtitle": "Run amazon_owned_books.py — mark owned books",
        "script": "amazon_owned_books.py",
        "packages": ["playwright", "pandas", "openpyxl"],
        "post_install": [[sys.executable, "-m", "playwright", "install", "chromium"]],
    },
    {
        "label": "Push to StoryGraph",
        "subtitle": "Run storygraph_to_read.py — add to to-read list",
        "script": "storygraph_to_read.py",
        "packages": ["pandas", "openpyxl", "playwright"],
        "post_install": [[sys.executable, "-m", "playwright", "install", "chromium"]],
        # Set force_console: True here to get a separate console window back
        # instead of streaming into the Output Log panel.
    },
    {
        "label": "Sync Read from StoryGraph",
        "subtitle": "Run storygraph_read_sync.py — mark books read on SG as Read",
        "script": "storygraph_read_sync.py",
        "packages": ["pandas", "openpyxl", "playwright"],
        "post_install": [[sys.executable, "-m", "playwright", "install", "chromium"]],
    },
]

SELECTOR_HTML = "my-book-selector.html"
APPLY_SCRIPT = "apply_reading_log.py"

# Default settings
DEFAULT_CONFIG = {
    "books_py": {
        "openai_api_key": "",
        # Optional. Without one, Google Books lookups share a small anonymous
        # daily quota with every other unauthenticated caller and start
        # answering HTTP 429 for every book once it runs out.
        "google_api_key": "",
        "model": "gpt-4o-mini",
        "max_workers": 4,
        "confidence_threshold": 0.75,
        "test_mode": False,
        "test_limit": 10,
        "enable_metadata_enrichment": True,
        "enable_asin_lookup": True,
        # OpenAI retry/backoff, read by books.py
        "retry_max_attempts": 6,
        "retry_base_seconds": 5.0,
        "retry_max_sleep": 60.0,
        # Folders books.py reads and writes.  Kept here so Reset to Defaults
        # restores them alongside everything else.
        "incoming_folder": str(DATA_ROOTS["incoming"]),
        "sync_source_folder": str(DATA_ROOTS["sync_source"]),
        "data_folder": str(DATA_ROOTS["data"]),
    },
    "amazon_owned_books": {
        "start_page": 1,
        "max_pages": 0,  # 0 = all pages
        # Pacing that got a full run through without Amazon's "Sorry,
        # something went wrong" page.  Raise page_load_wait if it returns.
        "page_load_wait": 7.0,    # seconds after each page (plus 0-4s random jitter)
        "page_retries": 4,        # tries per page on an error/empty page
        "retry_backoff": 20,      # seconds; waits 1x, 2x, 3x this between tries
        "batch_cooldown": 180,    # seconds to rest before resuming after an error stop
    },
    "storygraph": {
        "max_books": 0,  # 0 = all books
        "skip_if_processed_within_days": 30,  # 0 = no cooldown
        "retry_failed_after_days": 30,        # 0 = retry failures immediately
        "removals_only": False,               # skip pending adds, do removals only
        "save_every_n_books": 25,             # books between spreadsheet saves
        "username": "meghanareed",            # for the read-shelf sync URL
        "read_sync_max_scrolls": 500,         # runaway guard on the read shelf
        "browser_channel": "chrome",          # Playwright channel for the shelf
        "read_sync_scroll_wait_ms": 4000,     # pause between shelf scrolls
        "read_sync_quiet_rounds": 3,          # stop after N scrolls add nothing
    },
    "reenrich": {
        "min_age_days": 180,      # 0 = ignore how recently a row was enriched
        "skip_threshold": 0.70,   # skip rows already this complete
        "skip_decided": True,     # leave Read/Ignored/Removed books alone
        "skip_read": True,        # leave rows whose Read column is Yes alone
        "recategorize": True,     # re-grade LengthCategory from PageCount
    },
}

# Global process tracking
RUNNING_PROCESSES: dict[str, subprocess.Popen] = {}
PROCESS_LOCK = threading.Lock()


# --------------------------------------------------------------------------- #
# Settings Management
# --------------------------------------------------------------------------- #
def load_config() -> dict:
    if CONFIG_FILE.exists():
        try:
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass
    return DEFAULT_CONFIG.copy()


def save_config(config: dict) -> None:
    """Save config to JSON file with error handling."""
    try:
        # Ensure parent directory exists
        CONFIG_FILE.parent.mkdir(parents=True, exist_ok=True)
        CONFIG_FILE.write_text(json.dumps(config, indent=2), encoding="utf-8")
        print(f"Config saved to: {CONFIG_FILE}")
    except Exception as e:
        print(f"ERROR saving config: {e}")
        raise


# --------------------------------------------------------------------------- #
# Process Management
# --------------------------------------------------------------------------- #
def track_process(name: str, proc: subprocess.Popen) -> None:
    """Add a process to the tracking dict."""
    with PROCESS_LOCK:
        RUNNING_PROCESSES[name] = proc


def untrack_process(name: str) -> None:
    """Remove a process from tracking."""
    with PROCESS_LOCK:
        RUNNING_PROCESSES.pop(name, None)


def stop_all_processes() -> None:
    """Kill all tracked processes."""
    with PROCESS_LOCK:
        if not RUNNING_PROCESSES:
            messagebox.showinfo("No Running Scripts", "No scripts are currently running.")
            return
        
        count = len(RUNNING_PROCESSES)
        script_names = ", ".join(RUNNING_PROCESSES.keys())
        
        if not messagebox.askyesno(
            "Stop All Scripts",
            f"Stop {count} running script(s)?\n\n{script_names}\n\nThis will terminate them immediately."
        ):
            return
        
        stopped = 0
        for name, proc in list(RUNNING_PROCESSES.items()):
            try:
                proc.terminate()
                proc.wait(timeout=2)
                stopped += 1
            except Exception:
                try:
                    proc.kill()
                    stopped += 1
                except Exception:
                    pass
        
        RUNNING_PROCESSES.clear()
        messagebox.showinfo("Scripts Stopped", f"Stopped {stopped} script(s).")


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def find_python() -> str:
    venv = SCRIPT_DIR / "venv" / "Scripts" / "python.exe"
    if venv.exists():
        return str(venv)
    if shutil.which("py"):
        return "py"
    if shutil.which("python"):
        return "python"
    return sys.executable


def build_runner_command(tool: dict, config: dict) -> str:
    py = find_python()
    script_path = SCRIPT_DIR / tool["script"]
    packages = " ".join(tool["packages"])

    pieces = []
    
    # Set environment variables for books.py
    if tool["script"] == "books.py" and config.get("books_py", {}).get("openai_api_key"):
        api_key = config["books_py"]["openai_api_key"]
        pieces.append(f'set OPENAI_API_KEY={api_key}')
    
    # Force unbuffered output so console shows progress in real-time
    pieces.append('set PYTHONUNBUFFERED=1')
    pieces.append('set PYTHONIOENCODING=utf-8')
    pieces.append('chcp 65001 >nul')
    
    pieces.extend([
        f'cd /d "{SCRIPT_DIR}"',
        f'echo ============================================================',
        f'echo  {tool["label"]}',
        f'echo ============================================================',
        f'"{py}" -m pip install --upgrade pip',
        f'"{py}" -m pip install {packages}',
    ])
    
    for extra in tool["post_install"]:
        pieces.append(" ".join(f'"{p}"' if " " in p else p for p in extra))
    
    # Run with -u flag for unbuffered output
    pieces.append(f'"{py}" -u "{script_path}"')
    pieces.append("echo.")
    pieces.append("echo Finished. Press any key to close...")
    pieces.append("pause >nul")
    return " && ".join(pieces)


def launch_in_console(tool: dict, config: dict, status_label: tk.Label) -> None:
    script_path = SCRIPT_DIR / tool["script"]
    if not script_path.exists():
        messagebox.showerror(
            "Script not found",
            f"Couldn't find:\n{script_path}\n\nMake sure the launcher lives in the "
            f"same folder as your scripts.",
        )
        return
    
    script_name = tool["script"]
    
    # Check if already running
    with PROCESS_LOCK:
        if script_name in RUNNING_PROCESSES:
            messagebox.showwarning(
                "Already Running",
                f"{tool['label']} is already running.\n\nUse 'Stop All Scripts' to terminate it."
            )
            return
    
    cmd = build_runner_command(tool, config)
    
    # Launch and track the process
    proc = subprocess.Popen(
        f'start "{tool["label"]}" cmd /k {cmd}',
        shell=True,
        cwd=str(SCRIPT_DIR),
    )
    
    track_process(script_name, proc)
    update_status_label(status_label)
    
    # Monitor process in background thread
    def monitor():
        proc.wait()
        untrack_process(script_name)
        update_status_label(status_label)
    
    threading.Thread(target=monitor, daemon=True).start()


def update_status_label(status_label: tk.Label) -> None:
    """Update the status label showing running scripts."""
    with PROCESS_LOCK:
        count = len(RUNNING_PROCESSES)
        if count == 0:
            status_label.config(text="No scripts running")
        elif count == 1:
            name = list(RUNNING_PROCESSES.keys())[0]
            status_label.config(text=f"Running: {name}")
        else:
            status_label.config(text=f"Running: {count} scripts")


def open_selector() -> None:
    webbrowser.open("https://meghanareed.github.io/my-book-selector/")


def open_folder() -> None:
    # "Open Reading Folder" means the data folder (spreadsheets, logs), which is
    # no longer where the code lives.  Fall back to SCRIPT_DIR if it's missing.
    target = DATA_DIR if DATA_DIR.exists() else SCRIPT_DIR
    if sys.platform.startswith("win"):
        os.startfile(target)  # noqa: SIM115
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(target)])
    else:
        subprocess.Popen(["xdg-open", str(target)])


def apply_decisions(status_var: tk.StringVar, log_widget: tk.Text, config: dict) -> None:
    apply_path = SCRIPT_DIR / APPLY_SCRIPT
    if not apply_path.exists():
        messagebox.showerror(
            "apply_reading_log.py not found",
            f"Expected:\n{apply_path}",
        )
        return

    downloads = Path.home() / "Downloads"
    initial_dir = str(downloads) if downloads.exists() else str(SCRIPT_DIR)
    json_path = filedialog.askopenfilename(
        title="Pick the selector's reading log (Excel) or decisions JSON",
        initialdir=initial_dir,
        filetypes=[("Selector exports", "*.xlsx *.json"),
                   ("Excel files", "*.xlsx"), ("JSON files", "*.json"),
                   ("All files", "*.*")],
    )
    if not json_path:
        return

    py = find_python()

    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"
    # Encode child stdout as UTF-8; the Windows default (cp1252) cannot
    # represent the ✓ ✗ → ─ characters the scripts log.
    env["PYTHONIOENCODING"] = "utf-8"

    def worker() -> None:
        status_var.set("Applying decisions…")
        log_widget.configure(state="normal")
        log_widget.delete("1.0", tk.END)
        try:
            returncode = _stream_into_log(
                [py, "-u", str(apply_path), json_path], log_widget, env,
            )
            if returncode == 0:
                status_var.set("Decisions applied [OK]")
            else:
                status_var.set(f"Failed (exit {returncode})")
        except Exception as exc:  # noqa: BLE001
            log_widget.insert(tk.END, f"\nERROR: {exc}\n")
            status_var.set("Failed")
        finally:
            log_widget.configure(state="disabled")

    threading.Thread(target=worker, daemon=True).start()


def _stream_into_log(cmd: list[str], log_widget: tk.Text, env: dict,
                     on_proc=None) -> int:
    """Run cmd, streaming merged stdout/stderr into log_widget line by line.

    Returns the exit code.  stdin is DEVNULL because under pythonw there is no
    console: a stray input() should fail fast rather than block forever.
    """
    proc = subprocess.Popen(
        cmd,
        cwd=str(SCRIPT_DIR),
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        stdin=subprocess.DEVNULL,
        text=True,
        # Decode as UTF-8 rather than the Windows locale codepage: the scripts
        # log ✓ ✗ → ─, none of which exist in cp1252.  errors="replace" keeps a
        # stray byte from killing the whole run.
        encoding="utf-8",
        errors="replace",
        bufsize=1,
        env=env,
    )
    if on_proc:
        on_proc(proc)

    assert proc.stdout is not None
    for line in proc.stdout:
        log_widget.insert(tk.END, line)
        log_widget.see(tk.END)
        log_widget.update_idletasks()   # keep UI responsive while lines stream in

    proc.wait()
    return proc.returncode


def launch_in_panel(tool: dict, config: dict, status_var: tk.StringVar,
                    log_widget: tk.Text, status_label: tk.Label) -> None:
    """Run a tool with its output streamed into the Output Log panel.

    Does the same work as launch_in_console() — install dependencies, then run
    the script — but pipes everything into the GUI instead of opening a
    separate console window.  Set "force_console": True on a tool in TOOLS to
    get the old console behaviour back for that one tool.
    """
    script_name = tool["script"]
    script_path = SCRIPT_DIR / script_name
    if not script_path.exists():
        messagebox.showerror(
            "Script not found",
            f"Couldn't find:\n{script_path}\n\nMake sure the launcher lives in the "
            f"same folder as your scripts.",
        )
        return

    with PROCESS_LOCK:
        if script_name in RUNNING_PROCESSES:
            messagebox.showwarning(
                "Already Running",
                f"{tool['label']} is already running.\n\n"
                f"Use 'Stop All Scripts' to terminate it.",
            )
            return

    py  = find_python()
    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"
    # Encode child stdout as UTF-8; the Windows default (cp1252) cannot
    # represent the ✓ ✗ → ─ characters the scripts log.
    env["PYTHONIOENCODING"] = "utf-8"

    api_key = config.get("books_py", {}).get("openai_api_key", "")
    if api_key:
        env["OPENAI_API_KEY"] = api_key

    def emit(text: str) -> None:
        log_widget.insert(tk.END, text)
        log_widget.see(tk.END)
        log_widget.update_idletasks()

    def worker() -> None:
        track_process(script_name, None)   # placeholder so the status label updates
        update_status_label(status_label)

        log_widget.configure(state="normal")
        log_widget.delete("1.0", tk.END)
        emit(f">> {tool['label']}\n{'=' * 50}\n")
        status_var.set(f"{tool['label']} running…")

        try:
            if tool["packages"]:
                emit(f"[setup] Checking packages: {' '.join(tool['packages'])}\n")
                _stream_into_log(
                    [py, "-m", "pip", "install", "--quiet", *tool["packages"]],
                    log_widget, env,
                )

            for extra in tool["post_install"]:
                # These entries embed sys.executable, which is pythonw.exe when
                # started from Launcher.bat — use the interpreter we resolved.
                cmd = [py if p == sys.executable else p for p in extra]
                emit(f"[setup] {' '.join(cmd[1:])}\n")
                _stream_into_log(cmd, log_widget, env)

            emit(f"{'=' * 50}\n")

            def _track(p):
                track_process(script_name, p)
                update_status_label(status_label)

            code = _stream_into_log(
                [py, "-u", str(script_path)], log_widget, env, on_proc=_track,
            )
            status_var.set(
                f"{tool['label']} finished [OK]" if code == 0
                else f"{tool['label']} failed (exit {code})"
            )
            emit(f"\n{'=' * 50}\nDone\n")

        except Exception as exc:
            emit(f"\nERROR: {exc}\n")
            status_var.set(f"{tool['label']} — error")
        finally:
            log_widget.configure(state="disabled")
            untrack_process(script_name)
            update_status_label(status_label)

    threading.Thread(target=worker, daemon=True).start()


def run_piped(label: str, script: str, args: list[str],
              status_var: tk.StringVar, log_widget: tk.Text,
              status_label: tk.Label, config: dict) -> None:
    """
    Run a Python script and pipe its stdout/stderr directly into the
    launcher's log widget — same mechanism as apply_decisions.
    Also sets OPENAI_API_KEY from config if present.
    """
    script_path = SCRIPT_DIR / script
    if not script_path.exists():
        messagebox.showerror("Script not found", f"Expected:\n{script_path}")
        return

    py  = find_python()
    env = os.environ.copy()
    env["PYTHONUNBUFFERED"] = "1"
    # Encode child stdout as UTF-8; the Windows default (cp1252) cannot
    # represent the ✓ ✗ → ─ characters the scripts log.
    env["PYTHONIOENCODING"] = "utf-8"

    # Inject API key if stored in config
    api_key = config.get("books_py", {}).get("openai_api_key", "")
    if api_key:
        env["OPENAI_API_KEY"] = api_key

    def worker() -> None:
        track_process(script, None)  # placeholder so status label updates
        update_status_label(status_label)

        log_widget.configure(state="normal")
        log_widget.delete("1.0", tk.END)
        log_widget.insert(tk.END, f">> {label}\n{'='*50}\n")
        log_widget.see(tk.END)

        try:
            def _track(p):
                track_process(script, p)
                update_status_label(status_label)

            returncode = _stream_into_log(
                [py, "-u", str(script_path)] + args, log_widget, env,
                on_proc=_track,
            )
            status_var.set(
                f"{label} finished [OK]" if returncode == 0
                else f"{label} failed (exit {returncode})"
            )
            log_widget.insert(tk.END, f"\n{'='*50}\nDone\n")

        except Exception as exc:
            log_widget.insert(tk.END, f"\nERROR: {exc}\n")
            status_var.set(f"{label} — error")
        finally:
            log_widget.configure(state="disabled")
            untrack_process(script)
            update_status_label(status_label)

    threading.Thread(target=worker, daemon=True).start()
class SettingsDialog(tk.Toplevel):
    def __init__(self, parent, config: dict):
        super().__init__(parent)
        self.title("Settings")
        self.minsize(700, 560)
        self.config = config.copy()
        self.result = None
        
        self.build_ui()
        self.center_window()
        self.transient(parent)
        self.grab_set()
    
    def center_window(self):
        """Size the dialog to whatever the tallest tab needs, then centre it.

        Sizing from the content rather than a hardcoded geometry means adding
        settings rows can't push the Save/Cancel row out of view again.  The
        result is clamped so the dialog still fits on screen.
        """
        self.update_idletasks()

        # A canvas has no natural size, so ask each one for the height its
        # contents want. The clamp below still applies — the difference is that
        # overflow now scrolls instead of being cut off.
        for canvas, inner in getattr(self, "_scroll_panes", []):
            canvas.configure(width=inner.winfo_reqwidth(),
                             height=inner.winfo_reqheight())
        self.update_idletasks()

        width  = max(self.winfo_reqwidth(),  self.winfo_width())
        height = max(self.winfo_reqheight(), self.winfo_height())
        width  = min(width,  self.winfo_screenwidth()  - 100)
        height = min(height, self.winfo_screenheight() - 100)

        x = (self.winfo_screenwidth()  // 2) - (width  // 2)
        y = (self.winfo_screenheight() // 2) - (height // 2)
        self.geometry(f"{width}x{height}+{x}+{max(y, 0)}")
    
    def _scroll_tab(self, notebook, label):
        """Add a notebook tab whose contents scroll.

        center_window clamps the dialog to the screen, so on a short display a
        tab taller than that simply had its last rows rendered past the bottom
        edge with no way to reach them — which is how a settings field can exist,
        save correctly, and still be invisible. Sizing the dialog to its content
        only works while the content fits.
        """
        outer = ttk.Frame(notebook)
        notebook.add(outer, text=label)

        canvas = tk.Canvas(outer, highlightthickness=0, borderwidth=0)
        vbar = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vbar.set)
        vbar.pack(side="right", fill="y")
        canvas.pack(side="left", fill="both", expand=True)

        inner = ttk.Frame(canvas, padding=10)
        window = canvas.create_window((0, 0), window=inner, anchor="nw")

        inner.bind("<Configure>",
                   lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        # Without this the inner frame keeps its requested width and the
        # columnconfigure(1, weight=1) in each builder has nothing to expand into.
        canvas.bind("<Configure>",
                    lambda e: canvas.itemconfigure(window, width=e.width))

        def _wheel(event):
            canvas.yview_scroll(int(-event.delta / 120), "units")
        canvas.bind("<Enter>", lambda e: canvas.bind_all("<MouseWheel>", _wheel))
        canvas.bind("<Leave>", lambda e: canvas.unbind_all("<MouseWheel>"))

        self._scroll_panes.append((canvas, inner))
        return inner

    def build_ui(self):
        self._scroll_panes = []
        # The button row is packed against the bottom FIRST so it always keeps
        # its space.  Packing the notebook first lets its expand=True claim
        # everything and push Save/Cancel off the bottom of a short window.
        btn_frame = ttk.Frame(self)
        btn_frame.pack(side="bottom", fill="x", padx=10, pady=10)

        ttk.Button(btn_frame, text="Save", command=self.save).pack(side="right", padx=5)
        ttk.Button(btn_frame, text="Cancel", command=self.cancel).pack(side="right")
        ttk.Button(btn_frame, text="Reset to Defaults", command=self.reset_defaults).pack(side="left")

        # Notebook for tabs
        notebook = ttk.Notebook(self)
        notebook.pack(side="top", fill="both", expand=True, padx=10, pady=(10, 0))

        self.build_books_settings(self._scroll_tab(notebook, "📸 Books.py"))
        self.build_amazon_settings(self._scroll_tab(notebook, "📦 Amazon"))
        self.build_storygraph_settings(self._scroll_tab(notebook, "📚 StoryGraph"))
        self.build_reenrich_settings(self._scroll_tab(notebook, "🔁 Re-enrich"))
        
    def build_books_settings(self, parent):
        self.books_vars = {}
        
        # API Key
        ttk.Label(parent, text="OpenAI API Key:", font=("", 9, "bold")).grid(row=0, column=0, sticky="w", pady=5)
        self.books_vars["openai_api_key"] = tk.StringVar(value=self.config.get("books_py", {}).get("openai_api_key", ""))
        api_entry = ttk.Entry(parent, textvariable=self.books_vars["openai_api_key"], width=50, show="*")
        api_entry.grid(row=0, column=1, sticky="ew", pady=5)
        
        # Model
        ttk.Label(parent, text="Model:", font=("", 9, "bold")).grid(row=1, column=0, sticky="w", pady=5)
        self.books_vars["model"] = tk.StringVar(value=self.config.get("books_py", {}).get("model", "gpt-4o-mini"))
        model_combo = ttk.Combobox(parent, textvariable=self.books_vars["model"], 
                                    values=["gpt-4o-mini", "gpt-4o", "gpt-4-turbo", "gpt-3.5-turbo"])
        model_combo.grid(row=1, column=1, sticky="w", pady=5)
        
        # Max Workers
        ttk.Label(parent, text="Max Workers (threads):", font=("", 9, "bold")).grid(row=2, column=0, sticky="w", pady=5)
        self.books_vars["max_workers"] = tk.IntVar(value=self.config.get("books_py", {}).get("max_workers", 4))
        ttk.Spinbox(parent, from_=1, to=16, textvariable=self.books_vars["max_workers"], width=10).grid(row=2, column=1, sticky="w", pady=5)
        
        # Confidence Threshold
        ttk.Label(parent, text="Confidence Threshold:", font=("", 9, "bold")).grid(row=3, column=0, sticky="w", pady=5)
        self.books_vars["confidence_threshold"] = tk.DoubleVar(value=self.config.get("books_py", {}).get("confidence_threshold", 0.75))
        ttk.Spinbox(parent, from_=0.0, to=1.0, increment=0.05, textvariable=self.books_vars["confidence_threshold"], width=10).grid(row=3, column=1, sticky="w", pady=5)
        
        # Test Mode
        ttk.Label(parent, text="Test Mode:", font=("", 9, "bold")).grid(row=4, column=0, sticky="w", pady=5)
        self.books_vars["test_mode"] = tk.BooleanVar(value=self.config.get("books_py", {}).get("test_mode", False))
        ttk.Checkbutton(parent, text="Enable (processes only test_limit images)", 
                       variable=self.books_vars["test_mode"]).grid(row=4, column=1, sticky="w", pady=5)
        
        # Test Limit
        ttk.Label(parent, text="Test Limit (when test mode on):", font=("", 9, "bold")).grid(row=5, column=0, sticky="w", pady=5)
        self.books_vars["test_limit"] = tk.IntVar(value=self.config.get("books_py", {}).get("test_limit", 10))
        ttk.Spinbox(parent, from_=1, to=100, textvariable=self.books_vars["test_limit"], width=10).grid(row=5, column=1, sticky="w", pady=5)
        
        # Metadata Enrichment
        ttk.Label(parent, text="Metadata Enrichment:", font=("", 9, "bold")).grid(row=6, column=0, sticky="w", pady=5)
        self.books_vars["enable_metadata_enrichment"] = tk.BooleanVar(value=self.config.get("books_py", {}).get("enable_metadata_enrichment", True))
        ttk.Checkbutton(parent, text="Enable", variable=self.books_vars["enable_metadata_enrichment"]).grid(row=6, column=1, sticky="w", pady=5)
        
        # ASIN Lookup
        self.books_vars["enable_asin_lookup"] = tk.BooleanVar(value=self.config.get("books_py", {}).get("enable_asin_lookup", True))
        ttk.Checkbutton(parent, text="Enable ASIN Lookup", variable=self.books_vars["enable_asin_lookup"]).grid(row=7, column=1, sticky="w", pady=2)

        # --- OpenAI retries --------------------------------------------------
        ttk.Separator(parent, orient="horizontal").grid(
            row=8, column=0, columnspan=3, sticky="ew", pady=(12, 6))
        ttk.Label(parent, text="OpenAI retries", font=("", 9, "bold")).grid(
            row=9, column=0, sticky="w")

        retry_fields = [
            ("retry_max_attempts", "Max attempts:", 1, 20, 1,
             "Tries per image before it is deferred to the next run"),
            ("retry_base_seconds", "Backoff base:", 0.5, 60.0, 0.5,
             "Seconds; doubles each attempt"),
            ("retry_max_sleep", "Backoff cap:", 1.0, 600.0, 5.0,
             "Seconds; the longest one wait can get"),
        ]
        for offset, (key, label, lo, hi, step, hint) in enumerate(retry_fields):
            row = 10 + (offset * 2)
            ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=(5, 0))
            default = DEFAULT_CONFIG["books_py"][key]
            var = (tk.IntVar if isinstance(default, int) else tk.DoubleVar)(
                value=self.config.get("books_py", {}).get(key, default))
            self.books_vars[key] = var
            ttk.Spinbox(parent, from_=lo, to=hi, increment=step,
                        textvariable=var, width=10).grid(
                row=row, column=1, sticky="w", pady=(5, 0))
            ttk.Label(parent, text=hint, font=("", 8), foreground="gray").grid(
                row=row + 1, column=1, columnspan=2, sticky="w")

        # --- Folders ---------------------------------------------------------
        ttk.Separator(parent, orient="horizontal").grid(
            row=16, column=0, columnspan=3, sticky="ew", pady=(12, 6))
        ttk.Label(parent, text="Folders", font=("", 9, "bold")).grid(
            row=17, column=0, sticky="w")

        folder_fields = [
            ("incoming_folder", "Incoming (screenshots):",
             DEFAULT_CONFIG["books_py"]["incoming_folder"],
             "Scanned top level only, not subfolders"),
            ("sync_source_folder", "Sync source:",
             DEFAULT_CONFIG["books_py"]["sync_source_folder"],
             "Scanned recursively; new files copied to Incoming"),
            ("data_folder", "Data (spreadsheet + logs):",
             DEFAULT_CONFIG["books_py"]["data_folder"],
             "Must match the folder the other tools use"),
        ]

        for offset, (key, label, default, hint) in enumerate(folder_fields):
            row = 18 + (offset * 2)
            ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=(5, 0))

            var = tk.StringVar(value=self.config.get("books_py", {}).get(key, default))
            self.books_vars[key] = var
            ttk.Entry(parent, textvariable=var, width=50).grid(
                row=row, column=1, sticky="ew", pady=(5, 0))

            def browse(v=var, t=label):
                chosen = filedialog.askdirectory(
                    title=t, initialdir=v.get() or str(SCRIPT_DIR), parent=self)
                if chosen:
                    v.set(str(Path(chosen)))

            ttk.Button(parent, text="Browse…", command=browse, width=9).grid(
                row=row, column=2, sticky="w", padx=5, pady=(5, 0))
            ttk.Label(parent, text=hint, font=("", 8), foreground="gray").grid(
                row=row + 1, column=1, sticky="w")

        ttk.Separator(parent, orient="horizontal").grid(
            row=24, column=0, columnspan=3, sticky="ew", pady=(12, 6))
        ttk.Label(parent, text="Google Books API Key (optional):",
                  font=("", 9, "bold")).grid(row=25, column=0, sticky="w", pady=5)
        self.books_vars["google_api_key"] = tk.StringVar(
            value=self.config.get("books_py", {}).get("google_api_key", ""))
        ttk.Entry(parent, textvariable=self.books_vars["google_api_key"],
                  width=50, show="*").grid(row=25, column=1, sticky="ew", pady=5)
        ttk.Label(parent,
                  text="Blank = shared anonymous quota, which runs out quickly and then "
                       "returns nothing for every book.",
                  font=("", 8), foreground="gray").grid(row=26, column=1, sticky="w")

        parent.columnconfigure(1, weight=1)
    
    def build_amazon_settings(self, parent):
        self.amazon_vars = {}
        
        ttk.Label(parent, text="Starting Page Number:", font=("", 9, "bold")).grid(row=0, column=0, sticky="w", pady=5)
        self.amazon_vars["start_page"] = tk.IntVar(value=self.config.get("amazon_owned_books", {}).get("start_page", 1))
        ttk.Spinbox(parent, from_=1, to=999, textvariable=self.amazon_vars["start_page"], width=10).grid(row=0, column=1, sticky="w", pady=5)
        
        ttk.Label(parent, text="Max Pages to Process:", font=("", 9, "bold")).grid(row=1, column=0, sticky="w", pady=5)
        self.amazon_vars["max_pages"] = tk.IntVar(value=self.config.get("amazon_owned_books", {}).get("max_pages", 0))
        ttk.Spinbox(parent, from_=0, to=999, textvariable=self.amazon_vars["max_pages"], width=10).grid(row=1, column=1, sticky="w", pady=5)
        ttk.Label(parent, text="(0 = all pages)", font=("", 8), foreground="gray").grid(row=1, column=2, sticky="w", padx=5)

        cfg = self.config.get("amazon_owned_books", {})
        d = DEFAULT_CONFIG["amazon_owned_books"]
        ttk.Label(parent, text="Pacing (avoids Amazon's \"Sorry\" error page)", font=("", 9, "bold")).grid(row=2, column=0, columnspan=3, sticky="w", pady=(15, 5))
        rows = [
            ("page_load_wait", "Wait per page (seconds):", tk.DoubleVar, 1, 60, "plus 0-4s random jitter"),
            ("page_retries", "Retries on error page:", tk.IntVar, 1, 10, "tries per page before giving up"),
            ("retry_backoff", "Retry backoff (seconds):", tk.IntVar, 5, 300, "waits 1x, 2x, 3x this between tries"),
            ("batch_cooldown", "Cooldown after error (seconds):", tk.IntVar, 0, 900, "rest before resuming the failed page"),
        ]
        for i, (key, label, var_cls, lo, hi, hint) in enumerate(rows, start=3):
            ttk.Label(parent, text=label).grid(row=i, column=0, sticky="w", pady=3)
            self.amazon_vars[key] = var_cls(value=cfg.get(key, d[key]))
            ttk.Spinbox(parent, from_=lo, to=hi, textvariable=self.amazon_vars[key], width=10).grid(row=i, column=1, sticky="w", pady=3)
            ttk.Label(parent, text=f"({hint})", font=("", 8), foreground="gray").grid(row=i, column=2, sticky="w", padx=5)

        parent.columnconfigure(1, weight=1)
    
    def build_storygraph_settings(self, parent):
        self.sg_vars = {}
        
        ttk.Label(parent, text="Max Books to Add:", font=("", 9, "bold")).grid(row=0, column=0, sticky="w", pady=5)
        self.sg_vars["max_books"] = tk.IntVar(value=self.config.get("storygraph", {}).get("max_books", 0))
        ttk.Spinbox(parent, from_=0, to=999, textvariable=self.sg_vars["max_books"], width=10).grid(row=0, column=1, sticky="w", pady=5)
        ttk.Label(parent, text="(0 = all books, otherwise a random sample)",
                  font=("", 8), foreground="gray").grid(row=0, column=2, sticky="w", padx=5)

        ttk.Separator(parent, orient="horizontal").grid(
            row=1, column=0, columnspan=3, sticky="ew", pady=(12, 6))
        ttk.Label(parent, text="Reprocessing", font=("", 9, "bold")).grid(
            row=2, column=0, sticky="w")

        ttk.Label(parent, text="Skip if processed within:").grid(
            row=3, column=0, sticky="w", pady=(5, 0))
        self.sg_vars["skip_if_processed_within_days"] = tk.IntVar(
            value=self.config.get("storygraph", {}).get("skip_if_processed_within_days", 30))
        ttk.Spinbox(parent, from_=0, to=3650,
                    textvariable=self.sg_vars["skip_if_processed_within_days"],
                    width=10).grid(row=3, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="days  (0 = no cooldown)", font=("", 8),
                  foreground="gray").grid(row=3, column=2, sticky="w", padx=5)
        ttk.Label(parent, text="Any book touched this recently is left alone, whatever happened last time",
                  font=("", 8), foreground="gray").grid(row=4, column=1, columnspan=2, sticky="w")

        ttk.Label(parent, text="Retry failed books after:").grid(
            row=5, column=0, sticky="w", pady=(5, 0))
        self.sg_vars["retry_failed_after_days"] = tk.IntVar(
            value=self.config.get("storygraph", {}).get("retry_failed_after_days", 30))
        ttk.Spinbox(parent, from_=0, to=3650,
                    textvariable=self.sg_vars["retry_failed_after_days"],
                    width=10).grid(row=5, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="days  (0 = retry immediately)", font=("", 8),
                  foreground="gray").grid(row=5, column=2, sticky="w", padx=5)
        ttk.Label(parent, text="Books added or already on your shelf are never redone",
                  font=("", 8), foreground="gray").grid(row=6, column=1, columnspan=2, sticky="w")

        ttk.Label(parent, text="Save every N books:").grid(
            row=7, column=0, sticky="w", pady=(5, 0))
        self.sg_vars["save_every_n_books"] = tk.IntVar(
            value=self.config.get("storygraph", {}).get(
                "save_every_n_books", DEFAULT_CONFIG["storygraph"]["save_every_n_books"]))
        ttk.Spinbox(parent, from_=1, to=500,
                    textvariable=self.sg_vars["save_every_n_books"],
                    width=10).grid(row=7, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="Saving rewrites every sheet, so it is slower than processing a book",
                  font=("", 8), foreground="gray").grid(row=7, column=2, sticky="w", padx=5)

        ttk.Separator(parent, orient="horizontal").grid(
            row=18, column=0, columnspan=3, sticky="ew", pady=(12, 6))
        ttk.Label(parent, text="Removals only:", font=("", 9, "bold")).grid(
            row=19, column=0, sticky="w", pady=(5, 0))
        self.sg_vars["removals_only"] = tk.BooleanVar(
            value=self.config.get("storygraph", {}).get("removals_only", False))
        ttk.Checkbutton(parent, text="Skip pending adds",
                        variable=self.sg_vars["removals_only"]).grid(
            row=19, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="Only process books marked Removed in the selector",
                  font=("", 8), foreground="gray").grid(row=20, column=1, columnspan=2, sticky="w")

        ttk.Label(parent, text="StoryGraph username:", font=("", 9, "bold")).grid(
            row=10, column=0, sticky="w", pady=(10, 0))
        self.sg_vars["username"] = tk.StringVar(
            value=self.config.get("storygraph", {}).get("username", "meghanareed"))
        ttk.Entry(parent, textvariable=self.sg_vars["username"], width=28).grid(
            row=10, column=1, sticky="w", pady=(10, 0))
        ttk.Label(parent, text="Used by Sync Read from StoryGraph: app.thestorygraph.com/books-read/<username>",
                  font=("", 8), foreground="gray").grid(row=11, column=1, columnspan=2, sticky="w")

        ttk.Label(parent, text="Max scrolls (read sync):").grid(
            row=12, column=0, sticky="w", pady=(8, 0))
        self.sg_vars["read_sync_max_scrolls"] = tk.IntVar(
            value=self.config.get("storygraph", {}).get("read_sync_max_scrolls", 500))
        ttk.Spinbox(parent, from_=1, to=10000,
                    textvariable=self.sg_vars["read_sync_max_scrolls"],
                    width=10).grid(row=12, column=1, sticky="w", pady=(8, 0))
        ttk.Label(parent, text="The read shelf loads as you scroll; stop after this many",
                  font=("", 8), foreground="gray").grid(row=13, column=1, columnspan=2, sticky="w")

        ttk.Label(parent, text="Scroll wait (read sync):").grid(
            row=14, column=0, sticky="w", pady=(8, 0))
        self.sg_vars["read_sync_scroll_wait_ms"] = tk.IntVar(
            value=self.config.get("storygraph", {}).get(
                "read_sync_scroll_wait_ms", DEFAULT_CONFIG["storygraph"]["read_sync_scroll_wait_ms"]))
        ttk.Spinbox(parent, from_=250, to=30000, increment=250,
                    textvariable=self.sg_vars["read_sync_scroll_wait_ms"],
                    width=10).grid(row=14, column=1, sticky="w", pady=(8, 0))
        ttk.Label(parent, text="ms  — how long to let each batch load before scrolling again",
                  font=("", 8), foreground="gray").grid(row=14, column=2, sticky="w", padx=5)

        ttk.Label(parent, text="Quiet rounds (read sync):").grid(
            row=15, column=0, sticky="w", pady=(8, 0))
        self.sg_vars["read_sync_quiet_rounds"] = tk.IntVar(
            value=self.config.get("storygraph", {}).get(
                "read_sync_quiet_rounds", DEFAULT_CONFIG["storygraph"]["read_sync_quiet_rounds"]))
        ttk.Spinbox(parent, from_=1, to=20,
                    textvariable=self.sg_vars["read_sync_quiet_rounds"],
                    width=10).grid(row=15, column=1, sticky="w", pady=(8, 0))
        ttk.Label(parent, text="Stop once this many scrolls in a row add no books",
                  font=("", 8), foreground="gray").grid(row=15, column=2, sticky="w", padx=5)

        ttk.Label(parent, text="Browser channel:", font=("", 9, "bold")).grid(
            row=16, column=0, sticky="w", pady=(10, 0))
        self.sg_vars["browser_channel"] = tk.StringVar(
            value=self.config.get("storygraph", {}).get(
                "browser_channel", DEFAULT_CONFIG["storygraph"]["browser_channel"]))
        ttk.Combobox(parent, textvariable=self.sg_vars["browser_channel"],
                     values=["chrome", "msedge", "chromium"], width=14).grid(
            row=16, column=1, sticky="w", pady=(10, 0))
        ttk.Label(parent, text="Which installed browser Playwright drives; chromium uses its own bundled build",
                  font=("", 8), foreground="gray").grid(row=17, column=1, columnspan=2, sticky="w")

        parent.columnconfigure(1, weight=1)
    
    def build_reenrich_settings(self, parent):
        """Settings for reenrich_existing.py — the Fill Missing Metadata and
        Backfill Page Counts buttons. Every key reenrich_existing.py reads lives
        here; leaving any of them out would drop it from the file on Save."""
        self.reenrich_vars = {}
        cfg = self.config.get("reenrich", {})
        d = DEFAULT_CONFIG["reenrich"]

        ttk.Label(parent, text="What to skip", font=("", 9, "bold")).grid(
            row=0, column=0, sticky="w")

        ttk.Label(parent, text="Skip if enriched within:").grid(
            row=1, column=0, sticky="w", pady=(5, 0))
        self.reenrich_vars["min_age_days"] = tk.IntVar(
            value=cfg.get("min_age_days", d["min_age_days"]))
        ttk.Spinbox(parent, from_=0, to=3650,
                    textvariable=self.reenrich_vars["min_age_days"],
                    width=10).grid(row=1, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="days  (0 = ignore the date)", font=("", 8),
                  foreground="gray").grid(row=1, column=2, sticky="w", padx=5)

        ttk.Label(parent, text="Skip if already complete:").grid(
            row=2, column=0, sticky="w", pady=(5, 0))
        self.reenrich_vars["skip_threshold"] = tk.DoubleVar(
            value=cfg.get("skip_threshold", d["skip_threshold"]))
        ttk.Spinbox(parent, from_=0.0, to=1.0, increment=0.05,
                    textvariable=self.reenrich_vars["skip_threshold"],
                    width=10).grid(row=2, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="0–1  (0.7 = skip rows 70% filled in)",
                  font=("", 8), foreground="gray").grid(row=2, column=2, sticky="w", padx=5)
        ttk.Label(parent, text="Both of these are ignored by the Backfill Page Counts button, which forces past them",
                  font=("", 8), foreground="gray").grid(row=3, column=1, columnspan=2, sticky="w")

        ttk.Separator(parent, orient="horizontal").grid(
            row=4, column=0, columnspan=3, sticky="ew", pady=(12, 6))
        ttk.Label(parent, text="Books you are done with", font=("", 9, "bold")).grid(
            row=5, column=0, sticky="w")

        self.reenrich_vars["skip_decided"] = tk.BooleanVar(
            value=cfg.get("skip_decided", d["skip_decided"]))
        ttk.Checkbutton(parent, text="Skip Read / Ignored / Removed",
                        variable=self.reenrich_vars["skip_decided"]).grid(
            row=6, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="Books dismissed in the selector are never offered again, so enriching them costs a lookup for nothing",
                  font=("", 8), foreground="gray").grid(row=7, column=1, columnspan=2, sticky="w")

        self.reenrich_vars["skip_read"] = tk.BooleanVar(
            value=cfg.get("skip_read", d["skip_read"]))
        ttk.Checkbutton(parent, text="Skip rows whose Read column is Yes",
                        variable=self.reenrich_vars["skip_read"]).grid(
            row=8, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="Turn off if your Read column over-reports — older runs set it for Ignored and Removed too",
                  font=("", 8), foreground="gray").grid(row=9, column=1, columnspan=2, sticky="w")

        ttk.Separator(parent, orient="horizontal").grid(
            row=10, column=0, columnspan=3, sticky="ew", pady=(12, 6))
        ttk.Label(parent, text="Categories", font=("", 9, "bold")).grid(
            row=11, column=0, sticky="w")

        self.reenrich_vars["recategorize"] = tk.BooleanVar(
            value=cfg.get("recategorize", d["recategorize"]))
        ttk.Checkbutton(parent, text="Re-grade LengthCategory from PageCount",
                        variable=self.reenrich_vars["recategorize"]).grid(
            row=12, column=1, sticky="w", pady=(5, 0))
        ttk.Label(parent, text="Runs before each re-enrich. Free — no lookups — and keeps the tags matching the selector's Length buttons",
                  font=("", 8), foreground="gray").grid(row=13, column=1, columnspan=2, sticky="w")

        parent.columnconfigure(1, weight=1)

    def save(self):
        # Collect all settings
        self.config["books_py"] = {
            k: v.get() for k, v in self.books_vars.items()
        }
        self.config["amazon_owned_books"] = {
            k: v.get() for k, v in self.amazon_vars.items()
        }
        self.config["storygraph"] = {
            k: v.get() for k, v in self.sg_vars.items()
        }
        self.config["reenrich"] = {
            k: v.get() for k, v in self.reenrich_vars.items()
        }
        
        self.result = self.config
        self.destroy()
    
    def cancel(self):
        self.result = None
        self.destroy()
    
    def reset_defaults(self):
        if messagebox.askyesno("Reset Settings", "Reset all settings to defaults?"):
            self.config = DEFAULT_CONFIG.copy()
            # Rebuild UI with defaults
            for widget in self.winfo_children():
                widget.destroy()
            self.build_ui()


# --------------------------------------------------------------------------- #
# Main UI
# --------------------------------------------------------------------------- #
def build_ui(config: dict) -> tk.Tk:
    root = tk.Tk()
    root.title("Book Tools Launcher v2.1")
    root.geometry("980x620")
    root.minsize(800, 500)

    style = ttk.Style(root)
    if "vista" in style.theme_names():
        style.theme_use("vista")
    elif "clam" in style.theme_names():
        style.theme_use("clam")

    style.configure("Title.TLabel", font=("Segoe UI", 16, "bold"))
    style.configure("Sub.TLabel", font=("Segoe UI", 9), foreground="#555")
    style.configure("Tool.TButton", font=("Segoe UI", 11), padding=(10, 8))
    style.configure("Stop.TButton", font=("Segoe UI", 10, "bold"))
    style.configure("LogHead.TLabel", font=("Segoe UI", 10, "bold"), foreground="#333")

    outer = ttk.Frame(root, padding=14)
    outer.pack(fill="both", expand=True)

    # ── Header (full width) ───────────────────────────────────────────────────
    header_frame = ttk.Frame(outer)
    header_frame.pack(fill="x", pady=(0, 10))

    ttk.Label(header_frame, text="📚 Book Tools", style="Title.TLabel").pack(side="left")

    status_label = ttk.Label(header_frame, text="No scripts running",
                             font=("Segoe UI", 8), foreground="#666")
    status_label.pack(side="left", padx=15)

    def open_settings():
        dialog = SettingsDialog(root, config)
        root.wait_window(dialog)
        if dialog.result:
            config.update(dialog.result)
            save_config(config)
            messagebox.showinfo("Settings Saved", "Settings have been saved!")

    ttk.Button(header_frame, text="Stop All Scripts",
               style="Stop.TButton",
               command=stop_all_processes).pack(side="right", padx=5)
    ttk.Button(header_frame, text="Settings", command=open_settings).pack(side="right")

    ttk.Label(outer, text=f"Folder: {SCRIPT_DIR}", style="Sub.TLabel").pack(
        anchor="w", pady=(0, 8))

    # ── Two-panel body ────────────────────────────────────────────────────────
    body = ttk.Frame(outer)
    body.pack(fill="both", expand=True)
    body.columnconfigure(0, weight=0, minsize=340)   # left: buttons, fixed width
    body.columnconfigure(1, weight=1)                 # right: log, expands
    body.rowconfigure(0, weight=1)

    # Left panel — buttons
    left = ttk.Frame(body)
    left.grid(row=0, column=0, sticky="nsew", padx=(0, 12))

    # Right panel — log
    right = ttk.Frame(body, relief="sunken", borderwidth=1)
    right.grid(row=0, column=1, sticky="nsew")
    right.rowconfigure(1, weight=1)
    right.columnconfigure(0, weight=1)

    status_var = tk.StringVar(value="")
    ttk.Label(right, text="Output Log", style="LogHead.TLabel").grid(
        row=0, column=0, sticky="w", padx=8, pady=(6, 2))
    ttk.Label(right, textvariable=status_var, style="Sub.TLabel").grid(
        row=0, column=1, sticky="e", padx=8, pady=(6, 2))

    log_widget = tk.Text(right, wrap="word", state="disabled",
                         font=("Consolas", 9), bg="#1e1e1e", fg="#d4d4d4",
                         insertbackground="white", relief="flat")
    log_widget.grid(row=1, column=0, columnspan=2, sticky="nsew", padx=4, pady=(0, 4))

    log_scroll = ttk.Scrollbar(right, orient="vertical", command=log_widget.yview)
    log_scroll.grid(row=1, column=2, sticky="ns", pady=(0, 4))
    log_widget.configure(yscrollcommand=log_scroll.set)

    # Clear log button
    def clear_log():
        log_widget.configure(state="normal")
        log_widget.delete("1.0", tk.END)
        log_widget.configure(state="disabled")
        status_var.set("")
    ttk.Button(right, text="Clear", width=7, command=clear_log).grid(
        row=2, column=0, sticky="w", padx=6, pady=(2, 6))

    # ── Left panel contents ───────────────────────────────────────────────────
    container = left  # alias so all existing code below just works

    # Tool buttons
    for tool in TOOLS:
        frame = ttk.Frame(container)
        frame.pack(fill="x", pady=4)
        ttk.Button(
            frame,
            text=tool["label"],
            style="Tool.TButton",
            width=24,
            command=lambda t=tool: (
                launch_in_console(t, config, status_label)
                if t.get("force_console")
                else launch_in_panel(t, config, status_var, log_widget, status_label)
            ),
        ).pack(side="left")
        ttk.Label(
            frame,
            text=tool["subtitle"],
            style="Sub.TLabel",
            wraplength=200,
            justify="left",
        ).pack(side="left", padx=8)

    ttk.Separator(container, orient="horizontal").pack(fill="x", pady=10)

    # Selector + reading log
    sel_frame = ttk.Frame(container)
    sel_frame.pack(fill="x", pady=4)
    ttk.Button(
        sel_frame,
        text="Open Book Selector",
        style="Tool.TButton",
        width=24,
        command=open_selector,
    ).pack(side="left")
    ttk.Label(
        sel_frame,
        text="Open web selector",
        style="Sub.TLabel",
    ).pack(side="left", padx=8)

    apply_frame = ttk.Frame(container)
    apply_frame.pack(fill="x", pady=4)
    ttk.Button(
        apply_frame,
        text="Apply Selector Decisions",
        style="Tool.TButton",
        width=24,
        command=lambda: apply_decisions(status_var, log_widget, config),
    ).pack(side="left")
    ttk.Label(
        apply_frame,
        text="Import selector decisions",
        style="Sub.TLabel",
    ).pack(side="left", padx=8)

    reenrich_frame = ttk.Frame(container)
    reenrich_frame.pack(fill="x", pady=4)
    ttk.Button(
        reenrich_frame,
        text="Fill Missing Metadata",
        style="Tool.TButton",
        width=24,
        command=lambda: run_piped(
            "Fill Missing Metadata",
            "reenrich_existing.py",
            [],
            status_var,
            log_widget,
            status_label,
            config,
        ),
    ).pack(side="left")
    ttk.Label(
        reenrich_frame,
        text="Fill PageCount, Genre, Tropes etc.",
        style="Sub.TLabel",
    ).pack(side="left", padx=8)

    pagecount_frame = ttk.Frame(container)
    pagecount_frame.pack(fill="x", pady=4)
    ttk.Button(
        pagecount_frame,
        text="Backfill Page Counts",
        style="Tool.TButton",
        width=24,
        # --force is not optional here. The default skip rules (enriched in the
        # last 180 days, or already 70% complete) leave out almost every row
        # whose only gap is a page count, so without it the run reports
        # "Nothing to do" and nothing gets filled.
        command=lambda: run_piped(
            "Backfill Page Counts",
            "reenrich_existing.py",
            ["--missing", "PageCount", "--force"],
            status_var,
            log_widget,
            status_label,
            config,
        ),
    ).pack(side="left")
    ttk.Label(
        pagecount_frame,
        text="Page counts only — long run, one OpenAI call per book",
        style="Sub.TLabel",
        wraplength=200,
        justify="left",
    ).pack(side="left", padx=8)

    folder_frame = ttk.Frame(container)
    folder_frame.pack(fill="x", pady=4)
    ttk.Button(
        folder_frame,
        text="Open Reading Folder",
        style="Tool.TButton",
        width=24,
        command=open_folder,
    ).pack(side="left")
    ttk.Label(
        folder_frame,
        text="Open folder in Explorer",
        style="Sub.TLabel",
    ).pack(side="left", padx=8)

    logs_frame = ttk.Frame(container)
    logs_frame.pack(fill="x", pady=4)

    def open_logs():
        """Open the most recent log file from the logs/ subfolder."""
        import glob

        # The scripts write logs beside the spreadsheets (DATA_DIR), not beside
        # the code.  Fall back to SCRIPT_DIR for the old shared-folder layout.
        logs_dir = DATA_DIR / "logs"
        if not logs_dir.exists():
            logs_dir = SCRIPT_DIR / "logs"
        amazon_pattern = str(logs_dir / "amazon_scrape_*.log")
        storygraph_pattern = str(logs_dir / "storygraph_*.log")
        reenrich_pattern = str(logs_dir / "reenrich_*.log")

        amazon_logs = glob.glob(amazon_pattern)
        storygraph_logs = glob.glob(storygraph_pattern)
        reenrich_logs = glob.glob(reenrich_pattern)
        all_logs = amazon_logs + storygraph_logs + reenrich_logs

        if all_logs:
            newest_log = Path(max(all_logs, key=os.path.getmtime))
            if sys.platform.startswith("win"):
                os.startfile(newest_log)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", str(newest_log)])
            else:
                subprocess.Popen(["xdg-open", str(newest_log)])
        else:
            messagebox.showinfo(
                "No Logs Found",
                f"No log files found in:\n{logs_dir}\n\n"
                "Log files are created when you run:\n"
                "• Update Amazon Owned (creates amazon_scrape_*.log)\n"
                "• Push to StoryGraph (creates storygraph_*.log)\n"
                "• Fill Missing Metadata (creates reenrich_*.log)\n\n"
                "Run one of these scripts first, then check logs.",
                parent=root
            )

    ttk.Button(
        logs_frame,
        text="View Latest Log",
        style="Tool.TButton",
        width=24,
        command=open_logs,
    ).pack(side="left")
    ttk.Label(
        logs_frame,
        text="Open most recent log file",
        style="Sub.TLabel",
    ).pack(side="left", padx=8)

    return root


def main() -> None:
    config = load_config()
    root = build_ui(config)
    root.mainloop()


if __name__ == "__main__":
    main()
