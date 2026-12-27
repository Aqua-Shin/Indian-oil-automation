import logging
import os
import queue
import threading
import tkinter as tk
from datetime import date
from pathlib import Path
from tkinter import filedialog, messagebox

import master_files
from config import LOGS_DIR, SCREENSHOTS_DIR, ensure_dirs
from dates import report_range, to_site_format
from main import run, setup_logging

TITLE = "Stockist Report Automation"


class QueueHandler(logging.Handler):
    def __init__(self, events: queue.Queue):
        super().__init__(level=logging.INFO)
        self.events = events

    def emit(self, record: logging.LogRecord) -> None:
        self.events.put(("status", record.getMessage()))


class App:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.events: queue.Queue = queue.Queue()
        self.running = False
        self.result: Path | None = None
        logging.getLogger().addHandler(QueueHandler(self.events))

        root.title(TITLE)
        root.resizable(False, False)
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        frame = tk.Frame(root, padx=24, pady=20)
        frame.pack()

        tk.Label(frame, text=TITLE, font=("Segoe UI", 14, "bold")).pack(anchor="w")
        self.master_label = tk.Label(frame, font=("Segoe UI", 10), anchor="w")
        self.master_label.pack(anchor="w", pady=(12, 0))
        self.range_label = tk.Label(frame, font=("Segoe UI", 10), anchor="w")
        self.range_label.pack(anchor="w")

        self.run_button = tk.Button(
            frame, text="RUN", font=("Segoe UI", 14, "bold"), width=20, height=1,
            bg="#1f6feb", fg="white", activebackground="#1858c4", activeforeground="white",
            command=self.start_run,
        )
        self.run_button.pack(pady=(18, 10))
        self.upload_button = tk.Button(
            frame, text="Upload new master file", font=("Segoe UI", 10), width=28, command=self.upload_master
        )
        self.upload_button.pack()

        self.status = tk.Label(frame, text="Status: Ready", font=("Segoe UI", 10), anchor="w",
                               justify="left", wraplength=380)
        self.status.pack(anchor="w", pady=(18, 0), fill="x")
        self.open_button = tk.Button(frame, text="Open result file", font=("Segoe UI", 10),
                                     width=28, command=self.open_result)

        self.refresh_info()
        root.after(200, self.poll_events)
        root.after(400, self.monthly_prompt)

    def refresh_info(self) -> None:
        today = date.today()
        from_date, to_date = report_range(today)
        template = master_files.template_for(from_date)
        self.master_label.config(text=f"Master file: {template.name}")
        self.range_label.config(text=f"Report range: {to_site_format(from_date)} to {to_site_format(to_date)}")

    def set_busy(self, busy: bool) -> None:
        self.running = busy
        state = "disabled" if busy else "normal"
        self.run_button.config(state=state)
        self.upload_button.config(state=state)

    def start_run(self) -> None:
        self.set_busy(True)
        self.open_button.pack_forget()
        self.status.config(text="Status: Starting... (a browser window will open, please don't click in it)")
        threading.Thread(target=self._run_worker, daemon=True).start()

    def _run_worker(self) -> None:
        try:
            # Always visible: the site's firewall blocks hidden (headless) browsers.
            self.events.put(("done", run(date.today(), headed=True)))
        except Exception as e:
            logging.getLogger("app").exception("run failed")
            self.events.put(("error", str(e)))

    def poll_events(self) -> None:
        while not self.events.empty():
            kind, value = self.events.get_nowait()
            if kind == "status":
                self.status.config(text=f"Status: {value}")
            elif kind == "done":
                path, empty_reports = value
                self.result = path
                self.set_busy(False)
                self.status.config(text=f"Status: Done - {path.name}")
                self.open_button.pack(pady=(10, 0))
                if empty_reports:
                    lines = "\n".join(f"  - {name}" for name in empty_reports)
                    note = ("\n\nBoth reports were empty, so every LIFTING value is 0."
                            if len(empty_reports) == 2 else
                            "\n\nThe master was filled from the other report only.")
                    messagebox.showinfo(
                        "Report had no data",
                        f"The website showed 'No Results' for this period in:\n{lines}{note}",
                    )
            elif kind == "error":
                self.set_busy(False)
                self.status.config(text="Status: Failed")
                messagebox.showerror(
                    "Run failed",
                    f"{value}\n\nDetails are in the logs folder:\n{LOGS_DIR}\n\n"
                    f"Screenshots of the error are in:\n{SCREENSHOTS_DIR}",
                )
        self.root.after(200, self.poll_events)

    def upload_master(self) -> bool:
        chosen = filedialog.askopenfilename(
            title="Choose the new master file", filetypes=[("Excel files", "*.xlsx")]
        )
        if not chosen:
            return False
        try:
            master_files.install_new_template(Path(chosen), date.today())
        except Exception as e:
            messagebox.showerror("Upload failed", f"The master file was not changed.\n\n{e}")
            return False
        self.refresh_info()
        messagebox.showinfo("Master file updated", "The new master file is in place.\nThe old one was kept as a backup.")
        return True

    def monthly_prompt(self) -> None:
        today = date.today()
        if not master_files.needs_monthly_prompt(today):
            return
        if messagebox.askyesno(
            "New month",
            f"It's a new month ({today:%B %Y}).\n\nDo you want to upload this month's master file now?\n\n"
            "Yes = choose the file\nNo = skip for this month",
        ):
            # Cancelling the file picker leaves the prompt active, so it shows again next time.
            self.upload_master()
        else:
            master_files.skip_monthly_prompt(today)

    def open_result(self) -> None:
        if self.result and self.result.exists():
            os.startfile(self.result)

    def on_close(self) -> None:
        if self.running and not messagebox.askyesno(
            "Run in progress", "A run is still in progress. Close anyway?\n(The website session may stay open.)"
        ):
            return
        self.root.destroy()


def main() -> None:
    ensure_dirs()
    setup_logging(date.today())
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
