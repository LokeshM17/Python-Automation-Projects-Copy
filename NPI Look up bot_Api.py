"""
NPI Registry Lookup Bot - GUI
=============================
Pick an Excel file with an "NPI Number" column, press Start, and the bot looks
every NPI up through the official CMS NPI Registry API and saves the details
(including the ZIP code) to a new Excel file.

Requirements:
    pip install requests pandas openpyxl
"""

import os
import queue
import re
import subprocess
import sys
import threading
import time
from datetime import datetime

import pandas as pd
import requests
import tkinter as tk
from tkinter import filedialog, messagebox, ttk


# ======================================================================
# CONFIGURATION
# ======================================================================

API_URL = "https://npiregistry.cms.hhs.gov/api/"
API_VERSION = "2.1"
REQUEST_TIMEOUT = 30          # seconds to wait for one API call
REQUEST_RETRIES = 3           # tries per NPI before giving up
PAUSE_BETWEEN_SEARCHES = 0.3  # be polite to the server

COLUMNS = [
    "NPI Number", "Provider Name", "NPI (Confirmed)", "Address", "Phone",
    "Taxonomy Code", "Taxonomy Description", "State", "License Number", "Status",
]


# ======================================================================
# CORE LOGIC (same as the command-line bot)
# ======================================================================

def load_npi_list(excel_path):
    df = pd.read_excel(excel_path, dtype=str).fillna("")

    if "NPI Number" not in df.columns:
        raise ValueError('"NPI Number" column not found in the Excel file.')

    # Trim spaces and drop a trailing ".0" (Excel number quirk).
    df["NPI Number"] = (
        df["NPI Number"].str.strip().str.replace(r"\.0$", "", regex=True)
    )
    return df


def blank_row(npi_number, status):
    row = {col: "" for col in COLUMNS}
    row["NPI Number"] = npi_number
    row["Status"] = status
    return row


def lookup_npi_api(npi_number, log=print):
    """Returns a dict with the details for one NPI (Status = Found / Not Found)."""
    last_error = None
    data = None

    for attempt in range(1, REQUEST_RETRIES + 1):
        try:
            resp = requests.get(
                API_URL,
                params={"version": API_VERSION, "number": npi_number},
                timeout=REQUEST_TIMEOUT,
            )
            resp.raise_for_status()
            data = resp.json()
            break
        except (requests.RequestException, ValueError) as e:
            last_error = e
            log(f"  attempt {attempt} failed ({type(e).__name__}), retrying...")
            time.sleep(2)

    if data is None:
        raise last_error

    if not data.get("results"):
        return blank_row(npi_number, "Not Found")

    p = data["results"][0]
    basic = p.get("basic", {})

    # Name: organization (NPI-2) or individual (NPI-1)
    if p.get("enumeration_type") == "NPI-2":
        name = basic.get("organization_name", "")
    else:
        parts = [
            basic.get("first_name"),
            basic.get("middle_name"),
            basic.get("last_name"),
            basic.get("credential"),
        ]
        name = " ".join(x for x in parts if x)

    # Address: prefer the practice LOCATION, else the first address listed.
    addrs = p.get("addresses", [])
    loc = next(
        (a for a in addrs if a.get("address_purpose") == "LOCATION"),
        addrs[0] if addrs else {},
    )
    address, phone = "", ""
    if loc:
        zip_raw = str(loc.get("postal_code", ""))
        zip_fmt = f"{zip_raw[:5]}-{zip_raw[5:]}" if len(zip_raw) == 9 else zip_raw
        street = " ".join(
            x for x in [loc.get("address_1"), loc.get("address_2"), loc.get("city")] if x
        )
        address = f"{street}, {loc.get('state', '')} {zip_fmt} United States".strip()
        phone = loc.get("telephone_number", "")

    # Taxonomy: primary one, else the first one.
    taxs = p.get("taxonomies", [])
    t = next((x for x in taxs if x.get("primary")), taxs[0] if taxs else {})

    return {
        "NPI Number": npi_number,
        "Provider Name": name,
        "NPI (Confirmed)": str(p.get("number", "")),
        "Address": address,
        "Phone": phone,
        "Taxonomy Code": t.get("code", ""),
        "Taxonomy Description": t.get("desc", ""),
        "State": t.get("state", ""),
        "License Number": t.get("license", ""),
        "Status": "Found",
    }


def extract_zip(address):
    """ZIP code from the address: full 52803-2547 if present, else 5 digits."""
    if not address:
        return ""

    m = re.search(r",\s*[A-Z]{2}\s+(\d{5}(?:-\d{4})?)", address)
    if m:
        return m.group(1)

    matches = re.findall(r"\b\d{5}(?:-\d{4})?\b", address)
    return matches[-1] if matches else ""


def save_results(results, output_path):
    """Overwrites the output Excel file with the current results list."""
    out_df = pd.DataFrame(results, columns=COLUMNS)
    out_df.insert(
        out_df.columns.get_loc("Address") + 1,
        "Zip Code",
        out_df["Address"].apply(extract_zip),
    )
    out_df.to_excel(output_path, index=False)
    return output_path


# ======================================================================
# GUI
# ======================================================================

class NPIApp(tk.Tk):
    TABLE_COLUMNS = [
        # (heading, key in result dict or "Zip Code", width)
        ("NPI Number", "NPI Number", 100),
        ("Provider Name", "Provider Name", 200),
        ("Address", "Address", 330),
        ("Zip Code", "Zip Code", 85),
        ("Phone", "Phone", 105),
        ("Taxonomy", "Taxonomy Description", 170),
        ("Status", "Status", 110),
    ]

    def __init__(self):
        super().__init__()
        self.title("NPI Registry Lookup Bot")
        self.geometry("1100x700")
        self.minsize(880, 560)

        self.msg_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = None
        self.last_output = ""

        self.in_var = tk.StringVar()
        self.out_var = tk.StringVar()
        self.status_var = tk.StringVar(value="Ready. Choose an Excel file to begin.")
        self.count_var = tk.StringVar(value="")

        self.found = self.not_found = self.problems = 0

        self._build_ui()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._poll_queue)

    # ---------------------------------------------------------- UI build
    def _build_ui(self):
        pad = {"padx": 10, "pady": 4}
        root = ttk.Frame(self, padding=8)
        root.pack(fill="both", expand=True)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(3, weight=3)
        root.rowconfigure(5, weight=1)

        # --- Files -----------------------------------------------------
        files = ttk.LabelFrame(root, text="Files", padding=8)
        files.grid(row=0, column=0, sticky="ew", **pad)
        files.columnconfigure(1, weight=1)

        ttk.Label(files, text="Input Excel:").grid(row=0, column=0, sticky="w")
        ttk.Entry(files, textvariable=self.in_var).grid(
            row=0, column=1, sticky="ew", padx=6, pady=2)
        self.btn_in = ttk.Button(files, text="Browse...", command=self._browse_input)
        self.btn_in.grid(row=0, column=2)

        ttk.Label(files, text="Save results as:").grid(row=1, column=0, sticky="w")
        ttk.Entry(files, textvariable=self.out_var).grid(
            row=1, column=1, sticky="ew", padx=6, pady=2)
        self.btn_out = ttk.Button(files, text="Browse...", command=self._browse_output)
        self.btn_out.grid(row=1, column=2)

        ttk.Label(
            files,
            text='The input file needs a column named "NPI Number".',
            foreground="#666666",
        ).grid(row=2, column=1, sticky="w", padx=6)

        # --- Buttons ---------------------------------------------------
        bar = ttk.Frame(root)
        bar.grid(row=1, column=0, sticky="ew", **pad)
        self.btn_start = ttk.Button(bar, text="▶  Start", command=self._start)
        self.btn_start.pack(side="left")
        self.btn_stop = ttk.Button(bar, text="■  Stop", command=self._stop, state="disabled")
        self.btn_stop.pack(side="left", padx=6)
        self.btn_open = ttk.Button(
            bar, text="Open results file", command=self._open_output, state="disabled")
        self.btn_open.pack(side="left")
        self.btn_folder = ttk.Button(
            bar, text="Open folder", command=self._open_folder, state="disabled")
        self.btn_folder.pack(side="left", padx=6)

        # --- Progress --------------------------------------------------
        prog = ttk.Frame(root)
        prog.grid(row=2, column=0, sticky="ew", **pad)
        prog.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(prog, mode="determinate")
        self.progress.grid(row=0, column=0, sticky="ew")
        ttk.Label(prog, textvariable=self.count_var, width=44, anchor="e").grid(
            row=0, column=1, padx=(8, 0))
        ttk.Label(prog, textvariable=self.status_var, foreground="#444444").grid(
            row=1, column=0, columnspan=2, sticky="w", pady=(2, 0))

        # --- Results table ---------------------------------------------
        table_frame = ttk.LabelFrame(root, text="Results", padding=4)
        table_frame.grid(row=3, column=0, sticky="nsew", **pad)
        table_frame.columnconfigure(0, weight=1)
        table_frame.rowconfigure(0, weight=1)

        cols = [c[0] for c in self.TABLE_COLUMNS]
        self.tree = ttk.Treeview(table_frame, columns=cols, show="headings", height=10)
        for heading, _key, width in self.TABLE_COLUMNS:
            self.tree.heading(heading, text=heading)
            self.tree.column(heading, width=width, minwidth=60, anchor="w")
        ys = ttk.Scrollbar(table_frame, orient="vertical", command=self.tree.yview)
        xs = ttk.Scrollbar(table_frame, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        self.tree.grid(row=0, column=0, sticky="nsew")
        ys.grid(row=0, column=1, sticky="ns")
        xs.grid(row=1, column=0, sticky="ew")
        self.tree.tag_configure("notfound", foreground="#b36b00")
        self.tree.tag_configure("problem", foreground="#c62828")

        # --- Log -------------------------------------------------------
        ttk.Label(root, text="Log").grid(row=4, column=0, sticky="w", padx=10)
        log_frame = ttk.Frame(root)
        log_frame.grid(row=5, column=0, sticky="nsew", **pad)
        log_frame.columnconfigure(0, weight=1)
        log_frame.rowconfigure(0, weight=1)
        self.log_text = tk.Text(log_frame, height=6, state="disabled", wrap="word")
        log_scroll = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.grid(row=0, column=0, sticky="nsew")
        log_scroll.grid(row=0, column=1, sticky="ns")

    # ------------------------------------------------------- File pickers
    def _browse_input(self):
        path = filedialog.askopenfilename(
            title="Select NPPI lookup Excel",
            filetypes=[("Excel Files", "*.xlsx *.xls")],
        )
        if not path:
            return
        self.in_var.set(path)
        # Suggest an output file next to the input file.
        base = os.path.splitext(path)[0]
        self.out_var.set(base + "_results.xlsx")

    def _browse_output(self):
        initial_dir = os.path.dirname(self.out_var.get() or self.in_var.get()) or None
        path = filedialog.asksaveasfilename(
            title="Save results as",
            defaultextension=".xlsx",
            initialdir=initial_dir,
            initialfile=os.path.basename(self.out_var.get()) or "NPPI_Results.xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
        )
        if path:
            self.out_var.set(path)

    # ----------------------------------------------------------- Actions
    def _start(self):
        in_path = self.in_var.get().strip()
        out_path = self.out_var.get().strip()

        if not in_path or not os.path.isfile(in_path):
            messagebox.showerror("Input file", "Please choose a valid input Excel file.")
            return
        if not out_path:
            messagebox.showerror("Output file", "Please choose where to save the results.")
            return
        if not out_path.lower().endswith(".xlsx"):
            out_path += ".xlsx"
            self.out_var.set(out_path)
        if os.path.abspath(in_path) == os.path.abspath(out_path):
            messagebox.showerror(
                "Output file", "The output file must be different from the input file.")
            return
        if os.path.exists(out_path) and not messagebox.askyesno(
            "Overwrite?", f"{os.path.basename(out_path)} already exists.\nOverwrite it?"
        ):
            return

        try:
            df = load_npi_list(in_path)
        except Exception as e:
            messagebox.showerror("Could not read Excel", str(e))
            return

        rows = []
        for index, row in df.iterrows():
            npi = str(row["NPI Number"]).strip()
            if npi:
                rows.append((index + 2, npi))   # +2 = Excel row number
        if not rows:
            messagebox.showinfo("Nothing to do", "No NPI numbers found in the file.")
            return

        # Reset UI state
        self.tree.delete(*self.tree.get_children())
        self.found = self.not_found = self.problems = 0
        self.progress.configure(maximum=len(rows), value=0)
        self._update_counts(0, len(rows))
        self.stop_event.clear()
        self._set_running(True)
        self.status_var.set("Running...")
        self._log(f"Loaded {len(rows)} NPI numbers from {os.path.basename(in_path)}")

        self.worker = threading.Thread(
            target=self._run_worker, args=(rows, out_path), daemon=True)
        self.worker.start()

    def _stop(self):
        self.stop_event.set()
        self.btn_stop.configure(state="disabled")
        self.status_var.set("Stopping after the current NPI...")

    def _open_output(self):
        self._open_path(self.last_output)

    def _open_folder(self):
        if self.last_output:
            self._open_path(os.path.dirname(self.last_output))

    @staticmethod
    def _open_path(path):
        if not path or not os.path.exists(path):
            return
        try:
            if sys.platform.startswith("win"):
                os.startfile(path)                      # noqa: S606 (Windows only)
            elif sys.platform == "darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("Open", str(e))

    def _on_close(self):
        if self.worker and self.worker.is_alive():
            if not messagebox.askyesno(
                "Quit", "A lookup is still running.\nStop it and quit? "
                        "(Progress so far is already saved.)"
            ):
                return
            self.stop_event.set()
        self.destroy()

    # ------------------------------------------------------ Worker thread
    def _run_worker(self, rows, out_path):
        """Runs in a background thread. Talks to the UI only through the queue."""
        put = self.msg_queue.put
        log = lambda text: put(("log", text))
        results = []
        total = len(rows)
        current_out = out_path

        def safe_save():
            nonlocal current_out
            try:
                save_results(results, current_out)
            except PermissionError:
                # Output file is open in Excel: continue in a new file instead.
                stamp = datetime.now().strftime("%H%M%S")
                current_out = os.path.splitext(out_path)[0] + f"_{stamp}.xlsx"
                log("Could not write to the results file (is it open in Excel?). "
                    f"Continuing in: {os.path.basename(current_out)}")
                save_results(results, current_out)

        try:
            for done, (excel_row, npi) in enumerate(rows, start=1):
                if self.stop_event.is_set():
                    log("Stopped by user.")
                    break

                put(("status", f"Looking up {npi}  (Excel row {excel_row})"))

                if not (npi.isdigit() and len(npi) == 10):
                    result = blank_row(npi, "Invalid NPI (must be 10 digits)")
                    log(f"Row {excel_row}: {npi} is not a valid 10-digit NPI.")
                else:
                    try:
                        result = lookup_npi_api(npi, log=log)
                        log(f"Row {excel_row}: {npi} -> "
                            f"{result['Provider Name'] or 'N/A'} | {result['Status']}")
                    except Exception as e:
                        result = blank_row(npi, f"Error: {e}")
                        log(f"Row {excel_row}: {npi} -> ERROR: {e}")

                results.append(result)
                put(("row", result, done, total))
                safe_save()                      # progress is on disk after every row
                time.sleep(PAUSE_BETWEEN_SEARCHES)

            if results:
                safe_save()
            put(("done", current_out, len(results), total, self.stop_event.is_set()))
        except Exception as e:                   # unexpected crash: tell the UI
            put(("crash", str(e), current_out if results else ""))

    # --------------------------------------------------- Queue -> UI thread
    def _poll_queue(self):
        try:
            while True:
                msg = self.msg_queue.get_nowait()
                kind = msg[0]
                if kind == "log":
                    self._log(msg[1])
                elif kind == "status":
                    self.status_var.set(msg[1])
                elif kind == "row":
                    _, result, done, total = msg
                    self._add_row(result)
                    self.progress.configure(value=done)
                    self._update_counts(done, total)
                elif kind == "done":
                    self._finish(*msg[1:])
                elif kind == "crash":
                    self._crash(msg[1], msg[2])
        except queue.Empty:
            pass
        self.after(100, self._poll_queue)

    def _add_row(self, result):
        status = result["Status"]
        if status == "Found":
            self.found += 1
            tag = ()
        elif status == "Not Found":
            self.not_found += 1
            tag = ("notfound",)
        else:
            self.problems += 1
            tag = ("problem",)

        values = []
        for _heading, key, _w in self.TABLE_COLUMNS:
            if key == "Zip Code":
                values.append(extract_zip(result["Address"]))
            else:
                values.append(result.get(key, ""))
        item = self.tree.insert("", "end", values=values, tags=tag)
        self.tree.see(item)

    def _update_counts(self, done, total):
        self.count_var.set(
            f"{done} / {total}   Found {self.found} · Not found {self.not_found} "
            f"· Problems {self.problems}"
        )

    def _finish(self, out_path, processed, total, stopped):
        self.last_output = out_path
        self._set_running(False)
        has_file = bool(processed) and os.path.exists(out_path)
        self.btn_open.configure(state="normal" if has_file else "disabled")
        self.btn_folder.configure(state="normal" if has_file else "disabled")

        if stopped:
            self.status_var.set(f"Stopped. {processed} of {total} done. Saved: {out_path}")
            self._log(f"Saved {processed} rows to {out_path}")
            messagebox.showinfo("Stopped", f"Stopped after {processed} of {total}.\n\n"
                                           f"Progress saved to:\n{out_path}")
        else:
            self.status_var.set(f"Done. Saved: {out_path}")
            self._log(f"Finished. Results saved to {out_path}")
            messagebox.showinfo(
                "Done",
                f"Finished {processed} lookups.\n\n"
                f"Found: {self.found}\nNot found: {self.not_found}\n"
                f"Problems: {self.problems}\n\nSaved to:\n{out_path}",
            )

    def _crash(self, error, out_path):
        self._set_running(False)
        self.status_var.set("Stopped because of an unexpected error.")
        self._log(f"UNEXPECTED ERROR: {error}")
        if out_path and os.path.exists(out_path):
            self.last_output = out_path
            self.btn_open.configure(state="normal")
            self.btn_folder.configure(state="normal")
        messagebox.showerror("Unexpected error", error)

    # ----------------------------------------------------------- helpers
    def _set_running(self, running):
        self.btn_start.configure(state="disabled" if running else "normal")
        self.btn_stop.configure(state="normal" if running else "disabled")
        self.btn_in.configure(state="disabled" if running else "normal")
        self.btn_out.configure(state="disabled" if running else "normal")
        if running:
            self.btn_open.configure(state="disabled")
            self.btn_folder.configure(state="disabled")

    def _log(self, text):
        stamp = datetime.now().strftime("%H:%M:%S")
        self.log_text.configure(state="normal")
        self.log_text.insert("end", f"[{stamp}] {text}\n")
        self.log_text.see("end")
        self.log_text.configure(state="disabled")


if __name__ == "__main__":
    NPIApp().mainloop()