#
# PDF to Excel Batch Processor
#
# Converts tables from PDFs to Excel. Supports both visible-bordered tables
# (Lattice mode) and borderless/text-aligned data like bank & credit card
# statements (Stream mode). Handles password-protected files and batch folders.
#

import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk
import pandas as pd
from tabula.io import read_pdf
import os
import threading


class PDFToExcelConverter:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF → Excel Converter")
        self.root.geometry("680x620")
        self.root.configure(bg="#0f0f0f")
        self.root.resizable(False, False)

        # ── Styling ──────────────────────────────────────────────
        F = ("Courier New", 10, "bold")
        FH = ("Courier New", 12, "bold")
        FL = ("Courier New", 9)
        G = "#00FF41"   # Matrix green
        DG = "#007a1e"  # Dark green
        BG = "#0f0f0f"
        PBG = "#1a1a1a" # Panel background

        def btn(parent, text, cmd, width=18):
            return tk.Button(
                parent, text=text, command=cmd,
                font=F, fg=G, bg="#111", relief="flat",
                activebackground="#003300", activeforeground=G,
                cursor="hand2", width=width,
                highlightthickness=1, highlightbackground=DG,
                pady=5
            )

        def label(parent, text, size=10, color=G, bold=True):
            weight = "bold" if bold else "normal"
            return tk.Label(parent, text=text, font=("Courier New", size, weight),
                            fg=color, bg=parent["bg"] if hasattr(parent, "__getitem__") else BG)

        # ── Header ───────────────────────────────────────────────
        hdr = tk.Frame(root, bg="#111", pady=12)
        hdr.pack(fill="x")
        label(hdr, "▓ PDF → EXCEL CONVERTER ▓", 13).pack()
        label(hdr, "Bank & Credit Card Statement Specialist", 8, "#555", bold=False).pack()

        # ── Section: Input ───────────────────────────────────────
        sec1 = tk.LabelFrame(root, text=" 1. INPUT ", font=F, fg=DG,
                              bg=PBG, bd=1, relief="solid", padx=10, pady=8)
        sec1.pack(fill="x", padx=15, pady=(12, 4))

        row1 = tk.Frame(sec1, bg=PBG)
        row1.pack(fill="x")
        btn(row1, "Select PDF File", lambda: self.select_path("file"), 16).pack(side="left", padx=(0, 8))
        btn(row1, "Select Folder", lambda: self.select_path("folder"), 14).pack(side="left")

        self.path_label = label(sec1, "No input selected.", 8, "#888", bold=False)
        self.path_label.pack(anchor="w", pady=(6, 0))

        # ── Section: Output ──────────────────────────────────────
        sec2 = tk.LabelFrame(root, text=" 2. OUTPUT FOLDER ", font=F, fg=DG,
                              bg=PBG, bd=1, relief="solid", padx=10, pady=8)
        sec2.pack(fill="x", padx=15, pady=4)

        row2 = tk.Frame(sec2, bg=PBG)
        row2.pack(fill="x")
        btn(row2, "Choose Output Folder", self.select_output_folder, 20).pack(side="left")
        self.out_label = label(sec2, "Default: same folder as each PDF", 8, "#888", bold=False)
        self.out_label.pack(anchor="w", pady=(6, 0))
        self.output_folder = None

        # ── Section: Passwords ───────────────────────────────────
        sec3 = tk.LabelFrame(root, text=" 3. PASSWORDS (optional) ", font=F, fg=DG,
                              bg=PBG, bd=1, relief="solid", padx=10, pady=8)
        sec3.pack(fill="x", padx=15, pady=4)

        row3 = tk.Frame(sec3, bg=PBG)
        row3.pack(fill="x")
        btn(row3, "Configure Passwords", self.configure_passwords, 20).pack(side="left")
        self.pwd_label = label(sec3, "No passwords configured.", 8, "#888", bold=False)
        self.pwd_label.pack(anchor="w", pady=(6, 0))
        self.passwords = []

        # ── Section: Options ─────────────────────────────────────
        sec4 = tk.LabelFrame(root, text=" 4. OPTIONS ", font=F, fg=DG,
                              bg=PBG, bd=1, relief="solid", padx=10, pady=8)
        sec4.pack(fill="x", padx=15, pady=4)

        opts_row = tk.Frame(sec4, bg=PBG)
        opts_row.pack(fill="x")

        # Extraction mode
        mode_frame = tk.Frame(opts_row, bg=PBG)
        mode_frame.pack(side="left", padx=(0, 30))
        label(mode_frame, "EXTRACTION MODE", 8).pack(anchor="w")
        self.extraction_mode = tk.StringVar(value="stream")
        modes = [
            ("Stream  — borderless / bank statements", "stream"),
            ("Lattice — visible table borders", "lattice"),
            ("Auto    — try both, merge results", "auto"),
        ]
        for txt, val in modes:
            tk.Radiobutton(
                mode_frame, text=txt, variable=self.extraction_mode, value=val,
                font=FL, fg=G, bg=PBG, selectcolor=BG,
                activebackground=PBG, activeforeground=G
            ).pack(anchor="w")

        # Sheet layout
        sheet_frame = tk.Frame(opts_row, bg=PBG)
        sheet_frame.pack(side="left")
        label(sheet_frame, "SHEET LAYOUT", 8).pack(anchor="w")
        self.save_option = tk.StringVar(value="single")
        layouts = [
            ("Single sheet (all pages merged)", "single"),
            ("Separate tab per page/table", "multiple"),
        ]
        for txt, val in layouts:
            tk.Radiobutton(
                sheet_frame, text=txt, variable=self.save_option, value=val,
                font=FL, fg=G, bg=PBG, selectcolor=BG,
                activebackground=PBG, activeforeground=G
            ).pack(anchor="w")

        # ── Convert button ────────────────────────────────────────
        self.convert_button = btn(root, "▶  CONVERT ALL", self.start_conversion, 22)
        self.convert_button.pack(pady=(10, 4))
        self.convert_button.config(state=tk.DISABLED, font=("Courier New", 11, "bold"), pady=8)

        # ── Progress ──────────────────────────────────────────────
        prog_frame = tk.Frame(root, bg=BG)
        prog_frame.pack(fill="x", padx=15, pady=(2, 0))

        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(prog_frame, variable=self.progress_var,
                                             maximum=100, length=640)
        style = ttk.Style()
        style.theme_use("default")
        style.configure("green.Horizontal.TProgressbar",
                         troughcolor="#111", background=G, thickness=8)
        self.progress_bar.config(style="green.Horizontal.TProgressbar")
        self.progress_bar.pack(fill="x")

        # ── Log window ────────────────────────────────────────────
        log_frame = tk.Frame(root, bg=BG)
        log_frame.pack(fill="both", expand=True, padx=15, pady=(4, 10))

        self.log_text = tk.Text(
            log_frame, height=7, font=("Courier New", 8), bg="#0a0a0a",
            fg="#00cc33", insertbackground=G, relief="flat",
            state=tk.DISABLED, wrap="word",
            highlightthickness=1, highlightbackground=DG
        )
        scrollbar = tk.Scrollbar(log_frame, command=self.log_text.yview, bg="#111")
        self.log_text.configure(yscrollcommand=scrollbar.set)
        scrollbar.pack(side="right", fill="y")
        self.log_text.pack(side="left", fill="both", expand=True)

        self.paths_to_process = []
        self.log("System ready. Select a PDF or folder to begin.")

    # ── Logging ──────────────────────────────────────────────────
    def log(self, msg, tag=None):
        self.log_text.config(state=tk.NORMAL)
        prefix = {"ok": "✔ ", "err": "✘ ", "warn": "⚠ ", None: "  "}.get(tag, "  ")
        colors = {"ok": "#00FF41", "err": "#FF4444", "warn": "#FFAA00", None: "#00cc33"}
        color = colors.get(tag, "#00cc33")

        self.log_text.tag_configure(str(tag), foreground=color)
        self.log_text.insert(tk.END, prefix + msg + "\n", str(tag))
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.root.update_idletasks()

    # ── Path Selection ────────────────────────────────────────────
    def select_path(self, mode):
        self.paths_to_process = []
        if mode == "file":
            fp = filedialog.askopenfilename(title="Select PDF File",
                                            filetypes=[("PDF Files", "*.pdf")])
            if fp:
                self.paths_to_process.append(fp)
                self.path_label.config(text=f"File: {os.path.basename(fp)}")
                self.convert_button.config(state=tk.NORMAL)
                self.log(f"Selected file: {os.path.basename(fp)}")
        else:
            folder = filedialog.askdirectory(title="Select Folder with PDFs")
            if folder:
                self.paths_to_process = [
                    os.path.join(folder, f) for f in os.listdir(folder)
                    if f.lower().endswith(".pdf")
                ]
                count = len(self.paths_to_process)
                self.path_label.config(text=f"Folder: {folder}  [{count} PDFs]")
                if count:
                    self.convert_button.config(state=tk.NORMAL)
                    self.log(f"Found {count} PDF(s) in folder.")
                else:
                    messagebox.showinfo("No PDFs", "No PDF files found in that folder.")
                    self.convert_button.config(state=tk.DISABLED)

    def select_output_folder(self):
        folder = filedialog.askdirectory(title="Select Output Folder")
        if folder:
            self.output_folder = folder
            self.out_label.config(text=f"Output: {folder}")
            self.log(f"Output folder set: {folder}")

    # ── Password Config ───────────────────────────────────────────
    def configure_passwords(self):
        choice = messagebox.askyesno(
            "Password Source",
            "Load passwords from an Excel file?\n\n"
            "Yes → pick an Excel file (passwords in column A)\n"
            "No  → type them manually"
        )
        if choice:
            fp = filedialog.askopenfilename(title="Select Password List",
                                            filetypes=[("Excel Files", "*.xlsx *.xls")])
            if fp:
                try:
                    df = pd.read_excel(fp, header=None)
                    self.passwords = [str(p) for p in df.iloc[:, 0].tolist() if pd.notna(p)]
                    self.pwd_label.config(text=f"{len(self.passwords)} password(s) from file.")
                    self.log(f"Loaded {len(self.passwords)} passwords from Excel.")
                except Exception as e:
                    messagebox.showerror("Error", f"Could not read password file:\n{e}")
        else:
            raw = simpledialog.askstring(
                "Enter Passwords",
                "Separate multiple passwords with commas or newlines:",
                parent=self.root
            )
            if raw:
                self.passwords = [p.strip() for p in raw.replace(",", "\n").splitlines() if p.strip()]
                self.pwd_label.config(text=f"{len(self.passwords)} password(s) entered.")
                self.log(f"Manually entered {len(self.passwords)} passwords.")
            else:
                self.passwords = []
                self.pwd_label.config(text="No passwords configured.")

    # ── Conversion ────────────────────────────────────────────────
    def start_conversion(self):
        """Launch conversion in a background thread to keep the UI responsive."""
        if not self.paths_to_process:
            messagebox.showerror("Error", "No PDF selected.")
            return
        self.convert_button.config(state=tk.DISABLED)
        self.progress_var.set(0)
        thread = threading.Thread(target=self._run_batch, daemon=True)
        thread.start()

    def _run_batch(self):
        total = len(self.paths_to_process)
        ok_count = 0
        fail_count = 0

        for i, fp in enumerate(self.paths_to_process):
            self.log(f"Processing [{i+1}/{total}]: {os.path.basename(fp)}")
            success = self._process_single_pdf(fp)
            if success:
                ok_count += 1
            else:
                fail_count += 1
            self.progress_var.set((i + 1) / total * 100)

        # Final summary on UI thread
        summary = f"Done — {ok_count} converted, {fail_count} failed."
        self.log(summary, tag="ok" if fail_count == 0 else "warn")
        self.root.after(0, lambda: messagebox.showinfo("Batch Complete", summary))
        self.root.after(0, lambda: self.convert_button.config(state=tk.NORMAL))

    def _read_pdf_with_mode(self, file_path, password=None):
        """
        Attempt to read a PDF using the selected extraction mode.
        Returns a list of DataFrames, or raises on failure.
        """
        kwargs = dict(
            pages="all",
            multiple_tables=True,
            pandas_options={"header": None},
            silent=True,
        )
        if password:
            kwargs["password"] = password

        mode = self.extraction_mode.get()

        if mode == "lattice":
            return read_pdf(file_path, lattice=True, stream=False, **kwargs)
        elif mode == "stream":
            return read_pdf(file_path, lattice=False, stream=True, **kwargs)
        else:  # auto — try stream first, fall back to lattice, merge
            results = []
            for use_stream in (True, False):
                try:
                    tables = read_pdf(file_path, lattice=not use_stream,
                                      stream=use_stream, **kwargs)
                    if tables:
                        results.extend(tables)
                except Exception:
                    pass
            if not results:
                raise RuntimeError("No tables found with either extraction mode.")
            return results

    def _process_single_pdf(self, file_path):
        """
        Try to extract tables from one PDF. Returns True on success.
        """
        tables = None

        def attempt(password=None):
            return self._read_pdf_with_mode(file_path, password)

        # --- Try without password ---
        try:
            tables = attempt()
        except Exception as e:
            err = str(e).lower()

            # --- Password required? ---
            is_pwd_err = any(kw in err for kw in
                             ("password", "encrypted", "decrypt", "security",
                              "access denied", "authentication"))

            if is_pwd_err:
                if not self.passwords:
                    self.log(f"'{os.path.basename(file_path)}' is password-protected "
                             f"but no passwords are configured.", tag="err")
                    return False

                cracked = False
                for pwd in self.passwords:
                    try:
                        tables = attempt(password=pwd)
                        self.log(f"Password accepted for '{os.path.basename(file_path)}'.", tag="ok")
                        cracked = True
                        break
                    except Exception:
                        continue

                if not cracked:
                    self.log(f"All passwords failed for '{os.path.basename(file_path)}'.", tag="err")
                    return False
            else:
                self.log(f"Could not read '{os.path.basename(file_path)}': {e}", tag="err")
                return False

        # --- Filter out empty/junk tables ---
        if tables:
            tables = [t for t in tables if not t.dropna(how="all").empty]

        if not tables:
            self.log(f"No usable table data found in '{os.path.basename(file_path)}'.", tag="warn")
            return False

        # --- Determine output path ---
        base_name = os.path.splitext(os.path.basename(file_path))[0] + ".xlsx"
        if self.output_folder:
            output_path = os.path.join(self.output_folder, base_name)
        else:
            output_path = os.path.join(os.path.dirname(file_path), base_name)

        # --- Save ---
        try:
            self._save_to_excel(tables, output_path)
            self.log(
                f"Saved {len(tables)} table(s) → {os.path.basename(output_path)}",
                tag="ok"
            )
            return True
        except Exception as e:
            self.log(f"Failed to write '{os.path.basename(output_path)}': {e}", tag="err")
            return False

    def _save_to_excel(self, tables, output_path):
        if self.save_option.get() == "single":
            combined = pd.concat(tables, ignore_index=True)
            combined.to_excel(output_path, index=False, header=False)
        else:
            with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
                for i, table in enumerate(tables):
                    sheet = f"Table_{i+1}"
                    table.to_excel(writer, sheet_name=sheet, index=False, header=False)


if __name__ == "__main__":
    root = tk.Tk()
    app = PDFToExcelConverter(root)
    root.mainloop()
