import os
import sys
import subprocess
import threading
from datetime import date, datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox


APP_TITLE = "Cotality Launcher"
APP_VERSION = "v.3.0"

# Script names expected to live next to this launcher.
TEMPLATE_BUILDER = "CoreLogic_TemplateBuilder.py"
UPLOAD_TAKEOFFS = "CoreLogic_Upload_Takeoffs.py"
UPLOAD_SIMPLIFIED = "CoreLogic_Upload_Simplified.py"
BUILDING_VALUE_SUMMARY = "CoreLogic_BuildingValueSummary.py"
BUILDING_WRITEUPS = "CoreLogic_BuildingWriteups.py"
SUPPORT_FOLDER_NAMES = ("Cotality API", "Launcher Files")
PHOTOS_FOR_REPORT_DIRNAME = "PhotosForReport"
PHOTOS_FOR_REPORT_ENTRY = "run_app.py"



def sanitize_filename(text: str, default: str = "Valuation") -> str:
    bad = '<>:"/\\|?*'
    s = str(text or "").strip()
    if not s:
        s = default
    for ch in bad:
        s = s.replace(ch, "_")
    s = s.replace(" ", "_")
    while "__" in s:
        s = s.replace("__", "_")
    return s.strip("._") or default


def is_frozen() -> bool:
    return getattr(sys, "frozen", False)


def app_dir() -> str:
    if is_frozen():
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def _first_existing_dir(candidates: list[str], required_file: str | None = None) -> str | None:
    for candidate in candidates:
        if not candidate:
            continue
        if required_file:
            if os.path.isfile(os.path.join(candidate, required_file)):
                return candidate
        elif os.path.isdir(candidate):
            return candidate
    return None


def support_dir() -> str:
    if not is_frozen():
        return app_dir()

    base = app_dir()
    candidates = [os.path.join(base, name) for name in SUPPORT_FOLDER_NAMES]
    candidates.append(base)
    found = _first_existing_dir(candidates, required_file=TEMPLATE_BUILDER)
    return found or base


def photos_for_report_dir() -> str:
    base = app_dir()
    candidates = [
        os.path.join(support_dir(), PHOTOS_FOR_REPORT_DIRNAME),
        os.path.join(base, PHOTOS_FOR_REPORT_DIRNAME),
        os.path.normpath(os.path.join(base, "..", PHOTOS_FOR_REPORT_DIRNAME)),
    ]
    found = _first_existing_dir(candidates, required_file=PHOTOS_FOR_REPORT_ENTRY)
    return found or candidates[0]


def default_output_path(target_folder: str, valuation_name: str, workflow_label: str, ext: str = ".xlsx", include_time: bool = False) -> str:
    safe_name = sanitize_filename(valuation_name or "Workbook", default="Workbook")
    safe_flow = sanitize_filename(workflow_label or "Workflow", default="Workflow")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S") if include_time else date.today().strftime("%Y%m%d")
    ext = ext or ".xlsx"
    if not ext.startswith("."):
        ext = f".{ext}"
    filename = f"{safe_name}_{safe_flow}_{stamp}{ext}"
    return os.path.join(target_folder, filename)


class LauncherApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1000x635")
        self.minsize(1000, 635)

        self.target_folder_var = tk.StringVar(value="")
        self.valuation_name_var = tk.StringVar()
        self.last_workbook_var = tk.StringVar()
        self.python_exe_var = tk.StringVar(value=self._default_python_exe())
        self.status_var = tk.StringVar(value="Ready.")

        self._build_ui()

    def _default_python_exe(self) -> str:
        if not is_frozen() and sys.executable:
            return sys.executable
        return "python"

    def _build_ui(self) -> None:
        pad = {"padx": 8, "pady": 6}

        self.geometry("1200x800")
        self.minsize(500, 500)

        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass

        style.configure("Title.TLabel", font=("Segoe UI", 18, "bold"))
        style.configure("Subtitle.TLabel", font=("Segoe UI", 10), foreground="#555555")
        style.configure("Help.TLabel", font=("Segoe UI", 9), foreground="#666666")
        style.configure("Section.TLabelframe", padding=10)
        style.configure("Section.TLabelframe.Label", font=("Segoe UI", 10, "bold"))
        style.configure("Normal.TEntry", fieldbackground="white")
        style.configure("Required.TEntry", fieldbackground="#FFF2CC")
        style.configure("Requirements.TLabel", font=("Segoe UI", 9, "bold"), foreground="#7A3E00")
        style.configure("Version.TLabel", font=("Segoe UI", 10, "bold"), foreground="#555555")

        outer = ttk.Frame(self)
        outer.pack(fill="both", expand=True)
        outer.columnconfigure(0, weight=1)
        outer.rowconfigure(0, weight=1)

        canvas = tk.Canvas(outer, highlightthickness=0)
        vscroll = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        hscroll = ttk.Scrollbar(outer, orient="horizontal", command=canvas.xview)
        canvas.configure(yscrollcommand=vscroll.set, xscrollcommand=hscroll.set)

        canvas.grid(row=0, column=0, sticky="nsew")
        vscroll.grid(row=0, column=1, sticky="ns")
        hscroll.grid(row=1, column=0, sticky="ew")

        frm = ttk.Frame(canvas, padding=14)
        canvas_window = canvas.create_window((0, 0), window=frm, anchor="nw")

        def _update_scrollregion(_event=None) -> None:
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _resize_content(event) -> None:
            req_width = frm.winfo_reqwidth()
            canvas.itemconfigure(canvas_window, width=max(event.width, req_width))
            canvas.configure(scrollregion=canvas.bbox("all"))

        def _on_mousewheel(event) -> None:
            if event.delta:
                canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

        frm.bind("<Configure>", _update_scrollregion)
        canvas.bind("<Configure>", _resize_content)
        canvas.bind_all("<MouseWheel>", _on_mousewheel)

        title = ttk.Label(frm, text="Cotality Launcher", style="Title.TLabel")
        title.grid(row=0, column=0, columnspan=3, sticky="w", **pad)

        version = ttk.Label(frm, text=APP_VERSION, style="Version.TLabel")
        version.grid(row=0, column=3, sticky="e", **pad)

        subtitle = ttk.Label(
            frm,
            text="Select a client folder, enter valuation details, then choose the workflow you want to run.",
            style="Subtitle.TLabel",
        )
        subtitle.grid(row=1, column=0, columnspan=4, sticky="w", **pad)

        # -----------------------------
        # Inputs
        # -----------------------------
        inputs_hdr = tk.Label(
            frm,
            text=" Inputs ",
            font=("Segoe UI", 10, "bold"),
            bg="#D9EAF7",
            anchor="w",
        )
        inputs_hdr.grid(row=2, column=0, columnspan=4, sticky="ew", padx=8, pady=(12, 0))

        inputs = ttk.Frame(frm)
        inputs.grid(row=3, column=0, columnspan=4, sticky="ew", padx=8, pady=(4, 10))

        ttk.Label(inputs, text="Target Folder").grid(row=0, column=0, sticky="w", **pad)
        self.target_folder_entry = ttk.Entry(inputs, textvariable=self.target_folder_var, width=90, style="Normal.TEntry")
        self.target_folder_entry.grid(row=0, column=1, columnspan=2, sticky="ew", **pad)
        ttk.Button(inputs, text="Browse...", command=self.browse_target_folder).grid(row=0, column=3, sticky="ew", **pad)

        ttk.Label(inputs, text="Valuation Name").grid(row=1, column=0, sticky="w", **pad)
        self.valuation_name_entry = ttk.Entry(inputs, textvariable=self.valuation_name_var, width=50, style="Normal.TEntry")
        self.valuation_name_entry.grid(row=1, column=1, columnspan=2, sticky="ew", **pad)

        ttk.Label(inputs, text="Python EXE").grid(row=2, column=0, sticky="w", **pad)
        self.python_exe_entry = ttk.Entry(inputs, textvariable=self.python_exe_var, width=90, style="Normal.TEntry")
        self.python_exe_entry.grid(row=2, column=1, columnspan=2, sticky="ew", **pad)
        ttk.Button(inputs, text="Browse...", command=self.browse_python_exe).grid(row=2, column=3, sticky="ew", **pad)

        ttk.Label(inputs, text="Selected Workbook").grid(row=3, column=0, sticky="w", **pad)
        self.last_workbook_entry = ttk.Entry(inputs, textvariable=self.last_workbook_var, width=90, style="Normal.TEntry")
        self.last_workbook_entry.grid(row=3, column=1, columnspan=2, sticky="ew", **pad)
        ttk.Button(inputs, text="Browse...", command=self.browse_last_workbook).grid(row=3, column=3, sticky="ew", **pad)

        ttk.Label(
            inputs,
            text="Used for Upload actions. Auto-fills after Build actions.",
            style="Help.TLabel",
        ).grid(row=4, column=1, columnspan=3, sticky="w", padx=8, pady=(0, 6))
        self.requirements_var = tk.StringVar(value="Required inputs will appear here when you hover over a workflow button.")
        ttk.Label(
            inputs,
            textvariable=self.requirements_var,
            style="Requirements.TLabel",
        ).grid(row=5, column=0, columnspan=4, sticky="w", padx=8, pady=(4, 8))


        for i in range(4):
            inputs.columnconfigure(i, weight=1 if i in (1, 2) else 0)

        # -----------------------------
        # Create / Update Valuations
        # -----------------------------
        workflows_hdr = tk.Label(
            frm,
            text=" Create / Update Valuations ",
            font=("Segoe UI", 10, "bold"),
            bg="#E2F0D9",
            anchor="w",
        )
        workflows_hdr.grid(row=4, column=0, columnspan=4, sticky="ew", padx=8, pady=(6, 0))

        workflows = ttk.Frame(frm)
        workflows.grid(row=5, column=0, columnspan=4, sticky="ew", padx=8, pady=(4, 10))

        # Takeoffs
        takeoffs = ttk.LabelFrame(workflows, text="Takeoffs", style="Section.TLabelframe")
        takeoffs.grid(row=0, column=0, sticky="nsew", padx=6, pady=6)
        ttk.Label(
            takeoffs,
            text="Detailed material-level valuation using Data_Input + Takeoff_Input.",
            style="Help.TLabel",
            wraplength=250,
            justify="left",
        ).grid(row=0, column=0, columnspan=2, sticky="w", **pad)
        
        self.btn_build_takeoffs = ttk.Button(takeoffs, text="Build Takeoffs Workbook", command=self.build_takeoffs)
        self.btn_build_takeoffs.grid(row=1, column=0, sticky="ew", **pad)

        self.btn_upload_takeoffs = ttk.Button(takeoffs, text="Upload Takeoffs Workbook", command=self.upload_takeoffs_or_update)
        self.btn_upload_takeoffs.grid(row=1, column=1, sticky="ew", **pad)

        # Simplified
        simplified = ttk.LabelFrame(workflows, text="Simplified", style="Section.TLabelframe")
        simplified.grid(row=0, column=1, sticky="nsew", padx=6, pady=6)
        ttk.Label(
            simplified,
            text="Section-level / bulk valuation workflow without takeoff materials.",
            style="Help.TLabel",
            wraplength=250,
            justify="left",
        ).grid(row=0, column=0, columnspan=2, sticky="w", **pad)
        self.btn_build_simplified = ttk.Button(simplified, text="Build Simplified Workbook", command=self.build_simplified)
        self.btn_build_simplified.grid(row=1, column=0, sticky="ew", **pad)

        self.btn_upload_simplified = ttk.Button(simplified, text="Upload Simplified Workbook", command=self.upload_simplified)
        self.btn_upload_simplified.grid(row=1, column=1, sticky="ew", **pad)

        # Update
        update = ttk.LabelFrame(workflows, text="Update", style="Section.TLabelframe")
        update.grid(row=0, column=2, sticky="nsew", padx=6, pady=6)
        ttk.Label(
            update,
            text="Pull an existing valuation by Valuation Name, edit it, then upload as a new valuation.",
            style="Help.TLabel",
            wraplength=250,
            justify="left",
        ).grid(row=0, column=0, columnspan=2, sticky="w", **pad)
        self.btn_build_update = ttk.Button(update, text="Build Update Workbook", command=self.build_update)
        self.btn_build_update.grid(row=1, column=0, sticky="ew", **pad)

        self.btn_upload_update = ttk.Button(update, text="Upload Updated Workbook", command=self.upload_takeoffs_or_update)
        self.btn_upload_update.grid(row=1, column=1, sticky="ew", **pad)

        workflows.columnconfigure(0, weight=1, uniform="workflow_cards")
        workflows.columnconfigure(1, weight=1, uniform="workflow_cards")
        workflows.columnconfigure(2, weight=1, uniform="workflow_cards")

        # -----------------------------
        # Reporting
        # -----------------------------
        reporting_hdr = tk.Label(
            frm,
            text=" Reporting ",
            font=("Segoe UI", 10, "bold"),
            bg="#FCE4D6",
            anchor="w",
        )
        reporting_hdr.grid(row=6, column=0, columnspan=4, sticky="ew", padx=8, pady=(6, 0))

        reporting = ttk.Frame(frm)
        reporting.grid(row=7, column=0, columnspan=4, sticky="ew", padx=8, pady=(4, 10))

        summary = ttk.LabelFrame(reporting, text="Value Summary Table", style="Section.TLabelframe")
        summary.grid(row=0, column=0, sticky="ew", padx=6, pady=6)
        ttk.Label(
            summary,
            text="Creates a building-level value summary workbook. No upload required.",
            style="Help.TLabel",
            wraplength=260,
            justify="left",
        ).grid(row=0, column=0, sticky="w", **pad)
        self.btn_build_value_summary = ttk.Button(summary, text="Build Value Summary Table", command=self.build_value_summary)
        self.btn_build_value_summary.grid(row=1, column=0, sticky="ew", **pad)
        summary.columnconfigure(0, weight=1)

        writeups = ttk.LabelFrame(reporting, text="Building Write-Ups", style="Section.TLabelframe")
        writeups.grid(row=0, column=1, sticky="ew", padx=6, pady=6)
        ttk.Label(
            writeups,
            text="Creates formal building write-ups in Word and text for the selected valuation. No upload required.",
            style="Help.TLabel",
            wraplength=290,
            justify="left",
        ).grid(row=0, column=0, sticky="w", **pad)
        self.btn_build_building_writeups = ttk.Button(
            writeups,
            text="Build Building Write-Ups",
            command=self.build_building_writeups,
        )
        self.btn_build_building_writeups.grid(row=1, column=0, sticky="ew", **pad)
        writeups.columnconfigure(0, weight=1)

        photos = ttk.LabelFrame(reporting, text="Photo Gallery", style="Section.TLabelframe")
        photos.grid(row=0, column=2, sticky="ew", padx=6, pady=6)
        ttk.Label(
            photos,
            text="Launches the PhotosForReport tool as a standalone window for report photo galleries.",
            style="Help.TLabel",
            wraplength=260,
            justify="left",
        ).grid(row=0, column=0, sticky="w", **pad)
        self.btn_launch_photo_gallery = ttk.Button(
            photos,
            text="Open Photo Gallery Tool",
            command=self.launch_photo_gallery,
        )
        self.btn_launch_photo_gallery.grid(row=1, column=0, sticky="ew", **pad)
        photos.columnconfigure(0, weight=1)

        reporting.columnconfigure(0, weight=1, uniform="reporting_cards")
        reporting.columnconfigure(1, weight=1, uniform="reporting_cards")
        reporting.columnconfigure(2, weight=1, uniform="reporting_cards")

        # -----------------------------
        # Status
        # -----------------------------
        status_bar = ttk.Label(frm, textvariable=self.status_var, relief="sunken", anchor="w")
        status_bar.grid(row=8, column=0, columnspan=4, sticky="ew", padx=8, pady=(10, 0))

        self._bind_requirement_hints()

        for i in range(4):
            frm.columnconfigure(i, weight=1)
        
    def _clear_required_highlights(self) -> None:
        for widget in [
            self.target_folder_entry,
            self.valuation_name_entry,
            self.python_exe_entry,
            self.last_workbook_entry,
        ]:
            widget.configure(style="Normal.TEntry")


    def _show_requirements(self, text: str, widgets: list) -> None:
        self.requirements_var.set(text)
        self._clear_required_highlights()
        for widget in widgets:
            widget.configure(style="Required.TEntry")


    def _reset_requirements(self, _event=None) -> None:
        self.requirements_var.set("Required inputs will appear here when you hover over a workflow button.")
        self._clear_required_highlights()


    def _bind_requirement_hints(self) -> None:
        bindings = [
            (
                self.btn_build_takeoffs,
                "Required: Target Folder, Valuation Name, Python EXE",
                [self.target_folder_entry, self.valuation_name_entry, self.python_exe_entry],
            ),
            (
                self.btn_upload_takeoffs,
                "Required: Selected Workbook, Python EXE",
                [self.last_workbook_entry, self.python_exe_entry],
            ),
            (
                self.btn_build_simplified,
                "Required: Target Folder, Valuation Name, Python EXE",
                [self.target_folder_entry, self.valuation_name_entry, self.python_exe_entry],
            ),
            (
                self.btn_upload_simplified,
                "Required: Selected Workbook, Python EXE",
                [self.last_workbook_entry, self.python_exe_entry],
            ),
            (
                self.btn_build_update,
                "Required: Target Folder, Valuation Name, Python EXE",
                [self.target_folder_entry, self.valuation_name_entry, self.python_exe_entry],
            ),
            (
                self.btn_upload_update,
                "Required: Selected Workbook, Python EXE",
                [self.last_workbook_entry, self.python_exe_entry],
            ),
            (
                self.btn_build_value_summary,
                "Required: Target Folder, Valuation Name, Python EXE",
                [self.target_folder_entry, self.valuation_name_entry, self.python_exe_entry],
            ),
            (
                self.btn_build_building_writeups,
                "Required: Target Folder, Valuation Name, Python EXE",
                [self.target_folder_entry, self.valuation_name_entry, self.python_exe_entry],
            ),
            (
                self.btn_launch_photo_gallery,
                "Required: Python EXE",
                [self.python_exe_entry],
            ),
        ]

        for button, text, widgets in bindings:
            button.bind("<Enter>", lambda e, t=text, w=widgets: self._show_requirements(t, w))
            button.bind("<Leave>", self._reset_requirements)
            button.bind("<FocusIn>", lambda e, t=text, w=widgets: self._show_requirements(t, w))
            button.bind("<FocusOut>", self._reset_requirements)
    

    def browse_target_folder(self) -> None:
        candidates = [
            os.path.join(
                os.path.expanduser("~"),
                "StempleCrites",
                "ServiceHub - Documents",
                "Clients Prospects",
            ),
            os.path.join(
                os.path.expanduser("~"),
                "OneDrive - StempleCrites",
                "ServiceHub - Documents",
                "Clients Prospects",
            ),
        ]

        default_client_root = next((p for p in candidates if os.path.isdir(p)), app_dir())

        initial_dir = self.target_folder_var.get().strip() or default_client_root
        folder = filedialog.askdirectory(
            title="Select target folder",
            initialdir=initial_dir,
        )
        if folder:
            self.target_folder_var.set(folder)




    def browse_python_exe(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Python executable",
            filetypes=[("Executable", "*.exe"), ("All files", "*.*")],
        )
        if path:
            self.python_exe_var.set(path)

    def browse_last_workbook(self) -> None:
        path = filedialog.askopenfilename(
            title="Select workbook to Upload",
            filetypes=[("Excel Workbook", "*.xlsx *.xlsm"), ("All files", "*.*")],
            initialdir=self.target_folder_var.get() or os.getcwd(),
        )
        if path:
            self.last_workbook_var.set(path)

    def _validate_common(self) -> tuple[str, str, str]:
        target_folder = self.target_folder_var.get().strip()
        valuation_name = self.valuation_name_var.get().strip()
        python_exe = self.python_exe_var.get().strip()

        if not target_folder:
            raise ValueError("Choose a target folder.")
        if not os.path.isdir(target_folder):
            raise ValueError("Target folder does not exist.")
        if not valuation_name:
            raise ValueError("Enter a valuation name.")
        if not python_exe:
            raise ValueError("Enter a Python executable or 'python'.")

        return target_folder, valuation_name, python_exe

    def _script_path(self, filename: str) -> str:
        path = os.path.join(support_dir(), filename)
        if not os.path.isfile(path):
            raise FileNotFoundError(f"Required script not found: {path}")
        return path

    def _launch_detached(self, cmd: list[str], cwd: str) -> None:
        def worker() -> None:
            try:
                creationflags = 0
                if os.name == "nt":
                    creationflags |= getattr(subprocess, "CREATE_NEW_PROCESS_GROUP", 0)
                    creationflags |= getattr(subprocess, "CREATE_NO_WINDOW", 0)

                proc = subprocess.Popen(
                    cmd,
                    cwd=cwd,
                    stdout=subprocess.PIPE,
                    stderr=subprocess.PIPE,
                    text=True,
                    creationflags=creationflags,
                )

                try:
                    stdout, stderr = proc.communicate(timeout=2)
                except subprocess.TimeoutExpired:
                    self._set_status("Tool launched.")
                    return

                stdout = (stdout or "").strip()
                stderr = (stderr or "").strip()

                if proc.returncode not in (0, None):
                    msg = f"Exit code: {proc.returncode}\n\nSTDOUT:\n{stdout}\n\nSTDERR:\n{stderr}"
                    self.after(0, lambda: messagebox.showerror("Tool Launch Failed", msg))
                    self._set_status("Tool launch failed.")
                    return

                self._set_status("Tool launched.")
                if stdout or stderr:
                    msg = f"STDOUT:\n{stdout}\n\nSTDERR:\n{stderr}"
                    self.after(0, lambda: messagebox.showinfo("Tool Output", msg))

            except Exception as e:
                self.after(0, lambda: messagebox.showerror(APP_TITLE, str(e)))
                self._set_status("Tool launch failed.")

        threading.Thread(target=worker, daemon=True).start()

    def _run_subprocess_async(self, cmd: list[str], on_success=None, open_path: str | None = None, cwd: str | None = None) -> None:
        def worker() -> None:
            self._set_status("Running command...")
            try:
                result = subprocess.run(
                    cmd,
                    cwd=cwd or support_dir(),
                    capture_output=True,
                    text=True,
                    check=False,
                )
                stdout = (result.stdout or "").strip()
                stderr = (result.stderr or "").strip()

                if result.returncode != 0:
                    msg = f"Exit code: {result.returncode}\n\nSTDOUT:\n{stdout}\n\nSTDERR:\n{stderr}"
                    self.after(0, lambda: messagebox.showerror("Command Failed", msg))
                    self._set_status("Command failed.")
                    return

                self._set_status("Command completed successfully.")

                if on_success:
                    self.after(0, on_success)

                if open_path and os.path.isfile(open_path):
                    try:
                        os.startfile(open_path)
                    except Exception:
                        pass

                if stdout:
                    self.after(0, lambda: messagebox.showinfo("Completed", stdout))

            except Exception as e:
                self.after(0, lambda: messagebox.showerror("Launcher Error", str(e)))
                self._set_status("Launcher error.")

        threading.Thread(target=worker, daemon=True).start()


    def _set_status(self, text: str) -> None:
        self.after(0, lambda: self.status_var.set(text))

    def build_takeoffs(self) -> None:
        try:
            target_folder, valuation_name, python_exe = self._validate_common()
            out_path = default_output_path(target_folder, valuation_name, "Takeoffs")
            script = self._script_path(TEMPLATE_BUILDER)
            self.last_workbook_var.set(out_path)
            cmd = [python_exe, script, "full", out_path, valuation_name]
            self._run_subprocess_async(cmd, open_path=out_path, cwd=support_dir())
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))

    def build_simplified(self) -> None:
        try:
            target_folder, valuation_name, python_exe = self._validate_common()
            out_path = default_output_path(target_folder, valuation_name, "Simplified")
            script = self._script_path(TEMPLATE_BUILDER)
            self.last_workbook_var.set(out_path)
            cmd = [python_exe, script, "bulk", out_path, valuation_name]
            self._run_subprocess_async(cmd, open_path=out_path, cwd=support_dir())
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))

    def build_update(self) -> None:
        try:
            target_folder, valuation_name, python_exe = self._validate_common()
            out_path = default_output_path(target_folder, valuation_name, "Update")
            script = self._script_path(TEMPLATE_BUILDER)
            self.last_workbook_var.set(out_path)
            cmd = [python_exe, script, "importlookup", out_path, valuation_name]
            self._run_subprocess_async(cmd, open_path=out_path, cwd=support_dir())
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))

    def build_value_summary(self) -> None:
        try:
            target_folder, valuation_name, python_exe = self._validate_common()
            out_path = default_output_path(target_folder, valuation_name, "BuildingValueSummary")
            script = self._script_path(BUILDING_VALUE_SUMMARY)
            self.last_workbook_var.set(out_path)
            cmd = [python_exe, script, out_path, valuation_name]
            self._run_subprocess_async(cmd, open_path=out_path, cwd=support_dir())
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))

    def build_building_writeups(self) -> None:
        try:
            target_folder, valuation_name, python_exe = self._validate_common()
            stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            out_path = os.path.join(
                target_folder,
                f"{sanitize_filename(valuation_name or 'Valuation', default='Valuation')}_BuildingWriteups_{stamp}.docx",
            )
            txt_path = os.path.splitext(out_path)[0] + ".txt"
            audit_path = os.path.splitext(out_path)[0] + "_audit.txt"
            script = self._script_path(BUILDING_WRITEUPS)
            cmd = [python_exe, script, out_path, valuation_name]
            def _open_outputs() -> None:
                for candidate in [out_path, txt_path, audit_path]:
                    if os.path.isfile(candidate):
                        try:
                            os.startfile(candidate)
                        except Exception:
                            pass
                        break

            self._run_subprocess_async(cmd, on_success=_open_outputs, open_path=None, cwd=support_dir())
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))

    def launch_photo_gallery(self) -> None:
        try:
            python_exe = self.python_exe_var.get().strip()
            if not python_exe:
                raise ValueError("Enter a Python executable or 'python'.")

            tool_dir = photos_for_report_dir()
            if not os.path.isdir(tool_dir):
                raise FileNotFoundError(f"PhotosForReport folder not found: {tool_dir}")

            entry_path = os.path.join(tool_dir, PHOTOS_FOR_REPORT_ENTRY)
            if not os.path.isfile(entry_path):
                raise FileNotFoundError(f"PhotosForReport entry script not found: {entry_path}")

            self._launch_detached([python_exe, PHOTOS_FOR_REPORT_ENTRY], cwd=tool_dir)
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))

    def upload_takeoffs_or_update(self) -> None:
        try:
            python_exe = self.python_exe_var.get().strip()
            if not python_exe:
                raise ValueError("Enter a Python executable or 'python'.")
            workbook_path = self.last_workbook_var.get().strip()
            if not workbook_path:
                raise ValueError("No workbook selected. Build or browse to a workbook first.")
            if not os.path.isfile(workbook_path):
                raise FileNotFoundError(f"Workbook not found: {workbook_path}")
            script = self._script_path(UPLOAD_TAKEOFFS)
            cmd = [python_exe, script, workbook_path]
            self._run_subprocess_async(cmd, cwd=support_dir())
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))

    def upload_simplified(self) -> None:
        try:
            python_exe = self.python_exe_var.get().strip()
            if not python_exe:
                raise ValueError("Enter a Python executable or 'python'.")
            workbook_path = self.last_workbook_var.get().strip()
            if not workbook_path:
                raise ValueError("No workbook selected. Build or browse to a workbook first.")
            if not os.path.isfile(workbook_path):
                raise FileNotFoundError(f"Workbook not found: {workbook_path}")
            script = self._script_path(UPLOAD_SIMPLIFIED)
            cmd = [python_exe, script, workbook_path]
            self._run_subprocess_async(cmd, cwd=support_dir())
        except Exception as e:
            messagebox.showerror(APP_TITLE, str(e))


if __name__ == "__main__":
    app = LauncherApp()
    app.mainloop()
