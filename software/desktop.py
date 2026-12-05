"""Windows desktop interface for the existing ITC reconciliation workflows."""

import os
import subprocess
import sys
import tkinter as tk
from dataclasses import dataclass
from pathlib import Path
from queue import Empty, Queue
from tempfile import TemporaryDirectory
from threading import Thread
from tkinter import filedialog, messagebox, ttk

from asp2a import reconcile_2a
from asp2b import reconcile_2b
from PurchaseConverter import convert_purchase


NAVY = "#102437"
NAV_HOVER = "#253f55"
NAV_MUTED = "#aabccd"
PAGE = "#f1f5f7"
WHITE = "#ffffff"
INK = "#14283a"
MUTED = "#52687a"
BORDER = "#d7e2e8"
FIELD = "#f6f9fa"
TEAL = "#08655a"
TEAL_HOVER = "#064f48"
TEAL_PALE = "#e4f4f0"
FOCUS = "#13867a"
ERROR = "#a02d3c"

FONT = "Segoe UI" if sys.platform == "win32" else "Helvetica Neue"
RESOURCE_ROOT = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parents[1]))
EXCEL_FILES = [("Excel workbooks", "*.xlsx *.xlsm"), ("All files", "*")]
RECONCILERS = {"2A": reconcile_2a, "2B": reconcile_2b}


def label(parent, text="", *, background=WHITE, color=INK, size=11, bold=False, **kwargs):
    return tk.Label(
        parent, text=text, bg=background, fg=color,
        font=(FONT, size, "bold" if bold else "normal"), anchor="w", **kwargs
    )


def style_widgets(root):
    style = ttk.Style(root)
    style.theme_use("clam")

    for name, background, foreground, hover, border in (
        ("Primary", TEAL, WHITE, TEAL_HOVER, TEAL),
        ("Secondary", WHITE, INK, FIELD, BORDER),
        ("Nav", NAVY, NAV_MUTED, NAV_HOVER, NAVY),
        ("NavActive", NAV_HOVER, WHITE, NAV_HOVER, NAV_HOVER),
        ("Mode", FIELD, MUTED, WHITE, BORDER),
        ("ModeActive", TEAL_PALE, TEAL, TEAL_PALE, "#9ccfc4"),
    ):
        button = f"{name}.TButton"
        style.configure(
            button, font=(FONT, 10, "bold"), background=background, foreground=foreground,
            bordercolor=border, lightcolor=background, darkcolor=background,
            focuscolor=FOCUS, focusthickness=1, padding=(13, 8), relief="flat",
            anchor="w" if name.startswith("Nav") else "center",
        )
        style.map(
            button,
            background=[("pressed", hover), ("active", hover)],
            foreground=[("disabled", "#8797a4")],
            bordercolor=[("focus", FOCUS)],
            lightcolor=[("pressed", hover), ("active", hover)],
            darkcolor=[("pressed", hover), ("active", hover)],
        )

    style.configure(
        "Workbook.TEntry", font=(FONT, 10), fieldbackground=FIELD,
        foreground=INK, bordercolor=BORDER, lightcolor=FIELD, darkcolor=FIELD,
        padding=(9, 7),
    )
    style.map(
        "Workbook.TEntry",
        fieldbackground=[("readonly", FIELD)],
        bordercolor=[("focus", FOCUS)],
        foreground=[("disabled", "#8797a4")],
    )
    style.configure(
        "Run.Horizontal.TProgressbar", background=FOCUS, troughcolor=TEAL_PALE,
        bordercolor=WHITE, lightcolor=FOCUS, darkcolor=FOCUS, thickness=4,
    )


class PathPicker:
    def __init__(self, parent, title, placeholder, *, directory=False, optional=False):
        self.frame = tk.Frame(parent, bg=WHITE)
        self.frame.columnconfigure(0, weight=1)
        self.placeholder = placeholder
        self.directory = directory
        self.optional = optional
        self.path = ""
        self.display = tk.StringVar(parent, value=placeholder)
        self.title = label(self.frame, title, size=10, bold=True)
        self.title.grid(row=0, column=0, sticky="w", pady=(0, 4))
        self.entry = ttk.Entry(
            self.frame, textvariable=self.display, state="readonly",
            style="Workbook.TEntry", font=(FONT, 10),
        )
        self.entry.grid(row=1, column=0, sticky="ew")
        self.browse = ttk.Button(
            self.frame, text="Browse…", command=self.choose, style="Secondary.TButton", width=10,
        )
        self.browse.grid(row=1, column=1, padx=(8, 0), sticky="ns")
        if optional:
            self.clear = ttk.Button(
                self.frame, text="Clear", command=lambda: self.set(""),
                style="Secondary.TButton", state="disabled",
            )
            self.clear.grid(row=1, column=2, padx=(8, 0), sticky="ns")

    def set(self, path):
        self.path = str(path)
        self.display.set(self.path or self.placeholder)
        self.entry.xview_moveto(1 if self.path else 0)
        if self.optional:
            self.clear.state(["!disabled" if self.path else "disabled"])

    def choose(self):
        parent = self.frame.winfo_toplevel()
        current = Path(self.path) if self.path else Path.home()
        if self.directory:
            selection = filedialog.askdirectory(parent=parent, initialdir=current, mustexist=True)
        else:
            initial = current.parent if self.path else current
            selection = filedialog.askopenfilename(parent=parent, initialdir=initial, filetypes=EXCEL_FILES)
        if selection:
            self.set(selection)

    def set_busy(self, busy):
        state = "disabled" if busy else "!disabled"
        self.entry.state([state])
        self.browse.state([state])
        if self.optional and self.path:
            self.clear.state([state])


@dataclass
class Form:
    frame: tk.Frame
    folder: PathPicker
    action: ttk.Button
    status: tk.Label
    progress: ttk.Progressbar
    open_file: ttk.Button
    open_folder: ttk.Button
    reuse: ttk.Button | None


class Workspace:
    def __init__(self, root):
        self.root = root
        self.root.title("ITC Reconciliation")
        width = min(1050, root.winfo_screenwidth() - 32)
        height = min(665, root.winfo_screenheight() - 88)
        left = (root.winfo_screenwidth() - width) // 2
        top = (root.winfo_screenheight() - height) // 2
        self.root.geometry(f"{width}x{height}+{left}+{top}")
        self.root.minsize(810, 620)
        self.root.configure(bg=PAGE)
        if sys.platform == "win32":
            self.root.iconbitmap(default=str(RESOURCE_ROOT / "icon.ico"))
        self.root.protocol("WM_DELETE_WINDOW", self.close)

        style_widgets(root)
        self.mode = "2B"
        self.view = "reconcile"
        self.busy = False
        self.results = Queue()
        self.last_output = None
        self.nav_buttons = {}
        self.mode_buttons = {}
        self.forms = {}

        self.sidebar = tk.Frame(root, bg=NAVY, width=218)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)
        self.build_sidebar()

        self.content = tk.Frame(root, bg=PAGE)
        self.content.pack(side="left", fill="both", expand=True, padx=30, pady=(24, 16))
        self.build_header()
        self.build_footer()

        self.card = tk.Frame(self.content, bg=WHITE, highlightbackground=BORDER, highlightthickness=1)
        self.card.pack(fill="both", expand=True)
        self.build_form("reconcile")
        self.build_form("convert")
        self.show_view("reconcile")

    def build_sidebar(self):
        brand = tk.Frame(self.sidebar, bg=NAVY)
        brand.pack(fill="x", padx=19, pady=(30, 38))
        self.brand_logo = tk.PhotoImage(
            master=self.root, file=str(RESOURCE_ROOT / "website/static/images/logo.jpg"), format="png",
        )
        mark = tk.Label(
            brand, image=self.brand_logo, width=39, height=39, bg=NAVY, borderwidth=0,
        )
        mark.pack(side="left", padx=(0, 10))

        wordmark = tk.Frame(brand, bg=NAVY)
        wordmark.pack(side="left")
        label(wordmark, "ITC", background=NAVY, color=WHITE, size=15, bold=True).pack(anchor="w")
        label(wordmark, "Reconciliation", background=NAVY, color=NAV_MUTED, size=9).pack(anchor="w")

        for view, title in (("reconcile", "Reconcile books"), ("convert", "Purchase converter")):
            button = ttk.Button(
                self.sidebar, text=title, style="Nav.TButton", command=lambda view=view: self.show_view(view),
            )
            button.pack(fill="x", padx=12, pady=(0, 5))
            self.nav_buttons[view] = button

        details = tk.Frame(self.sidebar, bg=NAVY)
        details.pack(side="bottom", fill="x", padx=19, pady=23)
        tk.Frame(details, bg=NAV_HOVER, height=1).pack(fill="x", pady=(0, 12))
        label(details, "Naman Garg", background=NAVY, color=WHITE, size=10, bold=True).pack(anchor="w")
        contact = label(
            details, "namangarg2075@gmail.com", background=NAVY, color=NAV_MUTED, size=8,
        )
        contact.pack(anchor="w", pady=(2, 0))

    def build_header(self):
        header = tk.Frame(self.content, bg=NAVY)
        header.pack(fill="x", pady=(0, 16))

        artwork = tk.Canvas(header, bg=NAVY, width=168, height=105, highlightthickness=0, takefocus=False)
        artwork.pack(side="right", fill="y")
        for x in range(23, 155, 16):
            for y in range(14, 99, 16):
                artwork.create_oval(x, y, x + 2, y + 2, fill="#355269", outline="")
        for x, y, color in ((58, 23, "#3a6474"), (72, 33, "#518b8d"), (86, 43, "#a5e7d4")):
            artwork.create_polygon(
                x + 5, y, x + 39, y, x + 44, y + 5, x + 44, y + 37, x + 39, y + 42,
                x + 5, y + 42, x, y + 37, x, y + 5, fill=NAVY, outline=color, width=2,
            )
        artwork.create_line(97, 65, 104, 72, 119, 57, fill="#a5e7d4", width=2, capstyle="round")

        heading = tk.Frame(header, bg=NAVY)
        heading.pack(side="left", fill="both", expand=True, padx=21, pady=13)
        self.heading = label(heading, background=NAVY, color=WHITE, size=23, bold=True)
        self.heading.pack(anchor="w", pady=(4, 2))
        self.description = label(heading, background=NAVY, color="#c8d8e4", size=10, justify="left")
        self.description.pack(anchor="w", fill="x")
        heading.bind("<Configure>", lambda event: self.description.configure(wraplength=event.width))

    def build_footer(self):
        footer = tk.Frame(self.content, bg=PAGE)
        footer.pack(side="bottom", fill="x", pady=(11, 0))
        label(footer, "Workbooks are processed on this device", background=PAGE, color=MUTED, size=9).pack(side="left")
        label(footer, "Excel output  ·  .xlsx", background=PAGE, color=MUTED, size=9).pack(side="right")

    def build_form(self, view):
        form = tk.Frame(self.card, bg=WHITE, padx=19, pady=12)
        if view == "reconcile":
            selector = tk.Frame(form, bg=WHITE)
            selector.pack(fill="x", pady=(0, 9))
            label(selector, "Statement type", size=11, bold=True).pack(side="left", padx=(0, 13))
            for mode in RECONCILERS:
                button = ttk.Button(
                    selector, text=f"GSTR-{mode}", style="Mode.TButton",
                    command=lambda mode=mode: self.set_mode(mode), width=10,
                )
                button.pack(side="left", padx=(0, 5))
                self.mode_buttons[mode] = button
            self.purchase = self.add_picker(form, "Purchase register")
            self.statement = self.add_picker(form, "GSTR-2B statement")
            self.previous = self.add_picker(form, "Previous month report · optional", optional=True)
        else:
            self.old_purchase = self.add_picker(form, "Legacy purchase workbook")
            label(
                form, "The converted workbook can be used directly in Reconcile books.",
                size=10, color=MUTED, wraplength=460, justify="left",
            ).pack(anchor="w", pady=(1, 12))

        folder = self.add_picker(form, "Output folder", directory=True)
        documents = Path.home() / "Documents"
        folder.set(documents if documents.is_dir() else Path.home())

        actions = tk.Frame(form, bg=WHITE)
        actions.pack(side="bottom", fill="x", pady=(4, 0))
        tk.Frame(actions, bg=BORDER, height=1).pack(fill="x", pady=(0, 10))
        result = tk.Frame(actions, bg=WHITE)
        result.pack(fill="x")
        action = ttk.Button(result, command=self.run, style="Primary.TButton")
        action.pack(side="left", anchor="n")
        status_body = tk.Frame(result, bg=WHITE)
        status_body.pack(side="left", padx=(12, 0), fill="x", expand=True)
        status = label(status_body, color=MUTED, size=9, justify="left")
        status.pack(anchor="w", fill="x")
        status_body.bind("<Configure>", lambda event: status.configure(wraplength=event.width))
        progress = ttk.Progressbar(status_body, mode="indeterminate", style="Run.Horizontal.TProgressbar")

        links = tk.Frame(actions, bg=WHITE)
        links.pack(fill="x", pady=(8, 0))
        open_file = ttk.Button(links, text="Open workbook", command=self.open_result, style="Secondary.TButton")
        open_folder = ttk.Button(
            links, text="Open output folder", command=lambda: self.open_result(folder=True),
            style="Secondary.TButton",
        )
        reuse = None
        if view == "convert":
            reuse = ttk.Button(
                links, text="Use in reconciliation", command=self.use_converted, style="Secondary.TButton",
            )
        self.forms[view] = Form(form, folder, action, status, progress, open_file, open_folder, reuse)

    def add_picker(self, form, title, *, directory=False, optional=False):
        placeholder = "No previous report selected" if optional else "Choose an Excel workbook"
        picker = PathPicker(form, title, placeholder, directory=directory, optional=optional)
        picker.frame.pack(fill="x", pady=(0, 8))
        return picker

    def show_view(self, view):
        if self.busy:
            return
        self.forms[self.view].frame.pack_forget()
        self.view = view
        self.forms[view].frame.pack(fill="both", expand=True)
        for name, button in self.nav_buttons.items():
            button.configure(style="NavActive.TButton" if name == view else "Nav.TButton")

        if view == "reconcile":
            self.heading.configure(text="Reconcile purchase books")
            self.description.configure(text="Match your purchase register against a GST statement and review the differences.")
        else:
            self.heading.configure(text="Convert purchase register")
            self.description.configure(text="Prepare a legacy purchase workbook for ITC reconciliation.")
        self.set_mode(self.mode)
        self.clear_result()

    def set_mode(self, mode):
        if mode != self.mode:
            self.clear_result()
        self.mode = mode
        self.statement.title.configure(text=f"GSTR-{mode} statement")
        for choice, button in self.mode_buttons.items():
            button.configure(style="ModeActive.TButton" if choice == mode else "Mode.TButton")
        self.forms["reconcile"].action.configure(text=f"Run {mode} reconciliation")
        self.forms["convert"].action.configure(text="Convert workbook")

    def clear_result(self):
        self.last_output = None
        form = self.forms[self.view]
        form.open_file.pack_forget()
        form.open_folder.pack_forget()
        if form.reuse is not None:
            form.reuse.pack_forget()
        form.status.configure(text="")

    def run(self):
        if self.busy:
            return
        self.clear_result()
        form = self.forms[self.view]
        folder, status = form.folder, form.status
        if self.view == "reconcile":
            required = ((self.purchase, "purchase register"), (self.statement, f"GSTR-{self.mode} statement"))
            runner = RECONCILERS[self.mode]
            args = (self.purchase.path, self.statement.path, self.previous.path or None)
        else:
            required = ((self.old_purchase, "legacy purchase workbook"),)
            runner = convert_purchase
            args = (self.old_purchase.path,)

        for picker, name in required:
            if not picker.path or not Path(picker.path).is_file():
                status.configure(text=f"Choose a valid {name}.", fg=ERROR)
                picker.browse.focus_set()
                return
        if self.view == "reconcile" and self.previous.path and not Path(self.previous.path).is_file():
            status.configure(text="Choose a valid previous month report or clear the selection.", fg=ERROR)
            self.previous.browse.focus_set()
            return
        if not Path(folder.path).is_dir():
            status.configure(text="Choose an existing output folder.", fg=ERROR)
            folder.browse.focus_set()
            return

        self.set_busy(True)
        title = f"Reconciling against GSTR-{self.mode}…" if self.view == "reconcile" else "Converting workbook…"
        status.configure(text=title, fg=TEAL)
        Thread(target=self.process, args=(runner, args, Path(folder.path)), daemon=True).start()
        self.root.after(100, self.check_result)

    def process(self, runner, args, directory):
        staging = None
        try:
            staging = TemporaryDirectory(prefix=".itc-", dir=directory, ignore_cleanup_errors=True)
            workbook = Path(runner(*args, output_directory=staging.name))
            self.results.put((staging, workbook, directory / workbook.name, None))
        except Exception as error:
            if staging is not None:
                staging.cleanup()
            self.results.put((None, None, None, error))

    def check_result(self):
        try:
            staging, workbook, destination, error = self.results.get_nowait()
        except Empty:
            self.root.after(100, self.check_result)
            return

        form = self.forms[self.view]
        try:
            if error is not None:
                raise error
            if destination.exists() and not messagebox.askyesno(
                "Replace workbook?",
                f"{destination.name}\n\nA workbook with this name already exists. Replace it?",
                parent=self.root, default="no",
            ):
                form.status.configure(text="Save cancelled. The existing workbook was kept.", fg=MUTED)
                return

            os.replace(workbook, destination)
            self.last_output = destination
            form.status.configure(text=f"Saved {destination.name}", fg=TEAL)
            form.open_file.pack(side="left", padx=(0, 6))
            form.open_folder.pack(side="left", padx=(0, 6))
            if form.reuse is not None:
                form.reuse.pack(side="left")
        except Exception as error:
            form.status.configure(text="Workbook could not be saved or processed.", fg=ERROR)
            messagebox.showerror("Workbook error", str(error), parent=self.root)
        finally:
            self.set_busy(False)
            if staging is not None:
                staging.cleanup()

    def set_busy(self, busy):
        self.busy = busy
        form = self.forms[self.view]
        state = "disabled" if busy else "!disabled"
        for button in (*self.nav_buttons.values(), *self.mode_buttons.values(), form.action):
            button.state([state])
        for picker in (self.purchase, self.statement, self.previous, self.old_purchase, form.folder):
            picker.set_busy(busy)
        if busy:
            form.progress.pack(fill="x", pady=(4, 0))
            form.progress.start(12)
        else:
            form.progress.stop()
            form.progress.pack_forget()

    def open_result(self, *, folder=False):
        if self.last_output is None:
            return
        path = self.last_output.parent if folder else self.last_output
        try:
            if sys.platform == "win32":
                os.startfile(path)
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", str(path)])
        except OSError as error:
            messagebox.showerror("Could not open workbook", str(error), parent=self.root)

    def use_converted(self):
        if self.last_output is not None:
            self.purchase.set(self.last_output)
            self.show_view("reconcile")
            self.statement.browse.focus_set()

    def close(self):
        if self.busy:
            messagebox.showinfo(
                "Workbook in progress", "Wait for the workbook to finish before closing.", parent=self.root,
            )
        else:
            self.root.destroy()


def main():
    root = tk.Tk()
    Workspace(root)
    root.mainloop()


if __name__ == "__main__":
    main()
