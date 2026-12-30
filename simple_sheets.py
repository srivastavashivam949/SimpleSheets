"""Simple Sheets - a lightweight viewer/editor for .xlsx, .xls and .csv files."""

import csv
import datetime as dt
import io
import os
import re
import sys
import tkinter as tk
from tkinter import filedialog, ttk

import openpyxl
import xlrd
from openpyxl.utils import get_column_letter
from tksheet import Sheet

APP_NAME = "Simple Sheets"
PAD_ROWS, PAD_COLS = 200, 26  # empty space shown beyond the data so you can type there
STRUCTURAL_EVENTS = ("add_", "delete_", "move_", "sort_")
NUM_RE = re.compile(r"^-?\d+(\.\d+)?$")

# Dark theme colours
BG, PANEL, FIELD = "#1e1e1e", "#252526", "#2d2d30"
HOVER, BORDER = "#3e3e42", "#3f3f46"
FG, MUTED = "#e4e4e4", "#a0a0a0"
ACCENT, SELECT = "#6aa2fc", "#264f78"


# ---------------------------------------------------------------- helpers
def to_text(v):
    """Turn a cell value into the text shown in the grid."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    if isinstance(v, dt.datetime):
        if v.time() == dt.time(0, 0):
            return v.strftime("%Y-%m-%d")
        return v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, (dt.date, dt.time)):
        return v.isoformat()
    return str(v)


def from_text(s):
    """Turn typed text back into a value for Excel (numbers stay numbers)."""
    if s is None or s == "":
        return None
    t = s.strip()
    if t.upper() in ("TRUE", "FALSE"):
        return t.upper() == "TRUE"
    if NUM_RE.match(t):
        digits = t.lstrip("-").split(".")[0]
        if len(digits) > 1 and digits.startswith("0"):
            return s  # keep leading zeros (IDs, zip codes) as text
        return int(t) if "." not in t else float(t)
    for fmt in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(t, fmt)
        except ValueError:
            pass
    return s


def trim(grid):
    """Drop trailing empty rows and columns."""
    rows = [list(r) for r in grid]
    while rows and all(c in ("", None) for c in rows[-1]):
        rows.pop()
    width = 0
    for r in rows:
        for i in range(len(r) - 1, -1, -1):
            if r[i] not in ("", None):
                width = max(width, i + 1)
                break
    return [r[:width] + [""] * (width - len(r[:width])) for r in rows]


def pad(grid):
    ncols = max((len(r) for r in grid), default=0)
    total_cols = max(ncols + 5, PAD_COLS)
    out = [list(r) + [""] * (total_cols - len(r)) for r in grid]
    total_rows = max(len(out) + 50, PAD_ROWS)
    out += [[""] * total_cols for _ in range(total_rows - len(out))]
    return out


# ---------------------------------------------------------------- loading
def load_csv(path):
    raw = open(path, "rb").read()
    encoding = "utf-8-sig"
    for enc in ("utf-8-sig", "cp1252", "latin-1"):
        try:
            text = raw.decode(enc)
            encoding = enc
            if enc == "utf-8-sig" and not raw.startswith(b"\xef\xbb\xbf"):
                encoding = "utf-8"
            break
        except UnicodeDecodeError:
            continue
    try:
        dialect = csv.Sniffer().sniff(text[:20000], delimiters=",;\t|")
        delim = dialect.delimiter
    except csv.Error:
        delim = ","
    rows = list(csv.reader(io.StringIO(text), delimiter=delim))
    return {"name": os.path.splitext(os.path.basename(path))[0], "data": rows}, encoding, delim


def load_xls(path):
    book = xlrd.open_workbook(path)
    sheets = []
    for sh in book.sheets():
        rows = []
        for r in range(sh.nrows):
            row = []
            for c in range(sh.ncols):
                cell = sh.cell(r, c)
                v = cell.value
                if cell.ctype == xlrd.XL_CELL_DATE:
                    try:
                        v = xlrd.xldate.xldate_as_datetime(v, book.datemode)
                    except Exception:
                        pass
                elif cell.ctype == xlrd.XL_CELL_BOOLEAN:
                    v = bool(v)
                elif cell.ctype == xlrd.XL_CELL_ERROR:
                    v = xlrd.error_text_from_code.get(v, "#ERR")
                row.append(to_text(v))
            rows.append(row)
        sheets.append({"name": sh.name, "data": rows})
    return sheets


def load_xlsx(path):
    """Returns sheets of displayed values, plus the formula workbook used for saving."""
    wb_formulas = openpyxl.load_workbook(path)  # keeps formulas + formatting
    wb_values = openpyxl.load_workbook(path, data_only=True, read_only=True)
    sheets = []
    for ws_v in wb_values.worksheets:
        ws_f = wb_formulas[ws_v.title]
        rows = []
        for r_idx, row in enumerate(ws_v.iter_rows(values_only=True), start=1):
            out = []
            for c_idx, v in enumerate(row, start=1):
                if v is None:
                    # No cached value (e.g. file never opened in Excel): show the formula itself
                    f = ws_f.cell(r_idx, c_idx).value if r_idx <= ws_f.max_row and c_idx <= ws_f.max_column else None
                    v = f
                out.append(to_text(v))
            rows.append(out)
        sheets.append({"name": ws_v.title, "data": trim(rows) if rows else []})
    wb_values.close()
    return sheets, wb_formulas


# ---------------------------------------------------------------- dark theme
def enable_dark_native_ui():
    """Ask Windows to draw its own popup menus and file dialogs dark (Windows 10 1903+)."""
    try:
        import ctypes
        if sys.getwindowsversion().build >= 18362:
            uxtheme = ctypes.WinDLL("uxtheme")
            uxtheme[135](2)  # SetPreferredAppMode(ForceDark); only exported by ordinal
            uxtheme[136]()  # FlushMenuThemes
    except Exception:
        pass


def dark_title_bar(win):
    try:
        import ctypes
        win.update_idletasks()
        hwnd = ctypes.c_void_p(int(win.wm_frame(), 16))
        on = ctypes.c_int(1)
        # DWMWA_USE_IMMERSIVE_DARK_MODE is 20, or 19 on older Windows 10 builds
        if ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 20, ctypes.byref(on), 4):
            ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, 19, ctypes.byref(on), 4)
    except Exception:
        pass


def darken_open_menu():
    """Paint the border of the popup menu now on screen; Tk can only colour its items."""
    try:
        import ctypes
        from ctypes import wintypes

        class MENUINFO(ctypes.Structure):
            _fields_ = [("cbSize", wintypes.DWORD), ("fMask", wintypes.DWORD), ("dwStyle", wintypes.DWORD),
                        ("cyMax", wintypes.UINT), ("hbrBack", ctypes.c_void_p),
                        ("dwContextHelpID", wintypes.DWORD), ("dwMenuData", ctypes.c_void_p)]

        user32, gdi32 = ctypes.WinDLL("user32"), ctypes.WinDLL("gdi32")
        user32.FindWindowExW.restype = ctypes.c_void_p
        user32.FindWindowExW.argtypes = [ctypes.c_void_p, ctypes.c_void_p, wintypes.LPCWSTR, wintypes.LPCWSTR]
        user32.SendMessageW.restype = ctypes.c_void_p
        user32.SendMessageW.argtypes = [ctypes.c_void_p, wintypes.UINT, ctypes.c_void_p, ctypes.c_void_p]
        user32.SetMenuInfo.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        user32.RedrawWindow.argtypes = [ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p, wintypes.UINT]
        gdi32.GetStockObject.restype = ctypes.c_void_p
        user32.GetWindowThreadProcessId.argtypes = [ctypes.c_void_p, ctypes.c_void_p]
        me = ctypes.WinDLL("kernel32").GetCurrentThreadId()
        hwnd = None
        while True:
            hwnd = user32.FindWindowExW(None, hwnd, "#32768", None)
            if not hwnd:
                return
            if user32.GetWindowThreadProcessId(hwnd, None) != me:
                continue  # another program's menu
            hmenu = user32.SendMessageW(hwnd, 0x01E1, None, None)  # MN_GETHMENU
            if hmenu:
                black = gdi32.GetStockObject(4)  # BLACK_BRUSH: a stock brush, nothing to free
                info = MENUINFO(ctypes.sizeof(MENUINFO), 0x2, 0, 0, black, 0, None)  # MIM_BACKGROUND
                user32.SetMenuInfo(hmenu, ctypes.byref(info))
                user32.RedrawWindow(hwnd, None, None, 0x0001 | 0x0004 | 0x0400 | 0x0100)
    except Exception:
        pass


def apply_dark_style(root):
    root.configure(bg=BG)
    # Default for every menu, including the grid's own right-click menus
    root.option_add("*Menu.postCommand", root.register(lambda: root.after(1, darken_open_menu)))
    st = ttk.Style(root)
    st.theme_use("clam")  # the native Windows themes ignore custom colours
    st.configure(".", background=PANEL, foreground=FG, fieldbackground=FIELD, bordercolor=BORDER,
                 lightcolor=PANEL, darkcolor=PANEL, troughcolor=BG, insertcolor=FG,
                 selectbackground=SELECT, selectforeground="white", focuscolor=ACCENT)
    st.map(".", foreground=[("disabled", MUTED)])
    st.configure("TButton", background=FIELD, padding=(10, 3), relief="flat")
    st.map("TButton", background=[("pressed", SELECT), ("active", HOVER)],
           bordercolor=[("focus", ACCENT)])
    st.configure("TEntry", padding=3)
    st.map("TEntry", bordercolor=[("focus", ACCENT)], lightcolor=[("focus", FIELD)])
    st.configure("Status.TLabel", foreground=MUTED)
    st.configure("TNotebook", background=PANEL, tabmargins=(4, 2, 4, 0))
    st.configure("TNotebook.Tab", background=PANEL, foreground=MUTED, padding=(12, 3))
    st.map("TNotebook.Tab", background=[("selected", FIELD), ("active", HOVER)],
           foreground=[("selected", FG), ("active", FG)], lightcolor=[("selected", ACCENT)])


def dark_dialog(parent, text, buttons=(("OK", True),), cancel=None):
    """Modal message box (the native one is always light). Returns the clicked button's value."""
    win = tk.Toplevel(parent, bg=PANEL)
    win.withdraw()
    win.title(APP_NAME)
    win.resizable(False, False)
    result = [cancel]

    def close(value):
        result[0] = value
        for w in blocked:  # re-enable first so focus goes back to our own window
            w.attributes("-disabled", False)
        win.destroy()

    ttk.Label(win, text=text, wraplength=720, justify="left").pack(padx=20, pady=(18, 14), anchor="w")
    row = ttk.Frame(win)
    row.pack(padx=16, pady=(0, 14), anchor="e")
    made = []
    for label, value in buttons:
        b = ttk.Button(row, text=label, underline=0 if len(buttons) > 1 else -1,
                       command=lambda v=value: close(v))
        b.pack(side="left", padx=4)
        b.bind("<Return>", lambda e, v=value: close(v))
        if len(buttons) > 1:
            win.bind(f"<Key-{label[0].lower()}>", lambda e, v=value: close(v))
        made.append(b)
    win.bind("<Escape>", lambda e: close(cancel))
    win.protocol("WM_DELETE_WINDOW", lambda: close(cancel))

    win.update_idletasks()
    top = parent.winfo_toplevel()
    x = top.winfo_rootx() + (top.winfo_width() - win.winfo_reqwidth()) // 2
    y = top.winfo_rooty() + (top.winfo_height() - win.winfo_reqheight()) // 3
    win.geometry(f"+{max(x, 0)}+{max(y, 0)}")
    win.transient(top)
    dark_title_bar(win)  # after transient(), which recreates the native frame
    win.deiconify()
    blocked = {top, parent.nametowidget(".")}
    for w in blocked:
        w.attributes("-disabled", True)
    win.grab_set()
    made[0].focus_force()
    win.bell()
    parent.wait_window(win)
    return result[0]


# ---------------------------------------------------------------- app
class App:
    def __init__(self, root, path=None):
        self.root = root
        self.path = None
        self.kind = None  # 'csv', 'xls', 'xlsx', or None for new
        self.csv_encoding, self.csv_delim = "utf-8-sig", ","
        self.wb = None  # openpyxl formula workbook for xlsx files
        self.sheets = []  # list of dicts: name, original (padded), data (padded), structural
        self.current = 0
        self.dirty = False

        root.title(APP_NAME)
        root.geometry("1200x750")
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self._build_menu()
        self._build_toolbar()

        self.sheet = Sheet(root, data=[[""]], theme="dark", font=("Segoe UI", 10, "normal"),
                           header_font=("Segoe UI", 10, "bold"), index_font=("Segoe UI", 10, "normal"),
                           default_column_width=110, to_clipboard_delimiter="\t",
                           show_default_header_for_empty=True, show_default_index_for_empty=True,
                           table_bg=BG, table_fg=FG, table_grid_fg=BORDER,
                           table_editor_bg=FIELD, table_editor_fg=FG,
                           header_bg=PANEL, header_grid_fg=BORDER, index_bg=PANEL, index_grid_fg=BORDER,
                           top_left_bg=PANEL, outline_color=BORDER)
        self.sheet.enable_bindings("all")
        self.sheet.bind("<<SheetModified>>", self.on_modified)
        self.sheet.extra_bindings("cell_select", self.on_select)
        self.sheet.pack(fill="both", expand=True)

        self.tabs = ttk.Notebook(root)
        self.tabs.pack(fill="x", side="bottom")
        self.tabs.bind("<<NotebookTabChanged>>", self.on_tab_changed)
        self.status = ttk.Label(root, text="", anchor="w", padding=(6, 2), style="Status.TLabel")
        self.status.pack(fill="x", side="bottom")

        for key, fn in (("<Control-o>", self.open_file), ("<Control-s>", self.save),
                        ("<Control-Shift-S>", self.save_as), ("<Control-S>", self.save_as),
                        ("<Control-n>", self.new_file), ("<Control-f>", self.focus_find)):
            # ignore shortcuts while a modal dialog is open
            root.bind_all(key, lambda e, f=fn: (root.grab_current() or f(), "break")[1])

        if path:
            self.load(path)
        else:
            self.new_file(ask=False)

    # ---------- UI
    def _build_menu(self):
        # Windows always draws the native menu bar light, so use a row of menu buttons instead.
        bar = tk.Frame(self.root, bg=PANEL)
        bar.pack(fill="x")

        def menu(label):
            mb = tk.Menubutton(bar, text=label, underline=0, bg=PANEL, fg=FG, activebackground=HOVER,
                               activeforeground=FG, padx=8, pady=3, bd=0, highlightthickness=0)
            mb.pack(side="left")
            mb["menu"] = m = tk.Menu(mb, tearoff=0, bg=FIELD, fg=FG, activebackground=SELECT,
                                     activeforeground="white", bd=0, relief="flat")
            return m

        f = menu("File")
        f.add_command(label="New", accelerator="Ctrl+N", command=self.new_file)
        f.add_command(label="Open...", accelerator="Ctrl+O", command=self.open_file)
        f.add_command(label="Save", accelerator="Ctrl+S", command=self.save)
        f.add_command(label="Save As...", accelerator="Ctrl+Shift+S", command=self.save_as)
        f.add_separator()
        f.add_command(label="Exit", command=self.on_close)
        e = menu("Edit")
        e.add_command(label="Copy whole sheet (for Google Sheets)", command=self.copy_all)
        e.add_command(label="Find...", accelerator="Ctrl+F", command=self.focus_find)
        e.add_separator()
        e.add_command(label="Insert row above", command=lambda: self.insert("row"))
        e.add_command(label="Insert column left", command=lambda: self.insert("col"))
        e.add_command(label="Delete selected rows", command=lambda: self.delete("row"))
        e.add_command(label="Delete selected columns", command=lambda: self.delete("col"))
        s = menu("Sheet")
        s.add_command(label="Add sheet", command=self.add_sheet)
        s.add_command(label="Rename sheet", command=self.rename_sheet)
        h = menu("Help")
        h.add_command(label="Tips", command=self.show_help)

    def _build_toolbar(self):
        bar = ttk.Frame(self.root, padding=(4, 4))
        bar.pack(fill="x")
        for text, cmd in (("Open", self.open_file), ("Save", self.save), ("Save As", self.save_as),
                          ("Copy all", self.copy_all)):
            ttk.Button(bar, text=text, command=cmd).pack(side="left", padx=2)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        self.cell_label = ttk.Label(bar, text="A1", width=8, anchor="center", relief="sunken")
        self.cell_label.pack(side="left")
        self.formula_var = tk.StringVar()
        ent = ttk.Entry(bar, textvariable=self.formula_var, width=60)
        ent.pack(side="left", padx=4, fill="x", expand=True)
        ent.bind("<Return>", self.commit_formula_bar)
        ttk.Separator(bar, orient="vertical").pack(side="left", fill="y", padx=8)
        ttk.Label(bar, text="Find:").pack(side="left")
        self.find_var = tk.StringVar()
        self.find_entry = ttk.Entry(bar, textvariable=self.find_var, width=20)
        self.find_entry.pack(side="left", padx=2)
        self.find_entry.bind("<Return>", lambda e: self.find_next())
        ttk.Button(bar, text="Next", command=self.find_next).pack(side="left", padx=2)

    def set_status(self, text):
        self.status.config(text=text)

    def update_title(self):
        name = os.path.basename(self.path) if self.path else "Untitled"
        self.root.title(f"{'*' if self.dirty else ''}{name} - {APP_NAME}")

    # ---------- events
    def on_modified(self, event=None):
        name = getattr(event, "eventname", "") if event is not None else ""
        if not name and isinstance(event, dict):
            name = event.get("eventname", "")
        if any(name.startswith(p) for p in STRUCTURAL_EVENTS) and self.sheets:
            self.sheets[self.current]["structural"] = True
        self.dirty = True
        self.update_title()
        self.on_select()

    def on_select(self, event=None):
        cur = self.sheet.get_currently_selected()
        if not cur:
            return
        r, c = cur.row, cur.column
        self.cell_label.config(text=f"{get_column_letter(c + 1)}{r + 1}")
        try:
            self.formula_var.set(self.sheet.get_cell_data(r, c))
        except Exception:
            self.formula_var.set("")

    def commit_formula_bar(self, event=None):
        cur = self.sheet.get_currently_selected()
        if not cur:
            return
        self.sheet.set_cell_data(cur.row, cur.column, self.formula_var.get(), redraw=True)
        self.on_modified()
        self.sheet.focus_set()

    def on_tab_changed(self, event=None):
        idx = self.tabs.index("current") if self.tabs.tabs() else 0
        if idx == self.current or not self.sheets:
            return
        self.stash_current()
        self.current = idx
        self.show_sheet(idx)

    # ---------- sheet switching
    def stash_current(self):
        if self.sheets:
            self.sheets[self.current]["data"] = self.sheet.get_sheet_data()

    def show_sheet(self, idx):
        self.sheet.set_sheet_data(self.sheets[idx]["data"], reset_col_positions=True,
                                  reset_row_positions=True, redraw=True)
        self.sheet.select_cell(0, 0)
        self.on_select()
        rows = len(trim(self.sheets[idx]["data"]))
        self.set_status(f"{self.kind.upper() if self.kind else 'New file'}  |  "
                        f"Sheet '{self.sheets[idx]['name']}'  |  {rows} rows with data")

    def set_sheets(self, sheets):
        for t in self.tabs.tabs():
            self.tabs.forget(t)
        self.sheets = []
        for s in sheets:
            data = pad(s["data"])
            self.sheets.append({"name": s["name"], "data": data,
                                "original": [list(r) for r in data], "structural": False})
            self.tabs.add(ttk.Frame(self.tabs, height=1), text=s["name"])
        self.current = 0
        self.tabs.select(0)
        self.show_sheet(0)

    # ---------- file actions
    def confirm_discard(self):
        if not self.dirty:
            return True
        ans = dark_dialog(self.root, "Save changes before continuing?",
                          (("Yes", True), ("No", False), ("Cancel", None)))
        if ans is None:
            return False
        if ans:
            return self.save()
        return True

    def new_file(self, ask=True):
        if ask and not self.confirm_discard():
            return
        self.path, self.kind, self.wb = None, None, None
        self.set_sheets([{"name": "Sheet1", "data": []}])
        self.dirty = False
        self.update_title()

    def open_file(self):
        if not self.confirm_discard():
            return
        path = filedialog.askopenfilename(
            title="Open spreadsheet",
            filetypes=[("Spreadsheets", "*.xlsx *.xlsm *.xls *.csv *.tsv *.txt"), ("All files", "*.*")])
        if path:
            self.load(path)

    def load(self, path):
        ext = os.path.splitext(path)[1].lower()
        self.root.config(cursor="watch")
        self.root.update()
        try:
            if ext in (".csv", ".tsv", ".txt"):
                sheet, self.csv_encoding, self.csv_delim = load_csv(path)
                sheets, self.wb, kind = [sheet], None, "csv"
            elif ext == ".xls":
                sheets, self.wb, kind = load_xls(path), None, "xls"
            else:
                sheets, self.wb = load_xlsx(path)
                kind = "xlsx"
        except Exception as ex:
            dark_dialog(self.root, f"Could not open the file:\n\n{ex}")
            return
        finally:
            self.root.config(cursor="")
        self.path, self.kind = path, kind
        self.set_sheets(sheets or [{"name": "Sheet1", "data": []}])
        self.dirty = False
        self.update_title()

    def save(self):
        if not self.path or self.kind == "xls":
            if self.kind == "xls":
                dark_dialog(self.root, "Old .xls files can't be written directly.\n"
                                       "Please choose a name to save it as .xlsx (or .csv).")
            return self.save_as()
        return self.write(self.path)

    def save_as(self):
        base = os.path.splitext(os.path.basename(self.path))[0] if self.path else "Untitled"
        default = ".csv" if self.kind == "csv" else ".xlsx"
        path = filedialog.asksaveasfilename(
            title="Save as", initialfile=base + default, defaultextension=default,
            filetypes=[("Excel workbook", "*.xlsx"), ("CSV (current sheet only)", "*.csv")])
        if not path:
            return False
        return self.write(path)

    def write(self, path):
        self.stash_current()
        ext = os.path.splitext(path)[1].lower()
        try:
            if ext in (".csv", ".tsv", ".txt"):
                if len(self.sheets) > 1:
                    dark_dialog(self.root, f"CSV holds one sheet only. Saving the current sheet "
                                           f"'{self.sheets[self.current]['name']}'.")
                delim = self.csv_delim if self.kind == "csv" else ("\t" if ext == ".tsv" else ",")
                enc = self.csv_encoding if self.kind == "csv" else "utf-8-sig"
                with open(path, "w", newline="", encoding=enc) as fh:
                    csv.writer(fh, delimiter=delim).writerows(trim(self.sheets[self.current]["data"]))
            else:
                self.write_xlsx(path)
        except PermissionError:
            dark_dialog(self.root, "Could not save: the file is open in another program, "
                                   "or the folder is read-only.")
            return False
        except Exception as ex:
            dark_dialog(self.root, f"Could not save:\n\n{ex}")
            return False
        new_kind = "csv" if ext in (".csv", ".tsv", ".txt") else "xlsx"
        if new_kind == "xlsx" and self.wb is None:
            self.wb = openpyxl.load_workbook(path)
        self.path, self.kind = path, new_kind
        for s in self.sheets:
            s["original"] = [list(r) for r in s["data"]]
            s["structural"] = False
        self.dirty = False
        self.update_title()
        self.set_status(f"Saved {path}")
        return True

    def write_xlsx(self, path):
        if self.wb is None:
            wb = openpyxl.Workbook()
            wb.remove(wb.active)
            for s in self.sheets:
                ws = wb.create_sheet(s["name"][:31])
                for row in trim(s["data"]):
                    ws.append([from_text(v) for v in row])
            wb.save(path)
            return
        wb = self.wb
        existing = {ws.title for ws in wb.worksheets}
        for s in self.sheets:
            if s["name"] not in existing:
                wb.create_sheet(s["name"][:31])
            ws = wb[s["name"]]
            data = s["data"]
            if s["structural"]:
                # Rows/columns were inserted, deleted or moved: rewrite the sheet's values.
                ws.delete_rows(1, ws.max_row)
                for row in trim(data):
                    ws.append([from_text(v) for v in row])
                continue
            # Only write cells that changed, so untouched formulas and formatting survive.
            orig = s["original"]
            for r, row in enumerate(data):
                orow = orig[r] if r < len(orig) else []
                for c, v in enumerate(row):
                    ov = orow[c] if c < len(orow) else ""
                    if v != ov:
                        ws.cell(r + 1, c + 1).value = from_text(v)
        wb.save(path)

    # ---------- editing helpers
    def copy_all(self):
        self.stash_current()
        rows = trim(self.sheets[self.current]["data"])
        out = io.StringIO()
        csv.writer(out, delimiter="\t", lineterminator="\n").writerows(rows)
        self.root.clipboard_clear()
        self.root.clipboard_append(out.getvalue())
        self.set_status(f"Copied {len(rows)} rows. Paste into Google Sheets with Ctrl+V.")

    def insert(self, what):
        cur = self.sheet.get_currently_selected()
        at = (cur.row if what == "row" else cur.column) if cur else 0
        if what == "row":
            self.sheet.insert_rows(1, idx=at, redraw=True)
        else:
            self.sheet.insert_columns(1, idx=at, redraw=True)
        self.sheets[self.current]["structural"] = True
        self.on_modified()

    def delete(self, what):
        if what == "row":
            sel = sorted(self.sheet.get_selected_rows(get_cells_as_rows=True))
            if sel:
                self.sheet.delete_rows(sel, redraw=True)
        else:
            sel = sorted(self.sheet.get_selected_columns(get_cells_as_columns=True))
            if sel:
                self.sheet.delete_columns(sel, redraw=True)
        if sel:
            self.sheets[self.current]["structural"] = True
            self.on_modified()

    def add_sheet(self):
        self.stash_current()
        names = {s["name"] for s in self.sheets}
        n = len(self.sheets) + 1
        while f"Sheet{n}" in names:
            n += 1
        data = pad([])
        self.sheets.append({"name": f"Sheet{n}", "data": data,
                            "original": [list(r) for r in data], "structural": False})
        self.tabs.add(ttk.Frame(self.tabs, height=1), text=f"Sheet{n}")
        self.tabs.select(len(self.sheets) - 1)
        self.dirty = True
        self.update_title()

    def rename_sheet(self):
        win = tk.Toplevel(self.root, bg=PANEL)
        win.title("Rename sheet")
        win.transient(self.root)
        dark_title_bar(win)
        var = tk.StringVar(value=self.sheets[self.current]["name"])
        e = ttk.Entry(win, textvariable=var, width=30)
        e.pack(padx=12, pady=12)
        e.select_range(0, "end")
        e.focus_set()

        def ok(event=None):
            new = var.get().strip()[:31]
            old = self.sheets[self.current]["name"]
            if new and new != old:
                if any(s["name"] == new for s in self.sheets):
                    dark_dialog(win, "A sheet with that name already exists.")
                    return
                if self.wb is not None and old in self.wb.sheetnames:
                    self.wb[old].title = new
                self.sheets[self.current]["name"] = new
                self.tabs.tab(self.current, text=new)
                self.dirty = True
                self.update_title()
            win.destroy()

        e.bind("<Return>", ok)
        ttk.Button(win, text="OK", command=ok).pack(pady=(0, 12))

    def focus_find(self):
        self.find_entry.focus_set()
        self.find_entry.select_range(0, "end")

    def find_next(self):
        term = self.find_var.get().lower()
        if not term:
            return
        data = self.sheet.get_sheet_data()
        cur = self.sheet.get_currently_selected()
        start = (cur.row, cur.column) if cur else (0, -1)
        nrows = len(data)
        ncols = max((len(r) for r in data), default=0)
        total = nrows * ncols
        pos = start[0] * ncols + start[1]
        for i in range(1, total + 1):
            p = (pos + i) % total
            r, c = divmod(p, ncols)
            if c < len(data[r]) and term in str(data[r][c]).lower():
                self.sheet.select_cell(r, c)
                self.sheet.see(r, c)
                self.on_select()
                self.set_status(f"Found at {get_column_letter(c + 1)}{r + 1}")
                return
        self.set_status(f"'{self.find_var.get()}' not found")

    def show_help(self):
        dark_dialog(self.root, (
            "Editing\n"
            "  - Double-click or just start typing in a cell to edit it.\n"
            "  - Right-click for insert/delete rows and columns.\n"
            "  - Ctrl+Z / Ctrl+Y undo and redo.\n\n"
            "Moving to Google Sheets\n"
            "  - Select cells and press Ctrl+C, or use 'Copy all' for the whole sheet.\n"
            "  - In Google Sheets click a cell and press Ctrl+V.\n\n"
            "Saving\n"
            "  - .xlsx: cells you didn't touch keep their formulas and formatting.\n"
            "    If you insert/delete rows or columns, that sheet is saved as plain values.\n"
            "  - .xls (old format) is saved as .xlsx.\n"
            "  - Formulas you type (starting with =) are saved, but this app doesn't calculate them;\n"
            "    Google Sheets or Excel will when the file is opened there."))

    def on_close(self):
        if self.confirm_discard():
            self.root.destroy()


def main():
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    enable_dark_native_ui()
    root = tk.Tk()
    root.withdraw()  # stay hidden until dark, so there is no white flash
    apply_dark_style(root)
    dark_title_bar(root)
    root.deiconify()
    App(root, sys.argv[1] if len(sys.argv) > 1 else None)
    root.mainloop()


if __name__ == "__main__":
    main()
