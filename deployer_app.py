"""CUCMProvisioner - dashboard.

Fill the Excel workbook, load it here, Validate -> Dry Run -> Deploy. Works with
CUCM 8.5 to 15 over AXL (version auto-detected). Results are written back into
the workbook (Status / Message / Updated columns).

Run:  pythonw deployer_app.py   (or run_app.bat)
"""

import json
import os
import queue
import subprocess
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from cucm_provisioner import COPYRIGHT, __author__, __license__, __version__
from cucm_provisioner import answer_files, workbook
from cucm_provisioner.axl_client import AXL_VERSIONS, AXLClient
from cucm_provisioner.engine import Deployer, results_for_workbook
from cucm_provisioner.objects import DEPLOY_PLAN, SHEET_BY_NAME
from cucm_provisioner.sample import SAMPLE
from cucm_provisioner.schema import get_schema, vkey
from ui_widgets import (FONT, FONT_SEMI, THEMES, Card, Chip, KpiTile, PillButton, ProgressRing,
                        RoundField, SmoothBar, StepBadge, Tabs, app_photo, enable_high_dpi,
                        init_display, px, round_photo, slim_scrollbar, status_photo,
                        style_switches)

HERE = os.path.dirname(os.path.abspath(__file__))
CONFIG = os.path.join(HERE, "config.json")
LOG_DIR = os.path.join(HERE, "logs")
TEMPLATES = os.path.join(HERE, "templates")

SHEET_ORDER = []
for _stage, _name in DEPLOY_PLAN:
    if _stage == "main" and _name not in SHEET_ORDER:
        SHEET_ORDER.append(_name)

OK_STATUSES = ("Success", "Updated", "Deleted")


def load_config():
    try:
        with open(CONFIG, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_config(cfg):
    try:
        with open(CONFIG, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
    except OSError:
        pass


class App(tk.Tk):
    def __init__(self):
        enable_high_dpi()
        super().__init__()
        self.title(f"CUCMProvisioner {__version__}")
        init_display(self)
        self.geometry(f"{px(1380)}x{px(900)}")
        try:
            self.state("zoomed")        # use the whole screen on Windows
        except tk.TclError:
            pass
        self.minsize(px(1180), px(760))
        ico = os.path.join(HERE, "app.ico")
        if os.path.exists(ico):
            try:
                self.iconbitmap(ico)
            except tk.TclError:
                pass
        self.cfg = load_config()
        self.theme = self.cfg.get("theme", "light")
        self.client = None
        self.conn_text = ""
        self.data = {}
        self.issues = []
        self.tasks = []
        self.inventory = {}
        self.sheet_status = {}       # sheet -> {status: count} from the last run / workbook
        self.log_lines = []          # (text, tag) - replayed when the theme changes
        self.ui_queue = queue.Queue()
        self.cancel = threading.Event()
        self.busy = False
        self._pwd = ""
        self._style()
        self._build()
        self.after(100, self._drain)
        wb = self.cfg.get("workbook")
        if wb and os.path.exists(wb):
            self.after(200, lambda: self.load_workbook(wb))

    @property
    def T(self):
        return THEMES[self.theme]

    # ------------------------------------------------------------------ UI
    def _style(self):
        T = self.T
        self.configure(bg=T["bg"])
        st = ttk.Style(self)
        try:
            st.theme_use("clam")
        except tk.TclError:
            pass
        st.configure(".", font=(FONT, 10), background=T["bg"], foreground=T["text"])
        # sidebar inputs
        flat = {k: T["field"] for k in ("fieldbackground", "background", "bordercolor",
                                        "lightcolor", "darkcolor", "selectbackground")}
        st.configure("Side.TCombobox", foreground=T["side_text"], arrowcolor=T["side_text"],
                     selectforeground=T["side_text"], borderwidth=0, padding=0, arrowsize=px(13),
                     **flat)
        st.map("Side.TCombobox", **{k: [("readonly", T["field"])] for k in flat},
               foreground=[("readonly", T["side_text"])], arrowcolor=[("active", T["primary"])])
        self.option_add("*TCombobox*Listbox.background", T["card"])
        self.option_add("*TCombobox*Listbox.foreground", T["text"])
        self.option_add("*TCombobox*Listbox.selectBackground", T["primary"])
        st.configure("Side.TCheckbutton", background=T["side"], foreground=T["side_text"],
                     font=(FONT, 9), padding=0)
        st.map("Side.TCheckbutton", background=[("active", T["side"])])
        style_switches(self, st, T)
        # tables
        for name in ("Plan.Treeview", "Flat.Treeview"):
            st.configure(name, background=T["card"], fieldbackground=T["card"],
                         foreground=T["text"], rowheight=px(30 if name == "Plan.Treeview" else 26),
                         borderwidth=0, font=(FONT, 10))
            st.map(name, background=[("selected", T["select"])],
                   foreground=[("selected", T["text"])])
            st.configure(name + ".Heading", background=T["head"], foreground=T["muted"],
                         font=(FONT_SEMI, 9), relief="flat", borderwidth=0, padding=px((6, 6)))
            st.map(name + ".Heading", background=[("active", T["border"])])
            st.layout(name, [("Treeview.treearea", {"sticky": "nswe"})])
        # no expand arrow: the first column shows a status ring and the sheet name
        st.layout("Plan.Treeview.Item", [("Treeitem.padding", {"sticky": "nswe", "children": [
            ("Treeitem.image", {"side": "left", "sticky": ""}),
            ("Treeitem.text", {"side": "left", "sticky": ""})]})])
        st.configure("Plan.Treeview.Item", padding=px((8, 0)))
        thumb = T["faint"] if self.theme == "dark" else "#C9D2E0"
        st.layout("Vertical.TScrollbar", [("Vertical.Scrollbar.trough", {"sticky": "ns", "children": [
            ("Vertical.Scrollbar.thumb", {"expand": 1, "sticky": "nswe"})]})])
        st.configure("Vertical.TScrollbar", background=thumb, troughcolor=T["card"], width=px(8),
                     arrowsize=px(8), gripcount=0, borderwidth=0, bordercolor=T["card"],
                     lightcolor=thumb, darkcolor=thumb)
        st.map("Vertical.TScrollbar", background=[("disabled", T["card"]), ("active", T["muted"])],
               lightcolor=[("disabled", T["card"])], darkcolor=[("disabled", T["card"])])
        st.configure("Flat.TPanedwindow", background=T["card"])

    def _build(self):
        T = self.T
        root = tk.Frame(self, bg=T["bg"])
        root.pack(fill="both", expand=True)
        self.root_frame = root
        side = tk.Frame(root, bg=T["side"], width=px(340))
        side.pack(side="left", fill="y")
        side.pack_propagate(False)
        main = tk.Frame(root, bg=T["bg"])
        main.pack(side="left", fill="both", expand=True, padx=px(18), pady=px(16))
        self._build_sidebar(side)
        self._build_main(main)

    # -- sidebar --------------------------------------------------------
    def _side_label(self, parent, text, muted=True, size=9, bold=False):
        T = self.T
        return tk.Label(parent, text=text, bg=parent.cget("bg"),
                        fg=T["side_muted"] if muted else T["side_text"],
                        font=(FONT_SEMI if bold else FONT, size), anchor="w", justify="left")

    def _step(self, parent, number, title):
        row = tk.Frame(parent, bg=self.T["side"])
        row.pack(fill="x", padx=px(20), pady=px((12, 6)))
        badge = StepBadge(row, self.T, number)
        badge.pack(side="left")
        self._side_label(row, title, muted=False, size=11, bold=True).pack(side="left", padx=px(10))
        return badge

    def _field(self, parent, variable, **kw):
        return RoundField(parent, self.T, variable, self.T["field"], self.T["side_text"], **kw)

    def _side_button(self, parent, text, icon, cmd, width, side="left", padx=0):
        b = PillButton(parent, self.T, text, cmd, kind="side", icon=icon, width=width, height=30,
                       font_size=9)
        b.pack(side=side, padx=padx)
        return b

    def _build_sidebar(self, side):
        T = self.T
        brand = tk.Frame(side, bg=T["side"])
        brand.pack(fill="x", padx=px(20), pady=px((16, 2)))
        tk.Label(brand, image=app_photo(self, px(46)), bg=T["side"], bd=0).pack(side="left")
        names = tk.Frame(brand, bg=T["side"])
        names.pack(side="left", padx=px(12))
        self._side_label(names, "CUCMProvisioner", muted=False, size=15, bold=True).pack(
            anchor="w")
        self._side_label(names, "Excel → CUCM over AXL  ·  8.5 – 15").pack(
            anchor="w")
        tk.Frame(side, bg=T["side2"], height=1).pack(fill="x", padx=px(20), pady=px((10, 0)))

        # 1 cluster
        self.step1 = self._step(side, 1, "Cluster")
        box = tk.Frame(side, bg=T["side"])
        box.pack(fill="x", padx=px(20))
        self.v_host = tk.StringVar(value=self.cfg.get("host", ""))
        self.v_user = tk.StringVar(value=self.cfg.get("user", ""))
        self.v_pwd = tk.StringVar(value=self._pwd)
        self.v_ver = tk.StringVar(value=self.cfg.get("version", "Auto"))
        self.v_tls = tk.BooleanVar(value=self.cfg.get("verify_tls", False))
        self._side_label(box, "Publisher (IP / FQDN)").grid(row=0, column=0, columnspan=2,
                                                           sticky="w")
        self._field(box, self.v_host).grid(
            row=1, column=0, columnspan=2, sticky="we", pady=px((2, 8)))
        self._side_label(box, "AXL user").grid(row=2, column=0, sticky="w")
        self._side_label(box, "Password").grid(row=2, column=1, sticky="w", padx=px((8, 0)))
        self._field(box, self.v_user).grid(
            row=3, column=0, sticky="we", pady=px((2, 8)))
        self._field(box, self.v_pwd, show="•").grid(
            row=3, column=1, sticky="we", pady=px((2, 8)), padx=px((8, 0)))
        self._side_label(box, "AXL version").grid(row=4, column=0, sticky="w")
        self._field(box, self.v_ver, values=["Auto"] + AXL_VERSIONS).grid(
            row=5, column=0, sticky="we", pady=px((2, 4)))
        ttk.Checkbutton(box, text="Verify TLS", variable=self.v_tls,
                        style="Side.TCheckbutton").grid(row=5, column=1, sticky="w", padx=px((8, 0)))
        box.columnconfigure(0, weight=1, uniform="half")
        box.columnconfigure(1, weight=1, uniform="half")
        btns = tk.Frame(side, bg=T["side"])
        btns.pack(fill="x", padx=px(20), pady=px((8, 0)))
        self.b_connect = PillButton(btns, T, "Connect", self.connect, kind="primary",
                                    icon="connect", width=146)
        self.b_connect.pack(side="left")
        self.b_inv = PillButton(btns, T, "Inventory", self.refresh_inventory, kind="side",
                                icon="apps", width=146)
        self.b_inv.pack(side="right")
        self.b_inv.config(state="normal" if self.client else "disabled")
        self.lbl_cluster = self._side_label(
            side, self.conn_text or "The AXL user needs the 'Standard AXL API Access' role.")
        self.lbl_cluster.configure(wraplength=px(295))
        self.lbl_cluster.pack(fill="x", padx=px(20), pady=px((8, 0)))
        self.step1.set(bool(self.client))

        # 2 workbook
        self.step2 = self._step(side, 2, "Workbook")
        self.v_wb = tk.StringVar(value="")
        chip_card = Card(side, T, pad=6, radius=8, fill=T["side2"], outline=T["field"])
        chip_card.pack(fill="x", padx=px(20))
        chip = chip_card.body
        self.lbl_wb_name = tk.Label(chip, text="No workbook loaded", bg=T["side2"],
                                    fg=T["side_text"], font=(FONT_SEMI, 10), anchor="w")
        self.lbl_wb_name.pack(fill="x", padx=px(6), pady=px((3, 0)))
        self.lbl_wb_dir = tk.Label(chip, text="Open one, or create a template", bg=T["side2"],
                                   fg=T["side_muted"], font=(FONT, 8), anchor="w",
                                   justify="left", wraplength=px(280))
        self.lbl_wb_dir.pack(fill="x", padx=px(6), pady=px((0, 3)))
        r1 = tk.Frame(side, bg=T["side"])
        r1.pack(fill="x", padx=px(20), pady=px((8, 0)))
        self._side_button(r1, "Open", "folder", self.browse, 95)
        self._side_button(r1, "Reload", "refresh", lambda: self.load_workbook(self.v_wb.get()),
                          95, padx=px(7))
        self._side_button(r1, "Excel", "excel", self.open_excel, 95, side="right")
        r2 = tk.Frame(side, bg=T["side"])
        r2.pack(fill="x", padx=px(20), pady=px((8, 0)))
        self._side_button(r2, "Blank template", "add", lambda: self.new_template(False), 146)
        self._side_button(r2, "Oman sample", "star", lambda: self.new_template(True), 146,
                          side="right")

        # 3 options
        self._step(side, 3, "Options")
        self.v_skip_done = tk.BooleanVar(value=self.cfg.get("skip_done", True))
        self.v_stop = tk.BooleanVar(value=self.cfg.get("stop_on_error", False))
        self.v_inplace = tk.BooleanVar(value=self.cfg.get("in_place", True))
        opts = tk.Frame(side, bg=T["side"])
        opts.pack(fill="x", padx=px(20))
        for text, var in (("Skip rows already deployed", self.v_skip_done),
                          ("Stop on first error", self.v_stop),
                          ("Write results into the same workbook", self.v_inplace)):
            ttk.Checkbutton(opts, text=text, variable=var, style="Side.TCheckbutton").pack(
                anchor="w", pady=px(2))
        r3 = tk.Frame(side, bg=T["side"])
        r3.pack(fill="x", padx=px(20), pady=px((8, 0)))
        self._side_button(r3, "Rollback", "undo", self.rollback, 146)
        self._side_button(r3, "Logs", "history", lambda: self._open_path(LOG_DIR), 146,
                          side="right")

        # footer: author + licence, version, theme
        foot = tk.Frame(side, bg=T["side"])
        foot.pack(side="bottom", fill="x", padx=px(20), pady=px((8, 12)))
        tk.Frame(foot, bg=T["side2"], height=1).pack(fill="x", pady=px((0, 10)))
        self._side_label(foot, COPYRIGHT, size=8).pack(anchor="w")
        lic = tk.Label(foot, text=f"{__license__}  \u00b7  About", bg=T["side"], fg=T["primary"],
                       font=(FONT, 8), cursor="hand2", anchor="w")
        lic.pack(anchor="w", pady=px((0, 8)))
        lic.bind("<Button-1>", lambda e: self.show_about())
        lic.bind("<Enter>", lambda e: lic.config(font=(FONT, 8, "underline")))
        lic.bind("<Leave>", lambda e: lic.config(font=(FONT, 8)))
        row = tk.Frame(foot, bg=T["side"])
        row.pack(fill="x")
        self._side_label(row, f"v{__version__}").pack(side="left")
        dark = self.theme == "dark"
        self._side_button(row, "Light" if dark else "Dark", "sun" if dark else "moon",
                          self.toggle_theme, 96, side="right")

    # -- main area -------------------------------------------------------
    def _build_main(self, main):
        T = self.T
        top = tk.Frame(main, bg=T["bg"])
        top.pack(fill="x")
        tk.Label(top, text="Deployment overview", bg=T["bg"], fg=T["text"],
                 font=(FONT_SEMI, 18)).pack(side="left")
        self.conn_pill = Chip(top, "Not connected", T["border"], T["muted"])
        self.conn_pill.pack(side="right")
        PillButton(top, T, "Install answer files", self.show_answer_files, icon="server",
                   font_size=9, height=30).pack(side="right", padx=px(10))
        if self.conn_text:
            self._show_connected()

        # KPIs + ring
        stats = tk.Frame(main, bg=T["bg"])
        stats.pack(fill="x", pady=px((14, 0)))
        ring_card = Card(stats, T, width=250, pad=12)
        ring_card.pack(side="right", fill="y", pady=px((0, 12)))
        grid = tk.Frame(stats, bg=T["bg"])
        grid.pack(side="left", fill="both", expand=True)
        self.kpi = {}
        tiles = (("rows", "Rows in workbook", "doc", T["accent"]),
                 ("pending", "Pending", "clock", T["pending"]),
                 ("ok", "Deployed", "check", T["ok"]),
                 ("exists", "Already existed", "copy", T["warn"]),
                 ("failed", "Failed", "close", T["bad"]),
                 ("issues", "Validation errors", "warning", T["bad"]))
        for i, (key, title, icon, color) in enumerate(tiles):
            tile = KpiTile(grid, T, title, icon, color)
            tile.grid(row=i // 3, column=i % 3, sticky="nsew", padx=px((0, 12)), pady=px((0, 12)))
            self.kpi[key] = tile
        for c in range(3):
            grid.columnconfigure(c, weight=1, uniform="kpi")
        rb = ring_card.body
        tk.Label(rb, text="Completion", bg=ring_card.fill, fg=T["muted"],
                 font=(FONT_SEMI, 9)).pack(anchor="w")
        self.ring = ProgressRing(rb, T, size=116)
        self.ring.pack(pady=px((0, 2)))
        legend = tk.Frame(rb, bg=ring_card.fill)
        legend.pack()
        for i, (text, color) in enumerate((("Deployed", T["ok"]), ("Existed", T["warn"]),
                                           ("Failed", T["bad"]), ("Pending", T["pending"]))):
            cell = tk.Frame(legend, bg=ring_card.fill)
            cell.grid(row=i // 2, column=i % 2, sticky="w", padx=px(6))
            d = px(9)
            tk.Label(cell, image=round_photo(self, d, d, d // 2, color), bg=ring_card.fill,
                     bd=0).pack(side="left")
            tk.Label(cell, text=text, fg=T["muted"], bg=ring_card.fill, font=(FONT, 8)).pack(
                side="left", padx=px((2, 0)))

        # actions
        act = Card(main, T, pad=14)
        act.pack(fill="x")
        ab = act.body
        row = tk.Frame(ab, bg=act.fill)
        row.pack(fill="x")
        self.b_validate = PillButton(row, T, "Validate", self.validate, icon="check")
        self.b_validate.pack(side="left")
        self.b_dry = PillButton(row, T, "Dry run", lambda: self.start_run(True), icon="play")
        self.b_dry.pack(side="left", padx=px(8))
        self.b_deploy = PillButton(row, T, "Deploy to CUCM", lambda: self.start_run(False),
                                   kind="primary", icon="send", width=170)
        self.b_deploy.pack(side="left")
        self.b_stop = PillButton(row, T, "Stop", self.stop, kind="danger", icon="stop")
        self.b_stop.pack(side="left", padx=px(8))
        self.b_stop.config(state="disabled")
        PillButton(row, T, "Clear selection", lambda: self.tree.selection_remove(
            self.tree.selection()), kind="ghost", icon="clear", font_size=9).pack(side="right")
        PillButton(row, T, "Select all", lambda: self.tree.selection_set(
            self.tree.get_children()), kind="ghost", icon="select", font_size=9).pack(side="right")
        self.progress = SmoothBar(ab, T)
        self.progress.pack(fill="x", pady=px((12, 4)))
        self.v_now = tk.StringVar(value="Load a workbook to begin.")
        tk.Label(ab, textvariable=self.v_now, bg=act.fill, fg=T["muted"], font=(FONT, 9),
                 anchor="w").pack(fill="x")

        # bottom tabs (packed before the plan so the plan takes the remaining space)
        bottom = Card(main, T, pad=10, height=210).fixed()
        bottom.pack(side="bottom", fill="x", pady=px((12, 0)))
        nb = Tabs(bottom.body, T)
        nb.pack(fill="both", expand=True)
        self.nb = nb
        self.log = ScrolledText(nb, height=8, font=("Cascadia Mono", 9), relief="flat", bd=0,
                                bg=T["log_bg"], fg=T["text"], insertbackground=T["text"],
                                padx=px(10), pady=px(6))
        self.log.tag_config("ok", foreground=T["ok"])
        self.log.tag_config("fail", foreground=T["bad"])
        self.log.tag_config("warn", foreground=T["warn"])
        self.log.tag_config("head", foreground=T["primary"])
        slim_scrollbar(self.log)
        nb.add(self.log, text="Activity log")

        issues_f = tk.Frame(nb, bg=T["card"])
        self.issue_tree = ttk.Treeview(issues_f, columns=("level", "sheet", "row", "msg"),
                                       show="headings", style="Flat.Treeview")
        for c, h, w in (("level", "Level", 80), ("sheet", "Sheet", 190), ("row", "Row", 50),
                        ("msg", "Message", 700)):
            self.issue_tree.heading(c, text=h, anchor="w")
            self.issue_tree.column(c, width=px(w), anchor="w", stretch=c == "msg")
        self.issue_tree.tag_configure("ERROR", foreground=T["bad"])
        self.issue_tree.tag_configure("WARN", foreground=T["warn"])
        self.issue_tree.tag_configure("INFO", foreground=T["muted"])
        self.issue_tree.pack(fill="both", expand=True)
        nb.add(issues_f, text="Validation")

        res_f = tk.Frame(nb, bg=T["card"])
        pane = ttk.PanedWindow(res_f, orient="horizontal", style="Flat.TPanedwindow")
        pane.pack(fill="both", expand=True)
        self.res_tree = ttk.Treeview(pane, columns=("status", "sheet", "item", "msg"),
                                     show="headings", style="Flat.Treeview")
        for c, h, w in (("status", "Status", 90), ("sheet", "Sheet", 160), ("item", "Item", 180),
                        ("msg", "Message", 380)):
            self.res_tree.heading(c, text=h, anchor="w")
            self.res_tree.column(c, width=px(w), anchor="w", stretch=c == "msg")
        for tag, color in (("Failed", T["bad"]), ("Success", T["ok"]), ("Updated", T["ok"]),
                           ("Deleted", T["ok"]), ("Exists", T["warn"]), ("Validated", T["info"]),
                           ("Skipped", T["muted"]), ("Not found", T["warn"])):
            self.res_tree.tag_configure(tag, foreground=color)
        self.res_tree.bind("<<TreeviewSelect>>", self._show_xml)
        pane.add(self.res_tree, weight=3)
        self.xml = ScrolledText(pane, font=("Cascadia Mono", 9), relief="flat", bd=0, width=60,
                                bg=T["log_bg"], fg=T["text"], insertbackground=T["text"],
                                padx=px(10), pady=px(6))
        slim_scrollbar(self.xml)
        pane.add(self.xml, weight=2)
        nb.add(res_f, text="Results / AXL XML")

        # deployment plan
        plan = Card(main, T, pad=14, height=300).fixed()
        plan.pack(fill="both", expand=True, pady=px((12, 0)))
        pb = plan.body
        hdr = tk.Frame(pb, bg=plan.fill)
        hdr.pack(fill="x", pady=px((0, 8)))
        tk.Label(hdr, text="Deployment plan", bg=plan.fill, fg=T["text"],
                 font=(FONT_SEMI, 12)).pack(side="left")
        tk.Label(hdr, text="Select sheets to run only those – none selected runs everything",
                 bg=plan.fill, fg=T["muted"], font=(FONT, 9)).pack(side="left", padx=px(12))
        cols = ("rows", "add", "update", "delete", "progress", "ok", "exists", "failed", "cluster",
                "state")
        heads = ("Rows", "Add", "Update", "Delete", "Progress", "Deployed", "Existed", "Failed",
                 "On CUCM", "State")
        widths = (60, 60, 64, 60, 80, 78, 72, 64, 78, 170)
        frame = tk.Frame(pb, bg=plan.fill)
        frame.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(frame, columns=cols, selectmode="extended",
                                 style="Plan.Treeview")
        for c, h, w in zip(cols, heads, widths):
            left = c == "state"
            self.tree.heading(c, text=h, anchor="w" if left else "center")
            self.tree.column(c, width=px(w), anchor="w" if left else "center",
                             stretch=left)
        self.tree.heading("#0", text="  Sheet", anchor="w")
        self.tree.column("#0", width=px(270), anchor="w", stretch=True)
        sb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("failed", background=T["bad_bg"])
        self.tree.tag_configure("ok", background=T["ok_bg"])
        self.tree.tag_configure("partial", background=T["warn_bg"])
        self.tree.tag_configure("stripe", background=T["stripe"])
        self.tree.tag_configure("empty", foreground=T["faint"])

        for text, tag in self.log_lines:
            self.log.insert("end", text + "\n", tag)
        self.log.see("end")
        self._refresh_table()

    def show_answer_files(self):
        """Day-0 step: platformConfig.xml / clusterConfig.xml for unattended installs."""
        path = self.v_wb.get()
        if not path or not os.path.exists(path):
            messagebox.showinfo("Install answer files", "Open or create a workbook first.")
            return
        try:
            install = workbook.read_install(path)
            if install is None:
                if not messagebox.askyesno(
                        "Install answer files",
                        "This workbook has no install sheets yet.\n\nAdd 'Install Settings' and "
                        "'Install Nodes' to it now? Nothing else in it is changed."):
                    return
                workbook.add_install_sheets(path)
                self.write_log("Added the install sheets to the workbook")
                if messagebox.askyesno("Install answer files", "Sheets added. Fill them in, save, "
                                       "then click 'Install answer files' again.\n\nOpen the "
                                       "workbook in Excel now?"):
                    self.open_excel()
                return
        except PermissionError:
            messagebox.showerror("Install answer files", "Close the workbook in Excel first.")
            return
        except Exception as e:
            messagebox.showerror("Install answer files", f"Cannot read {path}:\n{e}")
            return
        AnswerFilesWindow(self, path, *install)

    def show_about(self):
        """About window: name, version, author and the full MIT licence text."""
        T = self.T
        win = tk.Toplevel(self)
        win.title("About CUCMProvisioner")
        win.configure(bg=T["card"])
        win.geometry(f"{px(560)}x{px(520)}")
        win.transient(self)
        win.resizable(False, False)
        ico = os.path.join(HERE, "app.ico")
        if os.path.exists(ico):
            try:
                win.iconbitmap(ico)
            except tk.TclError:
                pass
        head = tk.Frame(win, bg=T["side"])
        head.pack(fill="x")
        tk.Label(head, image=app_photo(self, px(52)), bg=T["side"], bd=0).pack(
            side="left", padx=px(18), pady=px(16))
        names = tk.Frame(head, bg=T["side"])
        names.pack(side="left")
        tk.Label(names, text="CUCMProvisioner", bg=T["side"], fg=T["side_text"],
                 font=(FONT_SEMI, 15)).pack(anchor="w")
        tk.Label(names, text=f"Version {__version__}  \u00b7  Excel \u2192 CUCM over AXL (8.5 \u2013 15)",
                 bg=T["side"], fg=T["side_muted"], font=(FONT, 9)).pack(anchor="w")
        body = tk.Frame(win, bg=T["card"])
        body.pack(fill="both", expand=True, padx=px(18), pady=px(14))
        tk.Label(body, text=f"Author: {__author__}", bg=T["card"], fg=T["text"],
                 font=(FONT_SEMI, 10)).pack(anchor="w")
        tk.Label(body, text=f"Released under the {__license__}", bg=T["card"], fg=T["muted"],
                 font=(FONT, 9)).pack(anchor="w", pady=px((0, 10)))
        text = ScrolledText(body, height=14, font=("Cascadia Mono", 9), relief="flat", bd=0,
                            bg=T["log_bg"], fg=T["text"], wrap="word", padx=px(10), pady=px(8))
        text.pack(fill="both", expand=True)
        try:
            with open(os.path.join(HERE, "LICENSE"), encoding="utf-8") as f:
                # LICENSE is hard-wrapped at ~78 columns; reflow paragraphs to the window
                paras = [" ".join(p.split()) for p in f.read().split("\n\n") if p.strip()]
            text.insert("1.0", "\n\n".join(paras))
        except OSError:
            text.insert("1.0", f"{__license__}\n{COPYRIGHT}")
        slim_scrollbar(text)
        text.config(state="disabled")
        btns = tk.Frame(win, bg=T["card"])
        btns.pack(fill="x", padx=px(18), pady=px((0, 14)))
        PillButton(btns, T, "Close", win.destroy, kind="primary", width=110).pack(side="right")
        win.grab_set()
        win.focus_set()

    def _show_connected(self):
        self.conn_pill.config(text=self.conn_text, bg=self.T["ok_bg"],
                              fg=self.T["ok"])

    def toggle_theme(self):
        if self.busy:
            return
        self._pwd = self.v_pwd.get()
        self.theme = "dark" if self.theme == "light" else "light"
        wb = self.v_wb.get()
        now = self.v_now.get()
        pos, top = self.progress.value, self.progress.maximum
        self._save_cfg()
        self.root_frame.destroy()
        self._style()
        self._build()
        self.v_now.set(now)
        self.progress.config(maximum=top, value=pos)
        if wb:
            self._set_workbook_label(wb)
        self.step2.set(bool(self.data))
        self._fill_issues()
        for t in self.tasks:
            if t.status != "Pending":
                self.res_tree.insert("", "end", iid=str(id(t)),
                                     values=(t.status, t.sheet, t.label, t.message),
                                     tags=(t.status,))

    def _set_workbook_label(self, path):
        self.v_wb.set(path)
        self.lbl_wb_name.config(text=os.path.basename(path))
        self.lbl_wb_dir.config(text=os.path.dirname(path))

    # ----------------------------------------------------------- helpers
    def write_log(self, text):
        tag = None
        if text.startswith(("OK", "UPD", "DEL", "DRY")):
            tag = "ok"
        elif text.startswith(("FAIL", "ERROR", "UI error")):
            tag = "fail"
        elif text.startswith(("EXST", "SKIP", "MISS")):
            tag = "warn"
        elif text.startswith("---"):
            tag = "head"
        self.log_lines.append((text, tag))
        del self.log_lines[:-2000]
        self.log.insert("end", text + "\n", tag)
        self.log.see("end")

    def post(self, fn, *args):
        self.ui_queue.put((fn, args))

    def _drain(self):
        try:
            while True:
                fn, args = self.ui_queue.get_nowait()
                try:
                    fn(*args)
                except Exception as e:      # never let one UI update stop the queue
                    self.write_log(f"UI error: {e}")
        except queue.Empty:
            pass
        self.after(80, self._drain)

    def set_busy(self, busy, text=None):
        self.busy = busy
        state = "disabled" if busy else "normal"
        for b in (self.b_validate, self.b_dry, self.b_deploy, self.b_connect):
            b.config(state=state)
        self.b_inv.config(state="disabled" if busy or not self.client else "normal")
        self.b_stop.config(state="normal" if busy else "disabled")
        if text:
            self.v_now.set(text)

    def background(self, work, done=None, text="Working..."):
        if self.busy:
            return
        self.cancel.clear()
        self.set_busy(True, text)

        def runner():
            try:
                result = work()
                err = None
            except Exception as e:      # shown to the user
                result, err = None, e
            self.post(self._finish, done, result, err)
        threading.Thread(target=runner, daemon=True).start()

    def _finish(self, done, result, err):
        self.set_busy(False)
        if err is not None:
            self.write_log(f"ERROR: {err}")
            messagebox.showerror("CUCMProvisioner", str(err))
            return
        if done:
            done(result)

    def _save_cfg(self):
        self.cfg.update(host=self.v_host.get().strip(), user=self.v_user.get().strip(),
                        version=self.v_ver.get(), verify_tls=self.v_tls.get(),
                        workbook=self.v_wb.get(), skip_done=self.v_skip_done.get(),
                        stop_on_error=self.v_stop.get(), in_place=self.v_inplace.get(),
                        theme=self.theme)
        save_config(self.cfg)

    def _open_path(self, path):
        if not os.path.splitext(path)[1]:
            os.makedirs(path, exist_ok=True)
        try:
            os.startfile(path)
        except (AttributeError, OSError):
            subprocess.Popen(["xdg-open", path])

    @property
    def axl_version(self):
        if self.client:
            return self.client.version
        v = self.v_ver.get()
        return "12.5" if v == "Auto" else v

    # ----------------------------------------------------------- cluster
    def connect(self):
        host, user, pwd = self.v_host.get().strip(), self.v_user.get().strip(), self.v_pwd.get()
        if not host or not user or not pwd:
            messagebox.showwarning("Connect", "Enter publisher, AXL user and password.")
            return
        self._save_cfg()
        client = AXLClient(host, user, pwd, verify_tls=self.v_tls.get())

        version = self.v_ver.get()          # read here: Tk is not safe from the worker thread

        def work():
            return client.connect(version)

        def done(res):
            axl, cucm = res
            self.client = client
            self.conn_text = f"{host}  \u00b7  CUCM {cucm}  \u00b7  AXL {axl}"
            self._show_connected()
            self.step1.set(True)
            self.lbl_cluster.config(text=f"Connected. CUCM {cucm}, using AXL schema {axl}.")
            self.write_log(f"Connected to {host}: CUCM {cucm}, AXL {axl}")
            self.b_inv.config(state="normal")
            self.refresh_inventory()
        self.background(work, done, f"Connecting to {host}...")

    def refresh_inventory(self):
        if not self.client:
            return
        dep = Deployer(self.client, log=lambda t: self.post(self.write_log, t))

        def done(inv):
            self.inventory = inv
            self._refresh_table()
            self.v_now.set("Cluster inventory refreshed.")
        self.background(lambda: dep.inventory(self.cancel), done, "Reading cluster inventory...")

    # ----------------------------------------------------------- workbook
    def browse(self):
        path = filedialog.askopenfilename(title="Open deployment workbook",
                                          filetypes=[("Excel workbook", "*.xlsx")],
                                          initialdir=os.path.dirname(self.v_wb.get()) or TEMPLATES)
        if path:
            self.load_workbook(path)

    def new_template(self, sample):
        name = "CUCMProvisioner_Sample_Oman.xlsx" if sample else "CUCMProvisioner.xlsx"
        path = filedialog.asksaveasfilename(title="Create workbook", defaultextension=".xlsx",
                                            initialfile=name, initialdir=TEMPLATES,
                                            filetypes=[("Excel workbook", "*.xlsx")])
        if not path:
            return
        try:
            workbook.build_template(path, SAMPLE if sample else None)
        except PermissionError:
            messagebox.showerror("Template", "That file is open in Excel - close it first.")
            return
        self.write_log(f"Created {'sample' if sample else 'blank'} workbook {path}")
        self.load_workbook(path)

    def open_excel(self):
        if self.v_wb.get() and os.path.exists(self.v_wb.get()):
            self._open_path(self.v_wb.get())

    def load_workbook(self, path):
        if not path or not os.path.exists(path):
            return
        try:
            self.data = workbook.read_workbook(path)
        except PermissionError:
            messagebox.showerror("Workbook", "Cannot read the workbook - is it locked?")
            return
        except Exception as e:
            messagebox.showerror("Workbook", f"Cannot read {path}:\n{e}")
            return
        self._set_workbook_label(path)
        self.step2.set(True)
        settings = workbook.read_settings(path)     # Dashboard sheet: publisher / user
        if not self.v_host.get().strip() and settings.get("CUCM Publisher"):
            self.v_host.set(settings["CUCM Publisher"])
        if not self.v_user.get().strip() and settings.get("AXL User"):
            self.v_user.set(settings["AXL User"])
        self.tasks = []
        self._apply_statuses([])
        self._save_cfg()
        total = sum(len(v) for v in self.data.values())
        self.write_log(f"Loaded {os.path.basename(path)}: {total} row(s) in "
                       f"{sum(1 for v in self.data.values() if v)} sheet(s)")
        self.v_now.set(f"Workbook loaded - {total} row(s). Validate, then Dry run or Deploy.")
        self._refresh_table()
        self.validate(quiet=True)

    # ----------------------------------------------------------- table / KPIs
    def _refresh_table(self):
        sel = set(self.tree.selection())
        self.tree.delete(*self.tree.get_children())
        tot = {"rows": 0, "ok": 0, "exists": 0, "failed": 0, "pending": 0}
        for i, name in enumerate(SHEET_ORDER, start=1):
            rows = self.data.get(name, [])
            acts = {"Add": 0, "Update": 0, "Delete": 0}
            for r in rows:
                if r.action in ("Add", "Add/Update"):
                    acts["Add"] += 1
                elif r.action in acts:
                    acts[r.action] += 1
            st = self.sheet_status.get(name, {})
            ok = sum(st.get(s, 0) for s in OK_STATUSES)
            ex, fl = st.get("Exists", 0), st.get("Failed", 0)
            n = len([r for r in rows if r.action != "Skip"])
            inv = self.inventory.get(name, "")
            done = min(n, ok + ex)
            progress = f"{int(100 * done / n)}%" if n else ""
            tag = "stripe" if i % 2 == 0 else ""
            if not rows:
                state, tag = "", "empty"
            elif fl:
                state, tag = f"{fl} failed", "failed"
            elif n and done >= n:
                state, tag = "Done", "ok"
            elif done:
                state, tag = "Partly deployed", "partial"
            elif st.get("Validated"):
                state = "Dry run OK"
            else:
                state = "Ready"
            sh = SHEET_BY_NAME[name]
            if sh.min_version and self.client and vkey(self.axl_version) < vkey(sh.min_version):
                state = f"Needs CUCM {sh.min_version}+"
            ring = status_photo(self, self.T, done / n if n else 0,
                                "empty" if not rows else "failed" if fl else "")
            self.tree.insert("", "end", iid=name, text="  " + name, image=ring, values=(
                len(rows) or "", acts["Add"] or "", acts["Update"] or "",
                acts["Delete"] or "", progress, ok or "", ex or "", fl or "",
                inv if isinstance(inv, int) else ("!" if str(inv).startswith("error") else inv),
                state), tags=(tag,) if tag else ())
            tot["rows"] += len(rows)
            tot["ok"] += ok
            tot["exists"] += ex
            tot["failed"] += fl
            tot["pending"] += max(0, n - ok - ex - fl)
        for s in sel:
            if self.tree.exists(s):
                self.tree.selection_add(s)
        for k, v in tot.items():
            self.kpi[k].set(v)
        self.kpi["issues"].set(sum(1 for i in self.issues if i.level == "ERROR"))
        T = self.T
        work = tot["ok"] + tot["exists"] + tot["failed"] + tot["pending"]
        pct = int(round(100 * (tot["ok"] + tot["exists"]) / work)) if work else 0
        caption = "complete" if work else "no rows yet"
        self.ring.set([(tot["ok"], T["ok"]), (tot["exists"], T["warn"]),
                       (tot["failed"], T["bad"]), (tot["pending"], T["pending"])], pct, caption)

    # ----------------------------------------------------------- actions
    def _need_workbook(self):
        if not self.data:
            messagebox.showinfo("Workbook", "Open or create a workbook first.")
            return False
        return True

    def validate(self, quiet=False):
        if not self.data:
            if not quiet:
                self._need_workbook()
            return []
        dep = Deployer(self.client, version=self.axl_version, log=lambda *_: None)
        self.issues = dep.validate(self.data)
        self._fill_issues()
        errors = sum(1 for i in self.issues if i.level == "ERROR")
        warns = len(self.issues) - errors
        self.kpi["issues"].set(errors)
        msg = f"Validation (AXL {self.axl_version}): {errors} error(s), {warns} warning/info."
        self.write_log(msg)
        self.v_now.set(msg)
        if not quiet:
            self.nb.select(1)
        return self.issues

    def _fill_issues(self):
        self.issue_tree.delete(*self.issue_tree.get_children())
        for i in self.issues:
            self.issue_tree.insert("", "end", values=(i.level, i.sheet, i.row or "", i.message),
                                   tags=(i.level,))

    def start_run(self, dry_run):
        if not self._need_workbook():
            return
        self.load_workbook(self.v_wb.get())          # pick up edits made in Excel
        if not dry_run and not self.client:
            messagebox.showinfo("Deploy", "Connect to the CUCM publisher first.")
            return
        issues = self.validate(quiet=True)
        if any(i.level == "ERROR" for i in issues):
            self.nb.select(1)
            messagebox.showerror("Validation", "Fix the validation errors first (Validation tab).")
            return
        sheets = list(self.tree.selection()) or None
        dep = Deployer(None if dry_run else self.client, version=self.axl_version,
                       log=lambda t: self.post(self.write_log, t), log_dir=LOG_DIR)
        tasks = dep.plan(self.data, sheets, skip_done=self.v_skip_done.get())
        if not tasks:
            messagebox.showinfo("Nothing to do", "No rows to run (all Skip, or already deployed).")
            return
        n_del = sum(1 for t in tasks if t.stage == "delete")
        if not dry_run:
            host = self.v_host.get()
            text = (f"Send {len(tasks)} AXL request(s) to {host} (AXL {self.axl_version})?"
                    + (f"\n\n{n_del} of them DELETE objects." if n_del else ""))
            if not messagebox.askyesno("Deploy to CUCM", text, icon="warning"):
                return
        self.tasks = tasks
        self.res_tree.delete(*self.res_tree.get_children())
        self.progress.config(maximum=len(tasks), value=0)
        self.nb.select(0)
        label = "Dry run" if dry_run else "Deploying"
        self.write_log(f"--- {label}: {len(tasks)} request(s) ---")

        def progress(i, total, task):
            # snapshot now - the worker thread moves on before the UI catches up
            self.post(self._progress, i, total, task, label, task.status, task.message)

        stop_on_error = self.v_stop.get()

        def work():
            return dep.run(tasks, dry_run=dry_run, stop_on_error=stop_on_error,
                           cancel=self.cancel, progress=progress)
        self.background(work, lambda res: self._run_done(res, dry_run), f"{label}...")

    def _progress(self, i, total, task, label, status, message):
        self.progress.config(value=i)
        self.v_now.set(f"{label} {i}/{total}  -  {task.sheet}: {task.label}")
        iid = str(id(task))
        if status != "Pending" and not self.res_tree.exists(iid):
            self.res_tree.insert("", "end", iid=iid,
                                 values=(status, task.sheet, task.label, message), tags=(status,))
            self.res_tree.see(iid)

    def _run_done(self, tasks, dry_run):
        summary = {}
        for t in tasks:
            summary[t.status] = summary.get(t.status, 0) + 1
        text = ", ".join(f"{k} {v}" for k, v in sorted(summary.items()))
        self.write_log(f"--- Finished: {text}")
        self._apply_statuses(results_for_workbook(tasks))
        if not dry_run:
            path = self.v_wb.get()
            out = None if self.v_inplace.get() else workbook.default_output_path(path)
            while True:
                try:
                    written = workbook.write_results(path, results_for_workbook(tasks), out)
                    self.write_log(f"Results written to {written}")
                    break
                except PermissionError:
                    if not messagebox.askretrycancel(
                            "Save results", f"{os.path.basename(out or path)} is open in Excel.\n"
                                            "Close it and press Retry."):
                        self.write_log("Results NOT saved to the workbook.")
                        break
            if self.v_inplace.get():
                self.load_workbook(path)
                self.tasks = tasks          # loading clears them; Results still needs the XML
            if self.client:
                self.after(300, self.refresh_inventory)
        self._refresh_table()
        self.v_now.set(f"{'Dry run' if dry_run else 'Deployment'} finished: {text}")
        self.nb.select(2)
        if summary.get("Failed"):
            messagebox.showwarning("Finished", f"Finished with failures:\n{text}\n\n"
                                               "See the Results tab (select a row for the XML).")

    def _apply_statuses(self, results):
        """Put run results on the in-memory rows and recount per sheet."""
        by_row = {(sheet, row): status for sheet, row, status, _ in results}
        self.sheet_status = {}
        for sheet, rows in self.data.items():
            counts = {}
            for r in rows:
                r.status = by_row.get((sheet, r.excel_row), r.status)
                if r.status:
                    counts[r.status] = counts.get(r.status, 0) + 1
            self.sheet_status[sheet] = counts

    def _show_xml(self, _event=None):
        sel = self.res_tree.selection()
        if not sel:
            return
        task = next((t for t in self.tasks if str(id(t)) == sel[0]), None)
        self.xml.delete("1.0", "end")
        if task:
            self.xml.insert("end", f"{task.status}: {task.message}\n\n--- request ---\n"
                                   f"{task.request_xml}\n")
            if task.response_xml:
                self.xml.insert("end", f"--- response ---\n{task.response_xml}\n")

    def stop(self):
        self.cancel.set()
        self.v_now.set("Stopping after the current request...")

    def rollback(self):
        path = filedialog.askopenfilename(title="Workbook with deployment results",
                                          filetypes=[("Excel workbook", "*.xlsx")],
                                          initialdir=os.path.dirname(self.v_wb.get()) or TEMPLATES)
        if not path:
            return
        base, ext = os.path.splitext(path)
        out = f"{base}_ROLLBACK{ext}"
        try:
            n = workbook.make_rollback(path, out)
        except PermissionError:
            messagebox.showerror("Rollback", "Close the workbook in Excel first.")
            return
        self.write_log(f"Rollback workbook: {n} row(s) set to Delete -> {out}")
        if messagebox.askyesno("Rollback", f"{n} object(s) that were added are now Delete rows in\n"
                                           f"{out}\n\nLoad it now? (Review, then Deploy to remove "
                                           f"them.)"):
            self.load_workbook(out)


class AnswerFilesWindow(tk.Toplevel):
    """Checks the install sheets, asks for the passwords and writes the files."""

    PASSWORDS = (("os", "OS administrator"), ("security", "Security (cluster)"),
                 ("app", "Application user"))

    def __init__(self, app, path, settings, nodes):
        super().__init__(app)
        self.app, self.path, self.settings, self.nodes = app, path, settings, nodes
        T = self.T = app.T
        self.title("Install answer files")
        self.configure(bg=T["card"])
        self.geometry(f"{px(760)}x{px(640)}")
        self.minsize(px(700), px(560))
        self.transient(app)
        ico = os.path.join(HERE, "app.ico")
        if os.path.exists(ico):
            try:
                self.iconbitmap(ico)
            except tk.TclError:
                pass
        body = tk.Frame(self, bg=T["card"])
        body.pack(fill="both", expand=True, padx=px(20), pady=px(16))
        self._label(body, "Install answer files", 15, True).pack(anchor="w")
        self._label(body, "Creates platformConfig.xml for every node and clusterConfig.xml for each "
                          f"publisher, for a touchless install of version "
                          f"{settings.get('Version') or '?'}.", 9, muted=True).pack(
            anchor="w", pady=px((0, 10)))

        bottom = tk.Frame(body, bg=T["card"])
        bottom.pack(side="bottom", fill="x", pady=px((12, 0)))
        self.b_generate = PillButton(bottom, T, "Generate files", self.generate, kind="primary",
                                     icon="check", width=170)
        self.b_generate.pack(side="right")
        PillButton(bottom, T, "Close", self.destroy, width=100).pack(side="right", padx=px(8))
        warn = self._label(body, "The files hold your passwords in a form that can be reversed. "
                                 "Keep them private and delete them after the install.", 9)
        warn.configure(fg=T["warn"])
        warn.pack(side="bottom", anchor="w", pady=px((10, 0)))

        form = tk.Frame(body, bg=T["card"])
        form.pack(side="bottom", fill="x", pady=px((12, 0)))
        self._label(form, "Passwords", 10, True).grid(row=0, column=0, sticky="w")
        self._label(form, "Enter", 9, muted=True).grid(row=0, column=1, sticky="w")
        self._label(form, "Confirm", 9, muted=True).grid(row=0, column=2, sticky="w", padx=px((10, 0)))
        self.vars = {}
        for r, (key, text) in enumerate(self.PASSWORDS, start=1):
            self._label(form, text, 9).grid(row=r, column=0, sticky="w", padx=px((0, 12)), pady=px(3))
            pair = []
            for c in (1, 2):
                v = tk.StringVar()
                RoundField(form, T, v, T["head"], T["text"], show="\u2022").grid(
                    row=r, column=c, sticky="we", pady=px(3), padx=(px(10) if c == 2 else 0, 0))
                pair.append(v)
            self.vars[key] = pair
        form.columnconfigure(1, weight=1)
        form.columnconfigure(2, weight=1)

        problems = answer_files.validate(settings, nodes,
                                         get_schema().enums.get("XTimeZone") or ())
        columns = (("problem", "Fix these in the workbook, save it, then open this window again",
                    700),) if problems else (("role", "Role", 200), ("host", "Host name", 170),
                                             ("ip", "IP address", 130), ("files", "Files", 200))
        tree = ttk.Treeview(body, columns=[c[0] for c in columns], show="headings",
                            style="Flat.Treeview")
        for c, h, w in columns:
            tree.heading(c, text=h, anchor="w")
            tree.column(c, width=px(w), anchor="w")
        tree.pack(fill="both", expand=True)
        if problems:
            tree.tag_configure("bad", foreground=T["bad"])
            for p in problems:
                tree.insert("", "end", values=(p,), tags=("bad",))
            self.b_generate.config(state="disabled")
        for n in [] if problems else nodes:
            pub = answer_files.ROLES[n["Role"]][2]
            tree.insert("", "end", values=(n["Role"], n["Host Name"], n["IP Address"] or "DHCP",
                                           "platformConfig" + (" + clusterConfig" if pub else "")))
        self.problems = problems
        self.grab_set()
        self.focus_set()

    def _label(self, parent, text, size, bold=False, muted=False):
        return tk.Label(parent, text=text, bg=self.T["card"],
                        fg=self.T["muted"] if muted else self.T["text"],
                        font=(FONT_SEMI if bold else FONT, size), justify="left", wraplength=px(700))

    def generate(self):
        passwords = {}
        for key, text in self.PASSWORDS:
            first, second = (v.get() for v in self.vars[key])
            problem = answer_files.password_problem(first, self.settings["Version"])
            if not problem and first != second:
                problem = "does not match its confirmation"
            if problem:
                messagebox.showwarning("Passwords", f"{text} password {problem}.", parent=self)
                return
            passwords[key] = first
        base = filedialog.askdirectory(title="Save the answer files in", parent=self,
                                       initialdir=os.path.dirname(self.path))
        if not base:
            return
        name = os.path.splitext(os.path.basename(self.path))[0]
        folder = os.path.join(base, f"{name}_answer_files")
        if os.path.exists(folder) and not messagebox.askyesno(
                "Install answer files", f"{folder}\nalready exists. Replace the files for these "
                                        "nodes?", parent=self):
            return
        try:
            files = answer_files.build(self.settings, self.nodes, passwords)
            answer_files.write(files, folder)
        except OSError as e:
            messagebox.showerror("Install answer files", str(e), parent=self)
            return
        self.app.write_log(f"OK    {len(files)} answer file(s) written to {folder}")
        self.destroy()
        self.app._open_path(folder + os.sep)


if __name__ == "__main__":
    App().mainloop()
