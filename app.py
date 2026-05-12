"""
Lyceum International School – Timetable Generator v4.0
Tabbed interface, one tab per grade group.
"""
import os, sys, threading, subprocess, traceback
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, scrolledtext
from datetime import datetime

try:
    APP_DIR = os.path.dirname(os.path.abspath(__file__))
except NameError:
    APP_DIR = os.path.abspath(".")

if APP_DIR not in sys.path:
    sys.path.insert(0, APP_DIR)

IMPORT_ERROR = None
try:
    from data         import GRADE_GROUPS
    from excel_writer import generate_workbook, write_setup
    from openpyxl     import Workbook, load_workbook
except Exception as e:
    IMPORT_ERROR = str(e)
    GRADE_GROUPS = []

# ── Brand Colors ──────────────────────────────────────────────────
NAVY       = "#1C2331"
NAVY_DARK  = "#141A25"
NAVY_MED   = "#243044"
SKY        = "#4A90D9"
SKY_LIGHT  = "#6AAEE8"
SKY_PALE   = "#E8F3FC"
GOLD       = "#C9A84C"
WHITE      = "#FFFFFF"
OFF_WHITE  = "#F4F7FB"
CARD       = "#FFFFFF"
BORDER     = "#DDE5F0"
GREEN      = "#1E7A45"
GREEN_LT   = "#28A05A"
GREEN_PALE = "#E8F5EE"
ORANGE     = "#C25A1A"
ORANGE_LT  = "#D96E28"
RED        = "#B83232"
TEXT1      = "#1C2331"
TEXT2      = "#4A5568"
TEXT3      = "#8A95A5"
MUTED      = "#9CA3AF"

# ── Fonts ─────────────────────────────────────────────────────────
FH1   = ("Segoe UI", 13, "bold")
FH2   = ("Segoe UI", 11, "bold")
FH3   = ("Segoe UI", 10, "bold")
FB    = ("Segoe UI", 10)
FSM   = ("Segoe UI",  9)
FXSM  = ("Segoe UI",  8)
FMONO = ("Consolas",  9)
FBTN  = ("Segoe UI", 10, "bold")
FBSM  = ("Segoe UI",  9, "bold")

STREAM_BG = {"PED": SKY_PALE,  "NAT": GREEN_PALE}
STREAM_FG = {"PED": SKY,       "NAT": GREEN}

# Grade header colors (one per tab)
GRADE_COLORS = {
    "Grade 6":      "#2196F3",
    "Grade 7":      "#4CAF50",
    "Grade 8":      "#FF9800",
    "Grade 9":      "#9C27B0",
    "Grade 10":     "#F44336",
    "Grade 11-12 AL": "#00838F",
}


def btn(parent, text, cmd, bg, fg=WHITE, hbg=None,
        font=FBTN, px=14, py=7, **kw):
    b = tk.Button(parent, text=text, command=cmd, font=font,
                  bg=bg, fg=fg, activebackground=hbg or bg,
                  activeforeground=fg, relief="flat", bd=0,
                  padx=px, pady=py, cursor="hand2", **kw)
    if hbg:
        b.bind("<Enter>", lambda e: b.config(bg=hbg))
        b.bind("<Leave>", lambda e: b.config(bg=bg))
    return b


def divider(parent, color=BORDER, pad=6):
    tk.Frame(parent, bg=color, height=1).pack(fill="x", pady=pad)


def label(parent, text, font=FB, fg=TEXT1, bg=CARD, **kw):
    return tk.Label(parent, text=text, font=font, fg=fg, bg=bg, **kw)


def chip(parent, text, bg, fg):
    return tk.Label(parent, text=f" {text} ", font=("Segoe UI", 8, "bold"),
                    bg=bg, fg=fg, padx=4, pady=2, relief="flat")


# ══════════════════════════════════════════════════════════════════
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Lyceum International School — Timetable Generator")
        self.geometry("1280x820")
        self.minsize(1024, 700)
        self.configure(bg=OFF_WHITE)
        self.resizable(True, True)
        self._running = False
        self._tab_refs = {}   # grade_name -> dict of widgets
        self._build()
        self.after(300, self._startup)

    # ── FULL BUILD ────────────────────────────────────────────────
    def _build(self):
        self._build_topbar()
        self._build_notebook()
        self._build_log()
        self._build_statusbar()

    # ── TOP BAR ───────────────────────────────────────────────────
    def _build_topbar(self):
        bar = tk.Frame(self, bg=NAVY_DARK, height=64)
        bar.pack(fill="x"); bar.pack_propagate(False)

        # Logo circle
        cv = tk.Canvas(bar, width=40, height=40, bg=NAVY_DARK,
                        highlightthickness=0)
        cv.pack(side="left", padx=(16, 0), pady=12)
        cv.create_oval(2, 2, 38, 38, fill=SKY, outline=GOLD, width=2)
        cv.create_text(20, 20, text="L",
                       fill=WHITE, font=("Georgia", 15, "bold"))

        # School name
        nm = tk.Frame(bar, bg=NAVY_DARK)
        nm.pack(side="left", padx=10)
        tk.Label(nm, text="LYCEUM INTERNATIONAL SCHOOL",
                 font=("Georgia", 12, "bold"),
                 bg=NAVY_DARK, fg=WHITE).pack(anchor="w")
        tk.Label(nm, text="Timetable Management System  ·  Kurunegala",
                 font=FSM, bg=NAVY_DARK, fg="#7A9EC4").pack(anchor="w")

        # Right
        rr = tk.Frame(bar, bg=NAVY_DARK)
        rr.pack(side="right", padx=16)

        btn(rr, "📁  Set Folder", self._choose_folder,
            NAVY_MED, WHITE, SKY, font=FBSM, px=10, py=5
            ).pack(side="right", padx=(6, 0))

        self.folder_lbl = tk.Label(rr,
            text=f"  {APP_DIR}", font=FXSM,
            bg=NAVY_DARK, fg="#5A7A9A", wraplength=350, justify="right")
        self.folder_lbl.pack(side="right")

    # ── NOTEBOOK (TABBED) ─────────────────────────────────────────
    def _build_notebook(self):
        # Custom style for tabs
        style = ttk.Style(self)
        style.theme_use("clam")
        style.configure("Lyceum.TNotebook",
                         background=OFF_WHITE,
                         borderwidth=0,
                         tabmargins=[0, 4, 0, 0])
        style.configure("Lyceum.TNotebook.Tab",
                         background=NAVY_MED,
                         foreground="#AABBCC",
                         font=("Segoe UI", 10, "bold"),
                         padding=[18, 8],
                         borderwidth=0)
        style.map("Lyceum.TNotebook.Tab",
                  background=[("selected", WHITE), ("active", NAVY)],
                  foreground=[("selected", NAVY),  ("active", WHITE)])

        # Wrapper
        nb_wrap = tk.Frame(self, bg=NAVY_DARK, pady=4)
        nb_wrap.pack(fill="both", expand=True)

        self.nb = ttk.Notebook(nb_wrap, style="Lyceum.TNotebook")
        self.nb.pack(fill="both", expand=True, padx=6, pady=(0, 0))

        # Build one tab per grade + one Overview tab
        self._build_overview_tab()
        for grp in GRADE_GROUPS:
            self._build_grade_tab(grp)

    def _build_overview_tab(self):
        """Overview / home tab with all grades at a glance."""
        frame = tk.Frame(self.nb, bg=OFF_WHITE)
        self.nb.add(frame, text="  🏠  Overview  ")

        # Header
        hdr = tk.Frame(frame, bg=NAVY, height=52)
        hdr.pack(fill="x"); hdr.pack_propagate(False)
        tk.Label(hdr, text="  All Grade Groups — Overview",
                 font=FH1, bg=NAVY, fg=WHITE).pack(side="left", padx=16, pady=12)

        # Quick-action bar
        qa = tk.Frame(frame, bg=OFF_WHITE)
        qa.pack(fill="x", padx=20, pady=12)
        tk.Label(qa, text="Quick Actions:", font=FH3,
                 bg=OFF_WHITE, fg=TEXT1).pack(side="left", padx=(0,12))
        btn(qa, "🔄  Rebuild ALL Setup Sheets", self._rebuild_all,
            ORANGE, WHITE, ORANGE_LT, font=FBSM, px=12, py=6
            ).pack(side="left", padx=(0, 8))
        btn(qa, "▶  Generate ALL Grades", self._generate_all,
            GREEN, WHITE, GREEN_LT, font=FBSM, px=12, py=6
            ).pack(side="left")

        tk.Frame(frame, bg=BORDER, height=1).pack(fill="x", padx=20)

        # Scrollable grid of mini-cards
        outer = tk.Frame(frame, bg=OFF_WHITE)
        outer.pack(fill="both", expand=True, padx=20, pady=14)

        canvas = tk.Canvas(outer, bg=OFF_WHITE, highlightthickness=0)
        vsb    = ttk.Scrollbar(outer, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(fill="both", expand=True)
        inner = tk.Frame(canvas, bg=OFF_WHITE)
        win   = canvas.create_window((0,0), window=inner, anchor="nw")
        inner.bind("<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
            lambda e: canvas.itemconfig(win, width=e.width))
        canvas.bind_all("<MouseWheel>",
            lambda e: canvas.yview_scroll(-1*(e.delta//120), "units"))

        for col in range(3):
            inner.grid_columnconfigure(col, weight=1)

        self._overview_cards = {}
        for i, grp in enumerate(GRADE_GROUPS):
            r, c = i // 3, i % 3
            self._mini_card(inner, grp, r, c)

    def _mini_card(self, parent, grp, row, col):
        """Small summary card for the overview tab."""
        color = GRADE_COLORS.get(grp["name"], SKY)
        path  = os.path.join(APP_DIR, grp["file"])

        card = tk.Frame(parent, bg=CARD,
                         highlightbackground=BORDER, highlightthickness=1)
        card.grid(row=row, column=col, padx=8, pady=8, sticky="nsew")

        # Color stripe
        tk.Frame(card, bg=color, height=5).pack(fill="x")

        # Title
        th = tk.Frame(card, bg=CARD)
        th.pack(fill="x", padx=14, pady=(10,4))
        tk.Label(th, text=grp["name"], font=FH2, bg=CARD, fg=TEXT1
                 ).pack(side="left")
        dot_c = GREEN if os.path.exists(path) else ORANGE
        dot_t = "●  Ready" if os.path.exists(path) else "○  Missing"
        status_lbl = tk.Label(th, text=dot_t, font=FXSM, bg=CARD, fg=dot_c)
        status_lbl.pack(side="right")

        # Stats
        stats = tk.Frame(card, bg=CARD)
        stats.pack(fill="x", padx=14, pady=4)
        cls_count = len(grp["classes"])
        tch_count = len(grp["teachers"])
        for txt, col_fg in [(f"📚 {cls_count} classes", SKY),
                             (f"👥 {tch_count} teachers", GREEN)]:
            tk.Label(stats, text=txt, font=FSM, bg=CARD, fg=col_fg
                     ).pack(side="left", padx=(0,12))

        # Subject totals
        for stream, subjs in grp["subjects"].items():
            total = sum(s[3] for s in subjs)
            bg = STREAM_BG.get(stream, SKY_PALE)
            fg = STREAM_FG.get(stream, SKY)
            row2 = tk.Frame(card, bg=CARD)
            row2.pack(fill="x", padx=14, pady=1)
            tk.Label(row2, text=f" {stream} ", font=("Segoe UI",8,"bold"),
                     bg=bg, fg=fg, padx=4, pady=1).pack(side="left")
            tk.Label(row2, text=f"  {len(subjs)} subj · {total} p/wk",
                     font=FXSM, bg=CARD, fg=TEXT3).pack(side="left")

        tk.Frame(card, bg=BORDER, height=1).pack(fill="x", padx=10, pady=6)

        # Buttons
        foot = tk.Frame(card, bg=CARD)
        foot.pack(fill="x", padx=14, pady=(0,10))
        btn(foot, "📂 Open", lambda p=path: self._open_file(p),
            OFF_WHITE, SKY, SKY_PALE, font=FBSM, px=8, py=5
            ).pack(side="left", padx=(0,6))
        btn(foot, "▶ Generate", lambda g=grp: self._start_generate([g]),
            color, WHITE, font=FBSM, px=10, py=5
            ).pack(side="left")

        # Open grade tab shortcut
        btn(foot, "→ Details",
            lambda n=grp["name"]: self._switch_tab(n),
            OFF_WHITE, TEXT2, BORDER, font=FBSM, px=8, py=5
            ).pack(side="right")

        self._overview_cards[grp["name"]] = {
            "status_lbl": status_lbl,
            "dot_color": dot_c
        }

    def _switch_tab(self, grade_name):
        """Switch to a grade's tab."""
        for i in range(self.nb.index("end")):
            if grade_name in self.nb.tab(i, "text"):
                self.nb.select(i)
                break

    # ── GRADE TAB ─────────────────────────────────────────────────
    def _build_grade_tab(self, grp):
        name   = grp["name"]
        color  = GRADE_COLORS.get(name, SKY)
        path   = os.path.join(APP_DIR, grp["file"])
        tab_lbl = f"  {name}  "

        frame = tk.Frame(self.nb, bg=OFF_WHITE)
        self.nb.add(frame, text=tab_lbl)

        # ── Tab header ──
        hdr = tk.Frame(frame, bg=color, height=56)
        hdr.pack(fill="x"); hdr.pack_propagate(False)

        tk.Label(hdr, text=f"  {name}", font=("Segoe UI",14,"bold"),
                 bg=color, fg=WHITE).pack(side="left", padx=6, pady=12)

        # File status badge
        status_lbl = tk.Label(hdr,
            text="✅  File Ready" if os.path.exists(path) else "⚠  File Missing",
            font=FXSM, bg=color,
            fg="#CCFFCC" if os.path.exists(path) else GOLD)
        status_lbl.pack(side="right", padx=16)

        # ── Two-column layout ──
        body = tk.Frame(frame, bg=OFF_WHITE)
        body.pack(fill="both", expand=True)

        left  = tk.Frame(body, bg=OFF_WHITE, width=420)
        left.pack(side="left", fill="y", padx=(16,8), pady=12)
        left.pack_propagate(False)

        right = tk.Frame(body, bg=OFF_WHITE)
        right.pack(side="left", fill="both", expand=True, padx=(0,16), pady=12)

        # ── LEFT: Info panels ──
        self._info_card(left, grp, color)
        self._teachers_card(left, grp, color)

        # ── RIGHT: Action panel + subjects ──
        self._action_panel(right, grp, color, path, status_lbl)
        self._subjects_card(right, grp, color)

        # Store refs
        self._tab_refs[name] = {
            "grp": grp,
            "path": path,
            "status_lbl": status_lbl,
            "color": color,
        }

    def _info_card(self, parent, grp, color):
        """Classes & streams info card."""
        card = tk.Frame(parent, bg=CARD,
                         highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", pady=(0, 10))

        # Card title
        ct = tk.Frame(card, bg=color, height=30)
        ct.pack(fill="x"); ct.pack_propagate(False)
        tk.Label(ct, text="  Classes & Streams", font=("Segoe UI",9,"bold"),
                 bg=color, fg=WHITE).pack(side="left", padx=8, pady=5)

        body = tk.Frame(card, bg=CARD)
        body.pack(fill="x", padx=12, pady=10)

        # Class chips grouped by stream
        streams = grp["streams"]
        for stream in streams:
            row = tk.Frame(body, bg=CARD)
            row.pack(fill="x", pady=3)
            bg = STREAM_BG.get(stream, SKY_PALE)
            fg = STREAM_FG.get(stream, SKY)
            tk.Label(row, text=f" {stream} ",
                     font=("Segoe UI",8,"bold"), bg=fg, fg=WHITE,
                     padx=6, pady=2).pack(side="left", padx=(0,8))
            classes = [c for c,s in grp["classes"].items() if s==stream]
            for cls in classes:
                tk.Label(row, text=cls, font=FXSM,
                         bg=bg, fg=fg, padx=6, pady=2,
                         relief="flat").pack(side="left", padx=(0,3))

        divider(card, BORDER, 0)
        tk.Label(card, text=f"  Total: {len(grp['classes'])} classes  ·  "
                             f"{len(grp['teachers'])} teachers  ·  "
                             f"{len(grp['streams'])} stream(s)",
                 font=FXSM, bg=CARD, fg=TEXT3
                 ).pack(anchor="w", padx=12, pady=6)

    def _teachers_card(self, parent, grp, color):
        """Scrollable teacher list."""
        card = tk.Frame(parent, bg=CARD,
                         highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="both", expand=True)

        ct = tk.Frame(card, bg=color, height=30)
        ct.pack(fill="x"); ct.pack_propagate(False)
        tk.Label(ct, text=f"  Teachers  ({len(grp['teachers'])})",
                 font=("Segoe UI",9,"bold"), bg=color, fg=WHITE
                 ).pack(side="left", padx=8, pady=5)

        # Scrollable list
        canvas = tk.Canvas(card, bg=CARD, highlightthickness=0, height=220)
        vsb    = ttk.Scrollbar(card, orient="vertical", command=canvas.yview)
        canvas.configure(yscrollcommand=vsb.set)
        vsb.pack(side="right", fill="y")
        canvas.pack(fill="both", expand=True)
        inner = tk.Frame(canvas, bg=CARD)
        win   = canvas.create_window((0,0), window=inner, anchor="nw")
        inner.bind("<Configure>",
            lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
        canvas.bind("<Configure>",
            lambda e: canvas.itemconfig(win, width=e.width))

        for i, (tid, tname, tsubj, tstream) in enumerate(grp["teachers"]):
            row = tk.Frame(inner, bg=CARD if i%2==0 else "#F8FAFD")
            row.pack(fill="x")

            bg = STREAM_BG.get(tstream, SKY_PALE)
            fg = STREAM_FG.get(tstream, SKY)
            tk.Label(row, text=f" {tstream} ", font=("Segoe UI",7,"bold"),
                     bg=fg, fg=WHITE, padx=3, pady=1
                     ).pack(side="left", padx=(8,6), pady=4)
            tk.Label(row, text=tid, font=("Segoe UI",8,"bold"),
                     bg=row.cget("bg"), fg=fg, width=5, anchor="w"
                     ).pack(side="left")
            tk.Label(row, text=tname, font=("Segoe UI",9,"bold"),
                     bg=row.cget("bg"), fg=TEXT1
                     ).pack(side="left", padx=(0,8))
            tk.Label(row, text=tsubj, font=FXSM,
                     bg=row.cget("bg"), fg=TEXT3
                     ).pack(side="right", padx=8)

    def _action_panel(self, parent, grp, color, path, status_lbl):
        """Primary action buttons card."""
        card = tk.Frame(parent, bg=CARD,
                         highlightbackground=BORDER, highlightthickness=1)
        card.pack(fill="x", pady=(0,10))

        ct = tk.Frame(card, bg=color, height=30)
        ct.pack(fill="x"); ct.pack_propagate(False)
        tk.Label(ct, text="  Actions", font=("Segoe UI",9,"bold"),
                 bg=color, fg=WHITE).pack(side="left", padx=8, pady=5)

        body = tk.Frame(card, bg=CARD)
        body.pack(fill="x", padx=14, pady=12)

        # Instruction
        tk.Label(body,
                 text="1. Open Excel below  →  2. Edit Setup sheet  →  3. Save  →  4. Click Generate",
                 font=FSM, bg=CARD, fg=TEXT2, anchor="w"
                 ).pack(fill="x", pady=(0,10))

        # Buttons row
        br = tk.Frame(body, bg=CARD)
        br.pack(fill="x")

        btn(br, "📂  Open Excel",
            lambda p=path: self._open_file(p),
            OFF_WHITE, SKY, SKY_PALE, font=FBSM, px=14, py=8
            ).pack(side="left", padx=(0,8))

        btn(br, "🔄  Rebuild Setup",
            lambda g=grp, sl=status_lbl: self._rebuild_one(g, sl),
            ORANGE, WHITE, ORANGE_LT, font=FBSM, px=14, py=8
            ).pack(side="left", padx=(0,8))

        gen_btn = btn(br, "▶  GENERATE TIMETABLES",
                      lambda g=grp, sl=status_lbl: self._start_generate([g]),
                      color, WHITE, font=("Segoe UI",10,"bold"), px=18, py=8)
        gen_btn.pack(side="left")

        # Progress / result label
        self._tab_refs.setdefault(grp["name"], {})
        prog = tk.Label(body, text="", font=FSM, bg=CARD, fg=TEXT3)
        prog.pack(anchor="w", pady=(8,0))
        self._tab_refs[grp["name"]]["prog_lbl"] = prog
        self._tab_refs[grp["name"]]["gen_btn"]  = gen_btn

    def _subjects_card(self, parent, grp, color):
        """Subjects table per stream."""
        for stream, subjs in grp["subjects"].items():
            card = tk.Frame(parent, bg=CARD,
                             highlightbackground=BORDER, highlightthickness=1)
            card.pack(fill="x", pady=(0,8))

            bg_stream = STREAM_FG.get(stream, SKY)
            ct = tk.Frame(card, bg=bg_stream, height=28)
            ct.pack(fill="x"); ct.pack_propagate(False)
            total_pw = sum(s[3] for s in subjs)
            tk.Label(ct,
                     text=f"  {stream} Stream Subjects  ·  "
                          f"{len(subjs)} subjects  ·  {total_pw} periods/week",
                     font=("Segoe UI",9,"bold"), bg=bg_stream, fg=WHITE
                     ).pack(side="left", padx=8, pady=4)

            # Table header
            cols = [("Code",10), ("Subject",24), ("Teacher ID",12),
                    ("Periods/Wk",12), ("Room",10), ("Notes",20)]
            hrow = tk.Frame(card, bg="#F0F4F8")
            hrow.pack(fill="x", padx=8, pady=(4,0))
            for hdr_txt, w in cols:
                tk.Label(hrow, text=hdr_txt, font=("Segoe UI",8,"bold"),
                         bg="#F0F4F8", fg=TEXT2, width=w, anchor="w"
                         ).pack(side="left", padx=2, pady=4)

            tk.Frame(card, bg=BORDER, height=1).pack(fill="x", padx=8)

            # Rows
            for i, (code, name, tid, pw, room, *rest) in enumerate(subjs):
                notes = rest[0] if rest else ""
                row   = tk.Frame(card, bg=CARD if i%2==0 else "#F8FAFD")
                row.pack(fill="x", padx=8)

                bg_c = STREAM_BG.get(stream, SKY_PALE)
                fg_c = STREAM_FG.get(stream, SKY)

                for txt, w, bold in [
                    (code,  10, True),
                    (name,  24, False),
                    (tid,   12, False),
                    (str(pw), 12, True),
                    (room,  10, False),
                    (notes[:25], 20, False),
                ]:
                    tk.Label(row, text=txt,
                             font=("Segoe UI", 8, "bold" if bold else "normal"),
                             bg=row.cget("bg"),
                             fg=fg_c if bold else TEXT2,
                             width=w, anchor="w"
                             ).pack(side="left", padx=2, pady=3)

    # ── LOG ───────────────────────────────────────────────────────
    def _build_log(self):
        log_frame = tk.Frame(self, bg="#111520", height=185)
        log_frame.pack(fill="x", side="bottom")
        log_frame.pack_propagate(False)

        # Toolbar
        tb = tk.Frame(log_frame, bg="#0E1119")
        tb.pack(fill="x")
        tk.Label(tb, text="  ■  Generation Log",
                 font=("Segoe UI",9,"bold"), bg="#0E1119", fg="#C8A840",
                 pady=5).pack(side="left", padx=8)
        btn(tb, "Clear", self._clear_log,
            "#1A2035", "#888888", "#252C45",
            font=FBSM, px=8, py=3
            ).pack(side="right", padx=6, pady=3)
        btn(tb, "📂 Open Excel", self._open_active_excel,
            SKY, WHITE, SKY_LIGHT,
            font=FBSM, px=8, py=3
            ).pack(side="right", padx=(0,2), pady=3)

        self.log_box = scrolledtext.ScrolledText(
            log_frame, font=FMONO,
            bg="#1A1E2C", fg="#CDD3DE",
            relief="flat", bd=0, wrap="word", state="disabled"
        )
        self.log_box.pack(fill="both", expand=True)
        for tag, color in [("ok","#6FBF73"),("warn","#F4A84A"),
                            ("err","#E06C6C"),("info","#6CB8E8"),
                            ("head","#E8C86A"),("dim","#404860")]:
            self.log_box.tag_config(tag, foreground=color,
                font=FMONO if tag!="head" else ("Consolas",9,"bold"))

    # ── STATUS BAR ────────────────────────────────────────────────
    def _build_statusbar(self):
        bar = tk.Frame(self, bg=NAVY_DARK, height=24)
        bar.pack(fill="x", side="bottom"); bar.pack_propagate(False)
        self.status_lbl = tk.Label(bar, text="  Ready",
                                    font=FXSM, bg=NAVY_DARK, fg="#5A7A9A")
        self.status_lbl.pack(side="left", padx=12)
        self._clk = tk.Label(bar, font=FXSM, bg=NAVY_DARK, fg="#3A5A7A")
        self._clk.pack(side="right", padx=12)
        self._tick()

    def _tick(self):
        self._clk.config(text=datetime.now().strftime(
            "%A, %d %B %Y   %H:%M:%S  "))
        self.after(1000, self._tick)

    # ── STARTUP ───────────────────────────────────────────────────
    def _startup(self):
        if IMPORT_ERROR:
            self._log(f"❌  Import error: {IMPORT_ERROR}", "err")
            self._log(f"   Ensure all .py files are in: {APP_DIR}", "warn")
            return
        n_cls = sum(len(g["classes"]) for g in GRADE_GROUPS)
        n_tch = sum(len(g["teachers"]) for g in GRADE_GROUPS)
        self._log(f"✅  Lyceum Timetable Generator — {APP_DIR}", "ok")
        self._log(f"   {len(GRADE_GROUPS)} grades · {n_cls} classes · {n_tch} teachers", "info")
        missing = [g["file"] for g in GRADE_GROUPS
                   if not os.path.exists(os.path.join(APP_DIR, g["file"]))]
        if missing:
            self._log(f"⚠  {len(missing)} Excel file(s) missing — click 🔄 Rebuild Setup", "warn")
        else:
            self._log("✅  All 6 Excel workbooks found", "ok")
        self._log("", "")
        self._log("WORKFLOW:  Open Excel → Edit Setup sheet → Save → Click ▶ Generate", "head")

    # ── ACTIONS ───────────────────────────────────────────────────
    def _choose_folder(self):
        global APP_DIR
        folder = filedialog.askdirectory(
            title="Select folder with app.py and Excel files")
        if folder:
            APP_DIR = folder
            if APP_DIR not in sys.path:
                sys.path.insert(0, APP_DIR)
            self.folder_lbl.config(text=f"  {APP_DIR}")
            self._log(f"Folder → {APP_DIR}", "info")

    def _open_file(self, path):
        if not os.path.exists(path):
            messagebox.showwarning("File Not Found",
                f"File not found:\n{path}\n\nClick 🔄 Rebuild Setup first.")
            return
        try:
            if sys.platform == "win32":    os.startfile(path)
            elif sys.platform == "darwin": subprocess.Popen(["open", path])
            else:                          subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _open_active_excel(self):
        """Open the Excel for whichever grade tab is active."""
        active = self.nb.select()
        tab_txt = self.nb.tab(active, "text").strip()
        for name, refs in self._tab_refs.items():
            if name in tab_txt:
                self._open_file(refs["path"]); return
        # Fallback: first grade
        if GRADE_GROUPS:
            self._open_file(os.path.join(APP_DIR, GRADE_GROUPS[0]["file"]))

    def _rebuild_one(self, grp, status_lbl):
        self._rebuild_grades([grp], [status_lbl])

    def _rebuild_all(self):
        grps = GRADE_GROUPS
        sls  = [self._tab_refs.get(g["name"],{}).get("status_lbl") for g in grps]
        self._rebuild_grades(grps, sls)

    def _rebuild_grades(self, grade_list, status_labels):
        self._log("", ""); self._log("━"*52, "dim")
        self._log("🔄  Rebuilding Setup Sheets …", "head")

        def _run():
            for grp, sl in zip(grade_list, status_labels):
                path = os.path.join(APP_DIR, grp["file"])
                try:
                    if os.path.exists(path):
                        wb = load_workbook(path)
                    else:
                        wb = Workbook(); wb.remove(wb.active)
                        for sn in (["Setup"] + list(grp["classes"].keys())
                                   + ["Conflict Log","Teacher Overview"]
                                   + [t[1][:31] for t in grp["teachers"]]):
                            if sn not in wb.sheetnames:
                                wb.create_sheet(sn)
                    if "Setup" not in wb.sheetnames:
                        wb.create_sheet("Setup", 0)
                    ws = wb["Setup"]
                    for r in ws.iter_rows():
                        for c in r: c.value = None
                    write_setup(ws, grp)
                    wb.save(path)
                    self._log(f"  ✅  {grp['file']}", "ok")
                    if sl:
                        self.after(0, lambda l=sl:
                            l.config(text="✅  File Ready",
                                     fg="#CCFFCC"))
                    # Overview card
                    ov = self._overview_cards.get(grp["name"],{})
                    lbl = ov.get("status_lbl")
                    if lbl:
                        self.after(0, lambda l=lbl:
                            l.config(text="●  Ready", fg=GREEN))
                except Exception as e:
                    self._log(f"  ❌  {grp['file']}: {e}", "err")
            self._log("Done.", "ok")

        threading.Thread(target=_run, daemon=True).start()

    def _generate_all(self):
        self._start_generate(GRADE_GROUPS)

    def _start_generate(self, grade_groups):
        if self._running:
            messagebox.showinfo("Busy", "Generation already in progress.")
            return
        self._set_busy(True)
        self._log("", ""); self._log("━"*52, "dim")
        self._log(f"Generating {len(grade_groups)} grade group(s) …", "head")
        # Show "Running…" on cards
        for grp in grade_groups:
            refs = self._tab_refs.get(grp["name"],{})
            pl = refs.get("prog_lbl")
            if pl: self.after(0, lambda l=pl: l.config(
                text="⏳  Running …", fg=ORANGE))
        threading.Thread(target=self._run_generate,
                          args=(grade_groups,), daemon=True).start()

    def _run_generate(self, grade_groups):
        tc = tdb = 0
        for grp in grade_groups:
            path = os.path.join(APP_DIR, grp["file"])
            self._log(f"\n── {grp['name']} ──", "head")
            refs = self._tab_refs.get(grp["name"], {})
            if not os.path.exists(path):
                self._log(f"  ⚠  File missing: {grp['file']}", "warn")
                self._log("  → Click 🔄 Rebuild Setup first.", "warn")
                pl = refs.get("prog_lbl")
                if pl: self.after(0, lambda l=pl:
                    l.config(text="⚠  File missing", fg=ORANGE))
                continue
            try:
                nc, ndb = generate_workbook(
                    grp, path,
                    log_callback=lambda m: self._log(f"  {m}"))
                tc += nc; tdb += ndb
                tag = "ok" if nc==0 else "warn"
                msg = "✅  Done — zero conflicts" if nc==0 \
                      else f"⚠  Done — {nc} conflict(s)"
                self._log(f"  {msg}", tag)
                # Update labels
                pl  = refs.get("prog_lbl")
                sl  = refs.get("status_lbl")
                if pl: self.after(0, lambda l=pl, m=msg, t=tag:
                    l.config(text=m, fg=GREEN if t=="ok" else ORANGE))
                if sl: self.after(0, lambda l=sl:
                    l.config(text="✅  File Ready", fg="#CCFFCC"))
                ov = self._overview_cards.get(grp["name"],{})
                ol = ov.get("status_lbl")
                if ol: self.after(0, lambda l=ol:
                    l.config(text="●  Ready", fg=GREEN))
            except Exception as e:
                self._log(f"  ❌  {e}", "err")
                self._log(traceback.format_exc(), "err")
                pl = refs.get("prog_lbl")
                if pl: self.after(0, lambda l=pl:
                    l.config(text="❌  Error — see log", fg=RED))

        self._log("", ""); self._log("━"*52, "dim")
        final = "✅  ALL DONE — Zero conflicts!" if tc==0 \
                else f"⚠  Done — {tc} conflict(s). Check Conflict Log sheets."
        self._log(final, "ok" if tc==0 else "warn")
        self.after(0, lambda: self._set_busy(False))
        self.after(0, lambda: self.status_lbl.config(
            text=f"  Last run: {datetime.now():%H:%M:%S}  ·  "
                 f"Conflicts: {tc}  ·  Double-bookings: {tdb}"))

    def _set_busy(self, busy):
        self._running = busy

    def _clear_log(self):
        self.log_box.config(state="normal")
        self.log_box.delete("1.0","end")
        self.log_box.config(state="disabled")

    def _log(self, msg, tag=""):
        def _do():
            self.log_box.config(state="normal")
            self.log_box.insert("end", msg+"\n", tag or ())
            self.log_box.see("end")
            self.log_box.config(state="disabled")
        self.after(0, _do)


if __name__ == "__main__":
    app = App()
    app.mainloop()
