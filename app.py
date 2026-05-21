"""
508 宿舍公款记账本 v4.0 — CustomTkinter
"""

import customtkinter as ctk
from tkinter import messagebox, filedialog
import json, os, csv
from datetime import datetime
from pathlib import Path

DATA_DIR = Path(__file__).parent / "data"
DATA_DIR.mkdir(exist_ok=True)
DATA_FILE = DATA_DIR / "transactions.json"
MOD_LOG_FILE = DATA_DIR / "mod_log.json"

# ── 主题配置 ──
ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")

# ── 配色 ──
class C:
    BG = "#F0F2F5"
    CARD = "#FFFFFF"
    PRIMARY = "#5B5FC7"
    PRIMARY_HOVER = "#4B4FB7"
    PRIMARY_LIGHT = "#E8E8FD"
    SUCCESS = "#059669"
    SUCCESS_LIGHT = "#D1FAE5"
    DANGER = "#E11D48"
    DANGER_LIGHT = "#FFE4E6"
    WARNING = "#D97706"
    TEXT = "#1A1D23"
    TEXT_SEC = "#6B7280"
    TEXT_MUTED = "#9CA3AF"
    BORDER = "#E5E7EB"
    SIDEBAR = "#111318"
    SIDEBAR_HOVER = "#1C1F26"
    SIDEBAR_ACTIVE = "#252830"
    SIDEBAR_TEXT = "#8B8FA3"
    SIDEBAR_TEXT_ACTIVE = "#FFFFFF"
    SIDEBAR_ACCENT = "#5B5FC7"

QUICK_EXPENSES = [
    {"label": "订水",   "amount": 15.7,  "icon": "💧", "color": "#3B82F6"},
    {"label": "空调",   "amount": 100,   "icon": "❄️", "color": "#06B6D4"},
    {"label": "电费",   "amount": 100,   "icon": "⚡", "color": "#F59E0B"},
    {"label": "水费",   "amount": 80,    "icon": "🚰", "color": "#8B5CF6"},
    {"label": "充电费", "amount": 200,   "icon": "🔋", "color": "#10B981"},
    {"label": "洁厕灵", "amount": 6,     "icon": "🧹", "color": "#EC4899"},
    {"label": "洗衣液", "amount": 50.32, "icon": "🧴", "color": "#14B8A6"},
    {"label": "日用品", "amount": 10,    "icon": "🛒", "color": "#F97316"},
]
QUICK_INCOMES = [
    {"label": "收钱 800", "amount": 800, "icon": "💰", "color": "#22C55E"},
    {"label": "收钱 400", "amount": 400, "icon": "💰", "color": "#16A34A"},
    {"label": "平账归零", "amount": 0,   "icon": "📊", "color": "#64748B"},
]


class App(ctk.CTk):
    def __init__(self):
        super().__init__()
        self.title("508 宿舍公款记账本")
        self.geometry("1220x800")
        self.minsize(1020, 700)
        self.configure(fg_color=C.BG)

        self.transactions = []
        self.load_data()

        # 左侧导航栏
        self.sidebar = ctk.CTkFrame(self, width=220, corner_radius=0,
                                     fg_color=C.SIDEBAR)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)

        # 主内容区
        self.main = ctk.CTkFrame(self, fg_color=C.BG, corner_radius=0)
        self.main.pack(side="right", fill="both", expand=True)

        self.build_sidebar()
        self.nav_buttons = {}
        self.show_home()
        self.protocol("WM_DELETE_WINDOW", self.on_close)

    # ── 数据操作 ──
    def load_data(self):
        if DATA_FILE.exists():
            with open(DATA_FILE, "r", encoding="utf-8") as f:
                self.transactions = json.load(f)
        else:
            self.transactions = []

    def save_data(self):
        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(self.transactions, f, ensure_ascii=False, indent=2)

    def log_mod(self, action, detail, before=None, after=None):
        entry = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                 "action": action, "detail": detail}
        if before:
            entry["before"] = before
        if after:
            entry["after"] = after
        logs = []
        if MOD_LOG_FILE.exists():
            with open(MOD_LOG_FILE, "r", encoding="utf-8") as f:
                logs = json.load(f)
        logs.append(entry)
        with open(MOD_LOG_FILE, "w", encoding="utf-8") as f:
            json.dump(logs, f, ensure_ascii=False, indent=2)

    def add_tx(self, desc, amount, category="支出"):
        tx = {"id": max((t["id"] for t in self.transactions), default=0) + 1,
              "date": datetime.now().strftime("%Y-%m-%d"),
              "time": datetime.now().strftime("%H:%M"), "desc": desc,
              "amount": round(amount, 2), "category": category}
        self.transactions.append(tx)
        self._sort_and_recalc()
        self.save_data()
        self.log_mod("新增", f"{desc} {'+' if amount > 0 else ''}{amount:.2f}")
        return tx

    def del_tx(self, tid):
        tx = next((t for t in self.transactions if t["id"] == tid), None)
        self.transactions = [t for t in self.transactions if t["id"] != tid]
        self._sort_and_recalc()
        self.save_data()
        if tx:
            self.log_mod("删除", f"{tx['date']} {tx['desc']} {tx['amount']:+.2f}")

    def balance(self):
        if self.transactions and "balance" in self.transactions[-1]:
            return self.transactions[-1]["balance"]
        return sum(t["amount"] for t in self.transactions)

    def monthly(self, y=None, m=None):
        now = datetime.now()
        y = y or now.year
        m = m or now.month
        ml = [t for t in self.transactions if t["date"].startswith(f"{y}-{m:02d}")]
        inc = sum(t["amount"] for t in ml if t["amount"] > 0)
        exp = sum(t["amount"] for t in ml if t["amount"] < 0)
        return {"income": inc, "expense": exp, "net": inc + exp, "count": len(ml)}

    def cat_stats(self):
        cats = {}
        for t in self.transactions:
            if t["amount"] < 0:
                cats[t["desc"]] = cats.get(t["desc"], 0) + abs(t["amount"])
        return sorted(cats.items(), key=lambda x: -x[1])

    def import_excel(self, fp):
        try:
            from openpyxl import load_workbook
            import re
            wb = load_workbook(fp, data_only=True)
            ws = wb.active
            n = 0
            for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
                v = row[0]
                if not v or not isinstance(v, str):
                    continue
                m = re.search(r'(\d+)月(\d+)日\s*([+-])\s*([\d.]+)\s*(.*)', v.strip())
                if m:
                    mo, d, s, a, desc = m.groups()
                    amt = float(a)
                    amt = -amt if s == "-" else amt
                    self.transactions.append({
                        "id": len(self.transactions) + 1,
                        "date": f"2025-{int(mo):02d}-{int(d):02d}",
                        "time": "00:00",
                        "desc": desc.strip() or ("收钱" if s == "+" else "其他"),
                        "amount": round(amt, 2),
                        "category": "收入" if s == "+" else "支出"})
                    n += 1
            self.save_data()
            return n
        except Exception as e:
            return f"导入失败: {e}"

    def _sort_and_recalc(self):
        self.transactions.sort(key=lambda t: (t["date"], t["id"]))
        if not self.transactions:
            return
        first = self.transactions[0]
        bal = round(first["balance"] - first["amount"], 2) if "balance" in first else 0
        for t in self.transactions:
            bal = round(bal + t["amount"], 2)
            t["balance"] = bal

    def clear_main(self):
        for w in self.main.winfo_children():
            w.destroy()

    def flash(self, msg):
        bar = ctk.CTkFrame(self.main, height=36, fg_color=C.SUCCESS, corner_radius=0)
        bar.pack(side="bottom", fill="x")
        ctk.CTkLabel(bar, text=f"  ✓  {msg}", font=("SF Pro Text", 13, "bold"),
                      text_color="white", anchor="w").pack(side="left", padx=12)
        self.after(2800, bar.destroy)

    # ── 侧边栏 ──
    def build_sidebar(self):
        # Logo
        logo_f = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        logo_f.pack(fill="x", pady=(32, 8))
        ctk.CTkLabel(logo_f, text="🏠", font=("", 36)).pack()
        ctk.CTkLabel(logo_f, text="508 宿舍", font=("SF Pro Display", 18, "bold"),
                      text_color="#FFFFFF").pack(pady=(6, 0))
        ctk.CTkLabel(logo_f, text="公款记账本", font=("SF Pro Text", 11),
                      text_color=C.SIDEBAR_TEXT).pack(pady=(2, 0))

        # 分隔线
        ctk.CTkFrame(self.sidebar, height=1, fg_color="#2A2D35").pack(fill="x", padx=24, pady=(20, 14))

        # 导航按钮
        self.nav_items = [
            ("home",    "◈  首页",     self.show_home),
            ("record",  "✎  记账",     self.show_record),
            ("history", "☰  记录",     self.show_history),
            ("stats",   "◉  统计",     self.show_stats),
            ("modlog",  "↻  变更日志", self.show_mod_log),
            ("import",  "⚙  数据管理", self.show_import),
        ]
        self.nav_buttons = {}
        for k, label, cmd in self.nav_items:
            btn = ctk.CTkButton(
                self.sidebar, text=label, anchor="w",
                font=("SF Pro Text", 14),
                fg_color="transparent", hover_color=C.SIDEBAR_HOVER,
                text_color=C.SIDEBAR_TEXT, height=42, corner_radius=8,
                command=lambda kk=k, c=cmd: self.switch_page(kk, c))
            btn.pack(fill="x", padx=14, pady=2)
            self.nav_buttons[k] = btn

        # 版本
        ctk.CTkLabel(self.sidebar, text="v4.0", font=("SF Pro Text", 10),
                      text_color="#2A2D35").pack(side="bottom", pady=14)

    def switch_page(self, k, cmd):
        for kk, btn in self.nav_buttons.items():
            if kk == k:
                btn.configure(fg_color=C.SIDEBAR_ACTIVE,
                              text_color=C.SIDEBAR_TEXT_ACTIVE)
            else:
                btn.configure(fg_color="transparent",
                              text_color=C.SIDEBAR_TEXT)
        cmd()

    # ── 首页 ──
    def show_home(self):
        self.clear_main()

        # 标题
        top = ctk.CTkFrame(self.main, fg_color="transparent")
        top.pack(fill="x", padx=30, pady=(24, 8))
        ctk.CTkLabel(top, text="首页总览", font=("SF Pro Display", 26, "bold"),
                      text_color=C.TEXT).pack(side="left")
        ctk.CTkLabel(top, text=datetime.now().strftime("%Y年%m月%d日"),
                      font=("SF Pro Text", 13), text_color=C.TEXT_MUTED).pack(side="right")

        # 余额卡片
        bal_card = ctk.CTkFrame(self.main, fg_color=C.PRIMARY, corner_radius=16)
        bal_card.pack(fill="x", padx=30, pady=(4, 14))
        bal_inner = ctk.CTkFrame(bal_card, fg_color="transparent")
        bal_inner.pack(fill="x", padx=36, pady=28)
        ctk.CTkLabel(bal_inner, text="当前余额", font=("SF Pro Text", 13),
                      text_color="#B4B8FF").pack(anchor="w")
        bal = self.balance()
        ctk.CTkLabel(bal_inner, text=f"¥ {bal:,.2f}",
                      font=("SF Pro Display", 44, "bold"),
                      text_color="white").pack(anchor="w", pady=(4, 0))
        # 月度小结
        sf = ctk.CTkFrame(bal_inner, fg_color="transparent")
        sf.pack(anchor="w", pady=(20, 0))
        ms = self.monthly()
        for lb, vl, cl in [("本月收入", ms["income"], "#86EFAC"),
                            ("本月支出", abs(ms["expense"]), "#FCA5A5"),
                            ("本月净额", ms["net"], "#93C5FD")]:
            f = ctk.CTkFrame(sf, fg_color="transparent")
            f.pack(side="left", padx=(0, 40))
            ctk.CTkLabel(f, text=lb, font=("SF Pro Text", 11),
                          text_color="#B4B8FF").pack(anchor="w")
            ctk.CTkLabel(f, text=f"¥ {vl:,.2f}",
                          font=("SF Pro Display", 18, "bold"),
                          text_color=cl).pack(anchor="w")

        # 下半部分
        bt = ctk.CTkFrame(self.main, fg_color="transparent")
        bt.pack(fill="both", expand=True, padx=30, pady=(0, 16))

        # 最近交易
        lc = ctk.CTkFrame(bt, fg_color=C.CARD, corner_radius=14)
        lc.pack(side="left", fill="both", expand=True, padx=(0, 12))
        ctk.CTkLabel(lc, text="最近交易", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 8))
        recent = self.transactions[-8:][::-1]
        if not recent:
            ctk.CTkLabel(lc, text="暂无记录\n点击左侧「记账」开始",
                          font=("SF Pro Text", 14),
                          text_color=C.TEXT_MUTED).pack(expand=True)
        else:
            for t in recent:
                self.tx_row(lc, t)

        # 快捷操作
        rc = ctk.CTkFrame(bt, fg_color=C.CARD, corner_radius=14, width=310)
        rc.pack(side="right", fill="y", padx=(12, 0))
        rc.pack_propagate(False)
        ctk.CTkLabel(rc, text="快捷操作", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 8))
        qf = ctk.CTkFrame(rc, fg_color="transparent")
        qf.pack(fill="x", padx=18)
        for it in QUICK_EXPENSES[:4]:
            self.qbtn_exp(qf, it)
        ctk.CTkFrame(rc, height=1, fg_color=C.BORDER).pack(fill="x", padx=24, pady=12)
        for it in QUICK_INCOMES[:2]:
            self.qbtn_inc(rc, it)

    def tx_row(self, p, t):
        r = ctk.CTkFrame(p, fg_color="transparent")
        r.pack(fill="x", padx=24, pady=2)
        dot_color = C.SUCCESS if t["amount"] > 0 else C.DANGER
        dot = ctk.CTkFrame(r, width=10, height=10, corner_radius=5, fg_color=dot_color)
        dot.pack(side="left", padx=(0, 12), pady=12)
        inf = ctk.CTkFrame(r, fg_color="transparent")
        inf.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(inf, text=t["desc"], font=("SF Pro Text", 13, "bold"),
                      text_color=C.TEXT, anchor="w").pack(anchor="w")
        ctk.CTkLabel(inf, text=t["date"], font=("SF Pro Text", 11),
                      text_color=C.TEXT_MUTED, anchor="w").pack(anchor="w")
        s = "+" if t["amount"] > 0 else ""
        ctk.CTkLabel(r, text=f"{s}{t['amount']:,.2f}",
                      font=("SF Pro Display", 14, "bold"),
                      text_color=dot_color).pack(side="right", padx=4)

    def qbtn_exp(self, p, it):
        b = ctk.CTkFrame(p, fg_color=C.CARD, corner_radius=10,
                          border_width=1, border_color=C.BORDER)
        b.pack(fill="x", pady=3)
        top = ctk.CTkFrame(b, fg_color="transparent")
        top.pack(fill="x", padx=12, pady=8)
        ctk.CTkLabel(top, text=it["icon"], font=("", 22),
                      fg_color=C.PRIMARY_LIGHT, corner_radius=6,
                      width=36, height=36).pack(side="left", padx=(0, 10))
        inf = ctk.CTkFrame(top, fg_color="transparent")
        inf.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(inf, text=it["label"], font=("SF Pro Text", 13, "bold"),
                      text_color=C.TEXT, anchor="w").pack(anchor="w")
        ctk.CTkLabel(inf, text=f"-¥{it['amount']:.2f}", font=("SF Pro Text", 11),
                      text_color=C.DANGER, anchor="w").pack(anchor="w")
        def clk():
            self.add_tx(it["label"], -it["amount"], "支出")
            self.show_home()
            self.flash(f"已记账: {it['label']} -¥{it['amount']:.2f}")
        b.bind("<Button-1>", lambda e: clk())
        for child in b.winfo_children():
            child.bind("<Button-1>", lambda e: clk())

    def qbtn_inc(self, p, it):
        b = ctk.CTkFrame(p, fg_color=C.CARD, corner_radius=10,
                          border_width=1, border_color=C.BORDER)
        b.pack(fill="x", padx=18, pady=3)
        bg_c = C.SUCCESS_LIGHT if it["amount"] > 0 else C.BORDER
        top = ctk.CTkFrame(b, fg_color="transparent")
        top.pack(fill="x", padx=12, pady=8)
        ctk.CTkLabel(top, text=it["icon"], font=("", 22),
                      fg_color=bg_c, corner_radius=6,
                      width=36, height=36).pack(side="left", padx=(0, 10))
        inf = ctk.CTkFrame(top, fg_color="transparent")
        inf.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(inf, text=it["label"], font=("SF Pro Text", 13, "bold"),
                      text_color=C.TEXT, anchor="w").pack(anchor="w")
        if it["amount"] > 0:
            ctk.CTkLabel(inf, text=f"+¥{it['amount']:.2f}", font=("SF Pro Text", 11),
                          text_color=C.SUCCESS, anchor="w").pack(anchor="w")
        else:
            ctk.CTkLabel(inf, text="余额归零", font=("SF Pro Text", 11),
                          text_color=C.TEXT_SEC, anchor="w").pack(anchor="w")
        def clk():
            if it["amount"] == 0:
                bal = self.balance()
                if bal != 0:
                    self.add_tx("平账", -bal, "平账")
                    self.show_home()
                    self.flash("已平账")
            else:
                self.add_tx(it["label"][:2], it["amount"], "收入")
                self.show_home()
                self.flash(f"已记账: {it['label'][:2]} +¥{it['amount']:.2f}")
        b.bind("<Button-1>", lambda e: clk())
        for child in b.winfo_children():
            child.bind("<Button-1>", lambda e: clk())

    # ── 记账页 ──
    def show_record(self):
        self.clear_main()
        # 标题
        top = ctk.CTkFrame(self.main, fg_color="transparent")
        top.pack(fill="x", padx=30, pady=(24, 8))
        ctk.CTkLabel(top, text="记账", font=("SF Pro Display", 26, "bold"),
                      text_color=C.TEXT).pack(side="left")

        # 快捷支出
        c1 = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        c1.pack(fill="x", padx=30, pady=(0, 12))
        ctk.CTkLabel(c1, text="快捷支出", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 4))
        g = ctk.CTkFrame(c1, fg_color="transparent")
        g.pack(fill="x", padx=18, pady=(0, 18))
        for i, it in enumerate(QUICK_EXPENSES):
            r, c = divmod(i, 4)
            self.exp_card(g, it, r, c)

        # 快捷收入
        c2 = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        c2.pack(fill="x", padx=30, pady=(0, 12))
        ctk.CTkLabel(c2, text="快捷收入", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 4))
        g2 = ctk.CTkFrame(c2, fg_color="transparent")
        g2.pack(fill="x", padx=18, pady=(0, 18))
        for i, it in enumerate(QUICK_INCOMES):
            bg_c = C.SUCCESS_LIGHT if it["amount"] > 0 else C.BORDER
            b = ctk.CTkFrame(g2, fg_color=C.CARD, corner_radius=10,
                              border_width=1, border_color=C.BORDER)
            b.grid(row=0, column=i, padx=6, pady=6, sticky="nsew")
            g2.columnconfigure(i, weight=1)
            ctk.CTkLabel(b, text=it["icon"], font=("", 30),
                          fg_color=bg_c, corner_radius=8).pack(pady=(14, 4), fill="x", padx=20)
            ctk.CTkLabel(b, text=it["label"], font=("SF Pro Text", 14, "bold"),
                          text_color=C.TEXT).pack()
            if it["amount"] > 0:
                ctk.CTkLabel(b, text=f"+¥{it['amount']:.0f}", font=("SF Pro Text", 13),
                              text_color=C.SUCCESS).pack(pady=(4, 14))
            else:
                ctk.CTkLabel(b, text="余额归零", font=("SF Pro Text", 13),
                              text_color=C.TEXT_SEC).pack(pady=(4, 14))
            def clk(e=None, it=it):
                if it["amount"] == 0:
                    bal = self.balance()
                    if bal != 0:
                        self.add_tx("平账", -bal, "平账")
                else:
                    self.add_tx(it["label"][:2], it["amount"], "收入")
                self.show_record()
            b.bind("<Button-1>", lambda e, it=it: clk(it=it))
            for child in b.winfo_children():
                child.bind("<Button-1>", lambda e, it=it: clk(it=it))

        # 自定义记账
        c3 = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        c3.pack(fill="x", padx=30, pady=(0, 16))
        ctk.CTkLabel(c3, text="自定义记账", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 8))
        fm = ctk.CTkFrame(c3, fg_color="transparent")
        fm.pack(fill="x", padx=24, pady=(0, 18))
        # 描述
        ctk.CTkLabel(fm, text="描述", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=0, column=0, sticky="w", padx=5, pady=6)
        self.cd = ctk.CTkEntry(fm, font=("SF Pro Text", 14), height=38,
                                corner_radius=8, border_width=1)
        self.cd.grid(row=0, column=1, sticky="ew", padx=5, pady=6)
        # 类型
        self.ct = ctk.StringVar(value="expense")
        ctk.CTkLabel(fm, text="类型", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=1, column=0, sticky="w", padx=5, pady=6)
        tf = ctk.CTkFrame(fm, fg_color="transparent")
        tf.grid(row=1, column=1, sticky="w", padx=5, pady=6)
        ctk.CTkRadioButton(tf, text="支出 (-)", variable=self.ct, value="expense",
                            font=("SF Pro Text", 12), text_color=C.DANGER,
                            fg_color=C.DANGER, hover_color=C.DANGER).pack(side="left")
        ctk.CTkRadioButton(tf, text="收入 (+)", variable=self.ct, value="income",
                            font=("SF Pro Text", 12), text_color=C.SUCCESS,
                            fg_color=C.SUCCESS, hover_color=C.SUCCESS).pack(side="left", padx=12)
        # 金额
        ctk.CTkLabel(fm, text="金额", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=2, column=0, sticky="w", padx=5, pady=6)
        self.ca = ctk.CTkEntry(fm, font=("SF Pro Text", 14), height=38,
                                corner_radius=8, border_width=1)
        self.ca.grid(row=2, column=1, sticky="ew", padx=5, pady=6)
        fm.columnconfigure(1, weight=1)
        ctk.CTkButton(fm, text="确认记账", font=("SF Pro Text", 13, "bold"),
                       fg_color=C.PRIMARY, hover_color=C.PRIMARY_HOVER,
                       height=40, corner_radius=8, command=self.submit_custom
                       ).grid(row=3, column=1, sticky="w", padx=5, pady=12)

    def exp_card(self, p, it, row, col):
        b = ctk.CTkFrame(p, fg_color=C.CARD, corner_radius=10,
                          border_width=1, border_color=C.BORDER)
        b.grid(row=row, column=col, padx=5, pady=5, sticky="nsew")
        p.columnconfigure(col, weight=1)
        ctk.CTkLabel(b, text=it["icon"], font=("", 28),
                      fg_color=C.PRIMARY_LIGHT, corner_radius=8).pack(pady=(14, 4), fill="x", padx=20)
        ctk.CTkLabel(b, text=it["label"], font=("SF Pro Text", 13, "bold"),
                      text_color=C.TEXT).pack()
        ctk.CTkLabel(b, text=f"-¥{it['amount']:.2f}", font=("SF Pro Text", 12),
                      text_color=C.DANGER).pack(pady=(4, 14))
        def clk():
            self.add_tx(it["label"], -it["amount"], "支出")
            self.show_record()
        b.bind("<Button-1>", lambda e: clk())
        for child in b.winfo_children():
            child.bind("<Button-1>", lambda e: clk())

    def submit_custom(self):
        d = self.cd.get().strip()
        a = self.ca.get().strip()
        if not d:
            messagebox.showwarning("提示", "请输入描述")
            return
        try:
            amt = float(a)
        except:
            messagebox.showwarning("提示", "请输入有效金额")
            return
        if self.ct.get() == "expense":
            amt = -abs(amt)
            cat = "支出"
        else:
            amt = abs(amt)
            cat = "收入"
        self.add_tx(d, amt, cat)
        self.cd.delete(0, "end")
        self.ca.delete(0, "end")
        self.flash(f"已记账: {d} {'+' if amt > 0 else ''}{amt:.2f}")

    # ── 记录页 ──
    def show_history(self):
        self.clear_main()
        # 标题 + 搜索
        top = ctk.CTkFrame(self.main, fg_color="transparent")
        top.pack(fill="x", padx=30, pady=(24, 8))
        ctk.CTkLabel(top, text="交易记录", font=("SF Pro Display", 26, "bold"),
                      text_color=C.TEXT).pack(side="left")
        sf = ctk.CTkFrame(top, fg_color="transparent")
        sf.pack(side="right")
        self.sv = ctk.StringVar()
        self.sv.trace("w", lambda *e: self.refresh_hist())
        ctk.CTkEntry(sf, textvariable=self.sv, font=("SF Pro Text", 13),
                      width=200, height=36, corner_radius=8,
                      placeholder_text="🔍 搜索...").pack(side="left", padx=(0, 4))

        # 工具栏
        toolbar = ctk.CTkFrame(self.main, fg_color="transparent")
        toolbar.pack(fill="x", padx=30, pady=(0, 8))
        ctk.CTkButton(toolbar, text="＋ 添加过往记录", font=("SF Pro Text", 11, "bold"),
                       fg_color=C.PRIMARY, hover_color=C.PRIMARY_HOVER,
                       height=32, corner_radius=8, command=self.add_past_dialog).pack(side="left")
        ctk.CTkButton(toolbar, text="编辑", font=("SF Pro Text", 11),
                       fg_color=C.WARNING, hover_color="#B45309",
                       height=32, corner_radius=8, width=60,
                       command=self.edit_sel).pack(side="left", padx=6)
        ctk.CTkButton(toolbar, text="删除", font=("SF Pro Text", 11),
                       fg_color=C.DANGER, hover_color="#BE123C",
                       height=32, corner_radius=8, width=60,
                       command=self.del_sel).pack(side="left")
        ctk.CTkLabel(toolbar, text="双击编辑  |  右键菜单",
                      font=("SF Pro Text", 11), text_color=C.TEXT_MUTED).pack(side="right")

        # 表格
        cc = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        cc.pack(fill="both", expand=True, padx=30, pady=(0, 16))

        import tkinter as tk
        from tkinter import ttk
        cols = ("idx", "date", "desc", "cat", "amt", "bal")
        self.tree = ttk.Treeview(cc, columns=cols, show="headings", selectmode="browse")
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Custom.Treeview", background=C.CARD, foreground=C.TEXT,
                         rowheight=42, fieldbackground=C.CARD, font=("SF Pro Text", 13),
                         borderwidth=0)
        style.configure("Custom.Treeview.Heading", font=("SF Pro Text", 11, "bold"),
                         foreground=C.TEXT_SEC, background=C.BORDER, borderwidth=0)
        style.map("Custom.Treeview", background=[("selected", C.PRIMARY)],
                   foreground=[("selected", "#FFFFFF")])
        self.tree.configure(style="Custom.Treeview")
        for c, t, w, a in [("idx", "#", 40, "center"), ("date", "日期", 110, "center"),
                            ("desc", "描述", 220, "w"), ("cat", "类别", 70, "center"),
                            ("amt", "金额", 110, "e"), ("bal", "余额", 110, "e")]:
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor=a)
        sb = ttk.Scrollbar(cc, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        sb.pack(side="right", fill="y", pady=6, padx=(0, 6))

        self.ctx = tk.Menu(self, tearoff=0, font=("SF Pro Text", 12))
        self.ctx.add_command(label="编辑此条", command=self.edit_sel)
        self.ctx.add_command(label="删除此条", command=self.del_sel)
        self.tree.bind("<Button-3>", lambda e: (
            self.tree.selection_set(self.tree.identify_row(e.y)),
            self.ctx.post(e.x_root, e.y_root)) if self.tree.identify_row(e.y) else None)
        self.tree.bind("<Double-1>", lambda e: self.edit_sel())
        self.refresh_hist()

    def refresh_hist(self):
        if not hasattr(self, 'tree'):
            return
        for i in self.tree.get_children():
            self.tree.delete(i)
        q = self.sv.get().strip().lower() if hasattr(self, 'sv') else ""
        fl = self.transactions
        if q:
            fl = [t for t in self.transactions if q in t["desc"].lower() or q in t["date"]]
        for i, t in enumerate(fl):
            s = "+" if t["amount"] > 0 else ""
            tag = "inc" if t["amount"] > 0 else "exp"
            b = t.get("balance", "")
            b_str = f"{b:,.2f}" if isinstance(b, (int, float)) else ""
            self.tree.insert("", "end", iid=t["id"],
                             values=(t["id"], t["date"], t["desc"], t["category"],
                                     f"{s}{t['amount']:,.2f}", b_str), tags=(tag,))
        self.tree.tag_configure("inc", foreground=C.SUCCESS)
        self.tree.tag_configure("exp", foreground=C.DANGER)
        ch = self.tree.get_children()
        if ch:
            self.tree.see(ch[-1])

    def _get_sel_tx(self):
        sel = self.tree.selection()
        if not sel:
            return None
        tid = int(sel[0])
        return next((t for t in self.transactions if t["id"] == tid), None)

    def del_sel(self):
        tx = self._get_sel_tx()
        if not tx:
            return
        if messagebox.askyesno("确认删除", f"确定删除？\n{tx['date']}  {tx['desc']}  {tx['amount']:+.2f}"):
            self.del_tx(tx["id"])
            self.refresh_hist()
            self.flash("已删除")

    def edit_sel(self):
        tx = self._get_sel_tx()
        if not tx:
            return
        self._open_edit_dialog(tx)

    def _open_edit_dialog(self, tx):
        dlg = ctk.CTkToplevel(self)
        dlg.title("编辑记录")
        dlg.geometry("500x440")
        dlg.configure(fg_color=C.CARD)
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.transient(self)
        x = self.winfo_x() + (self.winfo_width() - 500) // 2
        y = self.winfo_y() + (self.winfo_height() - 440) // 2
        dlg.geometry(f"+{x}+{y}")

        ctk.CTkLabel(dlg, text="编辑记录", font=("SF Pro Display", 20, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=30, pady=(24, 12))
        ctk.CTkFrame(dlg, height=1, fg_color=C.BORDER).pack(fill="x", padx=30, pady=(0, 14))

        fm = ctk.CTkFrame(dlg, fg_color="transparent")
        fm.pack(fill="x", padx=30)
        # 日期
        ctk.CTkLabel(fm, text="日期", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=0, column=0, sticky="w", padx=5, pady=8)
        get_date = self._create_date_picker(fm, row=0, initial_date=tx["date"])
        # 描述
        ctk.CTkLabel(fm, text="描述", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=1, column=0, sticky="w", padx=5, pady=8)
        e_desc = ctk.CTkEntry(fm, font=("SF Pro Text", 14), height=38,
                               corner_radius=8, border_width=1)
        e_desc.grid(row=1, column=1, sticky="ew", padx=5, pady=8)
        e_desc.insert(0, tx["desc"])
        # 类型
        ctk.CTkLabel(fm, text="类型", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=2, column=0, sticky="w", padx=5, pady=8)
        type_var = ctk.StringVar(value="income" if tx["amount"] > 0 else "expense")
        tf = ctk.CTkFrame(fm, fg_color="transparent")
        tf.grid(row=2, column=1, sticky="w", padx=5, pady=8)
        ctk.CTkRadioButton(tf, text="支出 (-)", variable=type_var, value="expense",
                            font=("SF Pro Text", 12), text_color=C.DANGER,
                            fg_color=C.DANGER, hover_color=C.DANGER).pack(side="left")
        ctk.CTkRadioButton(tf, text="收入 (+)", variable=type_var, value="income",
                            font=("SF Pro Text", 12), text_color=C.SUCCESS,
                            fg_color=C.SUCCESS, hover_color=C.SUCCESS).pack(side="left", padx=12)
        # 金额
        ctk.CTkLabel(fm, text="金额", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=3, column=0, sticky="w", padx=5, pady=8)
        e_amt = ctk.CTkEntry(fm, font=("SF Pro Text", 14), height=38,
                              corner_radius=8, border_width=1)
        e_amt.grid(row=3, column=1, sticky="ew", padx=5, pady=8)
        e_amt.insert(0, str(abs(tx["amount"])))
        fm.columnconfigure(1, weight=1)

        def save():
            date_str = get_date().strip()
            desc = e_desc.get().strip()
            amt_str = e_amt.get().strip()
            if not date_str or not desc:
                messagebox.showwarning("提示", "日期和描述不能为空", parent=dlg)
                return
            try:
                amt = float(amt_str)
            except:
                messagebox.showwarning("提示", "请输入有效金额", parent=dlg)
                return
            if type_var.get() == "expense":
                amt = -abs(amt)
            else:
                amt = abs(amt)
            old_snap = f"{tx['date']} {tx['desc']} {tx['amount']:+.2f}"
            for t in self.transactions:
                if t["id"] == tx["id"]:
                    t["date"] = date_str
                    t["desc"] = desc
                    t["amount"] = round(amt, 2)
                    t["category"] = "收入" if amt > 0 else "支出"
                    break
            self._sort_and_recalc()
            self.save_data()
            self.log_mod("编辑", f"#{tx['id']}", before=old_snap,
                         after=f"{date_str} {desc} {amt:+.2f}")
            dlg.destroy()
            self.refresh_hist()
            self.flash("已修改")

        bf = ctk.CTkFrame(dlg, fg_color="transparent")
        bf.pack(fill="x", padx=30, pady=(24, 0))
        ctk.CTkButton(bf, text="保存", font=("SF Pro Text", 13, "bold"),
                       fg_color=C.PRIMARY, hover_color=C.PRIMARY_HOVER,
                       height=40, corner_radius=8, command=save).pack(side="left")
        ctk.CTkButton(bf, text="取消", font=("SF Pro Text", 13),
                       fg_color=C.BORDER, hover_color=C.TEXT_MUTED,
                       text_color=C.TEXT, height=40, corner_radius=8,
                       command=dlg.destroy).pack(side="left", padx=12)

    def add_past_dialog(self):
        dlg = ctk.CTkToplevel(self)
        dlg.title("添加过往记录")
        dlg.geometry("500x500")
        dlg.configure(fg_color=C.CARD)
        dlg.resizable(False, False)
        dlg.grab_set()
        dlg.transient(self)
        x = self.winfo_x() + (self.winfo_width() - 500) // 2
        y = self.winfo_y() + (self.winfo_height() - 500) // 2
        dlg.geometry(f"+{x}+{y}")

        ctk.CTkLabel(dlg, text="添加过往记录", font=("SF Pro Display", 20, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=30, pady=(24, 12))
        ctk.CTkFrame(dlg, height=1, fg_color=C.BORDER).pack(fill="x", padx=30, pady=(0, 14))

        fm = ctk.CTkFrame(dlg, fg_color="transparent")
        fm.pack(fill="x", padx=30)
        ctk.CTkLabel(fm, text="日期", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=0, column=0, sticky="w", padx=5, pady=8)
        get_date = self._create_date_picker(fm, row=0)
        ctk.CTkLabel(fm, text="描述", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=1, column=0, sticky="w", padx=5, pady=8)
        e_desc = ctk.CTkEntry(fm, font=("SF Pro Text", 14), height=38,
                               corner_radius=8, border_width=1)
        e_desc.grid(row=1, column=1, sticky="ew", padx=5, pady=8)
        ctk.CTkLabel(fm, text="类型", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=2, column=0, sticky="w", padx=5, pady=8)
        type_var = ctk.StringVar(value="expense")
        tf = ctk.CTkFrame(fm, fg_color="transparent")
        tf.grid(row=2, column=1, sticky="w", padx=5, pady=8)
        ctk.CTkRadioButton(tf, text="支出 (-)", variable=type_var, value="expense",
                            font=("SF Pro Text", 12), text_color=C.DANGER,
                            fg_color=C.DANGER, hover_color=C.DANGER).pack(side="left")
        ctk.CTkRadioButton(tf, text="收入 (+)", variable=type_var, value="income",
                            font=("SF Pro Text", 12), text_color=C.SUCCESS,
                            fg_color=C.SUCCESS, hover_color=C.SUCCESS).pack(side="left", padx=12)
        ctk.CTkLabel(fm, text="金额", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=3, column=0, sticky="w", padx=5, pady=8)
        e_amt = ctk.CTkEntry(fm, font=("SF Pro Text", 14), height=38,
                              corner_radius=8, border_width=1)
        e_amt.grid(row=3, column=1, sticky="ew", padx=5, pady=8)
        ctk.CTkLabel(fm, text="余额", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).grid(row=4, column=0, sticky="w", padx=5, pady=8)
        e_bal = ctk.CTkEntry(fm, font=("SF Pro Text", 14), height=38,
                              corner_radius=8, border_width=1)
        e_bal.grid(row=4, column=1, sticky="ew", padx=5, pady=8)
        ctk.CTkLabel(fm, text="可选", font=("SF Pro Text", 10),
                      text_color=C.TEXT_MUTED).grid(row=4, column=2, sticky="w", padx=4)
        fm.columnconfigure(1, weight=1)

        def save():
            date_str = get_date().strip()
            desc = e_desc.get().strip()
            amt_str = e_amt.get().strip()
            bal_str = e_bal.get().strip()
            if not date_str or not desc:
                messagebox.showwarning("提示", "日期和描述不能为空", parent=dlg)
                return
            try:
                amt = float(amt_str)
            except:
                messagebox.showwarning("提示", "请输入有效金额", parent=dlg)
                return
            if type_var.get() == "expense":
                amt = -abs(amt)
            else:
                amt = abs(amt)
            bal = None
            if bal_str:
                try:
                    bal = float(bal_str)
                except:
                    pass
            new_tx = {"id": max((t["id"] for t in self.transactions), default=0) + 1,
                      "date": date_str, "time": "00:00", "desc": desc,
                      "amount": round(amt, 2), "category": "收入" if amt > 0 else "支出"}
            self.transactions.append(new_tx)
            if bal is not None:
                new_tx["balance"] = round(bal, 2)
            self._sort_and_recalc()
            self.save_data()
            self.log_mod("新增过往", f"{date_str} {desc} {amt:+.2f}")
            dlg.destroy()
            self.refresh_hist()
            self.flash("已添加")

        bf = ctk.CTkFrame(dlg, fg_color="transparent")
        bf.pack(fill="x", padx=30, pady=(24, 0))
        ctk.CTkButton(bf, text="保存", font=("SF Pro Text", 13, "bold"),
                       fg_color=C.SUCCESS, hover_color="#047857",
                       height=40, corner_radius=8, command=save).pack(side="left")
        ctk.CTkButton(bf, text="取消", font=("SF Pro Text", 13),
                       fg_color=C.BORDER, hover_color=C.TEXT_MUTED,
                       text_color=C.TEXT, height=40, corner_radius=8,
                       command=dlg.destroy).pack(side="left", padx=12)

    def _create_date_picker(self, parent, row, initial_date=None):
        import calendar as cal
        now = datetime.now()
        if initial_date:
            try:
                parts = initial_date.split("-")
                iy, im, id_ = int(parts[0]), int(parts[1]), int(parts[2])
            except:
                iy, im, id_ = now.year, now.month, now.day
        else:
            iy, im, id_ = now.year, now.month, now.day

        frame = ctk.CTkFrame(parent, fg_color="transparent")
        frame.grid(row=row, column=1, sticky="w", padx=5, pady=8)
        year_var = ctk.StringVar(value=str(iy))
        month_var = ctk.StringVar(value=str(im).zfill(2))
        day_var = ctk.StringVar(value=str(id_).zfill(2))

        cb_year = ctk.CTkComboBox(frame, variable=year_var, width=80, height=32,
                                   values=[str(y) for y in range(2020, 2031)],
                                   font=("SF Pro Text", 13), corner_radius=6)
        cb_year.pack(side="left")
        ctk.CTkLabel(frame, text="年", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).pack(side="left", padx=(2, 10))
        cb_month = ctk.CTkComboBox(frame, variable=month_var, width=60, height=32,
                                    values=[str(m).zfill(2) for m in range(1, 13)],
                                    font=("SF Pro Text", 13), corner_radius=6)
        cb_month.pack(side="left")
        ctk.CTkLabel(frame, text="月", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).pack(side="left", padx=(2, 10))

        def update_days(*_):
            try:
                y, m = int(year_var.get()), int(month_var.get())
                days = cal.monthrange(y, m)[1]
                cb_day.configure(values=[str(d).zfill(2) for d in range(1, days + 1)])
                if int(day_var.get()) > days:
                    day_var.set(str(days).zfill(2))
            except:
                pass

        cb_day = ctk.CTkComboBox(frame, variable=day_var, width=60, height=32,
                                  values=[str(d).zfill(2) for d in range(1, 32)],
                                  font=("SF Pro Text", 13), corner_radius=6)
        cb_day.pack(side="left")
        ctk.CTkLabel(frame, text="日", font=("SF Pro Text", 12),
                      text_color=C.TEXT_SEC).pack(side="left", padx=(2, 0))
        year_var.trace_add("write", update_days)
        month_var.trace_add("write", update_days)

        def get_date():
            return f"{year_var.get()}-{month_var.get().zfill(2)}-{day_var.get().zfill(2)}"
        return get_date

    # ── 统计页 ──
    def show_stats(self):
        self.clear_main()
        top = ctk.CTkFrame(self.main, fg_color="transparent")
        top.pack(fill="x", padx=30, pady=(24, 8))
        ctk.CTkLabel(top, text="统计分析", font=("SF Pro Display", 26, "bold"),
                      text_color=C.TEXT).pack(side="left")

        ov = ctk.CTkFrame(self.main, fg_color="transparent")
        ov.pack(fill="x", padx=30, pady=(0, 12))
        ti = sum(t["amount"] for t in self.transactions if t["amount"] > 0)
        te = sum(t["amount"] for t in self.transactions if t["amount"] < 0)
        for lb, vl, cl, bg_cl, ic in [
            ("总收入", ti, C.SUCCESS, C.SUCCESS_LIGHT, "📈"),
            ("总支出", abs(te), C.DANGER, C.DANGER_LIGHT, "📉"),
            ("交易笔数", len(self.transactions), C.PRIMARY, C.PRIMARY_LIGHT, "📋"),
            ("当前余额", self.balance(), "#0891B2", "#ECFEFF", "💰")]:
            c = ctk.CTkFrame(ov, fg_color=C.CARD, corner_radius=12)
            c.pack(side="left", fill="x", expand=True, padx=6)
            inn = ctk.CTkFrame(c, fg_color="transparent")
            inn.pack(fill="x", padx=18, pady=16)
            ctk.CTkLabel(inn, text=f"{ic}  {lb}", font=("SF Pro Text", 12),
                          text_color=C.TEXT_SEC).pack(anchor="w")
            txt = f"{int(vl)} 笔" if lb == "交易笔数" else f"¥ {vl:,.2f}"
            ctk.CTkLabel(inn, text=txt, font=("SF Pro Display", 22, "bold"),
                          text_color=cl).pack(anchor="w", pady=(4, 0))

        # 支出排行
        cr = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        cr.pack(fill="both", expand=True, padx=30, pady=(0, 8))
        ctk.CTkLabel(cr, text="支出排行", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 8))
        stats = self.cat_stats()
        if not stats:
            ctk.CTkLabel(cr, text="暂无数据", font=("SF Pro Text", 14),
                          text_color=C.TEXT_MUTED).pack(expand=True)
        else:
            mx = stats[0][1]
            for i, (cat, amt) in enumerate(stats[:12]):
                r = ctk.CTkFrame(cr, fg_color="transparent")
                r.pack(fill="x", padx=24, pady=3)
                rank_colors = [C.WARNING, C.TEXT_MUTED, "#F97316", C.TEXT_SEC]
                ctk.CTkLabel(r, text=f"#{i+1}", font=("SF Pro Text", 12, "bold"),
                              text_color=rank_colors[min(i, 3)], width=30).pack(side="left")
                ctk.CTkLabel(r, text=cat, font=("SF Pro Text", 13),
                              text_color=C.TEXT, width=120, anchor="w").pack(side="left", padx=5)
                # 进度条
                bar_bg = ctk.CTkFrame(r, fg_color=C.BORDER, height=6, corner_radius=3)
                bar_bg.pack(side="left", fill="x", expand=True, padx=5)
                ctk.CTkFrame(bar_bg, fg_color=C.PRIMARY, height=6, corner_radius=3,
                              width=max(4, int(bar_bg.winfo_reqwidth() * amt / mx))
                              ).place(relwidth=amt/mx, relheight=1)
                ctk.CTkLabel(r, text=f"¥{amt:,.2f}", font=("SF Pro Text", 13, "bold"),
                              text_color=C.DANGER, width=100, anchor="e").pack(side="right")

        # 月度汇总
        cm = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        cm.pack(fill="x", padx=30, pady=(0, 16))
        ctk.CTkLabel(cm, text="月度汇总（近6个月）", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 8))
        mf = ctk.CTkFrame(cm, fg_color="transparent")
        mf.pack(fill="x", padx=24, pady=(0, 18))
        now = datetime.now()
        for i in range(5, -1, -1):
            m = now.month - i
            y = now.year
            if m <= 0:
                m += 12
                y -= 1
            ms = self.monthly(y, m)
            f = ctk.CTkFrame(mf, fg_color=C.CARD, corner_radius=10,
                              border_width=1, border_color=C.BORDER)
            f.pack(side="left", fill="x", expand=True, padx=4)
            ctk.CTkLabel(f, text=f"{m}月", font=("SF Pro Text", 12, "bold"),
                          text_color=C.TEXT).pack(pady=(12, 4))
            ctk.CTkLabel(f, text=f"+{ms['income']:,.0f}", font=("SF Pro Text", 11),
                          text_color=C.SUCCESS).pack()
            ctk.CTkLabel(f, text=f"{ms['expense']:,.0f}", font=("SF Pro Text", 11),
                          text_color=C.DANGER).pack()
            nc = C.SUCCESS if ms["net"] >= 0 else C.DANGER
            ctk.CTkLabel(f, text=f"净{ms['net']:+,.0f}", font=("SF Pro Text", 11, "bold"),
                          text_color=nc).pack(pady=(4, 12))

    # ── 变更日志页 ──
    def show_mod_log(self):
        self.clear_main()
        top = ctk.CTkFrame(self.main, fg_color="transparent")
        top.pack(fill="x", padx=30, pady=(24, 8))
        ctk.CTkLabel(top, text="变更日志", font=("SF Pro Display", 26, "bold"),
                      text_color=C.TEXT).pack(side="left")
        ctk.CTkButton(top, text="清空日志", font=("SF Pro Text", 11),
                       fg_color=C.DANGER, hover_color="#BE123C",
                       height=32, corner_radius=8, command=self.clear_mod_log).pack(side="right")

        cc = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        cc.pack(fill="both", expand=True, padx=30, pady=(0, 16))

        import tkinter as tk
        from tkinter import ttk
        cols = ("time", "action", "detail", "before", "after")
        tree = ttk.Treeview(cc, columns=cols, show="headings", selectmode="browse")
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("Log.Treeview", background=C.CARD, foreground=C.TEXT,
                         rowheight=42, fieldbackground=C.CARD, font=("SF Pro Text", 13),
                         borderwidth=0)
        style.configure("Log.Treeview.Heading", font=("SF Pro Text", 11, "bold"),
                         foreground=C.TEXT_SEC, background=C.BORDER, borderwidth=0)
        style.map("Log.Treeview", background=[("selected", C.PRIMARY)],
                   foreground=[("selected", "#FFFFFF")])
        tree.configure(style="Log.Treeview")
        for c, t, w, a in [("time", "时间", 160, "center"), ("action", "操作", 70, "center"),
                            ("detail", "详情", 220, "w"), ("before", "修改前", 220, "w"),
                            ("after", "修改后", 220, "w")]:
            tree.heading(c, text=t)
            tree.column(c, width=w, anchor=a)
        sb = ttk.Scrollbar(cc, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        sb.pack(side="right", fill="y", pady=6, padx=(0, 6))

        logs = []
        if MOD_LOG_FILE.exists():
            with open(MOD_LOG_FILE, "r", encoding="utf-8") as f:
                logs = json.load(f)
        if not logs:
            ctk.CTkLabel(cc, text="暂无变更记录", font=("SF Pro Text", 14),
                          text_color=C.TEXT_MUTED).pack(expand=True)
            return
        action_colors = {"新增": C.SUCCESS, "新增过往": C.SUCCESS, "编辑": C.WARNING, "删除": C.DANGER}
        for e in reversed(logs):
            tag = e.get("action", "")
            tree.insert("", "end", values=(e.get("time", ""), e.get("action", ""),
                        e.get("detail", ""), e.get("before", ""), e.get("after", "")), tags=(tag,))
        for act, cl in action_colors.items():
            tree.tag_configure(act, foreground=cl)

    def clear_mod_log(self):
        if messagebox.askyesno("确认", "清空所有变更日志？"):
            if MOD_LOG_FILE.exists():
                MOD_LOG_FILE.unlink()
            self.show_mod_log()
            self.flash("已清空")

    # ── 导入页 ──
    def show_import(self):
        self.clear_main()
        top = ctk.CTkFrame(self.main, fg_color="transparent")
        top.pack(fill="x", padx=30, pady=(24, 8))
        ctk.CTkLabel(top, text="数据管理", font=("SF Pro Display", 26, "bold"),
                      text_color=C.TEXT).pack(side="left")

        # 导入
        c1 = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        c1.pack(fill="x", padx=30, pady=(0, 12))
        ctk.CTkLabel(c1, text="📥  导入旧数据", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 4))
        ctk.CTkLabel(c1, text="从「宿舍公账.xlsx」导入历史记录（追加，不覆盖）",
                      font=("SF Pro Text", 12), text_color=C.TEXT_SEC).pack(anchor="w", padx=24)
        bf = ctk.CTkFrame(c1, fg_color="transparent")
        bf.pack(fill="x", padx=24, pady=12)
        ctk.CTkButton(bf, text="选择 Excel 文件", font=("SF Pro Text", 13, "bold"),
                       fg_color=C.PRIMARY, hover_color=C.PRIMARY_HOVER,
                       height=40, corner_radius=8, command=self.do_import_file).pack(side="left")
        ctk.CTkButton(bf, text="导入默认文件", font=("SF Pro Text", 13),
                       fg_color=C.BORDER, hover_color=C.TEXT_MUTED,
                       text_color=C.TEXT, height=40, corner_radius=8,
                       command=self.do_import_default).pack(side="left", padx=12)

        # 导出
        c2 = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        c2.pack(fill="x", padx=30, pady=(0, 12))
        ctk.CTkLabel(c2, text="📤  导出数据", font=("SF Pro Display", 15, "bold"),
                      text_color=C.TEXT).pack(anchor="w", padx=24, pady=(18, 4))
        ctk.CTkLabel(c2, text="导出为 CSV，可用 Excel 打开",
                      font=("SF Pro Text", 12), text_color=C.TEXT_SEC).pack(anchor="w", padx=24)
        ctk.CTkButton(c2, text="导出 CSV", font=("SF Pro Text", 13, "bold"),
                       fg_color=C.SUCCESS, hover_color="#047857",
                       height=40, corner_radius=8, command=self.do_export).pack(anchor="w", padx=24, pady=12)

        # 危险
        c3 = ctk.CTkFrame(self.main, fg_color=C.CARD, corner_radius=14)
        c3.pack(fill="x", padx=30, pady=(0, 16))
        ctk.CTkLabel(c3, text="⚠️  危险操作", font=("SF Pro Display", 15, "bold"),
                      text_color=C.DANGER).pack(anchor="w", padx=24, pady=(18, 4))
        ctk.CTkButton(c3, text="清空所有数据", font=("SF Pro Text", 13),
                       fg_color=C.DANGER, hover_color="#BE123C",
                       height=36, corner_radius=8, command=self.do_clear).pack(anchor="w", padx=24, pady=12)

    def do_import_file(self):
        fp = filedialog.askopenfilename(title="选择Excel",
                                         filetypes=[("Excel", "*.xlsx *.xls"), ("All", "*.*")])
        if fp:
            r = self.import_excel(fp)
            if isinstance(r, int):
                messagebox.showinfo("成功", f"导入 {r} 条")
                self.show_import()
            else:
                messagebox.showerror("失败", str(r))

    def do_import_default(self):
        dp = Path.home() / "Documents" / "宿舍记账" / "宿舍公账.xlsx"
        if dp.exists():
            r = self.import_excel(str(dp))
            if isinstance(r, int):
                messagebox.showinfo("成功", f"导入 {r} 条")
                self.show_import()
            else:
                messagebox.showerror("失败", str(r))
        else:
            messagebox.showerror("未找到", f"未找到:\n{dp}")

    def do_export(self):
        fp = filedialog.asksaveasfilename(title="导出CSV", defaultextension=".csv",
                                           filetypes=[("CSV", "*.csv")],
                                           initialfile=f"宿舍记账_{datetime.now().strftime('%Y%m%d')}.csv")
        if fp:
            bal = 0
            with open(fp, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow(["日期", "时间", "描述", "类别", "金额", "余额"])
                for t in self.transactions:
                    bal += t["amount"]
                    w.writerow([t["date"], t["time"], t["desc"], t["category"],
                                f"{t['amount']:.2f}", f"{bal:.2f}"])
            messagebox.showinfo("成功", f"已导出:\n{fp}")

    def do_clear(self):
        if messagebox.askyesno("确认", "清空所有数据？"):
            if messagebox.askyesno("再次确认", "真的要删除所有数据吗？"):
                self.transactions = []
                self.save_data()
                self.show_import()
                self.flash("已清空")

    def on_close(self):
        self.save_data()
        self.destroy()


if __name__ == "__main__":
    App().mainloop()
