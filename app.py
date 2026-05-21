"""
508 宿舍公款记账本
"""

import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import json, os, csv
from datetime import datetime
from pathlib import Path

DATA_DIR = Path(__file__).parent / "data"
DATA_DIR.mkdir(exist_ok=True)
DATA_FILE = DATA_DIR / "transactions.json"
MOD_LOG_FILE = DATA_DIR / "mod_log.json"

class C:
    BG = "#F0F2F5"; CARD = "#FFFFFF"; PRIMARY = "#4A6CF7"; PRIMARY_HOVER = "#3B5DE7"
    SUCCESS = "#22C55E"; SUCCESS_HOVER = "#16A34A"; DANGER = "#EF4444"; DANGER_HOVER = "#DC2626"
    TEXT = "#1E293B"; TEXT_SEC = "#64748B"; TEXT_LIGHT = "#94A3B8"; BORDER = "#E2E8F0"
    INPUT_BG = "#F8FAFC"; SIDEBAR = "#1E293B"; SIDEBAR_TEXT = "#CBD5E1"; SIDEBAR_ACTIVE = "#4A6CF7"
    WARNING = "#F59E0B"; ACCENT2 = "#06B6D4"; ACCENT3 = "#F97316"

QUICK_EXPENSES = [
    {"label": "订水",   "amount": 15.7,  "icon": "\U0001F4A7", "color": "#3B82F6"},
    {"label": "空调",   "amount": 100,   "icon": "❄️", "color": "#06B6D4"},
    {"label": "电费",   "amount": 100,   "icon": "⚡",     "color": "#F59E0B"},
    {"label": "水费",   "amount": 80,    "icon": "\U0001F6BF", "color": "#8B5CF6"},
    {"label": "充电费", "amount": 200,   "icon": "\U0001F50B", "color": "#10B981"},
    {"label": "洁厕灵", "amount": 6,     "icon": "\U0001F9F9", "color": "#EC4899"},
    {"label": "洗衣液", "amount": 50.32, "icon": "\U0001F9F4", "color": "#14B8A6"},
    {"label": "日用品", "amount": 10,    "icon": "\U0001F6D2", "color": "#F97316"},
]
QUICK_INCOMES = [
    {"label": "收钱 800", "amount": 800, "icon": "\U0001F4B0", "color": "#22C55E"},
    {"label": "收钱 400", "amount": 400, "icon": "\U0001F4B0", "color": "#16A34A"},
    {"label": "平账归零", "amount": 0,   "icon": "\U0001F4CA", "color": "#64748B"},
]

class App:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("508 宿舍公款记账本")
        self.root.geometry("1100x720")
        self.root.minsize(900, 600)
        self.root.configure(bg=C.BG)
        self.transactions = []
        self.load_data()
        self.setup_styles()
        self.build_sidebar()
        self.main = tk.Frame(self.root, bg=C.BG)
        self.main.pack(side="right", fill="both", expand=True)
        self.show_home()
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def setup_styles(self):
        s = ttk.Style(); s.theme_use("clam")
        s.configure("Treeview", background=C.CARD, foreground=C.TEXT, rowheight=36, fieldbackground=C.CARD, font=("SF Pro Text", 13))
        s.configure("Treeview.Heading", font=("SF Pro Text", 12, "bold"), foreground=C.TEXT_SEC, background=C.BG)
        s.map("Treeview", background=[("selected", C.PRIMARY)], foreground=[("selected", "#FFF")])

    def load_data(self):
        if DATA_FILE.exists():
            with open(DATA_FILE, "r", encoding="utf-8") as f: self.transactions = json.load(f)
        else: self.transactions = []

    def save_data(self):
        with open(DATA_FILE, "w", encoding="utf-8") as f: json.dump(self.transactions, f, ensure_ascii=False, indent=2)

    def log_mod(self, action, detail, before=None, after=None):
        entry = {"time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"), "action": action, "detail": detail}
        if before: entry["before"] = before
        if after: entry["after"] = after
        logs = []
        if MOD_LOG_FILE.exists():
            with open(MOD_LOG_FILE, "r", encoding="utf-8") as f: logs = json.load(f)
        logs.append(entry)
        with open(MOD_LOG_FILE, "w", encoding="utf-8") as f: json.dump(logs, f, ensure_ascii=False, indent=2)

    def add_tx(self, desc, amount, category="支出"):
        tx = {"id": max((t["id"] for t in self.transactions), default=0) + 1,
              "date": datetime.now().strftime("%Y-%m-%d"),
              "time": datetime.now().strftime("%H:%M"), "desc": desc, "amount": round(amount, 2), "category": category}
        self.transactions.append(tx)
        self._sort_and_recalc()
        self.save_data()
        self.log_mod("新增", f"{desc} {'+' if amount>0 else ''}{amount:.2f}")
        return tx

    def del_tx(self, tid):
        tx = next((t for t in self.transactions if t["id"] == tid), None)
        self.transactions = [t for t in self.transactions if t["id"] != tid]
        self._sort_and_recalc()
        self.save_data()
        if tx: self.log_mod("删除", f"{tx['date']} {tx['desc']} {tx['amount']:+.2f}")

    def balance(self):
        if self.transactions and "balance" in self.transactions[-1]:
            return self.transactions[-1]["balance"]
        return sum(t["amount"] for t in self.transactions)

    def monthly(self, y=None, m=None):
        now = datetime.now(); y = y or now.year; m = m or now.month
        ml = [t for t in self.transactions if t["date"].startswith(f"{y}-{m:02d}")]
        inc = sum(t["amount"] for t in ml if t["amount"] > 0)
        exp = sum(t["amount"] for t in ml if t["amount"] < 0)
        return {"income": inc, "expense": exp, "net": inc+exp, "count": len(ml)}

    def cat_stats(self):
        cats = {}
        for t in self.transactions:
            if t["amount"] < 0: cats[t["desc"]] = cats.get(t["desc"], 0) + abs(t["amount"])
        return sorted(cats.items(), key=lambda x: -x[1])

    def import_excel(self, fp):
        try:
            from openpyxl import load_workbook; import re
            wb = load_workbook(fp, data_only=True); ws = wb.active; n = 0
            for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
                v = row[0]
                if not v or not isinstance(v, str): continue
                m = re.search(r'(\d+)月(\d+)日\s*([+-])\s*([\d.]+)\s*(.*)', v.strip())
                if m:
                    mo, d, s, a, desc = m.groups(); amt = float(a); amt = -amt if s == "-" else amt
                    self.transactions.append({"id": len(self.transactions)+1, "date": f"2025-{int(mo):02d}-{int(d):02d}",
                        "time": "00:00", "desc": desc.strip() or ("收钱" if s=="+" else "其他"), "amount": round(amt,2), "category": "收入" if s=="+" else "支出"})
                    n += 1
            self.save_data(); return n
        except Exception as e: return f"导入失败: {e}"

    # ── Sidebar ──
    def build_sidebar(self):
        sb = tk.Frame(self.root, bg=C.SIDEBAR, width=200)
        sb.pack(side="left", fill="y"); sb.pack_propagate(False)
        self.sidebar = sb
        tk.Label(sb, text="\U0001F3E0", font=("", 28), bg=C.SIDEBAR).pack(pady=(25,5))
        tk.Label(sb, text="508 宿舍", font=("SF Pro Display",16,"bold"), bg=C.SIDEBAR, fg="white").pack()
        tk.Label(sb, text="公款记账本", font=("SF Pro Text",11), bg=C.SIDEBAR, fg=C.SIDEBAR_TEXT).pack(pady=(0,25))
        tk.Frame(sb, bg="#334155", height=1).pack(fill="x", padx=15, pady=5)
        self.mb = {}
        for k, t, c in [("home","\U0001F3E0  首页",self.show_home),("record","\U0001F4DD  记账",self.show_record),
                         ("history","\U0001F4CB  记录",self.show_history),("stats","\U0001F4CA  统计",self.show_stats),
                         ("modlog","\U0001F4DD  变更日志",self.show_mod_log),
                         ("import","\U0001F4E5  导入",self.show_import)]:
            b = tk.Label(sb, text=t, font=("SF Pro Text",14), bg=C.SIDEBAR, fg=C.SIDEBAR_TEXT, anchor="w", padx=20, pady=10, cursor="hand2")
            b.pack(fill="x", padx=8, pady=2)
            b.bind("<Enter>", lambda e,b=b: b.configure(bg="#334155") if b.cget("fg")!=C.SIDEBAR_ACTIVE else None)
            b.bind("<Leave>", lambda e,b=b: b.configure(bg=C.SIDEBAR) if b.cget("fg")!=C.SIDEBAR_ACTIVE else None)
            b.bind("<Button-1>", lambda e,k=k,c=c: self.switch_page(k,c))
            self.mb[k] = b
        tk.Label(sb, text="v1.0", font=("SF Pro Text",10), bg=C.SIDEBAR, fg="#475569").pack(side="bottom", pady=10)

    def switch_page(self, k, cmd):
        for kk, b in self.mb.items():
            b.configure(bg=C.SIDEBAR_ACTIVE if kk==k else C.SIDEBAR, fg="white" if kk==k else C.SIDEBAR_TEXT)
        cmd()

    def clear(self):
        for w in self.main.winfo_children(): w.destroy()

    def card(self, p, **kw):
        f = tk.Frame(p, bg=C.CARD, **kw); f.configure(highlightbackground=C.BORDER, highlightthickness=1); return f

    def flash(self, msg):
        b = tk.Label(self.main, text=f"  ✓  {msg}", font=("SF Pro Text",13), bg=C.SUCCESS, fg="white", anchor="w", padx=10, pady=8)
        b.pack(side="bottom", fill="x"); self.root.after(2500, b.destroy)

    # ── 首页 ──
    def show_home(self):
        self.clear(); self.mb["home"].configure(bg=C.SIDEBAR_ACTIVE, fg="white")
        h = tk.Frame(self.main, bg=C.BG); h.pack(fill="x", padx=25, pady=(20,10))
        tk.Label(h, text="首页总览", font=("SF Pro Display",24,"bold"), bg=C.BG, fg=C.TEXT).pack(side="left")
        tk.Label(h, text=datetime.now().strftime("%Y年%m月%d日"), font=("SF Pro Text",13), bg=C.BG, fg=C.TEXT_SEC).pack(side="right")

        bc = self.card(self.main); bc.pack(fill="x", padx=25, pady=(5,15))
        inn = tk.Frame(bc, bg=C.PRIMARY); inn.pack(fill="x", ipady=25, padx=1, pady=1)
        tk.Label(inn, text="当前余额", font=("SF Pro Text",14), bg=C.PRIMARY, fg="#BFBFFF").pack(anchor="w", padx=30)
        bal = self.balance()
        tk.Label(inn, text=f"\xa5 {bal:,.2f}", font=("SF Pro Display",40,"bold"), bg=C.PRIMARY, fg="white").pack(anchor="w", padx=30, pady=(5,0))

        sf = tk.Frame(inn, bg=C.PRIMARY); sf.pack(anchor="w", padx=30, pady=(15,0))
        ms = self.monthly()
        for lb, vl, cl in [("本月收入",ms["income"],"#A7F3D0"),("本月支出",abs(ms["expense"]),"#FECACA"),("本月净额",ms["net"],"#BFDBFE")]:
            f = tk.Frame(sf, bg=C.PRIMARY); f.pack(side="left", padx=(0,30))
            tk.Label(f, text=lb, font=("SF Pro Text",11), bg=C.PRIMARY, fg="#BFBFFF").pack(anchor="w")
            tk.Label(f, text=f"\xa5 {vl:,.2f}", font=("SF Pro Display",18,"bold"), bg=C.PRIMARY, fg=cl).pack(anchor="w")

        bt = tk.Frame(self.main, bg=C.BG); bt.pack(fill="both", expand=True, padx=25, pady=(0,20))

        lc = self.card(bt); lc.pack(side="left", fill="both", expand=True, padx=(0,10))
        tk.Label(lc, text="最近交易", font=("SF Pro Display",16,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,10))
        recent = self.transactions[-8:][::-1]
        if not recent:
            tk.Label(lc, text="暂无记录\n点击左侧「记账」开始", font=("SF Pro Text",14), bg=C.CARD, fg=C.TEXT_LIGHT).pack(expand=True)
        else:
            for t in recent: self.tx_row(lc, t)

        rc = self.card(bt, width=320); rc.pack(side="right", fill="y", padx=(10,0)); rc.pack_propagate(False)
        tk.Label(rc, text="快捷操作", font=("SF Pro Display",16,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,10))
        qf = tk.Frame(rc, bg=C.CARD); qf.pack(fill="x", padx=15)
        for it in QUICK_EXPENSES[:4]: self.qbtn_exp(qf, it)
        tk.Frame(rc, bg=C.BORDER, height=1).pack(fill="x", padx=20, pady=10)
        for it in QUICK_INCOMES[:2]: self.qbtn_inc(rc, it)

    def tx_row(self, p, t):
        r = tk.Frame(p, bg=C.CARD); r.pack(fill="x", padx=20, pady=3)
        tk.Label(r, text="\U0001F4C8" if t["amount"]>0 else "\U0001F4C9", font=("",16), bg=C.CARD, width=2).pack(side="left")
        inf = tk.Frame(r, bg=C.CARD); inf.pack(side="left", fill="x", expand=True, padx=8)
        tk.Label(inf, text=t["desc"], font=("SF Pro Text",13,"bold"), bg=C.CARD, fg=C.TEXT, anchor="w").pack(anchor="w")
        tk.Label(inf, text=f"{t['date']} {t['time']}", font=("SF Pro Text",11), bg=C.CARD, fg=C.TEXT_LIGHT, anchor="w").pack(anchor="w")
        s = "+" if t["amount"]>0 else ""; cl = C.SUCCESS if t["amount"]>0 else C.DANGER
        tk.Label(r, text=f"{s}{t['amount']:,.2f}", font=("SF Pro Display",14,"bold"), bg=C.CARD, fg=cl).pack(side="right")

    def qbtn_exp(self, p, it):
        b = tk.Frame(p, bg=C.CARD, cursor="hand2"); b.pack(fill="x", pady=3)
        il = tk.Label(b, text=it["icon"], font=("",20), bg="#F0F7FF", width=3); il.pack(side="left", padx=(0,10), pady=4)
        inf = tk.Frame(b, bg=C.CARD); inf.pack(side="left", fill="x", expand=True)
        tk.Label(inf, text=it["label"], font=("SF Pro Text",13,"bold"), bg=C.CARD, fg=C.TEXT, anchor="w").pack(anchor="w")
        tk.Label(inf, text=f"-\xa5{it['amount']:.2f}", font=("SF Pro Text",12), bg=C.CARD, fg=C.DANGER, anchor="w").pack(anchor="w")
        def clk(e=None): self.add_tx(it["label"], -it["amount"], "支出"); self.show_home(); self.flash(f"已记账: {it['label']} -\xa5{it['amount']:.2f}")
        for w in [b,il,inf]: w.bind("<Button-1>", clk)

    def qbtn_inc(self, p, it):
        b = tk.Frame(p, bg=C.CARD, cursor="hand2"); b.pack(fill="x", padx=15, pady=3)
        il = tk.Label(b, text=it["icon"], font=("",20), bg="#F0FFF4", width=3); il.pack(side="left", padx=(0,10), pady=4)
        inf = tk.Frame(b, bg=C.CARD); inf.pack(side="left", fill="x", expand=True)
        tk.Label(inf, text=it["label"], font=("SF Pro Text",13,"bold"), bg=C.CARD, fg=C.TEXT, anchor="w").pack(anchor="w")
        if it["amount"]>0: tk.Label(inf, text=f"+\xa5{it['amount']:.2f}", font=("SF Pro Text",12), bg=C.CARD, fg=C.SUCCESS, anchor="w").pack(anchor="w")
        else: tk.Label(inf, text="余额归零", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC, anchor="w").pack(anchor="w")
        def clk(e=None):
            if it["amount"]==0:
                bal=self.balance()
                if bal!=0: self.add_tx("平账", -bal, "平账"); self.show_home(); self.flash("已平账")
            else: self.add_tx(it["label"][:2], it["amount"], "收入"); self.show_home(); self.flash(f"已记账: {it['label'][:2]} +\xa5{it['amount']:.2f}")
        for w in [b,il,inf]: w.bind("<Button-1>", clk)

    # ── 记账页 ──
    def show_record(self):
        self.clear(); self.mb["record"].configure(bg=C.SIDEBAR_ACTIVE, fg="white")
        tk.Label(self.main, text="记账", font=("SF Pro Display",24,"bold"), bg=C.BG, fg=C.TEXT).pack(anchor="w", padx=25, pady=(20,15))

        c1 = self.card(self.main); c1.pack(fill="x", padx=25, pady=(0,10))
        tk.Label(c1, text="快捷支出", font=("SF Pro Display",15,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,5))
        g = tk.Frame(c1, bg=C.CARD); g.pack(fill="x", padx=15, pady=(0,15))
        for i, it in enumerate(QUICK_EXPENSES):
            r, c = divmod(i, 4); self.exp_card(g, it, r, c)

        c2 = self.card(self.main); c2.pack(fill="x", padx=25, pady=(0,10))
        tk.Label(c2, text="快捷收入", font=("SF Pro Display",15,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,5))
        g2 = tk.Frame(c2, bg=C.CARD); g2.pack(fill="x", padx=15, pady=(0,15))
        for i, it in enumerate(QUICK_INCOMES):
            b = tk.Frame(g2, bg=C.CARD, cursor="hand2", highlightbackground=C.BORDER, highlightthickness=1)
            b.grid(row=0, column=i, padx=6, pady=6, sticky="nsew"); g2.columnconfigure(i, weight=1)
            tk.Label(b, text=it["icon"], font=("",28), bg=C.CARD).pack(pady=(12,2))
            tk.Label(b, text=it["label"], font=("SF Pro Text",14,"bold"), bg=C.CARD, fg=C.TEXT).pack()
            if it["amount"]>0: tk.Label(b, text=f"+\xa5{it['amount']:.0f}", font=("SF Pro Text",13), bg=C.CARD, fg=C.SUCCESS).pack(pady=(2,12))
            else: tk.Label(b, text="余额归零", font=("SF Pro Text",13), bg=C.CARD, fg=C.TEXT_SEC).pack(pady=(2,12))
            def clk(e=None,it=it):
                if it["amount"]==0:
                    bal=self.balance()
                    if bal!=0: self.add_tx("平账",-bal,"平账")
                else: self.add_tx(it["label"][:2], it["amount"], "收入")
                self.show_record()
            for w in [b]+b.winfo_children(): w.bind("<Button-1>", clk)

        c3 = self.card(self.main); c3.pack(fill="x", padx=25, pady=(0,10))
        tk.Label(c3, text="自定义记账", font=("SF Pro Display",15,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,10))
        fm = tk.Frame(c3, bg=C.CARD); fm.pack(fill="x", padx=20, pady=(0,15))
        tk.Label(fm, text="描述", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=0, column=0, sticky="w", padx=5)
        self.cd = tk.Entry(fm, font=("SF Pro Text",14), bg=C.INPUT_BG, relief="solid", bd=1); self.cd.grid(row=0, column=1, sticky="ew", padx=5, pady=5, ipady=6)
        self.ct = tk.StringVar(value="expense")
        tf = tk.Frame(fm, bg=C.CARD); tf.grid(row=1, column=1, sticky="w", padx=5, pady=5)
        tk.Radiobutton(tf, text="支出 (-)", variable=self.ct, value="expense", font=("SF Pro Text",12), bg=C.CARD, fg=C.DANGER, selectcolor=C.CARD).pack(side="left")
        tk.Radiobutton(tf, text="收入 (+)", variable=self.ct, value="income", font=("SF Pro Text",12), bg=C.CARD, fg=C.SUCCESS, selectcolor=C.CARD).pack(side="left", padx=10)
        tk.Label(fm, text="类型", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=1, column=0, sticky="w", padx=5)
        tk.Label(fm, text="金额", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=2, column=0, sticky="w", padx=5)
        self.ca = tk.Entry(fm, font=("SF Pro Text",14), bg=C.INPUT_BG, relief="solid", bd=1); self.ca.grid(row=2, column=1, sticky="ew", padx=5, pady=5, ipady=6)
        fm.columnconfigure(1, weight=1)
        tk.Button(fm, text="确认记账", font=("SF Pro Text",14,"bold"), bg=C.PRIMARY, fg="white", relief="flat", cursor="hand2", padx=30, pady=8, command=self.submit_custom).grid(row=3, column=1, sticky="w", padx=5, pady=10)

    def exp_card(self, p, it, row, col):
        b = tk.Frame(p, bg=C.CARD, cursor="hand2", highlightbackground=C.BORDER, highlightthickness=1)
        b.grid(row=row, column=col, padx=6, pady=6, sticky="nsew"); p.columnconfigure(col, weight=1)
        tk.Label(b, text=it["icon"], font=("",28), bg=C.CARD).pack(pady=(12,2))
        tk.Label(b, text=it["label"], font=("SF Pro Text",14,"bold"), bg=C.CARD, fg=C.TEXT).pack()
        tk.Label(b, text=f"-\xa5{it['amount']:.2f}", font=("SF Pro Text",13), bg=C.CARD, fg=C.DANGER).pack(pady=(2,12))
        def clk(e=None,it=it): self.add_tx(it["label"],-it["amount"],"支出"); self.show_record()
        for w in [b]+b.winfo_children(): w.bind("<Button-1>", clk)

    def submit_custom(self):
        d = self.cd.get().strip(); a = self.ca.get().strip()
        if not d: messagebox.showwarning("提示","请输入描述"); return
        try: amt = float(a)
        except: messagebox.showwarning("提示","请输入有效金额"); return
        if self.ct.get()=="expense": amt=-abs(amt); cat="支出"
        else: amt=abs(amt); cat="收入"
        self.add_tx(d, amt, cat); self.cd.delete(0,"end"); self.ca.delete(0,"end")
        self.flash(f"已记账: {d} {'+' if amt>0 else ''}{amt:.2f}")

    # ── 记录页 ──
    def show_history(self):
        self.clear(); self.mb["history"].configure(bg=C.SIDEBAR_ACTIVE, fg="white")
        h = tk.Frame(self.main, bg=C.BG); h.pack(fill="x", padx=25, pady=(20,10))
        tk.Label(h, text="交易记录", font=("SF Pro Display",24,"bold"), bg=C.BG, fg=C.TEXT).pack(side="left")
        sf = tk.Frame(h, bg=C.BG); sf.pack(side="right")
        self.sv = tk.StringVar(); self.sv.trace("w", lambda *e: self.refresh_hist())
        tk.Entry(sf, textvariable=self.sv, font=("SF Pro Text",13), bg=C.INPUT_BG, relief="solid", bd=1, width=20).pack(side="left", ipady=4)
        tk.Label(sf, text="  \U0001F50D", font=("",14), bg=C.BG).pack(side="left")

        # 工具栏
        toolbar = tk.Frame(self.main, bg=C.BG); toolbar.pack(fill="x", padx=25, pady=(0,5))
        tk.Button(toolbar, text="＋ 添加过往记录", font=("SF Pro Text",12,"bold"), bg=C.PRIMARY, fg="white",
                  relief="flat", cursor="hand2", padx=15, pady=5, command=self.add_past_dialog).pack(side="left")
        tk.Button(toolbar, text="  编辑选中", font=("SF Pro Text",12), bg=C.WARNING, fg="white",
                  relief="flat", cursor="hand2", padx=15, pady=5, command=self.edit_sel).pack(side="left", padx=8)
        tk.Button(toolbar, text="  删除选中", font=("SF Pro Text",12), bg=C.DANGER, fg="white",
                  relief="flat", cursor="hand2", padx=15, pady=5, command=self.del_sel).pack(side="left")
        tk.Label(toolbar, text="双击行可快速编辑  |  右键可删除", font=("SF Pro Text",11),
                 bg=C.BG, fg=C.TEXT_LIGHT).pack(side="right")

        cc = self.card(self.main); cc.pack(fill="both", expand=True, padx=25, pady=(0,20))
        cols = ("idx","date","desc","cat","amt","bal")
        self.tree = ttk.Treeview(cc, columns=cols, show="headings", selectmode="browse")
        for c, t, w, a in [("idx","#",40,"center"),("date","日期",90,"center"),("desc","描述",180,"w"),("cat","类别",70,"center"),("amt","金额",90,"e"),("bal","余额",90,"e")]:
            self.tree.heading(c, text=t); self.tree.column(c, width=w, anchor=a)
        sb = ttk.Scrollbar(cc, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        sb.pack(side="right", fill="y", pady=5, padx=(0,5))
        self.ctx = tk.Menu(self.root, tearoff=0)
        self.ctx.add_command(label="编辑此条", command=self.edit_sel)
        self.ctx.add_command(label="删除此条", command=self.del_sel)
        self.tree.bind("<Button-3>", lambda e: (self.tree.selection_set(self.tree.identify_row(e.y)), self.ctx.post(e.x_root, e.y_root)) if self.tree.identify_row(e.y) else None)
        self.tree.bind("<Double-1>", lambda e: self.edit_sel())
        self.refresh_hist()

    def refresh_hist(self):
        if not hasattr(self, 'tree'): return
        for i in self.tree.get_children(): self.tree.delete(i)
        q = self.sv.get().strip().lower() if hasattr(self,'sv') else ""
        fl = self.transactions
        if q: fl = [t for t in self.transactions if q in t["desc"].lower() or q in t["date"]]
        for i, t in enumerate(fl):
            s = "+" if t["amount"]>0 else ""; tag = "inc" if t["amount"]>0 else "exp"
            b = t.get("balance", "")
            b_str = f"{b:,.2f}" if isinstance(b, (int, float)) else ""
            self.tree.insert("", "end", iid=t["id"], values=(t["id"], t["date"], t["desc"], t["category"], f"{s}{t['amount']:,.2f}", b_str), tags=(tag,))
        self.tree.tag_configure("inc", foreground=C.SUCCESS); self.tree.tag_configure("exp", foreground=C.DANGER)
        ch = self.tree.get_children()
        if ch: self.tree.see(ch[-1])

    def _get_sel_tx(self):
        sel = self.tree.selection()
        if not sel: return None
        tid = int(sel[0])
        for t in self.transactions:
            if t["id"] == tid: return t
        return None

    def del_sel(self):
        tx = self._get_sel_tx()
        if not tx: return
        if messagebox.askyesno("确认删除", f"确定删除？\n{tx['date']}  {tx['desc']}  {tx['amount']:+.2f}"):
            self.del_tx(tx["id"]); self.refresh_hist(); self.flash("已删除")

    def edit_sel(self):
        tx = self._get_sel_tx()
        if not tx: return
        self._open_edit_dialog(tx)

    def _open_edit_dialog(self, tx):
        dlg = tk.Toplevel(self.root); dlg.title("编辑记录"); dlg.geometry("420x380")
        dlg.configure(bg=C.CARD); dlg.resizable(False, False); dlg.grab_set()
        dlg.transient(self.root)
        x = self.root.winfo_x() + (self.root.winfo_width() - 420) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 380) // 2
        dlg.geometry(f"+{x}+{y}")

        tk.Label(dlg, text="编辑记录", font=("SF Pro Display",18,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=25, pady=(20,15))

        fm = tk.Frame(dlg, bg=C.CARD); fm.pack(fill="x", padx=25)

        tk.Label(fm, text="日期", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        get_date = self._create_date_picker(fm, row=0, initial_date=tx["date"])

        tk.Label(fm, text="描述", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=1, column=0, sticky="w", padx=5, pady=5)
        e_desc = tk.Entry(fm, font=("SF Pro Text",14), bg=C.INPUT_BG, relief="solid", bd=1)
        e_desc.grid(row=1, column=1, sticky="ew", padx=5, pady=5, ipady=5)
        e_desc.insert(0, tx["desc"])

        tk.Label(fm, text="类型", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=2, column=0, sticky="w", padx=5, pady=5)
        type_var = tk.StringVar(value="income" if tx["amount"] > 0 else "expense")
        tf = tk.Frame(fm, bg=C.CARD); tf.grid(row=2, column=1, sticky="w", padx=5, pady=5)
        tk.Radiobutton(tf, text="支出 (-)", variable=type_var, value="expense", font=("SF Pro Text",12), bg=C.CARD, fg=C.DANGER, selectcolor=C.CARD).pack(side="left")
        tk.Radiobutton(tf, text="收入 (+)", variable=type_var, value="income", font=("SF Pro Text",12), bg=C.CARD, fg=C.SUCCESS, selectcolor=C.CARD).pack(side="left", padx=10)

        tk.Label(fm, text="金额", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=3, column=0, sticky="w", padx=5, pady=5)
        e_amt = tk.Entry(fm, font=("SF Pro Text",14), bg=C.INPUT_BG, relief="solid", bd=1)
        e_amt.grid(row=3, column=1, sticky="ew", padx=5, pady=5, ipady=5)
        e_amt.insert(0, str(abs(tx["amount"])))

        fm.columnconfigure(1, weight=1)

        def save():
            date_str = get_date().strip()
            desc = e_desc.get().strip()
            amt_str = e_amt.get().strip()
            if not date_str or not desc:
                messagebox.showwarning("提示", "日期和描述不能为空", parent=dlg); return
            try:
                amt = float(amt_str)
            except:
                messagebox.showwarning("提示", "请输入有效金额", parent=dlg); return
            if type_var.get() == "expense": amt = -abs(amt)
            else: amt = abs(amt)
            # 修改数据
            old_snap = f"{tx['date']} {tx['desc']} {tx['amount']:+.2f}"
            for t in self.transactions:
                if t["id"] == tx["id"]:
                    t["date"] = date_str; t["desc"] = desc; t["amount"] = round(amt, 2)
                    t["category"] = "收入" if amt > 0 else "支出"
                    break
            self._sort_and_recalc()
            self.save_data()
            new_snap = f"{date_str} {desc} {amt:+.2f}"
            self.log_mod("编辑", f"#{tx['id']}", before=old_snap, after=new_snap)
            dlg.destroy(); self.refresh_hist(); self.flash("已修改")

        btn_frame = tk.Frame(dlg, bg=C.CARD); btn_frame.pack(fill="x", padx=25, pady=(20,0))
        tk.Button(btn_frame, text="保存", font=("SF Pro Text",13,"bold"), bg=C.PRIMARY, fg="white",
                  relief="flat", padx=25, pady=6, command=save).pack(side="left")
        tk.Button(btn_frame, text="取消", font=("SF Pro Text",13), bg=C.BG, fg=C.TEXT,
                  relief="flat", padx=25, pady=6, command=dlg.destroy).pack(side="left", padx=10)

    def add_past_dialog(self):
        dlg = tk.Toplevel(self.root); dlg.title("添加过往记录"); dlg.geometry("420x420")
        dlg.configure(bg=C.CARD); dlg.resizable(False, False); dlg.grab_set()
        dlg.transient(self.root)
        x = self.root.winfo_x() + (self.root.winfo_width() - 420) // 2
        y = self.root.winfo_y() + (self.root.winfo_height() - 420) // 2
        dlg.geometry(f"+{x}+{y}")

        tk.Label(dlg, text="添加过往记录", font=("SF Pro Display",18,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=25, pady=(20,15))

        fm = tk.Frame(dlg, bg=C.CARD); fm.pack(fill="x", padx=25)

        tk.Label(fm, text="日期", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=0, column=0, sticky="w", padx=5, pady=5)
        get_date = self._create_date_picker(fm, row=0)

        tk.Label(fm, text="描述", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=1, column=0, sticky="w", padx=5, pady=5)
        e_desc = tk.Entry(fm, font=("SF Pro Text",14), bg=C.INPUT_BG, relief="solid", bd=1)
        e_desc.grid(row=1, column=1, sticky="ew", padx=5, pady=5, ipady=5)

        tk.Label(fm, text="类型", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=2, column=0, sticky="w", padx=5, pady=5)
        type_var = tk.StringVar(value="expense")
        tf = tk.Frame(fm, bg=C.CARD); tf.grid(row=2, column=1, sticky="w", padx=5, pady=5)
        tk.Radiobutton(tf, text="支出 (-)", variable=type_var, value="expense", font=("SF Pro Text",12), bg=C.CARD, fg=C.DANGER, selectcolor=C.CARD).pack(side="left")
        tk.Radiobutton(tf, text="收入 (+)", variable=type_var, value="income", font=("SF Pro Text",12), bg=C.CARD, fg=C.SUCCESS, selectcolor=C.CARD).pack(side="left", padx=10)

        tk.Label(fm, text="金额", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=3, column=0, sticky="w", padx=5, pady=5)
        e_amt = tk.Entry(fm, font=("SF Pro Text",14), bg=C.INPUT_BG, relief="solid", bd=1)
        e_amt.grid(row=3, column=1, sticky="ew", padx=5, pady=5, ipady=5)

        tk.Label(fm, text="余额", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).grid(row=4, column=0, sticky="w", padx=5, pady=5)
        e_bal = tk.Entry(fm, font=("SF Pro Text",14), bg=C.INPUT_BG, relief="solid", bd=1)
        e_bal.grid(row=4, column=1, sticky="ew", padx=5, pady=5, ipady=5)
        tk.Label(fm, text="可选，留空自动算", font=("SF Pro Text",10), bg=C.CARD, fg=C.TEXT_LIGHT).grid(row=4, column=2, sticky="w", padx=2)

        fm.columnconfigure(1, weight=1)

        def save():
            date_str = get_date().strip()
            desc = e_desc.get().strip()
            amt_str = e_amt.get().strip()
            bal_str = e_bal.get().strip()
            if not date_str or not desc:
                messagebox.showwarning("提示", "日期和描述不能为空", parent=dlg); return
            try: amt = float(amt_str)
            except: messagebox.showwarning("提示", "请输入有效金额", parent=dlg); return
            if type_var.get() == "expense": amt = -abs(amt)
            else: amt = abs(amt)
            bal = None
            if bal_str:
                try: bal = float(bal_str)
                except: pass
            # 找到插入位置（按日期排序）
            new_tx = {
                "id": max((t["id"] for t in self.transactions), default=0) + 1,
                "date": date_str, "time": "00:00", "desc": desc,
                "amount": round(amt, 2), "category": "收入" if amt > 0 else "支出"
            }
            self.transactions.append(new_tx)
            if bal is not None:
                new_tx["balance"] = round(bal, 2)
            self._sort_and_recalc()
            self.save_data()
            self.log_mod("新增过往", f"{date_str} {desc} {amt:+.2f}")
            dlg.destroy(); self.refresh_hist(); self.flash("已添加")

        btn_frame = tk.Frame(dlg, bg=C.CARD); btn_frame.pack(fill="x", padx=25, pady=(20,0))
        tk.Button(btn_frame, text="保存", font=("SF Pro Text",13,"bold"), bg=C.SUCCESS, fg="white",
                  relief="flat", padx=25, pady=6, command=save).pack(side="left")
        tk.Button(btn_frame, text="取消", font=("SF Pro Text",13), bg=C.BG, fg=C.TEXT,
                  relief="flat", padx=25, pady=6, command=dlg.destroy).pack(side="left", padx=10)

    def _create_date_picker(self, parent, row, initial_date=None):
        """创建年-月-日下拉框日期选择器，返回获取日期的函数"""
        now = datetime.now()
        if initial_date:
            try:
                parts = initial_date.split("-")
                iy, im, id_ = int(parts[0]), int(parts[1]), int(parts[2])
            except:
                iy, im, id_ = now.year, now.month, now.day
        else:
            iy, im, id_ = now.year, now.month, now.day

        frame = tk.Frame(parent, bg=C.CARD)
        frame.grid(row=row, column=1, sticky="w", padx=5, pady=5)

        year_var = tk.StringVar(value=str(iy))
        month_var = tk.StringVar(value=str(im).zfill(2))
        day_var = tk.StringVar(value=str(id_).zfill(2))

        style = ttk.Style()
        style.configure("Date.TCombobox", font=("SF Pro Text",13), padding=3)

        cb_year = ttk.Combobox(frame, textvariable=year_var, width=5, state="readonly", style="Date.TCombobox",
                               values=[str(y) for y in range(2020, 2031)])
        cb_year.pack(side="left")
        tk.Label(frame, text="年", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).pack(side="left", padx=(2,8))

        cb_month = ttk.Combobox(frame, textvariable=month_var, width=3, state="readonly", style="Date.TCombobox",
                                values=[str(m).zfill(2) for m in range(1, 13)])
        cb_month.pack(side="left")
        tk.Label(frame, text="月", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).pack(side="left", padx=(2,8))

        def update_days(*_):
            y, m = int(year_var.get()), int(month_var.get())
            import calendar
            days_in_month = calendar.monthrange(y, m)[1]
            new_days = [str(d).zfill(2) for d in range(1, days_in_month+1)]
            cb_day["values"] = new_days
            if int(day_var.get()) > days_in_month:
                day_var.set(str(days_in_month).zfill(2))

        cb_day = ttk.Combobox(frame, textvariable=day_var, width=3, state="readonly", style="Date.TCombobox",
                              values=[str(d).zfill(2) for d in range(1, 32)])
        cb_day.pack(side="left")
        tk.Label(frame, text="日", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).pack(side="left", padx=(2,0))

        year_var.trace_add("write", update_days)
        month_var.trace_add("write", update_days)

        def get_date():
            return f"{year_var.get()}-{month_var.get().zfill(2)}-{day_var.get().zfill(2)}"

        return get_date

    def _sort_and_recalc(self):
        """按日期排序并重新计算所有余额"""
        self.transactions.sort(key=lambda t: (t["date"], t["id"]))
        # 从第一条记录的起始余额开始推算
        if not self.transactions:
            return
        first = self.transactions[0]
        if "balance" in first:
            bal = round(first["balance"] - first["amount"], 2)
        else:
            bal = 0
        for t in self.transactions:
            bal = round(bal + t["amount"], 2)
            t["balance"] = bal

    # ── 统计页 ──
    def show_stats(self):
        self.clear(); self.mb["stats"].configure(bg=C.SIDEBAR_ACTIVE, fg="white")
        tk.Label(self.main, text="统计分析", font=("SF Pro Display",24,"bold"), bg=C.BG, fg=C.TEXT).pack(anchor="w", padx=25, pady=(20,15))

        ov = tk.Frame(self.main, bg=C.BG); ov.pack(fill="x", padx=25, pady=(0,10))
        ti = sum(t["amount"] for t in self.transactions if t["amount"]>0)
        te = sum(t["amount"] for t in self.transactions if t["amount"]<0)
        for lb, vl, cl, ic in [("总收入",ti,C.SUCCESS,"\U0001F4C8"),("总支出",abs(te),C.DANGER,"\U0001F4C9"),("交易笔数",len(self.transactions),C.PRIMARY,"\U0001F4CB"),("当前余额",self.balance(),C.ACCENT2,"\U0001F4B0")]:
            c = self.card(ov); c.pack(side="left", fill="x", expand=True, padx=5)
            inn = tk.Frame(c, bg=C.CARD); inn.pack(fill="x", padx=15, pady=15)
            tk.Label(inn, text=f"{ic}  {lb}", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).pack(anchor="w")
            txt = f"{int(vl)} 笔" if lb=="交易笔数" else f"\xa5 {vl:,.2f}"
            tk.Label(inn, text=txt, font=("SF Pro Display",22,"bold"), bg=C.CARD, fg=cl).pack(anchor="w", pady=(5,0))

        cr = self.card(self.main); cr.pack(fill="both", expand=True, padx=25, pady=(0,10))
        tk.Label(cr, text="支出排行", font=("SF Pro Display",16,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,10))
        stats = self.cat_stats()
        if not stats: tk.Label(cr, text="暂无数据", font=("SF Pro Text",14), bg=C.CARD, fg=C.TEXT_LIGHT).pack(expand=True)
        else:
            mx = stats[0][1]
            for i, (cat, amt) in enumerate(stats[:12]):
                r = tk.Frame(cr, bg=C.CARD); r.pack(fill="x", padx=20, pady=3)
                tk.Label(r, text=f"#{i+1}", font=("SF Pro Text",12,"bold"), bg=C.CARD, fg=[C.WARNING,C.TEXT_LIGHT,C.ACCENT3,C.TEXT_SEC][min(i,3)], width=3).pack(side="left")
                tk.Label(r, text=cat, font=("SF Pro Text",13), bg=C.CARD, fg=C.TEXT, width=12, anchor="w").pack(side="left", padx=5)
                bg = tk.Frame(r, bg="#E2E8F0", height=8); bg.pack(side="left", fill="x", expand=True, padx=5)
                tk.Frame(bg, bg=C.PRIMARY, height=8).place(relwidth=amt/mx, relheight=1)
                tk.Label(r, text=f"\xa5{amt:,.2f}", font=("SF Pro Text",13,"bold"), bg=C.CARD, fg=C.DANGER, width=10, anchor="e").pack(side="right")

        cm = self.card(self.main); cm.pack(fill="x", padx=25, pady=(0,20))
        tk.Label(cm, text="月度汇总（近6个月）", font=("SF Pro Display",16,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,10))
        mf = tk.Frame(cm, bg=C.CARD); mf.pack(fill="x", padx=20, pady=(0,15))
        now = datetime.now()
        for i in range(5,-1,-1):
            m = now.month-i; y = now.year
            if m<=0: m+=12; y-=1
            ms = self.monthly(y,m)
            f = tk.Frame(mf, bg=C.CARD, highlightbackground=C.BORDER, highlightthickness=1)
            f.pack(side="left", fill="x", expand=True, padx=3)
            tk.Label(f, text=f"{m}月", font=("SF Pro Text",12,"bold"), bg=C.CARD, fg=C.TEXT).pack(pady=(8,2))
            tk.Label(f, text=f"+{ms['income']:,.0f}", font=("SF Pro Text",11), bg=C.CARD, fg=C.SUCCESS).pack()
            tk.Label(f, text=f"{ms['expense']:,.0f}", font=("SF Pro Text",11), bg=C.CARD, fg=C.DANGER).pack()
            nc = C.SUCCESS if ms["net"]>=0 else C.DANGER
            tk.Label(f, text=f"净{ms['net']:+,.0f}", font=("SF Pro Text",11,"bold"), bg=C.CARD, fg=nc).pack(pady=(2,8))

    # ── 变更日志页 ──
    def show_mod_log(self):
        self.clear(); self.mb["modlog"].configure(bg=C.SIDEBAR_ACTIVE, fg="white")
        h = tk.Frame(self.main, bg=C.BG); h.pack(fill="x", padx=25, pady=(20,10))
        tk.Label(h, text="变更日志", font=("SF Pro Display",24,"bold"), bg=C.BG, fg=C.TEXT).pack(side="left")
        tk.Button(h, text="清空日志", font=("SF Pro Text",11), bg=C.DANGER, fg="white",
                  relief="flat", padx=10, pady=3, command=self.clear_mod_log).pack(side="right")

        cc = self.card(self.main); cc.pack(fill="both", expand=True, padx=25, pady=(0,20))

        cols = ("time","action","detail","before","after")
        tree = ttk.Treeview(cc, columns=cols, show="headings", selectmode="browse")
        for c, t, w, a in [("time","时间",150,"center"),("action","操作",60,"center"),
                            ("detail","详情",200,"w"),("before","修改前",200,"w"),("after","修改后",200,"w")]:
            tree.heading(c, text=t); tree.column(c, width=w, anchor=a)
        sb = ttk.Scrollbar(cc, orient="vertical", command=tree.yview)
        tree.configure(yscrollcommand=sb.set)
        tree.pack(side="left", fill="both", expand=True, padx=5, pady=5)
        sb.pack(side="right", fill="y", pady=5, padx=(0,5))

        logs = []
        if MOD_LOG_FILE.exists():
            with open(MOD_LOG_FILE, "r", encoding="utf-8") as f: logs = json.load(f)
        if not logs:
            tk.Label(cc, text="暂无变更记录", font=("SF Pro Text",14), bg=C.CARD, fg=C.TEXT_LIGHT).pack(expand=True)
            return
        action_colors = {"新增": C.SUCCESS, "新增过往": C.SUCCESS, "编辑": C.WARNING, "删除": C.DANGER}
        for e in reversed(logs):
            tag = e.get("action","")
            tree.insert("", "end", values=(
                e.get("time",""), e.get("action",""), e.get("detail",""),
                e.get("before",""), e.get("after","")), tags=(tag,))
        for act, cl in action_colors.items():
            tree.tag_configure(act, foreground=cl)

    def clear_mod_log(self):
        if messagebox.askyesno("确认", "清空所有变更日志？"):
            if MOD_LOG_FILE.exists(): MOD_LOG_FILE.unlink()
            self.show_mod_log(); self.flash("已清空")

    # ── 导入页 ──
    def show_import(self):
        self.clear(); self.mb["import"].configure(bg=C.SIDEBAR_ACTIVE, fg="white")
        tk.Label(self.main, text="数据管理", font=("SF Pro Display",24,"bold"), bg=C.BG, fg=C.TEXT).pack(anchor="w", padx=25, pady=(20,15))

        c1 = self.card(self.main); c1.pack(fill="x", padx=25, pady=(0,10))
        tk.Label(c1, text="\U0001F4E5  导入旧数据", font=("SF Pro Display",16,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,5))
        tk.Label(c1, text="从「宿舍公账.xlsx」导入历史记录（追加，不覆盖）", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).pack(anchor="w", padx=20)
        bf = tk.Frame(c1, bg=C.CARD); bf.pack(fill="x", padx=20, pady=10)
        tk.Button(bf, text="选择 Excel 文件", font=("SF Pro Text",13,"bold"), bg=C.PRIMARY, fg="white", relief="flat", padx=20, pady=8, command=self.do_import_file).pack(side="left")
        tk.Button(bf, text="导入默认文件", font=("SF Pro Text",13), bg=C.BG, fg=C.TEXT, relief="flat", padx=20, pady=8, command=self.do_import_default).pack(side="left", padx=10)

        c2 = self.card(self.main); c2.pack(fill="x", padx=25, pady=(0,10))
        tk.Label(c2, text="\U0001F4E4  导出数据", font=("SF Pro Display",16,"bold"), bg=C.CARD, fg=C.TEXT).pack(anchor="w", padx=20, pady=(15,5))
        tk.Label(c2, text="导出为 CSV，可用 Excel 打开", font=("SF Pro Text",12), bg=C.CARD, fg=C.TEXT_SEC).pack(anchor="w", padx=20)
        tk.Button(c2, text="导出 CSV", font=("SF Pro Text",13,"bold"), bg=C.SUCCESS, fg="white", relief="flat", padx=20, pady=8, command=self.do_export).pack(anchor="w", padx=20, pady=10)

        c3 = self.card(self.main); c3.pack(fill="x", padx=25, pady=(0,10))
        tk.Label(c3, text="⚠️  危险操作", font=("SF Pro Display",16,"bold"), bg=C.CARD, fg=C.DANGER).pack(anchor="w", padx=20, pady=(15,5))
        tk.Button(c3, text="清空所有数据", font=("SF Pro Text",13), bg=C.DANGER, fg="white", relief="flat", padx=20, pady=6, command=self.do_clear).pack(anchor="w", padx=20, pady=10)

    def do_import_file(self):
        fp = filedialog.askopenfilename(title="选择Excel", filetypes=[("Excel","*.xlsx *.xls"),("All","*.*")])
        if fp:
            r = self.import_excel(fp)
            if isinstance(r,int): messagebox.showinfo("成功", f"导入 {r} 条"); self.show_import()
            else: messagebox.showerror("失败", str(r))

    def do_import_default(self):
        dp = Path.home() / "Documents" / "宿舍公账.xlsx"
        if dp.exists():
            r = self.import_excel(str(dp))
            if isinstance(r,int): messagebox.showinfo("成功", f"导入 {r} 条"); self.show_import()
            else: messagebox.showerror("失败", str(r))
        else: messagebox.showerror("未找到", f"未找到:\n{dp}")

    def do_export(self):
        fp = filedialog.asksaveasfilename(title="导出CSV", defaultextension=".csv", filetypes=[("CSV","*.csv")], initialfile=f"宿舍记账_{datetime.now().strftime('%Y%m%d')}.csv")
        if fp:
            bal = 0
            with open(fp, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f); w.writerow(["日期","时间","描述","类别","金额","余额"])
                for t in self.transactions:
                    bal += t["amount"]; w.writerow([t["date"],t["time"],t["desc"],t["category"],f"{t['amount']:.2f}",f"{bal:.2f}"])
            messagebox.showinfo("成功", f"已导出:\n{fp}")

    def do_clear(self):
        if messagebox.askyesno("确认","清空所有数据？"):
            if messagebox.askyesno("再次确认","真的要删除所有数据吗？"):
                self.transactions=[]; self.save_data(); self.show_import(); self.flash("已清空")

    def on_close(self): self.save_data(); self.root.destroy()
    def run(self): self.root.mainloop()

if __name__ == "__main__":
    App().run()
