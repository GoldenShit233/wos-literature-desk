"""Windows desktop GUI for a local, resumable literature screening project."""
import json
import os
from pathlib import Path
import queue
import re
import sqlite3
import sys
import threading
import tkinter as tk
from collections import Counter
from datetime import datetime
from tkinter import filedialog, messagebox, simpledialog, ttk

from excel_input import EXCEL_EXTENSIONS, open_excel, sheet_table
from screening import make_query, run_batch, translate_paper
from store import (DEFAULT_MODEL, DECISIONS, FIELDS, LABELS, connect, counts_for, delete_job, import_rows, initialize,
                   has_required_headers, match_headers, new_job, read_csv, save_translation, sources_for)
from workbook import export_excel, summarize


BG, CARD, INK, MUTED, TEAL, EDGE = "#eef3f1", "#ffffff", "#203933", "#526d64", "#126658", "#cedbd5"
FONT = "Microsoft YaHei UI"
LIMIT = 100

# The tree column supports a per-row image, so the gold marker can be larger
# than the record text even with Tk 8.6's monochrome emoji rendering.
STAR_ICON_PNG = (
    "iVBORw0KGgoAAAANSUhEUgAAABQAAAAUCAYAAACNiR0NAAADhElEQVR42o2UX2hcRRTGvzNz7927f3I32Wx3m7"
    "RkE7ZWaYlCY7U0LxUNfYovkkB9afGhUmmREgSJ0Lu3+GCRCkJFGgoVii+7VqQVpCAk6EOqNorBtNQ2qTatTdIQ"
    "s4m7m+zuzPFhszZpm61nGBhm5vudOTNzDvBkoyunO8xBN2EzQKj0dU3UWhx0YQDgwt+3U0Yg9ykBnE7X1qxrDB"
    "ADdHQX/GNnWqaunU0snd2PegBgXv+U63obciEJ4L0vO6+2JRviyacivs2t4V4AGEpBPhHIADGDXBeCXYi65sop"
    "GuOhQ/6IH6bjRyQWOuQCYs8eIN0D6boQzJVI/lfYF48Gnrt7fqvm0U7Fv3aqmQvP8Nd9/hdraQwA5LogzwOd3I"
    "VwfBvqIvFgWAojWhe2jjQnwgTNGmBs2OQgsjHUf+k962Oly7Nz07ns9FUs9l1G1nXBngem39LbrOyt2YutSWc7"
    "TMsSgGP6pC/ol5CGhOG3/ouHAZQKReiyQq6gUFpWyxpYQKlY/GN8YSzcFu0mZtDg8cgLLW3O+eTO5k1gqVHSAg"
    "QNZkDx2oeTpEEEMARMoUFKjP/0193btxZee+nY3I8SgHgjVbiTLMyfs2R5Z1PMboMpy1zUEgyih66bNQhKExlU"
    "Rn5J/vLd5NC3X955Zd+Zwu8ABAFAOg3Z2wvVA1jvnIydfvb5pgO++qDmMotHgAyQQXp5PidGr9z77MO+mTczQL"
    "HKkACQyYBdF+KTIajNu3NfdW0pOU0bA7uNoE+xegBlBsgUqpjNyx++n/yo893Zt8YYGoA4fBh6zT/0POiRARjs"
    "QggpJwxbriAA8EpbwRq2hJBygl2IkQEYnleBPZIpHQehyIN2GuxuEfQBJU0kSMESBEsQSVIoa4igD06D3U0edM"
    "dBqMdnSuUB9KkehOyAuQMgDVMyTJbjo9OF6z/fy4KUhCEJIG0HzB2nehAigl6d20Z1kMlAAFAtCbs9Fg82Qgqx"
    "MDkn/hyfu3D9xmx/Pl9azM3nP2hNNuyLbIkiFg82tiTsdmBpuKpdA9wwVvESjTtd9Q6Jm5cnr03cnD229/1/vn"
    "gQ0NTrl/pz51rv509sfTrcHo07XcDScFW7Bnj/auXSSSAxMjx1YuDzmeMDI8gzQ6RSlT2p7SDqXfxmf2Jx8Mjb"
    "sRQJJFZraxVVVP/nw+ur51bvrV1c05C1iigDxOnH18R/AWoUZgIY+IX7AAAAAElFTkSuQmCC"
)


def label(parent, text="", *, bg=CARD, fg=INK, size=10, bold=False, **kw):
    return tk.Label(parent, text=text, bg=bg, fg=fg, font=(FONT, size, "bold" if bold else "normal"),
                    anchor="w", **kw)


def textbox(parent, height):
    return tk.Text(parent, height=height, wrap="word", undo=True, relief="solid", bd=1,
                   highlightthickness=0, bg="#fcfdfc", fg=INK, font=(FONT, 10), padx=8, pady=6)


def button(parent, text, command, accent=False):
    return ttk.Button(parent, text=text, command=command, style="Accent.TButton" if accent else "TButton")


def set_enabled(widget, enabled):
    widget.state(["!disabled"] if enabled else ["disabled"])


def mapping_dialog(parent, filename, headers, initial):
    win = tk.Toplevel(parent)
    win.title("对应文献字段")
    win.configure(bg=CARD)
    win.transient(parent)
    body = tk.Frame(win, bg=CARD, padx=20, pady=16)
    body.pack(fill="both", expand=True)
    label(body, filename, size=13, bold=True).grid(row=0, columnspan=2, sticky="w")
    label(body, "请选择摘要列，以及题名、DOI 或入藏号中的至少一列。", fg=MUTED).grid(row=1, columnspan=2, pady=(4, 12))
    boxes = {}
    choices = ["（忽略）"] + [f"{i+1} · {h}" for i, h in enumerate(headers)]
    for i, (key, aliases) in enumerate(FIELDS.items(), 2):
        label(body, aliases[0]).grid(row=i, column=0, sticky="w", pady=3)
        box = ttk.Combobox(body, values=choices, state="readonly", width=39)
        box.grid(row=i, column=1, sticky="ew", pady=3)
        box.current(0 if initial[key] is None else initial[key] + 1)
        boxes[key] = box
    result = {}

    def accept():
        chosen = {k: b.current()-1 if b.current() > 0 else None for k, b in boxes.items()}
        if chosen["abstract"] is None or all(chosen[k] is None for k in ("title", "doi", "uid")):
            messagebox.showinfo("需要对应列", "请选择摘要列和至少一列文献标识。", parent=win)
            return
        used = [x for x in chosen.values() if x is not None]
        if len(used) != len(set(used)):
            messagebox.showinfo("重复选列", "同一列只能对应一个字段。", parent=win)
            return
        result.update(chosen)
        win.destroy()

    bar = tk.Frame(body, bg=CARD)
    bar.grid(row=10, columnspan=2, sticky="e", pady=(14, 0))
    button(bar, "跳过此表", win.destroy).pack(side="left", padx=5)
    button(bar, "导入", accept, True).pack(side="left")
    win.grab_set()
    parent.wait_window(win)
    return result


def choose_sheets(parent, filename, names):
    if len(names) == 1:
        return names
    win = tk.Toplevel(parent)
    win.title("选择要导入的工作表")
    win.transient(parent)
    box = tk.Frame(win, bg=CARD, padx=15, pady=12)
    box.pack(fill="both", expand=True)
    label(box, filename, size=12, bold=True).pack(fill="x")
    label(box, "点击表名可选中或取消，支持多选。", fg=MUTED).pack(fill="x", pady=(3, 8))
    area = tk.Frame(box, bg=CARD)
    area.pack(fill="both", expand=True)
    items = tk.Listbox(area, selectmode="multiple", exportselection=False,
                       width=45, height=min(len(names), 10), selectbackground=TEAL)
    scroll = ttk.Scrollbar(area, command=items.yview)
    items.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right", fill="y")
    items.pack(side="left", fill="both", expand=True)
    items.insert("end", *names)
    items.selection_set(0)
    chosen = []

    def accept():
        chosen.extend(names[i] for i in items.curselection())
        if chosen:
            win.destroy()

    bar = tk.Frame(box, bg=CARD)
    bar.pack(fill="x", pady=(8, 0))
    button(bar, "全选", lambda: items.selection_set(0, "end")).pack(side="left")
    button(bar, "导入选中表", accept, True).pack(side="right")
    button(bar, "跳过此文件", win.destroy).pack(side="right", padx=6)
    win.grab_set()
    parent.wait_window(win)
    return chosen


class PaperDetail(tk.Toplevel):
    def __init__(self, desk, paper):
        super().__init__(desk.root)
        self.desk, self.paper = desk, paper
        self.title("文献详情")
        self.geometry(f"{min(1020,self.winfo_screenwidth()-40)}x{min(640,self.winfo_screenheight()-85)}")
        self.transient(desk.root)
        self.configure(bg=BG)
        bar = tk.Frame(self, bg=BG, padx=12, pady=8)
        bar.pack(fill="x")
        self.action = button(bar, "翻译题名和摘要", lambda: desk.translate(self), True)
        self.action.pack(side="right")
        self.info = tk.StringVar(self)
        label(bar, textvariable=self.info, bg=BG, fg=MUTED, size=9).pack(side="left", fill="x", expand=True)
        tabs = ttk.Notebook(self)
        tabs.pack(fill="both", expand=True, padx=10, pady=(0, 10))
        pair = tk.Frame(tabs, bg=CARD)
        analysis = tk.Frame(tabs, bg=CARD)
        tabs.add(pair, text="题名与摘要")
        tabs.add(analysis, text="筛选依据与来源")
        self.original = self.panel(pair, "原文")
        self.chinese = self.panel(pair, "中文译文")
        self.evidence = self.panel(analysis, "文献记录")
        self.bind("<Destroy>", self.on_destroy)

    def on_destroy(self, event):
        if event.widget is self:
            self.desk.detail_windows.pop(self.paper, None)

    def panel(self, parent, name):
        col = len(parent.grid_slaves())
        parent.columnconfigure(col, weight=1, uniform="reader")
        parent.rowconfigure(0, weight=1)
        frame = tk.Frame(parent, bg=CARD, padx=8, pady=6)
        frame.grid(row=0, column=col, sticky="nsew")
        label(frame, name, size=12, bold=True).pack(anchor="w", pady=(0, 5))
        text = textbox(frame, 12)
        text.configure(width=1, spacing2=3, spacing3=4, undo=False)
        text.tag_configure("heading", font=(FONT, 10, "bold"), foreground=TEAL)
        scroll = ttk.Scrollbar(frame, command=text.yview)
        text.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        text.pack(fill="both", expand=True)
        return text

    def write(self, text, sections):
        text.configure(state="normal")
        text.delete("1.0", "end")
        for heading, body in sections:
            text.insert("end", heading + "\n", "heading")
            text.insert("end", body + "\n\n")
        text.configure(state="disabled")

    def refresh(self, error=""):
        db = self.desk.db
        row = db.execute("SELECT * FROM reviewed_papers WHERE id=?", (self.paper,)).fetchone()
        cached = db.execute("SELECT title_zh,abstract_zh FROM translations WHERE paper=?", (self.paper,)).fetchone()
        waiting = self.paper in self.desk.translating
        available = bool(row["title"] or row["abstract"])
        self.write(self.original, [("题名", row["title"] or "（缺少题名）"), ("摘要", row["abstract"] or "（缺少摘要）")])
        placeholder = "翻译中…" if waiting else "待翻译"
        self.write(self.chinese, [(label, (cached[index] if cached else placeholder) if row[field] else "原文未提供")
                   for index, (label, field) in enumerate((("题名", "title"), ("摘要", "abstract")))])
        out = json.loads(row["result"])
        citation = "  ·  ".join(filter(None, [row["year"], row["journal"], row["doi"]]))
        sections = [("筛选状态", LABELS[row["effective_status"]])]
        if row["manual_status"]:
            sections += [("人工判定", LABELS[row["manual_status"]]), ("自动状态", LABELS[row["status"]])]
        sections.append(("自动判断依据", row["error"] or out.get("reason", "尚未筛选。")))
        if citation:
            sections.insert(0, ("书目信息", citation))
        if out.get("quotes"):
            sections.append(("判断原文", "\n".join(out["quotes"])))
        for item in out.get("observations", []):
            sections.append((item["name"], summarize([item]) + ("\n" + item["evidence"] if item.get("evidence") else "")))
        sections.append(("来源", sources_for(db, self.paper)))
        self.write(self.evidence, sections)
        set_enabled(self.action, available and not (cached or waiting or self.desk.closing))
        self.action.configure(text="已保存译文" if cached else ("正在翻译…" if waiting else "翻译题名和摘要"))
        note = "点击翻译后，将向 DeepSeek 发送本篇的题名和摘要。" if available else "这条记录缺少题名和摘要。"
        self.info.set(error or ("译文已保存在本地。" if cached else note))


class Desk:
    def __init__(self, root, dbpath):
        self.root, self.path = root, dbpath
        self.db = connect(dbpath)
        initialize(self.db)
        self.events, self.stop = queue.Queue(), threading.Event()
        self.detail_windows = {}
        self.popup = None
        self.menu_decision = tk.StringVar(root)
        self.translating = set()
        self.translation_stop = threading.Event()
        self.busy, self.closing, self.locked, self.loading = "", False, False, False
        self.save_timer = None
        self.page = 0
        self.root.title("文献摘录台 · WoS 摘要筛选")
        self.root.configure(bg=BG)
        w, h = root.winfo_screenwidth(), root.winfo_screenheight()
        root.geometry(f"{min(1060,w-35)}x{min(780,h-85)}")
        root.minsize(min(790,w-35), min(590,h-85))
        root.option_add("*Font", (FONT, 10))
        self.styles()
        self.key = tk.StringVar(value=os.environ.get("DEEPSEEK_API_KEY", ""))
        self.model, self.task_name = tk.StringVar(), tk.StringVar()
        self.status = tk.StringVar(value="填写筛选条件后，可以生成 WoS 检索式或直接导入已有 Excel、CSV。")
        self.summary, self.paging = tk.StringVar(), tk.StringVar()
        self.filter = tk.StringVar(value="全部")
        self.star_only = tk.BooleanVar()
        self.current_title = tk.StringVar()
        self.build()
        row = self.db.execute("""SELECT coalesce(
            (SELECT id FROM jobs WHERE id=(SELECT value FROM settings WHERE key='last_job')),max(id)) FROM jobs""").fetchone()[0]
        self.load(row or new_job(self.db, "首次摘录"))
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.pump_timer = self.root.after(120, self.pump)

    def styles(self):
        s = ttk.Style(self.root)
        s.theme_use("clam")
        s.configure(".", font=(FONT, 10), foreground=INK)
        s.configure("TButton", padding=(11, 5), background=CARD, bordercolor=EDGE)
        s.map("TButton", background=[("active", "#e4eee9")], foreground=[("disabled", "#8b9b94")])
        s.configure("Accent.TButton", background=TEAL, foreground="white", bordercolor=TEAL)
        s.map("Accent.TButton", background=[("disabled", "#afc8bd"), ("active", "#094e43")],
              foreground=[("disabled", "#f7faf8"), ("!disabled", "white")])
        s.configure("TNotebook", background=BG, borderwidth=0)
        s.configure("TNotebook.Tab", background=BG, padding=(17, 6))
        s.map("TNotebook.Tab", background=[("selected", CARD)], foreground=[("selected", TEAL)])
        s.configure("Treeview", font=(FONT, 9), rowheight=28, fieldbackground=CARD)
        s.layout("Papers.Treeview.Item", [("Treeitem.image", {"sticky": ""})])
        s.configure("Treeview.Heading", background="#e7efeb", font=(FONT, 9, "bold"), padding=5)
        s.configure("TProgressbar", background="#228778", troughcolor="#dbe7e1")

    def build(self):
        top = tk.Frame(self.root, bg="#1b4139", padx=18, pady=9)
        top.pack(fill="x")
        label(top, "文献摘录台", bg="#1b4139", fg="white", size=16, bold=True).pack(side="left")
        self.new_btn = button(top, "新建任务", self.new)
        self.new_btn.pack(side="right")
        self.manage_btn = ttk.Menubutton(top, text="管理任务")
        self.manage_btn.pack(side="right", padx=(0, 6))
        self.task_menu = tk.Menu(self.manage_btn, tearoff=False)
        self.task_menu.add_command(label="重命名当前任务…", command=self.rename_current)
        self.task_menu.add_command(label="删除当前任务…", command=self.delete_current)
        self.manage_btn.configure(menu=self.task_menu)
        self.tasks = ttk.Combobox(top, state="readonly", textvariable=self.task_name, width=26)
        self.tasks.pack(side="right", padx=10)
        self.tasks.bind("<<ComboboxSelected>>", self.switch)
        label(top, "当前任务", bg="#1b4139", fg="#d1e4db", size=9).pack(side="right")

        footer = tk.Frame(self.root, bg=BG, padx=16, pady=8)
        footer.pack(side="bottom", fill="x")
        self.summary_label = label(footer, textvariable=self.summary, bg=BG, bold=True)
        self.summary_label.pack(anchor="w")
        self.progress = ttk.Progressbar(footer)
        self.progress.pack(fill="x", pady=(5, 6))
        actions = tk.Frame(footer, bg=BG)
        actions.pack(fill="x")
        self.add_btn = button(actions, "导入 Excel / CSV…", self.import_files)
        self.run_btn = button(actions, "开始 / 续跑", self.start, True)
        self.pause_btn = button(actions, "暂停", self.pause)
        self.export_btn = button(actions, "导出 Excel…", self.export)
        for b in (self.add_btn, self.run_btn, self.pause_btn):
            b.pack(side="left", padx=(0, 7))
        self.export_btn.pack(side="right")
        self.status_label = label(footer, textvariable=self.status, bg=BG, fg=MUTED, size=9)
        self.status_label.pack(fill="x", pady=(6, 0))
        self.tabs = ttk.Notebook(self.root)
        self.tabs.pack(fill="both", expand=True, padx=16, pady=(9, 0))
        self.setup, self.results = tk.Frame(self.tabs, bg=CARD), tk.Frame(self.tabs, bg=CARD)
        self.tabs.add(self.setup, text="筛选设置")
        self.tabs.add(self.results, text="文献与结果")
        self.make_setup()
        self.make_results()

    def make_setup(self):
        box = tk.Frame(self.setup, bg=CARD, padx=18, pady=9)
        box.pack(fill="both", expand=True)
        box.columnconfigure(0, weight=1)
        label(box, "DeepSeek 连接", size=12, bold=True).grid(row=0, sticky="w")
        api = tk.Frame(box, bg=CARD)
        api.grid(row=1, sticky="ew", pady=(4, 8))
        api.columnconfigure(1, weight=1)
        label(api, "API Key", size=9).grid(row=0, column=0, padx=(0, 7))
        self.key_box = ttk.Entry(api, textvariable=self.key, show="•")
        self.key_box.grid(row=0, column=1, sticky="ew")
        label(api, "模型", size=9).grid(row=0, column=2, padx=(12, 6))
        self.model_box = ttk.Combobox(api, textvariable=self.model, values=[DEFAULT_MODEL, "deepseek-v4-pro"], width=19)
        self.model_box.grid(row=0, column=3)
        self.model.trace_add("write", self.schedule_save)
        label(box, "密钥仅用于本次会话。筛选时逐篇向 DeepSeek 发送题录、摘要和筛选要求。", fg=MUTED, size=9).grid(row=2, sticky="w")
        panes = tk.Frame(box, bg=CARD)
        panes.grid(row=3, sticky="nsew", pady=(9, 7))
        box.rowconfigure(3, weight=3)
        for i, (name, note) in enumerate([
                ("文献筛选条件", "填写必须满足的条件、排除项，以及“同时满足”或“满足其一”的关系。"),
                ("摘录指标（可选）", "每行一个，例如“比容量”“电流密度”“循环次数”。")]):
            col = tk.Frame(panes, bg=CARD)
            col.grid(row=0, column=i, sticky="nsew", padx=(0, 10) if i == 0 else (0, 0))
            panes.columnconfigure(i, weight=3 if i == 0 else 2, uniform="rule")
            label(col, name, bold=True, size=12).pack(fill="x")
            label(col, note, fg=MUTED, size=9, wraplength=330, justify="left").pack(anchor="w", pady=(2, 4))
            field = textbox(col, 3)
            field.pack(fill="both", expand=True)
            field.bind("<<Modified>>", self.edited)
            if i == 0:
                self.criteria = field
            else:
                self.metrics = field
        panes.rowconfigure(0, weight=1)
        qhead = tk.Frame(box, bg=CARD)
        qhead.grid(row=4, sticky="ew", pady=(2, 3))
        label(qhead, "WoS 检索式", bold=True, size=12).pack(side="left")
        self.copy_btn = button(qhead, "复制", self.copy)
        self.copy_btn.pack(side="right")
        self.query_btn = button(qhead, "生成检索式", self.generate)
        self.query_btn.pack(side="right", padx=6)
        self.query = textbox(box, 2)
        self.query.grid(row=5, sticky="nsew")
        self.query.bind("<<Modified>>", self.edited)
        box.rowconfigure(5, weight=1)
        label(box, "在 WoS 高级检索的 Query Builder 中粘贴上式，导出含 Abstract 的记录后导入。", fg=MUTED, size=9).grid(row=6, sticky="w", pady=(4, 0))

    def make_results(self):
        box = tk.Frame(self.results, bg=CARD, padx=14, pady=11)
        box.pack(fill="both", expand=True)
        bar = tk.Frame(box, bg=CARD)
        bar.pack(fill="x", pady=(0, 8))
        label(bar, "文献记录", bold=True, size=12).pack(side="left")
        f = ttk.Combobox(bar, state="readonly", textvariable=self.filter, width=10,
                         values=["全部", *LABELS.values()])
        f.pack(side="left", padx=9)
        f.bind("<<ComboboxSelected>>", lambda _: self.change_page(0, True))
        ttk.Checkbutton(bar, text="只看星标", variable=self.star_only,
                        command=lambda: self.change_page(0, True)).pack(side="left")
        self.forward = button(bar, "下一页", lambda: self.change_page(1))
        self.back = button(bar, "上一页", lambda: self.change_page(-1))
        self.forward.pack(side="right")
        self.back.pack(side="right", padx=4)
        label(bar, textvariable=self.paging, fg=MUTED, size=9).pack(side="right", padx=4)
        table = tk.Frame(box, bg=CARD)
        table.pack(fill="both", expand=True)
        self.star_icon = tk.PhotoImage(master=table, data=STAR_ICON_PNG)
        self.tree = ttk.Treeview(table, style="Papers.Treeview", show=("tree", "headings"),
                                 columns=("state", "title", "year", "detail"), selectmode="browse")
        self.tree.column("#0", width=50, minwidth=45, stretch=False, anchor="center")
        self.tree.heading("#0", text="#", anchor="center")
        for col, head, width in [("state", "状态", 108), ("title", "题名", 320),
                                 ("year", "年份", 55), ("detail", "自动判断理由 / 错误", 240)]:
            self.tree.heading(col, text=head, anchor="w")
            self.tree.column(col, width=width, minwidth=45, stretch=col in ("title", "detail"))
        sb = ttk.Scrollbar(table, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=sb.set)
        self.tree.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tree.tag_configure("include", foreground="#0d6853")
        self.tree.tag_configure("review", foreground="#865817")
        self.tree.tag_configure("error", foreground="#ab4430")
        self.tree.bind("<Button-1>", self.tree_click)
        self.tree.bind("<Double-1>", lambda event: self.tree_click(event, double=True))
        self.tree.bind("<Button-3>", self.record_menu)
        self.tree.bind("<Return>", lambda _: self.detail())
        foot = tk.Frame(box, bg=CARD)
        foot.pack(fill="x", pady=(5, 0))
        label(foot, textvariable=self.current_title, fg=MUTED, size=9).pack(side="left", fill="x", expand=True)
        button(foot, "查看选中记录", self.detail).pack(side="right")

    def edited(self, event):
        if event.widget.edit_modified():
            event.widget.edit_modified(False)
            self.schedule_save()

    def schedule_save(self, *_):
        if self.loading or not hasattr(self, "job"):
            return
        if self.save_timer:
            self.root.after_cancel(self.save_timer)
        self.save_timer = self.root.after(350, self.save)

    def save(self):
        if self.save_timer:
            self.root.after_cancel(self.save_timer)
            self.save_timer = None
        requeued = 0
        with self.db:
            if not self.locked:
                criteria = self.criteria.get("1.0", "end-1c").strip()
                metrics = self.metrics.get("1.0", "end-1c").strip()
                old = self.db.execute("SELECT criteria,metrics FROM jobs WHERE id=?", (self.job,)).fetchone()
                if (criteria, metrics) != tuple(old):
                    requeued = self.db.execute("""UPDATE papers SET status='pending',result='{}',error=''
                        WHERE job=? AND abstract='' AND status='review'""", (self.job,)).rowcount
                self.db.execute("UPDATE jobs SET criteria=?, metrics=?, model=? WHERE id=?",
                    (criteria, metrics, self.model.get().strip(), self.job))
            self.db.execute("UPDATE jobs SET query=? WHERE id=?", (self.query.get("1.0", "end-1c").strip(), self.job))
        if requeued:
            self.refresh()

    def load(self, job):
        self.loading = True
        self.job, self.page = job, 0
        with self.db:
            self.db.execute("INSERT OR REPLACE INTO settings VALUES('last_job',?)", (str(job),))
            self.unlock_empty_run()
        rule = self.db.execute("SELECT * FROM jobs WHERE id=?", (job,)).fetchone()
        self.refresh_task_names()
        self.locked = bool(rule["locked"])
        self.model.set(rule["model"])
        for widget, field in ((self.criteria, "criteria"), (self.metrics, "metrics"), (self.query, "query")):
            widget.configure(state="normal")
            widget.delete("1.0", "end")
            widget.insert("1.0", rule[field])
            widget.edit_reset()
            widget.edit_modified(False)
        self.filter.set("全部")
        self.star_only.set(False)
        self.current_title.set("")
        self.loading = False
        self.refresh()
        if self.locked:
            self.tabs.select(self.results)
            self.status.set("已恢复任务。输入密钥后可续跑，双击记录可查看原文。")
        else:
            self.tabs.select(self.setup)

    def unlock_empty_run(self):
        with self.db:
            self.db.execute("""UPDATE jobs SET locked=0 WHERE id=? AND NOT EXISTS (
                SELECT 1 FROM papers WHERE job=? AND abstract<>'' AND status IN ('include','exclude','review'))""",
                (self.job, self.job))

    def switch(self, _):
        selected = int(self.task_name.get().split(" · ", 1)[0])
        self.save()
        self.load(selected)
        if not self.locked:
            self.status.set("已加载任务设置与文献。")

    def new(self):
        name = simpledialog.askstring("新建任务", "任务名称", parent=self.root,
                                      initialvalue=datetime.now().strftime("文献摘录 %m-%d %H-%M"))
        if name and name.strip():
            self.save()
            self.load(new_job(self.db, name.strip()))
            self.status.set("新任务已建立，可以填写条件并导入文献。")

    def refresh_task_names(self):
        jobs = list(self.db.execute("SELECT id,name FROM jobs ORDER BY id DESC"))
        self.tasks.configure(values=[f"{r['id']} · {r['name']}" for r in jobs])
        self.tasks.current(next(i for i,r in enumerate(jobs) if r["id"] == self.job))

    def rename_current(self):
        if self.busy or self.closing:
            return
        old = self.db.execute("SELECT name FROM jobs WHERE id=?", (self.job,)).fetchone()[0]
        name = simpledialog.askstring("重命名任务", "任务名称", initialvalue=old, parent=self.root)
        if name and name.strip():
            with self.db:
                self.db.execute("UPDATE jobs SET name=? WHERE id=?", (name.strip(), self.job))
            self.refresh_task_names()
            self.status.set("任务已重命名。")

    def delete_current(self):
        if self.busy or self.closing:
            return
        ids = {r[0] for r in self.db.execute("SELECT id FROM papers WHERE job=?", (self.job,))}
        if self.translating.intersection(ids):
            self.status.set("此任务有译文正在生成，请在翻译结束后删除。")
            return
        name = self.db.execute("SELECT name FROM jobs WHERE id=?", (self.job,)).fetchone()[0]
        if not messagebox.askyesno("删除任务", f"永久删除任务「{name}」及其中 {len(ids)} 篇文献的记录、筛选结果和译文？",
                                   parent=self.root, default="no"):
            return
        self.save()
        next_job = delete_job(self.db, self.job)
        for paper in ids.intersection(self.detail_windows):
            self.detail_windows[paper].destroy()
        self.load(next_job)
        self.status.set(f"已删除任务「{name}」。")

    def tree_click(self, event, double=False):
        iid = self.tree.identify_row(event.y)
        if not iid or self.tree.identify_region(event.x, event.y) not in ("tree", "cell"):
            return
        if self.tree.identify_column(event.x) == "#0":
            self.tree.selection_set(iid)
            self.tree.focus(iid)
            self.toggle_star(int(iid))
            return "break"
        if double:
            self.tree.selection_set(iid)
            self.detail()
            return "break"

    def record_menu(self, event):
        iid = self.tree.identify_row(event.y)
        if self.closing or not iid or self.tree.identify_region(event.x, event.y) not in ("tree", "cell"):
            return
        paper = int(iid)
        self.tree.selection_set(iid)
        self.tree.focus(iid)
        row = self.db.execute("SELECT starred,manual_status FROM papers WHERE id=? AND job=?",
                              (paper, self.job)).fetchone()
        if row is None:
            return
        if self.popup is not None:
            self.popup.destroy()
        self.popup = menu = tk.Menu(self.tree, tearoff=False)
        menu.add_command(label="取消星标" if row["starred"] else "添加星标", command=lambda: self.toggle_star(paper))
        submenu = tk.Menu(menu, tearoff=False)
        self.menu_decision.set(row["manual_status"] or "auto")
        for value in (*DECISIONS, None):
            if value is None:
                submenu.add_separator()
            submenu.add_radiobutton(label=LABELS.get(value, "采用自动状态"), variable=self.menu_decision,
                                    value=value or "auto", command=lambda v=value: self.set_manual(paper, v))
        menu.add_cascade(label="手动设置状态", menu=submenu)
        menu.add_command(label="单篇强制重试", state="disabled" if self.busy else "normal",
                         command=lambda: self.start(paper))
        menu.add_separator()
        menu.add_command(label="删除这篇记录…", command=lambda: self.remove_paper(paper),
                         state="disabled" if self.busy or paper in self.translating else "normal")
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()
        return "break"

    def toggle_star(self, paper):
        if not self.closing:
            with self.db:
                self.db.execute("UPDATE papers SET starred=1-starred WHERE id=? AND job=?", (paper, self.job))
            self.render_table(counts_for(self.db, self.job))

    def set_manual(self, paper, decision):
        if self.closing or (decision is not None and decision not in DECISIONS):
            return
        with self.db:
            self.db.execute("UPDATE papers SET manual_status=? WHERE id=? AND job=?", (decision, paper, self.job))
        if paper in self.detail_windows:
            self.detail_windows[paper].refresh()
        self.refresh()

    def remove_paper(self, paper):
        if self.busy or self.closing or paper in self.translating:
            return
        row = self.db.execute("SELECT title,doi,uid FROM papers WHERE id=? AND job=?", (paper, self.job)).fetchone()
        if row is None:
            return
        title = row["title"] or row["doi"] or row["uid"]
        if not messagebox.askyesno("删除文献记录", f"从当前任务永久删除这篇文献的记录、筛选结果和译文？\n\n{title}",
                                   parent=self.root, default="no"):
            return
        with self.db:
            self.db.execute("DELETE FROM papers WHERE id=? AND job=?", (paper, self.job))
        if paper in self.detail_windows:
            self.detail_windows[paper].destroy()
        self.unlock_empty_run()
        self.locked = bool(self.db.execute("SELECT locked FROM jobs WHERE id=?", (self.job,)).fetchone()[0])
        self.refresh()
        self.status.set("已从当前任务删除这篇文献。")

    def refresh(self):
        counts = counts_for(self.db, self.job)
        total = sum(counts.values())
        done = sum(counts[k] for k in ("include", "exclude", "review"))
        self.summary.set(f"已完成 {done} / {total} 篇     ·     符合 {counts['include']}     待复核 {counts['review']}     不符合 {counts['exclude']}     请求失败 {counts['error']}")
        self.progress.configure(maximum=total or 1, value=done)
        self.render_table(counts)
        idle = not self.busy and not self.closing
        for b in (self.new_btn, self.manage_btn, self.add_btn):
            set_enabled(b, idle)
        self.tasks.configure(state="readonly" if idle else "disabled")
        self.key_box.configure(state="normal" if idle else "disabled")
        self.model_box.configure(state="normal" if idle and not self.locked else "disabled")
        for widget in (self.metrics, self.criteria):
            widget.configure(state="normal" if idle and not self.locked else "disabled")
        self.query.configure(state="normal" if idle else "disabled")
        set_enabled(self.query_btn, idle)
        set_enabled(self.run_btn, idle and counts["pending"]+counts["error"] > 0)
        set_enabled(self.pause_btn, self.busy == "screen" and not self.stop.is_set())
        set_enabled(self.export_btn, total > 0)

    def change_page(self, delta, reset=False):
        self.page = 0 if reset else max(0, self.page + delta)
        self.render_table(counts_for(self.db, self.job))

    def render_table(self, counts):
        status = next((k for k,v in LABELS.items() if v == self.filter.get()), None)
        clause, args = (" AND effective_status=?", (status,)) if status else ("", ())
        if self.star_only.get():
            clause += " AND starred=1"
            n = self.db.execute(f"SELECT count(*) FROM reviewed_papers WHERE job=?{clause}", (self.job, *args)).fetchone()[0]
        else:
            n = counts[status] if status else sum(counts.values())
        pages = max(1, (n+LIMIT-1)//LIMIT)
        self.page = min(self.page, pages-1)
        self.paging.set(f"{self.page+1} / {pages} 页")
        set_enabled(self.back, self.page > 0)
        set_enabled(self.forward, self.page+1 < pages)
        rows = self.db.execute(f"""SELECT id,starred,effective_status,manual_status,title,doi,uid,year,result,error
                               FROM reviewed_papers WHERE job=?{clause} ORDER BY id LIMIT ? OFFSET ?""",
                               (self.job, *args, LIMIT, self.page*LIMIT))
        old = set(self.tree.get_children())
        for index, r in enumerate(rows):
            iid = str(r["id"])
            state = r["effective_status"]
            vals = (LABELS[state] + ("（人工）" if r["manual_status"] else ""),
                    r["title"] or r["doi"] or r["uid"], r["year"],
                    r["error"] or json.loads(r["result"]).get("reason", ""))
            item = dict(text="⭐" if r["starred"] else "", image=self.star_icon if r["starred"] else "",
                        values=vals, tags=(state,))
            if iid in old:
                old.remove(iid)
                self.tree.item(iid, **item)
                self.tree.move(iid, "", index)
            else:
                self.tree.insert("", index, iid=iid, **item)
        if old:
            self.tree.delete(*old)

    def credentials(self, *, model=None, need_criteria=True):
        key = self.key.get().strip()
        model = (self.model.get() if model is None else model).strip()
        if not key or not model or not key.isascii() or any(c.isspace() for c in key):
            self.tabs.select(self.setup)
            self.key_box.focus_set()
            raise ValueError("请填写有效的 DeepSeek API Key 和模型名称。")
        if need_criteria and not self.criteria.get("1.0", "end-1c").strip():
            self.tabs.select(self.setup)
            self.criteria.focus_set()
            raise ValueError("请先填写文献筛选条件。")
        return key, model

    def launch_worker(self, mode, action):
        self.busy = mode
        self.stop.clear()
        self.refresh()
        def work():
            try:
                self.events.put(("finished", (mode, action(), None)))
            except Exception as exc:
                self.events.put(("finished", (mode, "", str(exc) or type(exc).__name__)))
        threading.Thread(target=work, daemon=True).start()

    def generate(self):
        try:
            key, model = self.credentials()
            self.save()
        except ValueError as exc:
            messagebox.showinfo("生成检索式", str(exc), parent=self.root)
            return
        criteria = self.criteria.get("1.0", "end-1c").strip()
        self.status.set("正在生成单行 WoS 检索式…")
        self.launch_worker("query", lambda: make_query(key, model, criteria, self.stop))

    def copy(self):
        value = self.query.get("1.0", "end-1c").strip()
        if value:
            self.root.clipboard_clear()
            self.root.clipboard_append(" ".join(value.split()))
            self.status.set("已复制单行检索式。")
        else:
            self.status.set("请先生成或输入 WoS 检索式。")

    def import_files(self):
        paths = filedialog.askopenfilenames(parent=self.root, title="选择含摘要的文献导出文件（可多选）",
                    filetypes=[("文献表格", "*.xlsx *.xls *.xlsm *.csv *.tsv *.txt *.cvs"),
                               ("Excel 工作簿", "*.xlsx *.xls *.xlsm"), ("文本表格", "*.csv *.tsv *.txt *.cvs"),
                               ("全部文件", "*.*")])
        if not paths:
            return
        total, problems = Counter(), []
        for path in paths:
            source = Path(path).name
            try:
                if Path(path).suffix.lower() in EXCEL_EXTENSIONS:
                    if source.startswith("~$"):
                        raise ValueError("这是 Excel 临时文件，请选择原始工作簿。")
                    with open_excel(path) as sheets:
                        if not sheets:
                            raise ValueError("没有可导入的可见工作表。")
                        for sheet in choose_sheets(self.root, source, list(sheets)):
                            try:
                                headers, rows = sheet_table(sheets[sheet]())
                                total.update(self.import_table(path, headers, rows, sheet))
                            except ValueError as exc:
                                problems.append(f"{source} / {sheet}：{exc}")
                else:
                    headers, rows = read_csv(path)
                    total.update(self.import_table(path, headers, rows))
            except (ValueError, OSError, sqlite3.Error) as exc:
                problems.append(f"{source}：{exc}")
        self.page = 0
        self.filter.set("全部")
        self.star_only.set(False)
        self.refresh()
        self.tabs.select(self.results)
        msg = f"新增 {total['added']} 篇，重复 {total['duplicates']} 条，补全 {total['updated']} 篇，缺少标识跳过 {total['skipped']} 条。"
        self.status.set(msg)
        if problems:
            messagebox.showwarning("导入报告", msg + "\n\n" + "\n".join(problems), parent=self.root)

    def import_table(self, path, headers, rows, sheet=None):
        mapping = match_headers(headers)
        if not has_required_headers(mapping):
            source = Path(path).name + (f" / {sheet}" if sheet else "")
            mapping = mapping_dialog(self.root, source, headers, mapping)
        if not mapping:
            return Counter()
        return import_rows(self.db, self.job, path, headers, rows, mapping, sheet=sheet)

    def start(self, paper=None):
        if self.busy or self.closing:
            return
        try:
            key, _ = self.credentials()
            self.save()
        except ValueError as exc:
            messagebox.showinfo("开始筛选", str(exc), parent=self.root)
            return
        with self.db:
            self.db.execute("UPDATE jobs SET locked=1 WHERE id=?", (self.job,))
        self.locked = True
        self.tabs.select(self.results)
        self.status.set("正在重新筛选选中的一篇文献。" if paper is not None else "正在逐篇筛选，每完成一篇即保存。")
        job = self.job
        self.launch_worker("screen", lambda: run_batch(self.path, job, key, self.stop,
                           lambda kind, value: self.events.put((kind, value)), only_paper=paper))

    def pause(self):
        self.stop.set()
        set_enabled(self.pause_btn, False)
        self.status.set("正在暂停，当前请求返回并保存后停止。")

    def pump(self):
        self.pump_timer = None
        redraw = False
        while True:
            try:
                kind, value = self.events.get_nowait()
            except queue.Empty:
                break
            if kind == "working":
                self.current_title.set("正在读取  " + value[:70])
            elif kind == "progress":
                if value in self.detail_windows:
                    self.detail_windows[value].refresh()
                redraw = True
            elif kind == "translated":
                paper, title, abstract, translated, error = value
                self.translating.discard(paper)
                if translated:
                    try:
                        if not save_translation(self.db, paper, title, abstract, translated):
                            error = "原文已更新，请按最新内容重新翻译。"
                    except sqlite3.Error as exc:
                        error = f"译文保存失败：{exc}"
                if paper in self.detail_windows:
                    self.detail_windows[paper].refresh(error)
            elif kind == "finished":
                mode, msg, error = value
                self.busy = ""
                self.current_title.set("")
                if mode == "screen":
                    self.unlock_empty_run()
                    self.locked = bool(self.db.execute("SELECT locked FROM jobs WHERE id=?", (self.job,)).fetchone()[0])
                if self.closing:
                    continue
                if error:
                    self.status.set(error)
                    messagebox.showwarning("操作未完成", error, parent=self.root)
                elif mode == "query":
                    self.query.configure(state="normal")
                    self.query.delete("1.0", "end")
                    self.query.insert("1.0", msg)
                    self.save()
                    self.status.set("检索式已生成，可编辑或复制到 WoS。")
                else:
                    self.status.set(msg)
                redraw = True
        if self.closing and not self.busy and not self.translating:
            self.shutdown()
            return
        if redraw:
            self.refresh()
        self.pump_timer = self.root.after(150, self.pump)

    def detail(self):
        selection = self.tree.selection()
        if not selection:
            return
        paper = int(selection[0])
        if paper not in self.detail_windows:
            self.detail_windows[paper] = PaperDetail(self, paper)
        win = self.detail_windows[paper]
        win.refresh()
        win.deiconify()
        win.lift()

    def translate(self, win):
        paper = win.paper
        if self.closing or paper in self.translating:
            return
        if self.db.execute("SELECT 1 FROM translations WHERE paper=?", (paper,)).fetchone():
            win.refresh()
            return
        row = self.db.execute("""SELECT p.title,p.abstract,p.job,j.model FROM papers p
            JOIN jobs j ON j.id=p.job WHERE p.id=?""", (paper,)).fetchone()
        try:
            key, model = self.credentials(model=None if row["job"] == self.job else row["model"], need_criteria=False)
        except ValueError:
            win.info.set("请在主窗口「筛选设置」填写 API Key 和模型，再点击翻译。")
            return
        title, abstract = row["title"], row["abstract"]
        self.translating.add(paper)
        win.refresh()

        def work():
            try:
                translated = translate_paper(key, model, title, abstract, self.translation_stop)
                result = (paper, title, abstract, translated, "")
            except Exception as exc:
                result = (paper, title, abstract, None, str(exc) or "翻译已取消。")
            self.events.put(("translated", result))
        threading.Thread(target=work, daemon=True).start()

    def export(self):
        self.save()
        name = self.db.execute("SELECT name FROM jobs WHERE id=?", (self.job,)).fetchone()[0]
        safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name)[:80]
        path = filedialog.asksaveasfilename(parent=self.root, defaultextension=".xlsx",
                filetypes=[("Excel 工作簿", "*.xlsx")], initialfile=safe_name + "_筛选结果.xlsx")
        if path:
            try:
                export_excel(path, self.path, self.job)
                self.status.set("已导出 " + path)
            except (OSError, ValueError, sqlite3.Error) as exc:
                messagebox.showerror("导出失败", f"请确认工作簿已关闭且目录可写。\n{exc}", parent=self.root)

    def close(self):
        if self.busy or self.translating:
            self.closing = True
            self.stop.set()
            self.translation_stop.set()
            self.refresh()
            self.status.set("正在等待当前请求结束并保存，随后自动退出。")
        else:
            self.shutdown()

    def shutdown(self):
        if self.pump_timer:
            self.root.after_cancel(self.pump_timer)
            self.pump_timer = None
        self.save()
        self.db.close()
        self.root.destroy()


def main():
    root = tk.Tk()
    base = Path(sys.executable if getattr(sys, "frozen", False) else __file__).resolve().parent
    directory = base / "任务数据"
    guard = None
    try:
        directory.mkdir(exist_ok=True)
        guard = (directory / "session.lock").open("a+b")
        guard.seek(0)
        if os.name == "nt":
            import msvcrt
            msvcrt.locking(guard.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(guard.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError as exc:
        messagebox.showerror("无法打开任务目录", f"请检查此目录是否可写，或是否已有一个摘录台窗口。\n{directory}\n{exc}", parent=root)
        root.destroy()
        return
    try:
        Desk(root, directory / "tasks.sqlite3")
        root.mainloop()
    finally:
        guard.close()


if __name__ == "__main__":
    main()
