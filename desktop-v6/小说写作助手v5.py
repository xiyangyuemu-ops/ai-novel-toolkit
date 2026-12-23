# -*- coding: utf-8 -*-
"""
小说写作助手 v5.0
运行环境：Windows 10 + Python 3.8 或以上，只用 Python 自带的库。

一个作品就是一个文件夹，不会被这个软件绑住：
  书名/
    book.json            卷章场景结构、大纲、资料库、灵感箱、字数统计
    manuscript/*.md      每个卷/章/场景的正文各一个纯文本文件
    backups/日期.zip      自动备份，每天一份，保留最近 30 份
把整个文件夹放进坚果云、OneDrive 等同步盘，就有了云端同步。
"""
import datetime
import json
import os
import re
import sys
import time
import uuid
import zipfile
from xml.sax.saxutils import escape
import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog

APP_NAME = "小说写作助手"
FONT_FAMILY = "Microsoft YaHei"
AUTOSAVE_MS = 60 * 1000
CONFIG_DIR = os.path.join(os.environ.get("APPDATA") or os.path.expanduser("~"), "NovelWriter")
CONFIG_FILE = os.path.join(CONFIG_DIR, "config.json")

TYPES = {"volume": "卷", "chapter": "章", "scene": "场景"}
CHILD_TYPE = {"volume": "chapter", "chapter": "scene", "scene": None}
WIKI_CATS = ["人物", "地点", "势力", "物品", "时间线"]
WIKI_TEMPLATES = {
    "人物": "别名/称呼：\n年龄：\n外貌：\n性格：\n背景：\n人物关系：\n首次出场：\n",
    "地点": "别名：\n所属：\n样子：\n发生过的事：\n",
    "势力": "别名：\n首领：\n成员：\n立场/目标：\n与其他势力关系：\n",
    "物品": "别名：\n持有者：\n外观：\n作用：\n来历：\n",
    "时间线": "时间：\n事件：\n涉及人物：\n对应章节：\n",
}


def count_words(text):
    """中文写作常用算法：不算空格和换行的字符数。"""
    return len(re.sub(r"\s", "", text))


def today():
    return datetime.date.today().isoformat()


def safe_name(name):
    return re.sub(r'[\\/:*?"<>|]', "_", name).strip() or "未命名小说"


def new_id():
    return uuid.uuid4().hex[:10]


def write_text(path, s):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8", newline="\n") as f:
        f.write(s)
    os.replace(tmp, path)


def read_text(path):
    try:
        with open(path, encoding="utf-8") as f:
            return f.read()
    except FileNotFoundError:
        return ""


def set_text(widget, s):
    state = str(widget.cget("state"))
    widget.configure(state="normal")
    widget.delete("1.0", "end")
    widget.insert("1.0", s)
    widget.edit_reset()
    widget.configure(state=state)


def load_config():
    try:
        with open(CONFIG_FILE, encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


# ---------------- Word 导出（不需要装任何库） ----------------
_BAD_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _docx_para(text, kind):
    rpr = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/>'
    if kind == "title":
        ppr = '<w:spacing w:before="2400" w:after="600"/><w:jc w:val="center"/>'
        rpr += '<w:b/><w:sz w:val="48"/>'
    elif kind == "h1":
        ppr = '<w:pageBreakBefore/><w:spacing w:before="1200" w:after="600"/><w:jc w:val="center"/>'
        rpr += '<w:b/><w:sz w:val="36"/>'
    elif kind == "h2":
        ppr = '<w:pageBreakBefore/><w:spacing w:after="360"/><w:jc w:val="center"/>'
        rpr += '<w:b/><w:sz w:val="30"/>'
    else:
        ppr = '<w:spacing w:line="400" w:lineRule="auto"/><w:ind w:firstLineChars="200" w:firstLine="480"/>'
        rpr += '<w:sz w:val="24"/>'
    t = escape(_BAD_XML.sub("", text))
    return (f'<w:p><w:pPr>{ppr}<w:rPr>{rpr}</w:rPr></w:pPr>'
            f'<w:r><w:rPr>{rpr}</w:rPr><w:t xml:space="preserve">{t}</w:t></w:r></w:p>')


def build_docx(path, blocks):
    """blocks: [(kind, text)]，kind 为 title / h1 / h2 / p"""
    body = "".join(_docx_para(t, k) for k, t in blocks)
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>'
           + body +
           '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
           '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/>'
           '</w:sectPr></w:body></w:document>')
    ctypes_xml = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                  '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                  '<Default Extension="xml" ContentType="application/xml"/>'
                  '<Override PartName="/word/document.xml" '
                  'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
                  '</Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/></Relationships>')
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ctypes_xml)
        z.writestr("_rels/.rels", rels)
        z.writestr("word/document.xml", doc)


def body_paragraphs(text):
    return [ln.strip() for ln in text.splitlines() if ln.strip()]


# ---------------- 资料库的一个分类 ----------------
class WikiTab:
    def __init__(self, app, parent, cat):
        self.app, self.cat, self.cur, self.visible = app, cat, None, []
        self.frame = ttk.Frame(parent)
        top = ttk.Frame(self.frame)
        top.pack(fill="x", padx=6, pady=(6, 2))
        ttk.Label(top, text="筛选：").pack(side="left")
        self.q = tk.StringVar()
        ttk.Entry(top, textvariable=self.q).pack(side="left", fill="x", expand=True)
        self.q.trace_add("write", lambda *a: self.refresh())
        self.lb = tk.Listbox(self.frame, height=9, font=(FONT_FAMILY, 11), exportselection=False,
                             activestyle="none", relief="flat")
        self.lb.pack(fill="x", padx=6, pady=2)
        self.lb.bind("<<ListboxSelect>>", self.on_select)
        bf = ttk.Frame(self.frame)
        bf.pack(fill="x", padx=6, pady=2)
        for i, (t, f) in enumerate((("新建", self.add), ("改名", self.rename), ("删除", self.delete),
                                    ("上移", lambda: self.move(-1)), ("下移", lambda: self.move(1)))):
            ttk.Button(bf, text=t, width=5, command=f).grid(row=0, column=i, padx=1)
        self.text = tk.Text(self.frame, wrap="char", font=(FONT_FAMILY, 11), undo=True, relief="flat",
                            padx=6, pady=6, state="disabled")
        self.text.pack(fill="both", expand=True, padx=6, pady=(4, 6))
        self.text.bind("<KeyRelease>", lambda e: self.app.mark_dirty())

    def entries(self):
        return self.app.wiki[self.cat]

    def index_of(self, eid):
        for i, en in enumerate(self.entries()):
            if en["id"] == eid:
                return i
        return None

    def refresh(self):
        q = self.q.get().strip()
        self.lb.delete(0, "end")
        self.visible = []
        for en in self.entries():
            if not q or q in en["name"] or q in en["text"]:
                self.visible.append(en["id"])
                self.lb.insert("end", en["name"])
        if self.cur in self.visible:
            i = self.visible.index(self.cur)
            self.lb.selection_set(i)
            self.lb.see(i)

    def sync(self):
        i = self.index_of(self.cur) if self.cur else None
        if i is not None:
            self.entries()[i]["text"] = self.text.get("1.0", "end-1c")

    def show(self, eid):
        self.sync()
        self.cur = eid
        i = self.index_of(eid) if eid else None
        if i is None:
            self.cur = None
            self.text.configure(state="normal")
            set_text(self.text, "")
            self.text.configure(state="disabled")
        else:
            self.text.configure(state="normal")
            set_text(self.text, self.entries()[i]["text"])
        self.refresh()

    def on_select(self, e=None):
        sel = self.lb.curselection()
        if sel and self.visible[sel[0]] != self.cur:
            self.show(self.visible[sel[0]])

    def add(self):
        name = simpledialog.askstring(APP_NAME, f"新{self.cat}的名字：", parent=self.app.root)
        if not name or not name.strip():
            return
        self.sync()
        eid = new_id()
        self.entries().append({"id": eid, "name": name.strip(), "text": WIKI_TEMPLATES[self.cat]})
        self.q.set("")
        self.show(eid)
        self.text.focus_set()
        self.app.mark_dirty()

    def rename(self):
        i = self.index_of(self.cur) if self.cur else None
        if i is None:
            return
        en = self.entries()[i]
        name = simpledialog.askstring(APP_NAME, "名字：", initialvalue=en["name"], parent=self.app.root)
        if name and name.strip():
            en["name"] = name.strip()
            self.refresh()
            self.app.mark_dirty()

    def delete(self):
        i = self.index_of(self.cur) if self.cur else None
        if i is None:
            return
        if not messagebox.askyesno(APP_NAME, f"确定删除「{self.entries()[i]['name']}」吗？"):
            return
        del self.entries()[i]
        self.cur = None
        self.show(None)
        self.app.mark_dirty()

    def move(self, d):
        if self.q.get().strip():
            messagebox.showinfo(APP_NAME, "先清空筛选，再调整顺序。")
            return
        i = self.index_of(self.cur) if self.cur else None
        if i is None or not 0 <= i + d < len(self.entries()):
            return
        self.sync()
        es = self.entries()
        es[i], es[i + d] = es[i + d], es[i]
        self.refresh()
        self.app.mark_dirty()


class App:
    def __init__(self, root):
        self.root = root
        cfg = load_config()
        self.font_size = int(cfg.get("font_size", 15))
        self.dark = bool(cfg.get("dark", False))
        self.path = None
        self.dirty = False
        self._loading = False
        self._status_job = None
        self._drag = None
        self._last_backup = 0
        self.find_win = None
        self.gs_win = None
        self.focus_mode = False
        self.totals = {}
        self.reset_state()
        self.build_ui()
        self.apply_theme()
        self.new_project_state("未命名小说")
        start = sys.argv[1] if len(sys.argv) > 1 else cfg.get("last")
        if start and os.path.isfile(os.path.join(start, "book.json")):
            self.open_folder(start)
        self.root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(AUTOSAVE_MS, self.autosave)

    def reset_state(self):
        self.meta = {"title": "未命名小说", "daily_goal": 2000, "stats": {}}
        self.nodes, self.bodies, self.wc = {}, {}, {}
        self.wiki = {c: [] for c in WIKI_CATS}
        self.inbox = ""
        self.changed_bodies, self.deleted = set(), set()
        self.cur = None
        self.mode = "body"

    # ---------------- 界面 ----------------
    def build_ui(self):
        self.root.geometry("1360x840")
        self.root.minsize(1000, 600)
        mb = tk.Menu(self.root)
        fm = tk.Menu(mb, tearoff=0)
        fm.add_command(label="新建作品", command=self.cmd_new, accelerator="Ctrl+N")
        fm.add_command(label="打开作品文件夹…", command=self.cmd_open, accelerator="Ctrl+O")
        fm.add_command(label="保存", command=self.cmd_save, accelerator="Ctrl+S")
        fm.add_command(label="另存到新文件夹…", command=self.cmd_save_as)
        fm.add_command(label="导入 v1 旧项目（.json）…", command=self.cmd_import_v1)
        fm.add_separator()
        fm.add_command(label="导出正文为 Word…", command=lambda: self.cmd_export("docx"))
        fm.add_command(label="导出正文为 TXT…", command=lambda: self.cmd_export("txt"))
        fm.add_command(label="导出正文为 Markdown…", command=lambda: self.cmd_export("md"))
        fm.add_command(label="导出大纲为 Markdown…", command=lambda: self.cmd_export("outline"))
        fm.add_separator()
        fm.add_command(label="打开作品所在文件夹", command=self.cmd_show_folder)
        fm.add_command(label="退出", command=self.on_close)
        mb.add_cascade(label="文件", menu=fm)
        em = tk.Menu(mb, tearoff=0)
        em.add_command(label="本节查找 / 替换", command=self.cmd_find, accelerator="Ctrl+F")
        em.add_command(label="全书搜索", command=self.cmd_global_search, accelerator="Ctrl+Shift+F")
        em.add_command(label="查资料（先选中一个名字）", command=self.lookup, accelerator="F2")
        em.add_separator()
        em.add_command(label="修改书名…", command=self.cmd_rename_book)
        em.add_command(label="设置每日目标字数…", command=self.cmd_goal)
        mb.add_cascade(label="编辑", menu=em)
        vm = tk.Menu(mb, tearoff=0)
        vm.add_command(label="正文 / 大纲 切换", command=self.toggle_mode, accelerator="Ctrl+E")
        vm.add_command(label="专注模式 开/关", command=self.toggle_focus, accelerator="F11")
        vm.add_command(label="放大字号", command=lambda: self.zoom(1), accelerator="Ctrl+=")
        vm.add_command(label="缩小字号", command=lambda: self.zoom(-1), accelerator="Ctrl+-")
        vm.add_command(label="夜间模式 开/关", command=self.toggle_dark)
        mb.add_cascade(label="视图", menu=vm)
        tm = tk.Menu(mb, tearoff=0)
        tm.add_command(label="起名器（人名 / 地名 / 宗门 / 圣地 / 法宝…）", command=lambda: NameWindow(self))
        tm.add_command(label="地图生成器", command=lambda: MapWindow(self))
        tm.add_command(label="拆书", command=lambda: ChaiShuWindow(self))
        mb.add_cascade(label="工具", menu=tm)
        hm = tk.Menu(mb, tearoff=0)
        hm.add_command(label="使用说明", command=self.cmd_help)
        mb.add_cascade(label="帮助", menu=hm)
        self.root.config(menu=mb)

        self.status = tk.StringVar()
        ttk.Label(self.root, textvariable=self.status, anchor="w", relief="sunken",
                  padding=(8, 3)).pack(fill="x", side="bottom")
        self.pw = ttk.PanedWindow(self.root, orient="horizontal")
        self.pw.pack(fill="both", expand=True)

        # 左：卷 / 章 / 场景
        self.left = ttk.Frame(self.pw, width=260)
        ttk.Label(self.left, text="目录（可拖动排序，右键更多）", font=(FONT_FAMILY, 10, "bold")).pack(anchor="w", padx=6, pady=(6, 2))
        self.tree = ttk.Treeview(self.left, columns=("wc",), show="tree", selectmode="browse")
        self.tree.column("#0", width=180, stretch=True)
        self.tree.column("wc", width=64, anchor="e", stretch=False)
        self.tree.pack(fill="both", expand=True, padx=6)
        self.tree.bind("<<TreeviewSelect>>", self.on_tree_select)
        self.tree.bind("<ButtonPress-1>", self.on_drag_start, add="+")
        self.tree.bind("<B1-Motion>", self.on_drag_motion, add="+")
        self.tree.bind("<ButtonRelease-1>", self.on_drag_end, add="+")
        self.tree.bind("<Button-3>", self.on_tree_menu)
        self.tree.bind("<F2>", lambda e: self.rename_node())
        self.tree.bind("<Delete>", lambda e: self.del_node())
        bf = ttk.Frame(self.left)
        bf.pack(fill="x", padx=6, pady=6)
        btns = (("+卷", lambda: self.add_node("volume")), ("+章", lambda: self.add_node("chapter")),
                ("+场景", lambda: self.add_node("scene")), ("改名", self.rename_node),
                ("删除", self.del_node), ("上移", lambda: self.move_node(-1)), ("下移", lambda: self.move_node(1)))
        for i, (t, f) in enumerate(btns):
            ttk.Button(bf, text=t, width=5, command=f).grid(row=i // 4, column=i % 4, padx=1, pady=1, sticky="ew")
        self.tree_menu = tk.Menu(self.root, tearoff=0)
        for t, f in (("新建卷", lambda: self.add_node("volume")), ("新建章", lambda: self.add_node("chapter")),
                     ("新建场景", lambda: self.add_node("scene")), (None, None), ("改名", self.rename_node),
                     ("上移", lambda: self.move_node(-1)), ("下移", lambda: self.move_node(1)), (None, None),
                     ("删除", self.del_node)):
            if t:
                self.tree_menu.add_command(label=t, command=f)
            else:
                self.tree_menu.add_separator()
        self.pw.add(self.left, weight=0)

        # 中：正文 / 大纲
        mid = ttk.Frame(self.pw)
        top = ttk.Frame(mid)
        top.pack(fill="x", padx=10, pady=(6, 2))
        self.path_var = tk.StringVar()
        ttk.Label(top, textvariable=self.path_var, font=(FONT_FAMILY, 12, "bold")).pack(side="left")
        self.mode_var = tk.StringVar(value="body")
        ttk.Radiobutton(top, text="大纲", value="outline", variable=self.mode_var, command=self.on_mode,
                        style="Toolbutton").pack(side="right")
        ttk.Radiobutton(top, text="正文", value="body", variable=self.mode_var, command=self.on_mode,
                        style="Toolbutton").pack(side="right", padx=2)
        tf = ttk.Frame(mid)
        tf.pack(fill="both", expand=True, padx=6)
        self.editor = tk.Text(tf, wrap="char", undo=True, maxundo=-1, font=(FONT_FAMILY, self.font_size),
                              padx=32, pady=20, spacing2=6, spacing3=12, relief="flat", borderwidth=0)
        sb = ttk.Scrollbar(tf, command=self.editor.yview)
        self.editor.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.editor.pack(side="left", fill="both", expand=True)
        self.editor.bind("<<Modified>>", self.on_modified)
        self.editor.bind("<Button-3>", self.on_editor_menu)
        self.editor_menu = tk.Menu(self.root, tearoff=0)
        self.editor_menu.add_command(label="查资料（F2）", command=self.lookup)
        self.editor_menu.add_command(label="全书搜索选中的词", command=self.search_selection)
        self.editor_menu.add_separator()
        for t, ev in (("剪切", "<<Cut>>"), ("复制", "<<Copy>>"), ("粘贴", "<<Paste>>")):
            self.editor_menu.add_command(label=t, command=lambda ev=ev: self.editor.event_generate(ev))
        self.pw.add(mid, weight=1)

        # 右：资料库 + 灵感箱
        self.right = ttk.Notebook(self.pw, width=330)
        self.wiki_tabs = []
        for cat in WIKI_CATS:
            tab = WikiTab(self, self.right, cat)
            self.right.add(tab.frame, text=cat)
            self.wiki_tabs.append(tab)
        f = ttk.Frame(self.right)
        ttk.Label(f, text="随手记：对白、桥段、零散想法").pack(anchor="w", padx=6, pady=4)
        self.inbox_text = tk.Text(f, wrap="char", font=(FONT_FAMILY, 11), undo=True, relief="flat", padx=6, pady=6)
        self.inbox_text.pack(fill="both", expand=True, padx=6)
        self.inbox_text.bind("<KeyRelease>", lambda e: self.mark_dirty())
        ttk.Button(f, text="把选中的内容归档到当前章节的大纲", command=self.archive_inbox).pack(fill="x", padx=6, pady=6)
        self.right.add(f, text="灵感箱")
        self.pw.add(self.right, weight=0)

        shortcuts = {
            "<Control-s>": self.cmd_save, "<Control-o>": self.cmd_open, "<Control-n>": self.cmd_new,
            "<Control-f>": self.cmd_find, "<Control-Shift-F>": self.cmd_global_search,
            "<Control-e>": self.toggle_mode, "<F2>": self.lookup, "<F11>": self.toggle_focus,
            "<Control-equal>": lambda: self.zoom(1), "<Control-minus>": lambda: self.zoom(-1),
        }
        texts = [self.editor, self.inbox_text] + [t.text for t in self.wiki_tabs]
        for key, fn in shortcuts.items():
            handler = (lambda f: (lambda e: (f(), "break")[1]))(fn)
            for w in texts:
                w.bind(key, handler)
            self.root.bind_all(key, handler)
        self.root.bind_all("<Escape>", lambda e: self.focus_mode and self.toggle_focus())

    def apply_theme(self):
        if self.dark:
            bg, fg, ins, sel, pane = "#1e1f22", "#d8d8d8", "#ffffff", "#3a5a80", "#26282c"
        else:
            bg, fg, ins, sel, pane = "#fbfaf6", "#222222", "#000000", "#bcd4f0", "#ffffff"
        texts = [self.editor, self.inbox_text] + [t.text for t in self.wiki_tabs]
        for w in texts:
            w.configure(bg=bg, fg=fg, insertbackground=ins, selectbackground=sel,
                        inactiveselectbackground=sel, selectforeground=fg)
        for t in self.wiki_tabs:
            t.lb.configure(bg=pane, fg=fg, selectbackground=sel, selectforeground=fg)
        st = ttk.Style()
        st.configure("Treeview", background=pane, fieldbackground=pane, foreground=fg,
                     rowheight=28, font=(FONT_FAMILY, 10))
        st.map("Treeview", background=[("selected", sel)], foreground=[("selected", fg)])
        self.tree.tag_configure("volume", font=(FONT_FAMILY, 10, "bold"))
        self.tree.tag_configure("scene", foreground="#8a8a8a" if not self.dark else "#9aa0a6")

    # ---------------- 数据 <-> 界面 ----------------
    def populate(self, items, parent="", folder=None):
        for it in items:
            nid = it.get("id") or new_id()
            typ = it.get("type") if it.get("type") in TYPES else "chapter"
            self.nodes[nid] = {"type": typ, "title": it.get("title") or TYPES[typ], "outline": it.get("outline", "")}
            if "body" in it:
                self.bodies[nid] = it["body"]
                self.changed_bodies.add(nid)
            elif folder:
                self.bodies[nid] = read_text(os.path.join(folder, "manuscript", nid + ".md"))
            else:
                self.bodies[nid] = ""
                self.changed_bodies.add(nid)
            self.wc[nid] = count_words(self.bodies[nid])
            self.tree.insert(parent, "end", iid=nid, text=self.nodes[nid]["title"], values=("0",),
                             tags=(typ,), open=True)
            self.populate(it.get("children", []), nid, folder)

    def tree_to_data(self, parent=""):
        out = []
        for nid in self.tree.get_children(parent):
            n = self.nodes[nid]
            out.append({"id": nid, "type": n["type"], "title": n["title"], "outline": n["outline"],
                        "children": self.tree_to_data(nid)})
        return out

    def walk(self, parent=""):
        for nid in self.tree.get_children(parent):
            yield nid
            yield from self.walk(nid)

    def first_node(self):
        allids = list(self.walk())
        for nid in allids:
            if self.nodes[nid]["type"] == "chapter":
                return nid
        return allids[0] if allids else None

    def after_load(self):
        self._loading = True
        self.cur = None
        self.mode = "body"
        self.mode_var.set("body")
        for tab in self.wiki_tabs:
            tab.cur = None
            tab.q.set("")
            tab.show(None)
        set_text(self.inbox_text, self.inbox)
        self.load_node(self.first_node())
        self._loading = False
        self.update_title()
        self.update_status()

    def new_project_state(self, title):
        self.tree.delete(*self.tree.get_children())
        self.reset_state()
        self.meta["title"] = title
        self.path = None
        self.populate([{"type": "volume", "title": "第一卷", "children": [{"type": "chapter", "title": "第1章"}]}])
        self.dirty = False
        self.after_load()

    def sync_editor(self):
        if self.cur is None or self.cur not in self.nodes:
            return
        t = self.editor.get("1.0", "end-1c")
        if self.mode == "body":
            if self.bodies.get(self.cur) != t:
                self.bodies[self.cur] = t
                self.changed_bodies.add(self.cur)
        else:
            self.nodes[self.cur]["outline"] = t

    def sync_all(self):
        self.sync_editor()
        for tab in self.wiki_tabs:
            tab.sync()
        self.inbox = self.inbox_text.get("1.0", "end-1c")

    def node_path(self, nid):
        parts = []
        while nid:
            parts.append(self.nodes[nid]["title"])
            nid = self.tree.parent(nid)
        return " › ".join(reversed(parts))

    def load_node(self, nid):
        self.cur = nid
        was = self._loading
        self._loading = True
        text = self.bodies.get(nid, "") if self.mode == "body" else self.nodes[nid]["outline"]
        set_text(self.editor, text)
        self.editor.edit_modified(False)
        self._loading = was
        if self.tree.selection() != (nid,):
            self.tree.selection_set(nid)
        self.tree.see(nid)
        self.path_var.set(self.node_path(nid) + ("　·　大纲" if self.mode == "outline" else ""))
        self.editor.mark_set("insert", "end-1c")
        self.editor.see("insert")
        self.update_status()

    def on_tree_select(self, e=None):
        sel = self.tree.selection()
        if sel and sel[0] != self.cur:
            self.sync_editor()
            self.load_node(sel[0])

    def on_mode(self):
        new = self.mode_var.get()
        if new == self.mode:
            return
        self.sync_editor()
        self.mode = new
        if self.cur is None or self.cur not in self.nodes:
            return
        self.load_node(self.cur)
        self.editor.focus_set()

    def toggle_mode(self):
        self.mode_var.set("outline" if self.mode == "body" else "body")
        self.on_mode()

    def update_title(self):
        star = "*" if self.dirty else ""
        where = self.path or "还没保存到文件夹"
        self.root.title(f"{star}{self.meta['title']}  -  {APP_NAME}    [{where}]")

    def mark_dirty(self):
        if self._loading:
            return
        if not self.dirty:
            self.dirty = True
            self.update_title()
        if self._status_job:
            self.root.after_cancel(self._status_job)
        self._status_job = self.root.after(400, self.update_status)

    def on_modified(self, e=None):
        if self.editor.edit_modified():
            self.editor.edit_modified(False)
            self.mark_dirty()

    def tree_counts(self):
        totals = {}

        def rec(item):
            s = self.wc.get(item, 0) + sum(rec(c) for c in self.tree.get_children(item))
            totals[item] = s
            v = f"{s:,}"
            if self.tree.set(item, "wc") != v:
                self.tree.set(item, "wc", v)
            return s
        total = sum(rec(i) for i in self.tree.get_children(""))
        self.totals = totals
        return total

    def update_status(self):
        self._status_job = None
        if self.cur in self.nodes and self.mode == "body":
            self.wc[self.cur] = count_words(self.editor.get("1.0", "end-1c"))
        total = self.tree_counts()
        stats = self.meta.setdefault("stats", {})
        t = today()
        if t not in stats:
            stats[t] = total
        written = total - stats[t]
        goal = self.meta.get("daily_goal", 2000)
        done = "  ✓ 达标" if goal and written >= goal else ""
        chapters = sum(1 for n in self.nodes.values() if n["type"] == "chapter")
        cur = f"当前{TYPES[self.nodes[self.cur]['type']]} {self.totals.get(self.cur, 0):,} 字" if self.cur in self.nodes else ""
        saved = "有修改未保存" if self.dirty else "已保存"
        self.status.set(f"{cur}   |   全书 {total:,} 字 · {chapters} 章   |   "
                        f"今日已写 {written:,} / 目标 {goal:,} 字{done}   |   {saved}")

    # ---------------- 目录操作 ----------------
    def ancestor_of_type(self, nid, typ):
        while nid:
            if self.nodes[nid]["type"] == typ:
                return nid
            nid = self.tree.parent(nid)
        return None

    def add_node(self, typ):
        cur = self.cur
        if typ == "volume":
            parent, ref = "", self.ancestor_of_type(cur, "volume")
            default = f"第{sum(1 for n in self.nodes.values() if n['type'] == 'volume') + 1}卷"
        elif typ == "chapter":
            parent = self.ancestor_of_type(cur, "volume") or ""
            ref = self.ancestor_of_type(cur, "chapter")
            default = f"第{sum(1 for n in self.nodes.values() if n['type'] == 'chapter') + 1}章"
        else:
            parent = self.ancestor_of_type(cur, "chapter")
            if not parent:
                messagebox.showinfo(APP_NAME, "请先在左边选中一章，场景会加在这一章下面。")
                return
            ref = self.ancestor_of_type(cur, "scene")
            default = f"场景{len(self.tree.get_children(parent)) + 1}"
        title = simpledialog.askstring(APP_NAME, f"新{TYPES[typ]}的标题：", initialvalue=default, parent=self.root)
        if not title or not title.strip():
            return
        idx = self.tree.index(ref) + 1 if ref and self.tree.parent(ref) == parent else "end"
        self.sync_editor()
        nid = new_id()
        self.nodes[nid] = {"type": typ, "title": title.strip(), "outline": ""}
        self.bodies[nid] = ""
        self.wc[nid] = 0
        self.changed_bodies.add(nid)
        self.tree.insert(parent, idx, iid=nid, text=title.strip(), values=("0",), tags=(typ,), open=True)
        if parent:
            self.tree.item(parent, open=True)
        self.load_node(nid)
        self.editor.focus_set()
        self.mark_dirty()

    def rename_node(self):
        if not self.cur:
            return
        n = self.nodes[self.cur]
        t = simpledialog.askstring(APP_NAME, f"{TYPES[n['type']]}的标题：", initialvalue=n["title"], parent=self.root)
        if t and t.strip():
            n["title"] = t.strip()
            self.tree.item(self.cur, text=n["title"])
            self.path_var.set(self.node_path(self.cur))
            self.mark_dirty()

    def descendants(self, nid):
        out = []
        for c in self.tree.get_children(nid):
            out.append(c)
            out += self.descendants(c)
        return out

    def del_node(self):
        nid = self.cur
        if not nid:
            return
        self.sync_editor()
        n, desc = self.nodes[nid], self.descendants(nid)
        msg = f"确定删除{TYPES[n['type']]}「{n['title']}」吗？"
        if desc:
            msg += f"\n它下面的 {len(desc)} 个章节/场景也会一起删除。"
        msg += f"\n共 {self.totals.get(nid, 0):,} 字。（自动备份里还能找回）"
        if not messagebox.askyesno(APP_NAME, msg):
            return
        nxt = self.tree.prev(nid) or self.tree.next(nid) or self.tree.parent(nid)
        for x in [nid] + desc:
            self.nodes.pop(x, None)
            self.bodies.pop(x, None)
            self.wc.pop(x, None)
            self.changed_bodies.discard(x)
            self.deleted.add(x)
        self.cur = None
        self.tree.delete(nid)
        if not self.tree.get_children(""):
            self.populate([{"type": "chapter", "title": "第1章"}])
        self.load_node(nxt if nxt in self.nodes else self.first_node())
        self.mark_dirty()

    def move_node(self, d):
        nid = self.cur
        if not nid:
            return
        parent = self.tree.parent(nid)
        sib = self.tree.prev(nid) if d < 0 else self.tree.next(nid)
        if not sib:
            return
        self.tree.detach(nid)
        self.tree.move(nid, parent, self.tree.index(sib) + (0 if d < 0 else 1))
        self.tree.selection_set(nid)
        self.tree.see(nid)
        self.mark_dirty()

    def on_tree_menu(self, e):
        item = self.tree.identify_row(e.y)
        if item:
            self.tree.selection_set(item)
            self.on_tree_select()
        self.tree_menu.tk_popup(e.x_root, e.y_root)

    def on_drag_start(self, e):
        self._drag = self.tree.identify_row(e.y) or None
        self._drag_moved = False

    def on_drag_motion(self, e):
        if self._drag:
            self._drag_moved = True
            self.tree.configure(cursor="hand2")

    def on_drag_end(self, e):
        src, self._drag = self._drag, None
        self.tree.configure(cursor="")
        if not src or not getattr(self, "_drag_moved", False):
            return
        tgt = self.tree.identify_row(e.y)
        if not tgt or tgt == src or src in self.nodes and tgt in self.descendants(src):
            return
        st, tt = self.nodes[src]["type"], self.nodes[tgt]["type"]
        if st == tt:
            parent = self.tree.parent(tgt)
            bbox = self.tree.bbox(tgt)
            after = bool(bbox) and e.y > bbox[1] + bbox[3] / 2
            self.tree.detach(src)
            self.tree.move(src, parent, self.tree.index(tgt) + (1 if after else 0))
        elif CHILD_TYPE[tt] == st:
            self.tree.move(src, tgt, "end")
            self.tree.item(tgt, open=True)
        else:
            return
        self.tree.selection_set(src)
        self.tree.see(src)
        self.mark_dirty()

    # ---------------- 资料库查阅 / 灵感箱 ----------------
    def selected_text(self):
        try:
            return self.editor.get("sel.first", "sel.last").strip()
        except tk.TclError:
            return ""

    def lookup(self):
        q = self.selected_text()
        if not q:
            messagebox.showinfo(APP_NAME, "先在正文里选中一个名字（人名、地名、势力、物品），再按 F2。")
            return
        best = None
        for tab in self.wiki_tabs:
            tab.sync()
            for en in self.wiki[tab.cat]:
                name = en["name"]
                alias = " ".join(ln for ln in en["text"].splitlines()[:3] if ln.startswith("别名"))
                if name == q:
                    score = 0
                elif q in name or name in q or q in alias:
                    score = 1
                else:
                    continue
                if best is None or score < best[0]:
                    best = (score, tab, en["id"])
        if best:
            _, tab, eid = best
            self.right.select(tab.frame)
            tab.q.set("")
            tab.show(eid)
        elif messagebox.askyesno(APP_NAME, f"资料库里还没有「{q}」。\n要在全书里搜索它吗？"):
            self.cmd_global_search(q)

    def search_selection(self):
        self.cmd_global_search(self.selected_text())

    def archive_inbox(self):
        try:
            first, last = self.inbox_text.index("sel.first"), self.inbox_text.index("sel.last")
        except tk.TclError:
            messagebox.showinfo(APP_NAME, "先在灵感箱里选中一段文字。")
            return
        piece = self.inbox_text.get(first, last).strip()
        if not piece or not self.cur:
            return
        self.sync_editor()
        o = self.nodes[self.cur]["outline"]
        self.nodes[self.cur]["outline"] = (o.rstrip() + "\n\n" if o.strip() else "") + piece + "\n"
        if self.mode == "outline":
            self.load_node(self.cur)
        self.mark_dirty()
        if messagebox.askyesno(APP_NAME, f"已放进「{self.nodes[self.cur]['title']}」的大纲。\n要从灵感箱里删掉这段吗？"):
            self.inbox_text.delete(first, last)

    # ---------------- 本节查找替换 ----------------
    def cmd_find(self):
        if self.find_win is not None and self.find_win.winfo_exists():
            self.find_win.lift()
            self.find_entry.focus_set()
            return
        w = tk.Toplevel(self.root)
        w.title("查找 / 替换（当前这一节）")
        w.transient(self.root)
        w.resizable(False, False)
        self.find_win = w
        ttk.Label(w, text="查找：").grid(row=0, column=0, padx=6, pady=6, sticky="e")
        self.find_var = tk.StringVar(value=self.selected_text())
        self.find_entry = ttk.Entry(w, textvariable=self.find_var, width=30)
        self.find_entry.grid(row=0, column=1, padx=6, pady=6)
        ttk.Label(w, text="替换为：").grid(row=1, column=0, padx=6, pady=6, sticky="e")
        self.repl_var = tk.StringVar()
        ttk.Entry(w, textvariable=self.repl_var, width=30).grid(row=1, column=1, padx=6, pady=6)
        bf = ttk.Frame(w)
        bf.grid(row=2, column=0, columnspan=2, pady=(0, 8))
        ttk.Button(bf, text="查找下一个", command=self.find_next).pack(side="left", padx=3)
        ttk.Button(bf, text="替换", command=self.replace_one).pack(side="left", padx=3)
        ttk.Button(bf, text="全部替换", command=self.replace_all).pack(side="left", padx=3)
        self.find_entry.bind("<Return>", lambda e: self.find_next())
        self.find_entry.focus_set()

    def highlight(self, pos, length):
        end = f"{pos}+{length}c"
        self.editor.tag_remove("sel", "1.0", "end")
        self.editor.tag_add("sel", pos, end)
        self.editor.mark_set("insert", end)
        self.editor.see(pos)

    def find_next(self):
        s = self.find_var.get()
        if not s:
            return
        pos = self.editor.search(s, "insert", stopindex="end") or self.editor.search(s, "1.0", stopindex="end")
        if not pos:
            messagebox.showinfo(APP_NAME, "这一节里没有找到。", parent=self.find_win)
            return
        self.highlight(pos, len(s))

    def replace_one(self):
        s, r = self.find_var.get(), self.repl_var.get()
        if not s:
            return
        try:
            first, last = self.editor.index("sel.first"), self.editor.index("sel.last")
            if self.editor.get(first, last) == s:
                self.editor.delete(first, last)
                self.editor.insert(first, r)
                self.editor.mark_set("insert", f"{first}+{len(r)}c")
        except tk.TclError:
            pass
        self.find_next()

    def replace_all(self):
        s, r = self.find_var.get(), self.repl_var.get()
        if not s:
            return
        text = self.editor.get("1.0", "end-1c")
        n = text.count(s)
        if n == 0:
            messagebox.showinfo(APP_NAME, "这一节里没有找到。", parent=self.find_win)
            return
        if not messagebox.askyesno(APP_NAME, f"这一节共 {n} 处，全部替换吗？（可以 Ctrl+Z 撤销）", parent=self.find_win):
            return
        self.editor.edit_separator()
        self.editor.delete("1.0", "end")
        self.editor.insert("1.0", text.replace(s, r))
        self.editor.edit_separator()

    # ---------------- 全书搜索 ----------------
    def cmd_global_search(self, query=None):
        if self.gs_win is None or not self.gs_win.winfo_exists():
            w = tk.Toplevel(self.root)
            w.title("全书搜索：正文、大纲、资料库、灵感箱")
            w.geometry("720x460")
            w.transient(self.root)
            self.gs_win = w
            top = ttk.Frame(w)
            top.pack(fill="x", padx=8, pady=8)
            self.gs_var = tk.StringVar()
            self.gs_entry = ttk.Entry(top, textvariable=self.gs_var)
            self.gs_entry.pack(side="left", fill="x", expand=True)
            ttk.Button(top, text="搜索", command=self.run_global_search).pack(side="left", padx=4)
            self.gs_info = tk.StringVar(value="输入角色名、关键词，回车搜索；双击结果跳过去。")
            ttk.Label(w, textvariable=self.gs_info).pack(anchor="w", padx=8)
            self.gs_list = tk.Listbox(w, font=(FONT_FAMILY, 10), activestyle="none")
            self.gs_list.pack(fill="both", expand=True, padx=8, pady=8)
            self.gs_entry.bind("<Return>", lambda e: self.run_global_search())
            self.gs_list.bind("<Double-Button-1>", lambda e: self.gs_jump())
            self.gs_list.bind("<Return>", lambda e: self.gs_jump())
        self.gs_win.lift()
        if query:
            self.gs_var.set(query)
            self.run_global_search()
        self.gs_entry.focus_set()

    def run_global_search(self):
        q = self.gs_var.get().strip()
        self.gs_list.delete(0, "end")
        self.gs_results = []
        if not q:
            return
        self.sync_all()

        def scan(text, label, make):
            start = 0
            while len(self.gs_results) < 1000:
                i = text.find(q, start)
                if i < 0:
                    break
                snip = text[max(0, i - 18):i + len(q) + 18].replace("\n", " ")
                self.gs_results.append(make(i))
                self.gs_list.insert("end", f"{label}：…{snip}…")
                start = i + len(q)

        for nid in self.walk():
            path = self.node_path(nid)
            scan(self.bodies.get(nid, ""), f"[正文] {path}", lambda i, nid=nid: ("node", nid, "body", i))
            scan(self.nodes[nid]["outline"], f"[大纲] {path}", lambda i, nid=nid: ("node", nid, "outline", i))
        for cat in WIKI_CATS:
            for en in self.wiki[cat]:
                if q in en["name"] or q in en["text"]:
                    self.gs_results.append(("wiki", cat, en["id"]))
                    self.gs_list.insert("end", f"[资料·{cat}] {en['name']}")
        scan(self.inbox, "[灵感箱]", lambda i: ("inbox", i))
        n = len(self.gs_results)
        self.gs_info.set(f"「{q}」找到 {n} 处" + ("（只显示前 1000 处）" if n >= 1000 else "") + "，双击跳过去。")

    def gs_jump(self):
        sel = self.gs_list.curselection()
        if not sel:
            return
        r = self.gs_results[sel[0]]
        q = self.gs_var.get().strip()
        if r[0] == "node":
            _, nid, field, i = r
            if nid not in self.nodes:
                return
            self.sync_editor()
            self.mode = field
            self.mode_var.set(field)
            self.load_node(nid)
            self.highlight(f"1.0+{i}c", len(q))
            self.editor.focus_set()
        elif r[0] == "wiki":
            tab = self.wiki_tabs[WIKI_CATS.index(r[1])]
            self.right.select(tab.frame)
            tab.q.set("")
            tab.show(r[2])
        else:
            self.right.select(self.right.tabs()[-1])
            pos = f"1.0+{r[1]}c"
            self.inbox_text.tag_remove("sel", "1.0", "end")
            self.inbox_text.tag_add("sel", pos, f"{pos}+{len(q)}c")
            self.inbox_text.see(pos)

    # ---------------- 文件 ----------------
    def confirm_discard(self):
        if not self.dirty:
            return True
        if self.path:
            return self.save_to(self.path)
        r = messagebox.askyesnocancel(APP_NAME, "这部作品还没保存过，要先保存吗？")
        if r is None:
            return False
        return self.cmd_save() if r else True

    def cmd_new(self):
        if not self.confirm_discard():
            return
        t = simpledialog.askstring(APP_NAME, "书名：", initialvalue="未命名小说", parent=self.root)
        if t is None:
            return
        self.new_project_state(t.strip() or "未命名小说")
        self.cmd_save()

    def cmd_open(self):
        if not self.confirm_discard():
            return
        d = filedialog.askdirectory(title="选择作品文件夹（里面有 book.json）")
        if d:
            self.open_folder(d)

    def open_folder(self, folder):
        folder = os.path.normpath(folder)
        try:
            with open(os.path.join(folder, "book.json"), encoding="utf-8") as f:
                d = json.load(f)
        except FileNotFoundError:
            messagebox.showerror(APP_NAME, "这个文件夹里没有 book.json，不是本软件的作品文件夹。")
            return
        except Exception as ex:
            messagebox.showerror(APP_NAME, f"打开失败：{ex}")
            return
        self.tree.delete(*self.tree.get_children())
        self.reset_state()
        self.meta = {"title": d.get("title", "未命名小说"), "daily_goal": d.get("daily_goal", 2000),
                     "stats": d.get("stats", {})}
        for cat in WIKI_CATS:
            self.wiki[cat] = [{"id": e.get("id") or new_id(), "name": e.get("name", "无名"), "text": e.get("text", "")}
                              for e in d.get("wiki", {}).get(cat, [])]
        self.inbox = d.get("inbox", "")
        self.populate(d.get("tree", []), "", folder)
        if not self.nodes:
            self.populate([{"type": "chapter", "title": "第1章"}])
        self.changed_bodies.clear()
        self.path = folder
        self.dirty = False
        self.after_load()
        self.save_config()

    def cmd_import_v1(self):
        if not self.confirm_discard():
            return
        p = filedialog.askopenfilename(title="选择 v1 的项目文件", filetypes=[("v1 项目", "*.json")])
        if not p:
            return
        try:
            with open(p, encoding="utf-8") as f:
                d = json.load(f)
            chapters = [{"type": "chapter", "title": c.get("title", "无题"), "body": c.get("content", ""),
                         "outline": c.get("notes", "")} for c in d.get("chapters", [])]
        except Exception as ex:
            messagebox.showerror(APP_NAME, f"导入失败：{ex}")
            return
        self.new_project_state(d.get("title", "未命名小说"))
        self.tree.delete(*self.tree.get_children())
        self.nodes, self.bodies, self.wc = {}, {}, {}
        self.populate([{"type": "volume", "title": "第一卷", "children": chapters}])
        self.wiki["人物"] = [{"id": new_id(), "name": c.get("name", "无名"), "text": c.get("desc", "")}
                           for c in d.get("characters", [])]
        if d.get("world"):
            self.inbox = "【世界观 / 设定（从 v1 导入）】\n" + d["world"]
        self.meta["daily_goal"] = d.get("daily_goal", 2000)
        self.after_load()
        self.dirty = True
        messagebox.showinfo(APP_NAME, "导入好了，接下来选个地方保存成新的作品文件夹。")
        self.cmd_save()

    def cmd_save(self):
        if self.path:
            return self.save_to(self.path)
        return self.cmd_save_as()

    def cmd_save_as(self):
        parent = filedialog.askdirectory(title="选择保存位置（会在这里新建一个以书名命名的文件夹）")
        if not parent:
            return False
        base = os.path.join(parent, safe_name(self.meta["title"]))
        folder, n = base, 2
        while os.path.exists(folder):
            folder = f"{base} ({n})"
            n += 1
        os.makedirs(folder)
        return self.save_to(folder)

    def save_to(self, folder, quiet=False):
        self.sync_all()
        try:
            ms = os.path.join(folder, "manuscript")
            os.makedirs(ms, exist_ok=True)
            todo = set(self.nodes) if folder != self.path else (self.changed_bodies & set(self.nodes))
            for nid in todo:
                write_text(os.path.join(ms, nid + ".md"), self.bodies.get(nid, ""))
            if folder == self.path:
                for nid in self.deleted:
                    p = os.path.join(ms, nid + ".md")
                    if os.path.exists(p):
                        os.remove(p)
            data = {"app": APP_NAME, "format": 2, "title": self.meta["title"],
                    "daily_goal": self.meta.get("daily_goal", 2000), "stats": self.meta.get("stats", {}),
                    "tree": self.tree_to_data(), "wiki": self.wiki, "inbox": self.inbox, "ext": self.ext}
            write_text(os.path.join(folder, "book.json"), json.dumps(data, ensure_ascii=False, indent=1))
        except Exception as ex:
            if quiet:
                self.status.set(f"自动保存失败：{ex}")
            else:
                messagebox.showerror(APP_NAME, f"保存失败：{ex}")
            return False
        self.path = folder
        self.changed_bodies.clear()
        self.deleted.clear()
        self.dirty = False
        self.backup(folder)
        self.update_title()
        self.update_status()
        self.save_config()
        return True

    def backup(self, folder):
        if time.time() - self._last_backup < 600:
            return
        try:
            bdir = os.path.join(folder, "backups")
            os.makedirs(bdir, exist_ok=True)
            zp = os.path.join(bdir, today() + ".zip")
            with zipfile.ZipFile(zp + ".tmp", "w", zipfile.ZIP_DEFLATED) as z:
                z.write(os.path.join(folder, "book.json"), "book.json")
                ms = os.path.join(folder, "manuscript")
                for fn in os.listdir(ms):
                    if fn.endswith(".md"):
                        z.write(os.path.join(ms, fn), "manuscript/" + fn)
            os.replace(zp + ".tmp", zp)
            for old in sorted(f for f in os.listdir(bdir) if f.endswith(".zip"))[:-30]:
                os.remove(os.path.join(bdir, old))
            self._last_backup = time.time()
        except Exception as ex:
            self.status.set(f"备份失败：{ex}")

    def autosave(self):
        if self.dirty and self.path:
            self.save_to(self.path, quiet=True)
        self.root.after(AUTOSAVE_MS, self.autosave)

    def cmd_show_folder(self):
        if self.path and hasattr(os, "startfile"):
            os.startfile(self.path)
        elif not self.path:
            messagebox.showinfo(APP_NAME, "还没保存过，先按 Ctrl+S。")

    def save_config(self):
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump({"last": self.path, "font_size": self.font_size, "dark": self.dark}, f, ensure_ascii=False)
        except Exception:
            pass

    # ---------------- 导出 ----------------
    def cmd_export(self, kind):
        self.sync_all()
        ext = {"docx": ".docx", "txt": ".txt", "md": ".md", "outline": ".md"}[kind]
        name = safe_name(self.meta["title"]) + ("-大纲" if kind == "outline" else "") + ext
        p = filedialog.asksaveasfilename(title="导出", defaultextension=ext, initialfile=name,
                                         filetypes=[("文件", "*" + ext)])
        if not p:
            return
        try:
            export_book(p, kind, self.meta["title"], self.tree_to_data(), self.bodies)
        except Exception as ex:
            messagebox.showerror(APP_NAME, f"导出失败：{ex}")
            return
        messagebox.showinfo(APP_NAME, f"已导出：\n{p}")

    # ---------------- 其他 ----------------
    def cmd_rename_book(self):
        t = simpledialog.askstring(APP_NAME, "书名：", initialvalue=self.meta["title"], parent=self.root)
        if t and t.strip():
            self.meta["title"] = t.strip()
            self.mark_dirty()
            self.update_title()

    def cmd_goal(self):
        g = simpledialog.askinteger(APP_NAME, "每天目标写多少字？", initialvalue=self.meta.get("daily_goal", 2000),
                                    minvalue=0, maxvalue=100000, parent=self.root)
        if g is not None:
            self.meta["daily_goal"] = g
            self.mark_dirty()

    def zoom(self, d):
        self.font_size = max(9, min(40, self.font_size + d))
        self.editor.configure(font=(FONT_FAMILY, self.font_size))
        self.save_config()

    def toggle_dark(self):
        self.dark = not self.dark
        self.apply_theme()
        self.save_config()

    def toggle_focus(self):
        self.focus_mode = not self.focus_mode
        if self.focus_mode:
            self.pw.forget(self.left)
            self.pw.forget(self.right)
        else:
            self.pw.insert(0, self.left, weight=0)
            self.pw.add(self.right, weight=0)
        self.root.attributes("-fullscreen", self.focus_mode)
        self.editor.focus_set()

    def on_editor_menu(self, e):
        self.editor_menu.tk_popup(e.x_root, e.y_root)

    def cmd_help(self):
        messagebox.showinfo(APP_NAME, HELP_TEXT)

    def on_close(self):
        if not self.confirm_discard():
            return
        self.save_config()
        self.root.destroy()


# =====================================================================
#  生成器：起名 / 地图 / 拆书（纯逻辑部分）
#  做法参考了 GitHub 上的开源项目：玄鉴（ZergSu01/xuanjian）、
#  random_chinese_fantasy_names、书析 booklab 等：本地词库 + 组合规则，
#  不联网、不调用 AI。词库为本软件自己整理。
# =====================================================================
import base64
import collections
import math
import random

SUR_COMMON = list("王李张刘陈杨黄赵吴周徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾萧田董袁潘蒋蔡余杜叶程苏魏吕丁沈姚卢姜崔钟谭陆汪范金石廖贾夏韦方白邹孟熊秦邱江尹薛段雷侯龙史陶黎贺顾毛郝邵万钱严武戴莫孔向汤")
SUR_ELEGANT = list("沈顾陆萧苏谢温叶林楚白云宁裴容晏柳凌秦燕卫薛江祁季闻傅霍墨洛君纪商姬聂谈池阮岑")
COMPOUND = ["欧阳", "上官", "慕容", "司马", "诸葛", "东方", "南宫", "西门", "独孤", "令狐", "皇甫", "尉迟",
            "公孙", "轩辕", "长孙", "宇文", "夏侯", "端木", "百里", "钟离", "司徒", "澹台", "太史", "闻人", "赫连", "拓跋"]
GIVEN = {
    "现代": {"男": "浩宇轩涵俊杰博文明辉磊鹏飞斌超伟健峰勇军志晨阳睿哲思远嘉铭泽航毅凯",
             "女": "欣怡雨涵萱诗琪雅婷佳慧敏静丽娜晓雪婧妍琳瑶悦婉清颖蕾倩芸露"},
    "古风": {"男": "砚尘恒墨珩渊澈景舟晏衍昭临川逸之辞行修谨鹤卿琛谦朔寒骁弈允策",
             "女": "绾宁婉昭卿芷鸢若蘅黛岚璃汐霜玥锦瑟歌烟晚棠凝蓁妤姝絮"},
    "仙侠": {"男": "玄霄凌云寒尘逸辰苍渊夜冥极阳陵鸿空羽墨剑风雷星烬昊溟",
             "女": "清霜月璃瑶紫灵雪烟芊梦蝶青鸾漪纤凝冰素绫湘"},
}
IMAGERY = {
    "仙侠": ["太虚", "紫霄", "青云", "九霄", "玄天", "凌霄", "昆仑", "蓬莱", "瑶池", "天衍", "太初", "无极", "碧落",
           "星河", "云梦", "归元", "上清", "玉虚", "天机", "万象", "乾元", "灵犀", "琉璃", "鸿蒙", "混元", "长生",
           "逍遥", "缥缈", "浮光", "揽月", "紫微", "天罡", "流云", "落星", "玄冥", "听雪"],
    "魔道": ["血煞", "幽冥", "九幽", "噬魂", "天魔", "阴罗", "修罗", "黄泉", "万骨", "赤炎", "夜冥", "葬天", "焚寂",
           "无间", "鬼渊", "寂灭", "炼狱", "冥河", "血月", "断魂", "玄阴", "尸陀", "七煞", "百鬼"],
    "佛门": ["般若", "菩提", "金刚", "须弥", "大悲", "明镜", "无相", "梵音", "莲华", "普渡", "空寂", "净土",
           "伽蓝", "慈航", "舍利", "大日", "妙法", "天龙"],
    "江湖": ["青石", "落霞", "断崖", "寒江", "听雨", "苍梧", "赤水", "黑风", "白鹿", "飞云", "铁剑", "秋水", "临安",
           "长河", "孤烟", "烟雨", "枫林", "雁回", "风陵", "沧浪", "雪岭", "松涛", "金沙", "碧水", "红叶", "望月",
           "铁马", "龙门", "卧龙", "白帝"],
}
STYLE_KEY = {"古风": "江湖", "现代": "江湖"}
PLACE_SUFFIX = list("城镇村关渡府州郡山峰岭谷崖原湖泽江河岛林漠川坡湾")
TOWN_SUFFIX = list("城镇关府渡集堡")
REGION = ["大陆", "神洲", "洲", "域", "界", "荒原", "古地", "天域"]
SECT_SUFFIX = {
    "仙侠": ["宗", "门", "阁", "宫", "剑宗", "道宗", "天宗", "仙门", "道院", "剑阁"],
    "魔道": ["魔宗", "魔教", "血宗", "殿", "宫", "门", "魔门", "鬼宗"],
    "佛门": ["寺", "禅院", "禅宗", "庵", "佛国"],
    "江湖": ["派", "帮", "山庄", "镖局", "楼", "盟", "剑派", "世家", "堂", "会"],
}
HOLY_SUFFIX = ["圣地", "神庭", "仙庭", "天宫", "圣山", "神朝", "古教", "道统", "圣城", "古族"]
REALM_SUFFIX = ["秘境", "洞天", "福地", "古墟", "遗迹", "禁地", "幻境", "秘地", "古战场", "葬地", "灵渊", "天坑"]
WEAPON_MID = ["镇魂", "斩仙", "戮神", "照妖", "吞天", "锁龙", "定海", "破军", "归元", "诛邪", "焚天", "摄魂",
              "噬灵", "落星", "化血", "翻天", "缚龙", "斩月", "惊鸿", "碎星", "裂空", "封神"]
MATERIAL = ["玄铁", "寒玉", "紫金", "赤铜", "星陨", "龙骨", "凤羽", "冰魄", "雷木", "乌金", "青铜", "白玉"]
WEAPON = ["剑", "刀", "钟", "鼎", "印", "塔", "镜", "珠", "扇", "幡", "伞", "琴", "弓", "枪", "葫芦", "铃", "环",
          "尺", "笔", "莲台", "如意", "戟", "鞭", "旗", "令", "甲", "簪", "笛", "棍", "锤", "梭", "瓶"]
SKILL_SUFFIX = ["真经", "心经", "神功", "剑诀", "剑典", "宝典", "秘录", "刀法", "神拳", "掌", "指", "身法", "步",
                "诀", "大法", "锻体术", "炼神诀", "道经", "遁法", "神通"]
PILL_PREFIX = ["九转", "凝元", "筑基", "洗髓", "回春", "破境", "养魂", "聚灵", "化神", "驻颜", "还魂", "培元",
               "清心", "护脉", "造化", "玄阳", "冰心", "龙虎", "太乙", "紫府", "通玄", "续骨"]
PILL_SUFFIX = ["丹", "丸", "散", "灵液", "宝丹", "神丹", "玉露"]
DAO_A, DAO_B = list("玄清太云紫青灵无明天元玉虚冲守静"), list("阳虚机真微一尘霄和鹤松冥渊玑素谷")
DAO_SUFFIX = {"男": ["真人", "道人", "上人", "散人", "子", "道长", "老祖", "仙尊", "天师", "居士"],
              "女": ["仙子", "真人", "散人", "仙姑", "元君", "师太"]}
FO_A, FO_B = list("了空慧玄悟净觉明圆智法真"), list("尘心空远寂明海禅善因悲光")
FO_SUFFIX = ["大师", "禅师", "尊者", "和尚", "神僧"]
MO_SUFFIX = {"男": ["老魔", "魔君", "魔尊", "老怪", "鬼王", "血尊"], "女": ["魔女", "妖姬", "魔后", "鬼母"]}


class NameGen:
    CATS = ["人名", "道号/法号", "地名", "大陆/地域", "宗门势力", "圣地", "秘境洞天", "法宝兵器", "功法秘籍", "丹药"]
    STYLES = ["不限", "仙侠", "古风", "江湖", "魔道", "佛门", "现代"]
    WIKI_OF = {"人名": "人物", "道号/法号": "人物", "地名": "地点", "大陆/地域": "地点", "秘境洞天": "地点",
               "宗门势力": "势力", "圣地": "势力", "法宝兵器": "物品", "功法秘籍": "物品", "丹药": "物品"}

    def __init__(self, seed=None):
        self.rng = random.Random(seed)
        self.recent = collections.deque(maxlen=300)

    def img(self, st, keyword=""):
        if keyword:
            return keyword
        return self.rng.choice(IMAGERY[STYLE_KEY.get(st, st)])

    def person(self, st, g, surname, keyword):
        r = self.rng
        if surname:
            sur = surname
        elif st in ("古风", "仙侠") and r.random() < 0.15:
            sur = r.choice(COMPOUND)
        elif st in ("古风", "仙侠", "江湖", "魔道"):
            sur = r.choice(SUR_ELEGANT if r.random() < 0.6 else SUR_COMMON)
        else:
            sur = r.choice(SUR_COMMON)
        key = {"现代": "现代", "仙侠": "仙侠", "魔道": "仙侠"}.get(st, "古风")
        pool = GIVEN[key][g]
        chars = [r.choice(pool) for _ in range(1 if r.random() < 0.28 else 2)]
        if keyword:
            if len(chars) == 1 or r.random() < 0.5:
                chars[-1] = keyword
            else:
                chars[0] = keyword
        return sur + "".join(chars)

    def one(self, cat, style="不限", gender="不限", surname="", keyword=""):
        r = self.rng
        st = style if style != "不限" else r.choice(["仙侠", "古风", "江湖", "魔道", "佛门"])
        g = gender if gender in ("男", "女") else r.choice(["男", "女"])
        sk = STYLE_KEY.get(st, st)
        if cat == "人名":
            return self.person(st, g, surname, keyword)
        if cat == "道号/法号":
            if sk == "佛门":
                return (keyword or r.choice(FO_A) + r.choice(FO_B)) + r.choice(FO_SUFFIX)
            if sk == "魔道":
                return (keyword or r.choice(IMAGERY["魔道"])) + r.choice(MO_SUFFIX[g])
            return (keyword or r.choice(DAO_A) + r.choice(DAO_B)) + r.choice(DAO_SUFFIX[g])
        if cat == "地名":
            base = self.img(st, keyword)
            if not keyword and len(base) == 2 and r.random() < 0.15:
                base = base[0]
            return base + r.choice(PLACE_SUFFIX)
        if cat == "大陆/地域":
            if not keyword and r.random() < 0.35:
                return r.choice("东西南北中") + r.choice("荒寒炎玄灵苍天胜牛") + r.choice(["洲", "域", "原", "漠"])
            return self.img(st, keyword) + r.choice(REGION)
        if cat == "宗门势力":
            return self.img(st, keyword) + r.choice(SECT_SUFFIX[sk])
        if cat == "圣地":
            return self.img(st if sk != "江湖" else "仙侠", keyword) + r.choice(HOLY_SUFFIX)
        if cat == "秘境洞天":
            return self.img(st, keyword) + r.choice(REALM_SUFFIX)
        if cat == "法宝兵器":
            w = r.choice(WEAPON)
            p = r.random()
            if keyword:
                return keyword + (r.choice(WEAPON_MID) if p < 0.4 else "") + w
            if p < 0.3:
                return r.choice(WEAPON_MID) + w
            if p < 0.6:
                return self.img(st) + w
            if p < 0.8:
                return self.img(st) + r.choice(WEAPON_MID) + w
            return r.choice(MATERIAL) + r.choice(WEAPON_MID) + w
        if cat == "功法秘籍":
            return self.img(st, keyword) + r.choice(SKILL_SUFFIX)
        if cat == "丹药":
            return (keyword or r.choice(PILL_PREFIX)) + r.choice(PILL_SUFFIX)
        return ""

    def batch(self, cat, n=10, **kw):
        out, tries, kwd = [], 0, kw.get("keyword", "")
        while len(out) < n and tries < n * 80:
            tries += 1
            s = self.one(cat, **kw)
            plain = s.replace(kwd, "") if kwd else s
            if not s or s in out or s in self.recent or len(set(plain)) != len(plain):
                continue
            out.append(s)
        self.recent.extend(out)
        return out


# ---------------- 地图 ----------------
def make_world(w, h, seed, mode="大陆", n_towns=14, n_sects=5, n_realms=3):
    rng = random.Random(seed)
    octaves = [(4, 1.0), (8, 0.5), (16, 0.25), (32, 0.12), (64, 0.06)]
    layers = []
    for c, a in octaves:
        gw, gh = c + 2, int(c * h / w) + 3
        layers.append(([[rng.random() for _ in range(gw)] for _ in range(gh)], a, c))
    norm = sum(a for _, a in octaves)
    fall = {"大陆": 0.75, "群岛": 0.3, "双大陆": 0.75}.get(mode, 0.75)
    raw = []
    for y in range(h):
        row = []
        for x in range(w):
            v = 0.0
            for grid, a, c in layers:
                fx, fy = x / w * c, y / w * c
                ix, iy = int(fx), int(fy)
                tx, ty = fx - ix, fy - iy
                tx, ty = tx * tx * (3 - 2 * tx), ty * ty * (3 - 2 * ty)
                g0, g1 = grid[iy], grid[iy + 1]
                v += a * ((g0[ix] * (1 - tx) + g0[ix + 1] * tx) * (1 - ty) + (g1[ix] * (1 - tx) + g1[ix + 1] * tx) * ty)
            v /= norm
            dx, dy = (x / w - 0.5) * 2, (y / h - 0.5) * 2
            if mode == "双大陆":
                dx = (abs(dx) - 0.5) * 2
            v -= fall * (dx * dx + dy * dy) / 2
            row.append(v)
        raw.append(row)
    flat = sorted(v for row in raw for v in row)
    land = {"大陆": 0.42, "群岛": 0.30, "双大陆": 0.40}.get(mode, 0.42)
    sea = flat[int(len(flat) * (1 - land))]
    lo, hi = flat[0], flat[-1]
    E = [[(v - sea) / (hi - sea) if v >= sea else (v - sea) / (sea - lo) for v in row] for row in raw]

    rivers = []
    springs = [(x, y) for y in range(h) for x in range(w) if E[y][x] > 0.55]
    rng.shuffle(springs)
    for sx, sy in springs[: max(4, w // 25)]:
        path, x, y, seen = [(sx, sy)], sx, sy, {(sx, sy)}
        for _ in range(w * 2):
            best = None
            for ddx in (-1, 0, 1):
                for ddy in (-1, 0, 1):
                    nx, ny = x + ddx, y + ddy
                    if (ddx or ddy) and 0 <= nx < w and 0 <= ny < h and (nx, ny) not in seen:
                        if best is None or E[ny][nx] < E[best[1]][best[0]]:
                            best = (nx, ny)
            if best is None or E[best[1]][best[0]] > E[y][x] + 0.002:
                break
            x, y = best
            seen.add(best)
            path.append(best)
            if E[y][x] < 0:
                break
        if len(path) > 10 and E[y][x] < 0:
            rivers.append(path)

    def spots(cond, count, mind):
        cand = [(x, y) for y in range(4, h - 4) for x in range(6, w - 6) if cond(E[y][x])]
        rng.shuffle(cand)
        out = []
        for p in cand:
            if all((p[0] - q[0]) ** 2 + (p[1] - q[1]) ** 2 >= mind * mind for q in out):
                out.append(p)
                if len(out) >= count:
                    break
        return out

    towns = spots(lambda e: 0.02 < e < 0.4, n_towns, w // 11)
    sects = spots(lambda e: e > 0.5, n_sects, w // 8)
    realms = spots(lambda e: 0.1 < e < 0.7, n_realms, w // 6)
    return {"w": w, "h": h, "E": E, "rivers": rivers, "towns": towns, "sects": sects, "realms": realms}


def terrain_color(e):
    if e < -0.55:
        return "#1d4a73"
    if e < -0.2:
        return "#2b679c"
    if e < 0:
        return "#4f93c4"
    if e < 0.04:
        return "#e6d6a3"
    if e < 0.28:
        return "#a5c97f"
    if e < 0.5:
        return "#6aa457"
    if e < 0.7:
        return "#9b8a63"
    if e < 0.88:
        return "#7a6b58"
    return "#f1f1ee"


def name_world(world, gen, style):
    world["names"] = {
        "region": gen.one("大陆/地域", style=style),
        "towns": list(dict.fromkeys(gen.img(style if style != "现代" else "江湖") + gen.rng.choice(TOWN_SUFFIX)
                                    for _ in range(len(world["towns"]) * 3)))[:len(world["towns"])],
        "sects": gen.batch("宗门势力", len(world["sects"]), style=style) if world["sects"] else [],
        "realms": gen.batch("秘境洞天", len(world["realms"]), style=style) if world["realms"] else [],
    }


def world_svg(world, png_bytes, scale):
    W, H = world["w"] * scale, world["h"] * scale
    b64 = base64.b64encode(png_bytes).decode("ascii")
    parts = [f'<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" width="{W}" height="{H}" '
             f'viewBox="0 0 {W} {H}" font-family="Microsoft YaHei, SimHei, sans-serif">',
             f'<image width="{W}" height="{H}" xlink:href="data:image/png;base64,{b64}"/>']
    for path in world["rivers"]:
        pts = " ".join(f"{x * scale + scale / 2:.0f},{y * scale + scale / 2:.0f}" for x, y in path)
        parts.append(f'<polyline points="{pts}" fill="none" stroke="#3a7fc0" stroke-width="2" stroke-linejoin="round"/>')
    halo = 'paint-order="stroke" stroke="#ffffff" stroke-width="3"'
    n = world["names"]
    for (x, y), nm in zip(world["towns"], n["towns"]):
        cx, cy = x * scale, y * scale
        parts.append(f'<circle cx="{cx}" cy="{cy}" r="4" fill="#c0392b" stroke="#fff"/>')
        parts.append(f'<text x="{cx}" y="{cy - 8}" font-size="13" text-anchor="middle" fill="#222" {halo}>{escape(nm)}</text>')
    for (x, y), nm in zip(world["sects"], n["sects"]):
        cx, cy = x * scale, y * scale
        parts.append(f'<polygon points="{cx},{cy - 7} {cx - 6},{cy + 5} {cx + 6},{cy + 5}" fill="#6c3483" stroke="#fff"/>')
        parts.append(f'<text x="{cx}" y="{cy - 10}" font-size="14" font-weight="bold" text-anchor="middle" fill="#4a235a" {halo}>{escape(nm)}</text>')
    for (x, y), nm in zip(world["realms"], n["realms"]):
        cx, cy = x * scale, y * scale
        parts.append(f'<text x="{cx}" y="{cy + 5}" font-size="16" text-anchor="middle" fill="#b9770e">✦</text>')
        parts.append(f'<text x="{cx}" y="{cy - 9}" font-size="13" font-style="italic" text-anchor="middle" fill="#7e5109" {halo}>{escape(nm)}</text>')
    parts.append(f'<text x="{W / 2}" y="44" font-size="30" font-weight="bold" letter-spacing="8" text-anchor="middle" '
                 f'fill="#3b2f1e" paint-order="stroke" stroke="#fff" stroke-width="5">{escape(n["region"])}</text>')
    parts.append("</svg>")
    return "\n".join(parts)


# ---------------- 拆书 ----------------
CH_RE = re.compile(r"^[ \t\u3000]*((?:第[0-9０-９零一二三四五六七八九十百千万两〇]+[章回节卷集部][^\n]{0,40})"
                   r"|(?:序章|楔子|引子|序言|尾声|后记|番外)[^\n]{0,40})[ \t\u3000]*$", re.M)
DIALOG_RE = re.compile(r"[“「『]([^”」』]*)[”」』]")
STOP = set("的了是不在一他她它我你这那着和说道也就都有人么什个们来去上下到没看自己地得过中大小时会要可而与之为以其将还"
           "又只被把让给对从向便却已很如此些何吗呢吧啊呀哦嗯但若所并即虽等能才再更最然后前里外头声出起开见知想心手"
           "面眼间两三些点子样很多少好些只把")


def read_any(path):
    raw = open(path, "rb").read()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16")
    for enc in ("utf-8-sig", "gb18030", "big5"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            pass
    return raw.decode("utf-8", "replace")


def split_chapters(text):
    ms = list(CH_RE.finditer(text))
    if not ms:
        return [("全文", text)]
    out = []
    if count_words(text[:ms[0].start()]) > 50:
        out.append(("（开头）", text[:ms[0].start()]))
    for i, m in enumerate(ms):
        end = ms[i + 1].start() if i + 1 < len(ms) else len(text)
        body = text[m.end():end]
        if count_words(body) == 0 and re.search(r"[卷集部]", m.group(1)[:8]):
            continue
        out.append((m.group(1).strip(), body))
    return out


def chapter_stats(body):
    words = count_words(body)
    dlg = sum(count_words(s) for s in DIALOG_RE.findall(body))
    return {"words": words, "dialog": dlg, "paras": len(body_paragraphs(body))}


def top_terms(text, n=40):
    c2, c3 = collections.Counter(), collections.Counter()
    for seg in re.findall(r"[\u4e00-\u9fff]+", text):
        L = len(seg)
        for i in range(L - 1):
            a, b = seg[i], seg[i + 1]
            if a in STOP or b in STOP:
                continue
            c2[a + b] += 1
            if i + 2 < L and seg[i + 2] not in STOP:
                c3[seg[i:i + 3]] += 1
    res, covered = [], set()
    for t, c in c3.most_common(150):
        if c >= 5 and c >= 0.6 * max(c2[t[:2]], c2[t[1:]]):
            res.append((t, c))
            covered.update((t[:2], t[1:]))
    for t, c in c2.most_common(300):
        if t not in covered and c >= 5:
            res.append((t, c))
    res.sort(key=lambda x: -x[1])
    return res[:n]


def add_to_wiki(app, cat, name, text):
    if any(e["name"] == name for e in app.wiki[cat]):
        return False
    app.wiki[cat].append({"id": new_id(), "name": name, "text": text})
    tab = app.wiki_tabs[WIKI_CATS.index(cat)]
    tab.refresh()
    app.mark_dirty()
    return True


# ---------------- 起名器 ----------------
class NameWindow:
    def __init__(self, app):
        self.app, self.gen = app, NameGen()
        w = self.win = tk.Toplevel(app.root)
        w.title("起名器：人名 · 地名 · 宗门 · 圣地 · 秘境 · 法宝 · 功法 · 丹药")
        w.geometry("620x560")
        w.transient(app.root)
        f = ttk.Frame(w, padding=8)
        f.pack(fill="x")
        self.cat = tk.StringVar(value="人名")
        self.style = tk.StringVar(value="不限")
        self.gender = tk.StringVar(value="不限")
        self.surname = tk.StringVar()
        self.keyword = tk.StringVar()
        rows = (("类别", ttk.Combobox(f, textvariable=self.cat, values=NameGen.CATS, state="readonly", width=12)),
                ("风格", ttk.Combobox(f, textvariable=self.style, values=NameGen.STYLES, state="readonly", width=12)),
                ("性别", ttk.Combobox(f, textvariable=self.gender, values=["不限", "男", "女"], state="readonly", width=12)),
                ("指定姓氏", ttk.Entry(f, textvariable=self.surname, width=14)),
                ("关键字", ttk.Entry(f, textvariable=self.keyword, width=14)))
        for i, (label, widget) in enumerate(rows):
            ttk.Label(f, text=label + "：").grid(row=i // 2, column=(i % 2) * 2, sticky="e", padx=4, pady=3)
            widget.grid(row=i // 2, column=(i % 2) * 2 + 1, sticky="w", padx=4, pady=3)
        ttk.Label(f, text="（关键字会用在名字里，比如“雪”“龙”；姓氏只对人名有效）", foreground="#888").grid(
            row=3, column=0, columnspan=4, sticky="w", padx=4)
        bf = ttk.Frame(w, padding=(8, 0))
        bf.pack(fill="x")
        ttk.Button(bf, text="生成 10 个", command=self.generate).pack(side="left")
        ttk.Button(bf, text="复制选中", command=self.copy).pack(side="left", padx=4)
        ttk.Button(bf, text="加入资料库", command=self.to_wiki).pack(side="left")
        ttk.Button(bf, text="放进灵感箱", command=self.to_inbox).pack(side="left", padx=4)
        self.lb = tk.Listbox(w, font=(FONT_FAMILY, 15), selectmode="extended", activestyle="none")
        self.lb.pack(fill="both", expand=True, padx=8, pady=8)
        self.lb.bind("<Double-Button-1>", lambda e: self.copy())
        self.info = tk.StringVar(value="选好条件点「生成」；可以按住 Ctrl 多选，双击复制。")
        ttk.Label(w, textvariable=self.info).pack(anchor="w", padx=8, pady=(0, 8))
        w.bind("<Return>", lambda e: self.generate())
        self.generate()

    def generate(self):
        kw = re.sub(r"[\s\W]", "", self.keyword.get())[:4]
        names = self.gen.batch(self.cat.get(), 10, style=self.style.get(), gender=self.gender.get(),
                               surname=re.sub(r"[\s\W]", "", self.surname.get())[:2], keyword=kw)
        self.lb.delete(0, "end")
        for n in names:
            self.lb.insert("end", n)
        self.info.set(f"生成了 {len(names)} 个。" + ("条件太窄，换个关键字或风格试试。" if len(names) < 10 else ""))

    def picked(self):
        sel = self.lb.curselection()
        return [self.lb.get(i) for i in sel]

    def copy(self):
        names = self.picked()
        if names:
            self.win.clipboard_clear()
            self.win.clipboard_append("\n".join(names))
            self.info.set(f"已复制：{'、'.join(names)}")

    def to_wiki(self):
        names = self.picked()
        if not names:
            self.info.set("先选中要加入的名字。")
            return
        cat = NameGen.WIKI_OF[self.cat.get()]
        added = [n for n in names if add_to_wiki(self.app, cat, n, f"类型：{self.cat.get()}\n" + WIKI_TEMPLATES[cat])]
        self.info.set(f"已加入资料库「{cat}」：{'、'.join(added) or '（都已经有了）'}")

    def to_inbox(self):
        names = self.picked()
        if names:
            self.app.inbox_text.insert("end", f"\n【{self.cat.get()}备选】" + "、".join(names) + "\n")
            self.app.mark_dirty()
            self.info.set("已放进灵感箱。")


# ---------------- 地图 ----------------
class MapWindow:
    GW, GH, SCALE = 240, 160, 4

    def __init__(self, app):
        self.app, self.gen = app, NameGen()
        w = self.win = tk.Toplevel(app.root)
        w.title("地图生成器")
        w.transient(app.root)
        f = ttk.Frame(w, padding=6)
        f.pack(fill="x")
        self.mode = tk.StringVar(value="大陆")
        self.style = tk.StringVar(value="仙侠")
        self.seed = tk.StringVar(value=str(random.randint(1, 999999)))
        ttk.Label(f, text="地形：").pack(side="left")
        ttk.Combobox(f, textvariable=self.mode, values=["大陆", "双大陆", "群岛"], state="readonly", width=7).pack(side="left")
        ttk.Label(f, text="  起名风格：").pack(side="left")
        ttk.Combobox(f, textvariable=self.style, values=NameGen.STYLES[1:], state="readonly", width=6).pack(side="left")
        ttk.Label(f, text="  编号：").pack(side="left")
        ttk.Entry(f, textvariable=self.seed, width=8).pack(side="left")
        ttk.Button(f, text="随机新地图", command=self.new_random).pack(side="left", padx=4)
        ttk.Button(f, text="按编号生成", command=self.build).pack(side="left")
        ttk.Button(f, text="只换名字", command=self.rename).pack(side="left", padx=4)
        f2 = ttk.Frame(w, padding=(6, 0))
        f2.pack(fill="x")
        ttk.Button(f2, text="保存为图片（SVG，带地名）", command=self.save_svg).pack(side="left")
        ttk.Button(f2, text="保存为 PNG（只有地形）", command=self.save_png).pack(side="left", padx=4)
        ttk.Button(f2, text="把地名加入资料库", command=self.to_wiki).pack(side="left")
        self.info = tk.StringVar(value="同一个编号总会生成同一张地形，记下编号就能找回。")
        ttk.Label(f2, textvariable=self.info).pack(side="left", padx=8)
        self.canvas = tk.Canvas(w, width=self.GW * self.SCALE, height=self.GH * self.SCALE, bg="#1d4a73",
                                highlightthickness=0)
        self.canvas.pack(padx=6, pady=6)
        self.build()

    def new_random(self):
        self.seed.set(str(random.randint(1, 999999)))
        self.build()

    def build(self):
        try:
            seed = int(self.seed.get())
        except ValueError:
            seed = sum(ord(c) for c in self.seed.get())
        self.win.config(cursor="watch")
        self.win.update_idletasks()
        self.world = make_world(self.GW, self.GH, seed, self.mode.get())
        self.gen = NameGen(seed)
        name_world(self.world, self.gen, self.style.get())
        img = tk.PhotoImage(width=self.GW, height=self.GH)
        img.put(" ".join("{" + " ".join(terrain_color(e) for e in row) + "}" for row in self.world["E"]))
        self.small = img
        self.big = img.zoom(self.SCALE)
        self.win.config(cursor="")
        self.draw()

    def rename(self):
        name_world(self.world, NameGen(), self.style.get())
        self.draw()

    def draw(self):
        c, s, wd = self.canvas, self.SCALE, self.world
        c.delete("all")
        c.create_image(0, 0, image=self.big, anchor="nw")
        for path in wd["rivers"]:
            c.create_line(*[v * s + s / 2 for p in path for v in p], fill="#3a7fc0", width=2, smooth=True)
        f = FONT_FAMILY
        n = wd["names"]

        def label(x, y, text, size, color, bold=False):
            font = (f, size, "bold") if bold else (f, size)
            for dx, dy in ((-1, 0), (1, 0), (0, -1), (0, 1)):
                c.create_text(x + dx, y + dy, text=text, font=font, fill="#ffffff")
            c.create_text(x, y, text=text, font=font, fill=color)

        for (x, y), nm in zip(wd["towns"], n["towns"]):
            c.create_oval(x * s - 4, y * s - 4, x * s + 4, y * s + 4, fill="#c0392b", outline="#fff")
            label(x * s, y * s - 12, nm, 9, "#222")
        for (x, y), nm in zip(wd["sects"], n["sects"]):
            cx, cy = x * s, y * s
            c.create_polygon(cx, cy - 7, cx - 6, cy + 5, cx + 6, cy + 5, fill="#6c3483", outline="#fff")
            label(cx, cy - 15, nm, 10, "#4a235a", True)
        for (x, y), nm in zip(wd["realms"], n["realms"]):
            label(x * s, y * s, "✦", 12, "#b9770e")
            label(x * s, y * s - 15, nm, 9, "#7e5109")
        label(self.GW * s / 2, 30, n["region"], 20, "#3b2f1e", True)
        self.info.set(f"编号 {self.seed.get()} · {len(wd['towns'])} 座城镇 · {len(wd['sects'])} 个宗门 · {len(wd['realms'])} 处秘境")

    def ask_path(self, ext, label):
        return filedialog.asksaveasfilename(parent=self.win, title="保存地图", defaultextension=ext,
                                            initialfile=f"{self.world['names']['region']}{ext}",
                                            filetypes=[(label, "*" + ext)])

    def save_png(self):
        p = self.ask_path(".png", "PNG 图片")
        if p:
            self.big.write(p, format="png")
            self.info.set("已保存。")

    def save_svg(self):
        p = self.ask_path(".svg", "SVG 图片（用浏览器打开）")
        if not p:
            return
        tmp = p + ".tmp.png"
        self.small.write(tmp, format="png")
        with open(tmp, "rb") as fh:
            png = fh.read()
        os.remove(tmp)
        write_text(p, world_svg(self.world, png, self.SCALE).replace(
            'xlink:href', 'style="image-rendering:pixelated" xlink:href'))
        self.info.set("已保存，双击用浏览器打开就能看到带地名的地图。")

    def to_wiki(self):
        n, added = self.world["names"], 0
        added += add_to_wiki(self.app, "地点", n["region"], f"类型：大陆\n地图编号：{self.seed.get()}\n")
        for nm in n["towns"]:
            added += add_to_wiki(self.app, "地点", nm, f"所属：{n['region']}\n类型：城镇\n样子：\n发生过的事：\n")
        for nm in n["realms"]:
            added += add_to_wiki(self.app, "地点", nm, f"所属：{n['region']}\n类型：秘境\n样子：\n发生过的事：\n")
        for nm in n["sects"]:
            added += add_to_wiki(self.app, "势力", nm, f"所在：{n['region']}\n" + WIKI_TEMPLATES["势力"])
        self.info.set(f"加入了 {added} 条到资料库。")


# ---------------- 拆书 ----------------
CHAISHU_TEMPLATE = "【情节】\n【冲突 / 爽点】\n【章末钩子】\n【人物变化】\n【伏笔】\n【可借鉴】\n"


class ChaiShuWindow:
    def __init__(self, app):
        self.app = app
        self.chapters, self.stats, self.notes, self.cur, self.book = [], [], {}, None, ""
        w = self.win = tk.Toplevel(app.root)
        w.title("拆书")
        w.geometry("1100x700")
        w.protocol("WM_DELETE_WINDOW", self.close)
        top = ttk.Frame(w, padding=6)
        top.pack(fill="x")
        ttk.Button(top, text="导入 TXT 小说…", command=self.load).pack(side="left")
        ttk.Button(top, text="保存拆书笔记", command=self.save_notes).pack(side="left", padx=4)
        ttk.Button(top, text="导出拆书报告（Markdown）…", command=self.export).pack(side="left")
        self.info = tk.StringVar(value="导入一本 TXT 小说（UTF-8 或 GBK 都行），会自动按「第X章」切分。")
        ttk.Label(top, textvariable=self.info).pack(side="left", padx=10)
        pw = ttk.PanedWindow(w, orient="horizontal")
        pw.pack(fill="both", expand=True, padx=6, pady=6)
        lf = ttk.Frame(pw)
        self.tv = ttk.Treeview(lf, columns=("title", "words", "dlg"), show="headings", selectmode="browse")
        for col, t, wd, anc in (("title", "章节", 220, "w"), ("words", "字数", 70, "e"), ("dlg", "对话占比", 70, "e")):
            self.tv.heading(col, text=t)
            self.tv.column(col, width=wd, anchor=anc)
        sb = ttk.Scrollbar(lf, command=self.tv.yview)
        self.tv.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.tv.pack(fill="both", expand=True)
        self.tv.bind("<<TreeviewSelect>>", self.on_select)
        pw.add(lf, weight=0)
        self.nb = ttk.Notebook(pw)
        self.summary = tk.Text(self.nb, wrap="char", font=(FONT_FAMILY, 11), padx=10, pady=10)
        self.nb.add(self.summary, text="全书概况")
        cf = ttk.Frame(self.nb)
        ttk.Label(cf, text="本章开头 / 结尾（看开篇怎么抓人、章末怎么留钩子）").pack(anchor="w", padx=4, pady=2)
        self.preview = tk.Text(cf, wrap="char", height=14, font=(FONT_FAMILY, 11), padx=8, pady=6, bg="#f4f1ea")
        self.preview.pack(fill="both", expand=True, padx=4)
        ttk.Label(cf, text="我的拆书笔记").pack(anchor="w", padx=4, pady=(6, 2))
        self.note = tk.Text(cf, wrap="char", height=12, font=(FONT_FAMILY, 11), padx=8, pady=6, undo=True)
        self.note.pack(fill="both", expand=True, padx=4, pady=(0, 4))
        self.nb.add(cf, text="逐章拆解")
        pw.add(self.nb, weight=1)

    def notes_path(self):
        if not self.app.path or not self.book:
            return None
        return os.path.join(self.app.path, "拆书", safe_name(self.book) + ".json")

    def load(self):
        p = filedialog.askopenfilename(parent=self.win, title="选择小说 TXT", filetypes=[("文本文件", "*.txt")])
        if not p:
            return
        self.sync_note()
        self.win.config(cursor="watch")
        self.win.update_idletasks()
        text = read_any(p).replace("\r\n", "\n")
        self.book = os.path.splitext(os.path.basename(p))[0]
        self.chapters = split_chapters(text)
        self.stats = [chapter_stats(b) for _, b in self.chapters]
        self.notes, self.cur = {}, None
        np_ = self.notes_path()
        if np_ and os.path.exists(np_):
            try:
                with open(np_, encoding="utf-8") as f:
                    self.notes = json.load(f).get("notes", {})
            except Exception:
                pass
        self.tv.delete(*self.tv.get_children())
        for i, ((t, _), st) in enumerate(zip(self.chapters, self.stats)):
            pct = f"{st['dialog'] * 100 // st['words']}%" if st["words"] else "-"
            self.tv.insert("", "end", iid=str(i), values=(t, f"{st['words']:,}", pct))
        self.make_summary(text)
        self.win.config(cursor="")
        self.win.title(f"拆书 · {self.book}")
        self.info.set(f"切出 {len(self.chapters)} 章。点左边的章节逐章拆。"
                      + ("" if self.app.path else "（作品还没保存，笔记要手动导出）"))

    def make_summary(self, text):
        words = [s["words"] for s in self.stats]
        total = sum(words)
        dlg = sum(s["dialog"] for s in self.stats)
        srt = sorted(words)
        med = srt[len(srt) // 2] if srt else 0
        lines = [f"《{self.book}》", "",
                 f"全书 {total:,} 字，{len(self.chapters)} 章",
                 f"平均每章 {total // max(1, len(words)):,} 字，中位数 {med:,} 字，最短 {min(words, default=0):,}，最长 {max(words, default=0):,}",
                 f"对话占全书 {dlg * 100 // max(1, total)}%", ""]
        lines.append("开篇前三章")
        for (t, _), s in list(zip(self.chapters, self.stats))[:3]:
            lines.append(f"  · {t}：{s['words']:,} 字，对话 {s['dialog'] * 100 // max(1, s['words'])}%")
        lines += ["", "高频词（多半是主角、配角、地名、招式；电脑猜的，仅供参考）"]
        terms = top_terms(text)
        lines.append("  " + "　".join(f"{t}({c})" for t, c in terms) if terms else "  （没找到）")
        names = [(e["name"], cat) for cat in WIKI_CATS for e in self.app.wiki[cat] if len(e["name"]) >= 2]
        hits = []
        for nm, cat in names:
            first = next((i for i, (_, b) in enumerate(self.chapters) if nm in b), None)
            if first is not None:
                hits.append((nm, cat, text.count(nm), self.chapters[first][0]))
        if hits:
            lines += ["", "你资料库里的名字在这本书里出现的情况"]
            for nm, cat, c, ch in sorted(hits, key=lambda x: -x[2])[:30]:
                lines.append(f"  · {nm}（{cat}）{c} 次，首次出现在 {ch}")
        set_text(self.summary, "\n".join(lines))
        self.summary_text = "\n".join(lines)

    def sync_note(self):
        if self.cur is not None:
            t = self.note.get("1.0", "end-1c")
            key = str(self.cur)
            if t.strip() and t != CHAISHU_TEMPLATE:
                self.notes[key] = t
            else:
                self.notes.pop(key, None)

    def on_select(self, e=None):
        sel = self.tv.selection()
        if not sel:
            return
        self.sync_note()
        self.cur = int(sel[0])
        t, body = self.chapters[self.cur]
        paras = body_paragraphs(body)
        head, tail = "\n".join(paras[:6]), "\n".join(paras[-6:])
        set_text(self.preview, f"■ {t}\n\n【开头】\n{head}\n\n……\n\n【结尾】\n{tail}")
        set_text(self.note, self.notes.get(str(self.cur), CHAISHU_TEMPLATE))
        self.nb.select(1)

    def save_notes(self, quiet=False):
        self.sync_note()
        p = self.notes_path()
        if not p:
            if not quiet:
                messagebox.showinfo(APP_NAME, "作品还没保存到文件夹，笔记先用「导出拆书报告」存下来。", parent=self.win)
            return
        os.makedirs(os.path.dirname(p), exist_ok=True)
        write_text(p, json.dumps({"book": self.book, "notes": self.notes}, ensure_ascii=False, indent=1))
        if not quiet:
            self.info.set(f"笔记已保存在作品文件夹的「拆书」里（{len(self.notes)} 章有笔记）。")

    def export(self):
        if not self.chapters:
            return
        self.sync_note()
        p = filedialog.asksaveasfilename(parent=self.win, title="导出拆书报告", defaultextension=".md",
                                         initialfile=f"拆书-{safe_name(self.book)}.md", filetypes=[("Markdown", "*.md")])
        if not p:
            return
        out = [f"# 拆书：《{self.book}》", "", "## 全书概况", "", "```", self.summary_text, "```", "",
               "## 章节一览", "", "| # | 章节 | 字数 | 对话占比 |", "|---|---|---|---|"]
        for i, ((t, _), s) in enumerate(zip(self.chapters, self.stats)):
            out.append(f"| {i + 1} | {t} | {s['words']:,} | {s['dialog'] * 100 // max(1, s['words'])}% |")
        out += ["", "## 逐章笔记", ""]
        for i, (t, _) in enumerate(self.chapters):
            if str(i) in self.notes:
                out += [f"### {t}", "", self.notes[str(i)].strip(), ""]
        write_text(p, "\n".join(out))
        self.save_notes(quiet=True)
        self.info.set("报告已导出。")

    def close(self):
        if self.chapters:
            self.save_notes(quiet=True)
        self.win.destroy()


def export_book(path, kind, title, tree, bodies):
    """tree: [{id,type,title,outline,children}]，bodies: id -> 正文"""
    def walk(items, depth=0):
        for it in items:
            yield it, depth
            yield from walk(it.get("children", []), depth + 1)

    if kind == "outline":
        out = [f"# {title} · 大纲", ""]
        for it, depth in walk(tree):
            out += [f"{'#' * min(depth + 2, 6)} {it['title']}（{TYPES[it['type']]}）", ""]
            if it.get("outline", "").strip():
                out += [it["outline"].strip(), ""]
        write_text(path, "\n".join(out))
        return

    blocks = [("title", title)]
    for it, depth in walk(tree):
        if it["type"] == "volume":
            blocks.append(("h1", it["title"]))
        elif it["type"] == "chapter":
            blocks.append(("h2", it["title"]))
        blocks += [("p", ln) for ln in body_paragraphs(bodies.get(it["id"], ""))]

    if kind == "docx":
        build_docx(path, blocks)
        return
    out = []
    for k, t in blocks:
        if kind == "md":
            out.append({"title": "# ", "h1": "## ", "h2": "### ", "p": ""}[k] + t)
            out.append("")
        else:
            if k in ("h1", "h2") and out:
                out.append("")
            out.append(t if k != "p" else "　　" + t)
            if k != "p":
                out.append("")
    with open(path, "w", encoding="utf-8-sig" if kind == "txt" else "utf-8", newline="\r\n" if kind == "txt" else "\n") as f:
        f.write("\n".join(out) + "\n")


HELP_TEXT = """开始
· 文件 → 新建作品：起书名，选个位置，会新建一个作品文件夹。
· 以后用「打开作品文件夹」打开它；软件会记住上次打开的作品。

目录（左边）
· 卷 › 章 › 场景三层，场景可有可无，章里可以直接写正文。
· 拖动排序：把一章拖到另一章上就插到它前面或后面；拖到一个卷上就放进那一卷。
· 右键或下方按钮：新建、改名（F2）、删除（Delete）、上移下移。
· 每一项旁边是字数（包括下面的章节）。

写作（中间）
· 右上角「正文 / 大纲」切换，或按 Ctrl+E。
· F11 专注模式：全屏，只留正文；Esc 退出。
· Ctrl+F 查找替换当前这一节；Ctrl+Z / Ctrl+Y 撤销重做。

资料库（右边）
· 人物、地点、势力、物品、时间线，每条一张卡片，可筛选。
· 写作时选中一个名字按 F2，直接跳到它的卡片（会看卡片里的「别名」）。
· 灵感箱：随手记，选中一段可以归档进当前章节的大纲。

搜索
· Ctrl+Shift+F 全书搜索：正文、大纲、资料库、灵感箱都会搜，双击结果跳过去。

保存与备份
· Ctrl+S 保存；之后每 60 秒自动保存。
· 作品文件夹里的 backups 每天留一个压缩包（最近 30 天），解压就能找回旧稿。
· 把作品文件夹放进坚果云 / OneDrive，就能在多台电脑之间同步。

导出
· 文件 → 导出 Word / TXT / Markdown，或只导出大纲。

工具
· 起名器：人名、道号法号、地名、大陆、宗门、圣地、秘境、法宝、功法、丹药，可选风格和关键字，一键加入资料库。
· 地图生成器：随机生成大陆或群岛，自动给城镇、宗门、秘境起名；可存成图片，地名可加入资料库。
· 拆书：导入 TXT 小说，自动切章，统计字数和对话占比、找高频人名，逐章记拆书笔记并导出报告。

v4 新增
· 目录：章节字数低于字数线标红、超出标橙、达标标绿（编辑 › 设置每章字数线）；右键标「草稿/改稿中/定稿」。
· 检查菜单：F7 一键检查当前节，F8 一键去AI味（逐条勾选），接缝检查、全书体检、重复句式、人物出场表、投稿体检、修订模式、F9 朗读、AI 审稿。
· 检查表：作品文件夹里的「检查表.txt」，把你们的检查表粘进去就生效。
· 账本菜单：本章蓝图（Ctrl+B）、卡片墙、伏笔/欠账、判词清单、人物状态线、知情边界、物价历法、称呼、距离、境界、关系（可画图）、爽点、存稿日历。
· 编辑 › 一键排版（Ctrl+Shift+L）；文件 › 一键导出投稿格式、时光机历史版本、回收站。
· 同步盘：两台设备改了同一章，不冲突就自动合并，冲突就把另一份存进「冲突」文件夹，不丢稿。"""



# =====================================================================
#  v4：检查、账本、版本（纯逻辑部分，不碰界面）
# =====================================================================
import difflib
import subprocess
import tempfile
import threading
import urllib.request
import urllib.error

STATUS_LIST = ["草稿", "改稿中", "定稿"]
STATUS_MARK = {"草稿": "○", "改稿中": "◐", "定稿": "●"}
CN_NUM = "零一二三四五六七八九"

DEFAULT_CHECKLIST = r"""# 检查表：每次「检查」都读这个文件，改完保存即生效。
# 一行一条，# 开头是注释。「词=>建议」表示给出替换建议。
# 你们自己攒的那套检查表，直接粘到对应分区里就行。

[套话]
不禁
不由得
情不自禁
嘴角勾起一抹
嘴角微微上扬
眼中闪过一丝
眼底闪过一抹
心中一凛
心头一震
倒吸一口凉气
深吸一口气
空气仿佛凝固
时间仿佛静止
一股莫名的
意味深长
若有所思
五味杂陈
百感交集
心中暗道
不易察觉
缓缓开口
淡淡地说
眸光微闪
喉结滚动
指节泛白
一字一顿
掷地有声
心照不宣
不置可否
某种意义上
毫无疑问
值得一提的是
总而言之
命运的齿轮
仿佛整个世界
一切才刚刚开始
这一刻
不是.{1,10}，而是

[时代词]
空军=>一无所获
打卡=>点卯
内卷
躺平
摆烂
破防
社死
凡尔赛
吃瓜
老铁
OK=>好
拜拜=>告辞
搞定=>办妥
靠谱=>稳妥
秒懂
点赞
吐槽
颜值
智商
情商
效率
概率
百分之
分钟=>片刻
秒钟=>转眼
个小时=>个时辰
公里=>里
公斤=>斤
信息=>消息
逻辑
系统
机制
细节
节奏
氛围
安全感
情绪价值
老板=>东家
帅哥
美女
男朋友
女朋友
恋爱
约会
加班
上班
下班
工资=>月钱
手机
电话
拍照
热搜
渣男
舔狗
内耗
格局
PUA
CPU

[句式]
没忍住
盯着看了很久
看了很久
愣了一下
顿了顿
沉默片刻
皱了皱眉
叹了口气
点了点头
摇了摇头
笑了笑
抿了抿唇
眯起眼

[章末总结]
他知道
她知道
他不知道
她不知道
这一夜
这一天
从此
注定
终将
命运
一切
才刚刚开始
而这
或许
也许
谁也没有想到
很久以后

[敏感词]
# 平台的词表不公开，这里只是常见雷区，按你自己的经验增删。
弑君=>犯上
弑父=>
造反=>起事
谋反=>谋逆之事
血肉模糊=>
肢解=>
碎尸=>
剖腹=>
凌迟=>
吸毒=>
鸦片=>
赌博=>博戏
自杀=>寻短见
自尽=>寻了短见
上吊=>悬梁

[去AI味]
# 一键去AI味的自动规则：正则=>替换。开头加 ? 的默认不勾选。
不禁=>
不由得=>
不由自主地=>
情不自禁地=>
心中暗道=>心想
淡淡地(说|道)=>\1
一股莫名的=>一股
某种意义上，?=>
毫无疑问，?=>
值得一提的是，?=>
总而言之，?=>
(?<=[。！？”\n])(这一刻|那一刻|此时此刻)，=>
?缓缓地?开口(道|说)=>道
?嘴角(微微)?(勾起|扬起|上扬)了?一抹=>露出一抹
?(眼中|眼底|眸中)闪过一(丝|抹)=>眼里透出一\2
?空气(仿佛|似乎)凝固了[，。]?=>
?时间(仿佛|似乎)(都)?静止了[，。]?=>
?深深地?吸了一口气，=>
"""

TYPO_RULES = [
    (r"(?<=[\u4e00-\u9fff])的(?=(说|走|跑|笑|看|想|喊|叫|问|答|点头|摇头|开口|转身|离开)[^\u4e00-\u9fff的了着])",
     "地", "「的」后面接动作，多半应为「地」"),
    (r"(跑|走|说|笑|哭|写|做|干|长|学|打|吃|睡|活|过|跳|飞|来|去|变)的(很|太|极|飞快|好|真|不错|厉害|要命|发抖)",
     None, "动词后接程度，多半应为「得」"),
    (r"(高兴|开心|慢慢|轻轻|静静|默默|悄悄|狠狠|紧紧|缓缓|渐渐|淡淡|冷冷|飞快|匆匆|死死|直直)的(?=[\u4e00-\u9fff])",
     None, "叠词/副词修饰动作，多半应为「地」"),
    (r"在(也|次|见|三|来一|说一遍|试一次)", None, "多半应为「再」"),
    (r"再(这里|那里|此处|家里|屋里|心里|身边|一旁)", None, "多半应为「在」"),
    (r"做为", "作为", "应为「作为」"),
    (r"作(饭|事|买卖|生意)", None, "多半应为「做」"),
    (r"(算|记|赊|欠|结)帐", None, "「账」指钱财，应为「账」"),
    (r"帐(本|房|目|册)", None, "「账」指钱财，应为「账」"),
    (r"(?<!不了)(的的|了了(?!之)|是是|在在|和和|就就|也也|都都)", None, "重字"),
    (r"([，。！？、；：])\1+", None, "标点重复"),
]
IDIOM_FIX = {
    "迫不急待": "迫不及待", "一股作气": "一鼓作气", "再接再励": "再接再厉", "默守成规": "墨守成规",
    "谈笑风声": "谈笑风生", "走头无路": "走投无路", "甘败下风": "甘拜下风", "出奇不意": "出其不意",
    "按步就班": "按部就班", "委屈求全": "委曲求全", "一愁莫展": "一筹莫展", "好高鹜远": "好高骛远",
    "穿流不息": "川流不息", "世外桃园": "世外桃源", "黄梁美梦": "黄粱美梦", "再所难免": "在所难免",
    "一如继往": "一如既往", "声名雀起": "声名鹊起", "原形必露": "原形毕露", "不径而走": "不胫而走",
    "草管人命": "草菅人命", "自抱自弃": "自暴自弃", "针贬时弊": "针砭时弊", "金榜提名": "金榜题名",
    "心心相映": "心心相印", "既使": "即使", "即然": "既然", "必竟": "毕竟", "气慨": "气概",
    "松驰": "松弛", "渲泄": "宣泄", "安祥": "安详", "凑和": "凑合", "粗旷": "粗犷", "暴燥": "暴躁",
    "部份": "部分", "装潢门面": "装点门面", "一张一驰": "一张一弛", "相形见拙": "相形见绌",
    "惹事生非": "惹是生非", "鬼鬼崇崇": "鬼鬼祟祟", "关怀倍至": "关怀备至", "精兵减政": "精兵简政",
    "既往不究": "既往不咎", "趋之若骛": "趋之若鹜", "人才倍出": "人才辈出", "怨天由人": "怨天尤人",
    "迷天大谎": "弥天大谎", "直接了当": "直截了当", "唉声叹气": "唉声叹气", "一诺千斤": "一诺千金",
}
COMMON2 = set("一个 自己 什么 没有 他们 她们 我们 你们 这个 那个 已经 还是 只是 不是 就是 可是 但是 如果 因为 所以 "
              "时候 起来 出来 过来 下来 上去 一下 一声 一眼 一边 知道 说道 这样 那样 怎么 不过 一样 现在 然后 这么 "
              "那么 一些 有些 还有 两人 二人 众人 殿下 陛下 姑娘 公子 父皇 母后 夫人 大人 少爷 小姐 自然 不会 "
              "可以 不能 这里 那里 一直 一时 不由 一句 一口 一步 一把 一片 出去 回来 进来 回去 东西".split())
FUNC_CH = set("的了着是在和与也就都而又把被给对向从个们么呢吗吧啊呀之其")
TIME_ORDER = [("寅时", 1), ("卯时", 2), ("天未亮", 1), ("黎明", 2), ("拂晓", 2), ("清晨", 3), ("早上", 3), ("一早", 3),
              ("辰时", 3), ("巳时", 4), ("上午", 4), ("晌午", 5), ("正午", 5), ("午时", 5), ("中午", 5), ("未时", 6),
              ("午后", 6), ("下午", 6), ("申时", 7), ("傍晚", 8), ("黄昏", 8), ("酉时", 8), ("日落", 8), ("入夜", 9),
              ("戌时", 9), ("晚上", 9), ("夜里", 10), ("亥时", 10), ("深夜", 11), ("子时", 11), ("三更", 11),
              ("半夜", 11), ("丑时", 12), ("四更", 12), ("五更", 12)]
NEXT_DAY = re.compile(r"次日|翌日|第二天|隔天|第二日|几日后|数日后|三日后|过了几天|转眼|一夜过去|天亮了")
MONEY_RE = re.compile(r"([0-9０-９]+|[一二三四五六七八九十百千万两半几数若干]+)(文钱|文|两银子|两|贯|吊|锭|钱银子|个铜板|铜板|枚)")
POCKET_RES = [
    (re.compile(r"(?:把|将)([\u4e00-\u9fff]{1,6}?)(?:揣|塞|放|藏|收|别|挂|背|搁|掖)(?:进|在|入|回|到)?了?(袖|怀|手|掌心|包袱|腰|背|兜|荷包|箱|匣)"), 1, 2),
    (re.compile(r"(袖|怀|手|掌心)(?:里|中|上|心)?(?:捏|握|攥|拿|揣|抱|捧|提|拎|托)着([\u4e00-\u9fff]{1,6}?)(?=[，。！？、；])"), 2, 1),
    (re.compile(r"(?<![袖怀手心里中上])(?:握|捏|攥|拿|提|拎|抱|捧|托)着([\u4e00-\u9fff]{1,6}?)(?=[，。！？、；])"), 1, None),
]


def find_items(seg):
    """找出「把X揣进袖中」「手里捏着X」这类：返回 [(物, 位置, 原文, 位置下标)]"""
    out, seen = [], set()
    for rx, oi, pi in POCKET_RES:
        for m in rx.finditer(seg):
            if m.start() in seen:
                continue
            seen.add(m.start())
            place = m.group(pi) if pi else "手"
            out.append((m.group(oi), place, m.group(), m.start()))
    out.sort(key=lambda x: x[3])
    return out


def parse_checklist(text):
    out = {}
    sec = None
    for raw in text.splitlines():
        ln = raw.strip()
        if not ln or ln.startswith("#"):
            continue
        m = re.match(r"^\[(.+)\]$", ln)
        if m:
            sec = m.group(1).strip()
            out.setdefault(sec, [])
            continue
        if sec is None:
            continue
        if "=>" in ln:
            a, b = ln.split("=>", 1)
            out[sec].append((a.strip(), b.strip()))
        else:
            out[sec].append((ln, None))
    return out


def _safe_re(pat):
    try:
        return re.compile(pat)
    except re.error:
        return re.compile(re.escape(pat))


def _hit(kind, start, end, text, msg, sugg=None, level="提醒"):
    return {"kind": kind, "start": start, "end": end, "text": text, "msg": msg, "sugg": sugg, "level": level}


def paragraphs_with_pos(text):
    out = []
    for m in re.finditer(r"[^\n]+", text):
        if m.group().strip():
            out.append((m.start(), m.end(), m.group()))
    return out


def scan_list(text, items, kind, msg):
    res = []
    for pat, sugg in items:
        rx = _safe_re(pat)
        for m in rx.finditer(text):
            if m.end() > m.start():
                res.append(_hit(kind, m.start(), m.end(), m.group(), msg, sugg))
    return res


def scan_repeats(text, names=(), max_hits=80):
    """同词短距离重复：2 字词 40 字内、3~4 字词 150 字内重复出现。"""
    names = [n for n in names if n]
    grams = {}
    for run in re.finditer(r"[\u4e00-\u9fff]+", text):
        s, base = run.group(), run.start()
        for n in (4, 3, 2):
            for i in range(len(s) - n + 1):
                g = s[i:i + n]
                grams.setdefault(g, []).append(base + i)
    hits, covered = [], set()
    for n, win in ((4, 150), (3, 150), (2, 40)):
        for g, pos in grams.items():
            if len(g) != n or len(pos) < 2:
                continue
            if n == 2 and (g in COMMON2 or g[0] in FUNC_CH or g[1] in FUNC_CH or g[0] == g[1]):
                continue
            if sum(1 for c in g if c in FUNC_CH) >= n - 1:
                continue
            if any(g in nm or nm in g for nm in names):
                continue
            for a, b in zip(pos, pos[1:]):
                if b - a < n or b - a > win:
                    continue
                if (a, n) in covered or b in covered:
                    continue
                hits.append(_hit("重复", b, b + n, g, f"「{g}」与前面 {b - a} 字内重复"))
                for k in range(n):
                    covered.add(a + k)
                    covered.add(b + k)
                covered.add((a, n))
    hits.sort(key=lambda h: h["start"])
    return hits[:max_hits]


def scan_ending(text, items):
    paras = paragraphs_with_pos(text)[-3:]
    if not paras:
        return []
    words = [p for p, _ in items]
    flagged = []
    for s, e, p in paras:
        if p.strip().startswith(("“", "「", "『")):
            continue
        n = sum(1 for w in words if w and w in p)
        if n:
            flagged.append((s, e, p, n))
    if len(flagged) >= 2 or (flagged and flagged[-1][0] == paras[-1][0] and flagged[-1][3] >= 2):
        return [_hit("章末总结", s, e, p[:20] + "…", "章末像在总结/抒情，钩子可能被冲淡，考虑删掉或换成动作/对白")
                for s, e, p, n in flagged]
    return []


def scan_typos(text):
    res = []
    for pat, fix, msg in TYPO_RULES:
        for m in re.finditer(pat, text):
            res.append(_hit("错别字", m.start(), m.end(), m.group(), msg, fix))
    for bad, good in IDIOM_FIX.items():
        if bad == good:
            continue
        for m in re.finditer(re.escape(bad), text):
            res.append(_hit("错别字", m.start(), m.end(), bad, f"应为「{good}」", good, "错误"))
    for m in re.finditer(r"[,\.\?!:;\"']", text):
        a = text[m.start() - 1] if m.start() else ""
        b = text[m.end()] if m.end() < len(text) else ""
        if re.match(r"[\u4e00-\u9fff]", a) or re.match(r"[\u4e00-\u9fff]", b):
            if m.group() == "." and b.isdigit():
                continue
            res.append(_hit("标点", m.start(), m.end(), m.group(), "半角标点，可用「一键统一中文标点」"))
    for m in re.finditer(r"(?<!…)…(?!…)|\.{3,}|。{3,}", text):
        res.append(_hit("标点", m.start(), m.end(), m.group(), "省略号应为「……」"))
    return res


def fix_punct(text):
    """半角标点、省略号、破折号统一成中文写法。返回 (新文本, 改动数)。"""
    n = [0]

    def sub(pat, rep, s):
        new, k = re.subn(pat, rep, s)
        n[0] += k
        return new
    cj = r"[\u4e00-\u9fff“”‘’「」（）《》]"
    t = text
    t = sub(r"\.{3,}|。{3,}|(?<!…)…(?!…)", "……", t)
    t = sub(r"(?<!-)-{2,}(?!-)", "——", t)
    t = sub(rf"(?<={cj}),|,(?={cj})", "，", t)
    t = sub(rf"(?<={cj})\.(?!\d)", "。", t)
    t = sub(rf"(?<={cj})\?|\?(?={cj})", "？", t)
    t = sub(rf"(?<={cj})!|!(?={cj})", "！", t)
    t = sub(rf"(?<={cj}):|:(?={cj})", "：", t)
    t = sub(rf"(?<={cj});|;(?={cj})", "；", t)
    t = sub(rf"\((?={cj})", "（", t)
    t = sub(rf"(?<={cj})\)", "）", t)
    t = sub(r"(?<=[\u4e00-\u9fff，。！？：；]) +(?=[\u4e00-\u9fff“])", "", t)
    lines = []
    for ln in t.split("\n"):
        if '"' in ln:
            parts = ln.split('"')
            ln = parts[0]
            for i, p in enumerate(parts[1:]):
                ln += ("“" if i % 2 == 0 else "”") + p
                n[0] += 1
        lines.append(ln)
    return "\n".join(lines), n[0]


def typeset(text, indent=True, blank=False, punct=True):
    """一键排版：去行首行尾空白、合并多余空行、段首缩进、可选段间空行、统一标点。"""
    count = 0
    if punct:
        text, count = fix_punct(text)
    paras = [p.strip(" \t\u3000") for p in text.split("\n")]
    paras = [p for p in paras if p]
    pre = "\u3000\u3000" if indent else ""
    sep = "\n\n" if blank else "\n"
    return sep.join(pre + p for p in paras), count


def ai_rules(cl):
    rules = []
    for pat, rep in cl.get("去AI味", []):
        on = True
        if pat.startswith("?"):
            on, pat = False, pat[1:]
        try:
            rx = re.compile(pat)
        except re.error:
            continue
        rules.append((rx, rep or "", on, pat))
    return rules


def propose_deai(text, cl):
    """一键去AI味：给出逐条改动建议（不直接改），每条可勾选。"""
    props = []
    taken = set()
    for rx, rep, on, pat in ai_rules(cl):
        for m in rx.finditer(text):
            if m.end() <= m.start() or any(i in taken for i in range(m.start(), m.end())):
                continue
            try:
                new = m.expand(rep)
            except (re.error, IndexError):
                new = rep
            props.append({"start": m.start(), "end": m.end(), "old": m.group(), "new": new, "on": on,
                          "why": "套话"})
            taken.update(range(m.start(), m.end()))
    for word, sugg in cl.get("时代词", []):
        if not sugg or "/" in sugg:
            continue
        for m in re.finditer(re.escape(word), text):
            if any(i in taken for i in range(m.start(), m.end())):
                continue
            props.append({"start": m.start(), "end": m.end(), "old": word, "new": sugg, "on": False,
                          "why": "时代词"})
            taken.update(range(m.start(), m.end()))
    props.sort(key=lambda p: p["start"])
    return props


def apply_props(text, props):
    for p in sorted([p for p in props if p["on"]], key=lambda p: -p["start"]):
        text = text[:p["start"]] + p["new"] + text[p["end"]:]
    return text


def check_chapter(text, cl, names=(), extra=None):
    """一键扫当前章：返回问题清单。"""
    res = []
    res += scan_list(text, cl.get("套话", []), "套话", "常见套话/AI 腔")
    res += scan_list(text, cl.get("时代词", []), "时代词", "现代词，古代人物嘴里可能出戏")
    res += scan_list(text, cl.get("句式", []), "口头禅", "高频口头禅句式")
    res += scan_list(text, cl.get("敏感词", []), "敏感词", "可能被平台标记")
    res += scan_repeats(text, names)
    res += scan_ending(text, cl.get("章末总结", []))
    res += scan_typos(text)
    if extra:
        res += extra
    res.sort(key=lambda h: h["start"])
    return res


def chapter_metrics(text):
    paras = body_paragraphs(text)
    words = count_words(text)
    dlg = sum(count_words(s) for s in DIALOG_RE.findall(text))
    lens = [count_words(p) for p in paras] or [0]
    last = ""
    for p in reversed(paras):
        sents = [s for s in re.split(r"(?<=[。！？…”」])", p) if s.strip()]
        if sents:
            last = sents[-1].strip()
            break
    return {"words": words, "dialog": (dlg / words) if words else 0, "paras": len(paras),
            "avg": sum(lens) / len(lens), "max": max(lens), "last": last}


def hook_strength(last, cl):
    """章末最后一句粗评：强/中/弱。"""
    if not last:
        return "空"
    summ = sum(1 for w, _ in cl.get("章末总结", []) if w in last)
    if summ >= 1 and not last.startswith(("“", "「")):
        return "弱·像总结"
    if re.search(r"[？！]|……|——", last) or last.startswith(("“", "「")):
        return "强"
    if len(last) <= 12:
        return "中·短句"
    return "中"


def phrase_report(chapters, items):
    """全书重复句式：每个句式出现次数、最近两次间隔。chapters: [(title, text)]"""
    full, marks = "", []
    for title, text in chapters:
        marks.append((len(full), title))
        full += text + "\n"

    def where(pos):
        t = ""
        for s, title in marks:
            if s <= pos:
                t = title
        return t
    out = []
    for pat, _ in items:
        rx = _safe_re(pat)
        pos = [m.start() for m in rx.finditer(full)]
        if not pos:
            continue
        gaps = [b - a for a, b in zip(pos, pos[1:])]
        mg = min(gaps) if gaps else None
        per10k = len(pos) / max(1, count_words(full)) * 10000
        out.append({"phrase": pat, "count": len(pos), "per10k": per10k, "min_gap": mg,
                    "where": where(pos[gaps.index(mg) + 1]) if gaps else where(pos[0]),
                    "warn": per10k >= 3 or (mg is not None and mg < 800)})
    out.sort(key=lambda r: -r["count"])
    return out


def person_names(wiki):
    """人物卡片 → {正名: [正名, 别名…]}，别名取「别名/称呼：」那一行。"""
    out = {}
    for e in wiki.get("人物", []):
        names = [e["name"]]
        m = re.search(r"别名[/／]?称?呼?[：:](.*)", e.get("text", ""))
        if m:
            names += [x.strip() for x in re.split(r"[、，,/／；;\s]+", m.group(1)) if len(x.strip()) >= 2]
        out[e["name"]] = list(dict.fromkeys(names))
    return out


def entry_names(wiki, cat):
    out = {}
    for e in wiki.get(cat, []):
        names = [e["name"]]
        m = re.search(r"别名[：:](.*)", e.get("text", ""))
        if m:
            names += [x.strip() for x in re.split(r"[、，,/／；;\s]+", m.group(1)) if len(x.strip()) >= 1]
        out[e["name"]] = list(dict.fromkeys(names))
    return out


def appearance_table(chapters, persons):
    """人物出场表。chapters: [(title, text)]；返回每人每章出现次数。"""
    rows = []
    for name, aliases in persons.items():
        counts = []
        for _, text in chapters:
            counts.append(sum(text.count(a) for a in aliases))
        seen = [i for i, c in enumerate(counts) if c]
        rows.append({"name": name, "counts": counts, "first": seen[0] + 1 if seen else None,
                     "last": seen[-1] + 1 if seen else None, "chapters": len(seen),
                     "absent": (len(chapters) - (seen[-1] + 1)) if seen else None})
    rows.sort(key=lambda r: (r["first"] is None, r["first"] or 0))
    return rows


def _time_rank(s):
    best = None
    for w, r in TIME_ORDER:
        i = s.rfind(w)
        if i >= 0 and (best is None or i > best[0]):
            best = (i, w, r)
    return best


def _first_time(s):
    best = None
    for w, r in TIME_ORDER:
        i = s.find(w)
        if i >= 0 and (best is None or i < best[0]):
            best = (i, w, r)
    return best


def seam_report(title_a, a, title_b, b, wiki):
    """接缝检查：相邻两章交界处的道具、钱、时间、人物位置。"""
    tail = a[-max(600, len(a) // 3):]
    head = b[:max(600, len(b) // 3)]
    lines, warns = [], []
    lines.append(f"【{title_a}】结尾  →  【{title_b}】开头\n")
    # 钱
    ma = [(m.group(), tail[max(0, m.start() - 12):m.end() + 6]) for m in MONEY_RE.finditer(tail)]
    mb = [(m.group(), head[max(0, m.start() - 12):m.end() + 6]) for m in MONEY_RE.finditer(head)]
    lines.append("■ 钱数")
    lines += [f"  上章：{x}　…{c.strip()}…" for x, c in ma] or ["  上章结尾：没提到钱"]
    lines += [f"  下章：{x}　…{c.strip()}…" for x, c in mb] or ["  下章开头：没提到钱"]
    if ma and mb:
        sa = {x for x, _ in ma}
        for x, c in mb:
            if x not in sa:
                warns.append(f"钱数：下章「{x}」在上章结尾没出现过（上章是 {'、'.join(sorted(sa))}），核对一下")
    # 道具：资料库物品 + 揣/塞/握…进/在 袖/怀/手
    lines.append("\n■ 道具在哪")
    items = entry_names(wiki, "物品")
    pa, pb = find_items(tail), find_items(head)
    lines += [f"  上章：{g}（{o}→{p}）" for o, p, g, _ in pa[-6:]] or ["  上章结尾：没写道具放哪"]
    lines += [f"  下章：{g}（{o}→{p}）" for o, p, g, _ in pb[:6]] or ["  下章开头：没写道具放哪"]
    done = set()
    for it, al in items.items():
        la = [x for x in pa if any(n in x[0] for n in al)]
        lb = [x for x in pb if any(n in x[0] for n in al)]
        if la and lb and la[-1][1] != lb[0][1]:
            warns.append(f"道具「{it}」：上章最后在「{la[-1][1]}」（{la[-1][2]}），下章开头在「{lb[0][1]}」（{lb[0][2]}）")
            done.add(it)
    for o, p, g, _ in pb[:6]:
        prev = [x for x in pa if x[0] == o or o in x[0] or x[0] in o]
        if prev and prev[-1][1] != p and not any(d in o for d in done):
            warns.append(f"道具「{o}」：上章「{prev[-1][2]}」在{prev[-1][1]}，下章「{g}」在{p}，中间有没有交代？")
            done.add(o)
    # 时间
    lines.append("\n■ 时间")
    ta, tb = _time_rank(tail), _first_time(head)
    lines.append(f"  上章最后的时间词：{ta[1] if ta else '无'}")
    lines.append(f"  下章最早的时间词：{tb[1] if tb else '无'}")
    if ta and tb and tb[2] < ta[2] and not NEXT_DAY.search(head[:tb[0] + 40]):
        warns.append(f"时间：上章已到「{ta[1]}」，下章开头是「{tb[1]}」，但没写「次日」之类，像是倒回去了")
    # 人物位置
    lines.append("\n■ 人物位置")
    persons = person_names(wiki)
    places = entry_names(wiki, "地点")

    def locs(seg, last=True):
        found = {}
        for s, e, p in paragraphs_with_pos(seg):
            pl = [n for n, al in places.items() if any(x in p for x in al)]
            if not pl:
                continue
            for n, al in persons.items():
                if any(x in p for x in al):
                    if last or n not in found:
                        found[n] = pl[-1] if last else pl[0]
        return found
    la, lb = locs(tail, True), locs(head, False)
    for n in sorted(set(la) | set(lb)):
        lines.append(f"  {n}：上章在「{la.get(n, '?')}」→ 下章在「{lb.get(n, '?')}」")
        if n in la and n in lb and la[n] != lb[n]:
            warns.append(f"位置：{n} 上章在「{la[n]}」，下章开头在「{lb[n]}」，中间有没有交代赶路？")
    if not persons or not places:
        lines.append("  （资料库里填了人物和地点，才能自动对人物位置）")
    head_txt = "\n".join(f"⚠ {w}" for w in warns) if warns else "没发现明显对不上的地方（机器只能扫表面，最后还得你过一眼）"
    return head_txt + "\n\n" + "\n".join(lines)


def daily_written(meta, ext):
    """每天写了多少字。优先用 v4 记的 written；旧数据用每日起始总字数相减估算。"""
    w = dict(ext.get("written", {}))
    st = meta.get("stats", {})
    days = sorted(st)
    for a, b in zip(days, days[1:]):
        if a not in w:
            w[a] = max(0, st[b] - st[a])
    return w


def merge3(base, ours, theirs):
    """按段落三方合并。不冲突返回 (合并结果, True)；冲突返回 (ours, False)。"""
    if theirs == base or theirs == ours:
        return ours, True
    if ours == base:
        return theirs, True
    b, o, t = base.split("\n"), ours.split("\n"), theirs.split("\n")

    def ops(x):
        return [op for op in difflib.SequenceMatcher(None, b, x, autojunk=False).get_opcodes() if op[0] != "equal"]

    def clash(i1, i2, k1, k2):
        if i1 == i2 and k1 == k2:
            return i1 == k1
        if i1 == i2:
            return k1 < i1 < k2
        if k1 == k2:
            return i1 < k1 < i2
        return i1 < k2 and k1 < i2
    oo, tt = ops(o), ops(t)
    for _, i1, i2, j1, j2 in oo:
        for _, k1, k2, l1, l2 in tt:
            if clash(i1, i2, k1, k2) and not (i1 == k1 and i2 == k2 and o[j1:j2] == t[l1:l2]):
                return ours, False
    tt = [op for op in tt if not any(op[1] == x[1] and op[2] == x[2] and t[op[3]:op[4]] == o[x[3]:x[4]] for x in oo)]
    edits = [(i1, i2, o[j1:j2]) for _, i1, i2, j1, j2 in oo] + [(k1, k2, t[j1:j2]) for _, k1, k2, j1, j2 in tt]
    edits.sort(key=lambda e: (e[0], e[1]))
    out, pos = [], 0
    for i1, i2, new in edits:
        out += b[pos:i1]
        out += new
        pos = i2
    out += b[pos:]
    return "\n".join(out), True


def submission_check(chapters, cl, protagonist=""):
    """投稿体检：前三章按常见签约关注点粗打分（不是任何平台的官方标准）。"""
    rep, score = [], 100
    first = chapters[:3]
    if not first:
        return "还没有章节。", 0
    for i, (title, text) in enumerate(first, 1):
        m = chapter_metrics(text)
        rep.append(f"第{i}章《{title}》：{m['words']} 字，对话 {m['dialog']:.0%}，平均段长 {m['avg']:.0f} 字，"
                   f"章末：{m['last'][:30]}（{hook_strength(m['last'], cl)}）")
        if m["words"] < 2000:
            score -= 8
            rep.append("   · 字数偏少，前三章最好每章 2000 字以上")
        if m["avg"] > 120:
            score -= 5
            rep.append("   · 段落偏长，手机上读会累，长段拆一拆")
        if hook_strength(m["last"], cl).startswith("弱"):
            score -= 8
            rep.append("   · 章末钩子弱，最后一句像总结")
        tao = len(scan_list(text, cl.get("套话", []), "", ""))
        dens = tao / max(1, m["words"]) * 1000
        if dens > 2:
            score -= 5
            rep.append(f"   · 套话密度 {dens:.1f} 处/千字，偏高")
    t1 = first[0][1]
    p1 = body_paragraphs(t1)[:1]
    if p1 and count_words(p1[0]) > 150:
        score -= 6
        rep.append("· 开篇第一段超过 150 字，读者第一眼容易劝退")
    if protagonist and protagonist not in t1[:300]:
        score -= 6
        rep.append(f"· 主角「{protagonist}」没在前 300 字出场")
    if count_words(t1[:800]) and not DIALOG_RE.search(t1[:800]):
        score -= 4
        rep.append("· 前 800 字没有对白，开篇偏静")
    return "\n".join(rep), max(0, score)


def speak_windows(text):
    """用 Windows 自带语音朗读，返回进程（可 terminate 停止）。"""
    fd, p = tempfile.mkstemp(suffix=".txt")
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        f.write(text)
    ps = ("Add-Type -AssemblyName System.Speech;"
          "$s=New-Object System.Speech.Synthesis.SpeechSynthesizer;"
          "$v=$s.GetInstalledVoices()|Where-Object{$_.VoiceInfo.Culture.Name -like 'zh*'}|Select-Object -First 1;"
          "if($v){$s.SelectVoice($v.VoiceInfo.Name)};"
          f"$s.Speak([IO.File]::ReadAllText('{p}',[Text.Encoding]::UTF8))")
    flags = 0x08000000 if os.name == "nt" else 0
    return subprocess.Popen(["powershell", "-NoProfile", "-Command", ps], creationflags=flags)


def ai_request(cfg, prompt, text, timeout=120):
    """调用 OpenAI 兼容接口（Gemini、DeepSeek、通义等都有）。只返回文字，不碰正文。"""
    base = cfg.get("ai_base", "").rstrip("/")
    url = base + "/chat/completions"
    body = json.dumps({"model": cfg.get("ai_model", ""),
                       "messages": [{"role": "system", "content": prompt}, {"role": "user", "content": text}]},
                      ensure_ascii=False).encode("utf-8")
    req = urllib.request.Request(url, data=body, headers={"Content-Type": "application/json",
                                                          "Authorization": "Bearer " + cfg.get("ai_key", "")})
    with urllib.request.urlopen(req, timeout=timeout) as r:
        d = json.loads(r.read().decode("utf-8"))
    return d["choices"][0]["message"]["content"]


def split_judgments(text):
    """把外部粘进来的判词切成一条一条：按编号或按行。"""
    text = text.strip()
    parts = re.split(r"\n\s*(?=(?:\d+[\.、．)）]|[一二三四五六七八九十]+[、．.]|[-*•·]\s))", "\n" + text)
    items = [re.sub(r"^\s*(?:\d+[\.、．)）]|[一二三四五六七八九十]+[、．.]|[-*•·])\s*", "", p).strip() for p in parts]
    items = [i for i in items if i]
    if len(items) <= 1:
        items = [ln.strip() for ln in text.splitlines() if ln.strip()]
    return items


def chapter_no_from_title(title):
    m = re.match(r"\s*第([0-9]+|[零一二三四五六七八九十百千两〇]+)[章回]", title)
    if not m:
        return None
    s = m.group(1)
    if s.isdigit():
        return int(s)
    d = {c: i for i, c in enumerate("零一二三四五六七八九")}
    d.update({"〇": 0, "两": 2})
    total, cur = 0, 0
    for ch in s:
        if ch in d:
            cur = d[ch]
        elif ch in "十百千":
            total += (cur or 1) * {"十": 10, "百": 100, "千": 1000}[ch]
            cur = 0
    return total + cur


def strip_chapter_prefix(title):
    return re.sub(r"^\s*第([0-9]+|[零一二三四五六七八九十百千两〇]+)[章回][\s：:、.．]*", "", title).strip()


# =====================================================================
#  v4 窗口：检查类
# =====================================================================
def make_tree(parent, cols, widths, height=18):
    f = ttk.Frame(parent)
    tv = ttk.Treeview(f, columns=cols, show="headings", height=height)
    for c, w in zip(cols, widths):
        tv.heading(c, text=c)
        tv.column(c, width=w, anchor="w", stretch=(w >= 200))
    sb = ttk.Scrollbar(f, command=tv.yview)
    tv.configure(yscrollcommand=sb.set)
    sb.pack(side="right", fill="y")
    tv.pack(side="left", fill="both", expand=True)
    return f, tv


def chapter_choices(app):
    return [f"{i}·{t}" for i, _, t, _ in app.chapter_list()]


class TextWindow:
    def __init__(self, app, title, text, size="640x560"):
        w = self.win = tk.Toplevel(app.root)
        w.title(title)
        w.geometry(size)
        self.t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11), padx=10, pady=8)
        sb = ttk.Scrollbar(w, command=self.t.yview)
        self.t.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.t.pack(fill="both", expand=True)
        self.t.insert("1.0", text)
        self.t.tag_configure("warn", foreground="#c62828")
        for i, ln in enumerate(text.splitlines(), 1):
            if ln.startswith("⚠"):
                self.t.tag_add("warn", f"{i}.0", f"{i}.end")


class CheckWindow:
    """一键扫当前节：套话、时代词、重复、章末总结、错别字、敏感词、知情边界、物价。"""

    def __init__(self, app):
        self.app = app
        if app.mode != "body" or not app.cur:
            messagebox.showinfo(APP_NAME, "先切到正文（Ctrl+E）再检查。")
            return
        w = self.win = tk.Toplevel(app.root)
        w.title("检查清单：双击一条跳到正文")
        w.geometry("760x560")
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        ttk.Label(top, text="只看：").pack(side="left")
        self.kind = tk.StringVar(value="全部")
        self.cb = ttk.Combobox(top, textvariable=self.kind, width=10, state="readonly")
        self.cb.pack(side="left")
        self.cb.bind("<<ComboboxSelected>>", lambda e: self.fill())
        ttk.Button(top, text="重新检查", command=self.run).pack(side="left", padx=6)
        ttk.Button(top, text="清除正文里的标记", command=lambda: app.editor.tag_remove("chk", "1.0", "end")).pack(side="left")
        ttk.Button(top, text="编辑检查表", command=app.cmd_edit_checklist).pack(side="left", padx=6)
        ttk.Button(top, text="一键去AI味", command=lambda: DeAIWindow(app)).pack(side="right")
        self.summary = tk.StringVar()
        ttk.Label(w, textvariable=self.summary, padding=(8, 0)).pack(fill="x")
        f, self.tv = make_tree(w, ("类型", "原文", "说明", "建议"), (80, 150, 360, 120))
        f.pack(fill="both", expand=True, padx=6, pady=6)
        self.tv.tag_configure("错误", foreground="#c62828")
        self.tv.bind("<Double-1>", self.jump)
        self.run()

    def run(self):
        app = self.app
        self.nid = app.cur
        text = app.editor.get("1.0", "end-1c")
        self.hits = check_chapter(text, app.checklist(), app.person_aliases(), app.extra_hits(text))
        ed = app.editor
        ed.tag_remove("chk", "1.0", "end")
        for h in self.hits:
            if h["end"] > h["start"]:
                ed.tag_add("chk", app.idx(h["start"]), app.idx(h["end"]))
        kinds = collections.Counter(h["kind"] for h in self.hits)
        self.cb["values"] = ["全部"] + list(kinds)
        self.summary.set(f"《{app.nodes[app.cur]['title']}》共 {len(self.hits)} 处：" +
                         "，".join(f"{k} {n}" for k, n in kinds.most_common()) if self.hits else "没扫出问题。")
        self.fill()

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        k = self.kind.get()
        for i, h in enumerate(self.hits):
            if k != "全部" and h["kind"] != k:
                continue
            self.tv.insert("", "end", iid=str(i), values=(h["kind"], h["text"], h["msg"], h["sugg"] or ""),
                           tags=(h["level"],))

    def jump(self, e=None):
        sel = self.tv.selection()
        if not sel:
            return
        h = self.hits[int(sel[0])]
        self.app.goto_node(self.nid, h["start"], h["end"] - h["start"])


class DeAIWindow:
    """一键去AI味：列出每一处改法，勾选后一次替换，Ctrl+Z 可整体撤销。"""

    def __init__(self, app):
        self.app = app
        if app.mode != "body" or not app.cur:
            messagebox.showinfo(APP_NAME, "先切到正文（Ctrl+E）。")
            return
        self.text = app.editor.get("1.0", "end-1c")
        self.props = propose_deai(self.text, app.checklist())
        if not self.props:
            messagebox.showinfo(APP_NAME, "没找到能自动改的地方。\n（更多问题用 F7 一键检查看清单，自己动手改。）")
            return
        w = self.win = tk.Toplevel(app.root)
        w.title("一键去AI味：点第一列勾选 / 取消，确认后一次改完")
        w.geometry("820x540")
        ttk.Label(w, text="默认只勾了稳妥的删改；带「?」的规则和时代词替换默认不勾，看过上下文再勾。"
                          "规则在「检查表」的 [去AI味] 分区里改。", padding=8, wraplength=780).pack(fill="x")
        f, self.tv = make_tree(w, ("改", "原文", "改成", "上下文", "原因"), (40, 140, 110, 400, 70))
        f.pack(fill="both", expand=True, padx=6)
        self.tv.bind("<Button-1>", self.toggle)
        for i, p in enumerate(self.props):
            ctx = self.text[max(0, p["start"] - 14):p["end"] + 14].replace("\n", " ")
            self.tv.insert("", "end", iid=str(i), values=("☑" if p["on"] else "☐", p["old"], p["new"] or "（删掉）",
                                                          ctx, p["why"]))
        bf = ttk.Frame(w)
        bf.pack(fill="x", padx=6, pady=6)
        ttk.Button(bf, text="全选", command=lambda: self.set_all(True)).pack(side="left")
        ttk.Button(bf, text="全不选", command=lambda: self.set_all(False)).pack(side="left", padx=6)
        ttk.Button(bf, text="改掉勾选的", command=self.apply).pack(side="right")

    def toggle(self, e):
        row = self.tv.identify_row(e.y)
        if not row:
            return
        if self.tv.identify_column(e.x) != "#1":
            self.app.goto_node(self.app.cur, self.props[int(row)]["start"],
                               self.props[int(row)]["end"] - self.props[int(row)]["start"])
            return
        p = self.props[int(row)]
        p["on"] = not p["on"]
        self.tv.set(row, "改", "☑" if p["on"] else "☐")

    def set_all(self, v):
        for i, p in enumerate(self.props):
            p["on"] = v
            self.tv.set(str(i), "改", "☑" if v else "☐")

    def apply(self):
        if self.app.editor.get("1.0", "end-1c") != self.text:
            messagebox.showinfo(APP_NAME, "正文在这期间改过了，请关掉这个窗口重新打开。")
            return
        n = sum(1 for p in self.props if p["on"])
        self.app.replace_editor_text(apply_props(self.text, self.props))
        self.app.status.set(f"去AI味：改了 {n} 处（Ctrl+Z 可一步撤销）")
        self.win.destroy()


class TypesetWindow:
    def __init__(self, app):
        self.app = app
        w = self.win = tk.Toplevel(app.root)
        w.title("一键排版")
        w.geometry("380x270")
        w.transient(app.root)
        self.indent = tk.BooleanVar(value=False)
        self.blank = tk.BooleanVar(value=False)
        self.punct = tk.BooleanVar(value=True)
        self.scope = tk.StringVar(value="当前节")
        for t, v in (("段首空两格（一般写作时不用，导出时再加）", self.indent), ("段与段之间空一行", self.blank),
                     ("统一中文标点（半角→全角、省略号、引号）", self.punct)):
            ttk.Checkbutton(w, text=t, variable=v).pack(anchor="w", padx=12, pady=4)
        ttk.Label(w, text="另外总会：去掉行首行尾空格、删除多余空行。").pack(anchor="w", padx=12, pady=4)
        f = ttk.Frame(w)
        f.pack(anchor="w", padx=12, pady=6)
        for s in ("当前节", "全书"):
            ttk.Radiobutton(f, text=s, value=s, variable=self.scope).pack(side="left", padx=4)
        ttk.Button(w, text="排版", command=self.run).pack(pady=10)

    def run(self):
        app = self.app
        kw = dict(indent=self.indent.get(), blank=self.blank.get(), punct=self.punct.get())
        if self.scope.get() == "当前节":
            if app.mode != "body" or not app.cur:
                return
            new, n = typeset(app.editor.get("1.0", "end-1c"), **kw)
            app.replace_editor_text(new)
            app.status.set(f"排好了（标点改了 {n} 处），Ctrl+Z 可撤销")
        else:
            if not messagebox.askyesno(APP_NAME, "全书每一节都按这个排版。\n改之前每节都会先存一个历史版本，可以在「时光机」里退回。继续吗？"):
                return
            app.sync_editor()
            cnt = 0
            for nid in app.nodes:
                old = app.bodies.get(nid, "")
                if not old.strip():
                    continue
                if app.path:
                    app.snapshot(nid, force=True)
                new, _ = typeset(old, **kw)
                if new != old:
                    app.bodies[nid] = new
                    app.wc[nid] = count_words(new)
                    app.changed_bodies.add(nid)
                    cnt += 1
            app.load_node(app.cur)
            app.mark_dirty()
            messagebox.showinfo(APP_NAME, f"排好了 {cnt} 节。")
        self.win.destroy()


class SeamWindow:
    def __init__(self, app):
        self.app = app
        self.chs = app.chapter_list()
        if len(self.chs) < 2:
            messagebox.showinfo(APP_NAME, "至少要有两章。")
            return
        w = self.win = tk.Toplevel(app.root)
        w.title("接缝检查：道具、钱、时间、人物位置")
        w.geometry("720x600")
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        names = chapter_choices(app)
        no = app.chapter_no() or 1
        no = min(no, len(names) - 1)
        self.a = ttk.Combobox(top, values=names, width=26, state="readonly")
        self.a.current(no - 1)
        self.a.pack(side="left")
        ttk.Label(top, text=" 和下一章 ").pack(side="left")
        self.a.bind("<<ComboboxSelected>>", lambda e: self.run())
        ttk.Button(top, text="上一对", command=lambda: self.shift(-1)).pack(side="left", padx=4)
        ttk.Button(top, text="下一对", command=lambda: self.shift(1)).pack(side="left")
        self.t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11), padx=10, pady=8)
        self.t.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.t.tag_configure("warn", foreground="#c62828")
        self.run()

    def shift(self, d):
        i = self.a.current() + d
        if 0 <= i < len(self.chs) - 1:
            self.a.current(i)
            self.run()

    def run(self):
        i = self.a.current()
        _, _, ta, xa = self.chs[i]
        _, _, tb, xb = self.chs[i + 1]
        rep = seam_report(ta, xa, tb, xb, self.app.wiki)
        set_text(self.t, rep)
        for k, ln in enumerate(rep.splitlines(), 1):
            if ln.startswith("⚠"):
                self.t.tag_add("warn", f"{k}.0", f"{k}.end")


class BookCheckWindow:
    """全书体检：每章字数、状态、对话占比、段长、爽点、章末一句和钩子强弱。"""

    def __init__(self, app):
        self.app = app
        w = self.win = tk.Toplevel(app.root)
        w.title("全书体检（双击一章跳过去）")
        w.geometry("1080x600")
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        ttk.Label(top, text="主角名：").pack(side="left")
        self.pro = tk.StringVar(value=app.ext.get("protagonist", ""))
        ttk.Entry(top, textvariable=self.pro, width=10).pack(side="left")
        ttk.Button(top, text="投稿体检（前三章）", command=self.sub).pack(side="left", padx=6)
        ttk.Button(top, text="刷新", command=self.run).pack(side="left")
        self.summary = tk.StringVar()
        ttk.Label(top, textvariable=self.summary).pack(side="left", padx=12)
        cols = ("序", "章名", "状态", "字数", "对话", "平均段长", "爽点", "钩子", "章末最后一句")
        f, self.tv = make_tree(w, cols, (40, 150, 60, 70, 55, 70, 50, 80, 420), 22)
        f.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.tv.tag_configure("low", foreground="#c62828")
        self.tv.tag_configure("weak", background="#fff0f0")
        self.tv.bind("<Double-1>", self.jump)
        self.run()

    def sub(self):
        self.app.ext["protagonist"] = self.pro.get().strip()
        self.app.mark_dirty()
        self.app.cmd_submission_check()

    def run(self):
        app = self.app
        cl = app.checklist()
        lo = (app.ext.get("wc_range") or [2000, 2500])[0]
        cool = collections.Counter(to_int(r.get("章")) for r in app.table("爽点"))
        self.tv.delete(*self.tv.get_children())
        tot, short, weak = 0, 0, 0
        for i, nid, title, text in app.chapter_list():
            m = chapter_metrics(text)
            hs = hook_strength(m["last"], cl)
            tags = []
            if m["words"] and m["words"] < lo:
                tags.append("low")
                short += 1
            if hs.startswith("弱") or hs == "空":
                tags.append("weak")
                weak += 1
            tot += m["words"]
            self.tv.insert("", "end", iid=nid, tags=tags, values=(
                i, title, app.ext["status"].get(nid, ""), m["words"], f"{m['dialog']:.0%}", f"{m['avg']:.0f}",
                cool.get(i, 0) or "", hs, m["last"][:60]))
        n = len(app.chapters())
        self.summary.set(f"{n} 章 · {tot:,} 字 · 低于 {lo} 字 {short} 章 · 章末偏弱 {weak} 章")

    def jump(self, e=None):
        sel = self.tv.selection()
        if sel:
            self.app.goto_node(sel[0])


class PhraseWindow:
    def __init__(self, app):
        chs = [(t, x) for _, _, t, x in app.chapter_list()]
        rows = phrase_report(chs, app.checklist().get("句式", []))
        w = tk.Toplevel(app.root)
        w.title("重复句式（全书）：句式在检查表 [句式] 分区里加")
        w.geometry("640x480")
        f, tv = make_tree(w, ("句式", "全书次数", "每万字", "最近两次相隔", "出现在"), (160, 80, 70, 110, 200))
        f.pack(fill="both", expand=True, padx=6, pady=6)
        tv.tag_configure("warn", foreground="#c62828")
        for r in rows:
            tv.insert("", "end", values=(r["phrase"], r["count"], f"{r['per10k']:.1f}",
                                         f"{r['min_gap']} 字" if r["min_gap"] is not None else "", r["where"]),
                      tags=("warn",) if r["warn"] else ())
        ttk.Label(w, text="红色：每万字 3 次以上，或两次相隔不到 800 字。全书搜索（Ctrl+Shift+F）能逐个找出来。",
                  padding=6).pack(fill="x")


class AppearanceWindow:
    def __init__(self, app):
        self.app = app
        w = self.win = tk.Toplevel(app.root)
        w.title("人物出场表（人物取自资料库，含「别名/称呼」）")
        w.geometry("940x520")
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        ttk.Label(top, text="缺席超过").pack(side="left")
        self.n = tk.IntVar(value=app.ext.get("absent_warn", 10))
        ttk.Spinbox(top, from_=1, to=200, textvariable=self.n, width=5, command=self.run).pack(side="left")
        ttk.Label(top, text="章标红").pack(side="left")
        ttk.Button(top, text="刷新", command=self.run).pack(side="left", padx=6)
        cols = ("人物", "出场章数", "首次", "最近", "已缺席", "最近 40 章（█ 出场　· 没出场）")
        f, self.tv = make_tree(w, cols, (100, 70, 50, 50, 60, 560))
        f.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        self.tv.tag_configure("warn", foreground="#c62828")
        self.run()

    def run(self):
        app = self.app
        try:
            app.ext["absent_warn"] = int(self.n.get())
        except (tk.TclError, ValueError):
            pass
        persons = person_names(app.wiki)
        if not persons:
            messagebox.showinfo(APP_NAME, "资料库「人物」里还没有人。")
            return
        chs = [(t, x) for _, _, t, x in app.chapter_list()]
        upto = app.latest_written_no() or len(chs)
        rows = appearance_table(chs[:upto], persons)
        self.tv.delete(*self.tv.get_children())
        for r in rows:
            spark = "".join("█" if c else "·" for c in r["counts"][-40:])
            warn = r["absent"] is not None and r["absent"] >= app.ext["absent_warn"]
            self.tv.insert("", "end", values=(r["name"], r["chapters"], r["first"] or "-", r["last"] or "-",
                                              f"{r['absent']} 章" if r["absent"] is not None else "未出场", spark),
                           tags=("warn",) if warn else ())


# =====================================================================
#  v4 窗口：账本、蓝图、卡片墙、时光机、回收站、日历、投稿导出、关系图、AI
# =====================================================================
class RowDialog:
    def __init__(self, app, title, cols, row, on_ok):
        self.app, self.cols, self.on_ok = app, cols, on_ok
        w = self.win = tk.Toplevel(app.root)
        w.title(title)
        w.transient(app.root)
        w.geometry("480x" + str(110 + 46 * len(cols) + 80 * sum(1 for _, k in cols if k == "long")))
        self.vars = {}
        for i, (name, kind) in enumerate(cols):
            ttk.Label(w, text=name).grid(row=i, column=0, sticky="nw", padx=8, pady=6)
            val = row.get(name, "")
            if isinstance(kind, list):
                v = tk.StringVar(value=val or kind[0])
                ttk.Combobox(w, textvariable=v, values=kind, width=40).grid(row=i, column=1, sticky="ew", padx=8)
                self.vars[name] = v
            elif kind == "long":
                t = tk.Text(w, height=4, wrap="char", font=(FONT_FAMILY, 10))
                t.insert("1.0", val)
                t.grid(row=i, column=1, sticky="ew", padx=8, pady=4)
                self.vars[name] = t
            else:
                v = tk.StringVar(value=val)
                ttk.Entry(w, textvariable=v, width=42).grid(row=i, column=1, sticky="ew", padx=8)
                self.vars[name] = v
        w.columnconfigure(1, weight=1)
        ttk.Button(w, text="确定", command=self.ok).grid(row=len(cols), column=1, sticky="e", padx=8, pady=10)

    def ok(self):
        row = {}
        for name, v in self.vars.items():
            row[name] = (v.get("1.0", "end-1c") if isinstance(v, tk.Text) else v.get()).strip()
        self.on_ok(row)
        self.win.destroy()


class LedgerWindow:
    """账本：伏笔/欠账、判词、人物状态、知情边界、物价历法、称呼、距离、境界、关系、爽点。"""

    def __init__(self, app, key=None):
        self.app = app
        w = self.win = tk.Toplevel(app.root)
        w.title("账本（双击编辑；表格存在作品里，跟着作品走）")
        w.geometry("1000x600")
        self.nb = ttk.Notebook(w)
        self.nb.pack(fill="both", expand=True, padx=6, pady=6)
        self.tabs = {}
        for k, label, cols in LEDGER_TABLES:
            t = TableTab(self, k, label, cols)
            self.nb.add(t.frame, text=label)
            self.tabs[k] = t
        if key in self.tabs:
            self.nb.select(self.tabs[key].frame)


class TableTab:
    def __init__(self, lw, key, label, cols):
        self.lw, self.app, self.key, self.cols = lw, lw.app, key, cols
        self.frame = f = ttk.Frame(lw.nb)
        top = ttk.Frame(f)
        top.pack(fill="x", pady=4)
        for t, fn in (("新增", self.add), ("编辑", self.edit), ("删除", self.delete),
                      ("上移", lambda: self.move(-1)), ("下移", lambda: self.move(1))):
            ttk.Button(top, text=t, width=5, command=fn).pack(side="left", padx=1)
        ttk.Label(top, text="  筛选：").pack(side="left")
        self.q = tk.StringVar()
        ttk.Entry(top, textvariable=self.q, width=12).pack(side="left")
        self.q.trace_add("write", lambda *a: self.fill())
        self.upto = tk.StringVar()
        if key in ("人物状态", "知情", "境界", "关系", "伏笔"):
            ttk.Label(top, text="  写到第").pack(side="left")
            sp = ttk.Spinbox(top, from_=0, to=9999, textvariable=self.upto, width=5, command=self.fill)
            sp.pack(side="left")
            sp.bind("<KeyRelease>", lambda e: self.fill())
            ttk.Label(top, text="章时的样子（空=全部）").pack(side="left")
        self.only = tk.BooleanVar(value=False)
        if key == "判词":
            ttk.Button(top, text="粘贴导入判词", command=self.paste).pack(side="left", padx=8)
            ttk.Checkbutton(top, text="只看待处理", variable=self.only, command=self.fill).pack(side="left")
        if key == "关系":
            ttk.Button(top, text="画关系图", command=lambda: GraphWindow(self.app)).pack(side="left", padx=8)
        if key == "伏笔":
            ttk.Button(top, text="伏笔×章节 一览", command=self.matrix).pack(side="left", padx=8)
        self.info = tk.StringVar()
        ttk.Label(f, textvariable=self.info, padding=(4, 0)).pack(fill="x")
        names = [c for c, _ in cols] + (["进度"] if key == "伏笔" else [])
        widths = [300 if k == "long" else 90 for _, k in cols] + ([110] if key == "伏笔" else [])
        tf, self.tv = make_tree(f, names, widths)
        tf.pack(fill="both", expand=True)
        self.tv.tag_configure("red", foreground="#c62828")
        self.tv.tag_configure("done", foreground="#8a8a8a")
        self.tv.bind("<Double-1>", self.on_double)
        self.fill()

    def rows(self):
        return self.app.table(self.key)

    def chapter_col(self):
        for c, k in self.cols:
            if k == "int" and ("章" in c):
                return c
        return None

    def visible(self):
        rows = list(enumerate(self.rows()))
        q = self.q.get().strip()
        if q:
            rows = [(i, r) for i, r in rows if any(q in str(v) for v in r.values())]
        if self.only.get():
            rows = [(i, r) for i, r in rows if r.get("状态", "待处理") == "待处理"]
        n = to_int(self.upto.get())
        if n:
            if self.key == "伏笔":
                rows = [(i, r) for i, r in rows if (to_int(r.get("埋设章")) or 0) <= n]
            elif self.key == "人物状态":
                latest = {}
                for i, r in rows:
                    c = to_int(r.get("章")) or 0
                    if c <= n and (r.get("人物") not in latest or c >= (to_int(latest[r["人物"]][1].get("章")) or 0)):
                        latest[r.get("人物")] = (i, r)
                rows = sorted(latest.values())
            else:
                col = self.chapter_col()
                rows = [(i, r) for i, r in rows if (to_int(r.get(col)) or 0) <= n]
        return rows

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        latest = self.app.latest_written_no()
        overdue = pending = 0
        for i, r in self.visible():
            vals = [r.get(c, "") for c, _ in self.cols]
            tags = []
            if self.key == "伏笔":
                plan, got = to_int(r.get("计划回收章")), to_int(r.get("回收章"))
                if got:
                    prog = f"已回收（拖 {got - (to_int(r.get('埋设章')) or got)} 章）"
                    tags.append("done")
                elif plan and latest > plan:
                    prog = f"逾期 {latest - plan} 章"
                    tags.append("red")
                    overdue += 1
                elif plan:
                    prog = f"还剩 {plan - latest} 章"
                else:
                    prog = "未定回收章"
                vals.append(prog)
            if self.key == "判词":
                if r.get("状态", "待处理") == "待处理":
                    pending += 1
                else:
                    tags.append("done")
            if self.key == "称呼" and ("待定" in "".join(vals) or "?" in "".join(vals) or "？" in "".join(vals)):
                tags.append("red")
            vals = [str(v).replace("\n", " ") for v in vals]
            self.tv.insert("", "end", iid=str(i), values=vals, tags=tags)
        if self.key == "伏笔":
            self.info.set(f"已写到第 {latest} 章。逾期没回收：{overdue} 条（红色）。正文里选中文字右键可快速记一笔。")
        elif self.key == "判词":
            total = len(self.rows())
            self.info.set(f"共 {total} 条，待处理 {sum(1 for r in self.rows() if r.get('状态', '待处理') == '待处理')} 条。"
                          f"双击「状态」那一格直接打勾（待处理 → 已改）。")
        elif self.key == "知情":
            self.info.set("填了「关键词」后，F7 检查会提醒：还不该知道的人在对白里提到了这件事。")
        elif self.key == "物价":
            self.info.set("类别选「物价」并填好事项和数值，F7 检查会核对正文里同一事项的钱数。")
        elif self.key == "爽点":
            self.info.set("正文里右键「把本段标为爽点」会自动记到这里；全书体检里能看每章几个爽点。")
        elif self.key == "称呼":
            self.info.set("备注写「待定」的会标红，比如还没定的全名，免得忘了。")
        else:
            self.info.set("")

    def sel(self):
        s = self.tv.selection()
        return int(s[0]) if s else None

    def on_double(self, e):
        i = self.sel()
        if i is None:
            return
        if self.key == "判词" and self.tv.identify_column(e.x) == "#1":
            r = self.rows()[i]
            r["状态"] = "已改" if r.get("状态", "待处理") == "待处理" else "待处理"
            self.app.mark_dirty()
            self.fill()
            return
        self.edit()

    def default_row(self):
        row = {}
        no = self.app.chapter_no()
        for c, k in self.cols:
            if k == "int" and no and c in ("埋设章", "对应章", "章", "从第几章知道", "出处章", "从第几章"):
                row[c] = str(no)
        return row

    def add(self):
        def ok(row):
            self.rows().append(row)
            self.app.mark_dirty()
            self.fill()
        RowDialog(self.app, "新增", self.cols, self.default_row(), ok)

    def edit(self):
        i = self.sel()
        if i is None:
            return

        def ok(row):
            self.rows()[i] = row
            self.app.mark_dirty()
            self.fill()
        RowDialog(self.app, "编辑", self.cols, self.rows()[i], ok)

    def delete(self):
        i = self.sel()
        if i is not None and messagebox.askyesno(APP_NAME, "删除这一行吗？", parent=self.lw.win):
            del self.rows()[i]
            self.app.mark_dirty()
            self.fill()

    def move(self, d):
        i = self.sel()
        rs = self.rows()
        if i is None or not 0 <= i + d < len(rs):
            return
        rs[i], rs[i + d] = rs[i + d], rs[i]
        self.app.mark_dirty()
        self.fill()
        self.tv.selection_set(str(i + d))

    def paste(self):
        w = tk.Toplevel(self.lw.win)
        w.title("把判词整段粘进来（按编号或按行自动分条）")
        w.geometry("560x420")
        t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11))
        t.pack(fill="both", expand=True, padx=6, pady=6)
        f = ttk.Frame(w)
        f.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Label(f, text="来源/轮次：").pack(side="left")
        src = tk.StringVar(value=time.strftime("%m-%d") + " 判词")
        ttk.Entry(f, textvariable=src, width=16).pack(side="left")

        def go():
            items = split_judgments(t.get("1.0", "end-1c"))
            no = str(self.app.chapter_no() or "")
            for it in items:
                self.rows().append({"状态": "待处理", "条目": it, "对应章": no, "来源": src.get(), "备注": ""})
            self.app.mark_dirty()
            self.fill()
            w.destroy()
            messagebox.showinfo(APP_NAME, f"导入了 {len(items)} 条。改完一条，双击它的「状态」打勾。", parent=self.lw.win)
        ttk.Button(f, text="导入", command=go).pack(side="right")

    def matrix(self):
        n = max(self.app.latest_written_no(), 1)
        lines = ["每行一条伏笔：埋 ◆　等待 ─　计划回收 ◎　回收 ●　逾期 ✗", ""]
        for r in self.rows():
            a, p, g = to_int(r.get("埋设章")), to_int(r.get("计划回收章")), to_int(r.get("回收章"))
            end = max(n, p or 0, g or 0)
            bar = ""
            for c in range(1, end + 1):
                if c == a:
                    ch = "◆"
                elif g and c == g:
                    ch = "●"
                elif p and c == p:
                    ch = "◎"
                elif a and c > a and (g is None or c < g) and (c <= n):
                    ch = "✗" if (p and c > p and not g) else "─"
                else:
                    ch = "·"
                bar += ch
            lines.append(f"{r.get('内容', '')[:12]:<12}  {bar}")
        TextWindow(self.app, "伏笔×章节", "\n".join(lines), "900x500")


class BlueprintWindow:
    def __init__(self, app):
        self.app = app
        nid = app.ancestor_of_type(app.cur, "chapter") if app.cur else None
        if not nid:
            messagebox.showinfo(APP_NAME, "先在目录里选一章。")
            return
        w = self.win = tk.Toplevel(app.root)
        w.geometry("520x560")
        self.title = tk.StringVar()
        ttk.Label(w, textvariable=self.title, font=(FONT_FAMILY, 12, "bold"), padding=8).pack(anchor="w")
        f = ttk.Frame(w)
        f.pack(fill="both", expand=True, padx=8)
        ttk.Label(f, text="状态").grid(row=0, column=0, sticky="w", pady=4)
        self.st = tk.StringVar()
        cb = ttk.Combobox(f, textvariable=self.st, values=[""] + STATUS_LIST, state="readonly", width=10)
        cb.grid(row=0, column=1, sticky="w")
        cb.bind("<<ComboboxSelected>>", lambda e: self.save())
        self.boxes = {}
        for i, k in enumerate(BLUEPRINT_FIELDS, 1):
            ttk.Label(f, text=k).grid(row=i, column=0, sticky="nw", pady=4)
            t = tk.Text(f, height=3 if k != "备注" else 4, wrap="char", font=(FONT_FAMILY, 11))
            t.grid(row=i, column=1, sticky="nsew", pady=4)
            t.bind("<KeyRelease>", lambda e: self.save())
            self.boxes[k] = t
        f.columnconfigure(1, weight=1)
        bf = ttk.Frame(w)
        bf.pack(fill="x", padx=8, pady=8)
        ttk.Button(bf, text="◀ 上一章", command=lambda: self.shift(-1)).pack(side="left")
        ttk.Button(bf, text="下一章 ▶", command=lambda: self.shift(1)).pack(side="left", padx=6)
        ttk.Button(bf, text="打开这一章", command=lambda: app.goto_node(self.nid)).pack(side="right")
        self.show(nid)

    def show(self, nid):
        self.nid = nid
        bp = self.app.ext["blueprint"].get(nid, {})
        self.win.title("本章蓝图：动笔前填好，写完对照")
        self.title.set(f"第 {self.app.chapter_no(nid)} 章　{self.app.nodes[nid]['title']}")
        self.st.set(self.app.ext["status"].get(nid, ""))
        for k, t in self.boxes.items():
            set_text(t, bp.get(k, ""))

    def save(self):
        if self.nid not in self.app.nodes:
            return
        self.app.ext["blueprint"][self.nid] = {k: t.get("1.0", "end-1c") for k, t in self.boxes.items()}
        if self.st.get():
            self.app.ext["status"][self.nid] = self.st.get()
        else:
            self.app.ext["status"].pop(self.nid, None)
        self.app.refresh_marks()
        self.app.mark_dirty()

    def shift(self, d):
        chs = self.app.chapters()
        if self.nid in chs:
            i = chs.index(self.nid) + d
            if 0 <= i < len(chs):
                self.show(chs[i])


class CardWall:
    """卡片墙：每章一张卡，拖到另一张卡上就排到它前面；单击打开。"""
    W, H, PAD = 210, 130, 12

    def __init__(self, app):
        self.app = app
        w = self.win = tk.Toplevel(app.root)
        w.title("卡片墙：拖动卡片调整章序，双击打开这一章")
        w.geometry("1120x720")
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        ttk.Label(top, text="看哪一卷：").pack(side="left")
        self.vols = [n for n in app.walk() if app.nodes[n]["type"] == "volume"]
        self.vol = ttk.Combobox(top, state="readonly", width=24,
                                values=["全部"] + [app.nodes[v]["title"] for v in self.vols])
        self.vol.current(0)
        self.vol.pack(side="left")
        self.vol.bind("<<ComboboxSelected>>", lambda e: self.draw())
        ttk.Label(top, text="　卡片颜色＝状态，字数颜色＝字数线").pack(side="left")
        self.c = tk.Canvas(w, bg="#f3f1ea", highlightthickness=0)
        sb = ttk.Scrollbar(w, command=self.c.yview)
        self.c.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.c.pack(fill="both", expand=True)
        self.c.bind("<Configure>", lambda e: self.draw())
        self.c.bind("<ButtonPress-1>", self.press)
        self.c.bind("<B1-Motion>", self.motion)
        self.c.bind("<ButtonRelease-1>", self.release)
        self.c.bind("<Double-1>", self.open)
        self.c.bind("<MouseWheel>", lambda e: self.c.yview_scroll(-1 if e.delta > 0 else 1, "units"))
        self.drag = None
        self.draw()

    def items(self):
        i = self.vol.current()
        chs = self.app.chapters()
        if i <= 0:
            return chs
        v = self.vols[i - 1]
        return [n for n in chs if self.app.ancestor_of_type(n, "volume") == v]

    def draw(self):
        app, c = self.app, self.c
        c.delete("all")
        self.pos = {}
        cols = max(1, (c.winfo_width() - self.PAD) // (self.W + self.PAD))
        lo, hi = (app.ext.get("wc_range") or [2000, 2500])[:2]
        allc = app.chapters()
        for k, nid in enumerate(self.items()):
            x = self.PAD + (k % cols) * (self.W + self.PAD)
            y = self.PAD + (k // cols) * (self.H + self.PAD)
            st = app.ext["status"].get(nid, "")
            bg = {"改稿中": "#fff4c2", "定稿": "#dcf2dc"}.get(st, "#ffffff")
            c.create_rectangle(x, y, x + self.W, y + self.H, fill=bg, outline="#c9c4b5", tags=(nid, "card"))
            no = allc.index(nid) + 1
            c.create_text(x + 10, y + 10, anchor="nw", text=f"{no}. {app.nodes[nid]['title']}"[:16],
                          font=(FONT_FAMILY, 11, "bold"), tags=(nid,))
            w = app.totals.get(nid, 0)
            col = "#d03030" if w and w < lo else ("#b06000" if w > hi else "#2e7d32")
            c.create_text(x + self.W - 10, y + 12, anchor="ne", text=f"{w:,}", fill=col,
                          font=(FONT_FAMILY, 9), tags=(nid,))
            bp = app.ext["blueprint"].get(nid, {})
            gist = bp.get("小目标") or app.nodes[nid]["outline"] or "（还没写梗概：Ctrl+B 填蓝图）"
            hook = bp.get("悬念钩子", "")
            txt = gist.strip().replace("\n", " ")[:46] + (f"\n钩子：{hook.strip()[:18]}" if hook.strip() else "")
            c.create_text(x + 10, y + 36, anchor="nw", text=txt, width=self.W - 20, fill="#444444",
                          font=(FONT_FAMILY, 9), tags=(nid,))
            if st:
                c.create_text(x + 10, y + self.H - 8, anchor="sw", text=STATUS_MARK[st] + " " + st,
                              font=(FONT_FAMILY, 9), fill="#666666", tags=(nid,))
            self.pos[nid] = (x, y)
        rows = (len(self.pos) + cols - 1) // cols
        c.configure(scrollregion=(0, 0, c.winfo_width(), self.PAD + rows * (self.H + self.PAD)))

    def at(self, e):
        x, y = self.c.canvasx(e.x), self.c.canvasy(e.y)
        for nid, (cx, cy) in self.pos.items():
            if cx <= x <= cx + self.W and cy <= y <= cy + self.H:
                return nid
        return None

    def press(self, e):
        nid = self.at(e)
        self.drag = (nid, self.c.canvasx(e.x), self.c.canvasy(e.y)) if nid else None

    def motion(self, e):
        if self.drag:
            nid, x0, y0 = self.drag
            x, y = self.c.canvasx(e.x), self.c.canvasy(e.y)
            self.c.move(nid, x - x0, y - y0)
            self.c.tag_raise(nid)
            self.drag = (nid, x, y)

    def release(self, e):
        if not self.drag:
            return
        src = self.drag[0]
        self.drag = None
        dst = self.at(e) if True else None
        dst = None
        x, y = self.c.canvasx(e.x), self.c.canvasy(e.y)
        for nid, (cx, cy) in self.pos.items():
            if nid != src and cx <= x <= cx + self.W and cy <= y <= cy + self.H:
                dst = nid
        if dst and dst != src:
            app = self.app
            parent = app.tree.parent(dst)
            idx = app.tree.index(dst)
            if app.tree.parent(src) == parent and app.tree.index(src) < idx:
                idx -= 0
            app.tree.move(src, parent, idx)
            app.mark_dirty()
            app.update_status()
        self.draw()

    def open(self, e):
        nid = self.at(e)
        if nid:
            self.app.goto_node(nid)


class HistoryWindow:
    def __init__(self, app):
        self.app = app
        if not app.cur or not app.path:
            messagebox.showinfo(APP_NAME, "先保存作品（Ctrl+S），之后每改约 100 字自动留一个版本。")
            return
        app.sync_editor()
        self.nid = app.cur
        self.snaps = app.snapshots(self.nid)
        w = self.win = tk.Toplevel(app.root)
        w.title(f"时光机：{app.nodes[self.nid]['title']}（每改约 100 字留一版）")
        w.geometry("980x600")
        f, self.tv = make_tree(w, ("时间", "字数"), (150, 70))
        f.pack(side="left", fill="y", padx=6, pady=6)
        right = ttk.Frame(w)
        right.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        bf = ttk.Frame(right)
        bf.pack(fill="x")
        ttk.Button(bf, text="和现在对比", command=self.diff).pack(side="left")
        ttk.Button(bf, text="恢复成这一版", command=self.restore).pack(side="left", padx=6)
        self.t = tk.Text(right, wrap="char", font=(FONT_FAMILY, 11))
        self.t.pack(fill="both", expand=True, pady=4)
        self.t.tag_configure("add", background="#d7f5d7")
        self.t.tag_configure("del", background="#ffd6d6", overstrike=True)
        for s in self.snaps:
            txt = read_text(os.path.join(app.hist_dir(self.nid), s))
            label = f"{s[:4]}-{s[4:6]}-{s[6:8]} {s[9:11]}:{s[11:13]}:{s[13:15]}"
            self.tv.insert("", "end", iid=s, values=(label, count_words(txt)))
        self.tv.bind("<<TreeviewSelect>>", lambda e: self.preview())
        if not self.snaps:
            self.t.insert("1.0", "这一节还没有历史版本。保存后每改约 100 字会自动留一版。")

    def cur_text(self):
        s = self.tv.selection()
        return read_text(os.path.join(self.app.hist_dir(self.nid), s[0])) if s else None

    def preview(self):
        x = self.cur_text()
        if x is not None:
            set_text(self.t, x)

    def diff(self):
        old = self.cur_text()
        if old is None:
            return
        now = self.app.bodies.get(self.nid, "")
        self.t.delete("1.0", "end")
        for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, old, now, autojunk=False).get_opcodes():
            if op == "equal":
                self.t.insert("end", now[j1:j2])
            else:
                if i2 > i1:
                    self.t.insert("end", old[i1:i2], "del")
                if j2 > j1:
                    self.t.insert("end", now[j1:j2], "add")
        self.t.insert("1.0", "绿色＝现在有、那一版没有；红色删除线＝那一版有、现在没了\n\n")

    def restore(self):
        old = self.cur_text()
        if old is None or not messagebox.askyesno(APP_NAME, "把正文换成这一版吗？（现在的会先存一版，也可以 Ctrl+Z）",
                                                  parent=self.win):
            return
        self.app.snapshot(self.nid, force=True)
        self.app.goto_node(self.nid)
        self.app.replace_editor_text(old)
        self.win.destroy()


class TrashWindow:
    def __init__(self, app):
        self.app = app
        w = self.win = tk.Toplevel(app.root)
        w.title("回收站：删掉的卷/章/场景都在这里")
        w.geometry("640x420")
        f, self.tv = make_tree(w, ("删除时间", "标题", "原来在", "字数"), (130, 220, 160, 70))
        f.pack(fill="both", expand=True, padx=6, pady=6)
        bf = ttk.Frame(w)
        bf.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Button(bf, text="恢复", command=self.restore).pack(side="left")
        ttk.Button(bf, text="彻底删除", command=self.purge).pack(side="left", padx=6)
        self.fill()

    def fill(self):
        self.tv.delete(*self.tv.get_children())
        for i, t in enumerate(self.app.load_trash()):
            self.tv.insert("", "end", iid=str(i), values=(t["time"], t["item"]["title"], t.get("parent_title", ""),
                                                          t.get("words", 0)))

    def restore(self):
        s = self.tv.selection()
        if s:
            self.app.restore_trash(int(s[0]))
            self.fill()

    def purge(self):
        s = self.tv.selection()
        if s and messagebox.askyesno(APP_NAME, "彻底删除后就找不回来了（每日备份里可能还有）。确定吗？", parent=self.win):
            del self.app.load_trash()[int(s[0])]
            self.app.save_trash()
            self.fill()


class CalendarWindow:
    def __init__(self, app):
        w = tk.Toplevel(app.root)
        w.title("存稿日历：最近 26 周")
        w.geometry("760x330")
        data = daily_written(app.meta, app.ext)
        goal = app.meta.get("daily_goal", 2000) or 2000
        c = tk.Canvas(w, bg="white", highlightthickness=0)
        c.pack(fill="both", expand=True)
        end = datetime.date.today()
        start = end - datetime.timedelta(days=end.weekday() + 7 * 25)
        sz = 20
        for k in range((end - start).days + 1):
            d = start + datetime.timedelta(days=k)
            v = data.get(d.isoformat(), 0)
            col = "#ebedf0" if v <= 0 else ("#c6e48b" if v < goal / 2 else ("#7bc96f" if v < goal else "#239a3b"))
            x, y = 50 + (k // 7) * (sz + 3), 30 + (k % 7) * (sz + 3)
            c.create_rectangle(x, y, x + sz, y + sz, fill=col, outline="")
        for i, t in enumerate("一二三四五六日"):
            c.create_text(36, 30 + i * (sz + 3) + sz / 2, text=t, font=(FONT_FAMILY, 9))
        days = sorted(d for d, v in data.items() if v > 0)
        streak, d = 0, end
        while data.get(d.isoformat(), 0) > 0 or (d == end and streak == 0 and data.get(d.isoformat(), 0) == 0 and False):
            streak += 1
            d -= datetime.timedelta(days=1)
        gap = (end - datetime.date.fromisoformat(days[-1])).days if days else None
        month = sum(v for k, v in data.items() if k[:7] == end.isoformat()[:7])
        info = (f"连续写了 {streak} 天　·　本月 {month:,} 字　·　达标 {sum(1 for v in data.values() if v >= goal)} 天"
                + (f"　·　已经 {gap} 天没写了" if gap else "") + f"\n颜色：浅＝不到目标一半，中＝不到目标，深＝达标（目标 {goal} 字）")
        c.create_text(50, 210, anchor="nw", text=info, font=(FONT_FAMILY, 10))


class SubmitExportWindow:
    def __init__(self, app):
        self.app = app
        app.sync_editor()
        if not chapter_choices(app):
            messagebox.showinfo(APP_NAME, "还没有章节，先在目录里建一章。")
            return
        w = self.win = tk.Toplevel(app.root)
        w.title("一键导出投稿格式：复制后直接粘到作者后台")
        w.geometry("760x620")
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        names = chapter_choices(app)
        self.a = ttk.Combobox(top, values=names, state="readonly", width=20)
        self.b = ttk.Combobox(top, values=names, state="readonly", width=20)
        no = min(max((app.chapter_no() or 1) - 1, 0), len(names) - 1)
        self.a.current(no)
        self.b.current(no)
        ttk.Label(top, text="从").pack(side="left")
        self.a.pack(side="left")
        ttk.Label(top, text="到").pack(side="left")
        self.b.pack(side="left")
        opt = ttk.Frame(w)
        opt.pack(fill="x", padx=6)
        self.num = tk.BooleanVar(value=True)
        self.indent = tk.BooleanVar(value=True)
        self.blank = tk.BooleanVar(value=False)
        self.title = tk.BooleanVar(value=True)
        for t, v in (("标题自动编号「第N章 标题」", self.num), ("段首空两格", self.indent),
                     ("段间空一行", self.blank), ("带章节标题", self.title)):
            ttk.Checkbutton(opt, text=t, variable=v, command=self.build).pack(side="left", padx=4)
        for cb in (self.a, self.b):
            cb.bind("<<ComboboxSelected>>", lambda e: self.build())
        self.t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11))
        self.t.pack(fill="both", expand=True, padx=6, pady=6)
        bf = ttk.Frame(w)
        bf.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Label(bf, text="各平台后台要求会变，按自己后台的样子勾选项。").pack(side="left")
        ttk.Button(bf, text="存为 TXT", command=self.save).pack(side="right")
        ttk.Button(bf, text="复制全部", command=self.copy).pack(side="right", padx=6)
        self.build()

    def build(self):
        chs = self.app.chapter_list()
        i, j = sorted((self.a.current(), self.b.current()))
        out = []
        for no, nid, title, text in chs[i:j + 1]:
            body, _ = typeset(text, indent=self.indent.get(), blank=self.blank.get(), punct=True)
            if self.title.get():
                tt = f"第{no}章 {strip_chapter_prefix(title) or title}" if self.num.get() else title
                out.append(tt + "\n\n" + body)
            else:
                out.append(body)
        set_text(self.t, "\n\n\n".join(out))

    def copy(self):
        self.win.clipboard_clear()
        self.win.clipboard_append(self.t.get("1.0", "end-1c"))
        self.app.status.set("已复制，去后台粘贴就行")

    def save(self):
        p = filedialog.asksaveasfilename(defaultextension=".txt", filetypes=[("TXT", "*.txt")], parent=self.win)
        if p:
            with open(p, "w", encoding="utf-8-sig", newline="\r\n") as f:
                f.write(self.t.get("1.0", "end-1c"))


class GraphWindow:
    def __init__(self, app):
        self.app = app
        rel = app.table("关系")
        if not rel:
            messagebox.showinfo(APP_NAME, "先在「账本 › 人物关系」里填几条关系（人物A、人物B、关系）。")
            return
        w = tk.Toplevel(app.root)
        w.title("人物关系图（可拖动人物）")
        w.geometry("900x700")
        self.c = tk.Canvas(w, bg="white", highlightthickness=0)
        self.c.pack(fill="both", expand=True)
        factions = set(e["name"] for e in app.wiki.get("势力", []))
        names = []
        for r in rel:
            for k in ("人物A", "人物B"):
                if r.get(k) and r[k] not in names:
                    names.append(r[k])
        group = {}
        for r in rel:
            if r.get("人物B") in factions:
                group[r.get("人物A")] = r["人物B"]
        import math
        pal = ["#e57373", "#64b5f6", "#81c784", "#ffb74d", "#ba68c8", "#4db6ac", "#a1887f"]
        fl = sorted(set(group.values()) | (factions & set(names)))
        self.pos, n = {}, len(names)
        for i, nm in enumerate(names):
            a = 2 * math.pi * i / max(1, n)
            self.pos[nm] = [450 + 290 * math.cos(a), 350 + 270 * math.sin(a)]
        self.rel, self.group, self.fl, self.pal, self.factions = rel, group, fl, pal, factions
        self.drag = None
        self.c.bind("<ButtonPress-1>", self.press)
        self.c.bind("<B1-Motion>", self.move)
        self.draw()

    def draw(self):
        c = self.c
        c.delete("all")
        for r in self.rel:
            a, b = self.pos.get(r.get("人物A")), self.pos.get(r.get("人物B"))
            if a and b:
                c.create_line(*a, *b, fill="#999999")
                c.create_text((a[0] + b[0]) / 2, (a[1] + b[1]) / 2, text=r.get("关系", ""), fill="#555555",
                              font=(FONT_FAMILY, 9))
        for nm, (x, y) in self.pos.items():
            g = nm if nm in self.factions else self.group.get(nm)
            col = self.pal[self.fl.index(g) % len(self.pal)] if g in self.fl else "#cfd8dc"
            r = 34 if nm in self.factions else 26
            c.create_oval(x - r, y - r, x + r, y + r, fill=col, outline="#555555")
            c.create_text(x, y, text=nm, font=(FONT_FAMILY, 10, "bold"))

    def press(self, e):
        self.drag = None
        for nm, (x, y) in self.pos.items():
            if (x - e.x) ** 2 + (y - e.y) ** 2 < 30 ** 2:
                self.drag = nm

    def move(self, e):
        if self.drag:
            self.pos[self.drag] = [e.x, e.y]
            self.draw()


AI_PROMPTS = {
    "毒舌审稿": "你是一位毒舌但专业的网文编辑。逐条指出这段文字的问题：AI腔、套话、节奏拖沓、逻辑漏洞、人设崩、钩子弱。每条一行，带原句。不要改写全文。",
    "找逻辑漏洞": "找出这段小说里的逻辑漏洞、时间线和道具前后矛盾、人物知道了不该知道的事。每条一行，带原句。",
    "挑AI味": "找出这段文字里像AI写的句子（套话、总结腔、排比、空泛形容），每条一行：原句 => 改写建议。",
    "给三个情节选项": "根据这段内容，给出接下来三个不同方向的情节选项，各两三句，标出各自的爽点和风险。",
    "润色建议（不改原文）": "对这段文字给出润色建议：哪几句可以更具体、更有画面感。只列建议，每条带原句，不要输出改写后的全文。",
}


class AISettings:
    def __init__(self, app):
        cfg = load_config()
        w = tk.Toplevel(app.root)
        w.title("AI 接口设置（OpenAI 兼容接口）")
        w.geometry("560x260")
        vs = {}
        defaults = {"ai_base": "https://generativelanguage.googleapis.com/v1beta/openai/",
                    "ai_model": "gemini-2.5-flash", "ai_key": ""}
        for i, (k, label) in enumerate((("ai_base", "接口地址"), ("ai_model", "模型"), ("ai_key", "API Key"))):
            ttk.Label(w, text=label).grid(row=i, column=0, padx=8, pady=8, sticky="w")
            vs[k] = tk.StringVar(value=cfg.get(k, defaults[k]))
            ttk.Entry(w, textvariable=vs[k], width=56, show="*" if k == "ai_key" else "").grid(row=i, column=1, padx=8)
        ttk.Label(w, text="默认填的是 Gemini 的兼容地址；DeepSeek、通义等填它们的地址和模型名。\n"
                          "Key 只存在这台电脑的设置文件里，不进作品文件夹。", padding=8).grid(row=3, column=0, columnspan=2)

        def save():
            c = load_config()
            c.update({k: v.get().strip() for k, v in vs.items()})
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(c, f, ensure_ascii=False)
            w.destroy()
        ttk.Button(w, text="保存", command=save).grid(row=4, column=1, sticky="e", padx=8)


class AIWindow:
    """选中一段（没选就整节）交给 AI 挑毛病。结果只显示，不碰正文。"""

    def __init__(self, app):
        self.app = app
        cfg = load_config()
        if not cfg.get("ai_key"):
            AISettings(app)
            return
        self.text = app.selected_text() or app.editor.get("1.0", "end-1c")
        w = self.win = tk.Toplevel(app.root)
        w.title(f"AI 审稿（{count_words(self.text)} 字，只看不改）")
        w.geometry("760x600")
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        self.kind = ttk.Combobox(top, values=list(AI_PROMPTS), state="readonly", width=20)
        self.kind.current(0)
        self.kind.pack(side="left")
        ttk.Button(top, text="开始", command=self.go).pack(side="left", padx=6)
        ttk.Button(top, text="存入判词清单", command=self.to_judge).pack(side="right")
        self.t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11))
        self.t.pack(fill="both", expand=True, padx=6, pady=6)
        self.result = None

    def go(self):
        set_text(self.t, "正在问 AI……")
        cfg, prompt = load_config(), AI_PROMPTS[self.kind.get()]

        def work():
            try:
                self.result = ai_request(cfg, prompt, self.text)
            except urllib.error.HTTPError as ex:
                self.result = f"接口返回错误 {ex.code}：{ex.read().decode('utf-8', 'replace')[:500]}"
            except Exception as ex:
                self.result = f"出错了：{ex}"
            self.win.after(0, lambda: set_text(self.t, self.result))
        threading.Thread(target=work, daemon=True).start()

    def to_judge(self):
        txt = self.t.get("1.0", "end-1c").strip()
        if not txt or txt.startswith("正在问"):
            return
        items = split_judgments(txt)
        no = str(self.app.chapter_no() or "")
        for it in items:
            self.app.table("判词").append({"状态": "待处理", "条目": it, "对应章": no, "来源": "AI " + self.kind.get(),
                                         "备注": ""})
        self.app.mark_dirty()
        messagebox.showinfo(APP_NAME, f"存了 {len(items)} 条到「账本 › 判词清单」。", parent=self.win)


# =====================================================================
#  v4：主窗口新增的本事（挂到 App 上）
# =====================================================================
LEDGER_TABLES = [
    ("伏笔", "伏笔/欠账", [("类型", ["伏笔", "读者欠账"]), ("内容", "long"), ("埋设章", "int"),
                       ("计划回收章", "int"), ("回收章", "int"), ("备注", None)]),
    ("判词", "判词清单", [("状态", ["待处理", "已改", "不改"]), ("条目", "long"), ("对应章", "int"),
                      ("来源", None), ("备注", None)]),
    ("人物状态", "人物状态线", [("人物", None), ("章", "int"), ("状态/伤病", None), ("关系变化", None)]),
    ("知情", "知情边界", [("秘密/事件", None), ("关键词", None), ("谁知道", None), ("从第几章知道", "int"),
                      ("谁还不知道", None)]),
    ("物价", "物价/历法", [("类别", ["物价", "历法", "其他"]), ("事项", None), ("数值", None),
                       ("出处章", "int"), ("备注", None)]),
    ("称呼", "称呼表", [("被称呼者", None), ("谁叫/场合", None), ("称呼", None), ("备注", None)]),
    ("距离", "地名距离", [("起点", None), ("终点", None), ("距离", None), ("用时", None), ("出处章", "int")]),
    ("境界", "境界梯队", [("境界", None), ("序", "int"), ("人物", None), ("从第几章", "int"), ("备注", None)]),
    ("关系", "人物关系", [("人物A", None), ("人物B", None), ("关系", None), ("从第几章", "int"), ("备注", None)]),
    ("爽点", "爽点标记", [("章", "int"), ("类型", ["打脸", "反转", "钩子", "升级", "揭秘", "甜", "其他"]),
                      ("段落开头", None), ("备注", None)]),
]
BLUEPRINT_FIELDS = ["小目标", "冲突/转折", "悬念钩子", "出场人物", "备注"]
SNAP_MIN_CHANGE = 100
SNAP_KEEP = 300


def default_ext():
    return {"status": {}, "blueprint": {}, "tables": {}, "written": {}, "wc_range": [2000, 2500],
            "absent_warn": 10, "protagonist": "", "rev_base": {}}


def to_int(v):
    try:
        return int(str(v).strip())
    except (TypeError, ValueError):
        return None


class V4:
    # ---------- 状态 ----------
    def reset_state(self):
        self._v3_reset_state()
        self.ext = default_ext()
        self.base_bodies = {}
        self.disk_mtime = {}
        self.speech = None
        self.check_hits = []

    def table(self, key):
        return self.ext.setdefault("tables", {}).setdefault(key, [])

    # ---------- 章节辅助 ----------
    def chapters(self):
        return [n for n in self.walk() if self.nodes[n]["type"] == "chapter"]

    def chapter_text(self, nid):
        if nid == self.cur and self.mode == "body":
            self.sync_editor()
        parts = [self.bodies.get(nid, "")] + [self.bodies.get(d, "") for d in self.descendants(nid)]
        return "\n".join(p for p in parts if p)

    def chapter_list(self):
        """[(序号, nid, 标题, 正文)]"""
        return [(i, n, self.nodes[n]["title"], self.chapter_text(n)) for i, n in enumerate(self.chapters(), 1)]

    def chapter_no(self, nid=None):
        nid = nid or self.cur
        ch = self.ancestor_of_type(nid, "chapter") if nid else None
        if not ch:
            return None
        chs = self.chapters()
        return chs.index(ch) + 1 if ch in chs else None

    def latest_written_no(self):
        last = 0
        for i, n in enumerate(self.chapters(), 1):
            if self.totals.get(n, 0) > 0:
                last = i
        return last

    def goto_node(self, nid, pos=None, length=0):
        if nid not in self.nodes:
            return
        if self.mode != "body":
            self.mode_var.set("body")
            self.on_mode()
        if nid != self.cur:
            self.sync_editor()
            self.load_node(nid)
        if pos is not None:
            self.highlight(self.idx(pos), length)
        self.root.lift()
        self.editor.focus_set()

    def idx(self, pos):
        return f"1.0+{pos}c"

    # ---------- 目录颜色：字数线 + 状态 ----------
    def tree_counts(self):
        total = self._v3_tree_counts()
        self.refresh_marks()
        return total

    def refresh_marks(self):
        lo, hi = (self.ext.get("wc_range") or [2000, 2500])[:2]
        st = self.ext.get("status", {})
        for nid, n in self.nodes.items():
            if not self.tree.exists(nid):
                continue
            tags = [n["type"]]
            s = st.get(nid)
            if s:
                tags.append("st_" + s)
            if n["type"] == "chapter":
                w = self.totals.get(nid, 0)
                if w and w < lo:
                    tags.append("wc_low")
                elif w > hi:
                    tags.append("wc_high")
                elif w:
                    tags.append("wc_ok")
            text = (STATUS_MARK.get(s, "") + " " if s else "") + n["title"]
            if self.tree.item(nid, "text") != text:
                self.tree.item(nid, text=text)
            if tuple(self.tree.item(nid, "tags")) != tuple(tags):
                self.tree.item(nid, tags=tags)

    def apply_theme(self):
        self._v3_apply_theme()
        dark = self.dark
        self.tree.tag_configure("wc_low", foreground="#ff6b6b" if dark else "#d03030")
        self.tree.tag_configure("wc_high", foreground="#e0a040" if dark else "#b06000")
        self.tree.tag_configure("wc_ok", foreground="#7fd18b" if dark else "#2e7d32")
        self.tree.tag_configure("st_改稿中", background="#4a4426" if dark else "#fff4c2")
        self.tree.tag_configure("st_定稿", background="#24412b" if dark else "#dcf2dc")
        self.editor.tag_configure("chk", background="#6b5b1e" if dark else "#ffe58a")
        self.editor.tag_configure("rev", foreground="#ff8f6b" if dark else "#c2185b", underline=True)

    def set_status(self, s):
        if not self.cur:
            return
        nid = self.ancestor_of_type(self.cur, "chapter") or self.cur
        if s:
            self.ext["status"][nid] = s
        else:
            self.ext["status"].pop(nid, None)
        self.refresh_marks()
        self.mark_dirty()

    def cmd_wc_range(self):
        lo, hi = self.ext.get("wc_range", [2000, 2500])
        s = simpledialog.askstring(APP_NAME, "每章字数线（最少-最多），例如 2000-2500：\n"
                                   "低于最少的章在目录里标红，超过最多的标橙，在范围内标绿。",
                                   initialvalue=f"{lo}-{hi}", parent=self.root)
        m = re.match(r"\s*(\d+)\s*[-~～—到]\s*(\d+)", s or "")
        if m:
            self.ext["wc_range"] = [int(m.group(1)), int(m.group(2))]
            self.refresh_marks()
            self.mark_dirty()

    # ---------- 每日字数 ----------
    def update_status(self):
        self._v3_update_status()
        stats = self.meta.get("stats", {})
        t = today()
        total = sum(self.totals.get(i, 0) for i in self.tree.get_children(""))
        if t in stats:
            self.ext.setdefault("written", {})[t] = max(0, total - stats[t])

    # ---------- 打开 / 保存（加 ext、冲突保护、时光机） ----------
    def open_folder(self, folder):
        self._v3_open_folder(folder)
        folder = os.path.normpath(folder)
        if self.path != folder:
            return
        try:
            with open(os.path.join(folder, "book.json"), encoding="utf-8") as f:
                d = json.load(f)
        except Exception:
            d = {}
        ext = default_ext()
        ext.update(d.get("ext") or {})
        self.ext = ext
        self.base_bodies = dict(self.bodies)
        self.disk_mtime = {}
        ms = os.path.join(folder, "manuscript")
        for nid in self.nodes:
            p = os.path.join(ms, nid + ".md")
            if os.path.exists(p):
                self.disk_mtime[nid] = os.path.getmtime(p)
        self.book_mtime = os.path.getmtime(os.path.join(folder, "book.json"))
        self.refresh_marks()
        self.root.after(800, self.scan_sync_conflicts)

    def scan_sync_conflicts(self):
        """同步盘冲突时会多出「xxx (1).md」「xxx-冲突.md」之类的文件，打开时提醒。"""
        if not self.path:
            return
        ms = os.path.join(self.path, "manuscript")
        try:
            odd = [f for f in os.listdir(ms) if not re.fullmatch(r"[0-9a-f]{10}\.md", f) and not f.endswith(".tmp")]
        except OSError:
            return
        found = []
        for f in odd:
            m = re.match(r"([0-9a-f]{10})", f)
            if m and m.group(1) in self.nodes:
                found.append((f, self.nodes[m.group(1)]["title"]))
        if found:
            msg = "\n".join(f"· {t}：{f}" for f, t in found[:15])
            messagebox.showwarning(APP_NAME, "同步盘里发现了冲突副本（两台设备同时改过同一章）：\n\n" + msg +
                                   "\n\n它们在作品文件夹的 manuscript 里。打开对比后，把要留的内容贴回软件，再删掉副本。")

    def save_to(self, folder, quiet=False):
        self.sync_all()
        same = folder == self.path and folder is not None
        changed = set(self.changed_bodies) & set(self.nodes)
        notes = []
        if same:
            ms = os.path.join(folder, "manuscript")
            for nid in list(changed):
                p = os.path.join(ms, nid + ".md")
                if not os.path.exists(p):
                    continue
                mt = os.path.getmtime(p)
                if nid in self.disk_mtime and abs(mt - self.disk_mtime[nid]) < 0.001:
                    continue
                disk = read_text(p)
                base = self.base_bodies.get(nid, "")
                if disk == base or disk == self.bodies[nid]:
                    continue
                merged, ok = merge3(base, self.bodies[nid], disk)
                title = self.nodes[nid]["title"]
                if ok:
                    self.bodies[nid] = merged
                    notes.append(f"「{title}」在另一台设备上也改过，已自动合并。")
                    if nid == self.cur and self.mode == "body":
                        pos = self.editor.index("insert")
                        set_text(self.editor, merged)
                        self.editor.mark_set("insert", pos)
                else:
                    cdir = os.path.join(folder, "冲突")
                    os.makedirs(cdir, exist_ok=True)
                    cp = os.path.join(cdir, f"{safe_name(title)}-另一台设备-{time.strftime('%Y%m%d-%H%M%S')}.md")
                    write_text(cp, disk)
                    notes.append(f"「{title}」两边改了同一处，保留了这台电脑的，另一台的存到「冲突」文件夹。")
            bp = os.path.join(folder, "book.json")
            if os.path.exists(bp) and getattr(self, "book_mtime", None) and \
                    abs(os.path.getmtime(bp) - self.book_mtime) > 0.001:
                cdir = os.path.join(folder, "冲突")
                os.makedirs(cdir, exist_ok=True)
                try:
                    import shutil
                    shutil.copy2(bp, os.path.join(cdir, f"book-另一台设备-{time.strftime('%Y%m%d-%H%M%S')}.json"))
                except OSError:
                    pass
                notes.append("目录/资料库在另一台设备上也改过，另一台的版本存到了「冲突」文件夹。")
        ok = self._v3_save_to(folder, quiet)
        if not ok:
            return ok
        ms = os.path.join(folder, "manuscript")
        for nid in (changed if same else set(self.nodes)):
            self.snapshot(nid)
            p = os.path.join(ms, nid + ".md")
            if os.path.exists(p):
                self.disk_mtime[nid] = os.path.getmtime(p)
            self.base_bodies[nid] = self.bodies.get(nid, "")
        try:
            self.book_mtime = os.path.getmtime(os.path.join(folder, "book.json"))
        except OSError:
            pass
        self.save_trash()
        if notes:
            messagebox.showinfo(APP_NAME, "\n\n".join(notes))
        return ok

    # ---------- 时光机：每改约 100 字留一个版本 ----------
    def hist_dir(self, nid):
        return os.path.join(self.path, "history", nid) if self.path else None

    def snapshots(self, nid):
        d = self.hist_dir(nid)
        if not d or not os.path.isdir(d):
            return []
        return sorted((f for f in os.listdir(d) if re.fullmatch(r"\d{8}-\d{6}\.md", f)), reverse=True)

    def snapshot(self, nid, force=False):
        d = self.hist_dir(nid)
        if not d:
            return
        text = self.bodies.get(nid, "")
        snaps = self.snapshots(nid)
        if snaps and not force:
            last = read_text(os.path.join(d, snaps[0]))
            if last == text:
                return
            sm = difflib.SequenceMatcher(None, last, text, autojunk=False)
            changed = sum(max(i2 - i1, j2 - j1) for op, i1, i2, j1, j2 in sm.get_opcodes() if op != "equal") \
                if len(last) + len(text) < 60000 else abs(len(last) - len(text)) + 100
            if changed < SNAP_MIN_CHANGE:
                return
        elif not text.strip():
            return
        try:
            os.makedirs(d, exist_ok=True)
            write_text(os.path.join(d, time.strftime("%Y%m%d-%H%M%S") + ".md"), text)
            for old in snaps[SNAP_KEEP - 1:]:
                os.remove(os.path.join(d, old))
        except OSError:
            pass

    # ---------- 回收站 ----------
    def trash_path(self):
        return os.path.join(self.path, "回收站.json") if self.path else None

    def load_trash(self):
        if not hasattr(self, "trash_items") or getattr(self, "_trash_for", None) != self.path:
            self.trash_items = []
            self._trash_for = self.path
            p = self.trash_path()
            if p and os.path.exists(p):
                try:
                    with open(p, encoding="utf-8") as f:
                        self.trash_items = json.load(f)
                except Exception:
                    self.trash_items = []
        return self.trash_items

    def save_trash(self):
        p = self.trash_path()
        if p and hasattr(self, "trash_items") and self._trash_for == self.path:
            try:
                write_text(p, json.dumps(self.trash_items, ensure_ascii=False, indent=1))
            except OSError:
                pass

    def subtree_data(self, nid):
        n = self.nodes[nid]
        return {"id": nid, "type": n["type"], "title": n["title"], "outline": n["outline"],
                "body": self.bodies.get(nid, ""),
                "children": [self.subtree_data(c) for c in self.tree.get_children(nid)]}

    def del_node(self):
        nid = self.cur
        if not nid:
            return
        self.sync_editor()
        n, desc = self.nodes[nid], self.descendants(nid)
        msg = f"把{TYPES[n['type']]}「{n['title']}」移到回收站吗？"
        if desc:
            msg += f"\n它下面的 {len(desc)} 个章节/场景也会一起移过去。"
        msg += f"\n共 {self.totals.get(nid, 0):,} 字。随时可以在「文件 › 回收站」里恢复。"
        if not messagebox.askyesno(APP_NAME, msg):
            return
        parent = self.tree.parent(nid)
        self.load_trash().insert(0, {"item": self.subtree_data(nid), "time": time.strftime("%Y-%m-%d %H:%M"),
                                     "parent": parent, "parent_title": self.nodes[parent]["title"] if parent else "",
                                     "index": self.tree.index(nid), "words": self.totals.get(nid, 0),
                                     "status": {x: self.ext["status"][x] for x in [nid] + desc if x in self.ext["status"]},
                                     "blueprint": {x: self.ext["blueprint"][x] for x in [nid] + desc
                                                   if x in self.ext["blueprint"]}})
        nxt = self.tree.prev(nid) or self.tree.next(nid) or self.tree.parent(nid)
        for x in [nid] + desc:
            self.nodes.pop(x, None)
            self.bodies.pop(x, None)
            self.wc.pop(x, None)
            self.changed_bodies.discard(x)
            self.deleted.add(x)
        self.cur = None
        self.tree.delete(nid)
        if not self.tree.get_children(""):
            self.populate([{"type": "chapter", "title": "第1章"}])
        self.load_node(nxt if nxt in self.nodes else self.first_node())
        self.save_trash()
        self.mark_dirty()

    def restore_trash(self, i):
        t = self.load_trash()[i]
        item = t["item"]
        parent = t.get("parent") if t.get("parent") in self.nodes else ""
        if parent and self.nodes[parent]["type"] == "scene":
            parent = self.tree.parent(parent)
        ids = []

        def collect(it):
            ids.append(it["id"])
            for c in it.get("children", []):
                collect(c)
        collect(item)
        if any(x in self.nodes for x in ids):
            def renew(it):
                it["id"] = new_id()
                for c in it.get("children", []):
                    renew(c)
            renew(item)
        self.sync_editor()
        self.populate([item], parent, None)
        try:
            self.tree.move(item["id"], parent, min(t.get("index", "end"), len(self.tree.get_children(parent))))
        except (tk.TclError, TypeError):
            pass
        for x in ids:
            self.deleted.discard(x)
        self.ext["status"].update(t.get("status", {}))
        self.ext["blueprint"].update(t.get("blueprint", {}))
        del self.load_trash()[i]
        self.save_trash()
        self.load_node(item["id"])
        self.mark_dirty()

    # ---------- 菜单 ----------
    def build_ui(self):
        self._v3_build_ui()
        mb = self.root.nametowidget(self.root["menu"])

        def sub(label):
            return self.root.nametowidget(mb.entrycget(label, "menu"))
        fm = sub("文件")
        i = fm.index("打开作品所在文件夹")
        fm.insert_command(i, label="一键导出投稿格式（复制到后台）…", command=lambda: SubmitExportWindow(self))
        fm.insert_separator(i + 1)
        fm.insert_command(i + 2, label="本章历史版本（时光机）…", command=lambda: HistoryWindow(self))
        fm.insert_command(i + 3, label="回收站…", command=lambda: TrashWindow(self))
        fm.insert_separator(i + 4)

        em = sub("编辑")
        em.add_separator()
        em.add_command(label="一键排版…", command=lambda: TypesetWindow(self), accelerator="Ctrl+Shift+L")
        em.add_command(label="一键统一中文标点（当前节）", command=self.cmd_fix_punct)
        em.add_command(label="设置每章字数线…", command=self.cmd_wc_range)

        ck = tk.Menu(mb, tearoff=0)
        ck.add_command(label="一键检查当前节（AI味/时代词/重复/错别字…）", command=lambda: CheckWindow(self),
                       accelerator="F7")
        ck.add_command(label="一键去AI味（逐条确认）", command=lambda: DeAIWindow(self), accelerator="F8")
        ck.add_command(label="编辑检查表…", command=self.cmd_edit_checklist)
        ck.add_separator()
        ck.add_command(label="接缝检查（相邻两章）…", command=lambda: SeamWindow(self))
        ck.add_command(label="全书体检：字数 / 节奏 / 章末钩子 / 爽点", command=lambda: BookCheckWindow(self))
        ck.add_command(label="重复句式扫描（全书）", command=lambda: PhraseWindow(self))
        ck.add_command(label="人物出场表", command=lambda: AppearanceWindow(self))
        ck.add_command(label="投稿体检（前三章）", command=self.cmd_submission_check)
        ck.add_separator()
        ck.add_command(label="修订模式：从现在开始新一轮改稿", command=self.cmd_rev_start)
        ck.add_command(label="修订模式：显示 / 隐藏本轮改动", command=self.cmd_rev_toggle)
        ck.add_separator()
        ck.add_command(label="朗读选中内容（没选就从光标读）", command=self.cmd_speak, accelerator="F9")
        ck.add_command(label="停止朗读", command=self.cmd_stop_speak)
        ck.add_separator()
        ck.add_command(label="AI 审稿（只看不改）…", command=lambda: AIWindow(self))
        ck.add_command(label="AI 接口设置…", command=lambda: AISettings(self))
        mb.insert_cascade(mb.index("工具"), label="检查", menu=ck)

        lg = tk.Menu(mb, tearoff=0)
        lg.add_command(label="本章蓝图（小目标/冲突/钩子/出场人物）", command=lambda: BlueprintWindow(self),
                       accelerator="Ctrl+B")
        lg.add_command(label="卡片墙（拖卡片调章序）", command=lambda: CardWall(self))
        lg.add_separator()
        for key, label, _ in LEDGER_TABLES:
            lg.add_command(label=label, command=lambda k=key: LedgerWindow(self, k))
        lg.add_separator()
        lg.add_command(label="人物关系图", command=lambda: GraphWindow(self))
        lg.add_command(label="存稿日历", command=lambda: CalendarWindow(self))
        mb.insert_cascade(mb.index("工具"), label="账本", menu=lg)

        self.tree_menu.add_separator()
        for s in STATUS_LIST:
            self.tree_menu.add_command(label=f"标为「{s}」", command=lambda s=s: self.set_status(s))
        self.tree_menu.add_command(label="清除状态", command=lambda: self.set_status(None))
        self.tree_menu.add_command(label="本章蓝图", command=lambda: BlueprintWindow(self))
        self.tree_menu.add_command(label="历史版本", command=lambda: HistoryWindow(self))

        self.editor_menu.add_separator()
        mk = tk.Menu(self.editor_menu, tearoff=0)
        for t in LEDGER_TABLES[-1][2][1][1]:
            mk.add_command(label=t, command=lambda t=t: self.mark_cool(t))
        self.editor_menu.add_cascade(label="把本段标为爽点", menu=mk)
        self.editor_menu.add_command(label="选中内容记为伏笔", command=lambda: self.quick_ledger("伏笔"))
        self.editor_menu.add_command(label="选中内容记为读者欠账", command=lambda: self.quick_ledger("读者欠账"))
        self.editor_menu.add_command(label="朗读", command=self.cmd_speak)
        self.editor_menu.add_command(label="AI 审稿选中内容", command=lambda: AIWindow(self))

        keys = {"<F7>": lambda: CheckWindow(self), "<F8>": lambda: DeAIWindow(self),
                "<F9>": self.cmd_speak, "<Control-b>": lambda: BlueprintWindow(self),
                "<Control-Shift-L>": lambda: TypesetWindow(self)}
        for key, fn in keys.items():
            handler = (lambda f: (lambda e: (f(), "break")[1]))(fn)
            self.editor.bind(key, handler)
            self.root.bind_all(key, handler)

    # ---------- 检查表 ----------
    def checklist_path(self):
        if self.path:
            return os.path.join(self.path, "检查表.txt")
        return os.path.join(CONFIG_DIR, "检查表.txt")

    def checklist(self):
        p = self.checklist_path()
        if not os.path.exists(p):
            try:
                os.makedirs(os.path.dirname(p), exist_ok=True)
                write_text(p, DEFAULT_CHECKLIST)
            except OSError:
                return parse_checklist(DEFAULT_CHECKLIST)
        return parse_checklist(read_text(p) or DEFAULT_CHECKLIST)

    def cmd_edit_checklist(self):
        self.checklist()
        p = self.checklist_path()
        w = tk.Toplevel(self.root)
        w.title("检查表（改完点保存，下次检查就用新的）")
        w.geometry("560x680")
        t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11), undo=True)
        t.pack(fill="both", expand=True, padx=6, pady=6)
        t.insert("1.0", read_text(p) or DEFAULT_CHECKLIST)

        def save():
            write_text(p, t.get("1.0", "end-1c"))
            w.destroy()
        bf = ttk.Frame(w)
        bf.pack(fill="x", padx=6, pady=(0, 6))
        ttk.Button(bf, text="保存", command=save).pack(side="right")
        ttk.Button(bf, text="恢复默认", command=lambda: set_text(t, DEFAULT_CHECKLIST)).pack(side="right", padx=6)
        ttk.Label(bf, text="存在作品文件夹的「检查表.txt」，跟着作品走").pack(side="left")

    def person_aliases(self):
        names = []
        for al in person_names(self.wiki).values():
            names += al
        return names

    def extra_hits(self, text):
        """知情边界、物价表：只针对当前章的额外提醒。"""
        res = []
        no = self.chapter_no()
        if no:
            persons = person_names(self.wiki)
            for r in self.table("知情"):
                kws = [k for k in re.split(r"[、，,\s]+", r.get("关键词", "")) if k]
                since = to_int(r.get("从第几章知道"))
                knowers = [k for k in re.split(r"[、，,\s]+", r.get("谁知道", "")) if k]
                not_yet = [k for k in re.split(r"[、，,\s]+", r.get("谁还不知道", "")) if k]
                if not kws:
                    continue
                if since and no < since:
                    not_yet = list(dict.fromkeys(not_yet + knowers))
                for s, e, p in paragraphs_with_pos(text):
                    if not any(k in p for k in kws):
                        continue
                    for who in not_yet:
                        al = persons.get(who, [who])
                        if any(a in p for a in al) and DIALOG_RE.search(p):
                            res.append(_hit("知情边界", s, e, p[:16] + "…",
                                            f"{who} 这时还不该知道「{r.get('秘密/事件', '')}」，检查这段对白",
                                            level="错误"))
        for r in self.table("物价"):
            item, val = r.get("事项", "").strip(), r.get("数值", "").strip()
            if r.get("类别") != "物价" or not item or not val:
                continue
            for s, e, p in paragraphs_with_pos(text):
                if item in p:
                    for m in MONEY_RE.finditer(p):
                        if m.group() not in val and val not in m.group():
                            res.append(_hit("物价", s + m.start(), s + m.end(), m.group(),
                                            f"物价表里「{item}」是 {val}，这里写的是 {m.group()}"))
        if no and no > 1:
            prev = [r for r in self.table("伏笔") if r.get("类型") == "读者欠账"
                    and to_int(r.get("计划回收章")) and to_int(r.get("计划回收章")) < no and not r.get("回收章")]
            if prev:
                res.append(_hit("读者欠账", 0, 0, "", f"还有 {len(prev)} 笔读者欠账过了回收章没还："
                                + "；".join(r.get("内容", "")[:12] for r in prev[:3]) + "。先还账再开新钩子"))
        return res

    def cmd_fix_punct(self):
        if self.mode != "body" or not self.cur:
            return
        t = self.editor.get("1.0", "end-1c")
        new, n = fix_punct(t)
        if n:
            self.replace_editor_text(new)
        self.status.set(f"统一了 {n} 处标点（Ctrl+Z 可撤销）")

    def replace_editor_text(self, new):
        """整段换掉编辑区文字，但保留撤销（Ctrl+Z 一步回去）。"""
        pos = self.editor.index("insert")
        self.editor.configure(autoseparators=False)
        self.editor.edit_separator()
        self.editor.delete("1.0", "end-1c")
        self.editor.insert("1.0", new)
        self.editor.edit_separator()
        self.editor.configure(autoseparators=True)
        self.editor.mark_set("insert", pos)
        self.editor.see("insert")
        self.mark_dirty()

    # ---------- 爽点 / 伏笔 快捷记账 ----------
    def mark_cool(self, typ):
        if self.mode != "body":
            return
        line = self.editor.get("insert linestart", "insert lineend").strip()
        if not line:
            return
        self.table("爽点").append({"章": str(self.chapter_no() or ""), "类型": typ, "段落开头": line[:16], "备注": ""})
        self.mark_dirty()
        self.status.set(f"已记一个爽点：{typ}　「{line[:16]}…」")

    def quick_ledger(self, typ):
        s = self.selected_text()
        if not s:
            messagebox.showinfo(APP_NAME, "先选中一段文字。")
            return
        plan = simpledialog.askinteger(APP_NAME, f"「{s[:20]}」\n计划在第几章回收？（不确定可留空）",
                                       parent=self.root, minvalue=1)
        self.table("伏笔").append({"类型": typ, "内容": s[:200], "埋设章": str(self.chapter_no() or ""),
                                  "计划回收章": str(plan or ""), "回收章": "", "备注": ""})
        self.mark_dirty()
        self.status.set(f"已记入{typ}：{s[:16]}")

    # ---------- 修订模式 ----------
    def cmd_rev_start(self):
        if not self.cur or self.mode != "body":
            return
        if not self.path:
            messagebox.showinfo(APP_NAME, "先保存作品（Ctrl+S），修订模式要在作品文件夹里存底稿。")
            return
        self.sync_editor()
        nid = self.cur
        d = self.hist_dir(nid)
        os.makedirs(d, exist_ok=True)
        write_text(os.path.join(d, "_本轮底稿.md"), self.bodies.get(nid, ""))
        self.ext.setdefault("rev_base", {})[nid] = time.strftime("%Y-%m-%d %H:%M")
        self.mark_dirty()
        self.status.set("已开始新一轮改稿：之后的改动，用「显示本轮改动」就能用颜色标出来")

    def cmd_rev_toggle(self):
        if self.editor.tag_ranges("rev"):
            self.editor.tag_remove("rev", "1.0", "end")
            return
        if not self.cur or not self.path:
            return
        p = os.path.join(self.hist_dir(self.cur), "_本轮底稿.md")
        if not os.path.exists(p):
            messagebox.showinfo(APP_NAME, "这一节还没开始修订。先点「从现在开始新一轮改稿」。")
            return
        base = read_text(p)
        cur = self.editor.get("1.0", "end-1c")
        sm = difflib.SequenceMatcher(None, base, cur, autojunk=False)
        n_add, removed = 0, []
        for op, i1, i2, j1, j2 in sm.get_opcodes():
            if op in ("insert", "replace") and j2 > j1:
                self.editor.tag_add("rev", self.idx(j1), self.idx(j2))
                n_add += j2 - j1
            if op in ("delete", "replace") and i2 > i1:
                removed.append(base[i1:i2])
        since = self.ext.get("rev_base", {}).get(self.cur, "")
        self.status.set(f"本轮（{since} 起）新写/改动 {n_add} 字，删掉 {len(removed)} 处，"
                        f"彩色带下划线的是新改的。再点一次隐藏。")
        if removed:
            w = tk.Toplevel(self.root)
            w.title("本轮删掉的内容")
            w.geometry("460x400")
            t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11))
            t.pack(fill="both", expand=True)
            t.insert("1.0", "\n\n".join(f"· {r}" for r in removed))

    # ---------- 朗读 ----------
    def cmd_speak(self):
        self.cmd_stop_speak()
        text = self.selected_text() or self.editor.get("insert", "end-1c")
        if not text.strip():
            return
        if os.name != "nt":
            messagebox.showinfo(APP_NAME, "朗读用的是 Windows 自带语音，只能在 Windows 上用。")
            return
        try:
            self.speech = speak_windows(text)
            self.status.set("正在朗读…（检查 › 停止朗读）")
        except Exception as ex:
            messagebox.showerror(APP_NAME, f"朗读失败：{ex}")

    def cmd_stop_speak(self):
        if getattr(self, "speech", None) and self.speech.poll() is None:
            self.speech.terminate()
        self.speech = None

    def cmd_submission_check(self):
        chs = [(t, x) for _, _, t, x in self.chapter_list()]
        rep, score = submission_check(chs, self.checklist(), self.ext.get("protagonist", ""))
        TextWindow(self, "投稿体检（前三章）", f"得分：{score} / 100\n（按常见签约关注点粗估，不是任何平台的官方标准）\n\n"
                   + rep + "\n\n主角名可在「检查 › 全书体检」里填，用来检查主角是否尽早出场。")

    # ---------- 设置文件：保留 AI 设置 ----------
    def save_config(self):
        cfg = load_config()
        cfg.update({"last": self.path, "font_size": self.font_size, "dark": self.dark})
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False)
        except Exception:
            pass

    def on_close(self):
        self.cmd_stop_speak()
        self._v3_on_close()


for _name in ["reset_state", "tree_counts", "apply_theme", "update_status", "open_folder", "save_to",
              "del_node", "build_ui", "save_config", "on_close"]:
    setattr(App, "_v3_" + _name, getattr(App, _name))
for _name, _fn in list(V4.__dict__.items()):
    if callable(_fn) and not _name.startswith("__"):
        setattr(App, _name, _fn)



# =====================================================================
#  v5：安全提示、时代词预置、出错不崩、整本导入、拆书报告、判词包、同步盘备份
# =====================================================================
import shutil
import traceback

V5_AGE_MARK = "# v5 预置时代词"
AGE_PRESET = [
    ("说相声", None), ("吃错药", None), ("空军", "一无所获"), ("内卷", None), ("躺平", None), ("打工人", None),
    ("yyds", None), ("绝绝子", None), ("破防", None), ("emo", None), ("CPU我", None),
    ("画饼(?!充饥)", "空口许诺"), ("摸鱼", "偷懒"), ("996", None), ("KPI", None), ("OK", "好"),
    ("拜拜", "告辞"), ("粉丝", None), ("流量", None), ("网红", None), ("直播", None), ("手机", None),
    ("电脑", None), ("汽车", None), ("飞机", None), ("火车", None), ("医院", "医馆"), ("警察", "捕快"),
    ("老师", "先生"),
]
ERROR_LOG = os.path.join(CONFIG_DIR, "错误日志.txt")


def upgrade_checklist(text):
    """把预置时代词补进检查表的 [时代词] 分区：已有的不重复，用户原来的一行不动。只补一次（看标记）。"""
    if V5_AGE_MARK in text:
        return text
    lines = text.splitlines()
    have = set()
    sec, idx = None, None
    for i, raw in enumerate(lines):
        ln = raw.strip()
        m = re.match(r"^\[(.+)\]$", ln)
        if m:
            sec = m.group(1).strip()
            if sec == "时代词":
                idx = i
            continue
        if sec == "时代词" and ln and not ln.startswith("#"):
            have.add(ln.split("=>", 1)[0].strip().lower())
    add = [V5_AGE_MARK + "（古代背景用；英文不分大小写；画饼(?!充饥) 表示不抓成语「画饼充饥」）"]
    for pat, sugg in AGE_PRESET:
        if pat.lower() not in have:
            add.append(pat + ("=>" + sugg if sugg else ""))
    if idx is None:
        lines += ["", "[时代词]"] + add
    else:
        lines[idx + 1:idx + 1] = add
    return "\n".join(lines) + "\n"


DEFAULT_CHECKLIST = upgrade_checklist(DEFAULT_CHECKLIST)


def _age_re(pat):
    """时代词：英文/数字不分大小写，且不抓英文单词中间的一截（如 emotion 里的 emo）。"""
    rx = _safe_re(pat).pattern
    if re.match(r"[A-Za-z0-9]", pat):
        rx = r"(?<![A-Za-z0-9])" + rx
    if re.search(r"[A-Za-z0-9]$", pat):
        rx = rx + r"(?![A-Za-z0-9])"
    flags = re.I if re.search(r"[A-Za-z]", pat) else 0
    try:
        return re.compile(rx, flags)
    except re.error:
        return re.compile(re.escape(pat), flags)


def scan_age(text, items):
    res = []
    for pat, sugg in items:
        for m in _age_re(pat).finditer(text):
            if m.end() > m.start():
                res.append(_hit("时代词", m.start(), m.end(), m.group(), "现代词，古代人物嘴里可能出戏", sugg))
    return res


def check_chapter(text, cl, names=(), extra=None):
    """一键扫当前章：返回问题清单（同一处同一类只报一次）。"""
    res = []
    res += scan_list(text, cl.get("套话", []), "套话", "常见套话/AI 腔")
    res += scan_age(text, cl.get("时代词", []))
    res += scan_list(text, cl.get("句式", []), "口头禅", "高频口头禅句式")
    res += scan_list(text, cl.get("敏感词", []), "敏感词", "可能被平台标记")
    res += scan_repeats(text, names)
    res += scan_ending(text, cl.get("章末总结", []))
    res += scan_typos(text)
    if extra:
        res += extra
    seen, out = set(), []
    for h in sorted(res, key=lambda h: (h["start"], -h["end"])):
        k = (h["kind"], h["start"], h["end"])
        if k not in seen:
            seen.add(k)
            out.append(h)
    return out


# ---------- AI：没填 Key 绝不联网 ----------
_v4_ai_request = ai_request


def ai_request(cfg, prompt, text, timeout=120):
    if not (cfg.get("ai_key") or "").strip():
        raise RuntimeError("没有填 API Key，软件不会联网。")
    if not (cfg.get("ai_base") or "").strip().lower().startswith(("https://", "http://127.", "http://localhost")):
        raise RuntimeError("接口地址要以 https:// 开头（本机服务可用 http://localhost）。")
    return _v4_ai_request(cfg, prompt, text, timeout)


AI_PRIVACY_NOTE = ("⚠ API Key 以明文保存在这台电脑的设置文件里：\n    {cfg}\n"
                   "   它不进作品文件夹，也不会跟着同步盘走；别人用这台电脑的账户就能看到。\n"
                   "⚠ 点「AI 审稿」时，选中的正文（没选就是整节）会发给上面填的服务商，\n"
                   "   由对方按它的条款处理。没发出去的章节不会上传。\n"
                   "✔ 不填 Key：软件完全不联网（整个软件只有「AI 审稿」这一处会联网）。\n"
                   "   想完全离线，可用「检查 › 一键判词包」复制后自己粘给外部 AI。")


class AISettings:
    def __init__(self, app):
        cfg = load_config()
        w = self.win = tk.Toplevel(app.root)
        w.title("AI 接口设置（OpenAI 兼容接口）")
        w.geometry("640x420")
        vs = {}
        defaults = {"ai_base": "https://generativelanguage.googleapis.com/v1beta/openai/",
                    "ai_model": "gemini-2.5-flash", "ai_key": ""}
        for i, (k, label) in enumerate((("ai_base", "接口地址"), ("ai_model", "模型"), ("ai_key", "API Key"))):
            ttk.Label(w, text=label).grid(row=i, column=0, padx=8, pady=8, sticky="w")
            vs[k] = tk.StringVar(value=cfg.get(k, defaults[k]))
            ttk.Entry(w, textvariable=vs[k], width=60, show="*" if k == "ai_key" else "").grid(row=i, column=1, padx=8)
        ttk.Label(w, text="默认填的是 Gemini 的兼容地址；DeepSeek、通义等填它们的地址和模型名。",
                  padding=(8, 2)).grid(row=3, column=0, columnspan=2, sticky="w")
        tk.Label(w, text=AI_PRIVACY_NOTE.format(cfg=CONFIG_FILE), justify="left", anchor="w", fg="#8a4b00",
                 bg="#fff6e5", font=(FONT_FAMILY, 10), padx=10, pady=8, wraplength=600).grid(
            row=4, column=0, columnspan=2, sticky="we", padx=8, pady=6)

        def write(c):
            try:
                os.makedirs(CONFIG_DIR, exist_ok=True)
                with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                    json.dump(c, f, ensure_ascii=False)
                return True
            except OSError as ex:
                messagebox.showerror(APP_NAME, f"设置没存上：{ex}", parent=w)
                return False

        def save():
            c = load_config()
            c.update({k: v.get().strip() for k, v in vs.items()})
            if write(c):
                w.destroy()

        def clear_key():
            c = load_config()
            c.pop("ai_key", None)
            if write(c):
                vs["ai_key"].set("")
                messagebox.showinfo(APP_NAME, "Key 已从这台电脑删掉，软件现在完全不联网。", parent=w)
        bf = ttk.Frame(w)
        bf.grid(row=5, column=0, columnspan=2, sticky="e", padx=8, pady=6)
        ttk.Button(bf, text="清除 Key（完全离线）", command=clear_key).pack(side="left", padx=6)
        ttk.Button(bf, text="保存", command=save).pack(side="left")


# ---------- 判词：粘贴导入，已有就保留 ----------
def _jkey(s):
    s = re.sub(r"^\s*(?:\d+[\.、．)）]|[一二三四五六七八九十]+[、．.]|[-*•·])\s*", "", s or "")
    return re.sub(r"[\s，。！？、；：“”‘’「」『』,.!?;:\"'()（）【】\[\]*#>-]", "", s or "")


def import_judgments(rows, items, no, src):
    """把新判词并进判词清单：内容一样的（不计标点空格）保留原状态，不重复加。返回 (新增, 已有)。"""
    have = {_jkey(r.get("条目", "")) for r in rows}
    added = kept = 0
    for it in items:
        k = _jkey(it)
        if not k:
            continue
        if k in have:
            kept += 1
            continue
        have.add(k)
        rows.append({"状态": "待处理", "条目": it, "对应章": no, "来源": src, "备注": ""})
        added += 1
    return added, kept


def _tabletab_paste(self):
    w = tk.Toplevel(self.lw.win)
    w.title("粘贴导入判词（按编号或按行自动分条；已有的保留原状态）")
    w.geometry("600x460")
    t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11))
    t.pack(fill="both", expand=True, padx=6, pady=6)
    f = ttk.Frame(w)
    f.pack(fill="x", padx=6, pady=(0, 6))
    ttk.Label(f, text="来源/轮次：").pack(side="left")
    src = tk.StringVar(value=time.strftime("%m-%d") + " 判词")
    ttk.Entry(f, textvariable=src, width=16).pack(side="left")
    ttk.Label(f, text="对应章：").pack(side="left", padx=(10, 0))
    chv = tk.StringVar(value=str(self.app.chapter_no() or ""))
    ttk.Entry(f, textvariable=chv, width=6).pack(side="left")

    def go():
        items = split_judgments(t.get("1.0", "end-1c"))
        if not items:
            messagebox.showinfo(APP_NAME, "没有内容可导入。", parent=w)
            return
        added, kept = import_judgments(self.rows(), items, chv.get().strip(), src.get())
        self.app.mark_dirty()
        self.fill()
        w.destroy()
        messagebox.showinfo(APP_NAME, f"新增 {added} 条，已有 {kept} 条保留原状态。\n改完一条，双击它的「状态」打勾。",
                            parent=self.lw.win)
    ttk.Button(f, text="导入", command=go).pack(side="right")


TableTab.paste = _tabletab_paste


def _ai_to_judge(self):
    txt = self.t.get("1.0", "end-1c").strip()
    if not txt or txt.startswith("正在问") or txt.startswith(("出错了", "接口返回错误")):
        return
    added, kept = import_judgments(self.app.table("判词"), split_judgments(txt), str(self.app.chapter_no() or ""),
                                   "AI " + self.kind.get())
    self.app.mark_dirty()
    messagebox.showinfo(APP_NAME, f"判词清单新增 {added} 条，已有 {kept} 条保留原状态。", parent=self.win)


AIWindow.to_judge = _ai_to_judge


# ---------- 一键判词包 ----------
JUDGE_SECTIONS = ["套话", "时代词", "句式", "章末总结", "敏感词"]


def build_judge_pack(title, no, body, bp, cl, wc_range=None):
    out = ["你是一位严格、直率的网文审稿编辑。请审下面这一章，只挑问题，不要改写全文。",
           "输出要求：",
           "1. 按编号逐条列出，每条一行或一小段，方便我逐条勾选；",
           "2. 每条写清：原句（照抄）→ 问题 → 改法建议；",
           "3. 先列硬伤（前后矛盾、时代词出戏、人物不该知道的事、数字/道具对不上），再列节奏与爽点，最后列文字问题；",
           "4. 对照「本章蓝图」，说明小目标、冲突和章末钩子有没有落地；",
           "5. 不要寒暄，不要总结性的夸奖。", ""]
    out.append(f"【章节】第 {no} 章　{title}　（{count_words(body)} 字"
               + (f"，目标 {wc_range[0]}–{wc_range[1]} 字" if wc_range else "") + "）")
    bp = bp or {}
    fields = [(k, (bp.get(k) or "").strip()) for k in BLUEPRINT_FIELDS]
    if any(v for _, v in fields):
        out += ["", "【本章蓝图】"] + [f"· {k}：{v}" for k, v in fields if v]
    else:
        out += ["", "【本章蓝图】（这一章还没填蓝图）"]
    lines = []
    for sec in JUDGE_SECTIONS:
        words = [p for p, _ in cl.get(sec, []) if p and not re.search(r"[\\()\[\]{}?*+|^$]", p)]
        if words:
            lines.append(f"· {sec}：" + "、".join(words[:120]))
    if lines:
        out += ["", "【检查表：以下词句请重点留意】"] + lines
    out += ["", "【正文】", body.strip()]
    return "\n".join(out)


class JudgePackWindow:
    def __init__(self, app):
        self.app = app
        nid = app.ancestor_of_type(app.cur, "chapter") if app.cur else None
        if not nid:
            messagebox.showinfo(APP_NAME, "先在目录里选一章。")
            return
        app.sync_editor()
        text = build_judge_pack(app.nodes[nid]["title"], app.chapter_no(nid) or "?", app.chapter_text(nid),
                                app.ext.get("blueprint", {}).get(nid), app.checklist(), app.ext.get("wc_range"))
        w = self.win = tk.Toplevel(app.root)
        w.title(f"一键判词包（{len(text):,} 字符，粘给外部 AI 审稿）")
        w.geometry("800x620")
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        ttk.Button(top, text="复制到剪贴板", command=self.copy).pack(side="left")
        ttk.Button(top, text="把 AI 的回复粘贴导入判词清单…",
                   command=self.paste_back).pack(side="left", padx=6)
        self.info = tk.StringVar(value="当前章正文 + 本章蓝图 + 检查表已拼好；下面可以先改再复制。")
        ttk.Label(top, textvariable=self.info).pack(side="left", padx=8)
        self.t = tk.Text(w, wrap="char", font=(FONT_FAMILY, 11), undo=True)
        self.t.pack(fill="both", expand=True, padx=6, pady=(0, 6))
        set_text(self.t, text)
        self.copy()

    def paste_back(self):
        lw = LedgerWindow(self.app, "判词")
        lw.tabs["判词"].paste()

    def copy(self):
        s = self.t.get("1.0", "end-1c")
        self.win.clipboard_clear()
        self.win.clipboard_append(s)
        self.info.set(f"已复制 {len(s):,} 字符。去外部 AI 粘贴；回复拿回来后点左边按钮导入。")


# ---------- 一键导入整本 TXT ----------
_NUM = "0-9０-９零一二三四五六七八九十百千万两〇"
VOL_LINE = re.compile(rf"^第[{_NUM}]+[卷部集](?:[ \t\u3000:：·、.\-—]*(.{{0,30}}))?$")
CHAP_LINE = re.compile(rf"^(?:第[{_NUM}]+[章回节](?:[ \t\u3000:：·、.\-—]*(.{{0,30}}))?|序章.{{0,20}}|楔子.{{0,20}}|"
                       rf"引子.{{0,20}}|序言|前言|尾声.{{0,20}}|番外.{{0,20}}|后记)$")


def _heading_ok(s):
    """标题行不该像正文句子：不以句号问号等结尾，中间也没有句号。"""
    return not re.search(r"[。！？；，、…”」]$", s) and "。" not in s


def parse_book_txt(text):
    """把整本 TXT 切成卷/章。返回 (卷列表, 提示)。卷：{title, chapters:[{title, body}]}"""
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    vols, cur_vol, cur_ch, pre = [], None, None, []

    def ensure_vol():
        nonlocal cur_vol
        if cur_vol is None:
            cur_vol = {"title": "第一卷", "chapters": [], "auto": True}
            vols.append(cur_vol)
        return cur_vol
    for raw in text.split("\n"):
        s = raw.strip(" \t\u3000\ufeff")
        if s and len(s) <= 40 and _heading_ok(s) and VOL_LINE.match(s):
            cur_vol = {"title": s, "chapters": []}
            vols.append(cur_vol)
            cur_ch = None
            continue
        if s and len(s) <= 40 and _heading_ok(s) and CHAP_LINE.match(s):
            cur_ch = {"title": s, "lines": []}
            ensure_vol()["chapters"].append(cur_ch)
            continue
        if cur_ch is None:
            if cur_vol is None:
                pre.append(raw)
            else:
                cur_vol.setdefault("intro", []).append(raw)
            continue
        cur_ch["lines"].append(raw)
    for v in vols:
        intro = "\n".join(v.pop("intro", [])).strip()
        if count_words(intro):
            v["chapters"].insert(0, {"title": "（卷首）", "lines": intro.split("\n")})
        for c in v["chapters"]:
            body = "\n".join(c.pop("lines")).strip("\n")
            c["body"] = "\n".join(ln.rstrip() for ln in body.split("\n"))
    # 目录页：同名章在后面又出现、且自己是空的，删掉
    def tkey(t):
        return re.sub(r"[\s\u3000:：·、.\-—]", "", t)
    all_titles = [tkey(c["title"]) for v in vols for c in v["chapters"]]
    for v in vols:
        keep = []
        for c in v["chapters"]:
            k = tkey(c["title"])
            if not count_words(c["body"]) and all_titles.count(k) > 1:
                all_titles.remove(k)
                continue
            keep.append(c)
        v["chapters"] = keep
    vols = [v for v in vols if v["chapters"] or count_words(v["title"])]
    pre_txt = "\n".join(pre).strip()
    if count_words(pre_txt) > 0:
        if not vols:
            vols = [{"title": "第一卷", "chapters": [], "auto": True}]
        vols[0]["chapters"].insert(0, {"title": "（开头/简介）", "body": pre_txt})
    return vols


def book_to_tree(vols):
    return [{"type": "volume", "title": v["title"],
             "children": [{"type": "chapter", "title": c["title"], "body": c["body"]} for c in v["chapters"]]}
            for v in vols]


class ImportBookWindow:
    def __init__(self, app):
        self.app = app
        if not app.confirm_discard():
            return
        p = filedialog.askopenfilename(title="选择整本小说 TXT", filetypes=[("文本文件", "*.txt"), ("所有文件", "*.*")])
        if not p:
            return
        try:
            text = read_any(p)
        except OSError as ex:
            messagebox.showerror(APP_NAME, f"读不了这个文件：{ex}")
            return
        self.title_ = os.path.splitext(os.path.basename(p))[0]
        self.vols = parse_book_txt(text)
        if not any(v["chapters"] for v in self.vols):
            messagebox.showwarning(APP_NAME, "没找到「第X章」这样的标题，没法自动切章。\n"
                                             "请检查标题是不是单独占一行。")
            return
        w = self.win = tk.Toplevel(app.root)
        w.title(f"导入整本 TXT · 先看切分结果（{self.title_}）")
        w.geometry("760x620")
        w.transient(app.root)
        top = ttk.Frame(w)
        top.pack(fill="x", padx=6, pady=6)
        ttk.Label(top, text="书名：").pack(side="left")
        self.name = tk.StringVar(value=self.title_)
        ttk.Entry(top, textvariable=self.name, width=24).pack(side="left")
        self.info = tk.StringVar()
        ttk.Label(w, textvariable=self.info, padding=(8, 0), foreground="#444").pack(anchor="w")
        f, self.tv = make_tree(w, ("卷/章", "字数", "提示"), (420, 80, 200), 22)
        f.pack(fill="both", expand=True, padx=6, pady=6)
        self.tv.tag_configure("vol", font=(FONT_FAMILY, 10, "bold"))
        self.tv.tag_configure("warn", foreground="#c62828")
        self.tv.bind("<<TreeviewSelect>>", self.peek)
        self.prev = tk.Text(w, height=6, wrap="char", font=(FONT_FAMILY, 10), bg="#f4f1ea")
        self.prev.pack(fill="x", padx=6)
        bf = ttk.Frame(w)
        bf.pack(fill="x", padx=6, pady=6)
        ttk.Button(bf, text="取消", command=w.destroy).pack(side="right")
        ttk.Button(bf, text="确认导入", command=self.go).pack(side="right", padx=6)
        self.fill()

    def fill(self):
        n_ch = total = empty = big = 0
        self.index = {}
        for vi, v in enumerate(self.vols):
            vid = f"v{vi}"
            self.tv.insert("", "end", iid=vid, values=(v["title"] + ("（自动建的）" if v.get("auto") else ""), "", ""),
                           tags=("vol",), open=True)
            for ci, c in enumerate(v["chapters"]):
                wc = count_words(c["body"])
                n_ch += 1
                total += wc
                tip, tags = "", ()
                if wc == 0:
                    tip, tags = "空章", ("warn",)
                    empty += 1
                elif wc > 12000:
                    tip, tags = "特别长，可能漏切", ("warn",)
                    big += 1
                iid = f"c{vi}_{ci}"
                self.index[iid] = c
                self.tv.insert(vid, "end", iid=iid, values=("　" + c["title"], f"{wc:,}", tip), tags=tags)
        self.info.set(f"识别到 {len(self.vols)} 卷、{n_ch} 章，共 {total:,} 字"
                      + (f"；空章 {empty} 个" if empty else "") + (f"；超长 {big} 章" if big else "")
                      + "。点一章看开头；没问题就点「确认导入」。")

    def peek(self, e=None):
        sel = self.tv.selection()
        c = self.index.get(sel[0]) if sel else None
        set_text(self.prev, (c["body"][:300] + "……") if c else "")

    def go(self):
        app = self.app
        title = self.name.get().strip() or self.title_
        app.new_project_state(title)
        app.tree.delete(*app.tree.get_children())
        app.nodes, app.bodies, app.wc = {}, {}, {}
        app.populate(book_to_tree(self.vols))
        app.after_load()
        app.refresh_marks()
        app.dirty = True
        self.win.destroy()
        messagebox.showinfo(APP_NAME, "切好了。接下来选个地方，保存成新的作品文件夹（原来的 TXT 不会动）。")
        app.cmd_save()


# ---------- 一键拆书报告 ----------
COOL_KEYS = {
    "打脸": ["打脸", "脸色铁青", "脸色一变", "脸色大变", "哑口无言", "面红耳赤", "无地自容", "不可能", "怎么可能", "跪下",
           "跪地", "求饶", "目瞪口呆", "瞠目结舌", "鸦雀无声", "哗然"],
    "反转": ["竟然", "居然", "原来", "没想到", "谁知", "不料", "却是", "真相"],
    "升级": ["突破", "晋升", "晋级", "境界", "升级", "大成", "领悟", "觉醒", "册封", "升官", "赏赐"],
    "揭秘": ["秘密", "身份", "真相", "揭开", "当年", "幕后"],
    "甜": ["心跳", "脸红", "耳根", "温柔", "宠", "护着", "牵起", "拥入怀"],
}


def cool_counts(body):
    return {k: sum(body.count(w) for w in ws) for k, ws in COOL_KEYS.items()}


def chaishu_report(book, chapters, stats, notes, summary_text, cl):
    """chapters: [(title, body)]；返回 Markdown。"""
    n = len(chapters)
    out = [f"# 拆书报告：《{book}》", "", f"> 生成于 {time.strftime('%Y-%m-%d %H:%M')}。爽点按关键词粗估，仅供参考。", ""]
    out += ["## 全书概况", "", "```", summary_text or "", "```", ""]
    # 节奏
    words = [s["words"] for s in stats] or [0]
    mx = max(words) or 1
    out += ["## 节奏（每章字数 / 段落 / 对话占比）", "",
            "| # | 章节 | 字数 | 段数 | 平均段长 | 对话占比 | 字数条 |", "|---|---|---|---|---|---|---|"]
    mets = []
    for i, ((t, b), s) in enumerate(zip(chapters, stats)):
        m = chapter_metrics(b)
        mets.append(m)
        bar = "█" * max(1, round(m["words"] * 12 / mx)) if m["words"] else ""
        out.append(f"| {i + 1} | {t} | {m['words']:,} | {m['paras']} | {m['avg']:.0f} | {m['dialog']:.0%} | {bar} |")
    if n >= 10:
        out += ["", "每 10 章一段的平均："]
        for k in range(0, n, 10):
            seg = mets[k:k + 10]
            out.append(f"- 第 {k + 1}–{k + len(seg)} 章：平均 {sum(x['words'] for x in seg) // len(seg):,} 字，"
                       f"对话 {sum(x['dialog'] for x in seg) / len(seg):.0%}，平均段长 {sum(x['avg'] for x in seg) / len(seg):.0f}")
    # 章末钩子
    hs_all = [hook_strength(m["last"], cl) for m in mets]
    strong = sum(1 for h in hs_all if h == "强")
    out += ["", "## 章末钩子清单", "", f"强钩子 {strong} 章 / 共 {n} 章（问句、感叹、省略号、对白收尾算「强」）", "",
            "| # | 章节 | 强弱 | 最后一句 |", "|---|---|---|---|"]
    for i, ((t, _), m, h) in enumerate(zip(chapters, mets, hs_all)):
        last = m["last"].replace("|", "｜")[:80]
        out.append(f"| {i + 1} | {t} | {h} | {last} |")
    # 爽点
    cc = [cool_counts(b) for _, b in chapters]
    kinds = list(COOL_KEYS)
    out += ["", "## 爽点分布（关键词粗估）", "", "| # | 章节 | " + " | ".join(kinds) + " | 合计 |",
            "|---|---|" + "---|" * (len(kinds) + 1)]
    for i, ((t, _), c) in enumerate(zip(chapters, cc)):
        out.append(f"| {i + 1} | {t} | " + " | ".join(str(c[k] or "") for k in kinds) + f" | {sum(c.values())} |")
    tot = {k: sum(c[k] for c in cc) for k in kinds}
    out += ["", "全书合计：" + "，".join(f"{k} {v}" for k, v in tot.items())]
    if n:
        dense = sorted(range(n), key=lambda i: -sum(cc[i].values()))[:5]
        out.append("最密集的章：" + "、".join(f"{chapters[i][0]}（{sum(cc[i].values())}）" for i in sorted(dense)))
        gaps, run = [], 0
        for i in range(n):
            run = run + 1 if sum(cc[i].values()) <= 1 else 0
            if run == 3:
                gaps.append(chapters[i][0])
        if gaps:
            out.append("连续 3 章几乎没有爽点关键词，到这些章为止：" + "、".join(gaps[:10]))
    # 笔记
    if notes:
        out += ["", "## 逐章笔记", ""]
        for i, (t, _) in enumerate(chapters):
            if str(i) in notes:
                out += [f"### {t}", "", notes[str(i)].strip(), ""]
    return "\n".join(out) + "\n"


def _chaishu_export(self):
    if not self.chapters:
        messagebox.showinfo(APP_NAME, "先点「导入 TXT 小说…」导入一本。", parent=self.win)
        return
    self.sync_note()
    p = filedialog.asksaveasfilename(parent=self.win, title="导出拆书报告", defaultextension=".md",
                                     initialfile=f"拆书报告-{safe_name(self.book)}.md", filetypes=[("Markdown", "*.md")])
    if not p:
        return
    try:
        md = chaishu_report(self.book, self.chapters, self.stats, self.notes,
                            getattr(self, "summary_text", ""), self.app.checklist())
        write_text(p, md)
    except OSError as ex:
        messagebox.showerror(APP_NAME, f"报告没存上：{ex}", parent=self.win)
        return
    self.save_notes(quiet=True)
    self.info.set("报告已导出：节奏、对话占比、章末钩子清单、爽点分布、逐章笔记。")


ChaiShuWindow.export = _chaishu_export


# ---------- 一键备份到同步盘文件夹 ----------
def mirror_copy(src, dest_root):
    """把作品文件夹增量复制到 dest_root/作品名/。只复制新的或改过的文件。返回复制的文件数。"""
    src = os.path.abspath(src)
    dest = os.path.join(os.path.abspath(dest_root), os.path.basename(src.rstrip("\\/")))
    a, b = os.path.normcase(src), os.path.normcase(os.path.abspath(dest_root))
    if a == b or b.startswith(a + os.sep) or a.startswith(os.path.normcase(dest) + os.sep) or \
            os.path.normcase(dest) == a:
        raise RuntimeError("备份文件夹不能是作品文件夹本身或在它里面。")
    n = 0
    for root_, dirs, files in os.walk(src):
        rel = os.path.relpath(root_, src)
        td = os.path.join(dest, rel) if rel != "." else dest
        os.makedirs(td, exist_ok=True)
        for fn in files:
            if fn.endswith(".tmp"):
                continue
            s, t = os.path.join(root_, fn), os.path.join(td, fn)
            try:
                ss = os.stat(s)
                if os.path.exists(t):
                    ts = os.stat(t)
                    if ts.st_size == ss.st_size and abs(ts.st_mtime - ss.st_mtime) < 2:
                        continue
                shutil.copy2(s, t + ".tmp")
                os.replace(t + ".tmp", t)
                n += 1
            except FileNotFoundError:
                continue
    return n


class MirrorSettings:
    def __init__(self, app):
        self.app = app
        w = self.win = tk.Toplevel(app.root)
        w.title("一键备份到指定文件夹（同步盘）")
        w.geometry("600x260")
        self.var = tk.StringVar(value=load_config().get("mirror_dir", ""))
        ttk.Label(w, text="每次保存（包括自动保存）后，把整个作品文件夹复制一份到这里：", padding=8).pack(anchor="w")
        f = ttk.Frame(w)
        f.pack(fill="x", padx=8)
        ttk.Entry(f, textvariable=self.var, width=60).pack(side="left", fill="x", expand=True)
        ttk.Button(f, text="选择…", command=self.pick).pack(side="left", padx=4)
        ttk.Label(w, text="比如坚果云或 OneDrive 里的一个文件夹。只复制改过的文件，很快；\n"
                          "复制失败不会打断写作，只在底下状态栏提示。这个设置只存在这台电脑上。",
                  padding=8, foreground="#555").pack(anchor="w")
        bf = ttk.Frame(w)
        bf.pack(fill="x", padx=8, pady=8)
        ttk.Button(bf, text="关闭自动备份", command=self.off).pack(side="left")
        ttk.Button(bf, text="保存并立即备份一次", command=self.save).pack(side="right")

    def pick(self):
        d = filedialog.askdirectory(parent=self.win, title="选择备份文件夹")
        if d:
            self.var.set(os.path.normpath(d))

    def _store(self, val):
        c = load_config()
        if val:
            c["mirror_dir"] = val
        else:
            c.pop("mirror_dir", None)
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(c, f, ensure_ascii=False)
            return True
        except OSError as ex:
            messagebox.showerror(APP_NAME, f"设置没存上：{ex}", parent=self.win)
            return False

    def off(self):
        if self._store(""):
            self.var.set("")
            self.app.status.set("已关闭自动备份到同步盘。")
            self.win.destroy()

    def save(self):
        d = self.var.get().strip()
        if not d:
            return self.off()
        if not os.path.isdir(d):
            messagebox.showwarning(APP_NAME, "这个文件夹不存在。", parent=self.win)
            return
        if self._store(d):
            self.win.destroy()
            if self.app.path:
                self.app.mirror_now(force=True)
            else:
                messagebox.showinfo(APP_NAME, "设好了。作品第一次保存后就开始自动备份。")


class V5:
    def reset_state(self):
        self._v4_reset_state()
        self._mirror_busy = False
        self._mirror_again = False

    def checklist(self):
        cl = self._v4_checklist()
        p = self.checklist_path()
        try:
            t = read_text(p)
            if t and V5_AGE_MARK not in t:
                write_text(p, upgrade_checklist(t))
                cl = parse_checklist(read_text(p))
        except OSError:
            pass
        return cl

    def save_to(self, folder, quiet=False):
        ok = self._v4_save_to(folder, quiet)
        if ok:
            self.mirror_now()
        return ok

    def mirror_now(self, force=False):
        d = load_config().get("mirror_dir")
        if not d or not self.path:
            return
        if self._mirror_busy:
            self._mirror_again = True
            return
        self._mirror_busy = True
        src = self.path

        def done(msg):
            self._mirror_busy = False
            try:
                self.status.set(msg)
            except Exception:
                pass
            if self._mirror_again:
                self._mirror_again = False
                self.mirror_now()

        def work():
            try:
                if not os.path.isdir(d):
                    raise RuntimeError(f"找不到文件夹 {d}（同步盘没开或改了位置？）")
                n = mirror_copy(src, d)
                msg = f"已备份到同步盘文件夹（{time.strftime('%H:%M')}，更新 {n} 个文件）"
            except Exception as ex:
                msg = f"⚠ 备份到同步盘失败：{ex}　稿子已正常保存在作品文件夹，不影响写作。"
            try:
                self.root.after(0, lambda: done(msg))
            except Exception:
                self._mirror_busy = False
        threading.Thread(target=work, daemon=True).start()

    def build_ui(self):
        self._v4_build_ui()
        mb = self.root.nametowidget(self.root["menu"])

        def sub(label):
            return self.root.nametowidget(mb.entrycget(label, "menu"))
        fm = sub("文件")
        i = fm.index("导入 v1 旧项目（.json）…")
        fm.insert_command(i, label="一键导入整本 TXT（自动切卷/章，先预览）…", command=lambda: ImportBookWindow(self))
        i = fm.index("回收站…")
        fm.insert_command(i + 1, label="一键备份到指定文件夹（同步盘）…", command=lambda: MirrorSettings(self))
        ck = sub("检查")
        i = ck.index("AI 审稿（只看不改）…")
        ck.insert_command(i, label="一键判词包（复制给外部 AI 审稿）…", command=lambda: JudgePackWindow(self))
        self.editor_menu.add_command(label="一键判词包（复制本章）", command=lambda: JudgePackWindow(self))
        hm = sub("帮助")
        hm.add_command(label="出错记录（错误日志）…", command=self.cmd_error_log)

    def cmd_error_log(self):
        t = read_text(ERROR_LOG) or "还没有出错记录。"
        TextWindow(self, "出错记录（发给帮你改软件的人看）", t[-20000:])


for _name in ["reset_state", "checklist", "save_to", "build_ui"]:
    setattr(App, "_v4_" + _name, getattr(App, _name))
for _name, _fn in list(V5.__dict__.items()):
    if callable(_fn) and not _name.startswith("__"):
        setattr(App, _name, _fn)

HELP_TEXT += """

v5 新增
· 文件 › 一键导入整本 TXT：按「第X卷」「第X章」自动切成卷/章，先看切分结果再导入。
· 文件 › 一键备份到指定文件夹：选一个同步盘里的文件夹，每次保存后自动复制一份过去；失败只在状态栏提示。
· 检查 › 一键判词包：当前章正文 + 本章蓝图 + 检查表拼成提示词，自动复制，粘给外部 AI；回复拿回来在判词清单里「粘贴导入」，已有的条目保留原状态。
· 工具 › 拆书 › 导出拆书报告：节奏、对话占比、章末钩子清单、爽点分布，存成 Markdown。
· 检查表的 [时代词] 预置了一批现代词（老作品第一次检查时自动补进去，你原来的不动）。
· AI 接口设置里写明了 Key 存在哪、正文会发给谁；不填 Key 软件完全不联网。
· 任何按钮出错都会弹中文提示，不会闪退；详细记录在 帮助 › 出错记录。"""


# ---------- 出错不崩：所有按钮、菜单、快捷键的错误都拦下来 ----------
def _log_error(exc, val, tb):
    try:
        os.makedirs(CONFIG_DIR, exist_ok=True)
        with open(ERROR_LOG, "a", encoding="utf-8") as f:
            f.write(f"\n==== {time.strftime('%Y-%m-%d %H:%M:%S')} v5 ====\n")
            f.write("".join(traceback.format_exception(exc, val, tb)))
    except Exception:
        pass


ERROR_HINTS = [
    (PermissionError, "没有权限读写这个文件，可能被同步盘或别的程序占用了，稍等再试。"),
    (FileNotFoundError, "找不到文件或文件夹，可能被移动、改名或同步盘还没下载完。"),
    (OSError, "读写文件出了问题（磁盘满了、文件被占用或路径太长）。"),
    (UnicodeError, "文字编码不对，文件可能不是 UTF-8 / GBK。"),
    (MemoryError, "内存不够，文件太大了。"),
]


def friendly_error(val):
    for t, hint in ERROR_HINTS:
        if isinstance(val, t):
            return hint
    return "这个操作没能完成。"


def install_error_handler(root):
    def handler(exc, val, tb):
        _log_error(exc, val, tb)
        try:
            messagebox.showerror(APP_NAME, f"{friendly_error(val)}\n\n已经拦下，软件不会关，稿子不受影响。\n"
                                           f"（技术信息：{exc.__name__}: {str(val)[:200]}）\n"
                                           f"详细记录在「帮助 › 出错记录」。")
        except Exception:
            pass
    root.report_callback_exception = handler

    def th(args):
        _log_error(args.exc_type, args.exc_value, args.exc_traceback)
        try:
            root.after(0, lambda: handler(args.exc_type, args.exc_value, args.exc_traceback))
        except Exception:
            pass
    threading.excepthook = th


def main():
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    install_error_handler(root)
    try:
        ttk.Style().theme_use("vista")
    except tk.TclError:
        pass
    try:
        App(root)
    except Exception:
        _log_error(*sys.exc_info())
        try:
            root.destroy()
        except Exception:
            pass
        cfg = load_config()
        bad = cfg.pop("last", None)
        try:
            with open(CONFIG_FILE, "w", encoding="utf-8") as f:
                json.dump(cfg, f, ensure_ascii=False)
        except OSError:
            pass
        root = tk.Tk()
        install_error_handler(root)
        messagebox.showwarning(APP_NAME, f"上次的作品没能打开，先给你一个空白作品。\n"
                                         f"（{bad or ''}）请用「文件 › 打开作品文件夹」重新打开；详细记录在「帮助 › 出错记录」。")
        App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
