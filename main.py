# -*- coding: utf-8 -*-
"""
制度索引工具
============
对「玻色制度发布版本-PDF」目录下的公司管理制度 PDF 建立全文索引，
并结合「研发团队职责梳理 V2.xlsx」提供职责速查。

功能：
  1. PDF 逐页全文索引（SQLite 缓存，含页码与上下文摘要）
  2. 增量更新检测（按 文件大小/修改时间/SHA1 对比，仅重建变更文件）
  3. 职责条目索引（来自 xlsx，与 PDF 原文命中分两类展示）
  4. 命中上下文约 100 字摘要、打开 PDF、复制定位信息
  5. tkinter 中文界面：顶部搜索框 / 左侧分组结果列表 / 右侧详情预览 / 状态栏

用法：
  python main.py            启动 GUI
  python main.py --selftest 不启动 GUI，构建索引并用“样机”“立项”做冒烟查询
"""

import argparse
import hashlib
import json
import os
import re
import sqlite3
import sys
import time
import traceback
from datetime import datetime

# ---------------------------------------------------------------- 常量

PDF_DIR_NAME = "玻色制度发布版本-PDF"
XLSX_NAME = "玻色量子制度-研发团队职责梳理-V2.xlsx"
DUTY_SHEET = "研发团队职责总表"
TOOL_DIR_NAME = "制度索引工具"
CACHE_DIR_NAME = "index_cache"
DB_NAME = "index.db"

CTX_HALF = 50          # 上下文摘要：命中词前后各取约 50 字，共约 100 字
MAX_SNIPPETS_PER_PAGE = 3
MAX_RESULTS_PER_GROUP = 200


def open_with_system(path):
    """跨平台调起系统默认程序打开文件。"""
    import subprocess
    if sys.platform == "darwin":
        subprocess.Popen(["open", path])
    elif os.name == "nt":
        os.startfile(path)  # noqa: SIM115
    else:
        subprocess.Popen(["xdg-open", path])


# ---------------------------------------------------------------- 路径定位

def find_workspace_root(start_dir):
    """从 start_dir 向上最多找 5 层，定位包含 PDF 目录的工作区根目录。"""
    d = os.path.abspath(start_dir)
    for _ in range(5):
        if os.path.isdir(os.path.join(d, PDF_DIR_NAME)):
            return d
        parent = os.path.dirname(d)
        if parent == d:
            break
        d = parent
    return None


def resolve_paths():
    """返回 (pdf_dir, xlsx_path, cache_dir)。exe 位于 dist\\ 下时同样适用。"""
    if getattr(sys, "frozen", False):
        start = os.path.dirname(sys.executable)
    else:
        start = os.path.dirname(os.path.abspath(__file__))

    root = find_workspace_root(start)
    if root is None:
        # 找不到工作区时退化为可执行文件所在目录
        root = start

    pdf_dir = os.path.join(root, PDF_DIR_NAME)
    xlsx_path = os.path.join(root, XLSX_NAME)

    # 索引缓存优先放工具目录下；找不到工具目录则放 exe/脚本旁边
    tool_dir = os.path.join(root, TOOL_DIR_NAME)
    if not os.path.isdir(tool_dir):
        tool_dir = start
    cache_dir = os.path.join(tool_dir, CACHE_DIR_NAME)
    os.makedirs(cache_dir, exist_ok=True)

    return pdf_dir, xlsx_path, cache_dir


# ---------------------------------------------------------------- 索引引擎

class IndexStore:
    """SQLite 索引缓存：files(签名) / pages(逐页文本) / duties(职责条目) / meta。"""

    def __init__(self, cache_dir):
        self.db_path = os.path.join(cache_dir, DB_NAME)
        self.conn = sqlite3.connect(self.db_path)
        self.conn.execute("PRAGMA journal_mode=WAL")
        self._create_tables()

    def _create_tables(self):
        c = self.conn.cursor()
        c.execute("""
            CREATE TABLE IF NOT EXISTS files (
                filename TEXT PRIMARY KEY,
                size INTEGER, mtime REAL, sha1 TEXT
            )""")
        c.execute("""
            CREATE TABLE IF NOT EXISTS pages (
                filename TEXT, page INTEGER, text TEXT,
                PRIMARY KEY (filename, page)
            )""")
        c.execute("""
            CREATE TABLE IF NOT EXISTS duties (
                seq INTEGER, doc TEXT, section TEXT, category TEXT,
                duty TEXT, audience TEXT, importance TEXT, note TEXT
            )""")
        c.execute("""
            CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT)""")
        self.conn.commit()

    # ---- 文件签名与增量判断 ----

    @staticmethod
    def _sha1(path, chunk=1 << 20):
        h = hashlib.sha1()
        with open(path, "rb") as f:
            while True:
                b = f.read(chunk)
                if not b:
                    break
                h.update(b)
        return h.hexdigest()

    def get_signature(self, filename):
        row = self.conn.execute(
            "SELECT size, mtime, sha1 FROM files WHERE filename=?",
            (filename,)).fetchone()
        return tuple(row) if row else None

    def needs_reindex(self, path, filename):
        """大小+mtime 没变则跳过；变了再比 sha1，哈希相同说明只是时间戳变化。"""
        st = os.stat(path)
        sig = self.get_signature(filename)
        if sig is None:
            return True, self._sha1(path)
        size, mtime, sha1 = sig
        if st.st_size == size and abs(st.st_mtime - mtime) < 1e-6:
            return False, sha1
        new_sha1 = self._sha1(path)
        if new_sha1 == sha1:
            # 内容未变，仅更新签名
            self.conn.execute(
                "UPDATE files SET size=?, mtime=? WHERE filename=?",
                (st.st_size, st.st_mtime, filename))
            self.conn.commit()
            return False, sha1
        return True, new_sha1

    # ---- 写入 ----

    def replace_file_index(self, filename, pages, size, mtime, sha1):
        """pages: [(page_no, text), ...]；先清旧数据再写入。"""
        cur = self.conn.cursor()
        cur.execute("DELETE FROM pages WHERE filename=?", (filename,))
        cur.executemany(
            "INSERT OR REPLACE INTO pages (filename, page, text) VALUES (?,?,?)",
            [(filename, p, t) for p, t in pages])
        cur.execute(
            "INSERT OR REPLACE INTO files (filename, size, mtime, sha1) VALUES (?,?,?,?)",
            (filename, size, mtime, sha1))
        self.conn.commit()

    def remove_file_index(self, filename):
        self.conn.execute("DELETE FROM pages WHERE filename=?", (filename,))
        self.conn.execute("DELETE FROM files WHERE filename=?", (filename,))
        self.conn.commit()

    def indexed_files(self):
        return [r[0] for r in self.conn.execute(
            "SELECT filename FROM files ORDER BY filename")]

    def replace_duties(self, duties, xlsx_sig):
        cur = self.conn.cursor()
        cur.execute("DELETE FROM duties")
        cur.executemany(
            "INSERT INTO duties VALUES (?,?,?,?,?,?,?,?)",
            [tuple(d) for d in duties])
        cur.execute(
            "INSERT OR REPLACE INTO meta (key, value) VALUES ('xlsx_sig', ?)",
            (json.dumps(xlsx_sig),))
        self.conn.commit()

    def xlsx_sig(self):
        row = self.conn.execute(
            "SELECT value FROM meta WHERE key='xlsx_sig'").fetchone()
        return json.loads(row[0]) if row else None

    def all_pages(self):
        return self.conn.execute(
            "SELECT filename, page, text FROM pages ORDER BY filename, page"
        ).fetchall()

    def all_duties(self):
        return self.conn.execute(
            "SELECT seq, doc, section, category, duty, audience, importance, note"
            " FROM duties ORDER BY seq").fetchall()

    def duty_count(self):
        return self.conn.execute("SELECT COUNT(*) FROM duties").fetchone()[0]

    def set_meta(self, key, value):
        self.conn.execute(
            "INSERT OR REPLACE INTO meta (key, value) VALUES (?,?)",
            (key, value))
        self.conn.commit()

    def get_meta(self, key, default=""):
        row = self.conn.execute(
            "SELECT value FROM meta WHERE key=?", (key,)).fetchone()
        return row[0] if row else default

    def close(self):
        self.conn.close()


# ---------------------------------------------------------------- PDF / XLSX 解析

def extract_pdf_pages(path):
    """逐页提取文本，返回 [(页码从1开始, 文本), ...]。优先 pdfplumber，失败回退 pypdf。"""
    pages = []
    try:
        import pdfplumber
        with pdfplumber.open(path) as pdf:
            for i, page in enumerate(pdf.pages, 1):
                try:
                    text = page.extract_text() or ""
                except Exception:
                    text = ""
                pages.append((i, text))
        return pages
    except ImportError:
        pass
    from pypdf import PdfReader
    reader = PdfReader(path)
    for i, page in enumerate(reader.pages, 1):
        try:
            text = page.extract_text() or ""
        except Exception:
            text = ""
        pages.append((i, text))
    return pages


def load_duties_from_xlsx(path):
    """读取职责总表，返回 list[dict]。"""
    import openpyxl
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    if DUTY_SHEET not in wb.sheetnames:
        wb.close()
        raise ValueError("未找到工作表：%s" % DUTY_SHEET)
    ws = wb[DUTY_SHEET]
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    duties = []
    for r in rows[1:]:
        if r is None or r[0] is None:
            continue
        vals = [("" if v is None else str(v).strip()) for v in r]
        vals += [""] * (8 - len(vals))
        duties.append({
            "seq": vals[0], "doc": vals[1], "section": vals[2],
            "category": vals[3], "duty": vals[4], "audience": vals[5],
            "importance": vals[6], "note": vals[7],
        })
    return duties


# ---------------------------------------------------------------- 扫描（含增量检测）

def scan_and_index(store, pdf_dir, xlsx_path, log=print):
    """对比签名增量重建索引。返回 (新增/变更数, 删除数, 跳过数)。"""
    rebuilt, removed, skipped = 0, 0, 0

    if os.path.isdir(pdf_dir):
        disk_files = {f for f in os.listdir(pdf_dir)
                      if f.lower().endswith(".pdf")}
    else:
        disk_files = set()
        log("警告：未找到 PDF 目录 %s" % pdf_dir)

    # 1) 已删除的 PDF：清掉索引
    for old in store.indexed_files():
        if old not in disk_files:
            store.remove_file_index(old)
            removed += 1
            log("移除已删除文件索引：%s" % old)

    # 2) 新增 / 变更的 PDF：重建该文件索引
    for fname in sorted(disk_files):
        path = os.path.join(pdf_dir, fname)
        try:
            need, sha1 = store.needs_reindex(path, fname)
        except Exception as e:
            log("读取失败 %s：%s" % (fname, e))
            continue
        if not need:
            skipped += 1
            continue
        log("索引文件：%s ..." % fname)
        t0 = time.time()
        try:
            pages = extract_pdf_pages(path)
            st = os.stat(path)
            store.replace_file_index(fname, pages, st.st_size, st.st_mtime, sha1)
            rebuilt += 1
            log("  完成：%d 页，耗时 %.1fs" % (len(pages), time.time() - t0))
        except Exception as e:
            log("  索引失败 %s：%s" % (fname, e))

    # 3) 职责 xlsx：按签名增量重载
    if os.path.isfile(xlsx_path):
        st = os.stat(xlsx_path)
        sig = [st.st_size, st.st_mtime]
        if sig != store.xlsx_sig():
            try:
                duties = load_duties_from_xlsx(xlsx_path)
                store.replace_duties(
                    [(d["seq"], d["doc"], d["section"], d["category"],
                      d["duty"], d["audience"], d["importance"], d["note"])
                     for d in duties], sig)
                log("职责条目已更新：%d 条" % len(duties))
            except Exception as e:
                log("职责表读取失败：%s" % e)
    else:
        log("警告：未找到职责梳理表 %s" % xlsx_path)

    store.set_meta("last_scan", datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    return rebuilt, removed, skipped


# ---------------------------------------------------------------- 检索

def split_terms(query):
    terms = [t for t in re.split(r"\s+", query.strip()) if t]
    return terms


def make_snippet(text, term, half=CTX_HALF):
    """返回 (摘要, 命中起始, 命中长度)。摘要约 2*half+len(term) 字。"""
    idx = text.find(term)
    if idx < 0:
        return None, -1, 0
    start = max(0, idx - half)
    end = min(len(text), idx + len(term) + half)
    snippet = text[start:end].replace("\n", " ")
    snippet = re.sub(r"\s+", " ", snippet).strip()
    prefix = "…" if start > 0 else ""
    suffix = "…" if end < len(text) else ""
    return prefix + snippet + suffix, idx - start + len(prefix), len(term)


def search(store, query):
    """返回 {'duties': [...], 'pages': [...]}，各自按命中数排序。"""
    terms = split_terms(query)
    result = {"duties": [], "pages": []}
    if not terms:
        return result

    # 1) 职责匹配
    for row in store.all_duties():
        seq, doc, section, category, duty, audience, importance, note = row
        hay = " ".join([doc, section, category, duty, audience, importance, note])
        hits, first_term = 0, None
        for t in terms:
            c = hay.count(t)
            if c:
                hits += c
                if first_term is None:
                    first_term = t
        if hits:
            snippet, off, ln = make_snippet(duty or hay, first_term)
            result["duties"].append({
                "seq": seq, "doc": doc, "section": section,
                "category": category, "duty": duty, "audience": audience,
                "importance": importance, "note": note,
                "hits": hits, "snippet": snippet or duty[:120],
                "term": first_term,
            })
    result["duties"].sort(key=lambda x: -x["hits"])
    result["duties"] = result["duties"][:MAX_RESULTS_PER_GROUP]

    # 2) 原文命中
    for fname, page, text in store.all_pages():
        if not text:
            continue
        hits, snippets = 0, []
        for t in terms:
            c = text.count(t)
            if not c:
                continue
            hits += c
            if len(snippets) < MAX_SNIPPETS_PER_PAGE:
                sn, off, ln = make_snippet(text, t)
                if sn:
                    snippets.append({"term": t, "snippet": sn,
                                     "offset": off, "length": ln})
        if hits:
            result["pages"].append({
                "file": fname, "page": page, "hits": hits,
                "snippets": snippets,
            })
    result["pages"].sort(key=lambda x: (-x["hits"], x["file"], x["page"]))
    result["pages"] = result["pages"][:MAX_RESULTS_PER_GROUP]
    return result


def location_text_for_page(item):
    sn = item["snippets"][0]["snippet"] if item["snippets"] else ""
    return "《%s》第 %d 页 ｜ 命中 %d 次 ｜ 上下文：%s" % (
        item["file"], item["page"], item["hits"], sn)


def location_text_for_duty(item):
    return "《%s》%s ｜ 事项类别：%s ｜ 重要性：%s ｜ 适用对象：%s" % (
        item["doc"], item["section"], item["category"],
        item["importance"], item["audience"])


# ---------------------------------------------------------------- SelfTest

def run_selftest():
    pdf_dir, xlsx_path, cache_dir = resolve_paths()
    print("=" * 60)
    print("制度索引工具 · selftest")
    print("PDF 目录 : %s" % pdf_dir)
    print("职责表   : %s" % xlsx_path)
    print("索引缓存 : %s" % cache_dir)
    print("=" * 60)

    store = IndexStore(cache_dir)
    rebuilt, removed, skipped = scan_and_index(store, pdf_dir, xlsx_path)
    files = store.indexed_files()
    page_total = len(store.all_pages())
    print("-" * 60)
    print("索引文件数：%d（本次重建 %d / 跳过未变 %d / 移除 %d）"
          % (len(files), rebuilt, skipped, removed))
    print("索引页数  ：%d" % page_total)
    print("职责条目数：%d" % store.duty_count())

    ok = True
    for kw in ["样机", "立项"]:
        print("-" * 60)
        res = search(store, kw)
        print("关键词「%s」：职责匹配 %d 条，原文命中 %d 页"
              % (kw, len(res["duties"]), len(res["pages"])))
        for d in res["duties"][:2]:
            print("  [职责] 《%s》%s ｜ %s" % (d["doc"], d["section"], d["snippet"]))
        for p in res["pages"][:3]:
            sn = p["snippets"][0]["snippet"] if p["snippets"] else ""
            print("  [原文] 《%s》第 %d 页（%d 次）｜ %s"
                  % (p["file"], p["page"], p["hits"], sn))
        if not res["duties"] and not res["pages"]:
            ok = False
            print("  !! 无命中，请检查索引")

    store.close()
    print("=" * 60)
    print("SELFTEST %s" % ("PASS" if ok and files else "FAIL"))
    return 0 if ok and files else 1


# ---------------------------------------------------------------- GUI

def run_gui():
    import tkinter as tk
    from tkinter import ttk, messagebox

    pdf_dir, xlsx_path, cache_dir = resolve_paths()
    store = IndexStore(cache_dir)

    app = tk.Tk()
    app.title("制度索引工具")
    app.geometry("1080x680")

    state = {"results": {"duties": [], "pages": []},
             "item_map": {}, "status": "就绪"}

    # ---------- 顶部搜索区 ----------
    top = ttk.Frame(app, padding=6)
    top.pack(fill=tk.X)
    ttk.Label(top, text="关键词：").pack(side=tk.LEFT)
    var_query = tk.StringVar()
    entry = ttk.Entry(top, textvariable=var_query, width=36)
    entry.pack(side=tk.LEFT, padx=(0, 6))
    btn_search = ttk.Button(top, text="搜索")
    btn_search.pack(side=tk.LEFT)
    btn_rescan = ttk.Button(top, text="重新扫描")
    btn_rescan.pack(side=tk.LEFT, padx=(6, 0))
    ttk.Label(top, text="（多个关键词用空格分隔）",
              foreground="#888").pack(side=tk.LEFT, padx=8)

    # ---------- 中部：左列表 / 右详情 ----------
    mid = ttk.PanedWindow(app, orient=tk.HORIZONTAL)
    mid.pack(fill=tk.BOTH, expand=True, padx=6, pady=(0, 4))

    left = ttk.Frame(mid)
    tree = ttk.Treeview(left, columns=("info",), show="tree headings",
                        selectmode="browse")
    tree.heading("#0", text="命中结果（分组：职责匹配 / 原文命中）")
    tree.heading("info", text="摘要")
    tree.column("#0", width=190, anchor=tk.W)
    tree.column("info", width=240, anchor=tk.W)
    vsb = ttk.Scrollbar(left, orient=tk.VERTICAL, command=tree.yview)
    tree.configure(yscrollcommand=vsb.set)
    tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
    vsb.pack(side=tk.RIGHT, fill=tk.Y)
    mid.add(left, weight=2)

    right = ttk.Frame(mid)
    detail = tk.Text(right, wrap=tk.WORD, font=("Microsoft YaHei UI", 10),
                     state=tk.DISABLED, spacing2=2)
    detail.tag_configure("hl", foreground="#c00000", font=("Microsoft YaHei UI", 10, "bold"))
    detail.tag_configure("h1", font=("Microsoft YaHei UI", 11, "bold"),
                         foreground="#1a4f8a", spacing3=6)
    detail.tag_configure("dim", foreground="#777777")
    dsb = ttk.Scrollbar(right, orient=tk.VERTICAL, command=detail.yview)
    detail.configure(yscrollcommand=dsb.set)
    detail.pack(side=tk.TOP, fill=tk.BOTH, expand=True)
    mid.add(right, weight=3)

    # ---------- 底部按钮 + 状态栏 ----------
    bottom = ttk.Frame(app, padding=(6, 2))
    bottom.pack(fill=tk.X)
    btn_open = ttk.Button(bottom, text="打开PDF")
    btn_open.pack(side=tk.LEFT)
    btn_copy = ttk.Button(bottom, text="复制定位信息")
    btn_copy.pack(side=tk.LEFT, padx=6)
    ttk.Label(bottom, text="提示：系统阅读器跳页不可控，建议以“复制定位信息”为准自行翻页",
              foreground="#888").pack(side=tk.LEFT, padx=8)

    status_var = tk.StringVar()
    status = ttk.Label(app, textvariable=status_var, anchor=tk.W,
                       relief=tk.SUNKEN, padding=(6, 3))
    status.pack(fill=tk.X, side=tk.BOTTOM)

    # ---------- 逻辑 ----------

    def refresh_status():
        n = len(store.indexed_files())
        last = store.get_meta("last_scan", "从未扫描")
        status_var.set("索引文件数：%d ｜ 职责条目：%d ｜ 最后扫描：%s ｜ %s"
                       % (n, store.duty_count(), last, state["status"]))

    def set_detail(text_pairs):
        """text_pairs: [(text, tag_or_None), ...]，最后再做关键词高亮。"""
        detail.configure(state=tk.NORMAL)
        detail.delete("1.0", tk.END)
        for text, tag in text_pairs:
            detail.insert(tk.END, text, (tag,) if tag else ())
        # 关键词高亮
        for term in split_terms(var_query.get()):
            start = "1.0"
            while True:
                pos = detail.search(term, start, tk.END, nocase=False)
                if not pos:
                    break
                end = "%s+%dc" % (pos, len(term))
                detail.tag_add("hl", pos, end)
                start = end
        detail.configure(state=tk.DISABLED)

    def show_duty(item):
        pairs = [
            ("【职责匹配】序号 %s\n" % item["seq"], "h1"),
            ("所在制度：%s\n" % item["doc"], None),
            ("章节/条款：%s\n" % item["section"], None),
            ("事项类别：%s ｜ 重要性：%s ｜ 适用对象：%s\n\n"
             % (item["category"], item["importance"], item["audience"]), None),
            ("职责内容：\n%s\n\n" % item["duty"], None),
        ]
        if item["note"]:
            pairs.append(("备注/红线提示：\n%s\n" % item["note"], "dim"))
        set_detail(pairs)

    def show_page(item):
        pairs = [
            ("【原文命中】《%s》第 %d 页（命中 %d 次）\n\n"
             % (item["file"], item["page"], item["hits"]), "h1"),
        ]
        for s in item["snippets"]:
            pairs.append(("· %s\n\n" % s["snippet"], None))
        pairs.append(("文件路径：%s\n" % os.path.join(pdf_dir, item["file"]), "dim"))
        set_detail(pairs)

    def on_select(_evt=None):
        sel = tree.selection()
        if not sel:
            return
        key = state["item_map"].get(sel[0])
        if not key:
            return
        kind, idx = key
        item = state["results"][kind][idx]
        if kind == "duties":
            show_duty(item)
        else:
            show_page(item)

    def current_item():
        sel = tree.selection()
        if not sel:
            return None
        key = state["item_map"].get(sel[0])
        if not key:
            return None
        kind, idx = key
        return kind, state["results"][kind][idx]

    def do_search(_evt=None):
        q = var_query.get().strip()
        if not q:
            return
        state["status"] = "搜索中…"
        refresh_status()
        app.update_idletasks()
        res = search(store, q)
        state["results"] = res
        state["item_map"] = {}
        tree.delete(*tree.get_children())

        n_d, n_p = len(res["duties"]), len(res["pages"])
        node_d = tree.insert("", tk.END, text="职责匹配（%d 条）" % n_d,
                             values=("",), open=True)
        for i, d in enumerate(res["duties"]):
            iid = tree.insert(node_d, tk.END,
                              text="#%s %s" % (d["seq"], d["category"]),
                              values=("%s｜%s" % (d["doc"], d["snippet"][:40]),))
            state["item_map"][iid] = ("duties", i)

        node_p = tree.insert("", tk.END, text="原文命中（%d 页）" % n_p,
                             values=("",), open=True)
        for i, p in enumerate(res["pages"]):
            iid = tree.insert(node_p, tk.END,
                              text="%s 第%d页" % (p["file"], p["page"]),
                              values=("命中 %d 次" % p["hits"],))
            state["item_map"][iid] = ("pages", i)

        state["status"] = "搜索完成"
        refresh_status()
        if n_d + n_p == 0:
            set_detail([("未找到与「%s」相关的内容。" % q, "dim")])
        else:
            first = tree.get_children(node_d) or tree.get_children(node_p)
            if first:
                tree.selection_set(first[0])
                on_select()

    def do_rescan():
        state["status"] = "扫描中，请稍候…"
        refresh_status()
        app.update_idletasks()
        try:
            rebuilt, removed, skipped = scan_and_index(
                store, pdf_dir, xlsx_path,
                log=lambda m: None)
            state["status"] = "扫描完成：重建 %d，跳过 %d，移除 %d" % (
                rebuilt, skipped, removed)
        except Exception as e:
            state["status"] = "扫描失败：%s" % e
            traceback.print_exc()
        refresh_status()

    def do_open_pdf():
        cur = current_item()
        if not cur:
            messagebox.showinfo("提示", "请先在左侧选择一条结果。")
            return
        kind, item = cur
        fname = item["file"] if kind == "pages" else item["doc"] + ".pdf"
        path = os.path.join(pdf_dir, fname)
        if not os.path.isfile(path):
            # 职责条目所在制度名与 PDF 文件名可能不完全一致，做一次前缀匹配
            base = item.get("doc", "") if kind == "duties" else ""
            cand = [f for f in os.listdir(pdf_dir)
                    if f.lower().endswith(".pdf") and base and base in f] \
                if os.path.isdir(pdf_dir) else []
            if cand:
                path = os.path.join(pdf_dir, cand[0])
            else:
                messagebox.showwarning("未找到文件", "找不到 PDF：\n%s" % path)
                return
        try:
            open_with_system(path)
        except Exception as e:
            messagebox.showerror("打开失败", str(e))

    def do_copy():
        cur = current_item()
        if not cur:
            messagebox.showinfo("提示", "请先在左侧选择一条结果。")
            return
        kind, item = cur
        text = (location_text_for_duty(item) if kind == "duties"
                else location_text_for_page(item))
        app.clipboard_clear()
        app.clipboard_append(text)
        state["status"] = "已复制定位信息"
        refresh_status()

    btn_search.configure(command=do_search)
    btn_rescan.configure(command=do_rescan)
    btn_open.configure(command=do_open_pdf)
    btn_copy.configure(command=do_copy)
    entry.bind("<Return>", do_search)
    tree.bind("<<TreeviewSelect>>", on_select)

    # 启动时自动做一次增量扫描
    do_rescan()
    entry.focus_set()
    app.mainloop()
    store.close()


# ---------------------------------------------------------------- main

def main():
    parser = argparse.ArgumentParser(description="制度索引工具")
    parser.add_argument("--selftest", action="store_true",
                        help="不启动 GUI，构建索引并做冒烟查询")
    args = parser.parse_args()

    if args.selftest:
        sys.exit(run_selftest())
    run_gui()


if __name__ == "__main__":
    main()
