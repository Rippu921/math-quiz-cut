# -*- coding: utf-8 -*-
"""简单的 PC 端试卷答题程序。

把一份试卷（.doc / .docx / .pdf）加载进来后，按题目把原卷裁成一张张图片，
一题一页显示，用「上一题 / 下一题」按钮（或方向键）切换。
公式、图形都来自原卷渲染，不会丢。
"""
import hashlib
import json
import os
import queue
import re
import subprocess
import sys
import tempfile
import threading
from pathlib import Path

import numpy as np
import pymupdf
from PIL import Image, ImageTk
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

APP_DIR = Path(__file__).resolve().parent
STATE_DIR = Path(os.environ.get("LOCALAPPDATA", tempfile.gettempdir())) / "QuizApp"
STATE_FILE = STATE_DIR / "state.json"
CACHE_DIR = STATE_DIR / "cache"
CONVERT_PS1 = APP_DIR / "convert_to_pdf.ps1"
DEFAULT_DIR = Path(r"C:\Users\28459\Desktop\近几年高等数学A1期末试卷")

RENDER_ZOOM = 2.4  # PDF 点 -> 像素的放大倍数，保证题目图片清晰
INK_ZOOM = 3  # 找题目上下边界时用的渲染倍数

FOOTER_RE = re.compile(r"第\s*\d+\s*页|节\s*约\s*用\s*纸|两\s*面\s*书\s*写")
SECTION_RE = re.compile(r"^\s*([一二三四五六七八九十]+)\s*[、．.]")
QUESTION_RE = re.compile(r"^\s*(\d{1,2})\s*[．.、]")

FONT = ("Microsoft YaHei UI", 10)
FONT_BOLD = ("Microsoft YaHei UI", 10, "bold")
FONT_TITLE = ("Microsoft YaHei UI", 13, "bold")
FONT_SECTION = ("Microsoft YaHei UI", 11, "bold")
FONT_PROGRESS = ("Microsoft YaHei UI", 11, "bold")
FONT_SMALL = ("Microsoft YaHei UI", 9)


# --------------------------------------------------------------------------
# 试卷解析：PDF -> 一道道题（每道题 = 若干块裁切区域）
# --------------------------------------------------------------------------
class Question:
    def __init__(self, number, section, segments):
        self.number = number
        self.section = section
        self.segments = segments  # [(page_index, pymupdf.Rect), ...]
        self.image = None  # 渲染后的 PIL.Image，按需生成


class Paper:
    def __init__(self, source_path, pdf_path, title, questions):
        self.source_path = str(source_path)
        self.pdf_path = str(pdf_path)
        self.title = title
        self.questions = questions


def _extract_lines(page):
    """取出页面上的文字行，过滤页脚和装订线边角碎字。"""
    W, H = page.rect.width, page.rect.height
    lines = []
    for block in page.get_text("dict")["blocks"]:
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            txt = "".join(s.get("text", "") for s in line.get("spans", [])).strip()
            if not txt:
                continue
            if FOOTER_RE.search(txt):
                continue
            x0, y0, x1, y1 = line["bbox"]
            # 装订线、页边竖排文字等：贴着左右页边且只有一两个字的碎行
            if (x0 < W * 0.085 or x0 > W * 0.88) and len(txt) <= 3:
                continue
            lines.append((pymupdf.Rect(x0, y0, x1, y1), txt))
    return lines


def _columns_for_page(page, lines):
    """把一页拆成栏（这份试卷是 A3 双栏；单栏试卷会自动当成一栏）。"""
    W, H = page.rect.width, page.rect.height
    right = [l for l in lines if l[0].x0 >= W * 0.5]
    two_col = len(right) >= 3
    if not two_col:
        # 右栏没有文字时，看页面中间有没有栏间分隔竖线
        for d in page.get_drawings():
            r = d["rect"]
            if r.width < 4 and r.height > H * 0.4 and abs((r.x0 + r.x1) / 2 - W / 2) < W * 0.03:
                two_col = True
                break
    if two_col:
        # 左右留出装订线和栏间分隔线的位置
        bands = [("L", W * 0.0952, W * 0.5 - 2), ("R", W * 0.5 + 2, W * 0.9108)]
    else:
        bands = [("S", W * 0.04, W * 0.96)]
    cols = []
    for name, bx0, bx1 in bands:
        col_lines = [l for l in lines if bx0 <= l[0].x0 < bx1]
        if not col_lines:
            continue
        col_lines.sort(key=lambda x: (x[0].y0, x[0].x0))
        cols.append({"name": name, "bx0": bx0, "bx1": bx1, "lines": col_lines})
    return cols


def _ink_runs(gray, z, bx0, bx1, page_h):
    """返回该栏内所有有墨迹的纵向区段 [(y0, y1), ...]，页脚区域不算。"""
    xa, xb = max(0, int(bx0 * z)), min(gray.shape[1], int(bx1 * z))
    if xb <= xa:
        return []
    ink = (gray[:, xa:xb] < 200).any(axis=1)
    ink[int(page_h * 0.88 * z):] = False
    runs = []
    start = None
    for i, v in enumerate(ink):
        if v and start is None:
            start = i
        elif not v and start is not None:
            runs.append((start / z, i / z))
            start = None
    if start is not None:
        runs.append((start / z, len(ink) / z))
    return runs


def _block_top(runs, y):
    """y 所在墨迹块的上沿；y 落在空隙里就取最近的一块。"""
    for a, b in runs:
        if a <= y <= b:
            return a
    best = None
    for a, b in runs:
        for edge in (a, b):
            d = abs(y - edge)
            if best is None or d < best[0]:
                best = (d, edge)
    if best is not None and best[0] <= 4:
        return best[1]
    return y


def parse_pdf(pdf_path, source_path=None):
    """解析 PDF，按题号顺序切出每一道题。"""
    doc = pymupdf.open(str(pdf_path))
    try:
        slots = []  # 按阅读顺序排列的各栏
        expected = 1
        for pno, page in enumerate(doc):
            lines = _extract_lines(page)
            cols = _columns_for_page(page, lines)
            if not cols:
                continue
            pix = page.get_pixmap(matrix=pymupdf.Matrix(INK_ZOOM, INK_ZOOM), colorspace=pymupdf.csGRAY, alpha=False)
            gray = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width)
            for col in cols:
                lines_c = col["lines"]
                xmin = min(l[0].x0 for l in lines_c)
                xmax = max(l[0].x1 for l in lines_c)
                col["x0"] = max(col["bx0"], xmin - 10)
                col["x1"] = min(col["bx1"], xmax + 10)
                runs = _ink_runs(gray, INK_ZOOM, col["x0"], col["x1"], page.rect.height)
                if not runs:
                    continue
                col["ink_top"] = runs[0][0]
                col["ink_bottom"] = runs[-1][1]
                events = []
                for rect, txt in lines_c:
                    mid = (rect.y0 + rect.y1) / 2
                    if SECTION_RE.match(txt):
                        events.append({"kind": "section", "y": rect.y0, "y1": rect.y1,
                                       "top": _block_top(runs, mid),
                                       "text": re.sub(r"\s+", " ", txt).strip()})
                        continue
                    m = QUESTION_RE.match(txt)
                    num = int(m.group(1)) if m else None
                    if (num is None and re.fullmatch(r"\d{1,2}", txt) and rect.height >= 10
                            and rect.x0 <= xmin + 6):
                        # 有的卷子里题号「7」和后面的「．」被拆成了两行
                        for rect2, txt2 in lines_c:
                            if (txt2[:1] in "．.、" and abs((rect2.y0 + rect2.y1) / 2 - mid) <= 5
                                    and rect.x1 - 0.5 <= rect2.x0 <= rect.x1 + 8):
                                num = int(txt)
                                break
                    if num == expected:
                        events.append({"kind": "question", "y": rect.y0, "y1": rect.y1,
                                       "top": _block_top(runs, mid), "number": expected})
                        expected += 1
                col["events"] = events
                col["page"] = pno
                slots.append(col)

        all_events = []
        for si, col in enumerate(slots):
            for ev in col["events"]:
                ev["slot"] = si
                all_events.append(ev)

        questions = []
        q_positions = [i for i, ev in enumerate(all_events) if ev["kind"] == "question"]
        for ei in q_positions:
            ev = all_events[ei]
            section = ""
            header_y1 = None
            for j in range(ei - 1, -1, -1):
                if all_events[j]["kind"] == "section":
                    section = all_events[j]["text"]
                    if all_events[j]["slot"] == ev["slot"]:
                        header_y1 = all_events[j]["y1"]
                    break
            start_slot = ev["slot"]
            c0 = slots[start_slot]
            start_y = ev["top"] - 2
            if header_y1 is not None and ev["top"] < header_y1:
                # 大题标题和第一题墨迹连在一起：从标题下方开始
                start_y = header_y1 + 0.5
            start_y = max(c0["ink_top"] - 1, start_y)

            nxt = all_events[ei + 1] if ei + 1 < len(all_events) else None
            if nxt is None:
                end_slot, end_y = len(slots) - 1, slots[-1]["ink_bottom"] + 4
            elif nxt["kind"] == "section" and nxt["slot"] != start_slot:
                # 下一栏开头就是新的大题标题：本题在本栏结束
                end_slot, end_y = start_slot, c0["ink_bottom"] + 4
            else:
                end_slot, end_y = nxt["slot"], nxt["top"] - 2

            segs = []
            if start_slot == end_slot:
                segs.append((c0["page"], pymupdf.Rect(
                    c0["x0"], start_y, c0["x1"], min(end_y, c0["ink_bottom"] + 4))))
            else:
                segs.append((c0["page"], pymupdf.Rect(
                    c0["x0"], start_y, c0["x1"], c0["ink_bottom"] + 4)))
                for si in range(start_slot + 1, end_slot):
                    c = slots[si]
                    segs.append((c["page"], pymupdf.Rect(
                        c["x0"], c["ink_top"] - 1, c["x1"], c["ink_bottom"] + 4)))
                c = slots[end_slot]
                segs.append((c["page"], pymupdf.Rect(
                    c["x0"], c["ink_top"] - 1, c["x1"], min(end_y, c["ink_bottom"] + 4))))
            segs = [(p, r) for p, r in segs if r.height > 1 and r.width > 1]
            questions.append(Question(ev["number"], section, segs))

        title = ""
        first = doc[0]
        for block in first.get_text("dict")["blocks"]:
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                txt = "".join(s.get("text", "") for s in line.get("spans", [])).strip()
                if "试卷" in txt and "答题卡" not in txt and not txt.startswith("注意") and len(txt) <= 60:
                    title = re.sub(r"\s+", " ", txt)
                    break
            if title:
                break
        if not title:
            title = Path(source_path or pdf_path).stem
        return Paper(source_path or pdf_path, pdf_path, title, questions)
    finally:
        doc.close()


def render_question(doc, question):
    """把一道题的各段裁切区域渲染成一张图片（多段时上下拼接）。"""
    imgs = []
    for pno, rect in question.segments:
        page = doc[pno]
        clip = rect & page.rect
        if clip.is_empty or clip.height < 1 or clip.width < 1:
            continue
        pix = page.get_pixmap(matrix=pymupdf.Matrix(RENDER_ZOOM, RENDER_ZOOM), clip=clip, alpha=False)
        imgs.append(Image.frombytes("RGB", (pix.width, pix.height), pix.samples))
    if not imgs:
        return Image.new("RGB", (400, 60), "white")
    if len(imgs) == 1:
        return imgs[0]
    gap = 24
    width = max(i.width for i in imgs)
    height = sum(i.height for i in imgs) + gap * (len(imgs) - 1)
    canvas = Image.new("RGB", (width, height), "white")
    y = 0
    for img in imgs:
        canvas.paste(img, ((width - img.width) // 2, y))
        y += img.height + gap
    return canvas


# --------------------------------------------------------------------------
# 文件转换与状态
# --------------------------------------------------------------------------
def ensure_pdf(path):
    """返回可直接用 PyMuPDF 打开的 PDF 路径；.doc/.docx 先用 Word 转成 PDF 并缓存。"""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".pdf":
        return path
    if suffix not in (".doc", ".docx"):
        raise ValueError("不支持的文件类型：%s\n请选择 .doc、.docx 或 .pdf 格式的试卷。" % suffix)
    if not CONVERT_PS1.exists():
        raise FileNotFoundError("缺少转换脚本：%s" % CONVERT_PS1)
    st = path.stat()
    key = hashlib.sha1(("%s|%d|%d" % (str(path).lower(), st.st_size, int(st.st_mtime))).encode("utf-8")).hexdigest()
    CACHE_DIR.mkdir(parents=True, exist_ok=True)
    out = CACHE_DIR / (key + ".pdf")
    if out.exists() and out.stat().st_size > 0:
        return out
    tmp = CACHE_DIR / (key + ".part.pdf")
    if tmp.exists():
        tmp.unlink()
    cmd = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", str(CONVERT_PS1),
           "-Src", str(path), "-Dst", str(tmp)]
    kwargs = {}
    if os.name == "nt":
        kwargs["creationflags"] = getattr(subprocess, "CREATE_NO_WINDOW", 0)
    try:
        proc = subprocess.run(cmd, capture_output=True, timeout=180, **kwargs)
    except subprocess.TimeoutExpired:
        raise RuntimeError("Word 转换超时。请确认试卷没有弹出对话框，或把试卷另存为 PDF 后再打开。")
    if proc.returncode != 0 or not tmp.exists() or tmp.stat().st_size == 0:
        detail = ""
        for raw in (proc.stderr, proc.stdout):
            if raw:
                detail = raw.decode("mbcs", errors="replace").strip()
                if detail:
                    break
        if "Word.Application" in detail or "COM" in detail or "ProgID" in detail:
            raise RuntimeError("转换 .doc 需要本机安装 Microsoft Word。\n也可以先用 Word/WPS 把试卷另存为 PDF，再用本程序打开。")
        raise RuntimeError("Word 转换失败：\n%s" % (detail[:400] or "未知错误"))
    os.replace(tmp, out)
    return out


def load_state():
    try:
        return json.loads(STATE_FILE.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError):
        return {}


def save_state(state):
    try:
        STATE_DIR.mkdir(parents=True, exist_ok=True)
        STATE_FILE.write_text(json.dumps(state, ensure_ascii=False, indent=1), encoding="utf-8")
    except OSError:
        pass  # 记不住上次进度不影响答题


# --------------------------------------------------------------------------
# 界面
# --------------------------------------------------------------------------
class QuizApp:
    def __init__(self, root):
        self.root = root
        self.paper = None
        self.doc = None
        self.index = 0
        self.state = load_state()
        self._photo = None
        self._resize_job = None
        self._load_queue = queue.Queue()
        self._build_ui()
        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self.root.after(100, self._poll_load_queue)

        initial = sys.argv[1] if len(sys.argv) > 1 else self.state.get("last_paper")
        if initial and Path(initial).exists():
            self.root.after(120, lambda: self.open_paper(initial))

    # ---------- 界面搭建 ----------
    def _build_ui(self):
        r = self.root
        r.title("答题程序")
        sw, sh = r.winfo_screenwidth(), r.winfo_screenheight()
        w, h = min(1150, sw - 120), min(840, sh - 120)
        r.geometry("%dx%d+%d+%d" % (w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 2 - 20)))
        r.minsize(min(860, w), min(620, h))
        r.configure(bg="#eef1f5")

        style = ttk.Style(r)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TButton", font=FONT, padding=(12, 7))
        style.configure("Nav.TButton", font=FONT_BOLD, padding=(16, 9))
        style.configure("TCombobox", font=FONT)

        # 顶栏
        header = tk.Frame(r, bg="#ffffff")
        header.pack(fill="x")
        self.title_label = tk.Label(header, text="答题程序", font=FONT_TITLE, bg="#ffffff", fg="#1f2937", anchor="w")
        self.title_label.pack(side="left", padx=16, pady=10)
        self.open_btn = ttk.Button(header, text="打开试卷…", command=self.choose_file)
        self.open_btn.pack(side="right", padx=16, pady=8)

        info = tk.Frame(r, bg="#ffffff")
        info.pack(fill="x")
        self.section_label = tk.Label(info, text="", font=FONT_SECTION, bg="#ffffff", fg="#1d4ed8", anchor="w")
        self.section_label.pack(side="left", padx=16, pady=(0, 8))
        self.progress_label = tk.Label(info, text="", font=FONT_PROGRESS, bg="#ffffff", fg="#374151", anchor="e")
        self.progress_label.pack(side="right", padx=16, pady=(0, 8))
        tk.Frame(r, height=1, bg="#d1d5db").pack(fill="x")

        # 题目显示区
        body = tk.Frame(r, bg="#eef1f5")
        body.pack(fill="both", expand=True)
        self.stage = tk.Frame(body, bg="#ffffff", highlightbackground="#d1d5db", highlightthickness=1)
        self.stage.pack(fill="both", expand=True, padx=16, pady=(12, 8))
        self.image_label = tk.Label(self.stage, bg="#ffffff")
        self.image_label.pack(fill="both", expand=True)
        self.image_label.bind("<Configure>", self._on_stage_resize)

        # 欢迎页（还没打开试卷时显示）
        self.welcome = tk.Frame(self.stage, bg="#ffffff")
        self.welcome.place(relx=0.5, rely=0.5, anchor="center")
        tk.Label(self.welcome, text="还没有打开试卷", font=("Microsoft YaHei UI", 15, "bold"),
                 bg="#ffffff", fg="#374151").pack(pady=(0, 10))
        tk.Label(self.welcome, text="点击下面的按钮选择一份试卷（支持 .doc / .docx / .pdf）\n打开后一题一页显示，用按钮或方向键切换上下题",
                 font=FONT, bg="#ffffff", fg="#6b7280", justify="center").pack(pady=(0, 18))
        ttk.Button(self.welcome, text="打开试卷…", command=self.choose_file).pack()

        # 底部导航栏
        nav = tk.Frame(r, bg="#eef1f5")
        nav.pack(fill="x", padx=16, pady=(0, 6))
        self.prev_btn = ttk.Button(nav, text="◀ 上一题", style="Nav.TButton", command=self.prev_question, state="disabled")
        self.prev_btn.pack(side="left")
        self.next_btn = ttk.Button(nav, text="下一题 ▶", style="Nav.TButton", command=self.next_question, state="disabled")
        self.next_btn.pack(side="right")

        center = tk.Frame(nav, bg="#eef1f5")
        center.pack(side="top")
        tk.Label(center, text="第", font=FONT, bg="#eef1f5", fg="#374151").pack(side="left")
        self.qvar = tk.StringVar()
        self.qcombo = ttk.Combobox(center, textvariable=self.qvar, state="disabled", width=6, justify="center")
        self.qcombo.pack(side="left", padx=6)
        self.qcombo.bind("<<ComboboxSelected>>", self._on_jump)
        self.total_label = tk.Label(center, text="题", font=FONT, bg="#eef1f5", fg="#374151")
        self.total_label.pack(side="left")

        # 状态栏
        self.status_label = tk.Label(r, text="提示：← → 方向键也可以切换题目；点「打开试卷…」可以换一份试卷",
                                     font=FONT_SMALL, bg="#eef1f5", fg="#6b7280", anchor="w")
        self.status_label.pack(fill="x", padx=16, pady=(0, 8))

        r.bind("<Left>", lambda e: self.prev_question())
        r.bind("<Prior>", lambda e: self.prev_question())
        r.bind("<Right>", lambda e: self.next_question())
        r.bind("<Next>", lambda e: self.next_question())
        r.bind("<Home>", lambda e: self.show_question(0))
        r.bind("<End>", lambda e: self.show_question(len(self.paper.questions) - 1) if self.paper else None)

    # ---------- 打开试卷 ----------
    def choose_file(self):
        init = DEFAULT_DIR if DEFAULT_DIR.exists() else Path.home() / "Desktop"
        if self.paper:
            init = Path(self.paper.source_path).parent
        path = filedialog.askopenfilename(
            title="选择试卷",
            initialdir=str(init),
            filetypes=[("试卷文件", "*.doc *.docx *.pdf"), ("Word 文档", "*.doc *.docx"),
                       ("PDF 文件", "*.pdf"), ("所有文件", "*.*")])
        if path:
            self.open_paper(path)

    def open_paper(self, path):
        path = Path(path)
        if not path.exists():
            messagebox.showerror("打开失败", "找不到文件：\n%s" % path)
            return
        self.status_label.config(text="正在加载试卷：%s …" % path.name)
        self.open_btn.config(state="disabled")
        threading.Thread(target=self._load_worker, args=(path, self._load_queue), daemon=True).start()

    @staticmethod
    def _load_worker(path, result_queue):
        # 后台线程不直接碰界面，结果放进队列，由主线程轮询取出
        try:
            pdf_path = ensure_pdf(path)
            paper = parse_pdf(pdf_path, path)
            if not paper.questions:
                raise RuntimeError("没有在这份试卷里识别到题目（题号形如「1．」「2．」）。")
            result_queue.put((paper, None))
        except Exception as exc:
            result_queue.put((None, str(exc)))

    def _poll_load_queue(self):
        try:
            while True:
                paper, error = self._load_queue.get_nowait()
                self._load_done(paper, error)
        except queue.Empty:
            pass
        self.root.after(100, self._poll_load_queue)

    def _load_done(self, paper, error):
        self.open_btn.config(state="normal")
        if error:
            self.status_label.config(text="加载失败")
            messagebox.showerror("打开失败", error)
            return
        if self.doc is not None:
            try:
                self.doc.close()
            except Exception:
                pass
        self.doc = pymupdf.open(paper.pdf_path)
        self.paper = paper
        self.welcome.place_forget()
        self.title_label.config(text=paper.title)
        self.root.title("%s - 答题程序" % paper.title)

        n = len(paper.questions)
        self.qcombo.config(values=[str(i + 1) for i in range(n)], state="readonly")
        self.total_label.config(text="题 / 共 %d 题" % n)
        self.status_label.config(text="已加载：%s（共 %d 题）    提示：← → 方向键也可以切换题目" % (Path(paper.source_path).name, n))

        self.state["last_paper"] = paper.source_path
        positions = self.state.setdefault("positions", {})
        start = positions.get(paper.source_path, 0)
        try:
            start = int(start)
        except (TypeError, ValueError):
            start = 0
        self.show_question(start)

    # ---------- 题目切换与显示 ----------
    def prev_question(self):
        if self.paper and self.index > 0:
            self.show_question(self.index - 1)

    def next_question(self):
        if self.paper and self.index < len(self.paper.questions) - 1:
            self.show_question(self.index + 1)

    def _on_jump(self, _event=None):
        try:
            self.show_question(int(self.qvar.get()) - 1)
        except ValueError:
            pass

    def show_question(self, idx):
        if not self.paper or not self.paper.questions:
            return
        n = len(self.paper.questions)
        idx = max(0, min(n - 1, idx))
        self.index = idx
        q = self.paper.questions[idx]
        self.section_label.config(text=q.section or "")
        self.progress_label.config(text="第 %d / %d 题" % (idx + 1, n))
        self.qvar.set(str(idx + 1))
        self.prev_btn.config(state="normal" if idx > 0 else "disabled")
        self.next_btn.config(state="normal" if idx < n - 1 else "disabled")
        self._render_current()
        self.state.setdefault("positions", {})[self.paper.source_path] = idx
        save_state(self.state)

    def _render_current(self):
        if not self.paper or self.doc is None:
            return
        q = self.paper.questions[self.index]
        if q.image is None:
            q.image = render_question(self.doc, q)
        img = q.image
        aw = self.image_label.winfo_width() - 28
        ah = self.image_label.winfo_height() - 28
        if aw < 50 or ah < 50:
            aw = max(400, self.root.winfo_width() - 100)
            ah = max(300, self.root.winfo_height() - 230)
        scale = min(aw / img.width, ah / img.height, 1.0)
        if scale < 0.999:
            size = (max(1, int(img.width * scale)), max(1, int(img.height * scale)))
            shown = img.resize(size, Image.LANCZOS)
        else:
            shown = img
        self._photo = ImageTk.PhotoImage(shown)
        self.image_label.config(image=self._photo, text="")

    def _on_stage_resize(self, _event=None):
        if self._resize_job is not None:
            self.root.after_cancel(self._resize_job)
        self._resize_job = self.root.after(120, self._do_resize)

    def _do_resize(self):
        self._resize_job = None
        if self.paper:
            self._render_current()

    def _on_close(self):
        save_state(self.state)
        if self.doc is not None:
            try:
                self.doc.close()
            except Exception:
                pass
        self.root.destroy()


def main():
    root = tk.Tk()
    QuizApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
