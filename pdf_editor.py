"""
PDF 工具（仿 Acrobat）
功能：提取、合并、Word转PDF、MD转PDF、MD转Word、创建MD、OCR
支持：鼠标拖动排序、内置样式、批量转换、保留原名
依赖：pypdf, pymupdf, Pillow, pywin32, markdown, python-docx,
      python-pptx, openpyxl, xlrd, markdownify, rapidocr, onnxruntime
"""

import os
import sys
import platform
import subprocess
import tempfile
import re
import threading
import queue
import importlib.util
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from html.parser import HTMLParser


def _bootstrap_local_packages():
    """源码运行时，若依赖缺失则把项目内 venv_pack 的 site-packages 加入路径。

    这样直接用系统 Python 双击/运行 pdf_editor.py 也能用 markdown / rapidocr；
    打包后的 EXE（frozen）跳过此逻辑，依赖已在镜像内。
    """
    if getattr(sys, "frozen", False):
        return
    project_dir = os.path.dirname(os.path.abspath(__file__))
    site_pkgs = os.path.join(project_dir, "venv_pack", "Lib", "site-packages")
    if not os.path.isdir(site_pkgs):
        return
    # 检查关键可选依赖是否缺失，缺了才回退
    need = ("markdown", "rapidocr", "onnxruntime")
    if all(importlib.util.find_spec(m) for m in need):
        return
    if site_pkgs not in sys.path:
        sys.path.insert(0, site_pkgs)


_bootstrap_local_packages()

import pymupdf as fitz
from PIL import Image, ImageTk
from pypdf import PdfReader, PdfWriter


# ========== 合并模块：支持的图片格式 ==========
# 图片扩展名集合（小写，含点），供「添加文件」对话框与处理器共用。
MERGE_IMAGE_EXTS = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".gif", ".webp")

# 图片 → PDF 时页面尺寸：A4 纵向（单位 pt，1pt = 1/72 英寸）
MERGE_A4_W, MERGE_A4_H = 595.276, 841.890
MERGE_PAGE_MARGIN = 20  # 图片与页边留白（pt）


def _merge_is_image(path):
    """判断文件是否为合并模块支持的图片格式。"""
    return os.path.splitext(path)[1].lower() in MERGE_IMAGE_EXTS


def _merge_file_pages(path):
    """返回文件页数：PDF 读实际页数，图片固定算 1 页。失败返回 0。"""
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext == ".pdf":
            return len(PdfReader(path).pages)
        if _merge_is_image(path):
            return 1
    except Exception:
        return 0
    return 0


def _merge_thumb(path, max_px=160):
    """生成缩略图 PIL 对象（PDF 取第一页渲染，图片直接缩放），失败返回 None。"""
    try:
        if _merge_is_image(path):
            img = Image.open(path)
            img = img.convert("RGB")
        else:
            doc = fitz.open(path)
            if len(doc) == 0:
                doc.close()
                return None
            pix = doc[0].get_pixmap(matrix=fitz.Matrix(0.3, 0.3))
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            doc.close()
        img.thumbnail((max_px, max_px))
        return img
    except Exception:
        return None


# ========== 设计令牌（统一字号 / 配色 / 间距）==========
# 配色：深色质感专业风（方案 B）——深蓝灰底 + 柔和蓝主色
# 语义色在深色底上重新调校，保证对比度与可读性
COLOR_BG = "#1e2130"            # 主背景（深蓝灰）
COLOR_SURFACE = "#252939"       # 卡片 / 面板面
COLOR_TOOLBAR = "#1a1d2b"       # 工具栏（比主背景更深）
COLOR_PRIMARY = "#7aa2f7"       # 主色（柔和蓝）
COLOR_PRIMARY_HOVER = "#8fb2fa"
COLOR_SUCCESS = "#3fb950"       # 成功绿
COLOR_DANGER = "#e5534b"        # 危险红
COLOR_WARNING = "#d29922"       # 警告黄
COLOR_GRAY = "#6c7691"          # 次要按钮灰
COLOR_BORDER = "#3a4055"        # 边框 / 分隔线
COLOR_TEXT = "#e6e9f2"          # 正文（浅色字）
COLOR_TEXT_MUTED = "#9aa3b8"    # 次要字

# 深色主题专用扩展令牌
COLOR_INPUT_BG = "#1b1f2e"      # 输入框 / Text 背景
COLOR_ENTRY_BG = "#1b1f2e"      # Entry 背景
COLOR_HOVER_BG = "#2e3446"      # 通用 hover 底色
COLOR_SELECT_BG = "#2c3450"     # 选中态底色（深蓝）
COLOR_SELECT_BORDER = "#7aa2f7" # 选中态边框
COLOR_TEXT_HIGHLIGHT = "#f0a500"  # OCR 低置信度高亮前景

# 兼容旧代码里引用的名字
COLOR_PURPLE = "#bb9af7"
COLOR_PREVIEW_BG = "#171a26"    # 预览区（深于主背景）

# 字号层级：正文 10 / 小字 9 / 按钮 10 / 标题 12 / 徽标 11
FONT_FAMILY = "微软雅黑"
FONT_BODY = (FONT_FAMILY, 10)
FONT_SMALL = (FONT_FAMILY, 9)
FONT_BUTTON = (FONT_FAMILY, 10, "bold")
FONT_TITLE = (FONT_FAMILY, 12, "bold")
FONT_TAB = (FONT_FAMILY, 11)

# 间距节奏
PAD_XS, PAD_SM, PAD_MD, PAD_LG = 4, 8, 12, 16


class _HtmlToDocxParser(HTMLParser):
    """把 markdown 生成的 HTML 结构化地转成 Word。

    替代原先「逐行 startswith」的脆弱解析：支持多行段落、任意层级内联样式、
    有序/无序列表、引用、代码块、表格，且不会吞掉后续内容。
    """

    def __init__(self, doc):
        super().__init__(convert_charrefs=True)
        self.doc = doc
        self.styles = []          # 内联样式栈：'b' / 'i' / 'code'
        self.runs = []            # 当前块 [(text, frozenset(styles))]
        self.block = None         # 'para'/'heading'/'li'/'code'/'quote'
        self.heading_level = 1
        self.list_stack = []      # 'ul' / 'ol'
        self.quote_depth = 0
        self.code_buf = []
        self.table_rows = []
        self.row = None
        self.cell_buf = None
        self.in_table = False
        self.in_thead = False

    # ---------- 工具 ----------
    def _cur_style(self):
        return frozenset(self.styles)

    def _append(self, text):
        if text:
            self.runs.append((text, self._cur_style()))

    def _has_content(self):
        return any(t.strip() for t, _ in self.runs)

    def _write_runs(self, paragraph):
        from docx.shared import Pt as _Pt, RGBColor as _RGB
        for text, st in self.runs:
            if not text:
                continue
            run = paragraph.add_run(text)
            if "b" in st:
                run.bold = True
            if "i" in st:
                run.italic = True
            if "code" in st:
                run.font.name = "Consolas"
                run.font.size = _Pt(9)
                run.font.color.rgb = _RGB(0xc0, 0x39, 0x2b)
        self.runs = []

    def _flush_block(self):
        from docx.shared import Pt as _Pt
        if self.block == "heading":
            if self._has_content():
                p = self.doc.add_heading(level=self.heading_level)
                self._write_runs(p)
        elif self.block == "li":
            if self._has_content():
                style = "List Number" if (self.list_stack and
                                          self.list_stack[-1] == "ol") else "List Bullet"
                p = self.doc.add_paragraph(style=style)
                if self.quote_depth:
                    p.paragraph_format.left_indent = _Pt(20 * self.quote_depth)
                self._write_runs(p)
        elif self.block in ("quote", "para"):
            if self._has_content():
                p = self.doc.add_paragraph()
                if self.quote_depth:
                    p.paragraph_format.left_indent = _Pt(20 * max(1, self.quote_depth))
                self._write_runs(p)
                if self.quote_depth:
                    for run in p.runs:
                        run.font.italic = True
        self.block = None

    # ---------- HTMLParser 回调 ----------
    def handle_starttag(self, tag, attrs):
        attrs = dict(attrs)
        if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._flush_block()
            self.block = "heading"
            self.heading_level = int(tag[1])
        elif tag == "p":
            # <li><p>..</p></li>：复用 li 块，不新开段落
            if self.block != "li":
                self._flush_block()
                self.block = "para"
        elif tag in ("strong", "b"):
            self.styles.append("b")
        elif tag in ("em", "i"):
            self.styles.append("i")
        elif tag == "code":
            if self.block == "code":
                pass
            else:
                self.styles.append("code")
        elif tag == "br":
            self._append("\n")
        elif tag in ("ul", "ol"):
            self._flush_block()
            self.list_stack.append(tag)
        elif tag == "li":
            self._flush_block()
            self.block = "li"
        elif tag == "blockquote":
            self.quote_depth += 1
        elif tag == "pre":
            self._flush_block()
            self.block = "code"
            self.code_buf = []
        elif tag == "hr":
            self._flush_block()
            self.doc.add_paragraph("─" * 40)
        elif tag == "table":
            self.in_table = True
            self.table_rows = []
        elif tag == "thead":
            self.in_thead = True
        elif tag == "tr":
            self.row = []
        elif tag in ("th", "td"):
            self.cell_buf = []

    def handle_endtag(self, tag):
        if tag in ("h1", "h2", "h3", "h4", "h5", "h6"):
            self._flush_block()
        elif tag == "p":
            if self.block in ("para", "quote"):
                self._flush_block()
        elif tag in ("strong", "b"):
            if "b" in self.styles:
                self.styles.remove("b")
        elif tag in ("em", "i"):
            if "i" in self.styles:
                self.styles.remove("i")
        elif tag == "code":
            if "code" in self.styles:
                self.styles.remove("code")
        elif tag in ("ul", "ol"):
            self._flush_block()
            if self.list_stack:
                self.list_stack.pop()
        elif tag == "li":
            self._flush_block()
        elif tag == "blockquote":
            self._flush_block()
            self.quote_depth = max(0, self.quote_depth - 1)
        elif tag == "pre":
            from docx.shared import Pt as _Pt, RGBColor as _RGB
            code = "".join(self.code_buf).strip("\n")
            self.code_buf = []
            self.block = None
            if code.strip():
                p = self.doc.add_paragraph()
                p.paragraph_format.left_indent = _Pt(15)
                run = p.add_run(code)
                run.font.name = "Consolas"
                run.font.size = _Pt(9)
                run.font.color.rgb = _RGB(0xc0, 0x39, 0x2b)
        elif tag in ("th", "td"):
            if self.cell_buf is not None and self.row is not None:
                self.row.append("".join(self.cell_buf).strip())
            self.cell_buf = None
        elif tag == "tr":
            if self.row is not None:
                self.table_rows.append((self.row, self.in_thead))
            self.row = None
        elif tag == "thead":
            self.in_thead = False
        elif tag == "table":
            self._write_table()
            self.in_table = False

    def handle_data(self, data):
        if self.block == "code":
            self.code_buf.append(data)
            return
        if self.cell_buf is not None:
            self.cell_buf.append(data)
            return
        if self.block and data:
            self._append(data)

    def _write_table(self):
        from docx.shared import Pt as _Pt
        if not self.table_rows:
            return
        cols = max(len(row) for row, _ in self.table_rows)
        if cols == 0:
            return
        table = self.doc.add_table(rows=len(self.table_rows), cols=cols)
        table.style = "Table Grid"
        for r_idx, (row, is_head) in enumerate(self.table_rows):
            for c_idx in range(cols):
                cell = table.cell(r_idx, c_idx)
                text = row[c_idx] if c_idx < len(row) else ""
                cell.text = text
                for p in cell.paragraphs:
                    for run in p.runs:
                        run.font.name = "微软雅黑"
                        run.font.size = _Pt(10)
                        if is_head:
                            run.bold = True


class _OCRBackend:
    """OCR 引擎抽象层：当前用 RapidOCR，将来可替换为其他引擎。"""
    name = "RapidOCR"

    def __init__(self):
        self._engine = None

    def _ensure(self):
        if self._engine is None:
            from rapidocr import RapidOCR
            self._engine = RapidOCR()
        return self._engine

    def recognize(self, image):
        """image: PIL.Image 或 numpy 数组。返回 (texts, scores, boxes)。"""
        engine = self._ensure()
        result = engine(image)
        texts = list(result.txts or [])
        scores = [float(s) for s in (result.scores or [])]
        boxes = result.boxes
        return texts, scores, boxes


class _OCRLayout:
    """根据 OCR 文本框坐标还原版面：行、段落、对齐、缩进、标题层级。

    这是「输出排版与原文件一致」的核心：把离散的文字框重建成有结构的段落。
    """

    def __init__(self, page):
        self.texts = list(page.get("texts") or [])
        self.scores = list(page.get("scores") or [])
        self.boxes = page.get("boxes")
        self.width = page.get("width", 1000)
        self.height = page.get("height", 1000)
        self.items = self._make_items()
        self.blocks = self._analyze()
        # 兼容：paragraphs 只含段落块；tables 只含表格块
        self.paragraphs = [b for b in self.blocks if b["type"] == "paragraph"]
        self.tables = [b for b in self.blocks if b["type"] == "table"]

    def _make_items(self):
        items = []
        boxes = self.boxes
        n = min(len(self.texts), len(self.scores),
                len(boxes) if boxes is not None else 0)
        for i in range(n):
            box = boxes[i]
            xs = [float(p[0]) for p in box]
            ys = [float(p[1]) for p in box]
            items.append({
                "text": self.texts[i],
                "score": self.scores[i],
                "x0": min(xs), "x1": max(xs),
                "y0": min(ys), "y1": max(ys),
                "cy": (min(ys) + max(ys)) / 2.0,
                "h": max(ys) - min(ys),
            })
        return items

    @staticmethod
    def _median(values):
        vals = sorted(v for v in values if v > 0)
        return vals[len(vals) // 2] if vals else 12.0

    def _group_lines(self):
        """按垂直中心聚类成行。"""
        if not self.items:
            return []
        ordered = sorted(self.items, key=lambda it: it["cy"])
        median_h = self._median([it["h"] for it in self.items])
        tol = max(4.0, median_h * 0.55)
        lines = []
        current = []
        current_cy = None
        for it in ordered:
            if current and current_cy is not None and abs(it["cy"] - current_cy) > tol:
                lines.append(self._make_line(current, median_h))
                current = []
                current_cy = None
            current.append(it)
            if current_cy is None:
                current_cy = it["cy"]
            else:
                current_cy = (current_cy * (len(current) - 1) + it["cy"]) / len(current)
        if current:
            lines.append(self._make_line(current, median_h))
        return lines

    @staticmethod
    def _make_line(items, median_h):
        items = sorted(items, key=lambda it: it["x0"])
        # 框之间水平间距大于半个字高时补空格，避免英文/数字粘连
        parts = []
        prev_x1 = None
        for it in items:
            if prev_x1 is not None and (it["x0"] - prev_x1) > median_h * 0.45:
                parts.append(" ")
            parts.append(it["text"])
            prev_x1 = it["x1"]
        return {
            "text": "".join(parts),
            "items": items,
            "x0": min(it["x0"] for it in items),
            "x1": max(it["x1"] for it in items),
            "y0": min(it["y0"] for it in items),
            "y1": max(it["y1"] for it in items),
            "h": max(it["h"] for it in items),
            "scores": [it["score"] for it in items],
        }

    def _group_paragraphs(self, lines):
        """按行间垂直间距切分段落。

        以相邻两行自身字高的较小值为尺度，避免大标题拉高阈值导致段落合并。
        行间距超过约 0.8 倍字高即视为段间空行。
        """
        if not lines:
            return []
        paragraphs = []
        current = [lines[0]]
        for prev, line in zip(lines, lines[1:]):
            gap = line["y0"] - prev["y1"]
            scale = min(prev["h"], line["h"])
            threshold = max(6.0, scale * 0.8)
            if gap > threshold:
                paragraphs.append(current)
                current = []
            current.append(line)
        paragraphs.append(current)
        return [self._make_paragraph(p) for p in paragraphs]

    def _make_paragraph(self, lines):
        """推断段落的对齐方式、缩进、字号、是否标题。"""
        median_h = self._median([ln["h"] for ln in lines])
        all_items = [it for ln in lines for it in ln["items"]]
        font_h = self._median([it["h"] for it in all_items])

        # 对齐：比较各行左右边界的离散程度
        lefts = [ln["x0"] for ln in lines]
        rights = [ln["x1"] for ln in lines]
        spread_l = max(lefts) - min(lefts)
        spread_r = max(rights) - min(rights)
        page_w = self.width or 1000
        if len(lines) == 1:
            ln = lines[0]
            left_margin = ln["x0"]
            right_margin = page_w - ln["x1"]
            if abs(left_margin - right_margin) < page_w * 0.06 and left_margin > page_w * 0.08:
                align = "center"
            elif right_margin < page_w * 0.08 and left_margin > page_w * 0.15:
                align = "right"
            else:
                align = "left"
        else:
            if spread_l < page_w * 0.03 and spread_r > spread_l * 2:
                align = "left"
            elif spread_r < page_w * 0.03 and spread_l > spread_r * 2:
                align = "right"
            elif spread_l < page_w * 0.05 and spread_r < page_w * 0.05:
                align = "center"
            else:
                align = "left"

        # 首行缩进：第一行比后续行明显靠右
        indent = 0.0
        if len(lines) >= 2:
            rest_left = self._median([ln["x0"] for ln in lines[1:]])
            if lines[0]["x0"] - rest_left > median_h * 0.6:
                indent = lines[0]["x0"] - rest_left

        # 标题判定：字号显著大于正文中位数（用全页中位高度比较）
        page_font_h = self._median([it["h"] for it in self.items])
        heading = 0
        if page_font_h and font_h > page_font_h * 1.25:
            heading = 1 if font_h > page_font_h * 1.5 else 2

        text = "\n".join(ln["text"] for ln in lines)
        avg_score = (sum(it["score"] for it in all_items) / len(all_items)) if all_items else 1.0
        return {
            "text": text,
            "lines": lines,
            "align": align,
            "indent_px": indent,
            "font_h": font_h,
            "heading": heading,
            "score": avg_score,
            "y0": lines[0]["y0"],
        }

    # ---------- 表格检测 ----------
    def _detect_tables(self):
        """识别表格：把文本框按 x 聚类成列、按 y 聚类成行，
        找出连续多行、每行含多个对齐列的区域。

        返回 (tables, table_item_ids)：
          tables: 表格块列表（按位置排序）
          table_item_ids: 属于表格的 item id 集合（避免再进段落）
        """
        if len(self.items) < 4:
            return [], set()

        median_h = self._median([it["h"] for it in self.items])
        col_tol = max(6.0, median_h * 0.9)

        # 1) 按 x0 聚类出列边界
        xs = sorted(it["x0"] for it in self.items)
        col_x = []
        for x in xs:
            if not col_x or x - col_x[-1] > col_tol:
                col_x.append(x)
        if len(col_x) < 2:
            return [], set()
        # 合并相近列中心（取平均）
        merged = []
        for x in col_x:
            if merged and x - merged[-1] <= col_tol:
                merged[-1] = (merged[-1] + x) / 2
            else:
                merged.append(x)
        col_x = merged

        # 2) 每个 item 分配到最近的列
        for it in self.items:
            it["col"] = min(range(len(col_x)),
                            key=lambda c: abs(it["x0"] - col_x[c]))

        # 3) 按 y 聚类成行（保留 item 级信息）
        ordered = sorted(self.items, key=lambda it: it["cy"])
        row_tol = max(4.0, median_h * 0.6)
        raw_rows = []
        cur = []
        cur_cy = None
        for it in ordered:
            if cur and cur_cy is not None and abs(it["cy"] - cur_cy) > row_tol:
                raw_rows.append(cur)
                cur = []
                cur_cy = None
            cur.append(it)
            cur_cy = it["cy"] if cur_cy is None else \
                (cur_cy * (len(cur) - 1) + it["cy"]) / len(cur)
        if cur:
            raw_rows.append(cur)

        # 4) 判定"表格行"：行内至少 2 个不同列
        def is_table_row(row):
            return len(set(it["col"] for it in row)) >= 2

        # 5) 找连续的表格行段（允许 1 行普通行作为间隔）
        table_segments = []
        seg = []
        gap_count = 0
        for row in raw_rows:
            if is_table_row(row):
                seg.append(row)
                gap_count = 0
            else:
                if seg:
                    gap_count += 1
                    if gap_count > 1:
                        if len(seg) >= 2:
                            table_segments.append(seg)
                        seg = []
                        gap_count = 0
        if seg and len(seg) >= 2:
            table_segments.append(seg)

        tables = []
        used_ids = set()
        for rows in table_segments:
            cols = sorted(set(it["col"] for row in rows for it in row))
            col_index = {c: i for i, c in enumerate(cols)}
            grid_rows = []
            scores = []
            for row in rows:
                cells = {}
                for it in row:
                    ci = col_index[it["col"]]
                    cells[ci] = cells.get(ci, "") + it["text"]
                    scores.append(it["score"])
                    used_ids.add(id(it))
                line = [cells.get(i, "") for i in range(len(cols))]
                grid_rows.append(line)

            # 填充率校验：非空单元格 / 总格子数，过低则不是表格
            filled = sum(1 for r in grid_rows for c in r if c.strip())
            if len(cols) < 2 or len(grid_rows) < 2 or \
                    filled / (len(cols) * len(grid_rows)) < 0.35:
                for row in rows:
                    for it in row:
                        used_ids.discard(id(it))
                continue

            flat = [it for row in rows for it in row]
            tables.append({
                "type": "table",
                "rows": grid_rows,
                "cols": len(cols),
                "y0": min(it["y0"] for it in flat),
                "y1": max(it["y1"] for it in flat),
                "x0": min(it["x0"] for it in flat),
                "x1": max(it["x1"] for it in flat),
                "col_x": [col_x[c] for c in cols],
                "score": (sum(scores) / len(scores)) if scores else 1.0,
            })
        tables.sort(key=lambda t: t["y0"])
        return tables, used_ids

    def _analyze(self):
        tables, used_ids = self._detect_tables()
        # 普通行：排除属于表格的 item
        saved_items = self.items
        self.items = [it for it in self.items if id(it) not in used_ids]
        lines = self._group_lines()
        paragraphs = self._group_paragraphs(lines)
        self.items = saved_items

        blocks = []
        for p in paragraphs:
            b = dict(p)
            b["type"] = "paragraph"
            blocks.append(b)
        blocks.extend(tables)
        blocks.sort(key=lambda b: b["y0"])
        return blocks


class _ToMarkdownConverter:
    """把多种常见文档格式统一转换为 Markdown。

    支持：md / txt / html / csv / docx / doc / xlsx / xls / pptx / ppt / pdf
    表格统一转成 Markdown 表格；PPT 按页提取标题与正文。
    """

    SUPPORTED = {".md", ".markdown", ".txt", ".html", ".htm", ".csv",
                 ".docx", ".doc", ".xlsx", ".xlsm", ".xls", ".pptx",
                 ".ppt", ".pdf"}

    @classmethod
    def convert(cls, path, ocr_page_func=None):
        """ocr_page_func: 可选回调，接收 fitz.Page，返回该页 OCR 后的 Markdown。

        PDF 中无文字层的扫描页会自动调用它（由创建MD模块传入 OCR 引擎）。
        """
        ext = os.path.splitext(path)[1].lower()
        handlers = {
            ".md": cls._from_markdown, ".markdown": cls._from_markdown,
            ".txt": cls._from_text,
            ".html": cls._from_html, ".htm": cls._from_html,
            ".csv": cls._from_csv,
            ".docx": cls._from_docx, ".doc": cls._from_doc,
            ".xlsx": cls._from_xlsx, ".xlsm": cls._from_xlsx,
            ".xls": cls._from_xls,
            ".pptx": cls._from_pptx, ".ppt": cls._from_ppt,
        }
        if ext == ".pdf":
            return cls._from_pdf(path, ocr_page_func)
        handler = handlers.get(ext)
        if handler is None:
            raise ValueError(f"不支持的格式：{ext or '(无扩展名)'}")
        return handler(path)

    # ---------- 纯文本类 ----------
    @staticmethod
    def _from_markdown(path):
        with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
            return f.read()

    @staticmethod
    def _from_text(path):
        raw = open(path, "rb").read()
        text = None
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = raw.decode("utf-8", errors="replace")
        # 文本按空行分段，段落内换行合并为空格
        paragraphs = re.split(r"\n\s*\n", text.strip())
        return "\n\n".join(" ".join(p.splitlines()).strip() for p in paragraphs if p.strip())

    @staticmethod
    def _from_html(path):
        from markdownify import markdownify
        raw = open(path, "rb").read()
        for enc in ("utf-8-sig", "gb18030"):
            try:
                html = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        else:
            html = raw.decode("utf-8", errors="replace")
        return markdownify(html, heading_style="ATX").strip()

    # ---------- 表格 ----------
    @staticmethod
    def _rows_to_md(rows):
        rows = [[("" if c is None else str(c).replace("|", "\\|").replace("\n", " ")
                  ).strip() for c in row] for row in rows]
        rows = [r for r in rows if any(c for c in r)]
        if not rows:
            return ""
        cols = max(len(r) for r in rows)
        rows = [r + [""] * (cols - len(r)) for r in rows]
        out = ["| " + " | ".join(rows[0]) + " |",
               "| " + " | ".join("---" for _ in range(cols)) + " |"]
        for r in rows[1:]:
            out.append("| " + " | ".join(r) + " |")
        return "\n".join(out)

    @staticmethod
    def _from_csv(path):
        import csv
        raw = open(path, "rb").read()
        text = None
        for enc in ("utf-8-sig", "gb18030"):
            try:
                text = raw.decode(enc)
                break
            except UnicodeDecodeError:
                continue
        if text is None:
            text = raw.decode("utf-8", errors="replace")
        rows = list(csv.reader(text.splitlines()))
        return _ToMarkdownConverter._rows_to_md(rows)

    @staticmethod
    def _from_xlsx(path):
        from openpyxl import load_workbook
        wb = load_workbook(path, data_only=True, read_only=True)
        parts = []
        for ws in wb.worksheets:
            rows = [list(r) for r in ws.iter_rows(values_only=True)]
            md = _ToMarkdownConverter._rows_to_md(rows)
            if md:
                parts.append(f"## {ws.title}\n\n{md}")
        wb.close()
        return "\n\n".join(parts)

    @staticmethod
    def _from_xls(path):
        import xlrd
        book = xlrd.open_workbook(path)
        parts = []
        for sheet in book.sheets():
            rows = [sheet.row_values(r) for r in range(sheet.nrows)]
            md = _ToMarkdownConverter._rows_to_md(rows)
            if md:
                parts.append(f"## {sheet.name}\n\n{md}")
        return "\n\n".join(parts)

    # ---------- Word ----------
    @staticmethod
    def _from_docx(path):
        from docx import Document
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        doc = Document(path)
        parts = []
        body = doc.element.body
        for child in body.iterchildren():
            if child.tag.endswith("}p"):
                para = Paragraph(child, doc)
                text = para.text.strip()
                if not text:
                    continue
                style = (para.style.name or "").lower()
                m = re.match(r"heading\s*(\d)", style)
                if m:
                    level = min(6, max(1, int(m.group(1))))
                    parts.append("#" * level + " " + text)
                elif "title" in style:
                    parts.append("# " + text)
                else:
                    parts.append(text)
            elif child.tag.endswith("}tbl"):
                table = Table(child, doc)
                rows = [[c.text for c in row.cells] for row in table.rows]
                md = _ToMarkdownConverter._rows_to_md(rows)
                if md:
                    parts.append(md)
        return "\n\n".join(parts)

    @staticmethod
    def _from_doc(path, word_app=None):
        """老版 .doc：先借 Word/WPS COM 转 docx，再走 docx 解析。"""
        import win32com.client
        app = None
        for progid in ("Word.Application", "Kwps.Application"):
            try:
                app = win32com.client.DispatchEx(progid)
                break
            except Exception:
                continue
        if app is None:
            raise RuntimeError("转换 .doc 需要安装 Microsoft Word 或 WPS")
        tmp = tempfile.mkdtemp(prefix="doc2md_")
        try:
            app.Visible = False
            try:
                app.DisplayAlerts = 0
            except Exception:
                pass
            out = os.path.join(tmp, "converted.docx")
            d = app.Documents.Open(os.path.abspath(path))
            d.SaveAs(os.path.abspath(out), FileFormat=16)  # wdFormatDocumentDefault
            d.Close()
            return _ToMarkdownConverter._from_docx(out)
        finally:
            try:
                app.Quit()
            except Exception:
                pass
            try:
                for f in os.listdir(tmp):
                    os.remove(os.path.join(tmp, f))
                os.rmdir(tmp)
            except Exception:
                pass

    # ---------- PPT ----------
    @staticmethod
    def _from_pptx(path):
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE_TYPE
        prs = Presentation(path)
        parts = []
        for idx, slide in enumerate(prs.slides, 1):
            slide_parts = []
            for shape in slide.shapes:
                # 表格
                if getattr(shape, "has_table", False):
                    rows = [[cell.text for cell in row.cells]
                            for row in shape.table.rows]
                    md = _ToMarkdownConverter._rows_to_md(rows)
                    if md:
                        slide_parts.append(md)
                    continue
                # 文本
                if shape.has_text_frame:
                    text = shape.text_frame.text.strip()
                    if not text:
                        continue
                    is_title = False
                    try:
                        is_title = shape == slide.shapes.title
                    except Exception:
                        pass
                    if is_title:
                        slide_parts.append("## " + text.replace("\n", " "))
                    else:
                        slide_parts.append("\n".join(
                            "- " + line.strip() for line in text.splitlines()
                            if line.strip()))
                # 图片：以相对路径引用（图片文件由调用方按需导出）
            if slide.has_notes_slide:
                notes = slide.notes_slide.notes_text_frame.text.strip()
                if notes:
                    slide_parts.append("> 备注：" + notes.replace("\n", " "))
            if slide_parts:
                parts.append(f"<!-- 第 {idx} 页 -->\n\n" + "\n\n".join(slide_parts))
        return "\n\n".join(parts)

    @staticmethod
    def _from_ppt(path):
        """老版 .ppt：借 Office/WPS COM 转 pptx。"""
        import win32com.client
        app = None
        for progid in ("PowerPoint.Application", "Kwpp.Application"):
            try:
                app = win32com.client.DispatchEx(progid)
                break
            except Exception:
                continue
        if app is None:
            raise RuntimeError("转换 .ppt 需要安装 Microsoft PowerPoint 或 WPS")
        tmp = tempfile.mkdtemp(prefix="ppt2md_")
        try:
            out = os.path.join(tmp, "converted.pptx")
            pres = app.Presentations.Open(os.path.abspath(path), WithWindow=False)
            pres.SaveAs(os.path.abspath(out), FileFormat=24)  # ppSaveAsOpenXMLPresentation
            pres.Close()
            return _ToMarkdownConverter._from_pptx(out)
        finally:
            try:
                app.Quit()
            except Exception:
                pass
            try:
                for f in os.listdir(tmp):
                    os.remove(os.path.join(tmp, f))
                os.rmdir(tmp)
            except Exception:
                pass

    # ---------- PDF ----------
    @staticmethod
    def _from_pdf(path, ocr_page_func=None):
        import pymupdf as _fitz
        doc = _fitz.open(path)
        parts = []
        ocr_used = 0
        try:
            for i, page in enumerate(doc, 1):
                text = page.get_text("text").strip()
                if text:
                    parts.append(f"<!-- 第 {i} 页 -->\n\n{text}")
                    continue
                # 无文字层：扫描页。若提供了 OCR 回调则自动识别
                if ocr_page_func is not None:
                    try:
                        md = ocr_page_func(page)
                        if md and md.strip():
                            parts.append(
                                f"<!-- 第 {i} 页（扫描件，已自动 OCR）-->\n\n{md.strip()}")
                            ocr_used += 1
                        else:
                            parts.append(
                                f"<!-- 第 {i} 页：OCR 未识别到文字 -->")
                    except Exception as e:
                        parts.append(
                            f"<!-- 第 {i} 页：OCR 失败（{e}），请到 OCR 模块手动处理 -->")
                else:
                    parts.append(
                        f"<!-- 第 {i} 页：无可提取文字（扫描件，勾选「自动 OCR」可识别） -->")
        finally:
            doc.close()
        if ocr_used:
            parts.insert(0, f"> 说明：本文档有 {ocr_used} 页为扫描件，已自动通过 OCR 识别。\n")
        return "\n\n".join(parts)


class PDFEditor:
    def __init__(self, root):
        self.root = root
        self.root.title("PDF 工具")
        self.root.geometry("1400x900")
        self.root.configure(bg=COLOR_BG)

        self.setup_style()

        # 工作区
        self.pdf_path = None
        self.src_doc = None
        self.workspace = []
        self.current_index = 0
        self.zoom = 1.0
        self.selected = set()
        self.last_clicked = None
        self.page_cells = []
        self.thumb_photos = []
        self.current_photo = None
        self.current_pix_size = (0, 0)

        self.left_panel_width = 220

        # 合并页
        self.merge_files = []
        self.merge_output_dir = ""
        self.merge_view_mode = "list"
        self.merge_thumb_photos = []

        # Word转PDF
        self.word_files = []
        self.word_output_dir = ""
        self.word_merge_var = tk.BooleanVar(value=True)

        # MD转PDF
        self.md_files = []
        self.md_output_dir = ""
        self.md_merge_var = tk.BooleanVar(value=True)

        # MD转Word
        self.mdw_files = []
        self.mdw_output_dir = ""

        # 创建MD
        self.cmd_files = []            # [path, status]
        self.cmd_output_dir = ""
        self.cmd_merge_var = tk.BooleanVar(value=False)
        self.cmd_auto_ocr_var = tk.BooleanVar(value=True)   # 扫描件自动 OCR

        # 拖动状态
        self.merge_drag_item = None
        self.word_drag_item = None
        self.md_drag_item = None
        self.mdw_drag_item = None

        # OCR
        self.ocr_files = []            # [path, status, result]
        self.ocr_backend = None
        self.ocr_queue = queue.Queue()
        self.ocr_running = False
        self.ocr_import_error = None

        self._resize_job = None

        self.build_ui()

    def setup_style(self):
        style = ttk.Style()
        style.theme_use("clam")

        # ---- Treeview：深色表格 ----
        style.configure("Treeview",
                        font=FONT_BODY, rowheight=30,
                        background=COLOR_SURFACE, fieldbackground=COLOR_SURFACE,
                        foreground=COLOR_TEXT, bordercolor=COLOR_BORDER)
        style.configure("Treeview.Heading",
                        font=FONT_BUTTON, background=COLOR_TOOLBAR,
                        foreground=COLOR_TEXT, relief="flat")
        style.map("Treeview",
                  background=[("selected", COLOR_SELECT_BG)],
                  foreground=[("selected", COLOR_PRIMARY)])
        style.map("Treeview.Heading",
                  background=[("active", COLOR_HOVER_BG)])

        # ---- Combobox：深色下拉框 ----
        style.configure("TCombobox",
                        font=FONT_BODY, background=COLOR_SURFACE,
                        fieldbackground=COLOR_INPUT_BG, foreground=COLOR_TEXT,
                        arrowcolor=COLOR_TEXT, bordercolor=COLOR_BORDER,
                        selectbackground=COLOR_SELECT_BG,
                        selectforeground=COLOR_TEXT)
        style.map("TCombobox",
                  fieldbackground=[("readonly", COLOR_INPUT_BG)],
                  foreground=[("readonly", COLOR_TEXT)])

        # ---- Scrollbar：深色滚动条 ----
        style.configure("TScrollbar",
                        background=COLOR_GRAY, troughcolor=COLOR_BG,
                        bordercolor=COLOR_BG, arrowcolor=COLOR_TEXT)
        style.map("TScrollbar", background=[("active", COLOR_PRIMARY)])

        # ---- Progressbar ----
        style.configure("Horizontal.TProgressbar",
                        troughcolor=COLOR_BG,
                        background=COLOR_SUCCESS,
                        bordercolor=COLOR_BG, thickness=8)

    def make_button(self, parent, text, command, color=None, *,
                    filled=True, font=None, width=None, padx=12, pady=6):
        """统一按钮：扁平、带 hover 反馈、统一字号与间距。"""
        color = color or COLOR_PRIMARY
        normal_bg = color if filled else COLOR_SURFACE
        # 实心按钮：深色语义色上用浅色字；非实心：直接用主题文字色
        normal_fg = "#ffffff" if filled else COLOR_TEXT
        hover_bg = COLOR_PRIMARY_HOVER if filled and color == COLOR_PRIMARY else color
        if not filled:
            hover_bg = COLOR_HOVER_BG

        btn = tk.Button(
            parent, text=text, command=command,
            font=font or FONT_BUTTON, bg=normal_bg, fg=normal_fg,
            relief="flat", cursor="hand2", bd=0,
            width=width, padx=padx, pady=pady,
            highlightthickness=1, highlightbackground=color if not filled else normal_bg,
            activebackground=hover_bg, activeforeground=normal_fg)
        btn.bind("<Enter>", lambda e: btn.config(bg=hover_bg))
        btn.bind("<Leave>", lambda e: btn.config(bg=normal_bg))
        return btn

    # ============================================================
    #                        主 UI
    # ============================================================
    def build_ui(self):
        # 顶部品牌栏
        header = tk.Frame(self.root, bg=COLOR_SURFACE, height=48)
        header.pack(fill="x")
        header.pack_propagate(False)
        tk.Label(header, text="PDF 工具箱", font=FONT_TITLE,
                 bg=COLOR_SURFACE, fg=COLOR_TEXT).pack(side="left", padx=PAD_LG)
        tk.Label(header, text="提取 · 合并 · 转换 · 创建MD · OCR", font=FONT_SMALL,
                 bg=COLOR_SURFACE, fg=COLOR_TEXT_MUTED).pack(side="left")

        # 标签栏：等宽等字号，选中靠下划线指示（不再跳字号导致抖动）
        tab_bar = tk.Frame(self.root, bg=COLOR_SURFACE)
        tab_bar.pack(fill="x", padx=PAD_MD, pady=(PAD_SM, 0))

        tabs = [
            ("extract", "提  取", "tab_btn_extract"),
            ("merge", "合  并", "tab_btn_merge"),
            ("word", "Word转PDF", "tab_btn_word"),
            ("md", "MD转PDF", "tab_btn_md"),
            ("mdw", "MD转Word", "tab_btn_mdw"),
            ("ocr", "OCR 识别", "tab_btn_ocr"),
            ("cmd", "创建MD", "tab_btn_cmd"),
        ]
        self.tab_buttons = {}
        self.tab_indicators = {}
        for key, label, attr in tabs:
            wrap = tk.Frame(tab_bar, bg=COLOR_SURFACE)
            wrap.pack(side="left", padx=(0, PAD_XS))
            btn = tk.Button(
                wrap, text=label, command=lambda k=key: self.switch_tab(k),
                font=FONT_TAB, bg=COLOR_SURFACE, fg=COLOR_TEXT_MUTED,
                relief="flat", cursor="hand2", bd=0, padx=16, pady=10,
                activebackground=COLOR_HOVER_BG, activeforeground=COLOR_TEXT)
            btn.pack()
            indicator = tk.Frame(wrap, bg=COLOR_SURFACE, height=3)
            indicator.pack(fill="x")
            self.tab_buttons[key] = btn
            self.tab_indicators[key] = indicator
            setattr(self, attr, btn)

        self.content_frame = tk.Frame(self.root, bg=COLOR_BG)
        self.content_frame.pack(fill="both", expand=True, padx=PAD_MD, pady=PAD_SM)

        self.tab_extract = tk.Frame(self.content_frame, bg=COLOR_BG)
        self.tab_merge = tk.Frame(self.content_frame, bg=COLOR_BG)
        self.tab_word = tk.Frame(self.content_frame, bg=COLOR_BG)
        self.tab_md = tk.Frame(self.content_frame, bg=COLOR_BG)
        self.tab_mdw = tk.Frame(self.content_frame, bg=COLOR_BG)
        self.tab_ocr = tk.Frame(self.content_frame, bg=COLOR_BG)
        self.tab_cmd = tk.Frame(self.content_frame, bg=COLOR_BG)

        self.build_extract_tab()
        self.build_merge_tab()
        self.build_word_tab()
        self.build_md_tab()
        self.build_mdw_tab()
        self.build_ocr_tab()
        self.build_cmd_tab()

        self.status = tk.Label(self.root, text="就绪",
                               anchor="w", font=FONT_SMALL,
                               bg=COLOR_SURFACE, fg=COLOR_TEXT_MUTED,
                               padx=PAD_MD, pady=6)
        self.status.pack(fill="x", side="bottom")

        self.switch_tab("extract")

    def switch_tab(self, tab):
        pages = {
            "extract": self.tab_extract, "merge": self.tab_merge,
            "word": self.tab_word, "md": self.tab_md,
            "mdw": self.tab_mdw, "ocr": self.tab_ocr,
            "cmd": self.tab_cmd,
        }
        for key, page in pages.items():
            page.pack_forget()
            self.tab_buttons[key].config(font=FONT_TAB, fg=COLOR_TEXT_MUTED)
            self.tab_indicators[key].config(bg=COLOR_SURFACE)

        pages[tab].pack(fill="both", expand=True)
        self.tab_buttons[tab].config(font=(FONT_FAMILY, 11, "bold"), fg=COLOR_PRIMARY)
        self.tab_indicators[tab].config(bg=COLOR_PRIMARY)

    # ============================================================
    #                        编辑页
    # ============================================================
    def build_extract_tab(self):
        parent = self.tab_extract

        toolbar = tk.Frame(parent, bg=COLOR_TOOLBAR, height=60)
        toolbar.pack(fill="x", side="top", padx=5, pady=(5, 0))
        toolbar.pack_propagate(False)

        def add_btn(text, cmd, color):
            b = tk.Button(toolbar, text=text, command=cmd,
                          bg=color, fg="white",
                          font=("微软雅黑", 10, "bold"),
                          width=10, height=1, relief="flat",
                          cursor="hand2", bd=0)
            b.pack(side="left", padx=5, pady=12)
            return b

        add_btn("打开", self.open_pdf, COLOR_PRIMARY)
        add_btn("删除选中", self.delete_selected, COLOR_DANGER)
        add_btn("提取选中", self.extract_selected, COLOR_SUCCESS)
        add_btn("保存", self.save_pdf, COLOR_WARNING)
        add_btn("清空", self.clear_pdf, COLOR_GRAY)

        self.sel_label = tk.Label(toolbar, text="已选 0 页",
                                  bg=COLOR_TOOLBAR, font=("微软雅黑", 11, "bold"),
                                  fg=COLOR_PRIMARY)
        self.sel_label.pack(side="left", padx=(30, 5))

        tk.Button(toolbar, text="全选", command=self.select_all,
                  font=("微软雅黑", 9), width=6, relief="flat",
                  bg=COLOR_HOVER_BG, cursor="hand2").pack(side="left", padx=2)
        tk.Button(toolbar, text="取消全选", command=self.deselect_all,
                  font=("微软雅黑", 9), width=8, relief="flat",
                  bg=COLOR_HOVER_BG, cursor="hand2").pack(side="left", padx=2)

        tk.Label(toolbar, text="缩放：", bg=COLOR_TOOLBAR,
                 font=("微软雅黑", 10)).pack(side="right", padx=(5, 2))
        self.zoom_var = tk.StringVar(value="100%")
        zoom_menu = ttk.Combobox(toolbar, textvariable=self.zoom_var,
                                 values=["25%", "50%", "75%", "100%", "125%",
                                         "150%", "200%", "300%", "400%"],
                                 width=6, state="readonly")
        zoom_menu.pack(side="right", padx=2)
        zoom_menu.bind("<<ComboboxSelected>>", self.on_zoom_change)

        tk.Button(toolbar, text="适应宽度", command=self.fit_width,
                  font=("微软雅黑", 9), width=8, relief="flat",
                  bg=COLOR_HOVER_BG, cursor="hand2").pack(side="right", padx=5)

        self.paned = tk.PanedWindow(parent, orient="horizontal",
                                     bg=COLOR_BG, sashwidth=6,
                                     sashrelief="flat", bd=0)
        self.paned.pack(fill="both", expand=True, padx=5, pady=5)

        self.left_frame = tk.Frame(self.paned, bg=COLOR_BG, width=220)
        self.paned.add(self.left_frame, minsize=150, width=220)

        tk.Label(self.left_frame, text="页面列表", bg=COLOR_BG,
                 font=("微软雅黑", 10, "bold"),
                 fg=COLOR_TEXT).pack(pady=8)

        list_frame = tk.Frame(self.left_frame, bg=COLOR_BG)
        list_frame.pack(fill="both", expand=True)

        self.page_canvas = tk.Canvas(list_frame, bg=COLOR_BG,
                                      highlightthickness=0)
        scrollbar = ttk.Scrollbar(list_frame, orient="vertical",
                                   command=self.page_canvas.yview)
        self.page_canvas.configure(yscrollcommand=scrollbar.set)

        scrollbar.pack(side="right", fill="y")
        self.page_canvas.pack(side="left", fill="both", expand=True)

        self.thumb_frame = tk.Frame(self.page_canvas, bg=COLOR_BG)
        self.page_canvas.create_window((0, 0), window=self.thumb_frame, anchor="nw")
        self.thumb_frame.bind("<Configure>",
                              lambda e: self.page_canvas.configure(
                                  scrollregion=self.page_canvas.bbox("all")))

        self.left_frame.bind("<Configure>", self.on_left_frame_resize)

        right_frame = tk.Frame(self.paned, bg=COLOR_PREVIEW_BG)
        self.paned.add(right_frame, minsize=400)

        self.preview_canvas = tk.Canvas(right_frame, bg=COLOR_PREVIEW_BG,
                                         highlightthickness=0)
        vbar = ttk.Scrollbar(right_frame, orient="vertical",
                              command=self.preview_canvas.yview)
        hbar = ttk.Scrollbar(right_frame, orient="horizontal",
                              command=self.preview_canvas.xview)
        self.preview_canvas.configure(yscrollcommand=vbar.set,
                                       xscrollcommand=hbar.set)

        vbar.pack(side="right", fill="y")
        hbar.pack(side="bottom", fill="x")
        self.preview_canvas.pack(side="left", fill="both", expand=True)

        self.preview_canvas.bind("<MouseWheel>", self.on_preview_wheel)
        self.preview_canvas.bind("<Configure>", self.on_canvas_resize)


    def clear_pdf(self):
        """清空当前工作区"""
        if not self.workspace and self.src_doc is None:
            return

        self.pdf_path = None
        self.workspace = []
        self.current_index = 0
        self.selected = set()
        self.last_clicked = None

        if self.src_doc is not None:
            try:
                self.src_doc.close()
            except Exception:
                pass
            self.src_doc = None

        for w in self.thumb_frame.winfo_children():
            w.destroy()
        self.page_cells = []
        self.thumb_photos = []

        self.preview_canvas.delete("all")
        self.current_photo = None

        self.update_sel_label()
        self.update_status("已清空，可以打开新 PDF")

    def on_left_frame_resize(self, event):
        new_width = event.width
        if abs(new_width - self.left_panel_width) > 20:
            self.left_panel_width = new_width
            if self._resize_job:
                self.root.after_cancel(self._resize_job)
            self._resize_job = self.root.after(200, self.load_page_list)

    def on_preview_wheel(self, event):
        if event.state & 0x0004:
            delta = 0.1 if event.delta > 0 else -0.1
            self.zoom = max(0.25, min(4.0, self.zoom + delta))
            self.zoom_var.set(f"{int(self.zoom * 100)}%")
            self.show_page(self.current_index)

    def open_pdf(self):
        path = filedialog.askopenfilename(filetypes=[("PDF", "*.pdf")])
        if not path:
            return
        self.pdf_path = path
        self.src_doc = fitz.open(path)
        self.workspace = [(i, self.src_doc[i]) for i in range(len(self.src_doc))]
        self.current_index = 0
        self.zoom = 1.0
        self.zoom_var.set("100%")
        self.selected = set()
        self.last_clicked = None
        self.load_page_list()
        self.root.after(200, self.auto_fit_width)
        self.update_status(f"已打开：{os.path.basename(path)}（{len(self.workspace)} 页）")

    def auto_fit_width(self):
        self.fit_width()

    def load_page_list(self):
        if not self.workspace:
            return

        for w in self.thumb_frame.winfo_children():
            w.destroy()
        self.page_cells = []
        self.thumb_photos = []

        thumb_width = max(100, self.left_panel_width - 50)

        for i, (orig_idx, page) in enumerate(self.workspace):
            # 按每页真实宽高比缩放，避免横向页 / Letter 页被拉伸变形
            page_rect = page.rect
            scale = thumb_width / page_rect.width
            mat = fitz.Matrix(scale, scale)
            pix = page.get_pixmap(matrix=mat)
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            photo = ImageTk.PhotoImage(img)
            self.thumb_photos.append(photo)

            cell = tk.Frame(self.thumb_frame, bg=COLOR_BG, bd=1, relief="flat",
                            highlightthickness=1, highlightbackground=COLOR_BORDER)
            cell.pack(pady=4, padx=8, fill="x")

            label = tk.Label(cell, text=f"第 {i + 1} 页（原 {orig_idx + 1}）",
                             bg=COLOR_BG, font=("微软雅黑", 9))
            label.pack(pady=(3, 0))

            img_label = tk.Label(cell, image=photo, bg=COLOR_BG, cursor="hand2")
            img_label.pack(pady=(0, 3))

            for w in (cell, label, img_label):
                w.bind("<Button-1>", lambda e, idx=i: self.on_thumb_click(idx, e))
                w.bind("<Button-3>", lambda e, idx=i: self.on_thumb_right_click(idx, e))

            self.page_cells.append(cell)

        self.refresh_highlight()

    def on_thumb_click(self, page_idx, event):
        ctrl = (event.state & 0x0004) != 0
        shift = (event.state & 0x0001) != 0

        if shift and self.last_clicked is not None:
            start = min(self.last_clicked, page_idx)
            end = max(self.last_clicked, page_idx)
            for i in range(start, end + 1):
                self.selected.add(i)
        elif ctrl:
            if page_idx in self.selected:
                self.selected.discard(page_idx)
            else:
                self.selected.add(page_idx)
        else:
            self.selected = {page_idx}

        self.last_clicked = page_idx
        self.refresh_highlight()
        self.show_page(page_idx)
        self.update_sel_label()

    def on_thumb_right_click(self, page_idx, event):
        if page_idx not in self.selected:
            self.selected = {page_idx}
            self.last_clicked = page_idx
            self.refresh_highlight()
            self.show_page(page_idx)
            self.update_sel_label()

        menu = tk.Menu(self.root, tearoff=0, font=("微软雅黑", 10),
                       bg=COLOR_SURFACE, fg=COLOR_TEXT,
                       activebackground=COLOR_SELECT_BG,
                       activeforeground=COLOR_TEXT,
                       bordercolor=COLOR_BORDER)
        menu.add_command(label=f"删除选中的 {len(self.selected)} 页",
                         command=self.delete_selected)
        menu.add_command(label=f"提取选中的 {len(self.selected)} 页",
                         command=self.extract_selected)
        menu.add_separator()
        menu.add_command(label="全选", command=self.select_all)
        menu.add_command(label="取消全选", command=self.deselect_all)

        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def refresh_highlight(self):
        for i, cell in enumerate(self.page_cells):
            if i == self.current_index and i in self.selected:
                bg = "#2f6f4e"
                border = COLOR_SUCCESS
            elif i in self.selected:
                bg = "#284a37"
                border = "#4a9e63"
            elif i == self.current_index:
                bg = COLOR_SELECT_BG
                border = COLOR_SELECT_BORDER
            else:
                bg = COLOR_BG
                border = COLOR_BORDER

            cell.config(bg=bg, highlightbackground=border, highlightthickness=2)
            for child in cell.winfo_children():
                child.config(bg=bg)

    def select_all(self):
        self.selected = set(range(len(self.workspace)))
        self.refresh_highlight()
        self.update_sel_label()

    def deselect_all(self):
        self.selected = set()
        self.refresh_highlight()
        self.update_sel_label()

    def update_sel_label(self):
        self.sel_label.config(text=f"已选 {len(self.selected)} 页")

    def show_page(self, idx):
        if not self.workspace or idx >= len(self.workspace):
            return
        self.current_index = idx

        orig_idx, page = self.workspace[idx]
        mat = fitz.Matrix(self.zoom, self.zoom)
        pix = page.get_pixmap(matrix=mat)
        img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)

        self.current_photo = ImageTk.PhotoImage(img)
        self.current_pix_size = (pix.width, pix.height)

        self.preview_canvas.delete("all")

        canvas_w = self.preview_canvas.winfo_width()
        canvas_h = self.preview_canvas.winfo_height()

        if canvas_w < 10:
            canvas_w = 800
        if canvas_h < 10:
            canvas_h = 600

        x = max(0, (canvas_w - pix.width) // 2)
        y = max(0, (canvas_h - pix.height) // 2)

        self.preview_canvas.create_image(x, y, anchor="nw", image=self.current_photo)

        scroll_w = max(canvas_w, pix.width)
        scroll_h = max(canvas_h, pix.height)
        self.preview_canvas.configure(scrollregion=(0, 0, scroll_w, scroll_h))

        self.refresh_highlight()
        self.update_status(f"第 {idx + 1} / {len(self.workspace)} 页，"
                           f"缩放 {int(self.zoom * 100)}%")

    def on_canvas_resize(self, event):
        if self.current_photo is None:
            return
        pix_w, pix_h = self.current_pix_size
        canvas_w = event.width
        canvas_h = event.height

        x = max(0, (canvas_w - pix_w) // 2)
        y = max(0, (canvas_h - pix_h) // 2)

        self.preview_canvas.delete("all")
        self.preview_canvas.create_image(x, y, anchor="nw", image=self.current_photo)

        scroll_w = max(canvas_w, pix_w)
        scroll_h = max(canvas_h, pix_h)
        self.preview_canvas.configure(scrollregion=(0, 0, scroll_w, scroll_h))

    def on_zoom_change(self, event=None):
        val = self.zoom_var.get().replace("%", "")
        self.zoom = int(val) / 100
        self.show_page(self.current_index)

    def fit_width(self):
        if not self.workspace:
            return
        orig_idx, page = self.workspace[self.current_index]
        page_width = page.rect.width
        canvas_width = self.preview_canvas.winfo_width()
        if canvas_width > 10:
            self.zoom = (canvas_width - 20) / page_width
            self.zoom_var.set(f"{int(self.zoom * 100)}%")
            self.show_page(self.current_index)

    def delete_selected(self):
        if not self.selected:
            messagebox.showwarning("提示", "请先选中页面")
            return

        if len(self.selected) == len(self.workspace):
            messagebox.showwarning("提示", "不能删除所有页")
            return

        self.workspace = [p for i, p in enumerate(self.workspace)
                          if i not in self.selected]

        self.selected = set()
        self.current_index = min(self.current_index, len(self.workspace) - 1)

        self.load_page_list()
        self.show_page(self.current_index)
        self.update_sel_label()
        self.update_status(f"已删除，剩余 {len(self.workspace)} 页")

    def extract_selected(self):
        if not self.selected:
            messagebox.showwarning("提示", "请先选中页面")
            return

        if self.pdf_path:
            base = os.path.splitext(os.path.basename(self.pdf_path))[0]
            default_name = f"{base}_extracted.pdf"
        else:
            default_name = "extracted.pdf"

        output = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            initialfile=default_name)
        if not output:
            return

        try:
            reader = PdfReader(self.pdf_path)
            writer = PdfWriter()
            for i in sorted(self.selected):
                orig_idx, _ = self.workspace[i]
                writer.add_page(reader.pages[orig_idx])
            with open(output, "wb") as f:
                writer.write(f)
            messagebox.showinfo("完成", f"提取成功：{len(self.selected)} 页\n{output}")
        except Exception as e:
            messagebox.showerror("错误", str(e))

    def save_pdf(self):
        if not self.workspace:
            messagebox.showwarning("提示", "没有可保存的页面")
            return

        if self.pdf_path:
            base = os.path.splitext(os.path.basename(self.pdf_path))[0]
            default_name = f"{base}_edited.pdf"
        else:
            default_name = "edited.pdf"

        output = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            initialfile=default_name)
        if not output:
            return

        try:
            reader = PdfReader(self.pdf_path)
            writer = PdfWriter()
            for orig_idx, _ in self.workspace:
                writer.add_page(reader.pages[orig_idx])
            with open(output, "wb") as f:
                writer.write(f)

            result = messagebox.askyesno(
                "保存完成",
                f"保存成功！\n\n"
                f"总页数：{len(self.workspace)} 页\n"
                f"输出：{output}\n\n"
                f"是否打开输出文件夹？"
            )
            if result:
                self.open_folder(os.path.dirname(output))
        except Exception as e:
            messagebox.showerror("错误", str(e))

    # ============================================================
    #                        合并页
    # ============================================================
    def build_merge_tab(self):
        parent = self.tab_merge

        top = tk.Frame(parent, bg=COLOR_TOOLBAR)
        top.pack(fill="x", padx=5, pady=(5, 0))

        tk.Label(top, text="输出目录：", bg=COLOR_TOOLBAR,
                 font=("微软雅黑", 10, "bold")).pack(side="left", padx=(10, 5), pady=12)

        self.merge_output_entry = tk.Entry(top, width=50, font=("微软雅黑", 10),
                                            relief="flat", bd=1,
                                            highlightthickness=1,
                                            highlightbackground=COLOR_BORDER,
                                            bg=COLOR_ENTRY_BG, fg=COLOR_TEXT,
                                            insertbackground=COLOR_TEXT)
        self.merge_output_entry.pack(side="left", padx=5, pady=12, ipady=4)

        tk.Button(top, text="选择目录", command=self.choose_merge_output_dir,
                  bg=COLOR_PRIMARY, fg="white", font=("微软雅黑", 10, "bold"),
                  relief="flat", cursor="hand2", padx=15).pack(side="left", padx=5, pady=12)

        btn_frame = tk.Frame(parent, bg=COLOR_BG)
        btn_frame.pack(fill="x", padx=10, pady=8)

        def add_btn(text, cmd, color):
            tk.Button(btn_frame, text=text, command=cmd,
                      bg=color, fg="white", font=("微软雅黑", 10, "bold"),
                      relief="flat", cursor="hand2", padx=15, pady=6).pack(side="left", padx=3)

        add_btn("添加文件", self.merge_add_files, COLOR_PRIMARY)
        add_btn("移除选中", self.merge_remove_selected, COLOR_DANGER)
        add_btn("上移", self.merge_move_up, COLOR_GRAY)
        add_btn("下移", self.merge_move_down, COLOR_GRAY)
        add_btn("清空", self.merge_clear, COLOR_GRAY)

        tk.Label(btn_frame, text="  预览：", bg=COLOR_BG,
                 font=("微软雅黑", 10)).pack(side="left", padx=(20, 5))

        self.merge_view_var = tk.StringVar(value="列表")
        view_menu = ttk.Combobox(btn_frame, textvariable=self.merge_view_var,
                                 values=["列表", "缩略图"], width=8, state="readonly")
        view_menu.pack(side="left")
        view_menu.bind("<<ComboboxSelected>>", self.on_merge_view_change)

        tk.Label(btn_frame, text="（支持 PDF 和图片 / Ctrl 多选 / Shift 连选 / Delete 删除 / 拖动排序）",
                 bg=COLOR_BG, font=("微软雅黑", 8), fg=COLOR_TEXT_MUTED).pack(side="left", padx=15)

        self.merge_display_frame = tk.Frame(parent, bg=COLOR_BG)
        self.merge_display_frame.pack(fill="both", expand=True, padx=10, pady=5)

        self.merge_list_frame = tk.Frame(self.merge_display_frame, bg=COLOR_SURFACE)

        columns = ("filename", "pages", "size")
        self.merge_tree = ttk.Treeview(self.merge_list_frame, columns=columns,
                                        show="headings", selectmode="extended")
        self.merge_tree.heading("filename", text="文件名")
        self.merge_tree.heading("pages", text="页数")
        self.merge_tree.heading("size", text="大小")

        self.merge_tree.column("filename", width=500)
        self.merge_tree.column("pages", width=100, anchor="center")
        self.merge_tree.column("size", width=120, anchor="center")

        self.merge_tree.bind("<Delete>", lambda e: self.merge_remove_selected())
        self.merge_tree.bind("<ButtonPress-1>", self.merge_drag_start)
        self.merge_tree.bind("<B1-Motion>", self.merge_drag_motion)
        self.merge_tree.bind("<ButtonRelease-1>", self.merge_drag_drop)

        tree_scroll = ttk.Scrollbar(self.merge_list_frame, orient="vertical",
                                     command=self.merge_tree.yview)
        self.merge_tree.configure(yscrollcommand=tree_scroll.set)

        tree_scroll.pack(side="right", fill="y")
        self.merge_tree.pack(side="left", fill="both", expand=True)

        self.merge_thumb_frame = tk.Frame(self.merge_display_frame, bg=COLOR_SURFACE)

        self.merge_thumb_canvas = tk.Canvas(self.merge_thumb_frame, bg=COLOR_SURFACE,
                                             highlightthickness=0)
        thumb_scroll_y = ttk.Scrollbar(self.merge_thumb_frame, orient="vertical",
                                        command=self.merge_thumb_canvas.yview)
        thumb_scroll_x = ttk.Scrollbar(self.merge_thumb_frame, orient="horizontal",
                                        command=self.merge_thumb_canvas.xview)
        self.merge_thumb_canvas.configure(yscrollcommand=thumb_scroll_y.set,
                                           xscrollcommand=thumb_scroll_x.set)

        thumb_scroll_y.pack(side="right", fill="y")
        thumb_scroll_x.pack(side="bottom", fill="x")
        self.merge_thumb_canvas.pack(side="left", fill="both", expand=True)

        self.merge_thumb_inner = tk.Frame(self.merge_thumb_canvas, bg=COLOR_SURFACE)
        self.merge_thumb_canvas.create_window((0, 0), window=self.merge_thumb_inner,
                                               anchor="nw")
        self.merge_thumb_inner.bind(
            "<Configure>",
            lambda e: self.merge_thumb_canvas.configure(
                scrollregion=self.merge_thumb_canvas.bbox("all")))

        self.merge_list_frame.pack(fill="both", expand=True)

        bottom = tk.Frame(parent, bg=COLOR_BG)
        bottom.pack(fill="x", padx=10, pady=10)

        self.merge_info_label = tk.Label(bottom, text="共 0 个文件，0 页",
                                          bg=COLOR_BG, font=("微软雅黑", 11, "bold"),
                                          fg=COLOR_PRIMARY)
        self.merge_info_label.pack(side="left")

        tk.Button(bottom, text="一键合并", command=self.do_merge,
                  bg=COLOR_SUCCESS, fg="white", font=("微软雅黑", 12, "bold"),
                  relief="flat", cursor="hand2", padx=30, pady=8).pack(side="right")

    def merge_drag_start(self, event):
        item = self.merge_tree.identify_row(event.y)
        if item:
            self.merge_drag_item = item

    def merge_drag_motion(self, event):
        if not self.merge_drag_item:
            return
        target = self.merge_tree.identify_row(event.y)
        if target and target != self.merge_drag_item:
            self.merge_tree.selection_set(self.merge_drag_item)

    def merge_drag_drop(self, event):
        if not self.merge_drag_item:
            return
        target = self.merge_tree.identify_row(event.y)
        if target and target != self.merge_drag_item:
            src_idx = int(self.merge_tree.index(self.merge_drag_item))
            tgt_idx = int(self.merge_tree.index(target))
            item = self.merge_files.pop(src_idx)
            # pop 后索引前移：向下拖动时目标位置需减一
            insert_idx = tgt_idx - 1 if src_idx < tgt_idx else tgt_idx
            self.merge_files.insert(insert_idx, item)
            self.merge_refresh_view()
            self.merge_tree.selection_set(self.merge_tree.get_children()[insert_idx])
        self.merge_drag_item = None

    def choose_merge_output_dir(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.merge_output_dir = path
            self.merge_output_entry.delete(0, tk.END)
            self.merge_output_entry.insert(0, path)

    def merge_add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择要合并的文件（PDF 或图片，可多选）",
            filetypes=[("PDF 和图片", "*.pdf *.png *.jpg *.jpeg *.bmp *.tif *.tiff *.gif *.webp"),
                       ("PDF", "*.pdf"),
                       ("图片", "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.gif *.webp")]
        )
        skipped = []
        for p in paths:
            pages = _merge_file_pages(p)
            if not pages:
                skipped.append(os.path.basename(p))
                continue
            size_str = self.format_size(os.path.getsize(p))
            self.merge_files.append((p, pages, size_str))
        if skipped:
            messagebox.showwarning(
                "部分文件未添加",
                "以下文件无法读取（仅支持 PDF 和常见图片格式），已跳过：\n\n"
                + "\n".join(skipped[:20])
                + ("\n..." if len(skipped) > 20 else "")
            )
        self.merge_refresh_view()

    def merge_remove_selected(self):
        if self.merge_view_mode == "list":
            sel = self.merge_tree.selection()
            if not sel:
                return
            indices = [int(self.merge_tree.index(i)) for i in sel]
            for i in sorted(indices, reverse=True):
                del self.merge_files[i]
        else:
            messagebox.showinfo("提示", "请在「列表」视图下删除文件")
            return
        self.merge_refresh_view()

    def merge_move_up(self):
        if self.merge_view_mode != "list":
            return
        sel = self.merge_tree.selection()
        if not sel:
            return
        i = int(self.merge_tree.index(sel[0]))
        if i == 0:
            return
        self.merge_files[i], self.merge_files[i - 1] = \
            self.merge_files[i - 1], self.merge_files[i]
        self.merge_refresh_view()
        self.merge_tree.selection_set(self.merge_tree.get_children()[i - 1])

    def merge_move_down(self):
        if self.merge_view_mode != "list":
            return
        sel = self.merge_tree.selection()
        if not sel:
            return
        i = int(self.merge_tree.index(sel[0]))
        if i == len(self.merge_files) - 1:
            return
        self.merge_files[i], self.merge_files[i + 1] = \
            self.merge_files[i + 1], self.merge_files[i]
        self.merge_refresh_view()
        self.merge_tree.selection_set(self.merge_tree.get_children()[i + 1])

    def merge_clear(self):
        self.merge_files = []
        self.merge_refresh_view()

    def on_merge_view_change(self, event=None):
        mode = self.merge_view_var.get()
        if mode == "列表":
            self.merge_view_mode = "list"
            self.merge_thumb_frame.pack_forget()
            self.merge_list_frame.pack(fill="both", expand=True)
        else:
            self.merge_view_mode = "thumb"
            self.merge_list_frame.pack_forget()
            self.merge_thumb_frame.pack(fill="both", expand=True)
        self.merge_refresh_view()

    def merge_refresh_view(self):
        if self.merge_view_mode == "list":
            for item in self.merge_tree.get_children():
                self.merge_tree.delete(item)
            for path, pages, size in self.merge_files:
                self.merge_tree.insert("", "end",
                                       values=(os.path.basename(path), pages, size))
        else:
            for w in self.merge_thumb_inner.winfo_children():
                w.destroy()
            self.merge_thumb_photos = []
            for path, pages, size in self.merge_files:
                img = _merge_thumb(path)
                if img is None:
                    continue
                try:
                    photo = ImageTk.PhotoImage(img)
                    self.merge_thumb_photos.append(photo)
                    cell = tk.Frame(self.merge_thumb_inner, bg=COLOR_SURFACE, bd=1,
                                    relief="solid")
                    cell.pack(side="left", padx=5, pady=5)
                    tk.Label(cell, image=photo, bg=COLOR_SURFACE).pack()
                    tk.Label(cell, text=os.path.basename(path)[:20],
                             bg=COLOR_SURFACE, font=("微软雅黑", 8)).pack()
                    tk.Label(cell, text=f"{pages} 页", bg=COLOR_SURFACE,
                             font=("微软雅黑", 8)).pack()
                except Exception:
                    continue
        total_pages = sum(p for _, p, _ in self.merge_files)
        self.merge_info_label.config(
            text=f"共 {len(self.merge_files)} 个文件，{total_pages} 页")

    def do_merge(self):
        if len(self.merge_files) < 2:
            messagebox.showwarning("提示", "至少添加 2 个文件（PDF 或图片）")
            return
        if not self.merge_output_dir:
            messagebox.showwarning("提示", "请先选择输出目录")
            return
        output = filedialog.asksaveasfilename(
            defaultextension=".pdf",
            filetypes=[("PDF", "*.pdf")],
            initialdir=self.merge_output_dir,
            initialfile="merged.pdf",
            title="保存合并后的 PDF"
        )
        if not output:
            return
        try:
            out = fitz.open()
            total = 0
            img_count = 0
            for path, _, _ in self.merge_files:
                if _merge_is_image(path):
                    # 图片：新建一页 A4，按原始比例居中缩放后贴入
                    with Image.open(path) as im:
                        iw, ih = im.size
                    avail_w = MERGE_A4_W - 2 * MERGE_PAGE_MARGIN
                    avail_h = MERGE_A4_H - 2 * MERGE_PAGE_MARGIN
                    scale = min(avail_w / iw, avail_h / ih)
                    draw_w, draw_h = iw * scale, ih * scale
                    x0 = (MERGE_A4_W - draw_w) / 2
                    y0 = (MERGE_A4_H - draw_h) / 2
                    page = out.new_page(width=MERGE_A4_W, height=MERGE_A4_H)
                    page.insert_image(fitz.Rect(x0, y0, x0 + draw_w, y0 + draw_h),
                                      filename=path)
                    total += 1
                    img_count += 1
                else:
                    # PDF：整页原样插入，保持矢量与清晰度
                    with fitz.open(path) as src:
                        out.insert_pdf(src)
                        total += len(src)
            out.save(output, garbage=3, deflate=True)
            out.close()
            result = messagebox.askyesno(
                "合并完成",
                f"合并成功！\n\n"
                f"文件数：{len(self.merge_files)} 个（含 {img_count} 张图片）\n"
                f"总页数：{total} 页\n"
                f"输出：{output}\n\n"
                f"是否打开输出文件夹？"
            )
            if result:
                self.open_folder(os.path.dirname(output))
        except Exception as e:
            messagebox.showerror("错误", str(e))

    # ============================================================
    #                        Word转PDF页
    # ============================================================
    def build_word_tab(self):
        parent = self.tab_word

        top = tk.Frame(parent, bg=COLOR_TOOLBAR)
        top.pack(fill="x", padx=5, pady=(5, 0))

        tk.Label(top, text="输出目录：", bg=COLOR_TOOLBAR,
                 font=("微软雅黑", 10, "bold")).pack(side="left", padx=(10, 5), pady=12)

        self.word_output_entry = tk.Entry(top, width=50, font=("微软雅黑", 10),
                                           relief="flat", bd=1,
                                           highlightthickness=1,
                                           highlightbackground=COLOR_BORDER,
                                           bg=COLOR_ENTRY_BG, fg=COLOR_TEXT,
                                           insertbackground=COLOR_TEXT)
        self.word_output_entry.pack(side="left", padx=5, pady=12, ipady=4)

        tk.Button(top, text="选择目录", command=self.choose_word_output_dir,
                  bg=COLOR_PRIMARY, fg="white", font=("微软雅黑", 10, "bold"),
                  relief="flat", cursor="hand2", padx=15).pack(side="left", padx=5, pady=12)

        btn_frame = tk.Frame(parent, bg=COLOR_BG)
        btn_frame.pack(fill="x", padx=10, pady=8)

        def add_btn(text, cmd, color):
            tk.Button(btn_frame, text=text, command=cmd,
                      bg=color, fg="white", font=("微软雅黑", 10, "bold"),
                      relief="flat", cursor="hand2", padx=15, pady=6).pack(side="left", padx=3)

        add_btn("添加 Word", self.word_add_files, COLOR_PRIMARY)
        add_btn("移除选中", self.word_remove_selected, COLOR_DANGER)
        add_btn("上移", self.word_move_up, COLOR_GRAY)
        add_btn("下移", self.word_move_down, COLOR_GRAY)
        add_btn("清空", self.word_clear, COLOR_GRAY)

        tk.Label(btn_frame, text="（Ctrl 多选 / Shift 连选 / Delete 删除 / 拖动排序）",
                 bg=COLOR_BG, font=("微软雅黑", 8), fg=COLOR_TEXT_MUTED).pack(side="left", padx=15)

        list_frame = tk.Frame(parent, bg=COLOR_SURFACE)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        columns = ("filename", "status")
        self.word_tree = ttk.Treeview(list_frame, columns=columns,
                                       show="headings", selectmode="extended")
        self.word_tree.heading("filename", text="文件名")
        self.word_tree.heading("status", text="状态")

        self.word_tree.column("filename", width=600)
        self.word_tree.column("status", width=200, anchor="center")

        self.word_tree.bind("<Delete>", lambda e: self.word_remove_selected())
        self.word_tree.bind("<ButtonPress-1>", self.word_drag_start)
        self.word_tree.bind("<B1-Motion>", self.word_drag_motion)
        self.word_tree.bind("<ButtonRelease-1>", self.word_drag_drop)

        tree_scroll = ttk.Scrollbar(list_frame, orient="vertical",
                                     command=self.word_tree.yview)
        self.word_tree.configure(yscrollcommand=tree_scroll.set)

        tree_scroll.pack(side="right", fill="y")
        self.word_tree.pack(side="left", fill="both", expand=True)

        bottom = tk.Frame(parent, bg=COLOR_BG)
        bottom.pack(fill="x", padx=10, pady=10)

        self.word_info_label = tk.Label(bottom, text="共 0 个文件",
                                         bg=COLOR_BG, font=("微软雅黑", 11, "bold"),
                                         fg=COLOR_PRIMARY)
        self.word_info_label.pack(side="left")

        tk.Checkbutton(bottom, text="转换后合并为一个 PDF",
                       variable=self.word_merge_var,
                       bg=COLOR_BG, font=("微软雅黑", 10),
                       activebackground=COLOR_BG).pack(side="left", padx=20)

        self.word_convert_btn = tk.Button(
            bottom, text="开始转换", command=self.do_word_to_pdf,
            bg=COLOR_SUCCESS, fg="white", font=("微软雅黑", 12, "bold"),
            relief="flat", cursor="hand2", padx=30, pady=8)
        self.word_convert_btn.pack(side="right")

        progress_frame = tk.Frame(parent, bg=COLOR_BG)
        progress_frame.pack(fill="x", padx=10, pady=(0, 10))

        self.word_status_label = tk.Label(progress_frame, text="就绪",
                                           bg=COLOR_BG, font=("微软雅黑", 9),
                                           fg=COLOR_TEXT, anchor="w")
        self.word_status_label.pack(fill="x")

        self.word_progress = ttk.Progressbar(progress_frame, mode="determinate",
                                              length=400)
        self.word_progress.pack(fill="x", pady=(2, 0))

    def word_drag_start(self, event):
        item = self.word_tree.identify_row(event.y)
        if item:
            self.word_drag_item = item

    def word_drag_motion(self, event):
        if not self.word_drag_item:
            return
        target = self.word_tree.identify_row(event.y)
        if target and target != self.word_drag_item:
            self.word_tree.selection_set(self.word_drag_item)

    def word_drag_drop(self, event):
        if not self.word_drag_item:
            return
        target = self.word_tree.identify_row(event.y)
        if target and target != self.word_drag_item:
            src_idx = int(self.word_tree.index(self.word_drag_item))
            tgt_idx = int(self.word_tree.index(target))
            item = self.word_files.pop(src_idx)
            # pop 后索引前移：向下拖动时目标位置需减一
            insert_idx = tgt_idx - 1 if src_idx < tgt_idx else tgt_idx
            self.word_files.insert(insert_idx, item)
            self.word_refresh_view()
            self.word_tree.selection_set(self.word_tree.get_children()[insert_idx])
        self.word_drag_item = None

    def choose_word_output_dir(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.word_output_dir = path
            self.word_output_entry.delete(0, tk.END)
            self.word_output_entry.insert(0, path)

    def word_add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择 Word 文件（可多选）",
            filetypes=[("Word", "*.docx *.doc"), ("所有文件", "*.*")]
        )
        for p in paths:
            ext = os.path.splitext(p)[1].lower()
            if ext in (".docx", ".doc"):
                self.word_files.append([p, "待转换"])
        self.word_refresh_view()

    def word_remove_selected(self):
        sel = self.word_tree.selection()
        if not sel:
            return
        indices = [int(self.word_tree.index(i)) for i in sel]
        for i in sorted(indices, reverse=True):
            del self.word_files[i]
        self.word_refresh_view()

    def word_move_up(self):
        sel = self.word_tree.selection()
        if not sel:
            return
        i = int(self.word_tree.index(sel[0]))
        if i == 0:
            return
        self.word_files[i], self.word_files[i - 1] = \
            self.word_files[i - 1], self.word_files[i]
        self.word_refresh_view()
        self.word_tree.selection_set(self.word_tree.get_children()[i - 1])

    def word_move_down(self):
        sel = self.word_tree.selection()
        if not sel:
            return
        i = int(self.word_tree.index(sel[0]))
        if i == len(self.word_files) - 1:
            return
        self.word_files[i], self.word_files[i + 1] = \
            self.word_files[i + 1], self.word_files[i]
        self.word_refresh_view()
        self.word_tree.selection_set(self.word_tree.get_children()[i + 1])

    def word_clear(self):
        self.word_files = []
        self.word_refresh_view()

    def word_refresh_view(self):
        for item in self.word_tree.get_children():
            self.word_tree.delete(item)
        for path, status in self.word_files:
            self.word_tree.insert("", "end",
                                   values=(os.path.basename(path), status))
        self.word_info_label.config(text=f"共 {len(self.word_files)} 个文件")

    def get_word_app(self):
        """获取可用的 Word 应用（微软 Office 优先，其次 WPS）"""
        try:
            import win32com.client
        except ImportError:
            return None, "缺少 pywin32，请运行：pip install pywin32"

        # DispatchEx 强制开独立实例，避免复用残留进程；
        # 并按实际 ProgID/Name 判定，避免 WPS 注册 Word.Application 别名时误报。
        candidates = (
            ("Word.Application", "Microsoft Word"),
            ("Kwps.Application", "WPS"),
            ("kwps.Application", "WPS"),
            ("Word.Application.16", "Microsoft Word"),
        )
        for progid, label in candidates:
            try:
                app = win32com.client.DispatchEx(progid)
            except Exception:
                continue
            # WPS 会伪装成 Word.Application，读真实 Name 再确认
            actual = ""
            try:
                actual = str(getattr(app, "Name", "") or "")
            except Exception:
                pass
            if actual and ("wps" in actual.lower() or "kingsoft" in actual.lower()):
                if label == "Microsoft Word":
                    try:
                        app.Quit()
                    except Exception:
                        pass
                    continue
                return app, f"WPS（{actual}）"
            return app, label

        return None, "未检测到 Microsoft Word 或 WPS"

    def convert_files_to_pdf(self, app, files, output_dir, status_callback=None):
        """用 Word/WPS 批量把 docx 转成 PDF"""
        app.Visible = False
        try:
            app.DisplayAlerts = 0
        except Exception:
            pass

        success = 0
        failed = 0
        generated = []

        total = len(files)
        for i, item in enumerate(files):
            path = item[0] if isinstance(item, (list, tuple)) else item
            base = os.path.splitext(os.path.basename(path))[0]

            if status_callback:
                status_callback(i, total, path)

            pdf_path = os.path.join(output_dir, f"{base}.pdf")
            counter = 1
            while os.path.exists(pdf_path):
                pdf_path = os.path.join(output_dir, f"{base}_{counter}.pdf")
                counter += 1

            try:
                doc = app.Documents.Open(os.path.abspath(path))
                doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17)
                doc.Close()
                success += 1
                generated.append(pdf_path)
                if isinstance(item, list):
                    item[1] = "✅ 成功"
            except Exception:
                failed += 1
                if isinstance(item, list):
                    item[1] = "❌ 失败"

        return success, failed, generated

    def do_word_to_pdf(self):
        if not self.word_files:
            messagebox.showwarning("提示", "请先添加 Word 文件")
            return
        if not self.word_output_dir:
            messagebox.showwarning("提示", "请先选择输出目录")
            return

        app, name = self.get_word_app()
        if app is None:
            messagebox.showerror("错误", name)
            return

        merge_mode = self.word_merge_var.get()
        if merge_mode:
            temp_dir = tempfile.mkdtemp(prefix="word2pdf_")
            pdf_output_dir = temp_dir
        else:
            pdf_output_dir = self.word_output_dir

        self.word_convert_btn.config(state="disabled")
        self.update_status(f"正在用 {name} 转换...")

        total = len(self.word_files)
        self.word_progress["maximum"] = total
        self.word_progress["value"] = 0

        def on_progress(i, total, path):
            self.word_status_label.config(
                text=f"[{i + 1}/{total}] 正在转换：{os.path.basename(path)}")
            self.word_progress["value"] = i
            self.root.update()

        try:
            success, failed, generated = self.convert_files_to_pdf(
                app, self.word_files, pdf_output_dir, on_progress
            )
        finally:
            try:
                app.Quit()
            except Exception:
                pass

        self.word_progress["value"] = total

        if merge_mode and generated:
            self.word_status_label.config(text="正在合并...")
            self.root.update()

            output = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF", "*.pdf")],
                initialdir=self.word_output_dir,
                initialfile="merged.pdf",
                title="保存合并后的 PDF"
            )
            if output:
                try:
                    writer = PdfWriter()
                    for pdf_path in generated:
                        reader = PdfReader(pdf_path)
                        for page in reader.pages:
                            writer.add_page(page)
                    with open(output, "wb") as f:
                        writer.write(f)

                    for pdf_path in generated:
                        try:
                            os.remove(pdf_path)
                        except Exception:
                            pass
                    try:
                        os.rmdir(temp_dir)
                    except Exception:
                        pass
                except Exception as e:
                    messagebox.showerror("合并失败", str(e))

            # 无论是否取消保存，都清理临时目录，避免泄漏
            for pdf_path in generated:
                try:
                    os.remove(pdf_path)
                except Exception:
                    pass
            try:
                os.rmdir(temp_dir)
            except Exception:
                pass

        self.word_refresh_view()
        self.word_status_label.config(text=f"完成：成功 {success}，失败 {failed}")
        self.word_convert_btn.config(state="normal")

        messagebox.showinfo(
            "完成",
            f"转换完成！\n\n"
            f"成功：{success} 个\n"
            f"失败：{failed} 个"
        )
        self.update_status(f"转换完成：成功 {success}，失败 {failed}")

    # ============================================================
    #                        MD转PDF页
    # ============================================================
    def build_md_tab(self):
        parent = self.tab_md

        top = tk.Frame(parent, bg=COLOR_TOOLBAR)
        top.pack(fill="x", padx=5, pady=(5, 0))

        tk.Label(top, text="输出目录：", bg=COLOR_TOOLBAR,
                 font=("微软雅黑", 10, "bold")).pack(side="left", padx=(10, 5), pady=12)

        self.md_output_entry = tk.Entry(top, width=50, font=("微软雅黑", 10),
                                         relief="flat", bd=1,
                                         highlightthickness=1,
                                         highlightbackground=COLOR_BORDER,
                                         bg=COLOR_ENTRY_BG, fg=COLOR_TEXT,
                                         insertbackground=COLOR_TEXT)
        self.md_output_entry.pack(side="left", padx=5, pady=12, ipady=4)

        tk.Button(top, text="选择目录", command=self.choose_md_output_dir,
                  bg=COLOR_PRIMARY, fg="white", font=("微软雅黑", 10, "bold"),
                  relief="flat", cursor="hand2", padx=15).pack(side="left", padx=5, pady=12)

        btn_frame = tk.Frame(parent, bg=COLOR_BG)
        btn_frame.pack(fill="x", padx=10, pady=8)

        def add_btn(text, cmd, color):
            tk.Button(btn_frame, text=text, command=cmd,
                      bg=color, fg="white", font=("微软雅黑", 10, "bold"),
                      relief="flat", cursor="hand2", padx=15, pady=6).pack(side="left", padx=3)

        add_btn("添加 MD", self.md_add_files, COLOR_PRIMARY)
        add_btn("移除选中", self.md_remove_selected, COLOR_DANGER)
        add_btn("上移", self.md_move_up, COLOR_GRAY)
        add_btn("下移", self.md_move_down, COLOR_GRAY)
        add_btn("清空", self.md_clear, COLOR_GRAY)

        tk.Label(btn_frame, text="（Ctrl 多选 / Shift 连选 / Delete 删除 / 拖动排序）",
                 bg=COLOR_BG, font=("微软雅黑", 8), fg=COLOR_TEXT_MUTED).pack(side="left", padx=15)

        list_frame = tk.Frame(parent, bg=COLOR_SURFACE)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        columns = ("filename", "status")
        self.md_tree = ttk.Treeview(list_frame, columns=columns,
                                     show="headings", selectmode="extended")
        self.md_tree.heading("filename", text="文件名")
        self.md_tree.heading("status", text="状态")

        self.md_tree.column("filename", width=600)
        self.md_tree.column("status", width=200, anchor="center")

        self.md_tree.bind("<Delete>", lambda e: self.md_remove_selected())
        self.md_tree.bind("<ButtonPress-1>", self.md_drag_start)
        self.md_tree.bind("<B1-Motion>", self.md_drag_motion)
        self.md_tree.bind("<ButtonRelease-1>", self.md_drag_drop)

        tree_scroll = ttk.Scrollbar(list_frame, orient="vertical",
                                     command=self.md_tree.yview)
        self.md_tree.configure(yscrollcommand=tree_scroll.set)

        tree_scroll.pack(side="right", fill="y")
        self.md_tree.pack(side="left", fill="both", expand=True)

        bottom = tk.Frame(parent, bg=COLOR_BG)
        bottom.pack(fill="x", padx=10, pady=10)

        self.md_info_label = tk.Label(bottom, text="共 0 个文件",
                                       bg=COLOR_BG, font=("微软雅黑", 11, "bold"),
                                       fg=COLOR_PRIMARY)
        self.md_info_label.pack(side="left")

        tk.Checkbutton(bottom, text="转换后合并为一个 PDF",
                       variable=self.md_merge_var,
                       bg=COLOR_BG, font=("微软雅黑", 10),
                       activebackground=COLOR_BG).pack(side="left", padx=20)

        self.md_convert_btn = tk.Button(
            bottom, text="开始转换", command=self.do_md_to_pdf,
            bg=COLOR_SUCCESS, fg="white", font=("微软雅黑", 12, "bold"),
            relief="flat", cursor="hand2", padx=30, pady=8)
        self.md_convert_btn.pack(side="right")

        progress_frame = tk.Frame(parent, bg=COLOR_BG)
        progress_frame.pack(fill="x", padx=10, pady=(0, 10))

        self.md_status_label = tk.Label(progress_frame, text="就绪",
                                         bg=COLOR_BG, font=("微软雅黑", 9),
                                         fg=COLOR_TEXT, anchor="w")
        self.md_status_label.pack(fill="x")

        self.md_progress = ttk.Progressbar(progress_frame, mode="determinate",
                                            length=400)
        self.md_progress.pack(fill="x", pady=(2, 0))

    def md_drag_start(self, event):
        item = self.md_tree.identify_row(event.y)
        if item:
            self.md_drag_item = item

    def md_drag_motion(self, event):
        if not self.md_drag_item:
            return
        target = self.md_tree.identify_row(event.y)
        if target and target != self.md_drag_item:
            self.md_tree.selection_set(self.md_drag_item)

    def md_drag_drop(self, event):
        if not self.md_drag_item:
            return
        target = self.md_tree.identify_row(event.y)
        if target and target != self.md_drag_item:
            src_idx = int(self.md_tree.index(self.md_drag_item))
            tgt_idx = int(self.md_tree.index(target))
            item = self.md_files.pop(src_idx)
            # pop 后索引前移：向下拖动时目标位置需减一
            insert_idx = tgt_idx - 1 if src_idx < tgt_idx else tgt_idx
            self.md_files.insert(insert_idx, item)
            self.md_refresh_view()
            self.md_tree.selection_set(self.md_tree.get_children()[insert_idx])
        self.md_drag_item = None

    def choose_md_output_dir(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.md_output_dir = path
            self.md_output_entry.delete(0, tk.END)
            self.md_output_entry.insert(0, path)

    def md_add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择 Markdown 文件（可多选）",
            filetypes=[("Markdown", "*.md *.markdown"), ("所有文件", "*.*")]
        )
        for p in paths:
            ext = os.path.splitext(p)[1].lower()
            if ext in (".md", ".markdown"):
                self.md_files.append([p, "待转换"])
        self.md_refresh_view()

    def md_remove_selected(self):
        sel = self.md_tree.selection()
        if not sel:
            return
        indices = [int(self.md_tree.index(i)) for i in sel]
        for i in sorted(indices, reverse=True):
            del self.md_files[i]
        self.md_refresh_view()

    def md_move_up(self):
        sel = self.md_tree.selection()
        if not sel:
            return
        i = int(self.md_tree.index(sel[0]))
        if i == 0:
            return
        self.md_files[i], self.md_files[i - 1] = \
            self.md_files[i - 1], self.md_files[i]
        self.md_refresh_view()
        self.md_tree.selection_set(self.md_tree.get_children()[i - 1])

    def md_move_down(self):
        sel = self.md_tree.selection()
        if not sel:
            return
        i = int(self.md_tree.index(sel[0]))
        if i == len(self.md_files) - 1:
            return
        self.md_files[i], self.md_files[i + 1] = \
            self.md_files[i + 1], self.md_files[i]
        self.md_refresh_view()
        self.md_tree.selection_set(self.md_tree.get_children()[i + 1])

    def md_clear(self):
        self.md_files = []
        self.md_refresh_view()

    def md_refresh_view(self):
        for item in self.md_tree.get_children():
            self.md_tree.delete(item)
        for path, status in self.md_files:
            self.md_tree.insert("", "end",
                                 values=(os.path.basename(path), status))
        self.md_info_label.config(text=f"共 {len(self.md_files)} 个文件")

    def do_md_to_pdf(self):
        if not self.md_files:
            messagebox.showwarning("提示", "请先添加 MD 文件")
            return
        if not self.md_output_dir:
            messagebox.showwarning("提示", "请先选择输出目录")
            return

        app, name = self.get_word_app()
        if app is None:
            messagebox.showerror("错误", name)
            return

        merge_mode = self.md_merge_var.get()
        if merge_mode:
            temp_dir = tempfile.mkdtemp(prefix="md2pdf_")
            pdf_output_dir = temp_dir
        else:
            pdf_output_dir = self.md_output_dir

        self.md_convert_btn.config(state="disabled")
        self.update_status(f"正在用 {name} 转换...")

        total = len(self.md_files)
        self.md_progress["maximum"] = total
        self.md_progress["value"] = 0

        success = 0
        failed = 0
        generated = []

        docx_temp_dir = tempfile.mkdtemp(prefix="md2docx_")

        for i, item in enumerate(self.md_files):
            md_path, _ = item
            base = os.path.splitext(os.path.basename(md_path))[0]
            docx_path = os.path.join(docx_temp_dir, f"{base}.docx")

            self.md_status_label.config(
                text=f"[{i + 1}/{total}] 正在转换：{os.path.basename(md_path)}")
            self.md_progress["value"] = i
            self.root.update()

            try:
                self.md_to_docx(md_path, docx_path)

                app.Visible = False
                try:
                    app.DisplayAlerts = 0
                except Exception:
                    pass

                pdf_path = os.path.join(pdf_output_dir, f"{base}.pdf")
                counter = 1
                while os.path.exists(pdf_path):
                    pdf_path = os.path.join(pdf_output_dir, f"{base}_{counter}.pdf")
                    counter += 1

                doc = app.Documents.Open(os.path.abspath(docx_path))
                doc.SaveAs(os.path.abspath(pdf_path), FileFormat=17)
                doc.Close()

                item[1] = "✅ 成功"
                success += 1
                generated.append(pdf_path)
            except Exception as e:
                import traceback
                err_msg = traceback.format_exc()
                messagebox.showerror("MD 转换失败",
                                     f"文件：{os.path.basename(md_path)}\n\n{err_msg}")
                item[1] = "❌ 失败"
                failed += 1

            self.md_refresh_view()
            self.md_progress["value"] = i + 1
            self.root.update()

        try:
            app.Quit()
        except Exception:
            pass

        try:
            for f in os.listdir(docx_temp_dir):
                try:
                    os.remove(os.path.join(docx_temp_dir, f))
                except Exception:
                    pass
            os.rmdir(docx_temp_dir)
        except Exception:
            pass

        if merge_mode and generated:
            self.md_status_label.config(text="正在合并...")
            self.root.update()

            output = filedialog.asksaveasfilename(
                defaultextension=".pdf",
                filetypes=[("PDF", "*.pdf")],
                initialdir=self.md_output_dir,
                initialfile="merged.pdf",
                title="保存合并后的 PDF"
            )
            if output:
                try:
                    writer = PdfWriter()
                    for pdf_path in generated:
                        reader = PdfReader(pdf_path)
                        for page in reader.pages:
                            writer.add_page(page)
                    with open(output, "wb") as f:
                        writer.write(f)

                    for pdf_path in generated:
                        try:
                            os.remove(pdf_path)
                        except Exception:
                            pass
                    try:
                        os.rmdir(temp_dir)
                    except Exception:
                        pass
                except Exception as e:
                    messagebox.showerror("合并失败", str(e))

            # 无论是否取消保存，都清理临时目录
            for pdf_path in generated:
                try:
                    os.remove(pdf_path)
                except Exception:
                    pass
            try:
                os.rmdir(temp_dir)
            except Exception:
                pass

        self.md_refresh_view()
        self.md_status_label.config(text=f"完成：成功 {success}，失败 {failed}")
        self.md_convert_btn.config(state="normal")

        messagebox.showinfo(
            "完成",
            f"转换完成！\n\n"
            f"成功：{success} 个\n"
            f"失败：{failed} 个"
        )
        self.update_status(f"转换完成：成功 {success}，失败 {failed}")

    # ============================================================
    #                        MD转Word页
    # ============================================================
    def build_mdw_tab(self):
        parent = self.tab_mdw

        top = tk.Frame(parent, bg=COLOR_TOOLBAR)
        top.pack(fill="x", padx=5, pady=(5, 0))

        tk.Label(top, text="输出目录：", bg=COLOR_TOOLBAR,
                 font=("微软雅黑", 10, "bold")).pack(side="left", padx=(10, 5), pady=12)

        self.mdw_output_entry = tk.Entry(top, width=50, font=("微软雅黑", 10),
                                          relief="flat", bd=1,
                                          highlightthickness=1,
                                          highlightbackground=COLOR_BORDER,
                                          bg=COLOR_ENTRY_BG, fg=COLOR_TEXT,
                                          insertbackground=COLOR_TEXT)
        self.mdw_output_entry.pack(side="left", padx=5, pady=12, ipady=4)

        tk.Button(top, text="选择目录", command=self.choose_mdw_output_dir,
                  bg=COLOR_PRIMARY, fg="white", font=("微软雅黑", 10, "bold"),
                  relief="flat", cursor="hand2", padx=15).pack(side="left", padx=5, pady=12)

        btn_frame = tk.Frame(parent, bg=COLOR_BG)
        btn_frame.pack(fill="x", padx=10, pady=8)

        def add_btn(text, cmd, color):
            tk.Button(btn_frame, text=text, command=cmd,
                      bg=color, fg="white", font=("微软雅黑", 10, "bold"),
                      relief="flat", cursor="hand2", padx=15, pady=6).pack(side="left", padx=3)

        add_btn("添加 MD", self.mdw_add_files, COLOR_PRIMARY)
        add_btn("移除选中", self.mdw_remove_selected, COLOR_DANGER)
        add_btn("上移", self.mdw_move_up, COLOR_GRAY)
        add_btn("下移", self.mdw_move_down, COLOR_GRAY)
        add_btn("清空", self.mdw_clear, COLOR_GRAY)

        tk.Label(btn_frame, text="（Ctrl 多选 / Shift 连选 / Delete 删除 / 拖动排序）",
                 bg=COLOR_BG, font=("微软雅黑", 8), fg=COLOR_TEXT_MUTED).pack(side="left", padx=15)

        list_frame = tk.Frame(parent, bg=COLOR_SURFACE)
        list_frame.pack(fill="both", expand=True, padx=10, pady=5)

        columns = ("filename", "status")
        self.mdw_tree = ttk.Treeview(list_frame, columns=columns,
                                      show="headings", selectmode="extended")
        self.mdw_tree.heading("filename", text="文件名")
        self.mdw_tree.heading("status", text="状态")

        self.mdw_tree.column("filename", width=600)
        self.mdw_tree.column("status", width=200, anchor="center")

        self.mdw_tree.bind("<Delete>", lambda e: self.mdw_remove_selected())
        self.mdw_tree.bind("<ButtonPress-1>", self.mdw_drag_start)
        self.mdw_tree.bind("<B1-Motion>", self.mdw_drag_motion)
        self.mdw_tree.bind("<ButtonRelease-1>", self.mdw_drag_drop)

        tree_scroll = ttk.Scrollbar(list_frame, orient="vertical",
                                     command=self.mdw_tree.yview)
        self.mdw_tree.configure(yscrollcommand=tree_scroll.set)

        tree_scroll.pack(side="right", fill="y")
        self.mdw_tree.pack(side="left", fill="both", expand=True)

        bottom = tk.Frame(parent, bg=COLOR_BG)
        bottom.pack(fill="x", padx=10, pady=10)

        self.mdw_info_label = tk.Label(bottom, text="共 0 个文件",
                                        bg=COLOR_BG, font=("微软雅黑", 11, "bold"),
                                        fg=COLOR_PRIMARY)
        self.mdw_info_label.pack(side="left")

        self.mdw_convert_btn = tk.Button(
            bottom, text="开始转换", command=self.do_md_to_word,
            bg=COLOR_SUCCESS, fg="white", font=("微软雅黑", 12, "bold"),
            relief="flat", cursor="hand2", padx=30, pady=8)
        self.mdw_convert_btn.pack(side="right")

        progress_frame = tk.Frame(parent, bg=COLOR_BG)
        progress_frame.pack(fill="x", padx=10, pady=(0, 10))

        self.mdw_status_label = tk.Label(progress_frame, text="就绪",
                                          bg=COLOR_BG, font=("微软雅黑", 9),
                                          fg=COLOR_TEXT, anchor="w")
        self.mdw_status_label.pack(fill="x")

        self.mdw_progress = ttk.Progressbar(progress_frame, mode="determinate",
                                             length=400)
        self.mdw_progress.pack(fill="x", pady=(2, 0))

    def mdw_drag_start(self, event):
        item = self.mdw_tree.identify_row(event.y)
        if item:
            self.mdw_drag_item = item

    def mdw_drag_motion(self, event):
        if not self.mdw_drag_item:
            return
        target = self.mdw_tree.identify_row(event.y)
        if target and target != self.mdw_drag_item:
            self.mdw_tree.selection_set(self.mdw_drag_item)

    def mdw_drag_drop(self, event):
        if not self.mdw_drag_item:
            return
        target = self.mdw_tree.identify_row(event.y)
        if target and target != self.mdw_drag_item:
            src_idx = int(self.mdw_tree.index(self.mdw_drag_item))
            tgt_idx = int(self.mdw_tree.index(target))
            item = self.mdw_files.pop(src_idx)
            # pop 后索引前移：向下拖动时目标位置需减一
            insert_idx = tgt_idx - 1 if src_idx < tgt_idx else tgt_idx
            self.mdw_files.insert(insert_idx, item)
            self.mdw_refresh_view()
            self.mdw_tree.selection_set(self.mdw_tree.get_children()[insert_idx])
        self.mdw_drag_item = None

    def choose_mdw_output_dir(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.mdw_output_dir = path
            self.mdw_output_entry.delete(0, tk.END)
            self.mdw_output_entry.insert(0, path)

    def mdw_add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择 Markdown 文件（可多选）",
            filetypes=[("Markdown", "*.md *.markdown"), ("所有文件", "*.*")]
        )
        for p in paths:
            ext = os.path.splitext(p)[1].lower()
            if ext in (".md", ".markdown"):
                self.mdw_files.append([p, "待转换"])
        self.mdw_refresh_view()

    def mdw_remove_selected(self):
        sel = self.mdw_tree.selection()
        if not sel:
            return
        indices = [int(self.mdw_tree.index(i)) for i in sel]
        for i in sorted(indices, reverse=True):
            del self.mdw_files[i]
        self.mdw_refresh_view()

    def mdw_move_up(self):
        sel = self.mdw_tree.selection()
        if not sel:
            return
        i = int(self.mdw_tree.index(sel[0]))
        if i == 0:
            return
        self.mdw_files[i], self.mdw_files[i - 1] = \
            self.mdw_files[i - 1], self.mdw_files[i]
        self.mdw_refresh_view()
        self.mdw_tree.selection_set(self.mdw_tree.get_children()[i - 1])

    def mdw_move_down(self):
        sel = self.mdw_tree.selection()
        if not sel:
            return
        i = int(self.mdw_tree.index(sel[0]))
        if i == len(self.mdw_files) - 1:
            return
        self.mdw_files[i], self.mdw_files[i + 1] = \
            self.mdw_files[i + 1], self.mdw_files[i]
        self.mdw_refresh_view()
        self.mdw_tree.selection_set(self.mdw_tree.get_children()[i + 1])

    def mdw_clear(self):
        self.mdw_files = []
        self.mdw_refresh_view()

    def mdw_refresh_view(self):
        for item in self.mdw_tree.get_children():
            self.mdw_tree.delete(item)
        for path, status in self.mdw_files:
            self.mdw_tree.insert("", "end",
                                  values=(os.path.basename(path), status))
        self.mdw_info_label.config(text=f"共 {len(self.mdw_files)} 个文件")

    def do_md_to_word(self):
        if not self.mdw_files:
            messagebox.showwarning("提示", "请先添加 MD 文件")
            return
        if not self.mdw_output_dir:
            messagebox.showwarning("提示", "请先选择输出目录")
            return

        self.mdw_convert_btn.config(state="disabled")
        self.update_status("正在转换 MD 到 Word...")

        total = len(self.mdw_files)
        self.mdw_progress["maximum"] = total
        self.mdw_progress["value"] = 0

        success = 0
        failed = 0

        for i, item in enumerate(self.mdw_files):
            md_path, _ = item
            base = os.path.splitext(os.path.basename(md_path))[0]

            self.mdw_status_label.config(
                text=f"[{i + 1}/{total}] 正在转换：{os.path.basename(md_path)}")
            self.mdw_progress["value"] = i
            self.root.update()

            docx_path = os.path.join(self.mdw_output_dir, f"{base}.docx")
            counter = 1
            while os.path.exists(docx_path):
                docx_path = os.path.join(self.mdw_output_dir, f"{base}_{counter}.docx")
                counter += 1

            try:
                self.md_to_docx(md_path, docx_path)
                item[1] = "✅ 成功"
                success += 1
            except Exception as e:
                import traceback
                err_msg = traceback.format_exc()
                messagebox.showerror("MD 转换失败",
                                     f"文件：{os.path.basename(md_path)}\n\n{err_msg}")
                item[1] = "❌ 失败"
                failed += 1

            self.mdw_refresh_view()
            self.mdw_progress["value"] = i + 1
            self.root.update()

        self.mdw_refresh_view()
        self.mdw_status_label.config(text=f"完成：成功 {success}，失败 {failed}")
        self.mdw_convert_btn.config(state="normal")

        messagebox.showinfo(
            "完成",
            f"转换完成！\n\n"
            f"成功：{success} 个\n"
            f"失败：{failed} 个\n"
            f"输出目录：{self.mdw_output_dir}"
        )
        self.update_status(f"转换完成：成功 {success}，失败 {failed}")

    # ========== MD → DOCX 核心 ==========
    def md_to_docx(self, md_path, docx_path):
        """解析 Markdown，生成带样式的 Word 文档"""
        import markdown
        from docx import Document
        from docx.shared import Pt, RGBColor
        from docx.oxml.ns import qn

        # 编码回退：utf-8-sig（带 BOM）→ utf-8 → gb18030（覆盖 GBK/GB2312）
        md_text = None
        last_error = None
        for enc in ("utf-8-sig", "utf-8", "gb18030"):
            try:
                with open(md_path, "r", encoding=enc) as f:
                    md_text = f.read()
                break
            except UnicodeDecodeError as e:
                last_error = e
        if md_text is None:
            raise UnicodeDecodeError(
                "unknown", b"", 0, 1,
                f"无法识别文件编码 (utf-8/gb18030): {last_error}")

        html = markdown.markdown(
            md_text,
            extensions=["tables", "fenced_code", "sane_lists"])

        doc = Document()

        normal = doc.styles["Normal"]
        normal.font.name = "微软雅黑"
        normal.font.size = Pt(11)
        normal.font.color.rgb = RGBColor(0x2c, 0x3e, 0x50)
        normal.paragraph_format.line_spacing = 1.5
        normal.paragraph_format.space_after = Pt(6)
        normal.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

        h1 = doc.styles["Heading 1"]
        h1.font.name = "微软雅黑"
        h1.font.size = Pt(22)
        h1.font.bold = True
        h1.font.color.rgb = RGBColor(0x1a, 0x25, 0x2f)
        h1.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

        h2 = doc.styles["Heading 2"]
        h2.font.name = "微软雅黑"
        h2.font.size = Pt(18)
        h2.font.bold = True
        h2.font.color.rgb = RGBColor(0x2c, 0x3e, 0x50)
        h2.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

        h3 = doc.styles["Heading 3"]
        h3.font.name = "微软雅黑"
        h3.font.size = Pt(15)
        h3.font.bold = True
        h3.font.color.rgb = RGBColor(0x34, 0x49, 0x5e)
        h3.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

        parser = _HtmlToDocxParser(doc)
        parser.feed(html)
        parser.close()

        doc.save(docx_path)

    # ============================================================
    #                      创建 MD 页
    # ============================================================
    def build_cmd_tab(self):
        parent = self.tab_cmd

        top = tk.Frame(parent, bg=COLOR_TOOLBAR)
        top.pack(fill="x", padx=PAD_XS, pady=(PAD_XS, 0))
        tk.Label(top, text="输出目录：", font=FONT_BUTTON,
                 bg=COLOR_TOOLBAR, fg=COLOR_TEXT).pack(
            side="left", padx=(PAD_MD, 4), pady=PAD_MD)
        self.cmd_output_entry = tk.Entry(top, width=52, font=FONT_BODY,
                                         relief="flat", bd=1,
                                         highlightthickness=1,
                                         highlightbackground=COLOR_BORDER,
                                         bg=COLOR_ENTRY_BG, fg=COLOR_TEXT,
                                         insertbackground=COLOR_TEXT)
        self.cmd_output_entry.pack(side="left", padx=PAD_XS, pady=PAD_MD, ipady=4)
        self.make_button(top, "选择目录", self.choose_cmd_output_dir,
                         COLOR_PRIMARY).pack(side="left", padx=PAD_XS, pady=PAD_MD)

        btn_frame = tk.Frame(parent, bg=COLOR_BG)
        btn_frame.pack(fill="x", padx=PAD_MD, pady=PAD_SM)
        self.make_button(btn_frame, "添加文件", self.cmd_add_files,
                         COLOR_PRIMARY).pack(side="left", padx=PAD_XS)
        self.make_button(btn_frame, "移除选中", self.cmd_remove_selected,
                         COLOR_DANGER, filled=False).pack(side="left", padx=PAD_XS)
        self.make_button(btn_frame, "上移", self.cmd_move_up,
                         COLOR_GRAY, filled=False).pack(side="left", padx=PAD_XS)
        self.make_button(btn_frame, "下移", self.cmd_move_down,
                         COLOR_GRAY, filled=False).pack(side="left", padx=PAD_XS)
        self.make_button(btn_frame, "清空", self.cmd_clear,
                         COLOR_GRAY, filled=False).pack(side="left", padx=PAD_XS)
        tk.Checkbutton(btn_frame, text="合并为一个 MD", variable=self.cmd_merge_var,
                       bg=COLOR_BG, font=FONT_BODY, fg=COLOR_TEXT,
                       activebackground=COLOR_BG).pack(side="left", padx=PAD_MD)
        tk.Checkbutton(btn_frame, text="扫描件自动 OCR", variable=self.cmd_auto_ocr_var,
                       bg=COLOR_BG, font=FONT_BODY, fg=COLOR_SUCCESS,
                       activebackground=COLOR_BG).pack(side="left", padx=PAD_MD)
        tk.Label(btn_frame,
                 text="支持 TXT / MD / HTML / Word / Excel / PPT / PDF / CSV",
                 font=FONT_SMALL, bg=COLOR_BG,
                 fg=COLOR_TEXT_MUTED).pack(side="left", padx=PAD_MD)

        list_frame = tk.Frame(parent, bg=COLOR_SURFACE)
        list_frame.pack(fill="both", expand=True, padx=PAD_MD, pady=PAD_XS)
        self.cmd_tree = ttk.Treeview(
            list_frame, columns=("name", "type", "status"),
            show="headings", selectmode="extended")
        self.cmd_tree.heading("name", text="文件名")
        self.cmd_tree.heading("type", text="格式")
        self.cmd_tree.heading("status", text="状态")
        self.cmd_tree.column("name", width=520)
        self.cmd_tree.column("type", width=90, anchor="center")
        self.cmd_tree.column("status", width=130, anchor="center")
        scroll = ttk.Scrollbar(list_frame, orient="vertical",
                               command=self.cmd_tree.yview)
        self.cmd_tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.cmd_tree.pack(side="left", fill="both", expand=True)
        self.cmd_tree.bind("<Delete>", lambda e: self.cmd_remove_selected())
        self.cmd_tree.bind("<ButtonPress-1>", self.cmd_drag_start)
        self.cmd_tree.bind("<B1-Motion>", self.cmd_drag_motion)
        self.cmd_tree.bind("<ButtonRelease-1>", self.cmd_drag_drop)

        bottom = tk.Frame(parent, bg=COLOR_BG)
        bottom.pack(fill="x", padx=PAD_MD, pady=PAD_SM)
        self.cmd_info_label = tk.Label(bottom, text="共 0 个文件",
                                       font=FONT_BUTTON, bg=COLOR_BG,
                                       fg=COLOR_PRIMARY)
        self.cmd_info_label.pack(side="left")
        self.cmd_convert_btn = self.make_button(
            bottom, "开始转换", self.do_cmd_convert, COLOR_SUCCESS, padx=24)
        self.cmd_convert_btn.pack(side="right")

        prog = tk.Frame(parent, bg=COLOR_BG)
        prog.pack(fill="x", padx=PAD_MD, pady=(0, PAD_SM))
        self.cmd_status_label = tk.Label(prog, text="就绪", font=FONT_SMALL,
                                         bg=COLOR_BG, fg=COLOR_TEXT_MUTED,
                                         anchor="w")
        self.cmd_status_label.pack(fill="x")
        self.cmd_progress = ttk.Progressbar(prog, mode="determinate", length=400)
        self.cmd_progress.pack(fill="x", pady=(2, 0))

    def cmd_refresh_view(self):
        for item in self.cmd_tree.get_children():
            self.cmd_tree.delete(item)
        for path, status in self.cmd_files:
            ext = os.path.splitext(path)[1].lower().lstrip(".") or "?"
            self.cmd_tree.insert("", "end",
                                 values=(os.path.basename(path), ext.upper(), status))
        self.cmd_info_label.config(text=f"共 {len(self.cmd_files)} 个文件")

    def choose_cmd_output_dir(self):
        path = filedialog.askdirectory(title="选择输出目录")
        if path:
            self.cmd_output_dir = path
            self.cmd_output_entry.delete(0, tk.END)
            self.cmd_output_entry.insert(0, path)

    def cmd_add_files(self):
        exts = " ".join("*" + e for e in sorted(_ToMarkdownConverter.SUPPORTED))
        paths = filedialog.askopenfilenames(
            title="选择要转换为 Markdown 的文件（可多选）",
            filetypes=[("支持的文档格式", exts), ("所有文件", "*.*")])
        added = 0
        for p in paths:
            ext = os.path.splitext(p)[1].lower()
            if ext in _ToMarkdownConverter.SUPPORTED:
                self.cmd_files.append([p, "待转换"])
                added += 1
        if added:
            self.cmd_refresh_view()
            self.update_status(f"已添加 {added} 个文件")

    def cmd_remove_selected(self):
        sel = self.cmd_tree.selection()
        if not sel:
            return
        for i in sorted((int(self.cmd_tree.index(s)) for s in sel), reverse=True):
            del self.cmd_files[i]
        self.cmd_refresh_view()

    def cmd_move_up(self):
        sel = self.cmd_tree.selection()
        if not sel:
            return
        i = int(self.cmd_tree.index(sel[0]))
        if i > 0:
            self.cmd_files[i], self.cmd_files[i - 1] = self.cmd_files[i - 1], self.cmd_files[i]
            self.cmd_refresh_view()
            self.cmd_tree.selection_set(self.cmd_tree.get_children()[i - 1])

    def cmd_move_down(self):
        sel = self.cmd_tree.selection()
        if not sel:
            return
        i = int(self.cmd_tree.index(sel[0]))
        if i < len(self.cmd_files) - 1:
            self.cmd_files[i], self.cmd_files[i + 1] = self.cmd_files[i + 1], self.cmd_files[i]
            self.cmd_refresh_view()
            self.cmd_tree.selection_set(self.cmd_tree.get_children()[i + 1])

    def cmd_clear(self):
        self.cmd_files = []
        self.cmd_refresh_view()

    def cmd_drag_start(self, event):
        self.cmd_drag_item = self.cmd_tree.identify_row(event.y)

    def cmd_drag_motion(self, event):
        if self.cmd_drag_item:
            target = self.cmd_tree.identify_row(event.y)
            if target and target != self.cmd_drag_item:
                self.cmd_tree.selection_set(self.cmd_drag_item)

    def cmd_drag_drop(self, event):
        if not getattr(self, "cmd_drag_item", None):
            return
        target = self.cmd_tree.identify_row(event.y)
        if target and target != self.cmd_drag_item:
            src = int(self.cmd_tree.index(self.cmd_drag_item))
            tgt = int(self.cmd_tree.index(target))
            item = self.cmd_files.pop(src)
            idx = tgt - 1 if src < tgt else tgt
            self.cmd_files.insert(idx, item)
            self.cmd_refresh_view()
            self.cmd_tree.selection_set(self.cmd_tree.get_children()[idx])
        self.cmd_drag_item = None

    def do_cmd_convert(self):
        if not self.cmd_files:
            messagebox.showwarning("提示", "请先添加文件")
            return
        if not self.cmd_output_dir:
            messagebox.showwarning("提示", "请先选择输出目录")
            return

        merge = self.cmd_merge_var.get()
        auto_ocr = self.cmd_auto_ocr_var.get()

        # 若开启自动 OCR，先确认引擎可用（只初始化一次，复用）
        ocr_cb = None
        if auto_ocr:
            try:
                if self.ocr_backend is None:
                    self.ocr_backend = _OCRBackend()
                self.ocr_backend._ensure()  # 提前加载模型，失败立即提示
                ocr_cb = self._ocr_page_to_markdown
            except Exception as e:
                if not messagebox.askyesno(
                        "OCR 引擎不可用",
                        f"自动 OCR 初始化失败：{e}\n\n"
                        f"是否继续转换？（扫描页将只有占位注释，无文字）"):
                    return
                auto_ocr = False

        if merge:
            output = filedialog.asksaveasfilename(
                defaultextension=".md", filetypes=[("Markdown", "*.md")],
                initialdir=self.cmd_output_dir, initialfile="merged.md",
                title="保存合并后的 Markdown")
            if not output:
                return
        else:
            output = None

        self.cmd_convert_btn.config(state="disabled")
        total = len(self.cmd_files)
        self.cmd_progress["maximum"] = total
        self.cmd_progress["value"] = 0
        success = failed = 0
        collected = []

        for i, item in enumerate(self.cmd_files):
            path = item[0]
            base = os.path.splitext(os.path.basename(path))[0]
            # 输出名保留原扩展名（s.docx.md），避免不同格式同名文件互相覆盖
            stem = os.path.basename(path) + ".md"
            self.cmd_status_label.config(
                text=f"[{i + 1}/{total}] 正在转换：{os.path.basename(path)}")
            self.cmd_progress["value"] = i
            self.root.update()
            try:
                # PDF 传 OCR 回调：扫描页自动识别（非 PDF 会忽略该参数）
                md = _ToMarkdownConverter.convert(path, ocr_page_func=ocr_cb)
                header = f"# {base}\n\n" if merge else ""
                collected.append(header + md.strip() + "\n")
                if not merge:
                    out_path = os.path.join(self.cmd_output_dir, stem)
                    n = 1
                    while os.path.exists(out_path):
                        out_path = os.path.join(
                            self.cmd_output_dir,
                            os.path.splitext(stem)[0] + f"_{n}.md")
                        n += 1
                    with open(out_path, "w", encoding="utf-8") as f:
                        f.write(md.strip() + "\n")
                item[1] = "✅ 成功"
                success += 1
            except Exception as e:
                item[1] = "❌ 失败"
                failed += 1
                self.cmd_status_label.config(
                    text=f"失败：{os.path.basename(path)} — {e}")
            self.cmd_progress["value"] = i + 1
            self.cmd_refresh_view()
            self.root.update()

        if merge and collected:
            try:
                with open(output, "w", encoding="utf-8") as f:
                    f.write("\n\n---\n\n".join(collected))
            except Exception as e:
                messagebox.showerror("错误", str(e))

        self.cmd_progress["value"] = total
        self.cmd_status_label.config(text=f"完成：成功 {success}，失败 {failed}")
        self.cmd_convert_btn.config(state="normal")
        self.update_status(f"创建 MD 完成：成功 {success}，失败 {failed}")
        messagebox.showinfo("完成", f"转换完成！\n\n成功：{success} 个\n失败：{failed} 个")

    # ============================================================
    #                        OCR 页
    # ============================================================
    def build_ocr_tab(self):
        parent = self.tab_ocr

        # 顶部工具栏
        toolbar = tk.Frame(parent, bg=COLOR_TOOLBAR, height=56)
        toolbar.pack(fill="x", padx=PAD_XS, pady=(PAD_XS, 0))
        toolbar.pack_propagate(False)

        self.make_button(toolbar, "添加图片/PDF", self.ocr_add_files,
                         COLOR_PRIMARY).pack(side="left", padx=PAD_XS, pady=12)
        self.make_button(toolbar, "移除", self.ocr_remove_selected,
                         COLOR_DANGER, filled=False).pack(side="left", padx=PAD_XS)
        self.make_button(toolbar, "清空", self.ocr_clear,
                         COLOR_GRAY, filled=False).pack(side="left", padx=PAD_XS)

        tk.Label(toolbar, text="引擎：RapidOCR（本地离线）",
                 font=FONT_SMALL, bg=COLOR_TOOLBAR,
                 fg=COLOR_TEXT_MUTED).pack(side="left", padx=PAD_MD)

        self.ocr_start_btn = self.make_button(
            toolbar, "开始识别", self.ocr_start, COLOR_SUCCESS, padx=18)
        self.ocr_start_btn.pack(side="right", padx=PAD_XS, pady=12)

        # 主体：左文件列表 / 右结果
        body = tk.PanedWindow(parent, orient="horizontal",
                              bg=COLOR_BG, sashwidth=6, sashrelief="flat", bd=0)
        body.pack(fill="both", expand=True, padx=PAD_XS, pady=PAD_XS)

        left = tk.Frame(body, bg=COLOR_BG, width=260)
        body.add(left, minsize=180, width=260)
        tk.Label(left, text="文件列表", font=FONT_BUTTON,
                 bg=COLOR_BG, fg=COLOR_TEXT).pack(anchor="w", padx=PAD_SM, pady=(PAD_SM, PAD_XS))

        list_frame = tk.Frame(left, bg=COLOR_SURFACE)
        list_frame.pack(fill="both", expand=True, padx=PAD_SM, pady=PAD_XS)
        self.ocr_tree = ttk.Treeview(
            list_frame, columns=("name", "status"), show="headings",
            selectmode="extended")
        self.ocr_tree.heading("name", text="文件名")
        self.ocr_tree.heading("status", text="状态")
        self.ocr_tree.column("name", width=180)
        self.ocr_tree.column("status", width=90, anchor="center")
        scroll = ttk.Scrollbar(list_frame, orient="vertical",
                               command=self.ocr_tree.yview)
        self.ocr_tree.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right", fill="y")
        self.ocr_tree.pack(side="left", fill="both", expand=True)
        self.ocr_tree.bind("<Delete>", lambda e: self.ocr_remove_selected())

        right = tk.Frame(body, bg=COLOR_SURFACE)
        body.add(right, minsize=360)
        head = tk.Frame(right, bg=COLOR_SURFACE)
        head.pack(fill="x", padx=PAD_MD, pady=(PAD_MD, PAD_XS))
        tk.Label(head, text="识别结果（可直接编辑）", font=FONT_BUTTON,
                 bg=COLOR_SURFACE, fg=COLOR_TEXT).pack(side="left")
        tk.Label(head, text="低置信度会高亮", font=FONT_SMALL,
                 bg=COLOR_SURFACE, fg=COLOR_TEXT_MUTED).pack(side="right")

        text_frame = tk.Frame(right, bg=COLOR_SURFACE)
        text_frame.pack(fill="both", expand=True, padx=PAD_MD, pady=PAD_XS)
        self.ocr_text = tk.Text(
            text_frame, font=FONT_BODY, wrap="word", relief="flat", bd=1,
            bg=COLOR_INPUT_BG, fg=COLOR_TEXT, padx=10, pady=8,
            highlightthickness=1, highlightbackground=COLOR_BORDER)
        text_scroll = ttk.Scrollbar(text_frame, orient="vertical",
                                    command=self.ocr_text.yview)
        self.ocr_text.configure(yscrollcommand=text_scroll.set)
        text_scroll.pack(side="right", fill="y")
        self.ocr_text.pack(side="left", fill="both", expand=True)
        self.ocr_text.tag_configure("low", background="#5c4813", foreground=COLOR_TEXT_HIGHLIGHT)
        self.ocr_text.tag_configure("page", foreground=COLOR_PRIMARY,
                                    font=FONT_BUTTON)
        self.ocr_text.tag_configure("table", foreground=COLOR_SUCCESS,
                                    font=FONT_BUTTON)

        # 导出工具栏
        export_bar = tk.Frame(right, bg=COLOR_SURFACE)
        export_bar.pack(fill="x", padx=PAD_MD, pady=(PAD_XS, PAD_MD))
        self.make_button(export_bar, "格式对比", self.ocr_compare_layout,
                         COLOR_WARNING, filled=False).pack(side="left", padx=PAD_XS)
        self.make_button(export_bar, "导出 TXT", self.ocr_export_txt,
                         COLOR_PRIMARY, filled=False).pack(side="left", padx=PAD_XS)
        self.make_button(export_bar, "导出 MD", self.ocr_export_md,
                         COLOR_PRIMARY, filled=False).pack(side="left", padx=PAD_XS)
        self.make_button(export_bar, "导出 Word", self.ocr_export_docx,
                         COLOR_PRIMARY, filled=False).pack(side="left", padx=PAD_XS)
        self.make_button(export_bar, "可搜索 PDF", self.ocr_export_pdf,
                         COLOR_SUCCESS, filled=False).pack(side="left", padx=PAD_XS)

        # 底部进度
        bottom = tk.Frame(parent, bg=COLOR_BG)
        bottom.pack(fill="x", padx=PAD_MD, pady=(0, PAD_SM))
        self.ocr_status_label = tk.Label(bottom, text="就绪", font=FONT_SMALL,
                                         bg=COLOR_BG, fg=COLOR_TEXT_MUTED, anchor="w")
        self.ocr_status_label.pack(fill="x")
        self.ocr_progress = ttk.Progressbar(bottom, mode="determinate", length=400)
        self.ocr_progress.pack(fill="x", pady=(2, 0))

    def ocr_refresh_view(self):
        for item in self.ocr_tree.get_children():
            self.ocr_tree.delete(item)
        for path, status, _ in self.ocr_files:
            self.ocr_tree.insert("", "end",
                                 values=(os.path.basename(path), status))

    def ocr_add_files(self):
        paths = filedialog.askopenfilenames(
            title="选择图片或扫描 PDF（可多选）",
            filetypes=[("图片和 PDF",
                        "*.png *.jpg *.jpeg *.bmp *.tif *.tiff *.gif *.webp *.pdf"),
                       ("所有文件", "*.*")])
        added = 0
        for p in paths:
            ext = os.path.splitext(p)[1].lower()
            if ext in (".png", ".jpg", ".jpeg", ".bmp", ".tif",
                       ".tiff", ".gif", ".webp", ".pdf"):
                self.ocr_files.append([p, "待识别", None])
                added += 1
        if added:
            self.ocr_refresh_view()
            self.update_status(f"已添加 {added} 个文件到 OCR 队列")

    def ocr_remove_selected(self):
        sel = self.ocr_tree.selection()
        if not sel:
            return
        indices = [int(self.ocr_tree.index(i)) for i in sel]
        for i in sorted(indices, reverse=True):
            del self.ocr_files[i]
        self.ocr_refresh_view()

    def ocr_clear(self):
        self.ocr_files = []
        self.ocr_refresh_view()
        self.ocr_text.delete("1.0", "end")

    def ocr_start(self):
        if self.ocr_running:
            messagebox.showwarning("提示", "正在识别中，请稍候")
            return
        pending = [i for i, f in enumerate(self.ocr_files) if f[1] != "✅ 完成"]
        if not pending:
            messagebox.showinfo("提示", "没有待识别的文件")
            return
        if self.ocr_import_error:
            messagebox.showerror("错误", self.ocr_import_error)
            return

        # 先验证引擎可初始化（在主线程导入一次，失败立即提示）
        if self.ocr_backend is None:
            try:
                self.ocr_backend = _OCRBackend()
                self.ocr_backend._ensure()
            except Exception as e:
                self.ocr_import_error = (
                    f"OCR 引擎初始化失败：{e}\n\n"
                    f"处理方式（任选其一）：\n"
                    f"1. 直接运行打包好的 dist/PDFTool.exe（依赖已内置）\n"
                    f"2. 用项目内 venv_pack\\Scripts\\python.exe 运行本脚本\n"
                    f"3. 在当前 Python 执行：pip install rapidocr onnxruntime")
                messagebox.showerror("错误", self.ocr_import_error)
                return

        self.ocr_running = True
        self.ocr_progress["maximum"] = len(pending)
        self.ocr_progress["value"] = 0
        self.ocr_status_label.config(text=f"识别中 0/{len(pending)}")
        self.update_status("正在 OCR 识别...")

        worker = threading.Thread(target=self._ocr_worker,
                                  args=(pending,), daemon=True)
        worker.start()
        self.root.after(80, self._ocr_poll)

    def _ocr_worker(self, pending):
        """后台线程：逐文件识别，结果放入队列（不直接碰 UI）。"""
        total = len(pending)
        for n, idx in enumerate(pending):
            path, _, _ = self.ocr_files[idx]
            self.ocr_queue.put(("progress", n, total, os.path.basename(path)))
            try:
                results = self._recognize_file(path)
                self.ocr_queue.put(("result", idx, results))
            except Exception as e:
                self.ocr_queue.put(("error", idx, str(e)))
        self.ocr_queue.put(("done",))

    def _recognize_file(self, path):
        """识别单个文件，返回 [{page, texts, scores, boxes, width, height}]。"""
        results = []
        ext = os.path.splitext(path)[1].lower()
        if ext == ".pdf":
            doc = fitz.open(path)
            try:
                for pno in range(len(doc)):
                    pix = doc[pno].get_pixmap(matrix=fitz.Matrix(2, 2),
                                              alpha=False)
                    img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
                    texts, scores, boxes = self.ocr_backend.recognize(img)
                    results.append({
                        "page": pno + 1,
                        "texts": texts, "scores": scores, "boxes": boxes,
                        "width": pix.width, "height": pix.height,
                    })
            finally:
                doc.close()
        else:
            img = Image.open(path).convert("RGB")
            # 高分辨率图适当缩放，控制识别耗时
            max_side = 2400
            if max(img.size) > max_side:
                ratio = max_side / max(img.size)
                img = img.resize((int(img.width * ratio), int(img.height * ratio)),
                                 Image.LANCZOS)
            texts, scores, boxes = self.ocr_backend.recognize(img)
            results.append({
                "page": 1, "texts": texts, "scores": scores, "boxes": boxes,
                "width": img.width, "height": img.height,
            })
        return results

    def _ocr_poll(self):
        """主线程轮询队列，更新 UI（tkinter 非线程安全）。"""
        try:
            while True:
                msg = self.ocr_queue.get_nowait()
                kind = msg[0]
                if kind == "progress":
                    _, n, total, name = msg
                    self.ocr_progress["value"] = n
                    self.ocr_status_label.config(
                        text=f"识别中 {n + 1}/{total}：{name}")
                elif kind == "result":
                    _, idx, results = msg
                    self.ocr_files[idx][1] = "✅ 完成"
                    self.ocr_files[idx][2] = results
                elif kind == "error":
                    _, idx, err = msg
                    self.ocr_files[idx][1] = "❌ 失败"
                    self.ocr_files[idx][2] = {"error": err}
                elif kind == "done":
                    self.ocr_progress["value"] = self.ocr_progress["maximum"]
                    self.ocr_running = False
                    self._ocr_render_results()
                    self.ocr_refresh_view()
                    ok = sum(1 for f in self.ocr_files if f[1] == "✅ 完成")
                    bad = sum(1 for f in self.ocr_files if f[1] == "❌ 失败")
                    self.ocr_status_label.config(text=f"完成：成功 {ok}，失败 {bad}")
                    self.update_status(f"OCR 完成：成功 {ok}，失败 {bad}")
                    return
        except queue.Empty:
            pass
        if self.ocr_running:
            self.root.after(80, self._ocr_poll)

    def _ocr_render_results(self):
        """按还原后的版面显示结果（段落、缩进、对齐），低置信度高亮。"""
        self.ocr_text.delete("1.0", "end")
        low_threshold = 0.85
        for path, status, results in self.ocr_files:
            if status != "✅ 完成" or not isinstance(results, list):
                continue
            self.ocr_text.insert("end", f"■ {os.path.basename(path)}\n", "page")
            for page in results:
                if len(self.ocr_files) > 1 or page.get("page", 1) > 1:
                    self.ocr_text.insert("end", f"  第 {page['page']} 页\n", "page")
                blocks = self._page_blocks(page)
                for block in blocks:
                    if block["type"] == "table":
                        self.ocr_text.insert("end", "┌─ 表格 ──────────────────────┐\n", "table")
                        table_text = self._format_table_text(block["rows"])
                        where = "low" if block["score"] < low_threshold else ()
                        for line_text in table_text.split("\n"):
                            self.ocr_text.insert("end", f"  {line_text}\n", where)
                        self.ocr_text.insert("end", "└──────────────────────────────┘\n", "table")
                        continue
                    para = block
                    prefix = "    " if para["indent_px"] > 0 else ""
                    if para["align"] == "center":
                        prefix = "        "
                    elif para["align"] == "right":
                        prefix = "              "
                    mark = "【标题】" if para["heading"] else ""
                    where = "low" if para["score"] < low_threshold else ()
                    for line_text in para["text"].split("\n"):
                        self.ocr_text.insert("end", f"{prefix}{mark}{line_text}\n", where)
            self.ocr_text.insert("end", "\n")

    @staticmethod
    def _format_table_text(rows):
        """把表格行格式化为等宽对齐文本（考虑中文宽度）。"""
        if not rows:
            return ""
        def width_of(s):
            # 中文字符按 2 个宽度计
            return sum(2 if ord(ch) > 127 else 1 for ch in s)
        col_widths = []
        for ci in range(max(len(r) for r in rows)):
            w = max((width_of(r[ci]) for r in rows if ci < len(r)), default=0)
            col_widths.append(max(3, w))
        lines = []
        for ri, row in enumerate(rows):
            cells = []
            for ci, cw in enumerate(col_widths):
                cell = row[ci] if ci < len(row) else ""
                pad = " " * (cw - width_of(cell))
                cells.append(cell + pad)
            lines.append(" | ".join(cells).rstrip())
            if ri == 0:
                lines.append("-+-".join("-" * cw for cw in col_widths))
        return "\n".join(lines)

    # ---------- 统一 block 数据模型：编辑 / 预览 / 导出共用 ----------
    @staticmethod
    def _page_blocks(page):
        """取得该页的 blocks；若用户已编辑则优先用编辑后的版本。"""
        edited = page.get("edited_blocks")
        if isinstance(edited, list) and edited:
            return edited
        return _OCRLayout(page).blocks

    @staticmethod
    def _blocks_to_markdown(blocks):
        """把 OCR 版面块转成 Markdown：标题层级、正文、表格。"""
        parts = []
        for b in blocks:
            if b["type"] == "table":
                md = _ToMarkdownConverter._rows_to_md(b["rows"])
                if md:
                    parts.append(md)
            else:
                text = b.get("text", "").strip()
                if not text:
                    continue
                heading = b.get("heading")
                if heading:
                    parts.append("#" * min(6, heading) + " " +
                                 text.replace("\n", " "))
                else:
                    # 多行段落保留换行
                    parts.append(text)
        return "\n\n".join(parts)

    def _ocr_page_to_markdown(self, fitz_page):
        """对单个 PDF 页做 OCR 并直接返回 Markdown（供创建MD自动调用）。"""
        if self.ocr_backend is None:
            self.ocr_backend = _OCRBackend()
        pix = fitz_page.get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
        img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        texts, scores, boxes = self.ocr_backend.recognize(img)
        page = {
            "page": 1, "texts": texts, "scores": scores, "boxes": boxes,
            "width": pix.width, "height": pix.height,
        }
        return self._blocks_to_markdown(_OCRLayout(page).blocks)

    @staticmethod
    def _blocks_to_edit_text(blocks):
        """把 blocks 序列化为可编辑文本（段落标记 + 表格围栏）。"""
        out = []
        for b in blocks:
            if b["type"] == "table":
                out.append("[[表格]]")
                out.append(PDFEditor._format_table_text(b["rows"]))
                out.append("[[/表格]]")
            else:
                prefix = ""
                if b.get("heading"):
                    prefix = f"【H{b['heading']}】"
                elif b.get("align") == "center":
                    prefix = "【居中】"
                elif b.get("align") == "right":
                    prefix = "【右对齐】"
                elif b.get("indent_px", 0) > 0:
                    prefix = "【缩进】"
                out.append(prefix + b["text"])
        return "\n".join(out)

    @staticmethod
    def _edit_text_to_blocks(text, template):
        """把编辑后的文本解析回 blocks；样式元数据按模板块顺序继承。"""
        tmpl_tables = [b for b in template if b["type"] == "table"]
        tmpl_paras = [b for b in template if b["type"] == "paragraph"]
        ti = pi = 0
        blocks = []
        lines = text.split("\n")
        i = 0
        order = 0
        while i < len(lines):
            line = lines[i].rstrip()
            stripped = line.strip()
            if stripped == "[[表格]]":
                rows = []
                i += 1
                while i < len(lines) and lines[i].strip() != "[[/表格]]":
                    raw = lines[i].rstrip()
                    is_sep = bool(raw.strip()) and set(raw.strip()) <= set("-+ ")
                    if raw.strip() and not is_sep:
                        cells = [c.strip() for c in raw.split("|")]
                        rows.append(cells)
                    i += 1
                i += 1  # 跳过 [[/表格]]
                if rows:
                    b = dict(tmpl_tables[ti]) if ti < len(tmpl_tables) else {
                        "type": "table", "y0": order, "x0": 0, "x1": 0,
                        "y1": order, "col_x": [], "score": 1.0}
                    ti += 1
                    b["rows"] = rows
                    b["cols"] = max(len(r) for r in rows)
                    b["y0"] = b.get("y0", order)
                    blocks.append(b)
                continue

            if not stripped:
                i += 1
                continue

            heading = 0
            align = "left"
            indent = 0.0
            content = stripped
            for marker, kind in (("【H1】", 1), ("【H2】", 2), ("【H3】", 3)):
                if content.startswith(marker):
                    heading = kind
                    content = content[len(marker):]
                    break
            if content.startswith("【居中】"):
                align = "center"; content = content[4:]
            elif content.startswith("【右对齐】"):
                align = "right"; content = content[5:]
            elif content.startswith("【缩进】"):
                indent = 24.0; content = content[4:]

            if heading:
                tmpl = next((t for t in tmpl_paras[pi:] if t.get("heading")), None)
            else:
                tmpl = next((t for t in tmpl_paras[pi:] if not t.get("heading")), None)
            if tmpl:
                pi = tmpl_paras.index(tmpl) + 1
                b = dict(tmpl)
            else:
                b = {"type": "paragraph", "font_h": 12, "score": 1.0,
                     "align": "left", "indent_px": 0, "heading": 0, "y0": order}
            b["text"] = content
            b["align"] = align
            b["heading"] = heading
            b["indent_px"] = indent
            b["y0"] = b.get("y0", order)
            blocks.append(b)
            i += 1
            order += 1

        blocks.sort(key=lambda b: b.get("y0", 0))
        return blocks

    @staticmethod
    def _extract_text_runs(text_widget, start_index, end_index):
        """提取 [start_index,end_index) 区间的格式 runs。

        返回 [{text, bold, italic, underline, size, color}]；
        无格式时返回单个 run。用于把对比窗口设置的 Word 式格式带入导出。
        """
        def offset(idx):
            result = text_widget.count("1.0", idx)
            return result[0] if result else 0

        s, e = offset(start_index), offset(end_index)
        if e <= s:
            return []
        # 逐字符收集 tag 集合
        tags_at = [set() for _ in range(e - s)]
        for tag in text_widget.tag_names():
            if tag in ("sel", "tbl", "mark"):
                continue
            ranges = text_widget.tag_ranges(tag)
            for i in range(0, len(ranges), 2):
                a, b = offset(ranges[i]), offset(ranges[i + 1])
                for k in range(max(a, s), min(b, e)):
                    tags_at[k - s].add(tag)

        raw = text_widget.get(start_index, end_index)
        runs = []
        cur_text = ""
        cur_tags = tags_at[0] if tags_at else set()
        for ch, tg in zip(raw, tags_at):
            if tg != cur_tags and cur_text:
                runs.append(PDFEditor._tagset_to_run(cur_text, cur_tags))
                cur_text = ""
                cur_tags = tg
            cur_text += ch
        if cur_text:
            runs.append(PDFEditor._tagset_to_run(cur_text, cur_tags))
        return runs or [PDFEditor._tagset_to_run(raw, set())]

    @staticmethod
    def _tagset_to_run(text, tags):
        run = {"text": text, "bold": False, "italic": False,
               "underline": False, "size": None, "color": None}
        for t in tags:
            if t == "bold":
                run["bold"] = True
            elif t == "italic":
                run["italic"] = True
            elif t == "underline":
                run["underline"] = True
            elif t.startswith("sz_"):
                try:
                    run["size"] = int(t[3:])
                except ValueError:
                    pass
            elif t.startswith("clr_"):
                run["color"] = t[4:]
        return run

    @staticmethod
    def _flatten_blocks_texts(blocks):
        """把 blocks 摊平成文本列表（段落逐行 + 表格逐单元格），供 PDF 文字层使用。"""
        texts = []
        for b in blocks:
            if b["type"] == "table":
                for row in b["rows"]:
                    for cell in row:
                        if cell.strip():
                            texts.append(cell)
            else:
                for line in b["text"].split("\n"):
                    if line.strip():
                        texts.append(line)
        return texts

    def _ocr_check_results(self):
        done = [(p, r) for p, s, r in self.ocr_files
                if s == "✅ 完成" and isinstance(r, list) and r]
        if not done:
            messagebox.showwarning("提示", "请先识别至少一个文件")
            return None
        return done

    @staticmethod
    def _find_cjk_font():
        """查找可绘制中文的字体文件。"""
        candidates = [
            os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts", "msyh.ttc"),
            os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts", "msyhbd.ttc"),
            os.path.join(os.environ.get("WINDIR", "C:\\Windows"), "Fonts", "simsun.ttc"),
            "C:/Windows/Fonts/msyh.ttc",
        ]
        for c in candidates:
            if c and os.path.isfile(c):
                return c
        return None

    def _render_layout_image(self, page):
        """按 OCR 坐标把识别文字重新绘制成图片，用于与原图做格式对比。"""
        from PIL import ImageDraw, ImageFont
        w, h = page.get("width", 1000), page.get("height", 1000)
        canvas = Image.new("RGB", (w, h), "white")
        draw = ImageDraw.Draw(canvas)
        font_path = self._find_cjk_font()

        boxes = page.get("boxes")
        for text, score, box in zip(page.get("texts") or [],
                                    page.get("scores") or [],
                                    boxes if boxes is not None else []):
            xs = [float(p[0]) for p in box]
            ys = [float(p[1]) for p in box]
            x0, y0 = min(xs), min(ys)
            height = max(ys) - min(ys)
            size = max(8, int(height * 0.9))
            color = (140, 70, 10) if score < 0.85 else (30, 40, 55)
            font = None
            if font_path:
                try:
                    font = ImageFont.truetype(font_path, size)
                except Exception:
                    font = None
            draw.text((x0, y0 - size * 0.08), text, fill=color, font=font)

        # 叠加检测到的表格网格（浅色），让对比时能看清表格结构
        try:
            layout = _OCRLayout(page)
            grid_color = (150, 190, 230)
            for table in layout.tables:
                left = table.get("x0", 0) - 8
                right = table.get("x1", 0) + 12
                top = table.get("y0", 0) - 6
                bottom = table.get("y1", 0) + 6
                draw.rectangle([left, top, right, bottom],
                               outline=(80, 140, 200), width=2)
                nrows = len(table["rows"])
                for r in range(1, nrows):
                    y = top + (bottom - top) * r / nrows
                    draw.line([(left, y), (right, y)], fill=grid_color, width=1)
                for x in table.get("col_x", [])[1:]:
                    draw.line([(x, top), (x, bottom)], fill=grid_color, width=1)
        except Exception:
            pass
        return canvas

    def _get_original_page_image(self, path, page_no):
        """取得原文件某页的 PIL 图片用于对比。"""
        ext = os.path.splitext(path)[1].lower()
        if ext == ".pdf":
            doc = fitz.open(path)
            try:
                if page_no - 1 >= len(doc):
                    return None
                pix = doc[page_no - 1].get_pixmap(matrix=fitz.Matrix(2, 2), alpha=False)
                return Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            finally:
                doc.close()
        else:
            return Image.open(path).convert("RGB")

    def ocr_compare_layout(self):
        """对比 + 校对窗口：左侧原图，右侧可编辑结果，顶部按钮与格式工具栏。"""
        done = self._ocr_check_results()
        if not done:
            return
        pages = []
        for path, page_list in done:
            for page in page_list:
                pages.append((path, page))
        if not pages:
            return

        win = tk.Toplevel(self.root)
        win.title("格式对比与校对")
        win.geometry("1400x880")
        win.configure(bg=COLOR_BG)
        win.transient(self.root)

        # ===== 顶部导航 + 操作按钮（保证任何屏幕都可见）=====
        nav = tk.Frame(win, bg=COLOR_SURFACE, height=52)
        nav.pack(fill="x", padx=PAD_MD, pady=(PAD_SM, 0))
        nav.pack_propagate(False)
        tk.Label(nav, text="页面：", font=FONT_BODY, bg=COLOR_SURFACE).pack(
            side="left", padx=(PAD_SM, 2))
        labels = [f"{os.path.basename(p)} · 第 {pg.get('page', 1)} 页"
                  for p, pg in pages]
        combo_var = tk.StringVar(value=labels[0])
        combo = ttk.Combobox(nav, textvariable=combo_var, values=labels,
                             state="readonly", width=48)
        combo.current(0)
        combo.pack(side="left", padx=PAD_XS)

        # 右侧按钮：返回 / 重置 / 应用修改
        self.make_button(nav, "应用修改", lambda: apply_edit(),
                         COLOR_SUCCESS, padx=14).pack(side="right", padx=PAD_XS)
        self.make_button(nav, "重置", lambda: reset_edit(),
                         COLOR_GRAY, filled=False, padx=12).pack(side="right", padx=PAD_XS)
        self.make_button(nav, "返回", lambda: close_win(),
                         COLOR_PRIMARY, padx=14).pack(side="right", padx=PAD_XS)

        # ===== 格式工具栏（Word 风格）=====
        fmt = tk.Frame(win, bg=COLOR_TOOLBAR, height=44)
        fmt.pack(fill="x", padx=PAD_MD, pady=(PAD_XS, 0))
        fmt.pack_propagate(False)
        tk.Label(fmt, text="格式：", font=FONT_SMALL, bg=COLOR_TOOLBAR,
                 fg=COLOR_TEXT_MUTED).pack(side="left", padx=(PAD_SM, 4))

        def tool_btn(text, cmd, tip=""):
            b = tk.Button(fmt, text=text, command=cmd, font=FONT_BODY,
                          bg=COLOR_SURFACE, fg=COLOR_TEXT, relief="flat",
                          cursor="hand2", bd=0, padx=8, pady=2,
                          highlightthickness=1,
                          highlightbackground=COLOR_BORDER)
            b.pack(side="left", padx=PAD_XS)
            if tip:
                try:
                    import tkinter.ttk as _ttk
                    from tkinter import messagebox as _mb
                except Exception:
                    pass
            return b

        tool_btn("B", lambda: toggle_tag("bold"), "粗体").config(
            font=(FONT_FAMILY, 11, "bold"))
        tool_btn("I", lambda: toggle_tag("italic"), "斜体").config(
            font=(FONT_FAMILY, 11, "italic"))
        tool_btn("U", lambda: toggle_tag("underline"), "下划线").config(
            font=(FONT_FAMILY, 11, "underline"))

        tk.Label(fmt, text="字号", font=FONT_SMALL, bg=COLOR_TOOLBAR,
                 fg=COLOR_TEXT_MUTED).pack(side="left", padx=(PAD_MD, 2))
        size_var = tk.StringVar(value="11")
        size_combo = ttk.Combobox(fmt, textvariable=size_var,
                                  values=["9", "10", "11", "12", "14", "16", "18", "22"],
                                  state="readonly", width=5)
        size_combo.pack(side="left", padx=PAD_XS)
        size_combo.bind("<<ComboboxSelected>>",
                        lambda e: apply_size(int(size_var.get())))

        tool_btn("颜色", lambda: choose_color(),
                 "字体颜色").config(foreground=COLOR_DANGER)
        tk.Label(fmt, text="｜", font=FONT_SMALL,
                 bg=COLOR_TOOLBAR, fg=COLOR_BORDER).pack(side="left", padx=PAD_XS)
        tool_btn("左对齐", lambda: set_align("left"))
        tool_btn("居中", lambda: set_align("center"))
        tool_btn("右对齐", lambda: set_align("right"))
        tool_btn("+ 插入表格", lambda: insert_table(),
                 "在光标处插入表格")
        tk.Label(fmt, text="选中文字后点格式按钮", font=FONT_SMALL,
                 bg=COLOR_TOOLBAR, fg=COLOR_TEXT_MUTED).pack(side="right", padx=PAD_MD)

        # ===== 主体：左原图 / 右编辑 =====
        view = tk.PanedWindow(win, orient="horizontal", bg=COLOR_BG,
                              sashwidth=6, sashrelief="flat")
        view.pack(fill="both", expand=True, padx=PAD_MD, pady=PAD_SM)
        left_box = tk.Frame(view, bg=COLOR_SURFACE)
        right_box = tk.Frame(view, bg=COLOR_SURFACE)
        view.add(left_box, minsize=380)
        view.add(right_box, minsize=460)

        tk.Label(left_box, text="原文件", font=FONT_BUTTON,
                 bg=COLOR_SURFACE, fg=COLOR_PRIMARY).pack(pady=6)
        orig_lbl = tk.Label(left_box, bg=COLOR_SURFACE)
        orig_lbl.pack(fill="both", expand=True, padx=PAD_SM, pady=PAD_SM)

        right_head = tk.Frame(right_box, bg=COLOR_SURFACE)
        right_head.pack(fill="x", pady=6)
        tk.Label(right_head, text="对照编辑", font=FONT_BUTTON,
                 bg=COLOR_SURFACE, fg=COLOR_SUCCESS).pack(side="left")
        tk.Label(right_head, text="（可直接改字；表格 [[表格]] 包围、以 | 分列）",
                 font=FONT_SMALL, bg=COLOR_SURFACE,
                 fg=COLOR_TEXT_MUTED).pack(side="left", padx=PAD_SM)

        text_frame = tk.Frame(right_box, bg=COLOR_SURFACE)
        text_frame.pack(fill="both", expand=True, padx=PAD_SM, pady=PAD_SM)
        edit_text = tk.Text(
            text_frame, font=FONT_BODY, wrap="word", relief="flat", bd=1,
            bg=COLOR_INPUT_BG, fg=COLOR_TEXT, padx=10, pady=8,
            highlightthickness=1, highlightbackground=COLOR_BORDER,
            undo=True)
        edit_scroll = ttk.Scrollbar(text_frame, orient="vertical",
                                    command=edit_text.yview)
        edit_text.configure(yscrollcommand=edit_scroll.set)
        edit_scroll.pack(side="right", fill="y")
        edit_text.pack(side="left", fill="both", expand=True)

        # 配置格式 tag
        edit_text.tag_configure("bold", font=(FONT_FAMILY, 10, "bold"))
        edit_text.tag_configure("italic", font=(FONT_FAMILY, 10, "italic"))
        edit_text.tag_configure("underline", underline=True)
        for s in ("9", "10", "11", "12", "14", "16", "18", "22"):
            edit_text.tag_configure(f"sz_{s}", font=(FONT_FAMILY, int(s)))
        edit_text.tag_configure("tbl", foreground=COLOR_SUCCESS)
        edit_text.tag_configure("mark", foreground=COLOR_TEXT_MUTED)

        self._compare_photos = []
        state = {"idx": 0, "dirty": False}

        # ---------- 格式工具函数 ----------
        def has_selection():
            try:
                return bool(edit_text.tag_ranges("sel"))
            except Exception:
                return False

        def toggle_tag(tag):
            if not has_selection():
                messagebox.showinfo("提示", "请先选中文字", parent=win)
                return
            ranges = edit_text.tag_ranges("sel")
            active = tag in edit_text.tag_names(ranges[0])
            for i in range(0, len(ranges), 2):
                if active:
                    edit_text.tag_remove(tag, ranges[i], ranges[i + 1])
                else:
                    edit_text.tag_add(tag, ranges[i], ranges[i + 1])
            state["dirty"] = True

        def apply_size(size):
            if not has_selection():
                messagebox.showinfo("提示", "请先选中文字", parent=win)
                return
            ranges = edit_text.tag_ranges("sel")
            for i in range(0, len(ranges), 2):
                for s in ("9", "10", "11", "12", "14", "16", "18", "22"):
                    edit_text.tag_remove(f"sz_{s}", ranges[i], ranges[i + 1])
                edit_text.tag_add(f"sz_{size}", ranges[i], ranges[i + 1])
            state["dirty"] = True

        def choose_color():
            if not has_selection():
                messagebox.showinfo("提示", "请先选中文字", parent=win)
                return
            from tkinter import colorchooser
            rgb = colorchooser.askcolor(parent=win, title="选择字体颜色")[1]
            if not rgb:
                return
            tag = f"clr_{rgb}"
            edit_text.tag_configure(tag, foreground=rgb)
            ranges = edit_text.tag_ranges("sel")
            for i in range(0, len(ranges), 2):
                for t in list(edit_text.tag_names(ranges[i])):
                    if t.startswith("clr_"):
                        edit_text.tag_remove(t, ranges[i], ranges[i + 1])
                edit_text.tag_add(tag, ranges[i], ranges[i + 1])
            state["dirty"] = True

        def set_align(align):
            line_no = edit_text.index("insert").split(".")[0]
            start = f"{line_no}.0"
            end = f"{line_no}.end"
            line = edit_text.get(start, end)
            for m in ("【居中】", "【右对齐】", "【缩进】"):
                line = line.replace(m, "")
            if align != "left":
                line = {"center": "【居中】", "right": "【右对齐】"}[align] + line
            edit_text.delete(start, end)
            edit_text.insert(start, line)
            state["dirty"] = True

        def insert_table():
            template = (
                "[[表格]]\n"
                "列1 | 列2 | 列3\n"
                "----+----+----\n"
                "内容 | 内容 | 内容\n"
                "内容 | 内容 | 内容\n"
                "[[/表格]]\n")
            pos = edit_text.index("insert")
            # 若光标前有内容且不在行首，先换行再插入，避免与正文粘连
            line_no = pos.split(".")[0]
            line_start = f"{line_no}.0"
            if edit_text.get(line_start, pos).strip():
                edit_text.insert(pos, "\n")
                pos = f"{int(line_no) + 1}.0"
            edit_text.insert(pos, template)
            state["dirty"] = True

        def colorize():
            edit_text.tag_remove("tbl", "1.0", "end")
            for n, line in enumerate(edit_text.get("1.0", "end").split("\n"), 1):
                s = line.strip()
                if s.startswith("[[") or "|" in s:
                    edit_text.tag_add("tbl", f"{n}.0", f"{n}.end")

        # ---------- 页加载 / 图片 ----------
        def load_edit(idx):
            path, page = pages[idx]
            blocks = self._page_blocks(page)
            edit_text.delete("1.0", "end")
            edit_text.insert("1.0", self._blocks_to_edit_text(blocks))
            colorize()
            state["dirty"] = False

        def show_image(idx):
            path, page = pages[idx]
            try:
                original = self._get_original_page_image(path, page.get("page", 1))
            except Exception as e:
                messagebox.showerror("错误", f"读取原文件失败：{e}", parent=win)
                return
            if original is None:
                return
            r = min(600 / original.width, 720 / original.height, 1.0)
            if r < 1.0:
                original = original.resize(
                    (int(original.width * r), int(original.height * r)),
                    Image.LANCZOS)
            photo = ImageTk.PhotoImage(original)
            self._compare_photos = [photo]
            orig_lbl.config(image=photo)

        # ---------- 应用 / 重置 / 关闭 ----------
        def apply_edit(quiet=False):
            idx = state["idx"]
            path, page = pages[idx]
            raw = edit_text.get("1.0", "end").rstrip("\n")
            template = _OCRLayout(page).blocks
            try:
                blocks = self._edit_text_to_blocks(raw, template)
                # 把 Text 里设置的粗体/斜体/字号/颜色写入段落块，供 Word 导出保留
                for b in blocks:
                    if b["type"] != "paragraph" or not b["text"]:
                        continue
                    para_text = b["text"]
                    pos = edit_text.search(para_text, "1.0", "end")
                    if pos:
                        end_idx = f"{pos}+{len(para_text)}c"
                        try:
                            b["runs"] = self._extract_text_runs(
                                edit_text, pos, end_idx)
                        except Exception:
                            pass
            except Exception as e:
                if not quiet:
                    messagebox.showerror("错误", f"解析修改失败：{e}", parent=win)
                return False
            page["edited_blocks"] = blocks
            state["dirty"] = False
            self._ocr_render_results()
            if not quiet:
                self.ocr_status_label.config(text="已应用修改，TXT / Word 导出采用改后内容")
                messagebox.showinfo(
                    "完成",
                    "修改已应用。\n\n"
                    "· 导出 TXT / Word：采用改后内容\n"
                    "· 可搜索 PDF：保留原图，文字层按原坐标叠加",
                    parent=win)
            return True

        def reset_edit():
            idx = state["idx"]
            path, page = pages[idx]
            page.pop("edited_blocks", None)
            load_edit(idx)
            self._ocr_render_results()

        def on_select(event):
            if state["dirty"]:
                apply_edit(quiet=True)
            idx = combo.current()
            if idx < 0:
                return
            state["idx"] = idx
            load_edit(idx)
            show_image(idx)

        def close_win():
            if state["dirty"]:
                apply_edit(quiet=True)
            win.destroy()

        edit_text.bind("<KeyPress>", lambda e: state.__setitem__("dirty", True))
        combo.bind("<<ComboboxSelected>>", on_select)
        win.protocol("WM_DELETE_WINDOW", close_win)
        load_edit(0)
        show_image(0)

    def ocr_export_txt(self):
        """导出 TXT：按还原的段落与缩进排版。"""
        done = self._ocr_check_results()
        if not done:
            return
        output = filedialog.asksaveasfilename(
            defaultextension=".txt", filetypes=[("文本文件", "*.txt")],
            initialfile="ocr_result.txt", title="导出 OCR 文本")
        if not output:
            return
        try:
            with open(output, "w", encoding="utf-8") as f:
                for path, pages in done:
                    f.write(f"===== {os.path.basename(path)} =====\n")
                    for page in pages:
                        if len(done) > 1 or page.get("page", 1) > 1:
                            f.write(f"--- 第 {page['page']} 页 ---\n")
                        blocks = self._page_blocks(page)
                        for block in blocks:
                            if block["type"] == "table":
                                f.write("[表格]\n")
                                f.write(self._format_table_text(block["rows"]) + "\n")
                                continue
                            para = block
                            lines = para["text"].split("\n")
                            for li, line_text in enumerate(lines):
                                indent = para["indent_px"] if li == 0 else 0
                                pad = "    " if indent > 0 else ""
                                if para["align"] == "center":
                                    pad = "        "
                                elif para["align"] == "right":
                                    pad = "              "
                                f.write(f"{pad}{line_text}\n")
                    f.write("\n")
            messagebox.showinfo("完成", f"已导出：{output}")
        except Exception as e:
            messagebox.showerror("错误", str(e))

    def ocr_export_md(self):
        """导出 Markdown：标题层级用 #，表格用 | 格式；多文件合成一个 .md。"""
        done = self._ocr_check_results()
        if not done:
            return
        output = filedialog.asksaveasfilename(
            defaultextension=".md",
            filetypes=[("Markdown 文档", "*.md *.markdown")],
            initialfile="ocr_result.md", title="导出 OCR Markdown")
        if not output:
            return
        try:
            parts = []
            multi_file = len(done) > 1
            for path, pages in done:
                # 多文件时用文件名作二级标题；单文件不重复文件名
                if multi_file:
                    parts.append("## " + os.path.basename(path))
                    parts.append("")
                for page in pages:
                    # 页码标题：多文件、或多页时才写（避免单文件单页的冗余标题）
                    if multi_file or len(pages) > 1:
                        parts.append("### 第 " + str(page.get("page", 1)) + " 页")
                        parts.append("")
                    blocks = self._page_blocks(page)
                    md = self._blocks_to_markdown(blocks)
                    if md:
                        parts.append(md)
                        parts.append("")
            with open(output, "w", encoding="utf-8") as f:
                f.write("\n".join(parts).rstrip() + "\n")
            messagebox.showinfo("完成", f"已导出：{output}")
        except Exception as e:
            messagebox.showerror("错误", str(e))

    def _layout_font_pt(self, paragraphs):
        """以正文（非标题）字高的中位数为基准，避免大标题拉高基准字号。"""
        body_heights = [p["font_h"] for p in paragraphs if not p["heading"]]
        base = _OCRLayout._median(body_heights or [p["font_h"] for p in paragraphs])
        return base or 12.0

    def _write_layout_to_docx(self, doc, page):
        """把一页 OCR 结果按原排版写入 Word。"""
        from docx.shared import Pt as _Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        blocks = self._page_blocks(page)
        if not blocks:
            return
        paras = [b for b in blocks if b["type"] == "paragraph"]
        base_h = self._layout_font_pt(paras or
                                      [{"font_h": 12, "heading": 0}])

        align_map = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
        }
        for block in blocks:
            if block["type"] == "table":
                rows = block["rows"]
                if not rows:
                    continue
                cols = max(len(r) for r in rows)
                table = doc.add_table(rows=len(rows), cols=cols)
                table.style = "Table Grid"
                for r_idx, row in enumerate(rows):
                    for c_idx in range(cols):
                        cell = table.cell(r_idx, c_idx)
                        cell.text = row[c_idx] if c_idx < len(row) else ""
                        for p in cell.paragraphs:
                            for run in p.runs:
                                run.font.name = "微软雅黑"
                                run.font.size = _Pt(10)
                                if r_idx == 0:
                                    run.bold = True
                # 表格后留一个空段，避免与正文粘连
                doc.add_paragraph()
                continue
            para = block
            lines = para["text"].split("\n")
            text = "\n".join(lines)
            if para["heading"]:
                p = doc.add_paragraph()
                p.style = f"Heading {para['heading']}"
            else:
                p = doc.add_paragraph()
            p.alignment = align_map.get(para["align"], WD_ALIGN_PARAGRAPH.LEFT)
            pf = p.paragraph_format
            if para["indent_px"] > 0 and not para["heading"]:
                pf.first_line_indent = _Pt(
                    max(6, min(48, para["indent_px"] / base_h * 11)))
            # 字号按原字高等比缩放（正文=11pt）
            size_pt = max(8, min(28, para["font_h"] / base_h * 11))
            runs = para.get("runs")
            if runs:
                # 用户在对比窗口设置了格式：逐 run 写入 Word
                for r in runs:
                    run = p.add_run(r["text"])
                    run.font.size = _Pt(r.get("size") or size_pt)
                    if r.get("bold") or para["heading"]:
                        run.bold = True
                    if r.get("italic"):
                        run.italic = True
                    if r.get("underline"):
                        run.underline = True
                    if r.get("color"):
                        try:
                            from docx.shared import RGBColor as _RGB
                            h = r["color"].lstrip("#")
                            run.font.color.rgb = _RGB(int(h[0:2], 16),
                                                      int(h[2:4], 16),
                                                      int(h[4:6], 16))
                        except Exception:
                            pass
            else:
                run = p.add_run(text)
                run.font.size = _Pt(size_pt)
                if para["heading"]:
                    run.bold = True

    def ocr_export_docx(self):
        """导出 Word：保留段落、对齐、缩进与标题层级，与原文件排版一致。"""
        done = self._ocr_check_results()
        if not done:
            return
        output = filedialog.asksaveasfilename(
            defaultextension=".docx", filetypes=[("Word 文档", "*.docx")],
            initialfile="ocr_result.docx", title="导出 OCR Word")
        if not output:
            return
        try:
            from docx import Document
            from docx.shared import Pt as _Pt
            from docx.oxml.ns import qn
            doc = Document()
            normal = doc.styles["Normal"]
            normal.font.name = "微软雅黑"
            normal.font.size = _Pt(11)
            normal.element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")

            for path, pages in done:
                doc.add_heading(os.path.basename(path), level=2)
                for page in pages:
                    if len(done) > 1 or page.get("page", 1) > 1:
                        doc.add_heading(f"第 {page['page']} 页", level=3)
                    self._write_layout_to_docx(doc, page)
            doc.save(output)
            messagebox.showinfo("完成", f"已导出：{output}")
        except Exception as e:
            messagebox.showerror("错误", str(e))

    def ocr_export_pdf(self):
        """导出可搜索 PDF：原图/原页 + 不可见文字层（render_mode=3）。"""
        done = self._ocr_check_results()
        if not done:
            return
        output = filedialog.asksaveasfilename(
            defaultextension=".pdf", filetypes=[("PDF", "*.pdf")],
            initialfile="ocr_searchable.pdf", title="导出可搜索 PDF")
        if not output:
            return
        try:
            out = fitz.open()
            for path, pages in done:
                ext = os.path.splitext(path)[1].lower()
                src_doc = fitz.open(path) if ext == ".pdf" else None
                try:
                    for page in pages:
                        pno = page.get("page", 1) - 1
                        if src_doc is not None and pno < len(src_doc):
                            out.insert_pdf(src_doc, from_page=pno, to_page=pno)
                            pdf_page = out[-1]
                            img_w, img_h = page["width"], page["height"]
                        else:
                            # 图片：按原像素尺寸建立页面（72dpi 基准）
                            pdf_page = out.new_page(width=page["width"],
                                                    height=page["height"])
                            pdf_page.insert_image(pdf_page.rect, filename=path)
                            img_w, img_h = page["width"], page["height"]

                        sx = pdf_page.rect.width / img_w if img_w else 1
                        sy = pdf_page.rect.height / img_h if img_h else 1
                        for text, box in zip(page["texts"], page["boxes"]):
                            xs = [float(pt[0]) for pt in box]
                            ys = [float(pt[1]) for pt in box]
                            x0, y1 = min(xs) * sx, max(ys) * sy
                            height_pt = (max(ys) - min(ys)) * sy
                            fontsize = max(5, min(72, height_pt * 0.92))
                            try:
                                pdf_page.insert_text(
                                    (x0, y1 - fontsize * 0.12), text,
                                    fontsize=fontsize, fontname="china-s",
                                    render_mode=3, overlay=True)
                            except Exception:
                                # 个别字符 CJK 字体失败时跳过文字层，不影响页面
                                pass
                finally:
                    if src_doc is not None:
                        src_doc.close()
            out.save(output, garbage=3, deflate=True)
            out.close()
            messagebox.showinfo("完成", f"已导出可搜索 PDF：{output}")
        except Exception as e:
            messagebox.showerror("错误", str(e))

    # ============================================================
    #                        工具
    # ============================================================
    def open_folder(self, path):
        try:
            if platform.system() == "Windows":
                os.startfile(path)
            elif platform.system() == "Darwin":
                subprocess.Popen(["open", path])
            else:
                subprocess.Popen(["xdg-open", path])
        except Exception as e:
            messagebox.showerror("错误", f"无法打开文件夹：{e}")

    def format_size(self, size):
        if size < 1024:
            return f"{size} B"
        elif size < 1024 * 1024:
            return f"{size / 1024:.1f} KB"
        else:
            return f"{size / (1024 * 1024):.1f} MB"

    def update_status(self, msg):
        self.status.config(text=msg)


if __name__ == "__main__":
    root = tk.Tk()
    app = PDFEditor(root)
    root.mainloop()