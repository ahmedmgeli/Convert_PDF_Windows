#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
PDF → Excel / Word Converter (Unified GUI + CLI, EXE-Ready)
"""

import argparse
import math
import multiprocessing as mp
import os
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import unicodedata
from concurrent.futures import ProcessPoolExecutor, as_completed

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

# ---------- ثوابت التنظيف والتحليل ----------
ILLEGAL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\u202a-\u202e\u2066-\u2069]")
ARABIC_WORD = re.compile(r"[\u0621-\u064A]+")
ARABIC_PRES = re.compile(r"[\uFB50-\uFDFF\uFE70-\uFEFF]+")
ARABIC = re.compile(r"[\u0600-\u06FF\u0750-\u077F\u08A0-\u08FF\uFB50-\uFDFF\uFE70-\uFEFF]")
LETTER = re.compile(r"[^\W\d_]", re.UNICODE)
DIAC = re.compile(r"[\u064B-\u065F\u0670]")
AWORD = re.compile(r"[\u0621-\u064A\u064B-\u065F\u0670]+")
LONE_YA = re.compile(r"(?<=[\u0621-\u064A]) \u0649(?![\u0621-\u064A])")
DIAC_ONLY_LINE = re.compile(r"(?m)^[\u064B-\u065F\u0670 ]+\n?")
LTR_RUN = re.compile(r"[0-9A-Za-z][0-9A-Za-z./:,\-]*")
TERMINAL = (".", ":", "!", "?", "\u061f", ";", "\u06d4")
BULLET = re.compile(r"^\s*(?:[-*\u2022\u25cf\u25aa]|\d+[.)]|[A-Za-z][.)]|[\u0660-\u0669]+[.)])\s+")
MAX_XLSX_ROWS = 1_048_576
MAX_CELL = 32000


def resource_base_dir() -> str:
    """إرجاع مجلد التشغيل سواء كملف بايثون أو ملف EXE مبني بـ PyInstaller."""
    if getattr(sys, "frozen", False) and hasattr(sys, "_MEIPASS"):
        return sys._MEIPASS
    return os.path.dirname(os.path.abspath(__file__))


def find_external_tool(tool_name: str):
    """البحث عن أداة خارجية مثل tesseract أو pdftotext أو pdftoppm."""
    found = shutil.which(tool_name)
    if found:
        return found

    base = resource_base_dir()
    exe_name = tool_name if tool_name.lower().endswith(".exe") else f"{tool_name}.exe"

    candidate_paths = [
        os.path.join(base, exe_name),
        os.path.join(base, "poppler", "bin", exe_name),
        os.path.join(base, "Tesseract-OCR", exe_name),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
    ]
    for p in candidate_paths:
        if os.path.basename(p).lower() == exe_name.lower() and os.path.isfile(p):
            return p
    return None


def subprocess_kwargs():
    """إخفاء نافذة CMD السوداء عند تشغيل أدوات خارجية داخل EXE على ويندوز."""
    kwargs = {}
    if os.name == "nt":
        startupinfo = subprocess.STARTUPINFO()
        startupinfo.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        kwargs["startupinfo"] = startupinfo
        kwargs["creationflags"] = subprocess.CREATE_NO_WINDOW
    return kwargs


# --------------------------------------------------------------------------- #
# دوال تنظيف النصوص ومعالجة العربية والأرقام
# --------------------------------------------------------------------------- #
def clean(s: str) -> str:
    if not s:
        return ""
    s = ARABIC_PRES.sub(lambda m: unicodedata.normalize("NFKC", m.group()), s)
    return ILLEGAL.sub("", s)


def clean_number(val):
    if val is None:
        return None
    s = str(val).replace(" ", "").replace(",", "").strip()
    if re.fullmatch(r"\d+(?:\.\d+)?", s):
        return float(s) if "." in s else int(s)
    return val


def is_valid_row(row) -> bool:
    if not row:
        return False
    non_empty = [c for c in row if c is not None and str(c).strip()]
    if not non_empty:
        return False
    if len(non_empty) == 1 and str(non_empty[0]).strip().isdigit():
        return False
    return True


def arabic_share(s: str) -> float:
    letters = LETTER.findall(s or "")
    if not letters:
        return 0.0
    return len(ARABIC.findall(s or "")) / len(letters)


def _akey(word: str) -> str:
    return re.sub(r"[\u0627\u0623\u0625\u0622\u0644]", "", word)


def _sorted_key(word: str) -> str:
    return "".join(sorted(DIAC.sub("", word)))


def build_ref(trusted_text: str) -> dict:
    ref = {}
    ms = list(AWORD.finditer(trusted_text))
    for i, m in enumerate(ms):
        ref.setdefault(_sorted_key(m.group()), set()).add(m.group())
        if i + 1 < len(ms):
            nxt = ms[i + 1]
            if nxt.start() == m.end() + 1 and len(nxt.group()) <= 3:
                j = m.group() + nxt.group()
                ref.setdefault(_sorted_key(j), set()).add(j)
    return ref


def post_fixes(text: str) -> str:
    text = DIAC_ONLY_LINE.sub("", text)
    text = text.replace("\u0647\u0644\u0644\u0627", "\u0627\u0644\u0644\u0647")
    return LONE_YA.sub("\u0649", text)


def repair(text: str, ref: dict) -> str:
    def fix(m):
        w = m.group()
        cand = ref.get(_sorted_key(w))
        if not cand or w in cand or len(cand) != 1:
            return w
        return next(iter(cand))
    return post_fixes(AWORD.sub(fix, text))


def visual_to_logical(line: str) -> str:
    return LTR_RUN.sub(lambda m: m.group()[::-1], line[::-1])


def fix_cell(cell: str, ref: dict) -> str:
    lines = [x for x in (cell or "").splitlines() if x.strip()]
    if arabic_share(cell or "") > 0.3:
        lines = [visual_to_logical(x) for x in lines]
        out = " ".join(lines)
        return repair(out, ref) if ref else post_fixes(out)
    return " ".join(lines)


def pypdf_agrees(candidate: str, reference: str) -> bool:
    keys = [k for k in map(_akey, ARABIC_WORD.findall(candidate)) if k]
    ref = {k for k in map(_akey, ARABIC_WORD.findall(reference)) if k}
    return bool(keys) and sum(k in ref for k in keys) / len(keys) >= 0.8


# --------------------------------------------------------------------------- #
# الاستخراج المتوازي والـ OCR
# --------------------------------------------------------------------------- #
def ocr_page(pdf: str, page: int, lang: str, dpi: int, env: dict, tools: dict) -> str:
    pdftoppm = tools.get("pdftoppm")
    tesseract = tools.get("tesseract")

    if pdftoppm and tesseract:
        with tempfile.TemporaryDirectory() as d:
            base = os.path.join(d, "pg")
            subprocess.run(
                [pdftoppm, "-f", str(page), "-l", str(page), "-r", str(dpi),
                 "-gray", "-png", "-singlefile", pdf, base],
                check=True, capture_output=True, env=env, **subprocess_kwargs()
            )
            r = subprocess.run(
                [tesseract, base + ".png", "stdout", "-l", lang, "--psm", "3"],
                check=True, capture_output=True, env=env, **subprocess_kwargs()
            )
            return r.stdout.decode("utf-8", "replace")

    try:
        import pytesseract
        from pdf2image import convert_from_path
        if tesseract:
            pytesseract.pytesseract.tesseract_cmd = tesseract
        images = convert_from_path(pdf, dpi=dpi, first_page=page, last_page=page)
        if not images:
            return ""
        return pytesseract.image_to_string(images[0], lang=lang)
    except Exception as exc:
        raise RuntimeError(f"تعذر تشغيل OCR على الصفحة {page}: {exc}") from exc


def extract_raw_pages_text(pdf: str, first: int, last: int, env: dict, pdftotext_path: str):
    n = last - first + 1
    if pdftotext_path:
        r = subprocess.run(
            [pdftotext_path, "-f", str(first), "-l", str(last), "-enc", "UTF-8", pdf, "-"],
            capture_output=True, env=env, **subprocess_kwargs()
        )
        parts = r.stdout.decode("utf-8", "replace").split("\f")[:n]
        parts += [""] * (n - len(parts))
        return parts

    try:
        from pypdf import PdfReader
        reader = PdfReader(pdf)
        if reader.is_encrypted:
            reader.decrypt("")
        return [reader.pages[p - 1].extract_text() or "" for p in range(first, last + 1)]
    except Exception:
        return [""] * n


def worker(job):
    pdf, first, last, o, tools = job
    env = dict(os.environ, OMP_THREAD_LIMIT="1")
    n = last - first + 1
    raw_parts = extract_raw_pages_text(pdf, first, last, env, tools.get("pdftotext"))

    reader = None
    refs = {}
    results = []

    for i in range(n):
        page = first + i
        text = clean(raw_parts[i])
        significant = len(re.sub(r"\s", "", text))

        if o["engine"] == "auto" and significant and arabic_share(text) > 0.3:
            try:
                if reader is None:
                    from pypdf import PdfReader
                    reader = PdfReader(pdf)
                    if reader.is_encrypted:
                        reader.decrypt("")
                alt = clean(reader.pages[page - 1].extract_text() or "")
                if pypdf_agrees(alt, text):
                    refs[page] = build_ref(alt)
                    text = repair(text, refs[page])
            except Exception:
                pass

        source = "text" if significant else "empty"
        should_ocr = (
            o["ocr"] == "force"
            or (o["ocr"] == "auto" and significant < o["min_chars"])
        )
        if should_ocr and o["ocr"] != "off":
            try:
                ocr_text = clean(ocr_page(pdf, page, o["lang"], o["dpi"], env, tools))
                if len(re.sub(r"\s", "", ocr_text)) >= significant:
                    text, source = ocr_text, "ocr"
            except Exception:
                source = "ocr-failed" if not significant else source

        results.append({"page": page, "text": text, "source": source, "tables": [], "tables_rtl": []})

    if o["tables"]:
        try:
            import pdfplumber
            with pdfplumber.open(pdf) as doc:
                for res in results:
                    if res["source"] not in ("text", "ocr"):
                        continue
                    try:
                        found = doc.pages[res["page"] - 1].extract_tables()
                    except Exception:
                        continue
                    ref = refs.get(res["page"], {})
                    tables, flags = [], []
                    for t in found:
                        if not t:
                            continue
                        filtered_rows = [row for row in t if is_valid_row(row)]
                        if not filtered_rows:
                            continue
                        rows = [[fix_cell(clean(c or ""), ref) for c in row] for row in filtered_rows]
                        cells = [c for r in rows for c in r if c]
                        rtl = bool(cells) and (sum(arabic_share(c) > 0.3 for c in cells) / len(cells)) > 0.4
                        if rtl:
                            rows = [r[::-1] for r in rows]
                        tables.append(rows)
                        flags.append(rtl)
                    res["tables"], res["tables_rtl"] = tables, flags
        except Exception:
            pass

    return results


# --------------------------------------------------------------------------- #
# التصدير إلى Excel
# --------------------------------------------------------------------------- #
class RollingSheet:
    def __init__(self, wb, base, header, widths, rtl, fmts):
        self.wb, self.base, self.header = wb, base, header
        self.widths, self.rtl, self.fmts = widths, rtl, fmts
        self.n, self.ws, self.r = 0, None, 0
        self._new()

    def _new(self):
        self.n += 1
        name = self.base if self.n == 1 else f"{self.base} {self.n}"
        self.ws = self.wb.add_worksheet(name[:31])
        if self.rtl:
            self.ws.right_to_left()
        for c, w in enumerate(self.widths):
            self.ws.set_column(c, c, w)
        self.ws.freeze_panes(1, 0)
        for c, h in enumerate(self.header):
            self.ws.write_string(0, c, str(h), self.fmts["head"])
        self.r = 1

    def row(self, values, wrap_col=None):
        if self.r >= MAX_XLSX_ROWS:
            self._new()
        for c, v in enumerate(values):
            cleaned_num = clean_number(v) if not isinstance(v, (int, float)) else v
            if isinstance(cleaned_num, (int, float)) and not isinstance(cleaned_num, bool):
                self.ws.write_number(self.r, c, cleaned_num)
            else:
                text_val = "" if v is None else str(v)[:MAX_CELL]
                self.ws.write_string(self.r, c, text_val, self.fmts["wrap"] if c == wrap_col else None)
        self.r += 1


def write_xlsx(pages, path, rtl):
    import xlsxwriter
    wb = xlsxwriter.Workbook(path, {"constant_memory": True})
    fmts = {
        "head": wb.add_format({
            "bold": True, "bg_color": "#1F4E78", "font_color": "#FFFFFF", "valign": "vcenter"
        }),
        "wrap": wb.add_format({"text_wrap": True, "valign": "top"}),
    }
    label = {"text": "Text", "ocr": "OCR", "empty": "Empty", "ocr-failed": "OCR failed"}

    summary = RollingSheet(
        wb, "Summary", ["Page", "Source", "Characters", "Lines", "Tables"],
        [8, 12, 12, 8, 8], rtl, fmts
    )
    for p in pages:
        lines = [x for x in p["text"].splitlines() if x.strip()]
        summary.row([
            p["page"], label.get(p["source"], p["source"]),
            len(p["text"]), len(lines), len(p["tables"])
        ])

    text_sheet = RollingSheet(
        wb, "Text", ["Page", "Line", "Text", "Source"],
        [8, 8, 110, 10], rtl, fmts
    )
    for p in pages:
        k = 0
        for line in p["text"].splitlines():
            if not line.strip():
                continue
            k += 1
            for i in range(0, len(line), MAX_CELL):
                text_sheet.row([p["page"], k, line[i:i + MAX_CELL], label.get(p["source"], "")], wrap_col=2)

    if any(p["tables"] for p in pages):
        width = max(len(r) for p in pages for t in p["tables"] for r in t)
        tables_sheet = RollingSheet(
            wb, "Tables", ["Page", "Table"] + [f"Col {i + 1}" for i in range(width)],
            [8, 8] + [22] * width, rtl, fmts
        )
        for p in pages:
            for ti, t in enumerate(p["tables"], 1):
                for r in t:
                    tables_sheet.row([p["page"], ti] + [c[:MAX_CELL] for c in r])
                tables_sheet.row([])
    wb.close()


# --------------------------------------------------------------------------- #
# التصدير إلى Word
# --------------------------------------------------------------------------- #
def to_paragraphs(text: str):
    paras = []
    for block in re.split(r"\n\s*\n", text):
        cur = ""
        for line in (x.strip() for x in block.splitlines()):
            if not line:
                continue
            if cur and (cur.endswith(TERMINAL) or BULLET.match(line)):
                paras.append(cur)
                cur = line
            else:
                cur = f"{cur} {line}" if cur else line
        if cur:
            paras.append(cur)
    return paras


def page_blocks(p):
    def norm(s):
        return re.sub(r"\s+", " ", s).strip()

    tables = p["tables"]
    flags = p.get("tables_rtl") or [False] * len(tables)
    cellsets = [{norm(c) for r in t for c in r if norm(c)} for t in tables]
    placed = [False] * len(tables)
    blocks, buf = [], []

    def flush():
        blocks.extend(("p", x) for x in to_paragraphs("\n".join(buf)))
        buf.clear()

    for line in p["text"].splitlines():
        n = norm(line)
        cand = [i for i, cs in enumerate(cellsets) if n and n in cs]
        if not cand:
            buf.append(line)
            continue
        if any(placed[i] for i in cand):
            continue
        flush()
        placed[cand[0]] = True
        blocks.append(("t", (tables[cand[0]], flags[cand[0]])))
    flush()
    blocks.extend(("t", (tables[i], flags[i])) for i, ok in enumerate(placed) if not ok)
    return blocks


def write_docx(pages, path):
    from docx import Document
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt

    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Arial"
    style.font.size = Pt(11)
    fonts = style.element.get_or_add_rPr().get_or_add_rFonts()
    fonts.set(qn("w:cs"), "Arial")

    for s in doc.sections:
        s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Inches(0.7)

    def put_text(para, t, size=None):
        run = para.add_run(t)
        if size:
            run.font.size = Pt(size)
        if arabic_share(t) > 0.5:
            para._p.get_or_add_pPr().insert(0, OxmlElement("w:bidi"))
            run._r.get_or_add_rPr().append(OxmlElement("w:rtl"))

    for idx, p in enumerate(pages):
        blocks = page_blocks(p) or [("p", "")]
        for k, (kind, payload) in enumerate(blocks):
            new_page = k == 0 and idx > 0
            if kind == "p":
                para = doc.add_paragraph()
                if new_page:
                    para.paragraph_format.page_break_before = True
                put_text(para, payload)
                continue
            if new_page:
                doc.add_paragraph().paragraph_format.page_break_before = True
            rows, rtl = payload
            ncols = max(len(r) for r in rows)
            tbl = doc.add_table(rows=len(rows), cols=ncols)
            tbl.style = "Table Grid"
            if rtl:
                pr = tbl._tbl.tblPr
                el = OxmlElement("w:bidiVisual")
                st = pr.find(qn("w:tblStyle"))
                pr.insert(list(pr).index(st) + 1 if st is not None else 0, el)
            for ri, row in enumerate(rows):
                for ci in range(ncols):
                    put_text(tbl.cell(ri, ci).paragraphs[0], row[ci] if ci < len(row) else "", size=10)
            if k + 1 < len(blocks) and blocks[k + 1][0] == "t":
                doc.add_paragraph()
    doc.save(path)


# --------------------------------------------------------------------------- #
# المحرك الرئيسي للتحويل
# --------------------------------------------------------------------------- #
def get_page_count(pdf: str) -> int:
    from pypdf import PdfReader
    r = PdfReader(pdf)
    if r.is_encrypted and not r.decrypt(""):
        raise RuntimeError("ملف PDF محمي بكلمة مرور ولا يمكن فتحه.")
    return len(r.pages)


def parse_range(spec: str, total: int):
    spec = (spec or "").strip()
    if not spec:
        return 1, total
    m = re.fullmatch(r"(\d+)\s*(?:-\s*(\d+))?", spec)
    if not m:
        raise ValueError("صيغة نطاق الصفحات غير صحيحة. مثال: 1-50 أو 10")
    first = max(1, int(m.group(1)))
    last = min(total, int(m.group(2))) if m.group(2) else first
    if first > last:
        raise ValueError("صفحة البداية أكبر من صفحة النهاية.")
    return first, last


def resolve_lang(requested: str, tesseract_path: str):
    if not tesseract_path:
        return None
    try:
        r = subprocess.run(
            [tesseract_path, "--list-langs"],
            capture_output=True, text=True, **subprocess_kwargs()
        )
        have = set(r.stdout.split()[1:])
    except Exception:
        have = set()

    wanted = [x.strip() for x in (requested or "").split("+") if x.strip()]
    ok = [x for x in wanted if x in have]
    if ok:
        return "+".join(ok)
    if "eng" in have:
        return "eng"
    return next(iter(have), None)


def convert_document(
    pdf_path: str,
    out_dir: str,
    formats=("xlsx", "docx"),
    lang="ara+eng",
    workers=None,
    dpi=300,
    ocr_mode="auto",
    engine="auto",
    min_chars=20,
    tables=True,
    pages_spec="",
    progress_cb=None,
    log_cb=None,
):
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"الملف غير موجود: {pdf_path}")

    os.makedirs(out_dir, exist_ok=True)
    tools = {
        "pdftotext": find_external_tool("pdftotext"),
        "pdftoppm": find_external_tool("pdftoppm"),
        "tesseract": find_external_tool("tesseract"),
    }

    resolved_lang = resolve_lang(lang, tools["tesseract"])
    if ocr_mode != "off" and not resolved_lang:
        if log_cb:
            log_cb("تنبيه: لم يتم العثور على Tesseract أو حزم لغات OCR؛ سيتم الاعتماد على النص المتاح.")
        ocr_mode = "off"

    total_pages = get_page_count(pdf_path)
    first, last = parse_range(pages_spec, total_pages)
    count = last - first + 1

    cpu_count = os.cpu_count() or 2
    workers = max(1, min(int(workers or cpu_count), count))
    block = min(50, max(5, math.ceil(count / (workers * 4))))

    opts = {
        "lang": resolved_lang or "eng",
        "dpi": int(dpi),
        "ocr": ocr_mode,
        "min_chars": int(min_chars),
        "tables": bool(tables),
        "engine": engine,
    }
    jobs = [(pdf_path, s, min(s + block - 1, last), opts, tools) for s in range(first, last + 1, block)]

    if progress_cb:
        progress_cb(0, count, f"جاري قراءة {count} صفحة عبر {workers} مسار معالجة...")

    t0 = time.time()
    pages, done = [], 0

    if workers > 1 and count > 1:
        ctx = mp.get_context("spawn")
        with ProcessPoolExecutor(max_workers=workers, mp_context=ctx) as ex:
            futures = [ex.submit(worker, j) for j in jobs]
            for fut in as_completed(futures):
                res = fut.result()
                pages.extend(res)
                done += len(res)
                if progress_cb:
                    progress_cb(done, count, f"تمت قراءة {done}/{count} صفحة")
    else:
        for j in jobs:
            res = worker(j)
            pages.extend(res)
            done += len(res)
            if progress_cb:
                progress_cb(done, count, f"تمت قراءة {done}/{count} صفحة")

    pages.sort(key=lambda p: p["page"])
    rtl = arabic_share(" ".join(p["text"] for p in pages[:200])) > 0.3
    stem = os.path.join(out_dir, os.path.splitext(os.path.basename(pdf_path))[0])

    outputs = []
    if "xlsx" in formats:
        xlsx_path = stem + ".xlsx"
        write_xlsx(pages, xlsx_path, rtl)
        outputs.append(xlsx_path)
    if "docx" in formats:
        docx_path = stem + ".docx"
        write_docx(pages, docx_path)
        outputs.append(docx_path)

    elapsed = time.time() - t0
    n_ocr = sum(p["source"] == "ocr" for p in pages)
    n_text = sum(p["source"] == "text" for p in pages)
    n_empty = sum(p["source"] in ("empty", "ocr-failed") for p in pages)

    summary_text = (
        f"اكتمل في {elapsed:.1f}ث | إجمالي الصفحات: {count} "
        f"(نصي: {n_text}، OCR: {n_ocr}، فارغ/متعذر: {n_empty})"
    )
    if progress_cb:
        progress_cb(count, count, summary_text)
    if log_cb:
        log_cb(summary_text)
        for o in outputs:
            log_cb("✔ تم إنشاء: " + o)

    return outputs, len(pages)


# --------------------------------------------------------------------------- #
# واجهة المستخدم الرسومية (GUI)
# --------------------------------------------------------------------------- #
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("محوّل PDF الاحترافي إلى Excel / Word")
        self.geometry("780x560")
        self.minsize(720, 520)
        self.configure(bg="#f0f4f8")

        self.pdf_path = tk.StringVar()
        self.out_dir = tk.StringVar()
        self.pages_var = tk.StringVar()
        self.lang_var = tk.StringVar(value="ara+eng")
        self.dpi_var = tk.StringVar(value="300")
        self.workers_var = tk.StringVar(value=str(os.cpu_count() or 2))
        self.ocr_var = tk.StringVar(value="auto")
        self.engine_var = tk.StringVar(value="auto")

        self.var_xlsx = tk.BooleanVar(value=True)
        self.var_docx = tk.BooleanVar(value=True)
        self.var_tables = tk.BooleanVar(value=True)
        self.status_var = tk.StringVar(value="جاهز للتحويل")

        self._build_ui()

    def _build_ui(self):
        tk.Label(
            self, text="محوّل ملفات PDF الذكي (Excel & Word)",
            font=("Arial", 17, "bold"), bg="#f0f4f8", fg="#1F4E78"
        ).pack(pady=(12, 6))

        f1 = tk.Frame(self, bg="#f0f4f8")
        f1.pack(fill="x", padx=20, pady=4)
        tk.Button(f1, text="اختر PDF...", command=self.pick_pdf, width=10).pack(side="left")
        tk.Entry(f1, textvariable=self.pdf_path).pack(side="left", fill="x", expand=True, padx=6)
        tk.Label(f1, text=":ملف PDF", bg="#f0f4f8", font=("Arial", 10, "bold")).pack(side="right")

        f2 = tk.Frame(self, bg="#f0f4f8")
        f2.pack(fill="x", padx=20, pady=4)
        tk.Button(f2, text="اختر مجلد...", command=self.pick_out, width=10).pack(side="left")
        tk.Entry(f2, textvariable=self.out_dir).pack(side="left", fill="x", expand=True, padx=6)
        tk.Label(f2, text=":مجلد الحفظ", bg="#f0f4f8", font=("Arial", 10, "bold")).pack(side="right")

        f3 = tk.Frame(self, bg="#f0f4f8")
        f3.pack(fill="x", padx=20, pady=6)
        tk.Checkbutton(f3, text="تصدير Excel (.xlsx)", variable=self.var_xlsx, bg="#f0f4f8").pack(side="right", padx=10)
        tk.Checkbutton(f3, text="تصدير Word (.docx)", variable=self.var_docx, bg="#f0f4f8").pack(side="right", padx=10)
        tk.Checkbutton(f3, text="استخراج الجداول", variable=self.var_tables, bg="#f0f4f8").pack(side="right", padx=10)

        f4 = tk.LabelFrame(self, text="إعدادات المعالجة والـ OCR", bg="#f0f4f8", fg="#1F4E78", padx=10, pady=8)
        f4.pack(fill="x", padx=20, pady=6)

        row_a = tk.Frame(f4, bg="#f0f4f8")
        row_a.pack(fill="x", pady=3)
        tk.Label(row_a, text="الصفحات (مثال 1-20):", bg="#f0f4f8").pack(side="right")
        tk.Entry(row_a, textvariable=self.pages_var, width=12).pack(side="right", padx=(4, 14))

        tk.Label(row_a, text="وضع OCR:", bg="#f0f4f8").pack(side="right")
        ttk.Combobox(row_a, textvariable=self.ocr_var, values=["auto", "force", "off"], width=8, state="readonly").pack(side="right", padx=(4, 14))

        tk.Label(row_a, text="اللغات:", bg="#f0f4f8").pack(side="right")
        tk.Entry(row_a, textvariable=self.lang_var, width=10).pack(side="right", padx=(4, 14))

        row_b = tk.Frame(f4, bg="#f0f4f8")
        row_b.pack(fill="x", pady=3)
        tk.Label(row_b, text="دقة DPI:", bg="#f0f4f8").pack(side="right")
        ttk.Combobox(row_b, textvariable=self.dpi_var, values=["150", "200", "300", "400"], width=7, state="readonly").pack(side="right", padx=(4, 14))

        tk.Label(row_b, text="عدد الأنوية:", bg="#f0f4f8").pack(side="right")
        tk.Entry(row_b, textvariable=self.workers_var, width=6).pack(side="right", padx=(4, 14))

        tk.Label(row_b, text="محرك النص:", bg="#f0f4f8").pack(side="right")
        ttk.Combobox(row_b, textvariable=self.engine_var, values=["auto", "poppler"], width=9, state="readonly").pack(side="right", padx=4)

        self.btn_run = tk.Button(
            self, text="▶ ابدأ التحويل", font=("Arial", 12, "bold"),
            bg="#1F4E78", fg="white", command=self.run, padx=28, pady=7
        )
        self.btn_run.pack(pady=10)

        self.progress = ttk.Progressbar(self, length=700, mode="determinate")
        self.progress.pack(pady=4)

        tk.Label(self, textvariable=self.status_var, bg="#f0f4f8", fg="#222", font=("Arial", 10)).pack(pady=3)

        self.log = tk.Text(self, height=8, bg="white", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True, padx=20, pady=(4, 14))

    def pick_pdf(self):
        p = filedialog.askopenfilename(filetypes=[("PDF files", "*.pdf")])
        if p:
            self.pdf_path.set(p)
            if not self.out_dir.get():
                self.out_dir.set(os.path.dirname(p))

    def pick_out(self):
        d = filedialog.askdirectory()
        if d:
            self.out_dir.set(d)

    def log_msg(self, msg: str):
        self.after(0, lambda m=msg: (
            self.log.insert("end", m + "\n"),
            self.log.see("end")
        ))

    def set_progress(self, cur: int, total: int, text: str):
        pct = (cur / total * 100) if total > 0 else 0
        self.after(0, lambda p=pct, t=text: (
            self.progress.configure(value=p),
            self.status_var.set(t)
        ))

    def run(self):
        pdf = self.pdf_path.get().strip()
        out = self.out_dir.get().strip()
        if not pdf or not os.path.isfile(pdf):
            messagebox.showwarning("تنبيه", "يرجى اختيار ملف PDF صالح أولاً.")
            return
        if not out:
            messagebox.showwarning("تنبيه", "يرجى اختيار مجلد الحفظ.")
            return

        formats = []
        if self.var_xlsx.get():
            formats.append("xlsx")
        if self.var_docx.get():
            formats.append("docx")
        if not formats:
            messagebox.showwarning("تنبيه", "يرجى اختيار صيغة إخراج واحدة على الأقل.")
            return

        try:
            dpi = int(self.dpi_var.get().strip() or "300")
            workers = int(self.workers_var.get().strip() or "2")
        except ValueError:
            messagebox.showerror("خطأ", "تأكد من إدخال أرقام صحيحة في DPI وعدد الأنوية.")
            return

        self.btn_run.config(state="disabled")
        self.progress["value"] = 0
        self.log.delete("1.0", "end")

        def worker_thread():
            try:
                outputs, nrows = convert_document(
                    pdf_path=pdf,
                    out_dir=out,
                    formats=tuple(formats),
                    lang=self.lang_var.get().strip() or "ara+eng",
                    workers=workers,
                    dpi=dpi,
                    ocr_mode=self.ocr_var.get(),
                    engine=self.engine_var.get(),
                    tables=self.var_tables.get(),
                    pages_spec=self.pages_var.get().strip(),
                    progress_cb=self.set_progress,
                    log_cb=self.log_msg,
                )
                self.after(0, lambda: messagebox.showinfo(
                    "نجاح التحويل",
                    f"تمت معالجة {nrows} صفحة بنجاح!\n\n" + "\n".join(outputs)
                ))
            except Exception as exc:
                self.set_progress(0, 1, "❌ حدث خطأ أثناء التحويل")
                self.log_msg("خطأ: " + str(exc))
                self.after(0, lambda e=str(exc): messagebox.showerror("خطأ", e))
            finally:
                self.after(0, lambda: self.btn_run.config(state="normal"))

        threading.Thread(target=worker_thread, daemon=True).start()


# --------------------------------------------------------------------------- #
# نقطة الدخول (تدعم GUI و CLI معاً وتدعم EXE)
# --------------------------------------------------------------------------- #
def parse_cli_args(argv):
    ap = argparse.ArgumentParser(add_help=True)
    ap.add_argument("pdf", nargs="?")
    ap.add_argument("-o", "--out-dir", default=".")
    ap.add_argument("-f", "--format", choices=["xlsx", "docx", "both"], default="both")
    ap.add_argument("-l", "--lang", default="ara+eng")
    ap.add_argument("-j", "--workers", type=int, default=os.cpu_count() or 2)
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--ocr", choices=["auto", "off", "force"], default="auto")
    ap.add_argument("--engine", choices=["auto", "poppler"], default="auto")
    ap.add_argument("--no-tables", dest="tables", action="store_false")
    ap.add_argument("--pages", default="")
    return ap.parse_args(argv)


def main():
    mp.freeze_support()
    args = parse_cli_args(sys.argv[1:])

    if args.pdf:
        fmts = ("xlsx", "docx") if args.format == "both" else (args.format,)
        outputs, _ = convert_document(
            pdf_path=args.pdf,
            out_dir=args.out_dir,
            formats=fmts,
            lang=args.lang,
            workers=args.workers,
            dpi=args.dpi,
            ocr_mode=args.ocr,
            engine=args.engine,
            tables=args.tables,
            pages_spec=args.pages,
            progress_cb=lambda c, t, msg: print(f"\r{msg}", end="", flush=True),
            log_cb=lambda msg: print("\n" + msg if not msg.startswith("✔") else msg),
        )
        for out in outputs:
            print("Saved:", out)
    else:
        app = App()
        app.mainloop()


if __name__ == "__main__":
    main()