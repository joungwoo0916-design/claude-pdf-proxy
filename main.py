import asyncio
import base64
import hashlib
import html as html_lib
import io
import json
import os
import re
import subprocess
import tempfile
import time
import uuid
from html.parser import HTMLParser
from urllib.parse import parse_qs, quote
import fitz
import httpx
from fastapi import FastAPI, Request, Response
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse

try:
    import openpyxl
    import openpyxl.styles
except ImportError:
    openpyxl = None

try:
    import xlrd
except ImportError:
    xlrd = None

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE, MSO_SHAPE_TYPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

try:
    import docx
    from docx import Document
    from docx.shared import Inches as DocxInches, Pt as DocxPt, RGBColor as DocxRGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml import parse_xml
    from docx.oxml.ns import nsdecls
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

# 관리자 라우터 연동 (admin.py)
try:
    from admin import router as admin_router
    app.include_router(admin_router)
except ImportError:
    print("[Warning] admin.py 모듈을 찾을 수 없습니다. /admin 비활성화", flush=True)

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "").strip()
CLAUDE_EFFORT = os.environ.get("CLAUDE_EFFORT", "low").strip().lower()
if CLAUDE_EFFORT not in ("low", "medium", "high"):
    CLAUDE_EFFORT = "low"
PUBLIC_BASE_URL = os.environ.get("PUBLIC_BASE_URL", "https://claude-pdf-proxy-production.up.railway.app").rstrip("/")

GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", "").strip()
GEMINI_SEARCH_MODEL = os.environ.get("GEMINI_SEARCH_MODEL", "gemini-3.5-flash-lite").strip() or "gemini-3.5-flash-lite"

MAX_IMAGES_PER_REQUEST = 100
MAX_PAYLOAD_MB = 30.0

PPTX_CACHE_DIR = "/tmp/pptx_cache"
PPTX_DECK_DIR = "/tmp/pptx_decks"
EXCEL_DECK_DIR = "/tmp/excel_decks"
DOCX_DECK_DIR = "/tmp/docx_decks"
for _d in (PPTX_CACHE_DIR, PPTX_DECK_DIR, EXCEL_DECK_DIR, DOCX_DECK_DIR):
    os.makedirs(_d, exist_ok=True)

PPTX_MEM_CACHE = {}
PPTX_MEDIA_CACHE = {}   # {source_file_id: {img_id: {"bytes": b, "ext": "png", ...}}}
UPLOAD_IMG_CACHE = {}   # {upload_img_id: bytes}
PPTX_DECK_CACHE = {}    # {deck_id: meta}
EXCEL_DECK_CACHE = {}   # {file_id: meta}
DOCX_DECK_CACHE = {}    # {file_id: meta}

http_client = httpx.AsyncClient(
    timeout=httpx.Timeout(120.0, read=120.0),
    limits=httpx.Limits(max_keepalive_connections=20, max_connections=50),
)


class SimpleHTMLTableParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.rows, self._row, self._cell = [], None, None

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "tr":
            self._row = []
        elif t in ("td", "th") and self._row is not None:
            self._cell = []

    def handle_data(self, data):
        if self._cell is not None:
            self._cell.append(data)

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ("td", "th") and self._cell is not None and self._row is not None:
            self._row.append("".join(self._cell).replace("\n", " ").replace("\r", " ").strip())
            self._cell = None
        elif t == "tr" and self._row is not None:
            if any(self._row):
                self.rows.append(self._row)
            self._row = None


def soffice_convert(input_bytes, input_ext, target_fmt, timeout_sec=60):
    ext = input_ext if input_ext.startswith(".") else f".{input_ext}"
    with tempfile.TemporaryDirectory() as tmpdir:
        in_path = os.path.join(tmpdir, f"input{ext}")
        profile_dir = os.path.join(tmpdir, f"lo_prof_{uuid.uuid4().hex[:8]}")
        with open(in_path, "wb") as f:
            f.write(input_bytes)
        cmd = [
            "soffice",
            "--headless",
            "--norestore",
            "--nolockcheck",
            f"-env:UserInstallation=file://{profile_dir}",
            "--convert-to",
            target_fmt,
            "--outdir",
            tmpdir,
            in_path,
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout_sec)
        out_path = os.path.join(tmpdir, f"input.{target_fmt}")
        if not os.path.isfile(out_path):
            raise RuntimeError(f"LibreOffice 변환 실패 ({target_fmt}): {res.stderr or res.stdout}")
        with open(out_path, "rb") as f:
            return f.read()


def render_office_to_images(office_bytes, input_ext, max_pages=50, fmt="png", zoom=1.5, jpg_quality=85):
    pdf_bytes = soffice_convert(office_bytes, input_ext, "pdf", timeout_sec=60)
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    images = []
    try:
        for idx, page in enumerate(doc, start=1):
            if idx > max_pages:
                break
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            if fmt == "png":
                images.append(pix.tobytes("png"))
            else:
                images.append(pix.tobytes("jpeg", jpg_quality=jpg_quality))
    finally:
        doc.close()
    return images


def shrink_image_for_llm(raw_img_bytes, orig_mtype, max_dim=1280):
    try:
        doc = fitz.open(stream=raw_img_bytes)
        try:
            page = doc[0]
            rect = page.rect
            w, h = rect.width, rect.height
            if max(w, h) <= max_dim and len(raw_img_bytes) <= 800_000:
                return orig_mtype, base64.b64encode(raw_img_bytes).decode("utf-8")
            scale = min(1.0, max_dim / max(1.0, max(w, h)))
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=False)
            out_bytes = pix.tobytes("jpeg", jpg_quality=80)
            return "image/jpeg", base64.b64encode(out_bytes).decode("utf-8")
        finally:
            doc.close()
    except Exception:
        return orig_mtype, base64.b64encode(raw_img_bytes).decode("utf-8")


def save_pptx_cache(pptx_bytes):
    file_id = hashlib.sha256(pptx_bytes).hexdigest()[:16]
    PPTX_MEM_CACHE[file_id] = pptx_bytes
    if len(PPTX_MEM_CACHE) > 20:
        old_k = next(iter(PPTX_MEM_CACHE))
        PPTX_MEM_CACHE.pop(old_k, None)
        PPTX_MEDIA_CACHE.pop(old_k, None)
    try:
        with open(os.path.join(PPTX_CACHE_DIR, f"{file_id}.pptx"), "wb") as f:
            f.write(pptx_bytes)
    except Exception as e:
        print(f"[Warning] PPTX disk cache write failed: {e}", flush=True)
    return file_id


def load_pptx_cache(file_id):
    clean_id = re.sub(r"[^0-9a-fA-F]", "", str(file_id or ""))
    if not clean_id:
        return None
    if clean_id in PPTX_MEM_CACHE:
        return PPTX_MEM_CACHE[clean_id]
    path = os.path.join(PPTX_CACHE_DIR, f"{clean_id}.pptx")
    if os.path.isfile(path):
        with open(path, "rb") as f:
            data = f.read()
        PPTX_MEM_CACHE[clean_id] = data
        return data
    return None


def save_upload_image_cache(img_bytes):
    img_id = f"UPLOAD_IMG_{hashlib.sha256(img_bytes).hexdigest()[:8]}"
    UPLOAD_IMG_CACHE[img_id] = img_bytes
    if len(UPLOAD_IMG_CACHE) > 80:
        UPLOAD_IMG_CACHE.pop(next(iter(UPLOAD_IMG_CACHE)), None)
    return img_id


def iter_picture_shapes(shapes):
    for shape in shapes:
        if shape.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.PLACEHOLDER):
            try:
                _ = shape.image
                yield shape
            except Exception:
                pass
        if hasattr(shape, "shapes"):
            yield from iter_picture_shapes(shape.shapes)


def extract_pptx_images(prs, source_file_id, max_slides=100):
    media_map = {}
    info_lines = []
    for s_idx, slide in enumerate(prs.slides, start=1):
        if s_idx > max_slides:
            break
        img_idx = 0
        for shape in iter_picture_shapes(slide.shapes):
            try:
                img = shape.image
                blob = img.blob
                if not blob:
                    continue
                img_idx += 1
                img_id = f"IMG_S{s_idx}_{img_idx}"
                w_px, h_px = img.size
                media_map[img_id] = {
                    "bytes": blob,
                    "ext": img.ext or "png",
                    "size": (w_px, h_px),
                }
                info_lines.append(f"[{img_id}] (슬라이드 {s_idx}, {w_px}x{h_px}px)")
            except Exception:
                continue
    PPTX_MEDIA_CACHE[source_file_id] = media_map
    return info_lines


def iter_shape_paragraphs(shapes, seen_p):
    for shape in shapes:
        if getattr(shape, "has_text_frame", False):
            for p in shape.text_frame.paragraphs:
                pid = id(p._p)
                if pid not in seen_p and p.text.strip():
                    seen_p.add(pid)
                    yield "text", p
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    if getattr(cell, "is_spanned", False):
                        continue
                    for p in cell.text_frame.paragraphs:
                        pid = id(p._p)
                        if pid not in seen_p and p.text.strip():
                            seen_p.add(pid)
                            yield "table", p
        if getattr(shape, "has_chart", False):
            try:
                chart = shape.chart
                if chart.has_title and chart.chart_title.has_text_frame:
                    for p in chart.chart_title.text_frame.paragraphs:
                        pid = id(p._p)
                        if pid not in seen_p and p.text.strip():
                            seen_p.add(pid)
                            yield "chart", p
            except Exception:
                pass
        if hasattr(shape, "shapes"):
            yield from iter_shape_paragraphs(shape.shapes, seen_p)


def iter_pptx_paragraphs(prs, max_slides=100):
    seen_p = set()
    for s_idx, slide in enumerate(prs.slides, start=1):
        if s_idx > max_slides:
            break
        p_idx = 0
        for kind, p in iter_shape_paragraphs(slide.shapes, seen_p):
            yield s_idx, f"S{s_idx}_P{p_idx}", kind, p
            p_idx += 1
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            for p in slide.notes_slide.notes_text_frame.paragraphs:
                pid = id(p._p)
                if pid not in seen_p and p.text.strip():
                    seen_p.add(pid)
                    yield s_idx, f"S{s_idx}_N{p_idx}", "note", p
                    p_idx += 1


def enable_parent_word_wrap(p):
    try:
        tx_body = p._p.getparent()
        if tx_body is not None:
            body_pr = tx_body.find("{http://schemas.openxmlformats.org/drawingml/2006/main}bodyPr")
            if body_pr is not None:
                body_pr.set("wrap", "square")
    except Exception:
        pass


def replace_paragraph_text(p, new_text):
    old_str = p.text.strip()
    if new_text is None:
        return
    new_str = str(new_text)
    if not new_str.strip() and old_str:
        return

    enable_parent_word_wrap(p)
    runs = list(p.runs)
    if runs:
        main_idx = max(range(len(runs)), key=lambda i: len(runs[i].text.strip()))
        main_run = runs[main_idx]
        main_run.text = new_str
        for i, r in enumerate(runs):
            if i != main_idx:
                parent = r._r.getparent()
                if parent is not None:
                    parent.remove(r._r)
        if len(old_str) > 0 and len(new_str.strip()) > len(old_str) * 1.3 and main_run.font.size is not None:
            main_run.font.size = Pt(max(8.0, main_run.font.size.pt * 0.86))
    else:
        p_xml = p._p
        pPr = p_xml.pPr
        for child in list(p_xml):
            if child is not pPr:
                p_xml.remove(child)
        r = p.add_run()
        r.text = new_str


def build_translated_pptx_bytes(orig_bytes, translations):
    prs = Presentation(io.BytesIO(orig_bytes))
    targets = list(iter_pptx_paragraphs(prs, max_slides=200))
    replaced = 0
    for _, tid, _, p in targets:
        if tid in translations:
            before = p.text
            replace_paragraph_text(p, translations[tid])
            if p.text != before or str(translations[tid]).strip():
                replaced += 1
    print(f"[PPTX In-Place] 총 {len(targets)}문단 중 {replaced}문단 번역 치환 완료", flush=True)
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


def hex_to_rgb(hex_str, default="1F4E79"):
    cleaned = re.sub(r"[^0-9A-Fa-f]", "", str(hex_str or ""))
    if len(cleaned) != 6:
        cleaned = default
    return RGBColor(int(cleaned[0:2], 16), int(cleaned[2:4], 16), int(cleaned[4:6], 16))


def set_run_font(run, size_pt, bold=False, color=RGBColor(30, 41, 59), font_name="맑은 고딕"):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = color


def resolve_cached_image_bytes(img_id, source_file_id=None):
    if not img_id:
        return None
    key = str(img_id).strip()
    if source_file_id:
        clean_id = re.sub(r"[^0-9a-fA-F]", "", str(source_file_id))
        if clean_id in PPTX_MEDIA_CACHE and key in PPTX_MEDIA_CACHE[clean_id]:
            return PPTX_MEDIA_CACHE[clean_id][key]["bytes"]
    for media_map in PPTX_MEDIA_CACHE.values():
        if key in media_map:
            return media_map[key]["bytes"]
    if key in UPLOAD_IMG_CACHE:
        return UPLOAD_IMG_CACHE[key]
    return None


def add_fitted_picture(slide, img_bytes, box_left, box_top, box_w, box_h):
    doc = fitz.open(stream=img_bytes)
    try:
        page = doc[0]
        rect = page.rect
        w_px, h_px = max(1.0, rect.width), max(1.0, rect.height)
        fmt = (doc.metadata or {}).get("format", "").lower()
        if fmt not in ("png", "jpeg", "jpg", "gif", "bmp", "tiff"):
            pix = page.get_pixmap(matrix=fitz.Matrix(1.5, 1.5), alpha=False)
            clean_bytes = pix.tobytes("png")
        else:
            clean_bytes = img_bytes
    finally:
        doc.close()

    scale = min(box_w / w_px, box_h / h_px)
    final_w = int(w_px * scale)
    final_h = int(h_px * scale)
    left = int(box_left + (box_w - final_w) / 2)
    top = int(box_top + (box_h - final_h) / 2)
    slide.shapes.add_picture(io.BytesIO(clean_bytes), left, top, width=final_w, height=final_h)


def add_slide_header(slide, title_text, page_num, theme_rgb):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
    bar.fill.solid()
    bar.fill.fore_color.rgb = theme_rgb
    bar.line.fill.background()

    tbox = slide.shapes.add_textbox(Inches(0.6), Inches(0.32), Inches(11.3), Inches(0.65))
    tf = tbox.text_frame
    tf.word_wrap = True
    run = tf.paragraphs[0].add_run()
    run.text = str(title_text or "")
    set_run_font(run, 24, bold=True, color=theme_rgb)

    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.02), Inches(12.133), Inches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(203, 213, 225)
    line.line.fill.background()

    fbox = slide.shapes.add_textbox(Inches(0.6), Inches(7.05), Inches(12.133), Inches(0.3))
    fp = fbox.text_frame.paragraphs[0]
    fp.alignment = PP_ALIGN.RIGHT
    frun = fp.add_run()
    frun.text = f"{page_num}"
    set_run_font(frun, 10, color=RGBColor(148, 163, 184))


def add_bullets_box(slide, bullets, left, top, width, height, font_size=15):
    box = slide.shapes.add_textbox(left, top, width, height)
    tf = box.text_frame
    tf.word_wrap = True
    for i, item in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        run = p.add_run()
        txt = str(item or "").strip()
        run.text = txt if txt.startswith(("•", "-", "▪", "▶")) else f"•  {txt}"
        set_run_font(run, font_size, color=RGBColor(30, 41, 59))


def build_pptx_bytes(spec):
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    source_file_id = spec.get("source_file_id")
    theme_rgb = hex_to_rgb(spec.get("theme_color"), "1F4E79")
    slides_spec = spec.get("slides") or [{"layout": "title", "title": spec.get("title", "프레젠테이션"), "subtitle": ""}]

    for idx, s in enumerate(slides_spec, start=1):
        slide = prs.slides.add_slide(blank_layout)
        layout = str(s.get("layout", "")).lower().strip()
        title = s.get("title", "")
        subtitle = s.get("subtitle", "")
        bullets = s.get("bullets") or s.get("items") or s.get("content") or []
        if isinstance(bullets, str):
            bullets = [line for line in bullets.splitlines() if line.strip()]
        headers = s.get("headers") or []
        rows = s.get("rows") or []
        left_bullets = s.get("left_bullets") or []
        right_bullets = s.get("right_bullets") or []
        image_id = s.get("image_id")
        image_caption = s.get("image_caption", "")
        images_list = s.get("images") or []

        if not layout:
            if idx == 1 and not bullets and not rows and not left_bullets and not image_id and not images_list:
                layout = "title"
            elif images_list:
                layout = "image_grid"
            elif image_id and bullets:
                layout = "image_right"
            elif image_id:
                layout = "image_full"
            elif headers or rows:
                layout = "table"
            elif left_bullets or right_bullets:
                layout = "two_column"
            else:
                layout = "bullets"

        if layout == "title":
            bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
            bg.fill.solid()
            bg.fill.fore_color.rgb = theme_rgb
            bg.line.fill.background()

            accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(2.3), Inches(0.14), Inches(2.4))
            accent.fill.solid()
            accent.fill.fore_color.rgb = RGBColor(96, 165, 250)
            accent.line.fill.background()

            tbox = slide.shapes.add_textbox(Inches(1.3), Inches(2.25), Inches(11.0), Inches(1.6))
            tf = tbox.text_frame
            tf.word_wrap = True
            r = tf.paragraphs[0].add_run()
            r.text = str(title or "제목 없음")
            set_run_font(r, 38, bold=True, color=RGBColor(255, 255, 255))

            if subtitle:
                sbox = slide.shapes.add_textbox(Inches(1.3), Inches(4.0), Inches(11.0), Inches(1.2))
                stf = sbox.text_frame
                stf.word_wrap = True
                sr = stf.paragraphs[0].add_run()
                sr.text = str(subtitle)
                set_run_font(sr, 18, color=RGBColor(219, 234, 254))

        elif layout == "table" and (headers or rows):
            add_slide_header(slide, title, idx, theme_rgb)
            top_y = Inches(1.3)
            if bullets:
                add_bullets_box(slide, bullets[:3], Inches(0.6), Inches(1.2), Inches(12.133), Inches(1.0), font_size=13)
                top_y = Inches(2.25)

            col_count = len(headers) if headers else max((len(r) for r in rows), default=1)
            all_table_rows = (([headers] if headers else []) + rows)[:16]

            if col_count > 0 and len(all_table_rows) > 0:
                avail_h = Inches(6.85) - top_y
                row_h = min(Inches(0.48), avail_h / len(all_table_rows))
                tbl = slide.shapes.add_table(
                    len(all_table_rows), col_count, Inches(0.6), top_y, Inches(12.133), row_h * len(all_table_rows)
                ).table
                f_size = 12 if len(all_table_rows) <= 10 else 10

                for r_i, row_vals in enumerate(all_table_rows):
                    is_hdr = bool(headers) and r_i == 0
                    for c_i in range(col_count):
                        cell = tbl.cell(r_i, c_i)
                        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                        val = row_vals[c_i] if c_i < len(row_vals) else ""
                        cell.text = ""
                        cp = cell.text_frame.paragraphs[0]
                        cp.alignment = PP_ALIGN.CENTER if is_hdr else PP_ALIGN.LEFT
                        cr = cp.add_run()
                        cr.text = str(val if val is not None else "")
                        cell.fill.solid()
                        if is_hdr:
                            cell.fill.fore_color.rgb = theme_rgb
                            set_run_font(cr, f_size, bold=True, color=RGBColor(255, 255, 255))
                        else:
                            cell.fill.fore_color.rgb = RGBColor(248, 250, 252) if r_i % 2 == 1 else RGBColor(255, 255, 255)
                            set_run_font(cr, f_size, color=RGBColor(30, 41, 59))

        elif layout == "two_column":
            add_slide_header(slide, title, idx, theme_rgb)
            for c_title, c_bullets, x_pos in [
                (s.get("left_title", ""), left_bullets, Inches(0.6)),
                (s.get("right_title", ""), right_bullets, Inches(6.85)),
            ]:
                card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x_pos, Inches(1.3), Inches(5.88), Inches(5.5))
                card.fill.solid()
                card.fill.fore_color.rgb = RGBColor(248, 250, 252)
                card.line.color.rgb = RGBColor(203, 213, 225)

                if c_title:
                    ct = slide.shapes.add_textbox(x_pos + Inches(0.25), Inches(1.48), Inches(5.38), Inches(0.45))
                    cr = ct.text_frame.paragraphs[0].add_run()
                    cr.text = str(c_title)
                    set_run_font(cr, 17, bold=True, color=theme_rgb)

                if isinstance(c_bullets, str):
                    c_bullets = [x for x in c_bullets.splitlines() if x.strip()]
                add_bullets_box(slide, c_bullets, x_pos + Inches(0.25), Inches(2.05), Inches(5.38), Inches(4.5), font_size=14)

        elif layout in ("image_right", "image_left"):
            add_slide_header(slide, title, idx, theme_rgb)
            img_left = Inches(6.9) if layout == "image_right" else Inches(0.6)
            txt_left = Inches(0.6) if layout == "image_right" else Inches(6.9)
            if bullets:
                add_bullets_box(slide, bullets, txt_left, Inches(1.35), Inches(5.8), Inches(5.3), font_size=15)
            img_bytes = resolve_cached_image_bytes(image_id, source_file_id)
            if img_bytes:
                add_fitted_picture(slide, img_bytes, img_left, Inches(1.35), Inches(5.8), Inches(4.9))
            if image_caption:
                cbox = slide.shapes.add_textbox(img_left, Inches(6.35), Inches(5.8), Inches(0.45))
                cp = cbox.text_frame.paragraphs[0]
                cp.alignment = PP_ALIGN.CENTER
                cr = cp.add_run()
                cr.text = str(image_caption)
                set_run_font(cr, 11, color=RGBColor(100, 116, 139))

        elif layout == "image_full":
            add_slide_header(slide, title, idx, theme_rgb)
            img_bytes = resolve_cached_image_bytes(image_id, source_file_id)
            if img_bytes:
                add_fitted_picture(slide, img_bytes, Inches(0.8), Inches(1.25), Inches(11.733), Inches(5.2))
            if image_caption or bullets:
                cap = image_caption or " | ".join(str(b) for b in bullets[:2])
                cbox = slide.shapes.add_textbox(Inches(0.8), Inches(6.55), Inches(11.733), Inches(0.4))
                cp = cbox.text_frame.paragraphs[0]
                cp.alignment = PP_ALIGN.CENTER
                cr = cp.add_run()
                cr.text = str(cap)
                set_run_font(cr, 12, color=RGBColor(71, 85, 105))

        elif layout == "image_grid":
            add_slide_header(slide, title, idx, theme_rgb)
            items = images_list[:4]
            if len(items) == 1:
                slots = [(Inches(1.0), Inches(1.3), Inches(11.333), Inches(5.1))]
            elif len(items) == 2:
                slots = [
                    (Inches(0.6), Inches(1.4), Inches(5.85), Inches(4.8)),
                    (Inches(6.88), Inches(1.4), Inches(5.85), Inches(4.8)),
                ]
            else:
                slots = [
                    (Inches(0.6), Inches(1.25), Inches(5.85), Inches(2.4)),
                    (Inches(6.88), Inches(1.25), Inches(5.85), Inches(2.4)),
                    (Inches(0.6), Inches(4.15), Inches(5.85), Inches(2.4)),
                    (Inches(6.88), Inches(4.15), Inches(5.85), Inches(2.4)),
                ]
            for item, (lx, ty, bw, bh) in zip(items, slots):
                iid = item.get("image_id") if isinstance(item, dict) else str(item)
                icap = item.get("caption", "") if isinstance(item, dict) else ""
                ibytes = resolve_cached_image_bytes(iid, source_file_id)
                if ibytes:
                    add_fitted_picture(slide, ibytes, lx, ty, bw, bh)
                if icap:
                    cbox = slide.shapes.add_textbox(lx, ty + bh + Inches(0.05), bw, Inches(0.35))
                    cp = cbox.text_frame.paragraphs[0]
                    cp.alignment = PP_ALIGN.CENTER
                    cr = cp.add_run()
                    cr.text = str(icap)
                    set_run_font(cr, 11, color=RGBColor(71, 85, 105))

        else:
            add_slide_header(slide, title, idx, theme_rgb)
            if bullets:
                add_bullets_box(slide, bullets, Inches(0.7), Inches(1.3), Inches(11.9), Inches(5.5), font_size=16)

        if s.get("notes"):
            slide.notes_slide.notes_text_frame.text = str(s["notes"])

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


def save_generated_deck_sync(spec):
    if not HAS_PPTX:
        raise RuntimeError("python-pptx가 설치되지 않았습니다.")

    filename = str(spec.get("filename") or "presentation.pptx").strip()
    if not filename.lower().endswith(".pptx"):
        filename += ".pptx"

    source_id = spec.get("source_file_id")
    translations = spec.get("translations")
    if source_id and isinstance(translations, dict):
        orig_bytes = load_pptx_cache(source_id)
        if not orig_bytes:
            raise RuntimeError("원본 PPTX 세션 캐시가 만료되었습니다. 파일을 다시 첨부해 요청해 주세요.")
        buf = build_translated_pptx_bytes(orig_bytes, translations)
    else:
        buf = build_pptx_bytes(spec)

    pptx_bytes = buf.getvalue()
    deck_id = uuid.uuid4().hex[:14]
    deck_dir = os.path.join(PPTX_DECK_DIR, deck_id)
    os.makedirs(deck_dir, exist_ok=True)

    pptx_path = os.path.join(deck_dir, "output.pptx")
    with open(pptx_path, "wb") as f:
        f.write(pptx_bytes)

    slide_count = 0
    try:
        png_list = render_office_to_images(pptx_bytes, ".pptx", max_pages=80, fmt="png", zoom=1.4)
        slide_count = len(png_list)
        for idx, png_bytes in enumerate(png_list, start=1):
            with open(os.path.join(deck_dir, f"slide_{idx}.png"), "wb") as f:
                f.write(png_bytes)
    except Exception as re_err:
        print(f"[Warning] Slide PNG preview render failed ({deck_id}): {re_err}", flush=True)
        try:
            prs = Presentation(io.BytesIO(pptx_bytes))
            slide_count = len(prs.slides)
        except Exception:
            slide_count = 0

    meta = {"deck_id": deck_id, "filename": filename, "slide_count": slide_count, "pptx_path": pptx_path}
    with open(os.path.join(deck_dir, "meta.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)
    PPTX_DECK_CACHE[deck_id] = meta
    print(f"[Deck Created] id={deck_id}, filename='{filename}', slides={slide_count}", flush=True)
    return meta


def parse_spec_json(raw_text):
    cleaned = raw_text.strip()
    cleaned = re.sub(r"^```(?:json)?\s*", "", cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r"\s*```$", "", cleaned)
    try:
        return json.loads(cleaned)
    except json.JSONDecodeError:
        m = re.search(r"\{.*\}", cleaned, re.DOTALL)
        if m:
            return json.loads(m.group(0))
        raise


def needs_translation(text):
    t = str(text or "").strip()
    if not t:
        return False
    return bool(re.search(r"[\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]|[A-Za-z]{2,}", t))


async def translate_batch_with_claude(batch_dict, target_lang_name, sem):
    if not batch_dict:
        return {}
    sys_msg = (
        f"You are a technical translator for semiconductor, SMT, PCBA, and QA engineering reports. "
        f"Translate EVERY value in the input JSON object into natural, accurate {target_lang_name}. "
        f"Return ONLY a valid JSON object with the EXACT same keys. Do NOT omit any key. "
        f"Keep part numbers, sample IDs (1#, 18#), units (um, mm, %), dates, and technical acronyms (PCB, PCBA, SEM, EDS, SMT, NG) accurate."
    )
    payload = {
        "model": "claude-sonnet-5-5",
        "max_tokens": 8192,
        "system": sys_msg,
        "output_config": {"effort": "low"},
        "messages": [{"role": "user", "content": json.dumps(batch_dict, ensure_ascii=False)}],
    }
    headers = {"x-api-key": ANTHROPIC_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json"}
    async with sem:
        resp = await http_client.post("https://api.anthropic.com/v1/messages", json=payload, headers=headers)
        if resp.status_code != 200:
            raise RuntimeError(f"번역 API 오류 {resp.status_code}: {resp.text[:300]}")
        txt = "".join(p.get("text", "") for p in resp.json().get("content", []) if p.get("type") == "text")
        return parse_spec_json(txt)


async def translate_pptx_in_batches(orig_bytes, target_lang="ko"):
    lang_map = {"ko": "Korean", "en": "English", "zh": "Chinese", "ja": "Japanese", "vi": "Vietnamese"}
    target_lang_name = lang_map.get(str(target_lang or "ko").lower(), str(target_lang or "Korean"))

    prs = Presentation(io.BytesIO(orig_bytes))
    targets = list(iter_pptx_paragraphs(prs, max_slides=200))
    to_translate = [(tid, p.text.strip()) for _, tid, _, p in targets if needs_translation(p.text)]

    batch_size = 40
    batches = [dict(to_translate[i:i + batch_size]) for i in range(0, len(to_translate), batch_size)]
    sem = asyncio.Semaphore(4)

    results = await asyncio.gather(*(translate_batch_with_claude(b, target_lang_name, sem) for b in batches))
    merged = {}
    for res in results:
        if isinstance(res, dict):
            merged.update(res)

    missing = {tid: txt for tid, txt in to_translate if tid not in merged or not str(merged.get(tid, "")).strip()}
    if missing:
        print(f"[PPTX Batch] 누락 {len(missing)}건 재번역 실행", flush=True)
        for i in range(0, len(missing), batch_size):
            sub_keys = list(missing.keys())[i:i + batch_size]
            sub_dict = {k: missing[k] for k in sub_keys}
            retry_res = await translate_batch_with_claude(sub_dict, target_lang_name, sem)
            if isinstance(retry_res, dict):
                merged.update(retry_res)

    print(f"[PPTX Batch] 전체 {len(to_translate)}문단 중 {len(merged)}문단 번역 완료", flush=True)
    return merged


async def save_translated_deck_async(spec):
    source_id = spec.get("source_file_id")
    orig_bytes = load_pptx_cache(source_id)
    if not orig_bytes:
        raise RuntimeError("원본 PPTX 세션 캐시가 만료되었습니다. 파일을 다시 첨부해 요청해 주세요.")
    translations = await translate_pptx_in_batches(orig_bytes, spec.get("target_lang", "ko"))
    full_spec = {
        "filename": spec.get("filename") or "번역본.pptx",
        "source_file_id": source_id,
        "translations": translations,
    }
    return await asyncio.to_thread(save_generated_deck_sync, full_spec)


# ===== Google(Gemini) 실시간 검색 브릿지 =====
def should_auto_web_search(query_text, has_attachments=False):
    if has_attachments or not query_text:
        return False
    q = str(query_text).strip()
    if len(q) > 300:
        return False
    ql = q.lower()
    if any(w in ql for w in ("번역해", "번역 해")):
        return False
    keywords = (
        "오늘", "금일", "최신", "실시간", "뉴스", "기사", "헤드라인",
        "환율", "주가", "시세", "동향", "검색", "찾아", "알아봐", "단종", "날씨", "현재", "요즘", "최근"
    )
    return any(k in ql for k in keywords)


async def fetch_google_search_context(query_text):
    if not GEMINI_API_KEY:
        return None, [], "⚠️ *(Google 검색 키 미설정으로 일반 AI 지식으로 답변합니다.)*"
    if not str(query_text or "").strip():
        return None, [], None

    url = f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_SEARCH_MODEL}:generateContent"
    headers = {"Content-Type": "application/json", "x-goog-api-key": GEMINI_API_KEY}
    body = {
        "contents": [{
            "parts": [{
                "text": f"다음 질문에 대해 Google 웹 검색을 수행하고, 핵심 사실·최신 수치·날짜를 한국어로 간결하게 요약해 주세요:\n{query_text}"
            }]
        }],
        "tools": [{"google_search": {}}],
    }

    try:
        resp = await http_client.post(url, json=body, headers=headers, timeout=18.0)
        if resp.status_code != 200:
            err_txt = resp.text.lower()
            print(f"[Gemini Search Error {resp.status_code}] {resp.text[:300]}", flush=True)
            if resp.status_code in (402, 403, 429) or any(k in err_txt for k in ("quota", "billing", "exhausted", "limit", "credit")):
                return None, [], "⚠️ *(Google 검색 예산/할당량 소진으로 검색 연결 불가 — 일반 AI 지식으로 답변합니다.)*"
            return None, [], "⚠️ *(Google 검색 일시 오류로 연결 불가 — 일반 AI 지식으로 답변합니다.)*"

        data = resp.json()
        cand = (data.get("candidates") or [{}])[0]
        parts = cand.get("content", {}).get("parts") or []
        summary = "\n".join(p.get("text", "") for p in parts if isinstance(p, dict) and p.get("text")).strip()

        sources = []
        chunks = cand.get("groundingMetadata", {}).get("groundingChunks") or []
        for ch in chunks:
            web = ch.get("web") if isinstance(ch, dict) else None
            if isinstance(web, dict) and web.get("uri"):
                sources.append((web.get("title") or web["uri"], web["uri"]))

        if not summary:
            return None, [], None
        return summary, sources, None
    except Exception as e:
        print(f"[Gemini Search Exception] {e}", flush=True)
        return None, [], "⚠️ *(Google 검색 연결 시간 초과 — 일반 AI 지식으로 답변합니다.)*"


# ===== 엑셀(.xlsx) 생성 엔진 =====
def build_excel_bytes(spec):
    if not openpyxl:
        raise RuntimeError("openpyxl이 설치되지 않았습니다.")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    sheets_spec = spec.get("sheets") or []
    if not sheets_spec:
        sheets_spec = [{"name": "Sheet1", "headers": spec.get("headers", []), "rows": spec.get("rows", [])}]

    hdr_fill = openpyxl.styles.PatternFill("solid", fgColor="1F4E79")
    hdr_font = openpyxl.styles.Font(bold=True, color="FFFFFF", size=11, name="맑은 고딕")
    zebra_fill = openpyxl.styles.PatternFill("solid", fgColor="F8FAFC")
    thin_border = openpyxl.styles.Border(
        left=openpyxl.styles.Side(style="thin", color="CBD5E1"),
        right=openpyxl.styles.Side(style="thin", color="CBD5E1"),
        top=openpyxl.styles.Side(style="thin", color="CBD5E1"),
        bottom=openpyxl.styles.Side(style="thin", color="CBD5E1"),
    )

    for s_info in sheets_spec:
        s_name = re.sub(r"[\\/*?:\[\]]", "_", str(s_info.get("name") or "Sheet"))[:30]
        ws = wb.create_sheet(title=s_name)
        headers = s_info.get("headers") or []
        rows = s_info.get("rows") or []

        if headers:
            ws.append(headers)
            for c_i in range(1, len(headers) + 1):
                c = ws.cell(row=1, column=c_i)
                c.fill = hdr_fill
                c.font = hdr_font
                c.alignment = openpyxl.styles.Alignment(horizontal="center", vertical="center")
                c.border = thin_border
            ws.row_dimensions[1].height = 26

        start_r = 2 if headers else 1
        for r_offset, r_data in enumerate(rows):
            r_idx = start_r + r_offset
            row_vals = []
            for v in r_data:
                if isinstance(v, str) and not v.startswith("="):
                    clean_v = v.replace(",", "").strip()
                    try:
                        v = int(clean_v) if clean_v.isdigit() else float(clean_v)
                    except ValueError:
                        pass
                row_vals.append(v)
            ws.append(row_vals)

            is_zebra = (r_offset % 2 == 1)
            for c_i, v in enumerate(row_vals, start=1):
                c = ws.cell(row=r_idx, column=c_i)
                c.border = thin_border
                c.font = openpyxl.styles.Font(name="맑은 고딕", size=10)
                if is_zebra:
                    c.fill = zebra_fill
                if isinstance(v, (int, float)):
                    c.alignment = openpyxl.styles.Alignment(horizontal="right", vertical="center")
                    c.number_format = "#,##0.00" if isinstance(v, float) else "#,##0"
                elif isinstance(v, str) and v.startswith("="):
                    c.alignment = openpyxl.styles.Alignment(horizontal="right", vertical="center")
                else:
                    c.alignment = openpyxl.styles.Alignment(vertical="center")

        ws.freeze_panes = "A2" if headers else "A1"
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=8)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 12), 40)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def save_generated_excel_sync(spec):
    buf = build_excel_bytes(spec)
    excel_bytes = buf.getvalue()
    file_id = uuid.uuid4().hex[:14]
    filename = str(spec.get("filename") or "data.xlsx").strip()
    if not filename.lower().endswith(".xlsx"):
        filename += ".xlsx"
    path = os.path.join(EXCEL_DECK_DIR, f"{file_id}.xlsx")
    with open(path, "wb") as f:
        f.write(excel_bytes)
    meta = {"file_id": file_id, "filename": filename, "path": path, "sheets": len(spec.get("sheets") or [1])}
    with open(os.path.join(EXCEL_DECK_DIR, f"{file_id}.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)
    EXCEL_DECK_CACHE[file_id] = meta
    print(f"[Excel Created] id={file_id}, filename='{filename}'", flush=True)
    return meta


# ===== 워드(.docx) 생성 엔진 =====
def build_docx_bytes(spec):
    if not HAS_DOCX:
        raise RuntimeError("python-docx가 설치되지 않았습니다.")
    doc = Document()
    for s in doc.sections:
        s.top_margin = DocxInches(0.9)
        s.bottom_margin = DocxInches(0.9)
        s.left_margin = DocxInches(0.9)
        s.right_margin = DocxInches(0.9)

    navy = DocxRGBColor(31, 78, 121)
    title_text = spec.get("title") or "업무 보고서"
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.LEFT
    trun = tp.add_run(title_text)
    trun.font.name = "맑은 고딕"
    trun.font.size = DocxPt(20)
    trun.font.bold = True
    trun.font.color.rgb = navy

    subtitle = spec.get("subtitle") or ""
    if subtitle:
        sp = doc.add_paragraph()
        srun = sp.add_run(subtitle)
        srun.font.name = "맑은 고딕"
        srun.font.size = DocxPt(10.5)
        srun.font.color.rgb = DocxRGBColor(100, 116, 139)

    doc.add_paragraph().paragraph_format.space_after = DocxPt(4)

    for sec in spec.get("sections") or []:
        h_text = sec.get("heading") or ""
        if h_text:
            hp = doc.add_paragraph()
            hp.paragraph_format.space_before = DocxPt(12)
            hp.paragraph_format.space_after = DocxPt(4)
            hrun = hp.add_run(h_text)
            hrun.font.name = "맑은 고딕"
            hrun.font.size = DocxPt(13)
            hrun.font.bold = True
            hrun.font.color.rgb = navy

        for p_text in sec.get("paragraphs") or []:
            p = doc.add_paragraph()
            p.paragraph_format.line_spacing = 1.25
            p.paragraph_format.space_after = DocxPt(5)
            prun = p.add_run(str(p_text))
            prun.font.name = "맑은 고딕"
            prun.font.size = DocxPt(10)

        tbl_data = sec.get("table")
        if tbl_data:
            hdrs = tbl_data.get("headers") or []
            rows = tbl_data.get("rows") or []
            all_rows = ([hdrs] if hdrs else []) + rows
            col_cnt = len(all_rows[0]) if all_rows else 0
            if all_rows and col_cnt > 0:
                tbl = doc.add_table(rows=len(all_rows), cols=col_cnt)
                tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
                tbl.style = "Table Grid"
                for r_idx, r_vals in enumerate(all_rows):
                    is_hdr = (r_idx == 0 and bool(hdrs))
                    for c_idx in range(col_cnt):
                        val = r_vals[c_idx] if c_idx < len(r_vals) else ""
                        cell = tbl.cell(r_idx, c_idx)
                        cell.text = str(val if val is not None else "")
                        cp = cell.paragraphs[0]
                        if cp.runs:
                            crun = cp.runs[0]
                            crun.font.name = "맑은 고딕"
                            crun.font.size = DocxPt(9.5 if not is_hdr else 10)
                            crun.font.bold = is_hdr
                        if is_hdr:
                            shading = parse_xml(r'<w:shd {} w:fill="1F4E79"/>'.format(nsdecls('w')))
                            cell._tc.get_or_add_tcPr().append(shading)
                            if cp.runs:
                                cp.runs[0].font.color.rgb = DocxRGBColor(255, 255, 255)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf


def save_generated_docx_sync(spec):
    buf = build_docx_bytes(spec)
    docx_bytes = buf.getvalue()
    file_id = uuid.uuid4().hex[:14]
    filename = str(spec.get("filename") or "document.docx").strip()
    if not filename.lower().endswith(".docx"):
        filename += ".docx"

    deck_dir = os.path.join(DOCX_DECK_DIR, file_id)
    os.makedirs(deck_dir, exist_ok=True)
    docx_path = os.path.join(deck_dir, "output.docx")
    with open(docx_path, "wb") as f:
        f.write(docx_bytes)

    page_count = 1
    try:
        png_list = render_office_to_images(docx_bytes, ".docx", max_pages=30, fmt="png", zoom=1.4)
        page_count = max(1, len(png_list))
        for idx, png_bytes in enumerate(png_list, start=1):
            with open(os.path.join(deck_dir, f"page_{idx}.png"), "wb") as f:
                f.write(png_bytes)
    except Exception as e:
        print(f"[Warning] DOCX preview render failed: {e}", flush=True)

    meta = {"file_id": file_id, "filename": filename, "path": docx_path, "page_count": page_count}
    with open(os.path.join(deck_dir, "meta.json"), "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False)
    DOCX_DECK_CACHE[file_id] = meta
    print(f"[DOCX Created] id={file_id}, filename='{filename}', pages={page_count}", flush=True)
    return meta


def load_deck_meta(deck_id):
    clean_id = re.sub(r"[^0-9a-fA-F]", "", str(deck_id or ""))
    if not clean_id:
        return None
    if clean_id in PPTX_DECK_CACHE:
        return PPTX_DECK_CACHE[clean_id]
    meta_path = os.path.join(PPTX_DECK_DIR, clean_id, "meta.json")
    if os.path.isfile(meta_path):
        with open(meta_path, "r", encoding="utf-8") as f:
            meta = json.load(f)
        PPTX_DECK_CACHE[clean_id] = meta
        return meta
    return None


def load_excel_meta(file_id):
    clean_id = re.sub(r"[^0-9a-fA-F]", "", str(file_id or ""))
    if not clean_id:
        return None
    if clean_id in EXCEL_DECK_CACHE:
        return EXCEL_DECK_CACHE[clean_id]
    meta_path = os.path.join(EXCEL_DECK_DIR, f"{clean_id}.json")
    if os.path.isfile(meta_path):
        with open(meta_path, "r", encoding="utf-8") as f:
            meta = json.load(f)
        EXCEL_DECK_CACHE[clean_id] = meta
        return meta
    path = os.path.join(EXCEL_DECK_DIR, f"{clean_id}.xlsx")
    if os.path.isfile(path):
        return {"file_id": clean_id, "filename": "data.xlsx", "path": path}
    return None


def load_docx_meta(file_id):
    clean_id = re.sub(r"[^0-9a-fA-F]", "", str(file_id or ""))
    if not clean_id:
        return None
    if clean_id in DOCX_DECK_CACHE:
        return DOCX_DECK_CACHE[clean_id]
    meta_path = os.path.join(DOCX_DECK_DIR, clean_id, "meta.json")
    if os.path.isfile(meta_path):
        with open(meta_path, "r", encoding="utf-8") as f:
            meta = json.load(f)
        DOCX_DECK_CACHE[clean_id] = meta
        return meta
    path = os.path.join(DOCX_DECK_DIR, clean_id, "output.docx")
    if os.path.isfile(path):
        return {"file_id": clean_id, "filename": "document.docx", "path": path, "page_count": 1}
    return None


# ===== 다운로드 및 미리보기 API =====
@app.get("/download-pptx/{deck_id}")
async def download_pptx_by_id(deck_id: str):
    meta = load_deck_meta(deck_id)
    if not meta or not os.path.isfile(meta["pptx_path"]):
        return HTMLResponse(
            status_code=404,
            content="<html><body style='font-family:sans-serif;padding:40px;'><h3>⚠️ 파일이 만료되었거나 찾을 수 없습니다.</h3><p>채팅창에서 다시 생성을 요청해 주세요.</p></body></html>",
        )
    filename = meta["filename"]
    safe_ascii = re.sub(r"[^A-Za-z0-9._-]", "_", filename) or "presentation.pptx"
    if safe_ascii == ".pptx":
        safe_ascii = "presentation.pptx"
    with open(meta["pptx_path"], "rb") as f:
        data = f.read()
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={
            "Content-Disposition": f"attachment; filename=\"{safe_ascii}\"; filename*=UTF-8''{quote(filename)}",
            "Cache-Control": "no-store",
            "Access-Control-Allow-Origin": "*",
        },
    )


@app.get("/download-pptx-pdf/{deck_id}")
async def download_pptx_as_pdf(deck_id: str):
    meta = load_deck_meta(deck_id)
    if not meta or not os.path.isfile(meta["pptx_path"]):
        return HTMLResponse(status_code=404, content="<h3>⚠️ 파일이 만료되었거나 찾을 수 없습니다.</h3>")
    with open(meta["pptx_path"], "rb") as f:
        pptx_bytes = f.read()
    pdf_bytes = await asyncio.to_thread(soffice_convert, pptx_bytes, ".pptx", "pdf", 60)
    pdf_name = re.sub(r"\.pptx?$", "", meta["filename"], flags=re.IGNORECASE) + ".pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f"attachment; filename=\"slides.pdf\"; filename*=UTF-8''{quote(pdf_name)}"},
    )


@app.get("/preview/{deck_id}/slide/{slide_num}.png")
async def get_preview_slide_png(deck_id: str, slide_num: int):
    clean_id = re.sub(r"[^0-9a-fA-F]", "", str(deck_id or ""))
    png_path = os.path.join(PPTX_DECK_DIR, clean_id, f"slide_{slide_num}.png")
    if not os.path.isfile(png_path):
        return Response(status_code=404, content=b"Slide image not found")
    with open(png_path, "rb") as f:
        data = f.read()
    return Response(
        content=data,
        media_type="image/png",
        headers={
            "Cache-Control": "public, max-age=3600",
            "Access-Control-Allow-Origin": "*",
            "Cross-Origin-Resource-Policy": "cross-origin",
        },
    )


@app.get("/preview/{deck_id}")
async def preview_deck_page(deck_id: str):
    meta = load_deck_meta(deck_id)
    if not meta:
        return HTMLResponse(status_code=404, content="<h3>미리보기 세션이 만료되었습니다.</h3>")
    filename_esc = html_lib.escape(meta["filename"])
    count = int(meta.get("slide_count") or 0)
    slide_urls = [f"/preview/{meta['deck_id']}/slide/{i}.png" for i in range(1, count + 1)]
    slides_json = json.dumps(slide_urls)
    download_url = f"/download-pptx/{meta['deck_id']}"

    html_content = f"""<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>{filename_esc} - PPTX 미리보기</title>
<style>
  * {{ box-sizing: border-box; }}
  body {{ margin:0; font-family: 'Malgun Gothic', sans-serif; background:#0f172a; color:#f8fafc; }}
  .topbar {{ display:flex; align-items:center; justify-content:space-between; gap:12px; padding:12px 24px; background:#1e293b; border-bottom:1px solid #334155; flex-wrap:wrap; }}
  .title {{ font-size:16px; font-weight:700; }}
  .badge {{ font-size:12px; background:#334155; color:#cbd5e1; padding:3px 10px; border-radius:999px; }}
  .btn {{ border:none; border-radius:8px; padding:9px 16px; font-size:14px; font-weight:600; cursor:pointer; text-decoration:none; display:inline-flex; align-items:center; gap:6px; }}
  .btn-dl {{ background:#2563eb; color:#fff; }}
  .btn-pdf {{ background:#dc2626; color:#fff; }}
  .btn-sec {{ background:#334155; color:#f1f5f9; }}
  .stage {{ max-width:1180px; margin:24px auto; padding:0 20px; text-align:center; }}
  .slide-frame {{ background:#1e293b; border:1px solid #334155; border-radius:12px; padding:12px; box-shadow:0 20px 45px rgba(0,0,0,0.45); }}
  .slide-frame img {{ width:100%; max-height:76vh; object-fit:contain; border-radius:6px; background:#fff; }}
  .nav {{ margin-top:16px; display:flex; justify-content:center; align-items:center; gap:16px; }}
  .thumbs {{ display:grid; grid-template-columns:repeat(auto-fill, minmax(220px, 1fr)); gap:14px; margin-top:24px; text-align:left; }}
  .thumb {{ background:#1e293b; border:2px solid transparent; border-radius:8px; padding:6px; cursor:pointer; }}
  .thumb.active {{ border-color:#3b82f6; }}
  .thumb img {{ width:100%; border-radius:4px; display:block; background:#fff; }}
  .thumb span {{ display:block; font-size:12px; color:#94a3b8; margin-top:4px; text-align:center; }}
</style>
</head>
<body>
  <div class="topbar">
    <div class="title">📊 {filename_esc} <span class="badge">총 {count}슬라이드</span></div>
    <div style="display:flex;gap:10px;">
      <button class="btn btn-sec" onclick="toggleGrid()">⊞ 전체 보기</button>
      <a class="btn btn-dl" href="{download_url}" download>⬇ PPTX 다운로드</a>
      <a class="btn btn-pdf" href="/download-pptx-pdf/{meta['deck_id']}" download>📕 PDF 다운로드</a>
    </div>
  </div>
  <div class="stage">
    <div id="singleView">
      <div class="slide-frame"><img id="mainImg" src="" alt="슬라이드 미리보기"></div>
      <div class="nav">
        <button class="btn btn-sec" onclick="prevSlide()">◀ 이전</button>
        <span id="counter" style="font-size:15px;font-weight:600;">1 / {count}</span>
        <button class="btn btn-sec" onclick="nextSlide()">다음 ▶</button>
      </div>
    </div>
    <div id="gridView" class="thumbs" style="display:none;"></div>
  </div>
  <script>
    const slides = {slides_json};
    let idx = 0, isGrid = false;
    const mainImg = document.getElementById('mainImg'), counter = document.getElementById('counter');
    const singleView = document.getElementById('singleView'), gridView = document.getElementById('gridView');
    function render() {{
      if (!slides.length) return;
      mainImg.src = slides[idx];
      counter.textContent = (idx + 1) + ' / ' + slides.length;
      document.querySelectorAll('.thumb').forEach((el, i) => el.classList.toggle('active', i === idx));
    }}
    function prevSlide() {{ if (idx > 0) {{ idx--; render(); }} }}
    function nextSlide() {{ if (idx < slides.length - 1) {{ idx++; render(); }} }}
    function toggleGrid() {{
      isGrid = !isGrid;
      singleView.style.display = isGrid ? 'none' : 'block';
      gridView.style.display = isGrid ? 'grid' : 'none';
    }}
    slides.forEach((url, i) => {{
      const d = document.createElement('div');
      d.className = 'thumb';
      d.innerHTML = '<img src="' + url + '"><span>슬라이드 ' + (i + 1) + '</span>';
      d.onclick = () => {{ idx = i; toggleGrid(); render(); }};
      gridView.appendChild(d);
    }});
    document.addEventListener('keydown', (e) => {{
      if (e.key === 'ArrowLeft') prevSlide();
      if (e.key === 'ArrowRight') nextSlide();
    }});
    render();
  </script>
</body>
</html>"""
    return HTMLResponse(content=html_content)


@app.get("/download-excel/{file_id}")
async def download_excel_by_id(file_id: str):
    meta = load_excel_meta(file_id)
    if not meta or not os.path.isfile(meta["path"]):
        return HTMLResponse(status_code=404, content="<h3>파일이 만료되었습니다. 다시 생성을 요청해 주세요.</h3>")
    filename = meta["filename"]
    safe_ascii = re.sub(r"[^A-Za-z0-9._-]", "_", filename) or "data.xlsx"
    with open(meta["path"], "rb") as f:
        data = f.read()
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=\"{safe_ascii}\"; filename*=UTF-8''{quote(filename)}", "Access-Control-Allow-Origin": "*"},
    )


@app.get("/preview-excel/{file_id}")
async def preview_excel_page(file_id: str):
    meta = load_excel_meta(file_id)
    if not meta or not os.path.isfile(meta["path"]) or not openpyxl:
        return HTMLResponse(status_code=404, content="<h3>미리보기 파일을 찾을 수 없습니다.</h3>")
    wb = openpyxl.load_workbook(meta["path"], data_only=False)
    sheets_html = []
    for sname in wb.sheetnames:
        ws = wb[sname]
        rows_html = []
        for r_i, row in enumerate(ws.iter_rows(values_only=True)):
            if r_i > 200:
                rows_html.append("<tr><td colspan='20'>... (최대 200행 미리보기)</td></tr>")
                break
            tag = "th" if r_i == 0 else "td"
            cells = "".join(f"<{tag}>{html_lib.escape(str(v if v is not None else ''))}</{tag}>" for v in row)
            rows_html.append(f"<tr>{cells}</tr>")
        sheets_html.append(f"<h3>📄 {html_lib.escape(sname)}</h3><table>{''.join(rows_html)}</table>")
    wb.close()
    fname_esc = html_lib.escape(meta["filename"])
    return HTMLResponse(f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">
<title>{fname_esc} 미리보기</title>
<style>
  body {{ margin:0; font-family:'Malgun Gothic',sans-serif; background:#f8fafc; color:#0f172a; }}
  .bar {{ background:#1e3a5f; color:#fff; padding:12px 22px; display:flex; justify-content:space-between; align-items:center; }}
  .btn {{ background:#16a34a; color:#fff; padding:8px 16px; border-radius:8px; text-decoration:none; font-weight:700; font-size:13px; }}
  .wrap {{ padding:20px; overflow:auto; }}
  table {{ border-collapse:collapse; background:#fff; margin-bottom:24px; font-size:13px; width:100%; }}
  th, td {{ border:1px solid #cbd5e1; padding:8px 12px; text-align:left; }}
  th {{ background:#1F4E79; color:#fff; }}
  tr:nth-child(even) td {{ background:#f8fafc; }}
</style></head><body>
<div class="bar"><b>📊 {fname_esc}</b><a class="btn" href="/download-excel/{meta['file_id']}">⬇ 엑셀(.xlsx) 다운로드</a></div>
<div class="wrap">{''.join(sheets_html)}</div></body></html>""")


@app.get("/download-docx/{file_id}")
async def download_docx_by_id(file_id: str):
    meta = load_docx_meta(file_id)
    if not meta or not os.path.isfile(meta["path"]):
        return HTMLResponse(status_code=404, content="<h3>파일이 만료되었습니다. 다시 생성을 요청해 주세요.</h3>")
    filename = meta["filename"]
    safe_ascii = re.sub(r"[^A-Za-z0-9._-]", "_", filename) or "document.docx"
    with open(meta["path"], "rb") as f:
        data = f.read()
    return Response(
        content=data,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        headers={"Content-Disposition": f"attachment; filename=\"{safe_ascii}\"; filename*=UTF-8''{quote(filename)}", "Access-Control-Allow-Origin": "*"},
    )


@app.get("/download-docx-pdf/{file_id}")
async def download_docx_as_pdf(file_id: str):
    meta = load_docx_meta(file_id)
    if not meta or not os.path.isfile(meta["path"]):
        return HTMLResponse(status_code=404, content="<h3>파일이 만료되었습니다.</h3>")
    with open(meta["path"], "rb") as f:
        docx_bytes = f.read()
    pdf_bytes = await asyncio.to_thread(soffice_convert, docx_bytes, ".docx", "pdf", 60)
    pdf_name = re.sub(r"\.docx?$", "", meta["filename"], flags=re.IGNORECASE) + ".pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f"attachment; filename=\"document.pdf\"; filename*=UTF-8''{quote(pdf_name)}"},
    )


@app.get("/preview-docx/{file_id}/page/{page_num}.png")
async def get_preview_docx_png(file_id: str, page_num: int):
    clean_id = re.sub(r"[^0-9a-fA-F]", "", str(file_id or ""))
    p = os.path.join(DOCX_DECK_DIR, clean_id, f"page_{page_num}.png")
    if not os.path.isfile(p):
        return Response(status_code=404, content=b"")
    with open(p, "rb") as f:
        return Response(content=f.read(), media_type="image/png", headers={"Access-Control-Allow-Origin": "*", "Cross-Origin-Resource-Policy": "cross-origin"})


@app.get("/preview-docx/{file_id}")
async def preview_docx_page(file_id: str):
    meta = load_docx_meta(file_id)
    if not meta:
        return HTMLResponse(status_code=404, content="<h3>미리보기 세션이 만료되었습니다.</h3>")
    count = int(meta.get("page_count") or 1)
    fname_esc = html_lib.escape(meta["filename"])
    imgs = "".join(
        f"<div style='margin:0 auto 20px;max-width:850px;background:#fff;padding:12px;border-radius:8px;box-shadow:0 4px 20px rgba(0,0,0,0.3);'>"
        f"<img src='/preview-docx/{meta['file_id']}/page/{i}.png' style='width:100%;display:block;'>"
        f"<div style='text-align:center;color:#64748b;font-size:12px;margin-top:6px;'>{i} / {count} 페이지</div></div>"
        for i in range(1, count + 1)
    )
    return HTMLResponse(f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8"><title>{fname_esc} 미리보기</title>
<style>body{{margin:0;font-family:'Malgun Gothic',sans-serif;background:#1e293b;}}.bar{{background:#0f172a;color:#fff;padding:12px 24px;display:flex;justify-content:space-between;align-items:center;position:sticky;top:0;}}.btn{{padding:8px 14px;border-radius:8px;text-decoration:none;color:#fff;font-weight:700;font-size:13px;}}</style>
</head><body>
<div class="bar"><b>📘 {fname_esc} (총 {count}p)</b><div style="display:flex;gap:8px;"><a class="btn" style="background:#2563eb;" href="/download-docx/{meta['file_id']}">⬇ 워드(.docx)</a><a class="btn" style="background:#dc2626;" href="/download-docx-pdf/{meta['file_id']}">📕 PDF</a></div></div>
<div style="padding:24px;">{imgs}</div></body></html>""")


@app.post("/generate-pptx")
async def generate_pptx(request: Request):
    if not HAS_PPTX:
        return JSONResponse(status_code=500, content={"error": "python-pptx가 설치되지 않았습니다."})
    try:
        raw_body = await request.body()
        ctype = request.headers.get("content-type", "").lower()
        if "application/json" in ctype:
            spec = json.loads(raw_body.decode("utf-8"))
        elif "multipart/form-data" in ctype:
            m = re.search(rb'name="payload"\r?\n\r?\n(.*?)\r?\n--', raw_body, re.DOTALL)
            if not m:
                return JSONResponse(status_code=400, content={"error": "payload 데이터가 비어 있습니다."})
            spec = json.loads(m.group(1).decode("utf-8"))
        else:
            parsed_qs = parse_qs(raw_body.decode("utf-8"), keep_blank_values=True)
            payload_str = parsed_qs.get("payload", [""])[0].strip()
            if not payload_str:
                return JSONResponse(status_code=400, content={"error": "payload 데이터가 비어 있습니다."})
            spec = json.loads(payload_str)

        if spec.get("action") == "translate" and spec.get("source_file_id"):
            meta = await save_translated_deck_async(spec)
        else:
            meta = await asyncio.to_thread(save_generated_deck_sync, spec)
        return await download_pptx_by_id(meta["deck_id"])
    except Exception as e:
        print(f"[PPTX Error] {e}", flush=True)
        return HTMLResponse(status_code=400, content=f"<h3>PPTX 생성 오류: {html_lib.escape(str(e))}</h3>")


def decode_text_bytes(raw_bytes):
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def format_anthropic_http_error(status_code, raw_body):
    lower = raw_body.lower()
    if status_code == 413 or "request_too_large" in lower:
        return "⚠️ **[오류 413 - 업로드 용량 초과]** 첨부된 파일/이미지 총 용량이 클로드 허용치(32MB)를 초과했습니다."
    if status_code == 400:
        if "prompt is too long" in lower or "too many tokens" in lower:
            return "⚠️ **[오류 400 - 대화 분량 초과]** 허용 한도를 넘었습니다. **[새 채팅]**을 열어 진행해 주세요."
        return f"⚠️ **[오류 400 - 요청 형식 오류]** {raw_body}"
    if status_code in (401, 403):
        return "⚠️ **[오류 401 - API 인증 실패]** ANTHROPIC_API_KEY가 유효하지 않습니다."
    if status_code == 429:
        return "⚠️ **[오류 429 - 사용량 한도 초과]** 단시간 요청이 너무 많습니다. 30초 후 다시 시도해 주세요."
    if status_code in (500, 502, 503, 529):
        return f"⚠️ **[오류 {status_code} - 클로드 서버 혼잡]** 본사 서버 과부하 상태입니다."
    return f"⚠️ **[클로드 API 오류 {status_code}]** {raw_body}"


def convert_pdf_base64_to_parts(b64_str, filename="document.pdf"):
    try:
        pdf_bytes = base64.b64decode(b64_str.strip())
        if not pdf_bytes.startswith(b"%PDF"):
            return [{"type": "text", "text": f"⚠️ '{filename}'은 올바른 PDF 형식이 아닙니다."}]
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        if doc.needs_pass and not doc.authenticate(""):
            doc.close()
            return [{"type": "text", "text": f"⚠️ '{filename}' 암호가 걸려 있습니다."}]
        num_pages = len(doc)
        parts = []
        try:
            for idx, page in enumerate(doc, start=1):
                page_text = page.get_text("text").strip()
                # 3p 이상 다중 PDF에서 텍스트가 충분하면 이미지 대신 텍스트로 추출해 토큰 대폭 절감
                if num_pages > 2 and len(page_text) >= 120:
                    parts.append({"type": "text", "text": f"[{filename} - {idx}p]\n{page_text}"})
                    continue
                # 1~2p CAD 도면은 선명한 PNG 유지, 3p 이상 스캔 페이지는 경량 JPEG로 토큰 절감
                use_png = num_pages <= 2
                zooms = (1.6, 1.3, 1.0) if use_png else (1.15, 0.95, 0.8)
                for zoom in zooms:
                    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                    img_bytes = pix.tobytes("png") if use_png else pix.tobytes("jpeg", jpg_quality=78)
                    if len(img_bytes) <= 4_500_000 or zoom == zooms[-1]:
                        parts.append({
                            "type": "image",
                            "source": {
                                "type": "base64",
                                "media_type": "image/png" if use_png else "image/jpeg",
                                "data": base64.b64encode(img_bytes).decode("utf-8"),
                            },
                        })
                        break
        finally:
            doc.close()
        return parts
    except Exception as e:
        return [{"type": "text", "text": f"⚠️ [PDF 읽기 실패] {filename}: {e}"}]


def convert_xlsx_base64_to_text(b64_str, filename="excel.xlsx", max_rows=500):
    if not openpyxl:
        return f"⚠️ [서버 설정 오류] openpyxl 미설치 ({filename})"
    try:
        wb = openpyxl.load_workbook(io.BytesIO(base64.b64decode(b64_str.strip())), data_only=True, read_only=True)
        sections = []
        try:
            for sname in wb.sheetnames:
                rows = []
                for idx, row in enumerate(wb[sname].iter_rows(values_only=True), start=1):
                    if idx > max_rows:
                        rows.append(f"... (최대 {max_rows}행까지만 추출)")
                        break
                    cleaned = [("" if v is None else str(v).replace("\n", " ").strip()) for v in row]
                    while cleaned and cleaned[-1] == "":
                        cleaned.pop()
                    if any(cleaned):
                        rows.append(f"Row {idx}: " + " | ".join(cleaned))
                if rows:
                    sections.append(f"[시트: {sname}]\n" + "\n".join(rows))
        finally:
            wb.close()
        return f"[첨부 엑셀: {filename}]\n" + ("\n\n".join(sections) if sections else "(빈 시트)")
    except Exception as e:
        return f"⚠️ [엑셀 읽기 실패] {filename}: {e}"


def convert_xls_base64_to_text(b64_str, filename="excel.xls", max_rows=500):
    try:
        raw = base64.b64decode(b64_str.strip())
        if xlrd:
            try:
                wb = xlrd.open_workbook(file_contents=raw)
                sections = []
                for sh in wb.sheets():
                    rows = []
                    for r in range(min(sh.nrows, max_rows)):
                        cleaned = [str(sh.cell_value(r, c)).replace("\n", " ").strip() for c in range(sh.ncols)]
                        while cleaned and cleaned[-1] == "":
                            cleaned.pop()
                        if any(cleaned):
                            rows.append(f"Row {r + 1}: " + " | ".join(cleaned))
                    if sh.nrows > max_rows:
                        rows.append(f"... (최대 {max_rows}행까지만 추출)")
                    if rows:
                        sections.append(f"[시트: {sh.name}]\n" + "\n".join(rows))
                return f"[첨부 엑셀: {filename}]\n" + ("\n\n".join(sections) if sections else "(빈 시트)")
            except Exception:
                pass
        decoded = decode_text_bytes(raw)
        if any(tag in decoded[:1000].lower() for tag in ("<table", "<html", "<tr")):
            parser = SimpleHTMLTableParser()
            parser.feed(decoded)
            rows = [f"Row {i + 1}: " + " | ".join(r) for i, r in enumerate(parser.rows[:max_rows])]
            return f"[첨부 엑셀(HTML): {filename}]\n" + ("\n".join(rows) if rows else decoded[:15000])
        return f"[첨부 엑셀: {filename}]\n" + "\n".join(decoded.splitlines()[:max_rows])
    except Exception as e:
        return f"⚠️ [구형 엑셀 읽기 실패] {filename}: {e}"


def convert_csv_base64_to_text(b64_str, filename="data.csv"):
    try:
        return f"[첨부 파일: {filename}]\n{decode_text_bytes(base64.b64decode(b64_str.strip()))}"
    except Exception as e:
        return f"⚠️ [파일 읽기 실패] {filename}: {e}"


def convert_ppt_or_pptx_base64_to_parts(b64_str, filename="presentation.pptx", is_legacy_ppt=False, max_slides=100):
    if not HAS_PPTX:
        return [{"type": "text", "text": f"⚠️ [서버 설정 오류] python-pptx 미설치 ({filename})"}]
    try:
        raw_bytes = base64.b64decode(b64_str.strip())
        if is_legacy_ppt or raw_bytes.startswith(b"\xd0\xcf\x11\xe0"):
            pptx_bytes = soffice_convert(raw_bytes, ".ppt", "pptx", timeout_sec=60)
        else:
            pptx_bytes = raw_bytes

        source_id = save_pptx_cache(pptx_bytes)
        prs = Presentation(io.BytesIO(pptx_bytes))
        img_info_lines = extract_pptx_images(prs, source_id, max_slides=max_slides)

        slides_map = {}
        for s_idx, tid, kind, p in iter_pptx_paragraphs(prs, max_slides=max_slides):
            slides_map.setdefault(s_idx, []).append(f"[{tid}] ({kind}) {p.text.strip()}")

        sections = []
        total_slides = len(prs.slides)
        for s_idx in range(1, min(total_slides, max_slides) + 1):
            lines = slides_map.get(s_idx, [])
            if lines:
                sections.append(f"[슬라이드 {s_idx}]\n" + "\n".join(lines))
        if total_slides > max_slides:
            sections.append(f"... (최대 {max_slides}슬라이드까지만 추출)")

        img_section = (
            "[추출된 내부 이미지 목록 - 새 PPT 제작 시 image_id로 재사용 가능]\n" + "\n".join(img_info_lines)
            if img_info_lines else "[추출된 내부 이미지 없음]"
        )

        header_note = (
            f"[첨부 PPT: {filename} | SOURCE_FILE_ID: {source_id} | 총 {total_slides}슬라이드]\n"
            f"※ 이 PPT 전체의 번역본 다운로드를 요청받으면 문단을 직접 나열하지 말고 반드시 "
            f"<pptx_spec>{{\"action\":\"translate\",\"source_file_id\":\"{source_id}\",\"target_lang\":\"ko\",\"filename\":\"번역본.pptx\"}}</pptx_spec> 한 줄만 출력하십시오. "
            f"(서버가 모든 슬라이드·표·텍스트박스를 100% 빠짐없이 분할 병렬 번역하며 원본 서식과 이미지를 유지합니다.)\n"
            f"※ 특정 문구만 수정하거나 이미지를 활용한 새 PPT 제작 시에는 translations 또는 slides 방식을 사용하십시오."
        )
        full_text = header_note + "\n\n" + img_section + "\n\n" + ("\n\n".join(sections) if sections else "(텍스트 없음)")
        parts = [{"type": "text", "text": full_text}]

        # 이미지 입력 토큰 절감: 시각 슬라이드 스냅샷은 최대 15장, 경량 배율(0.95 / 0.75) JPEG 75로 전송
        try:
            vis_limit = min(total_slides, 15)
            zoom = 0.95 if total_slides <= 6 else 0.75
            slide_imgs = render_office_to_images(pptx_bytes, ".pptx", max_pages=vis_limit, fmt="jpeg", zoom=zoom, jpg_quality=75)
            for s_i, img_bytes in enumerate(slide_imgs, start=1):
                parts.append({"type": "text", "text": f"[슬라이드 {s_i} 시각 화면]"})
                parts.append({
                    "type": "image",
                    "source": {"type": "base64", "media_type": "image/jpeg", "data": base64.b64encode(img_bytes).decode("utf-8")},
                })
        except Exception as ve:
            print(f"[Warning] PPT visual render failed: {ve}", flush=True)

        return parts
    except Exception as e:
        return [{"type": "text", "text": f"⚠️ [PPT 읽기 실패] {filename}: {e}"}]


def extract_part_url_and_name(part, p_type):
    fname = part.get("filename", "") or ""
    if p_type in ("image_url", "image"):
        img = part.get("image_url")
        url = img.get("url", "") if isinstance(img, dict) else (img if isinstance(img, str) else part.get("url", ""))
        return url, fname
    if p_type == "file":
        f = part.get("file", {})
        return f.get("file_data", "") or f.get("url", ""), f.get("filename", "") or fname
    if p_type == "input_file":
        return part.get("file_data", "") or part.get("file_url", ""), fname
    if p_type == "document":
        src = part.get("source", {})
        url = f"data:{src.get('media_type', 'application/pdf')};base64,{src['data']}" if src.get("data") else ""
        return url, part.get("title", "") or fname
    return "", fname


def format_deck_markdown(meta):
    did = meta["deck_id"]
    fname = meta["filename"]
    scount = meta.get("slide_count", 0)
    return (
        f"\n\n---\n✅ **PPTX 생성이 완료되었습니다!** (`{fname}`, 총 {scount}슬라이드)\n\n"
        f"- 🖥️ **[슬라이드 전체 미리보기 열기]({PUBLIC_BASE_URL}/preview/{did})**\n"
        f"- ⬇️ **[{fname} 바로 다운로드]({PUBLIC_BASE_URL}/download-pptx/{did})**\n"
        f"- 📕 **[PDF로 다운로드]({PUBLIC_BASE_URL}/download-pptx-pdf/{did})**\n\n"
        + (f"![슬라이드 1 미리보기]({PUBLIC_BASE_URL}/preview/{did}/slide/1.png)\n\n" if scount >= 1 else "")
    )


def format_excel_markdown(meta):
    fid = meta["file_id"]
    fname = meta["filename"]
    return (
        f"\n\n---\n✅ **엑셀(.xlsx) 생성이 완료되었습니다!** (`{fname}`)\n\n"
        f"- 📊 **[엑셀 표 미리보기]({PUBLIC_BASE_URL}/preview-excel/{fid})**\n"
        f"- ⬇️ **[{fname} 바로 다운로드]({PUBLIC_BASE_URL}/download-excel/{fid})**\n\n"
    )


def format_docx_markdown(meta):
    fid = meta["file_id"]
    fname = meta["filename"]
    pcount = meta.get("page_count", 1)
    return (
        f"\n\n---\n✅ **워드(.docx) 보고서 생성이 완료되었습니다!** (`{fname}`, 총 {pcount}p)\n\n"
        f"- 🖥️ **[문서 전체 미리보기]({PUBLIC_BASE_URL}/preview-docx/{fid})**\n"
        f"- ⬇️ **[{fname} 바로 다운로드]({PUBLIC_BASE_URL}/download-docx/{fid})**\n"
        f"- 📕 **[PDF로 다운로드]({PUBLIC_BASE_URL}/download-docx-pdf/{fid})**\n\n"
        f"![문서 1p 미리보기]({PUBLIC_BASE_URL}/preview-docx/{fid}/page/1.png)\n\n"
    )


@app.post("/v1/chat/completions")
@app.post("/chat/completions")
@app.post("/v1/v1/chat/completions")
async def chat_completions(request: Request):
    data = await request.json()
    messages = data.get("messages", [])
    stream = data.get("stream", True)
    requested_model = data.get("model", "ric-sonnet-5-5")
    anthropic_model = "claude-sonnet-5-5"
    req_max_tokens = min(max(int(data.get("max_tokens") or 32768), 1024), 65536)

    anthropic_messages = []
    system_prompt = ""
    first_user_text = "새로운 대화"

    for msg in messages:
        role = msg.get("role")
        content = msg.get("content")

        if role == "system":
            if isinstance(content, str):
                system_prompt = content
            elif isinstance(content, list):
                system_prompt = "\n".join(p.get("text", "") for p in content if isinstance(p, dict) and p.get("type") == "text")
            continue

        anthropic_content = []
        if isinstance(content, str):
            if content:
                anthropic_content.append({"type": "text", "text": content})
                if role == "user" and first_user_text == "새로운 대화":
                    first_user_text = content[:20]

        elif isinstance(content, list):
            for part in content:
                if not isinstance(part, dict):
                    continue
                p_type = part.get("type")

                if p_type == "text":
                    t_val = part.get("text", "")
                    if t_val:
                        anthropic_content.append({"type": "text", "text": t_val})
                        if role == "user" and first_user_text == "새로운 대화":
                            first_user_text = t_val[:20]
                    continue

                if p_type not in ("file", "input_file", "document", "image_url", "image"):
                    continue

                raw_url, filename = extract_part_url_and_name(part, p_type)
                if not raw_url:
                    continue

                if raw_url.startswith(("http://", "https://")):
                    try:
                        f_resp = await http_client.get(raw_url)
                        f_resp.raise_for_status()
                        header = f"data:{f_resp.headers.get('content-type', '')};"
                        b64_data = base64.b64encode(f_resp.content).decode("utf-8")
                    except Exception as fe:
                        anthropic_content.append({"type": "text", "text": f"⚠️ [다운로드 실패] '{filename}': {fe}"})
                        continue
                elif "base64," in raw_url:
                    header, b64_data = raw_url.split("base64,", 1)
                else:
                    header, b64_data = "", raw_url

                b64_data = b64_data.strip()
                fname_lower = filename.lower()

                if "application/pdf" in header or b64_data.startswith("JVBERi") or fname_lower.endswith(".pdf"):
                    pdf_parts = await asyncio.to_thread(convert_pdf_base64_to_parts, b64_data, filename or "document.pdf")
                    anthropic_content.extend(pdf_parts)
                    continue

                if "presentationml" in header or fname_lower.endswith((".pptx", ".ppsx", ".potx")):
                    ppt_parts = await asyncio.to_thread(
                        convert_ppt_or_pptx_base64_to_parts, b64_data, filename or "presentation.pptx", False
                    )
                    anthropic_content.extend(ppt_parts)
                    continue

                if "powerpoint" in header or fname_lower.endswith(".ppt"):
                    ppt_parts = await asyncio.to_thread(
                        convert_ppt_or_pptx_base64_to_parts, b64_data, filename or "presentation.ppt", True
                    )
                    anthropic_content.extend(ppt_parts)
                    continue

                if ("spreadsheetml" in header or fname_lower.endswith((".xlsx", ".xlsm")) or (
                    b64_data.startswith("UEsDB") and not fname_lower.endswith((".xls", ".docx", ".pptx", ".ppsx", ".potx", ".zip"))
                    and "wordprocessingml" not in header and "presentationml" not in header
                )):
                    xlsx_text = await asyncio.to_thread(convert_xlsx_base64_to_text, b64_data, filename or "excel.xlsx")
                    anthropic_content.append({"type": "text", "text": xlsx_text})
                    continue

                if ("ms-excel" in header or "msexcel" in header or "x-xls" in header or fname_lower.endswith(".xls") or (
                    b64_data.startswith("0M8R4KGx") and not fname_lower.endswith((".doc", ".ppt", ".msg"))
                )):
                    xls_text = await asyncio.to_thread(convert_xls_base64_to_text, b64_data, filename or "excel.xls")
                    anthropic_content.append({"type": "text", "text": xls_text})
                    continue

                if "text/csv" in header or "text/plain" in header or fname_lower.endswith((".csv", ".txt", ".tsv")):
                    csv_text = await asyncio.to_thread(convert_csv_base64_to_text, b64_data, filename or "data.csv")
                    anthropic_content.append({"type": "text", "text": csv_text})
                    continue

                if not ("image/" in header or b64_data.startswith(("/9j/", "iVBOR", "R0lGOD", "UklGR"))):
                    anthropic_content.append({"type": "text", "text": f"⚠️ [미지원 파일] '{filename}' (.pdf, .ppt, .pptx, .xlsx, .xls, .csv, 이미지 지원)"})
                    continue

                mtype = "image/png"
                if "jpeg" in header or "jpg" in header or b64_data.startswith("/9j/"):
                    mtype = "image/jpeg"
                elif "webp" in header or b64_data.startswith("UklGR"):
                    mtype = "image/webp"
                elif "gif" in header or b64_data.startswith("R0lGOD"):
                    mtype = "image/gif"

                llm_mtype, llm_b64 = mtype, b64_data
                try:
                    raw_img = base64.b64decode(b64_data)
                    # 원본 사진은 PPT 삽입용 캐시에 그대로 보존, AI 전송용만 최대 1280px로 경량화
                    up_id = save_upload_image_cache(raw_img)
                    anthropic_content.append({"type": "text", "text": f"[첨부 이미지 ID: {up_id}]"})
                    llm_mtype, llm_b64 = await asyncio.to_thread(shrink_image_for_llm, raw_img, mtype, 1280)
                except Exception:
                    pass
                anthropic_content.append({"type": "image", "source": {"type": "base64", "media_type": llm_mtype, "data": llm_b64}})

        if anthropic_content:
            anthropic_messages.append({"role": "user" if role == "user" else "assistant", "content": anthropic_content})

    headers = {"x-api-key": ANTHROPIC_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json"}
    created_time = int(time.time())

    if stream:
        # 최상위 cache_control 제거 → 공통 system 지침에만 캐싱 적용 (단발 질문·첨부파일 +25% 할증 제거)
        payload = {
            "model": anthropic_model,
            "messages": anthropic_messages,
            "max_tokens": req_max_tokens,
            "stream": True,
            "output_config": {"effort": CLAUDE_EFFORT},
        }
        if system_prompt:
            payload["system"] = [{
                "type": "text",
                "text": system_prompt,
                "cache_control": {"type": "ephemeral"},
            }]

        last_user_text = ""
        last_has_attachment = False
        for m in reversed(anthropic_messages):
            if m.get("role") == "user":
                parts_m = m.get("content", [])
                last_has_attachment = any(
                    isinstance(p, dict) and (
                        p.get("type") != "text"
                        or str(p.get("text", "")).startswith(("[첨부", "[슬라이드", "[추출"))
                        or bool(re.match(r"^\[.+ - \d+p\]", str(p.get("text", ""))))
                    )
                    for p in parts_m
                )
                last_user_text = "\n".join(
                    p.get("text", "") for p in parts_m
                    if isinstance(p, dict) and p.get("type") == "text" and not str(p.get("text", "")).startswith("[")
                ).strip()
                break

        req_tools = data.get("tools") or []
        ui_web_search = bool(data.get("web_search")) or any(
            isinstance(t, dict) and ("search" in str(t.get("name") or t.get("function", {}).get("name") or "").lower())
            for t in req_tools
        )
        auto_web_search = should_auto_web_search(last_user_text, last_has_attachment)
        wants_web_search = ui_web_search or auto_web_search
        print(f"[WebSearch Check] ui={ui_web_search}, auto={auto_web_search}, has_file={last_has_attachment}, q='{last_user_text[:40]}'", flush=True)

        image_count = sum(
            1 for m in anthropic_messages for p in m["content"]
            if isinstance(p, dict) and p.get("type") == "image"
        )
        payload_mb = len(json.dumps(payload, ensure_ascii=False).encode("utf-8")) / (1024 * 1024)
        precheck_error = None

        if not ANTHROPIC_API_KEY:
            precheck_error = "⚠️ **[서버 설정 오류]** `ANTHROPIC_API_KEY`가 비어 있습니다."
        elif not anthropic_messages:
            precheck_error = "⚠️ **[전송 불가]** 질문이나 첨부파일이 없습니다."
        elif image_count > MAX_IMAGES_PER_REQUEST:
            precheck_error = f"⚠️ **[이미지 한도 초과]** 현재 {image_count}장 (최대 {MAX_IMAGES_PER_REQUEST}장). 새 채팅을 열어주세요."
        elif payload_mb > MAX_PAYLOAD_MB:
            precheck_error = f"⚠️ **[용량 한도 초과]** 현재 {payload_mb:.1f}MB (최대 {MAX_PAYLOAD_MB:.0f}MB)."

        def make_chunk(delta, reason=None):
            return f"data: {json.dumps({'id': 'chatcmpl-proxy', 'object': 'chat.completion.chunk', 'created': created_time, 'model': requested_model, 'choices': [{'index': 0, 'delta': delta, 'finish_reason': reason}]})}\n\n"

        TAG_MAP = {
            "pptx": ("<pptx_spec>", "</pptx_spec>"),
            "excel": ("<excel_spec>", "</excel_spec>"),
            "docx": ("<docx_spec>", "</docx_spec>"),
        }

        async def execute_spec_and_format(spec_type, raw_json_str):
            spec_obj = parse_spec_json(raw_json_str)
            if spec_type == "pptx":
                if spec_obj.get("action") == "translate" and spec_obj.get("source_file_id"):
                    meta = await save_translated_deck_async(spec_obj)
                else:
                    meta = await asyncio.to_thread(save_generated_deck_sync, spec_obj)
                return format_deck_markdown(meta)
            elif spec_type == "excel":
                meta = await asyncio.to_thread(save_generated_excel_sync, spec_obj)
                return format_excel_markdown(meta)
            elif spec_type == "docx":
                meta = await asyncio.to_thread(save_generated_docx_sync, spec_obj)
                return format_docx_markdown(meta)
            return ""

        async def real_stream_generator():
            yield make_chunk({"role": "assistant", "content": ""})

            if precheck_error:
                yield make_chunk({"content": precheck_error})
                yield make_chunk({}, "stop")
                yield "data: [DONE]\n\n"
                return

            search_sources = []
            req_payload = payload
            if wants_web_search and last_user_text:
                yield make_chunk({"content": "🔍 *Google 실시간 검색 중...*\n"})
                search_summary, search_sources, fallback_notice = await fetch_google_search_context(last_user_text)

                if fallback_notice:
                    yield make_chunk({"content": f"{fallback_notice}\n\n"})
                elif search_summary:
                    yield make_chunk({"content": "✅ *검색 완료. 내용을 분석해 답변합니다.*\n\n"})
                    new_msgs = list(payload["messages"])
                    if new_msgs and new_msgs[-1].get("role") == "user" and isinstance(new_msgs[-1].get("content"), list):
                        last_msg = dict(new_msgs[-1])
                        last_msg["content"] = list(last_msg["content"]) + [{
                            "type": "text",
                            "text": f"\n[참고용 Google 실시간 검색 결과 - 최신 정보가 필요한 부분에만 적극 반영하여 답변하십시오]\n{search_summary}",
                        }]
                        new_msgs[-1] = last_msg
                        req_payload = {**payload, "messages": new_msgs}

            stop_reason = None
            pending_buf = ""
            spec_buf = ""
            active_spec_type = None

            try:
                async with http_client.stream("POST", "https://api.anthropic.com/v1/messages", json=req_payload, headers=headers) as resp:
                    if resp.status_code != 200:
                        err_raw = (await resp.aread()).decode("utf-8", errors="replace")
                        yield make_chunk({"content": format_anthropic_http_error(resp.status_code, err_raw)})
                    else:
                        async for line in resp.aiter_lines():
                            if not line.startswith("data:"):
                                continue
                            raw_json = line[5:].strip()
                            if not raw_json or raw_json == "[DONE]":
                                continue
                            try:
                                evt = json.loads(raw_json)
                            except json.JSONDecodeError:
                                continue

                            evt_type = evt.get("type")
                            if evt_type == "content_block_delta":
                                delta = evt.get("delta", {})
                                text_piece = delta.get("text", "") if delta.get("type") == "text_delta" else ""
                                if not text_piece:
                                    continue

                                if active_spec_type is None:
                                    pending_buf += text_piece
                                    while True:
                                        found_tag = None
                                        found_pos = -1
                                        for stype, (otag, _) in TAG_MAP.items():
                                            pos = pending_buf.find(otag)
                                            if pos != -1 and (found_pos == -1 or pos < found_pos):
                                                found_pos = pos
                                                found_tag = (stype, otag)

                                        if found_tag:
                                            stype, otag = found_tag
                                            ctag = TAG_MAP[stype][1]
                                            before = pending_buf[:found_pos]
                                            after = pending_buf[found_pos + len(otag):]
                                            if before:
                                                yield make_chunk({"content": before})

                                            notice = {
                                                "pptx": "\n\n⏳ *PPTX 파일 및 슬라이드 미리보기를 생성하고 있습니다...*\n",
                                                "excel": "\n\n⏳ *엑셀(.xlsx) 수식 및 서식을 적용하여 생성하고 있습니다...*\n",
                                                "docx": "\n\n⏳ *워드(.docx) 보고서 및 미리보기를 생성하고 있습니다...*\n",
                                            }.get(stype, "\n\n⏳ *파일을 생성하고 있습니다...*\n")
                                            yield make_chunk({"content": notice})

                                            active_spec_type = stype
                                            spec_buf = after
                                            pending_buf = ""

                                            if ctag in spec_buf:
                                                spec_raw, rest = spec_buf.split(ctag, 1)
                                                active_spec_type = None
                                                spec_buf = ""
                                                pending_buf = rest
                                                try:
                                                    md_out = await execute_spec_and_format(stype, spec_raw)
                                                    yield make_chunk({"content": md_out})
                                                except Exception as pe:
                                                    yield make_chunk({"content": f"\n\n⚠️ **[파일 생성 실패]** {pe}"})
                                                continue
                                            break
                                        else:
                                            hold = 0
                                            for _, (otag, _) in TAG_MAP.items():
                                                for k in range(min(len(otag) - 1, len(pending_buf)), 0, -1):
                                                    if otag.startswith(pending_buf[-k:]):
                                                        hold = max(hold, k)
                                            emit = pending_buf[:-hold] if hold else pending_buf
                                            pending_buf = pending_buf[-hold:] if hold else ""
                                            if emit:
                                                yield make_chunk({"content": emit})
                                            break
                                else:
                                    spec_buf += text_piece
                                    ctag = TAG_MAP[active_spec_type][1]
                                    if ctag in spec_buf:
                                        spec_raw, rest = spec_buf.split(ctag, 1)
                                        stype = active_spec_type
                                        active_spec_type = None
                                        spec_buf = ""
                                        pending_buf = rest
                                        try:
                                            md_out = await execute_spec_and_format(stype, spec_raw)
                                            yield make_chunk({"content": md_out})
                                        except Exception as pe:
                                            yield make_chunk({"content": f"\n\n⚠️ **[파일 생성 실패]** {pe}"})

                            elif evt_type == "message_delta":
                                stop_reason = evt.get("delta", {}).get("stop_reason") or stop_reason
                            elif evt_type == "error":
                                err_obj = evt.get("error", {})
                                yield make_chunk({"content": f"\n\n⚠️ **[AI 응답 오류]** {err_obj.get('message', err_obj)}"})

                        if pending_buf:
                            yield make_chunk({"content": pending_buf})
                        if active_spec_type and spec_buf:
                            try:
                                md_out = await execute_spec_and_format(active_spec_type, spec_buf)
                                yield make_chunk({"content": md_out})
                            except Exception as pe:
                                yield make_chunk({"content": f"\n\n⚠️ **[생성 중단]** 응답이 끊겼습니다: {pe}"})

                        if search_sources:
                            seen_urls = set()
                            src_lines = ["\n\n---\n🌐 **Google 웹 검색 참고 출처**"]
                            for s_title, s_url in search_sources:
                                if s_url not in seen_urls:
                                    seen_urls.add(s_url)
                                    src_lines.append(f"- [{s_title}]({s_url})")
                            yield make_chunk({"content": "\n".join(src_lines)})

                        if stop_reason == "max_tokens":
                            yield make_chunk({"content": f"\n\n---\n⚠️ **[출력 한도 중단 안내]** 답변 길이가 최대치({req_max_tokens:,} 토큰)에 도달했습니다. **`이어서 작성해 줘`**라고 입력하세요."})
                        elif stop_reason == "model_context_window_exceeded":
                            yield make_chunk({"content": "\n\n---\n⚠️ **[컨텍스트 초과]** 새 채팅방을 열어주세요."})
                        elif stop_reason == "refusal":
                            yield make_chunk({"content": "\n\n---\n⚠️ **[응답 중단]** 보안 정책 사유로 중단되었습니다."})

            except httpx.TimeoutException:
                yield make_chunk({"content": "\n\n⚠️ **[시간 초과]** 응답이 120초를 초과했습니다."})
            except Exception as e:
                yield make_chunk({"content": f"\n\n⚠️ **[프록시 오류]** {e}"})

            yield make_chunk({}, "stop")
            yield "data: [DONE]\n\n"

        return StreamingResponse(
            real_stream_generator(),
            headers={"Content-Type": "text/event-stream", "Cache-Control": "no-cache, no-transform", "Connection": "keep-alive", "X-Accel-Buffering": "no"},
            media_type="text/event-stream",
        )

    # 비스트리밍(타이틀 자동생성 등)
    payload = {"model": anthropic_model, "messages": anthropic_messages, "max_tokens": 128, "output_config": {"effort": "low"}}
    if system_prompt:
        payload["system"] = system_prompt
    full_text = ""
    try:
        resp = await http_client.post("https://api.anthropic.com/v1/messages", json=payload, headers=headers)
        if resp.status_code == 200:
            full_text = "".join(p.get("text", "") for p in resp.json().get("content", []) if p.get("type") == "text")
    except Exception:
        pass
    if not full_text.strip():
        full_text = first_user_text.replace("\n", " ").strip()[:20]

    return JSONResponse({
        "id": "chatcmpl-proxy",
        "object": "chat.completion",
        "created": created_time,
        "model": requested_model,
        "choices": [{"index": 0, "message": {"role": "assistant", "content": full_text.strip().replace('"', '')}, "finish_reason": "stop"}],
    })


@app.api_route("/{path_name:path}", methods=["GET", "POST"])
async def catch_all(path_name: str):
    return {"status": "ok", "path": path_name}
