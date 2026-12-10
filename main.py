import asyncio
import base64
import hashlib
import io
import json
import os
import re
import time
from html.parser import HTMLParser
from urllib.parse import parse_qs, quote
import fitz
import httpx
from fastapi import FastAPI, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import HTMLResponse, JSONResponse, StreamingResponse

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    import xlrd
except ImportError:
    xlrd = None

try:
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt
    HAS_PPTX = True
except ImportError:
    HAS_PPTX = False

app = FastAPI()
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "").strip()
CLAUDE_EFFORT = os.environ.get("CLAUDE_EFFORT", "low").strip().lower()
if CLAUDE_EFFORT not in ("low", "medium", "high"):
    CLAUDE_EFFORT = "low"

MAX_IMAGES_PER_REQUEST = 100
MAX_PAYLOAD_MB = 30.0

PPTX_CACHE_DIR = "/tmp/pptx_cache"
os.makedirs(PPTX_CACHE_DIR, exist_ok=True)
PPTX_MEM_CACHE = {}  # 최근 업로드 원본 .pptx 메모리 캐시 (최대 20개)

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


# ==========================================
# 1. PPTX 원본 캐싱 & In-Place 번역 엔진
# ==========================================
def save_pptx_cache(pptx_bytes):
    file_id = hashlib.sha256(pptx_bytes).hexdigest()[:16]
    PPTX_MEM_CACHE[file_id] = pptx_bytes
    if len(PPTX_MEM_CACHE) > 20:
        oldest_key = next(iter(PPTX_MEM_CACHE))
        PPTX_MEM_CACHE.pop(oldest_key, None)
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


def iter_shape_paragraphs(shapes):
    for shape in shapes:
        if getattr(shape, "has_text_frame", False):
            for p in shape.text_frame.paragraphs:
                if p.text.strip():
                    yield "text", p
        if getattr(shape, "has_table", False):
            for row in shape.table.rows:
                for cell in row.cells:
                    for p in cell.text_frame.paragraphs:
                        if p.text.strip():
                            yield "table", p
        if hasattr(shape, "shapes"):
            yield from iter_shape_paragraphs(shape.shapes)


def iter_pptx_paragraphs(prs, max_slides=100):
    for s_idx, slide in enumerate(prs.slides, start=1):
        if s_idx > max_slides:
            break
        p_idx = 0
        for kind, p in iter_shape_paragraphs(slide.shapes):
            yield s_idx, f"S{s_idx}_P{p_idx}", kind, p
            p_idx += 1
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
            for p in slide.notes_slide.notes_text_frame.paragraphs:
                if p.text.strip():
                    yield s_idx, f"S{s_idx}_N{p_idx}", "note", p
                    p_idx += 1


def replace_paragraph_text(p, new_text):
    old_len = len(p.text.strip())
    new_str = str(new_text if new_text is not None else "")
    new_len = len(new_str.strip())

    if p.runs:
        main_run = max(p.runs, key=lambda r: len(r.text))
        for r in p.runs:
            r.text = new_str if r is main_run else ""
        # 번역문이 원문보다 길어 도형 밖으로 넘치는 현상 완화
        if old_len > 0 and new_len > old_len * 1.35 and main_run.font.size is not None:
            main_run.font.size = Pt(max(8.0, main_run.font.size.pt * 0.88))
    else:
        p.text = new_str


def build_translated_pptx_bytes(orig_bytes, translations):
    prs = Presentation(io.BytesIO(orig_bytes))
    targets = list(iter_pptx_paragraphs(prs, max_slides=200))
    replaced = 0
    for _, tid, _, p in targets:
        if tid in translations:
            replace_paragraph_text(p, translations[tid])
            replaced += 1
    print(f"[PPTX In-Place] 총 {len(targets)}문단 중 {replaced}문단 번역 치환 완료", flush=True)
    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf


# ==========================================
# 2. 서버 직접 새 PPTX 생성 엔진 (python-pptx)
# ==========================================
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


def add_slide_header(slide, title_text, page_num, theme_rgb):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
    bar.fill.solid()
    bar.fill.fore_color.rgb = theme_rgb
    bar.line.fill.background()

    tbox = slide.shapes.add_textbox(Inches(0.6), Inches(0.32), Inches(11.3), Inches(0.65))
    tf = tbox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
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

    theme_rgb = hex_to_rgb(spec.get("theme_color"), "1F4E79")
    slides_spec = spec.get("slides") or []
    if not slides_spec:
        slides_spec = [{"layout": "title", "title": spec.get("title", "프레젠테이션"), "subtitle": ""}]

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

        if not layout:
            if idx == 1 and not bullets and not rows and not left_bullets:
                layout = "title"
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
            p = tf.paragraphs[0]
            r = p.add_run()
            r.text = str(title or "제목 없음")
            set_run_font(r, 38, bold=True, color=RGBColor(255, 255, 255))

            if subtitle:
                sbox = slide.shapes.add_textbox(Inches(1.3), Inches(4.0), Inches(11.0), Inches(1.2))
                stf = sbox.text_frame
                stf.word_wrap = True
                sp = stf.paragraphs[0]
                sr = sp.add_run()
                sr.text = str(subtitle)
                set_run_font(sr, 18, color=RGBColor(219, 234, 254))

        elif layout == "table" and (headers or rows):
            add_slide_header(slide, title, idx, theme_rgb)
            top_y = Inches(1.3)
            if bullets:
                add_bullets_box(slide, bullets[:3], Inches(0.6), Inches(1.2), Inches(12.133), Inches(1.0), font_size=13)
                top_y = Inches(2.25)

            col_count = len(headers) if headers else max((len(r) for r in rows), default=1)
            all_table_rows = ([headers] if headers else []) + rows
            max_display_rows = min(len(all_table_rows), 16)
            all_table_rows = all_table_rows[:max_display_rows]

            if col_count > 0 and max_display_rows > 0:
                avail_h = Inches(6.85) - top_y
                row_h = min(Inches(0.48), avail_h / max_display_rows)
                table_shape = slide.shapes.add_table(
                    max_display_rows, col_count, Inches(0.6), top_y, Inches(12.133), row_h * max_display_rows
                )
                tbl = table_shape.table
                f_size = 12 if max_display_rows <= 10 else 10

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
                        if is_hdr:
                            cell.fill.solid()
                            cell.fill.fore_color.rgb = theme_rgb
                            set_run_font(cr, f_size, bold=True, color=RGBColor(255, 255, 255))
                        else:
                            cell.fill.solid()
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
                    cp = ct.text_frame.paragraphs[0]
                    cr = cp.add_run()
                    cr.text = str(c_title)
                    set_run_font(cr, 17, bold=True, color=theme_rgb)

                if isinstance(c_bullets, str):
                    c_bullets = [x for x in c_bullets.splitlines() if x.strip()]
                add_bullets_box(
                    slide, c_bullets, x_pos + Inches(0.25), Inches(2.05), Inches(5.38), Inches(4.5), font_size=14
                )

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


@app.post("/generate-pptx")
async def generate_pptx(request: Request):
    if not HAS_PPTX:
        return JSONResponse(status_code=500, content={"error": "python-pptx가 설치되지 않았습니다."})
    try:
        raw_body = await request.body()
        ctype = request.headers.get("content-type", "").lower()
        if "application/json" in ctype:
            spec = json.loads(raw_body.decode("utf-8"))
        else:
            parsed_qs = parse_qs(raw_body.decode("utf-8"))
            payload_str = parsed_qs.get("payload", [""])[0]
            if not payload_str:
                return JSONResponse(status_code=400, content={"error": "payload 데이터가 비어 있습니다."})
            spec = json.loads(payload_str)

        filename = str(spec.get("filename") or "presentation.pptx").strip()
        if not filename.lower().endswith(".pptx"):
            filename += ".pptx"
        safe_ascii = re.sub(r"[^A-Za-z0-9._-]", "_", filename) or "presentation.pptx"
        if safe_ascii == ".pptx":
            safe_ascii = "presentation.pptx"

        # 🌟 source_file_id + translations 가 있으면 원본 이미지/디자인 100% 유지한 채 번역 치환!
        source_id = spec.get("source_file_id")
        translations = spec.get("translations")
        if source_id and isinstance(translations, dict):
            orig_bytes = load_pptx_cache(source_id)
            if not orig_bytes:
                return HTMLResponse(
                    status_code=404,
                    content=(
                        "<html><body style='font-family:sans-serif;padding:40px;'>"
                        "<h3>⚠️ 원본 PPTX 임시 세션이 만료되었습니다</h3>"
                        "<p>서버 재배포 등으로 임시 캐시가 초기화되었습니다. 채팅창에서 한 번 더 생성 요청을 해주세요.</p>"
                        "</body></html>"
                    ),
                )
            buf = await asyncio.to_thread(build_translated_pptx_bytes, orig_bytes, translations)
        else:
            buf = await asyncio.to_thread(build_pptx_bytes, spec)

        print(f"[PPTX Success] '{filename}' 생성 완료", flush=True)
        return StreamingResponse(
            buf,
            media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            headers={
                "Content-Disposition": f"attachment; filename=\"{safe_ascii}\"; filename*=UTF-8''{quote(filename)}",
                "Cache-Control": "no-store",
            },
        )
    except Exception as e:
        print(f"[PPTX Error] {e}", flush=True)
        return HTMLResponse(
            status_code=400,
            content=f"<html><body style='font-family:sans-serif;padding:40px;'><h3>⚠️ PPTX 생성 오류</h3><p>{e}</p></body></html>",
        )


# ==========================================
# 3. PDF / 엑셀 / PPTX / Claude 스트리밍 프록시
# ==========================================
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
        return "⚠️ **[오류 413 - 업로드 용량 초과]** 첨부된 파일/이미지 총 용량이 클로드 서버 허용치(32MB)를 초과했습니다. 파일 수나 페이지 수를 줄여 다시 올려주세요."
    if status_code == 400:
        if "prompt is too long" in lower or "too many tokens" in lower or "context" in lower:
            return "⚠️ **[오류 400 - 대화/파일 분량 초과]** 대화 내용과 첨부파일 분량이 허용 한도를 넘었습니다. **[새 채팅]**을 열어 파일을 나누어 올려주세요."
        if "image" in lower and ("exceeds" in lower or "too many" in lower or "could not process" in lower):
            return "⚠️ **[오류 400 - 이미지/도면 처리 제한]** 이미지 개수가 너무 많거나(최대 100장), 손상된 이미지/파일이 포함되어 있습니다."
        return f"⚠️ **[오류 400 - 요청 형식 오류]** {raw_body}"
    if status_code in (401, 403):
        return "⚠️ **[오류 401 - API 인증 실패]** 서버의 `ANTHROPIC_API_KEY`가 유효하지 않거나 권한이 없습니다. 관리자에게 문의하세요."
    if status_code == 429:
        return "⚠️ **[오류 429 - 사용량 한도 초과]** 단시간 내 요청이 너무 많습니다. 약 30초~1분 후 다시 시도해 주세요."
    if status_code in (500, 502, 503, 529):
        return f"⚠️ **[오류 {status_code} - 클로드 본사 서버 혼잡]** Anthropic 서버가 일시적으로 불안정하거나 과부하 상태입니다. 잠시 후 다시 시도해 주세요."
    return f"⚠️ **[클로드 API 오류 {status_code}]** {raw_body}"


def convert_pdf_base64_to_parts(b64_str, filename="document.pdf"):
    try:
        pdf_bytes = base64.b64decode(b64_str.strip())
        if not pdf_bytes.startswith(b"%PDF"):
            return [{"type": "text", "text": f"⚠️ [파일 오류] '{filename}'은(는) 올바른 PDF 형식이 아닙니다."}]
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        if doc.needs_pass and not doc.authenticate(""):
            doc.close()
            return [{"type": "text", "text": f"⚠️ [암호화 오류] '{filename}' PDF는 열기 비밀번호가 잠겨 있어 읽을 수 없습니다. 비밀번호를 해제한 뒤 올려주세요."}]

        num_pages = len(doc)
        parts = []
        try:
            for idx, page in enumerate(doc, start=1):
                page_text = page.get_text("text").strip()
                if num_pages > 3 and len(page_text) >= 120:
                    parts.append({"type": "text", "text": f"[{filename} - {idx}p]\n{page_text}"})
                    continue

                use_png = num_pages <= 2
                zooms = (1.8, 1.4, 1.0) if use_png else (1.5, 1.2, 1.0)
                for zoom in zooms:
                    pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
                    img_bytes = pix.tobytes("png") if use_png else pix.tobytes("jpeg", jpg_quality=85)
                    if len(img_bytes) <= 4_500_000 or zoom == 1.0:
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
        print(f"[Fast PDF] '{filename}' {num_pages}p -> {len(parts)}블록 변환 완료", flush=True)
        return parts
    except Exception as e:
        print(f"[Error] PDF convert failed ({filename}): {e}", flush=True)
        return [{"type": "text", "text": f"⚠️ [PDF 읽기 실패] '{filename}' 처리 중 오류가 발생했습니다: {e}"}]


def convert_xlsx_base64_to_text(b64_str, filename="excel.xlsx", max_rows=500):
    if not openpyxl:
        return f"⚠️ [서버 설정 오류] openpyxl이 설치되지 않아 '{filename}'을(를) 읽을 수 없습니다."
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
        print(f"[Error] XLSX convert failed ({filename}): {e}", flush=True)
        return f"⚠️ [엑셀 읽기 실패] '{filename}' 파일이 암호화되었거나 손상되어 읽을 수 없습니다: {e}"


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
        print(f"[Error] XLS convert failed ({filename}): {e}", flush=True)
        return f"⚠️ [구형 엑셀 읽기 실패] '{filename}' 처리 중 오류가 발생했습니다: {e}"


def convert_csv_base64_to_text(b64_str, filename="data.csv"):
    try:
        return f"[첨부 파일: {filename}]\n{decode_text_bytes(base64.b64decode(b64_str.strip()))}"
    except Exception as e:
        return f"⚠️ [파일 읽기 실패] '{filename}' 처리 중 오류: {e}"


def convert_pptx_base64_to_text(b64_str, filename="presentation.pptx", max_slides=100):
    if not HAS_PPTX:
        return f"⚠️ [서버 설정 오류] python-pptx가 설치되지 않아 '{filename}'을(를) 읽을 수 없습니다."
    try:
        pptx_bytes = base64.b64decode(b64_str.strip())
        source_id = save_pptx_cache(pptx_bytes)
        prs = Presentation(io.BytesIO(pptx_bytes))

        slides_map = {}
        for s_idx, tid, kind, p in iter_pptx_paragraphs(prs, max_slides=max_slides):
            slides_map.setdefault(s_idx, []).append(f"[{tid}] ({kind}) {p.text.strip()}")

        sections = []
        for s_idx in range(1, min(len(prs.slides), max_slides) + 1):
            lines = slides_map.get(s_idx, [])
            if lines:
                sections.append(f"[슬라이드 {s_idx}]\n" + "\n".join(lines))
        if len(prs.slides) > max_slides:
            sections.append(f"... (최대 {max_slides}슬라이드까지만 추출)")

        print(f"[Magic Hook] PPTX '{filename}' (ID={source_id}, {len(prs.slides)}슬라이드) 캐싱 및 추출 완료", flush=True)
        header_note = (
            f"[첨부 PPTX: {filename} | SOURCE_FILE_ID: {source_id} | 총 {len(prs.slides)}슬라이드]\n"
            f"※ 이 PPTX의 번역본/수정본 다운로드를 요청받으면 새 슬라이드를 만들지 말고, "
            f"pptData에 \"source_file_id\": \"{source_id}\" 와 \"translations\": {{\"S1_P0\": \"번역된 문장\", ...}} 만 담아 "
            f"/generate-pptx 로 전송하십시오. (원본의 모든 이미지·로고·도형·레이아웃이 100% 유지됩니다.)"
        )
        return header_note + "\n\n" + ("\n\n".join(sections) if sections else "(텍스트가 없는 슬라이드)")
    except Exception as e:
        print(f"[Error] PPTX convert failed ({filename}): {e}", flush=True)
        return f"⚠️ [PPTX 읽기 실패] '{filename}' 파일이 암호화되었거나 손상되어 읽을 수 없습니다: {e}"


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


@app.post("/v1/chat/completions")
@app.post("/chat/completions")
@app.post("/v1/v1/chat/completions")
async def chat_completions(request: Request):
    data = await request.json()
    messages = data.get("messages", [])
    stream = data.get("stream", True)
    requested_model = data.get("model", "claude-sonnet-5-5")
    req_max_tokens = min(max(int(data.get("max_tokens") or 16384), 1024), 65536)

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
                        anthropic_content.append({"type": "text", "text": f"⚠️ [파일 다운로드 실패] '{filename or raw_url}' 불러오기 오류: {fe}"})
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
                    pptx_text = await asyncio.to_thread(convert_pptx_base64_to_text, b64_data, filename or "presentation.pptx")
                    anthropic_content.append({"type": "text", "text": pptx_text})
                    continue

                if "ms-powerpoint" in header or fname_lower.endswith(".ppt"):
                    anthropic_content.append({
                        "type": "text",
                        "text": f"⚠️ [구형 .ppt 안내] '{filename or 'file.ppt'}'은(는) 구형 파워포인트 형식입니다. PowerPoint에서 F12 → '.pptx' 또는 '.pdf'로 저장한 뒤 다시 올려주세요."
                    })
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
                    anthropic_content.append({"type": "text", "text": f"⚠️ [미지원 파일 형식] '{filename or 'unknown'}' 파일은 직접 지원되지 않습니다. (.pdf, .pptx, .xlsx, .xls, .csv, 이미지 지원)"})
                    continue

                mtype = "image/png"
                if "jpeg" in header or "jpg" in header or b64_data.startswith("/9j/"):
                    mtype = "image/jpeg"
                elif "webp" in header or b64_data.startswith("UklGR"):
                    mtype = "image/webp"
                elif "gif" in header or b64_data.startswith("R0lGOD"):
                    mtype = "image/gif"
                anthropic_content.append({"type": "image", "source": {"type": "base64", "media_type": mtype, "data": b64_data}})

        if anthropic_content:
            anthropic_messages.append({"role": "user" if role == "user" else "assistant", "content": anthropic_content})

    headers = {"x-api-key": ANTHROPIC_API_KEY, "anthropic-version": "2023-06-01", "content-type": "application/json"}
    created_time = int(time.time())

    if stream:
        payload = {
            "model": "claude-sonnet-5-5",
            "messages": anthropic_messages,
            "max_tokens": req_max_tokens,
            "stream": True,
            "cache_control": {"type": "ephemeral"},
            "output_config": {"effort": CLAUDE_EFFORT},
        }
        if system_prompt:
            payload["system"] = system_prompt

        image_count = sum(
            1 for m in anthropic_messages for p in m["content"]
            if isinstance(p, dict) and p.get("type") == "image"
        )
        payload_mb = len(json.dumps(payload, ensure_ascii=False).encode("utf-8")) / (1024 * 1024)
        precheck_error = None

        if not ANTHROPIC_API_KEY:
            precheck_error = "⚠️ **[서버 설정 오류]** `ANTHROPIC_API_KEY`가 비어 있습니다. Railway 환경변수를 확인하세요."
        elif not anthropic_messages:
            precheck_error = "⚠️ **[전송 불가]** 읽을 수 있는 질문이나 지원되는 첨부파일이 없습니다."
        elif image_count > MAX_IMAGES_PER_REQUEST:
            precheck_error = (
                f"⚠️ **[이미지 수량 한도 초과]** 현재 대화방에 누적된 이미지/PDF 페이지가 **{image_count}장**으로 "
                f"최대 허용치({MAX_IMAGES_PER_REQUEST}장)를 초과했습니다. **[새 채팅]**을 열어 파일을 나누어 올려주세요."
            )
        elif payload_mb > MAX_PAYLOAD_MB:
            precheck_error = (
                f"⚠️ **[전송 용량 한도 초과]** 현재 요청 데이터 크기가 **{payload_mb:.1f}MB**로 "
                f"최대 허용치({MAX_PAYLOAD_MB:.0f}MB)를 초과했습니다. **[새 채팅]**을 열거나 파일 수/페이지 수를 줄여주세요."
            )

        def make_chunk(delta, reason=None):
            return f"data: {json.dumps({'id': 'chatcmpl-proxy', 'object': 'chat.completion.chunk', 'created': created_time, 'model': requested_model, 'choices': [{'index': 0, 'delta': delta, 'finish_reason': reason}]})}\n\n"

        async def real_stream_generator():
            yield make_chunk({"role": "assistant", "content": ""})

            if precheck_error:
                yield make_chunk({"content": precheck_error})
                yield make_chunk({}, "stop")
                yield "data: [DONE]\n\n"
                return

            stop_reason = None
            try:
                async with http_client.stream("POST", "https://api.anthropic.com/v1/messages", json=payload, headers=headers) as resp:
                    if resp.status_code != 200:
                        err_raw = (await resp.aread()).decode("utf-8", errors="replace")
                        print(f"[Anthropic Error {resp.status_code}] {err_raw}", flush=True)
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
                                if delta.get("type") == "text_delta" and delta.get("text"):
                                    yield make_chunk({"content": delta["text"]})
                            elif evt_type == "message_delta":
                                stop_reason = evt.get("delta", {}).get("stop_reason") or stop_reason
                            elif evt_type == "error":
                                err_obj = evt.get("error", {})
                                yield make_chunk({"content": f"\n\n⚠️ **[AI 응답 중 오류 발생]** {err_obj.get('message', err_obj)}"})

                        if stop_reason == "max_tokens":
                            yield make_chunk({"content": f"\n\n---\n⚠️ **[출력 한도 중단 안내]** 답변 길이가 최대치({req_max_tokens:,} 토큰)에 도달하여 중단되었습니다. **`이어서 작성해 줘`**라고 입력하시면 나머지 내용을 이어서 출력합니다."})
                        elif stop_reason == "model_context_window_exceeded":
                            yield make_chunk({"content": "\n\n---\n⚠️ **[컨텍스트 한도 중단 안내]** 대화 및 첨부파일 총량이 모델 한도를 초과하여 중단되었습니다. **[새 채팅]**을 열어 파일 수를 줄여 진행해 주세요."})
                        elif stop_reason == "refusal":
                            yield make_chunk({"content": "\n\n---\n⚠️ **[응답 중단 안내]** 안전/보안 정책 사유로 AI가 응답 생성을 중단했습니다."})

            except httpx.TimeoutException:
                yield make_chunk({"content": "\n\n⚠️ **[시간 초과 오류]** 파일 용량이 너무 크거나 서버 응답이 120초를 초과해 중단되었습니다. 첨부 파일 수를 줄여 다시 시도해 주세요."})
            except Exception as e:
                yield make_chunk({"content": f"\n\n⚠️ **[프록시 연결 오류]** 처리 중 예기치 않은 오류가 발생했습니다: {e}"})

            yield make_chunk({}, "stop")
            yield "data: [DONE]\n\n"

        return StreamingResponse(
            real_stream_generator(),
            headers={"Content-Type": "text/event-stream", "Cache-Control": "no-cache, no-transform", "Connection": "keep-alive", "X-Accel-Buffering": "no"},
            media_type="text/event-stream",
        )

    payload = {
        "model": "claude-sonnet-5-5",
        "messages": anthropic_messages,
        "max_tokens": 128,
        "output_config": {"effort": "low"},
    }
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
