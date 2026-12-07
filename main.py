import asyncio
import base64
import html
import io
import json
import os
import re
import time
from urllib.parse import parse_qs, quote

import fitz
import httpx
from fastapi import FastAPI, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import JSONResponse, StreamingResponse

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
    expose_headers=["Content-Disposition"],
)

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "").strip()
CLAUDE_EFFORT = os.environ.get("CLAUDE_EFFORT", "low").strip().lower()
if CLAUDE_EFFORT not in ("low", "medium", "high"):
    CLAUDE_EFFORT = "low"

MAX_IMAGES_PER_REQUEST = 100
MAX_PAYLOAD_MB = 30.0
http_client = httpx.AsyncClient(
    timeout=httpx.Timeout(120.0, read=120.0),
    limits=httpx.Limits(max_keepalive_connections=20, max_connections=50),
)


# ==========================================
# 1. 서버 직접 PPTX 생성 엔진 (python-pptx)
# ==========================================
def hex_to_rgb(hex_str, default="1F4E79"):
    c = re.sub(r"[^0-9A-Fa-f]", "", str(hex_str or ""))
    c = c if len(c) == 6 else default
    return RGBColor(int(c[0:2], 16), int(c[2:4], 16), int(c[4:6], 16))


def set_run(run, text, size=15, bold=False, color=RGBColor(30, 41, 59)):
    run.text = str(text or "")
    run.font.name = "맑은 고딕"
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def add_text(slide, text, left, top, width, height, size=15, bold=False, color=RGBColor(30, 41, 59), align=PP_ALIGN.LEFT):
    tf = slide.shapes.add_textbox(left, top, width, height).text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    set_run(p.add_run(), text, size, bold, color)


def add_bullets_box(slide, bullets, left, top, width, height, font_size=15):
    if isinstance(bullets, str):
        bullets = [x for x in bullets.splitlines() if x.strip()]
    tf = slide.shapes.add_textbox(left, top, width, height).text_frame
    tf.word_wrap = True
    for i, item in enumerate(bullets or []):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(10)
        if isinstance(item, dict):
            item = item.get("text") or item.get("title") or json.dumps(item, ensure_ascii=False)
        txt = str(item or "").strip()
        set_run(p.add_run(), txt if txt.startswith(("•", "-", "▪", "▶")) else f"•  {txt}", font_size)


def add_slide_header(slide, title, page_num, theme_rgb):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
    bar.fill.solid()
    bar.fill.fore_color.rgb = theme_rgb
    bar.line.fill.background()

    add_text(slide, title, Inches(0.6), Inches(0.32), Inches(11.3), Inches(0.65), 24, True, theme_rgb)

    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.02), Inches(12.133), Inches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(203, 213, 225)
    line.line.fill.background()

    add_text(slide, str(page_num), Inches(0.6), Inches(7.05), Inches(12.133), Inches(0.3), 10, False, RGBColor(148, 163, 184), PP_ALIGN.RIGHT)


def build_pptx_bytes(spec):
    if isinstance(spec, list):
        spec = {"slides": spec}
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    theme_rgb = hex_to_rgb(spec.get("theme_color"), "1F4E79")
    slides_spec = spec.get("slides") or [{"layout": "title", "title": spec.get("title", "프레젠테이션")}]

    for idx, s in enumerate(slides_spec, start=1):
        if not isinstance(s, dict):
            s = {"layout": "bullets", "title": f"Slide {idx}", "bullets": [str(s)]}
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        layout = str(s.get("layout", "")).lower().strip()
        title, subtitle = s.get("title", ""), s.get("subtitle", "")
        bullets = s.get("bullets") or s.get("items") or s.get("content") or []
        headers, rows = s.get("headers") or [], s.get("rows") or []
        l_bullets, r_bullets = s.get("left_bullets") or [], s.get("right_bullets") or []

        if not layout:
            layout = "title" if (idx == 1 and not bullets and not rows and not l_bullets) else (
                "table" if (headers or rows) else ("two_column" if (l_bullets or r_bullets) else "bullets")
            )

        if layout == "title":
            bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
            bg.fill.solid()
            bg.fill.fore_color.rgb = theme_rgb
            bg.line.fill.background()

            acc = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(2.3), Inches(0.14), Inches(2.4))
            acc.fill.solid()
            acc.fill.fore_color.rgb = RGBColor(96, 165, 250)
            acc.line.fill.background()

            add_text(slide, title or "제목 없음", Inches(1.3), Inches(2.25), Inches(11.0), Inches(1.6), 38, True, RGBColor(255, 255, 255))
            if subtitle:
                add_text(slide, subtitle, Inches(1.3), Inches(4.0), Inches(11.0), Inches(1.2), 18, False, RGBColor(219, 234, 254))

        elif layout == "table" and (headers or rows):
            add_slide_header(slide, title, idx, theme_rgb)
            top_y = Inches(1.3)
            if bullets:
                add_bullets_box(slide, bullets[:3], Inches(0.6), Inches(1.2), Inches(12.133), Inches(1.0), 13)
                top_y = Inches(2.25)

            norm_rows = [r if isinstance(r, (list, tuple)) else [r] for r in rows]
            all_rows = ([headers] if headers else []) + norm_rows
            all_rows = all_rows[:16]
            cols = max(len(headers), max((len(r) for r in norm_rows), default=0), 1)
            row_h = min(Inches(0.48), (Inches(6.85) - top_y) / max(len(all_rows), 1))
            tbl = slide.shapes.add_table(len(all_rows), cols, Inches(0.6), top_y, Inches(12.133), row_h * len(all_rows)).table
            f_size = 12 if len(all_rows) <= 10 else 10

            for r_i, row_vals in enumerate(all_rows):
                is_hdr = bool(headers) and r_i == 0
                for c_i in range(cols):
                    cell = tbl.cell(r_i, c_i)
                    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
                    cell.text = ""
                    cp = cell.text_frame.paragraphs[0]
                    cp.alignment = PP_ALIGN.CENTER if is_hdr else PP_ALIGN.LEFT
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = theme_rgb if is_hdr else (RGBColor(248, 250, 252) if r_i % 2 else RGBColor(255, 255, 255))
                    val = row_vals[c_i] if c_i < len(row_vals) else ""
                    set_run(cp.add_run(), "" if val is None else val, f_size, is_hdr, RGBColor(255, 255, 255) if is_hdr else RGBColor(30, 41, 59))

        elif layout == "two_column":
            add_slide_header(slide, title, idx, theme_rgb)
            for c_title, c_bullets, x in ((s.get("left_title", ""), l_bullets, Inches(0.6)), (s.get("right_title", ""), r_bullets, Inches(6.85))):
                card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, x, Inches(1.3), Inches(5.88), Inches(5.5))
                card.fill.solid()
                card.fill.fore_color.rgb = RGBColor(248, 250, 252)
                card.line.color.rgb = RGBColor(203, 213, 225)
                if c_title:
                    add_text(slide, c_title, x + Inches(0.25), Inches(1.48), Inches(5.38), Inches(0.45), 17, True, theme_rgb)
                add_bullets_box(slide, c_bullets, x + Inches(0.25), Inches(2.05), Inches(5.38), Inches(4.5), 14)

        else:
            add_slide_header(slide, title, idx, theme_rgb)
            if bullets:
                add_bullets_box(slide, bullets, Inches(0.7), Inches(1.3), Inches(11.9), Inches(5.5), 16)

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
        ctype = request.headers.get("content-type", "").lower()
        if "application/json" in ctype:
            spec = json.loads((await request.body()).decode("utf-8"))
        elif "multipart/form-data" in ctype:
            form = await request.form()
            spec = json.loads(str(form.get("payload", "")))
        else:
            payload_str = parse_qs((await request.body()).decode("utf-8")).get("payload", [""])[0]
            if not payload_str:
                return JSONResponse(status_code=400, content={"error": "payload 데이터가 비어 있습니다."})
            spec = json.loads(payload_str)

        filename = str((spec.get("filename") if isinstance(spec, dict) else None) or "presentation.pptx").strip()
        if not filename.lower().endswith(".pptx"):
            filename += ".pptx"
        safe_ascii = re.sub(r"[^A-Za-z0-9._-]", "_", filename)
        if not safe_ascii.strip("_.") or safe_ascii.strip("_.") == "pptx":
            safe_ascii = "presentation.pptx"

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
        return JSONResponse(status_code=400, content={"error": f"PPTX 생성 오류: {e}"})


# ==========================================
# 2. PDF / 엑셀 / Claude 스트리밍 프록시
# ==========================================
def decode_text_bytes(raw_bytes):
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def format_rows(rows_iter, max_rows=500):
    lines = []
    for idx, row in enumerate(rows_iter, start=1):
        if idx > max_rows:
            lines.append(f"... (최대 {max_rows}행까지만 추출)")
            break
        cleaned = [("" if v is None else str(v).replace("\n", " ").strip()) for v in row]
        while cleaned and cleaned[-1] == "":
            cleaned.pop()
        if any(cleaned):
            lines.append(f"Row {idx}: " + " | ".join(cleaned))
    return "\n".join(lines)


def format_anthropic_http_error(status_code, raw_body):
    lower = raw_body.lower()
    if status_code == 413 or "request_too_large" in lower:
        return "⚠️ **[오류 413 - 업로드 용량 초과]** 첨부된 파일/이미지 총 용량이 클로드 서버 허용치(32MB)를 초과했습니다. 파일 수나 페이지 수를 줄여 다시 올려주세요."
    if status_code == 400:
        if any(k in lower for k in ("prompt is too long", "too many tokens", "context")):
            return "⚠️ **[오류 400 - 대화/파일 분량 초과]** 대화 내용과 첨부파일 분량이 허용 한도를 넘었습니다. **[새 채팅]**을 열어 파일을 나누어 올려주세요."
        if "image" in lower and any(k in lower for k in ("exceeds", "too many", "could not process")):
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

        num_pages, parts = len(doc), []
        try:
            for idx, page in enumerate(doc, start=1):
                page_text = page.get_text("text").strip()
                if num_pages > 3 and len(page_text) >= 120:
                    parts.append({"type": "text", "text": f"[{filename} - {idx}p]\n{page_text}"})
                    continue
                use_png = num_pages <= 2
                for zoom in ((1.8, 1.4, 1.0) if use_png else (1.5, 1.2, 1.0)):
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
        print(f"[Fast PDF] '{filename}' {num_pages}p -> {len(parts)}블록", flush=True)
        return parts
    except Exception as e:
        return [{"type": "text", "text": f"⚠️ [PDF 읽기 실패] '{filename}' 처리 중 오류가 발생했습니다: {e}"}]


def convert_xlsx_base64_to_text(b64_str, filename="excel.xlsx", max_rows=500):
    if not openpyxl:
        return f"⚠️ [서버 설정 오류] openpyxl이 설치되지 않아 '{filename}'을(를) 읽을 수 없습니다."
    try:
        wb = openpyxl.load_workbook(io.BytesIO(base64.b64decode(b64_str.strip())), data_only=True, read_only=True)
        try:
            sections = [
                f"[시트: {sname}]\n{txt}"
                for sname in wb.sheetnames
                if (txt := format_rows(wb[sname].iter_rows(values_only=True), max_rows))
            ]
        finally:
            wb.close()
        return f"[첨부 엑셀: {filename}]\n" + ("\n\n".join(sections) if sections else "(빈 시트)")
    except Exception as e:
        return f"⚠️ [엑셀 읽기 실패] '{filename}' 파일이 암호화되었거나 손상되어 읽을 수 없습니다: {e}"


def convert_xls_base64_to_text(b64_str, filename="excel.xls", max_rows=500):
    try:
        raw = base64.b64decode(b64_str.strip())
        if xlrd:
            try:
                wb = xlrd.open_workbook(file_contents=raw)
                sections = [
                    f"[시트: {sh.name}]\n{txt}"
                    for sh in wb.sheets()
                    if (txt := format_rows(([sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)), max_rows))
                ]
                return f"[첨부 엑셀: {filename}]\n" + ("\n\n".join(sections) if sections else "(빈 시트)")
            except Exception:
                pass

        decoded = decode_text_bytes(raw)
        if any(tag in decoded[:1000].lower() for tag in ("<table", "<html", "<tr")):
            html_rows = [
                row for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", decoded, re.I | re.S)
                if any(row := [re.sub(r"<[^>]+>", "", html.unescape(c)).replace("\n", " ").strip()
                               for c in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", tr, re.I | re.S)])
            ]
            return f"[첨부 엑셀(HTML): {filename}]\n" + (format_rows(html_rows, max_rows) or decoded[:15000])
        return f"[첨부 엑셀: {filename}]\n" + "\n".join(decoded.splitlines()[:max_rows])
    except Exception as e:
        return f"⚠️ [구형 엑셀 읽기 실패] '{filename}' 처리 중 오류가 발생했습니다: {e}"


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

    anthropic_messages, system_prompt, first_user_text = [], "", "새로운 대화"

    for msg in messages:
        role, content = msg.get("role"), msg.get("content")
        if role == "system":
            system_prompt = content if isinstance(content, str) else (
                "\n".join(p.get("text", "") for p in content if isinstance(p, dict) and p.get("type") == "text")
                if isinstance(content, list) else ""
            )
            continue

        anthropic_content = []
        if isinstance(content, str) and content:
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
                else:
                    header, b64_data = raw_url.split("base64,", 1) if "base64," in raw_url else ("", raw_url)

                b64_data, fname_lower = b64_data.strip(), filename.lower()

                if "application/pdf" in header or b64_data.startswith("JVBERi") or fname_lower.endswith(".pdf"):
                    anthropic_content.extend(await asyncio.to_thread(convert_pdf_base64_to_parts, b64_data, filename or "document.pdf"))
                elif "spreadsheetml" in header or fname_lower.endswith((".xlsx", ".xlsm")) or (
                    b64_data.startswith("UEsDB") and not fname_lower.endswith((".xls", ".docx", ".pptx", ".zip"))
                    and "wordprocessingml" not in header and "presentationml" not in header
                ):
                    anthropic_content.append({"type": "text", "text": await asyncio.to_thread(convert_xlsx_base64_to_text, b64_data, filename or "excel.xlsx")})
                elif "ms-excel" in header or "msexcel" in header or "x-xls" in header or fname_lower.endswith(".xls") or (
                    b64_data.startswith("0M8R4KGx") and not fname_lower.endswith((".doc", ".ppt", ".msg"))
                ):
                    anthropic_content.append({"type": "text", "text": await asyncio.to_thread(convert_xls_base64_to_text, b64_data, filename or "excel.xls")})
                elif "text/csv" in header or "text/plain" in header or fname_lower.endswith((".csv", ".txt", ".tsv")):
                    txt = await asyncio.to_thread(lambda: f"[첨부 파일: {filename or 'data.csv'}]\n{decode_text_bytes(base64.b64decode(b64_data))}")
                    anthropic_content.append({"type": "text", "text": txt})
                elif "image/" in header or b64_data.startswith(("/9j/", "iVBOR", "R0lGOD", "UklGR")):
                    mtype = "image/jpeg" if ("jpeg" in header or "jpg" in header or b64_data.startswith("/9j/")) else (
                        "image/webp" if ("webp" in header or b64_data.startswith("UklGR")) else (
                            "image/gif" if ("gif" in header or b64_data.startswith("R0lGOD")) else "image/png"
                        )
                    )
                    anthropic_content.append({"type": "image", "source": {"type": "base64", "media_type": mtype, "data": b64_data}})
                else:
                    anthropic_content.append({"type": "text", "text": f"⚠️ [미지원 파일 형식] '{filename or 'unknown'}' 파일은 직접 지원되지 않습니다. (.pdf, .xlsx, .xls, .csv, 이미지 지원)"})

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
            **({"system": system_prompt} if system_prompt else {}),
        }

        image_count = sum(1 for m in anthropic_messages for p in m["content"] if isinstance(p, dict) and p.get("type") == "image")
        payload_mb = len(json.dumps(payload, ensure_ascii=False).encode("utf-8")) / (1024 * 1024)
        precheck_error = (
            "⚠️ **[서버 설정 오류]** `ANTHROPIC_API_KEY`가 비어 있습니다. Railway 환경변수를 확인하세요." if not ANTHROPIC_API_KEY else
            "⚠️ **[전송 불가]** 읽을 수 있는 질문이나 지원되는 첨부파일이 없습니다." if not anthropic_messages else
            f"⚠️ **[이미지 수량 한도 초과]** 현재 대화방 이미지/PDF 페이지가 **{image_count}장**으로 최대 허용치({MAX_IMAGES_PER_REQUEST}장)를 초과했습니다. **[새 채팅]**에서 파일을 나누어 올려주세요." if image_count > MAX_IMAGES_PER_REQUEST else
            f"⚠️ **[전송 용량 한도 초과]** 요청 크기가 **{payload_mb:.1f}MB**로 최대 허용치({MAX_PAYLOAD_MB:.0f}MB)를 초과했습니다. **[새 채팅]**을 열거나 분량을 줄여주세요." if payload_mb > MAX_PAYLOAD_MB else None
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
                            if not line.startswith("data:") or line[5:].strip() in ("", "[DONE]"):
                                continue
                            try:
                                evt = json.loads(line[5:].strip())
                            except json.JSONDecodeError:
                                continue
                            etype = evt.get("type")
                            if etype == "content_block_delta" and evt.get("delta", {}).get("type") == "text_delta":
                                if txt := evt["delta"].get("text"):
                                    yield make_chunk({"content": txt})
                            elif etype == "message_delta":
                                stop_reason = evt.get("delta", {}).get("stop_reason") or stop_reason
                            elif etype == "error":
                                err_obj = evt.get("error", {})
                                yield make_chunk({"content": f"\n\n⚠️ **[AI 응답 중 오류 발생]** {err_obj.get('message', err_obj)}"})

                        stop_msgs = {
                            "max_tokens": f"\n\n---\n⚠️ **[출력 한도 중단 안내]** 답변이 최대치({req_max_tokens:,} 토큰)에 도달했습니다. **`이어서 작성해 줘`**라고 입력하시면 이어서 출력합니다.",
                            "model_context_window_exceeded": "\n\n---\n⚠️ **[컨텍스트 한도 중단 안내]** 대화 및 첨부파일 총량이 한도를 초과했습니다. **[새 채팅]**에서 진행해 주세요.",
                            "refusal": "\n\n---\n⚠️ **[응답 중단 안내]** 안전/보안 정책 사유로 응답 생성이 중단되었습니다.",
                        }
                        if stop_reason in stop_msgs:
                            yield make_chunk({"content": stop_msgs[stop_reason]})
            except httpx.TimeoutException:
                yield make_chunk({"content": "\n\n⚠️ **[시간 초과 오류]** 파일 용량이 크거나 서버 응답이 120초를 초과해 중단되었습니다."})
            except Exception as e:
                yield make_chunk({"content": f"\n\n⚠️ **[프록시 연결 오류]** {e}"})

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
        **({"system": system_prompt} if system_prompt else {}),
    }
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
