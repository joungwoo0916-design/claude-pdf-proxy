import asyncio
import base64
import io
import json
import os
import time
from html.parser import HTMLParser
import fitz
import httpx
from fastapi import FastAPI, Request
from fastapi.responses import JSONResponse, StreamingResponse

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    import xlrd
except ImportError:
    xlrd = None

app = FastAPI()

ANTHROPIC_API_KEY = os.environ.get("ANTHROPIC_API_KEY", "").strip()
CLAUDE_EFFORT = os.environ.get("CLAUDE_EFFORT", "low").strip().lower()
if CLAUDE_EFFORT not in ("low", "medium", "high"):
    CLAUDE_EFFORT = "low"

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


def decode_text_bytes(raw_bytes):
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
        try:
            return raw_bytes.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw_bytes.decode("utf-8", errors="replace")


def convert_pdf_base64_to_parts(b64_str, filename="document.pdf"):
    try:
        pdf_bytes = base64.b64decode(b64_str.strip())
        if not pdf_bytes.startswith(b"%PDF"):
            return None
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        num_pages = len(doc)
        parts = []
        try:
            for idx, page in enumerate(doc, start=1):
                page_text = page.get_text("text").strip()
                # 다중 페이지 일반 문서는 텍스트만 즉시 추출 (속도 극대화)
                if num_pages > 3 and len(page_text) >= 120:
                    parts.append({"type": "text", "text": f"[{filename} - {idx}p]\n{page_text}"})
                    continue

                # 1~2p 도면은 선명한 PNG, 3p 이상/스캔 페이지는 초경량 JPEG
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
        print(f"[Error] PDF convert failed: {e}", flush=True)
        return None


def convert_xlsx_base64_to_text(b64_str, filename="excel.xlsx", max_rows=500):
    if not openpyxl:
        return None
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
        print(f"[Error] XLSX convert failed: {e}", flush=True)
        return None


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
        print(f"[Error] XLS convert failed: {e}", flush=True)
        return None


def convert_csv_base64_to_text(b64_str, filename="data.csv"):
    try:
        return f"[첨부 파일: {filename}]\n{decode_text_bytes(base64.b64decode(b64_str.strip()))}"
    except Exception:
        return None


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
                    except Exception:
                        continue
                elif "base64," in raw_url:
                    header, b64_data = raw_url.split("base64,", 1)
                else:
                    header, b64_data = "", raw_url

                b64_data = b64_data.strip()
                fname_lower = filename.lower()

                if "application/pdf" in header or b64_data.startswith("JVBERi") or fname_lower.endswith(".pdf"):
                    pdf_parts = await asyncio.to_thread(convert_pdf_base64_to_parts, b64_data, filename or "document.pdf")
                    if pdf_parts:
                        anthropic_content.extend(pdf_parts)
                        continue

                if ("spreadsheetml" in header or fname_lower.endswith((".xlsx", ".xlsm")) or (
                    b64_data.startswith("UEsDB") and not fname_lower.endswith((".xls", ".docx", ".pptx", ".zip"))
                    and "wordprocessingml" not in header and "presentationml" not in header
                )):
                    xlsx_text = await asyncio.to_thread(convert_xlsx_base64_to_text, b64_data, filename or "excel.xlsx")
                    if xlsx_text:
                        anthropic_content.append({"type": "text", "text": xlsx_text})
                        continue

                if ("ms-excel" in header or "msexcel" in header or "x-xls" in header or fname_lower.endswith(".xls") or (
                    b64_data.startswith("0M8R4KGx") and not fname_lower.endswith((".doc", ".ppt", ".msg"))
                )):
                    xls_text = await asyncio.to_thread(convert_xls_base64_to_text, b64_data, filename or "excel.xls")
                    if xls_text:
                        anthropic_content.append({"type": "text", "text": xls_text})
                        continue

                if "text/csv" in header or "text/plain" in header or fname_lower.endswith((".csv", ".txt", ".tsv")):
                    csv_text = await asyncio.to_thread(convert_csv_base64_to_text, b64_data, filename or "data.csv")
                    if csv_text:
                        anthropic_content.append({"type": "text", "text": csv_text})
                        continue

                if not ("image/" in header or b64_data.startswith(("/9j/", "iVBOR", "R0lGOD", "UklGR"))):
                    anthropic_content.append({"type": "text", "text": f"[안내] '{filename or 'unknown'}' 파일은 직접 지원되지 않습니다."})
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

        def make_chunk(delta, reason=None):
            return f"data: {json.dumps({'id': 'chatcmpl-proxy', 'object': 'chat.completion.chunk', 'created': created_time, 'model': requested_model, 'choices': [{'index': 0, 'delta': delta, 'finish_reason': reason}]})}\n\n"

        async def real_stream_generator():
            yield make_chunk({"role": "assistant", "content": ""})
            try:
                async with http_client.stream("POST", "https://api.anthropic.com/v1/messages", json=payload, headers=headers) as resp:
                    if resp.status_code != 200:
                        err = (await resp.aread()).decode("utf-8", errors="replace")
                        yield make_chunk({"content": f"⚠️ [클로드 API 거절 {resp.status_code}]: {err}"})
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
                            if evt.get("type") == "content_block_delta":
                                delta = evt.get("delta", {})
                                if delta.get("type") == "text_delta" and delta.get("text"):
                                    yield make_chunk({"content": delta["text"]})
                            elif evt.get("type") == "error":
                                yield make_chunk({"content": f"\n⚠️ [스트림 오류]: {evt.get('error', {})}"})
            except Exception as e:
                yield make_chunk({"content": f"⚠️ [프록시 오류]: {e}"})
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
