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

MAX_IMAGES_PER_REQUEST = 100       # Anthropic 단일 요청 이미지 상한
MAX_PAYLOAD_MB = 30.0              # Anthropic 단일 요청 JSON 용량 안전 상한 (32MB 미만)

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

                if ("spreadsheetml" in header or fname_lower.endswith((".xlsx", ".xlsm")) or (
                    b64_data.startswith("UEsDB") and not fname_lower.endswith((".xls", ".docx", ".pptx", ".zip"))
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
                    anthropic_content.append({"type": "text", "text": f"⚠️ [미지원 파일 형식] '{filename or 'unknown'}' 파일은 직접 지원되지 않습니다. (.pdf, .xlsx, .xls, .csv, 이미지 지원)"})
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

        # 🌟 사전 용량/수량 검증 (업로드 한도 초과 시 즉시 에러 메시지 표시)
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
                print(f"[Precheck Blocked] {precheck_error}", flush=True)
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
                                print(f"[Stream Error Event] {err_obj}", flush=True)
                                yield make_chunk({"content": f"\n\n⚠️ **[AI 응답 중 오류 발생]** {err_obj.get('message', err_obj)}"})

                        # 🌟 AI 중간 중단 원인 감지 안내
                        if stop_reason == "max_tokens":
                            yield make_chunk({"content": f"\n\n---\n⚠️ **[출력 한도 중단 안내]** 답변 길이가 최대치({req_max_tokens:,} 토큰)에 도달하여 중단되었습니다. **`이어서 작성해 줘`**라고 입력하시면 나머지 내용을 이어서 출력합니다."})
                        elif stop_reason == "model_context_window_exceeded":
                            yield make_chunk({"content": "\n\n---\n⚠️ **[컨텍스트 한도 중단 안내]** 대화 및 첨부파일 총량이 모델 한도를 초과하여 중단되었습니다. **[새 채팅]**을 열어 파일 수를 줄여 진행해 주세요."})
                        elif stop_reason == "refusal":
                            yield make_chunk({"content": "\n\n---\n⚠️ **[응답 중단 안내]** 안전/보안 정책 사유로 AI가 응답 생성을 중단했습니다."})

            except httpx.TimeoutException:
                print("[Stream Timeout] Anthropic 응답 시간 초과", flush=True)
                yield make_chunk({"content": "\n\n⚠️ **[시간 초과 오류]** 파일 용량이 너무 크거나 서버 응답이 120초를 초과해 중단되었습니다. 첨부 파일 수를 줄여 다시 시도해 주세요."})
            except Exception as e:
                print(f"[Stream Exception] {e}", flush=True)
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
