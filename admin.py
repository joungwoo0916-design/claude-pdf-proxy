import asyncio
import hashlib
import hmac
import html as html_lib
import io
import os
import re
import subprocess
import tempfile
import uuid
from datetime import datetime, timedelta, timezone
from html.parser import HTMLParser
from urllib.parse import quote

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from fastapi import APIRouter, Request
from fastapi.responses import HTMLResponse, JSONResponse, Response, StreamingResponse
from pymongo import MongoClient

router = APIRouter()

KST = timezone(timedelta(hours=9))
MONGO_URI = os.environ.get("MONGO_URI", "").strip()
MONGO_DB_NAME = os.environ.get("MONGO_DB_NAME", "test").strip() or "test"
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "").strip()
COOKIE_NAME = "ric_admin_session"

_mongo_client = None


def get_db():
    global _mongo_client
    if not MONGO_URI:
        raise RuntimeError("MONGO_URI 환경변수가 설정되지 않았습니다.")
    if _mongo_client is None:
        _mongo_client = MongoClient(MONGO_URI, serverSelectionTimeoutMS=5000)
    return _mongo_client[MONGO_DB_NAME]


def make_session_token():
    return hmac.new(ADMIN_PASSWORD.encode("utf-8"), b"ric-admin-v1", hashlib.sha256).hexdigest()


def is_authenticated(request: Request):
    if not ADMIN_PASSWORD:
        return False
    token = request.cookies.get(COOKIE_NAME, "")
    return hmac.compare_digest(token, make_session_token())


def require_auth(request: Request):
    if not ADMIN_PASSWORD:
        return JSONResponse(status_code=503, content={"error": "서버 환경변수 ADMIN_PASSWORD가 설정되지 않았습니다."})
    if not is_authenticated(request):
        return JSONResponse(status_code=401, content={"error": "관리자 로그인이 필요합니다."})
    return None


def to_kst_str(dt):
    if not dt:
        return ""
    if isinstance(dt, str):
        try:
            dt = datetime.fromisoformat(dt.replace("Z", "+00:00"))
        except Exception:
            return dt[:19]
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(KST).strftime("%Y-%m-%d %H:%M")


def parse_date_range(start_date, end_date):
    query = {}
    if start_date:
        try:
            query["$gte"] = datetime.strptime(start_date, "%Y-%m-%d").replace(tzinfo=KST).astimezone(timezone.utc)
        except Exception:
            pass
    if end_date:
        try:
            query["$lt"] = (datetime.strptime(end_date, "%Y-%m-%d") + timedelta(days=1)).replace(tzinfo=KST).astimezone(timezone.utc)
        except Exception:
            pass
    return query


def extract_message_text(msg):
    txt = msg.get("text") or ""
    if txt:
        return str(txt)
    content = msg.get("content")
    if isinstance(content, list):
        parts = []
        for p in content:
            if isinstance(p, dict):
                if p.get("type") == "text" and isinstance(p.get("text"), str):
                    parts.append(p["text"])
                elif isinstance(p.get("text"), dict) and isinstance(p["text"].get("value"), str):
                    parts.append(p["text"]["value"])
        return "\n".join(parts)
    return ""


def parse_generated_files(text):
    pptx_decks, seen_decks = [], set()
    for m in re.finditer(r"https?://[^\s\)\"']+/(?:preview|download-pptx|download-pptx-pdf)/([0-9a-fA-F]+)", text):
        did = m.group(1)
        if did not in seen_decks:
            seen_decks.add(did)
            pptx_decks.append({
                "deck_id": did,
                "preview_url": f"/preview/{did}",
                "download_url": f"/download-pptx/{did}",
                "pdf_url": f"/download-pptx-pdf/{did}",
            })

    excel_files, seen_excels = [], set()
    for m in re.finditer(r"https?://[^\s\)\"']+/(?:preview-excel|download-excel)/([0-9a-fA-F]+)", text):
        fid = m.group(1)
        if fid not in seen_excels:
            seen_excels.add(fid)
            excel_files.append({
                "file_id": fid,
                "preview_url": f"/preview-excel/{fid}",
                "download_url": f"/download-excel/{fid}",
            })

    docx_files, seen_docx = [], set()
    for m in re.finditer(r"https?://[^\s\)\"']+/(?:preview-docx|download-docx|download-docx-pdf)/([0-9a-fA-F]+)", text):
        fid = m.group(1)
        if fid not in seen_docx:
            seen_docx.add(fid)
            docx_files.append({
                "file_id": fid,
                "preview_url": f"/preview-docx/{fid}",
                "download_url": f"/download-docx/{fid}",
                "pdf_url": f"/download-docx-pdf/{fid}",
            })

    artifacts = []
    for idx, m in enumerate(re.finditer(r":::artifact\{([^}]*)\}(.*?):::", text, re.DOTALL)):
        attrs, body = m.group(1), m.group(2).strip()
        title_m = re.search(r'title="([^"]*)"', attrs)
        artifacts.append({
            "index": idx,
            "title": title_m.group(1) if title_m else "결과물 미리보기",
            "html": body,
            "has_table": "<table" in body.lower(),
        })

    return pptx_decks, excel_files, docx_files, artifacts


class AdminHTMLTableParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.tables = []
        self._table, self._row, self._cell = None, None, None

    def handle_starttag(self, tag, attrs):
        t = tag.lower()
        if t == "table":
            self._table = []
        elif t == "tr" and self._table is not None:
            self._row = []
        elif t in ("td", "th") and self._row is not None:
            self._cell = []

    def handle_data(self, data):
        if self._cell is not None:
            self._cell.append(data)

    def handle_endtag(self, tag):
        t = tag.lower()
        if t in ("td", "th") and self._cell is not None and self._row is not None:
            self._row.append("".join(self._cell).replace("\n", " ").strip())
            self._cell = None
        elif t == "tr" and self._row is not None and self._table is not None:
            if any(self._row):
                self._table.append(self._row)
            self._row = None
        elif t == "table" and self._table is not None:
            if self._table:
                self.tables.append(self._table)
            self._table = None


def html_to_pdf_bytes(html_body):
    with tempfile.TemporaryDirectory() as tmpdir:
        in_path = os.path.join(tmpdir, "doc.html")
        profile_dir = os.path.join(tmpdir, f"lo_{uuid.uuid4().hex[:8]}")
        with open(in_path, "w", encoding="utf-8") as f:
            f.write(html_body)
        cmd = [
            "soffice",
            "--headless",
            "--norestore",
            "--nolockcheck",
            f"-env:UserInstallation=file://{profile_dir}",
            "--convert-to",
            "pdf",
            "--outdir",
            tmpdir,
            in_path,
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=60)
        out_path = os.path.join(tmpdir, "doc.pdf")
        if not os.path.isfile(out_path):
            raise RuntimeError(f"PDF 변환 실패: {res.stderr or res.stdout}")
        with open(out_path, "rb") as f:
            return f.read()


def load_admin_snapshot(start_date="", end_date="", dept="", user_id="", model="", search=""):
    db = get_db()

    dept_docs = {d["userId"]: d.get("department", "미지정") for d in db["ric_user_departments"].find({})}
    dept_list_doc = db["ric_admin_settings"].find_one({"_id": "departments"})
    departments = dept_list_doc.get("items", []) if dept_list_doc else ["영업팀", "구매/소싱팀", "QA/기술팀", "물류/VMI팀", "관리/임원"]

    users_map = {}
    for u in db["users"].find({}, {"name": 1, "username": 1, "email": 1, "role": 1, "createdAt": 1}):
        uid = str(u["_id"])
        users_map[uid] = {
            "userId": uid,
            "name": u.get("name") or u.get("username") or u.get("email") or uid[:8],
            "email": u.get("email", ""),
            "role": u.get("role", "USER"),
            "department": dept_docs.get(uid, "미지정"),
        }

    msg_query = {}
    date_q = parse_date_range(start_date, end_date)
    if date_q:
        msg_query["createdAt"] = date_q
    if user_id:
        msg_query["user"] = user_id

    raw_msgs = list(
        db["messages"]
        .find(msg_query, {
            "messageId": 1, "conversationId": 1, "user": 1, "sender": 1,
            "isCreatedByUser": 1, "text": 1, "content": 1, "model": 1,
            "tokenCount": 1, "files": 1, "error": 1, "createdAt": 1,
        })
        .sort("createdAt", 1)
    )

    convo_ids = list({m.get("conversationId") for m in raw_msgs if m.get("conversationId")})
    convo_map = {}
    if convo_ids:
        for c in db["conversations"].find(
            {"conversationId": {"$in": convo_ids}},
            {"conversationId": 1, "title": 1, "model": 1, "endpoint": 1, "updatedAt": 1},
        ):
            convo_map[c["conversationId"]] = c

    convo_groups = {}
    user_stats = {
        uid: {**u, "questions": 0, "answers": 0, "files": 0, "tokens": 0, "errors": 0, "generated_files": 0, "last_active": ""}
        for uid, u in users_map.items()
    }
    file_logs = []
    error_logs = []
    models_seen = set()

    for m in raw_msgs:
        uid = str(m.get("user") or "")
        u_info = users_map.get(uid, {"userId": uid, "name": uid[:8] or "알수없음", "email": "", "department": dept_docs.get(uid, "미지정")})
        if uid and uid not in user_stats:
            user_stats[uid] = {**u_info, "questions": 0, "answers": 0, "files": 0, "tokens": 0, "errors": 0, "generated_files": 0, "last_active": ""}

        u_dept = u_info.get("department", "미지정")
        if dept and u_dept != dept:
            continue

        m_model = m.get("model") or (convo_map.get(m.get("conversationId"), {}).get("model") if m.get("conversationId") else "") or ""
        if m_model:
            models_seen.add(m_model)
        if model and m_model != model:
            continue

        txt = extract_message_text(m)
        is_user = bool(m.get("isCreatedByUser"))
        files = m.get("files") or []
        tok = int(m.get("tokenCount") or 0)
        is_err = bool(m.get("error")) or ("⚠️" in txt and not is_user)
        if not is_user:
            pptx_decks, excel_files, docx_files, artifacts = parse_generated_files(txt)
        else:
            pptx_decks, excel_files, docx_files, artifacts = [], [], [], []
        gen_cnt = len(pptx_decks) + len(excel_files) + len(docx_files)
        kst_str = to_kst_str(m.get("createdAt"))

        if uid in user_stats:
            st = user_stats[uid]
            if is_user:
                st["questions"] += 1
            else:
                st["answers"] += 1
            st["files"] += len(files)
            st["tokens"] += tok
            if is_err:
                st["errors"] += 1
            st["generated_files"] += gen_cnt
            if kst_str and kst_str > st["last_active"]:
                st["last_active"] = kst_str

        for f in files:
            file_logs.append({
                "time": kst_str,
                "user": u_info["name"],
                "department": u_dept,
                "filename": f.get("filename") or f.get("file_id") or "파일",
                "type": f.get("type", ""),
                "size_kb": round((f.get("bytes") or 0) / 1024, 1),
                "conversationId": m.get("conversationId", ""),
            })

        if is_err:
            error_logs.append({
                "time": kst_str,
                "user": u_info["name"],
                "department": u_dept,
                "model": m_model,
                "message": txt[:300],
                "conversationId": m.get("conversationId", ""),
            })

        cid = m.get("conversationId") or f"single-{m.get('messageId')}"
        if cid not in convo_groups:
            c_meta = convo_map.get(cid, {})
            convo_groups[cid] = {
                "conversationId": cid,
                "title": c_meta.get("title") or "제목 없는 대화",
                "userId": uid,
                "userName": u_info["name"],
                "department": u_dept,
                "model": m_model or c_meta.get("model", ""),
                "updatedAt": kst_str,
                "fileCount": 0,
                "genCount": 0,
                "hasError": False,
                "messages": [],
            }
        cg = convo_groups[cid]
        if kst_str > cg["updatedAt"]:
            cg["updatedAt"] = kst_str
        cg["fileCount"] += len(files)
        cg["genCount"] += gen_cnt
        if is_err:
            cg["hasError"] = True
        cg["messages"].append({
            "messageId": m.get("messageId", ""),
            "isUser": is_user,
            "sender": m.get("sender") or ("사용자" if is_user else "AI"),
            "text": txt,
            "time": kst_str,
            "model": m_model,
            "tokens": tok,
            "isError": is_err,
            "files": [{"filename": f.get("filename", "첨부파일"), "type": f.get("type", ""), "bytes": f.get("bytes", 0)} for f in files],
            "pptxDecks": pptx_decks,
            "excelFiles": excel_files,
            "docxFiles": docx_files,
            "artifacts": artifacts,
        })

    conversations = list(convo_groups.values())
    if search:
        kw = search.lower()
        conversations = [
            c for c in conversations
            if kw in c["title"].lower()
            or kw in c["userName"].lower()
            or any(kw in msg["text"].lower() or any(kw in f["filename"].lower() for f in msg["files"]) for msg in c["messages"])
        ]
    conversations.sort(key=lambda x: x["updatedAt"], reverse=True)

    dept_stats_map = {}
    for st in user_stats.values():
        dname = st["department"]
        if dept and dname != dept:
            continue
        ds = dept_stats_map.setdefault(
            dname,
            {"department": dname, "members": 0, "questions": 0, "answers": 0, "files": 0, "tokens": 0, "errors": 0, "generated_files": 0},
        )
        ds["members"] += 1
        ds["questions"] += st["questions"]
        ds["answers"] += st["answers"]
        ds["files"] += st["files"]
        ds["tokens"] += st["tokens"]
        ds["errors"] += st["errors"]
        ds["generated_files"] += st["generated_files"]

    active_users = [u for u in user_stats.values() if (not dept or u["department"] == dept)]
    active_users.sort(key=lambda x: x["questions"], reverse=True)

    summary = {
        "total_conversations": len(conversations),
        "total_questions": sum(u["questions"] for u in active_users),
        "total_answers": sum(u["answers"] for u in active_users),
        "total_files": len(file_logs),
        "total_errors": len(error_logs),
        "total_tokens": sum(u["tokens"] for u in active_users),
        "total_generated": sum(u["generated_files"] for u in active_users),
    }

    return {
        "summary": summary,
        "departments": departments,
        "dept_stats": sorted(dept_stats_map.values(), key=lambda x: x["questions"], reverse=True),
        "user_stats": active_users,
        "conversations": conversations[:300],
        "file_logs": sorted(file_logs, key=lambda x: x["time"], reverse=True)[:500],
        "error_logs": sorted(error_logs, key=lambda x: x["time"], reverse=True)[:300],
        "models": sorted(models_seen),
    }


@router.post("/admin/api/login")
async def admin_login(request: Request):
    if not ADMIN_PASSWORD:
        return JSONResponse(status_code=503, content={"error": "ADMIN_PASSWORD 환경변수가 설정되지 않았습니다."})
    body = await request.json()
    pw = str(body.get("password") or "")
    if hmac.compare_digest(pw, ADMIN_PASSWORD):
        resp = JSONResponse({"ok": True})
        resp.set_cookie(COOKIE_NAME, make_session_token(), httponly=True, samesite="lax", max_age=86400 * 7)
        return resp
    return JSONResponse(status_code=401, content={"error": "비밀번호가 올바르지 않습니다."})


@router.post("/admin/api/logout")
async def admin_logout():
    resp = JSONResponse({"ok": True})
    resp.delete_cookie(COOKIE_NAME)
    return resp


@router.get("/admin/api/data")
async def admin_get_data(
    request: Request,
    start_date: str = "",
    end_date: str = "",
    dept: str = "",
    user_id: str = "",
    model: str = "",
    search: str = "",
):
    auth_err = require_auth(request)
    if auth_err:
        return auth_err
    try:
        data = await asyncio.to_thread(load_admin_snapshot, start_date, end_date, dept, user_id, model, search)
        return JSONResponse(data)
    except Exception as e:
        return JSONResponse(status_code=500, content={"error": f"DB 조회 오류: {e}"})


@router.post("/admin/api/user-department")
async def admin_update_user_department(request: Request):
    auth_err = require_auth(request)
    if auth_err:
        return auth_err
    body = await request.json()
    uid = str(body.get("userId") or "").strip()
    dept = str(body.get("department") or "미지정").strip() or "미지정"
    if not uid:
        return JSONResponse(status_code=400, content={"error": "userId가 필요합니다."})

    def _save():
        db = get_db()
        db["ric_user_departments"].update_one(
            {"userId": uid},
            {"$set": {"userId": uid, "department": dept, "updatedAt": datetime.now(timezone.utc)}},
            upsert=True,
        )

    await asyncio.to_thread(_save)
    return JSONResponse({"ok": True})


@router.post("/admin/api/departments")
async def admin_save_departments(request: Request):
    auth_err = require_auth(request)
    if auth_err:
        return auth_err
    body = await request.json()
    items = [str(x).strip() for x in (body.get("departments") or []) if str(x).strip()]

    def _save():
        db = get_db()
        db["ric_admin_settings"].update_one(
            {"_id": "departments"},
            {"$set": {"items": items, "updatedAt": datetime.now(timezone.utc)}},
            upsert=True,
        )

    await asyncio.to_thread(_save)
    return JSONResponse({"ok": True, "departments": items})


@router.post("/admin/api/export-html-table")
async def admin_export_html_table(request: Request):
    auth_err = require_auth(request)
    if auth_err:
        return auth_err
    body = await request.json()
    html_str = str(body.get("html") or "")
    title = str(body.get("title") or "AI_추출_표").strip()

    parser = AdminHTMLTableParser()
    parser.feed(html_str)
    if not parser.tables:
        return JSONResponse(status_code=400, content={"error": "변환할 표(<table>) 데이터가 없습니다."})

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    hdr_font = Font(bold=True, color="FFFFFF")

    for i, tbl in enumerate(parser.tables, start=1):
        ws = wb.create_sheet(title=f"Sheet{i}")
        for r_idx, row in enumerate(tbl, start=1):
            for c_idx, val in enumerate(row, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                if r_idx == 1:
                    cell.fill = hdr_fill
                    cell.font = hdr_font
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.alignment = Alignment(vertical="center", wrap_text=True)
        for col in ws.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=8)
            ws.column_dimensions[col[0].column_letter].width = min(max(max_len + 4, 12), 45)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    fname = f"{re.sub(r'[^A-Za-z0-9가-힣._-]', '_', title)}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=\"export.xlsx\"; filename*=UTF-8''{quote(fname)}"},
    )


@router.post("/admin/api/export-answer-pdf")
async def admin_export_answer_pdf(request: Request):
    auth_err = require_auth(request)
    if auth_err:
        return auth_err
    body = await request.json()
    title = str(body.get("title") or "AI_답변_결과").strip()
    raw_html = str(body.get("html") or "")
    raw_text = str(body.get("text") or "")

    if raw_html:
        full_html = f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">
<style>body{{font-family:'Malgun Gothic','NanumGothic',sans-serif;font-size:12px;margin:20px;}}
table{{border-collapse:collapse;width:100%;}}th,td{{border:1px solid #cbd5e1;padding:6px 8px;}}th{{background:#1F4E79;color:#fff;}}</style>
</head><body>{raw_html}</body></html>"""
    else:
        esc_text = html_lib.escape(raw_text).replace("\n", "<br>")
        full_html = f"""<!DOCTYPE html><html lang="ko"><head><meta charset="utf-8">
<style>body{{font-family:'Malgun Gothic','NanumGothic',sans-serif;font-size:12px;line-height:1.6;margin:24px;}}
h2{{color:#1F4E79;border-bottom:2px solid #1F4E79;padding-bottom:6px;}}</style>
</head><body><h2>{html_lib.escape(title)}</h2><div>{esc_text}</div></body></html>"""

    try:
        pdf_bytes = await asyncio.to_thread(html_to_pdf_bytes, full_html)
    except Exception as e:
        return JSONResponse(status_code=500, content={"error": f"PDF 변환 오류: {e}"})

    fname = f"{re.sub(r'[^A-Za-z0-9가-힣._-]', '_', title)}.pdf"
    return Response(
        content=pdf_bytes,
        media_type="application/pdf",
        headers={"Content-Disposition": f"attachment; filename=\"answer.pdf\"; filename*=UTF-8''{quote(fname)}"},
    )


@router.get("/admin/api/export-excel")
async def admin_export_excel(
    request: Request,
    start_date: str = "",
    end_date: str = "",
    dept: str = "",
    user_id: str = "",
    model: str = "",
    search: str = "",
):
    auth_err = require_auth(request)
    if auth_err:
        return auth_err

    snap = await asyncio.to_thread(load_admin_snapshot, start_date, end_date, dept, user_id, model, search)

    def _build_wb():
        wb = openpyxl.Workbook()
        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(bold=True, color="FFFFFF", size=11)

        def style_header(ws, headers, widths):
            ws.append(headers)
            ws.freeze_panes = "A2"
            for idx, w in enumerate(widths, start=1):
                c = ws.cell(row=1, column=idx)
                c.fill = hdr_fill
                c.font = hdr_font
                c.alignment = Alignment(horizontal="center", vertical="center")
                ws.column_dimensions[c.column_letter].width = w

        ws1 = wb.active
        ws1.title = "부서_사용자_요약"
        style_header(ws1, ["부서", "사용자명", "이메일", "질문 수", "답변 수", "첨부파일 수", "생성파일 수", "토큰 합계", "에러 건수", "최근 활동(KST)"],
                     [16, 18, 28, 12, 12, 14, 14, 15, 12, 20])
        for u in snap["user_stats"]:
            ws1.append([u["department"], u["name"], u["email"], u["questions"], u["answers"], u["files"], u["generated_files"], u["tokens"], u["errors"], u["last_active"]])

        ws2 = wb.create_sheet("상세_질의응답_이력")
        style_header(ws2, ["시간(KST)", "부서", "사용자", "대화 제목", "구분", "모델", "내용(요약)", "첨부파일", "생성파일", "에러여부", "토큰"],
                     [18, 14, 16, 26, 10, 18, 55, 28, 10, 10, 12])
        for c in snap["conversations"]:
            for m in c["messages"]:
                f_names = ", ".join(f["filename"] for f in m["files"])
                gen_n = len(m["pptxDecks"]) + len(m["excelFiles"]) + len(m["docxFiles"])
                ws2.append([
                    m["time"], c["department"], c["userName"], c["title"],
                    "질문" if m["isUser"] else "답변", m["model"], m["text"][:3000],
                    f_names, gen_n, "Y" if m["isError"] else "", m["tokens"],
                ])

        ws3 = wb.create_sheet("파일업로드_에러이력")
        style_header(ws3, ["구분", "시간(KST)", "부서", "사용자", "파일명/모델", "유형/상세", "크기(KB)"],
                     [12, 18, 14, 16, 30, 50, 12])
        for fl in snap["file_logs"]:
            ws3.append(["파일업로드", fl["time"], fl["department"], fl["user"], fl["filename"], fl["type"], fl["size_kb"]])
        for er in snap["error_logs"]:
            ws3.append(["에러/제한", er["time"], er["department"], er["user"], er["model"], er["message"], ""])

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf

    buf = await asyncio.to_thread(_build_wb)
    fname = f"RIC_AI_관리자보고서_{datetime.now(KST).strftime('%Y%m%d_%H%M')}.xlsx"
    return StreamingResponse(
        buf,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename=\"ric_admin_report.xlsx\"; filename*=UTF-8''{quote(fname)}"},
    )


@router.get("/admin")
async def admin_page(request: Request):
    authed = is_authenticated(request)
    has_pw = bool(ADMIN_PASSWORD)

    html = """<!DOCTYPE html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>(주)래전드산업(RIC) AI 관리자 대시보드</title>
<style>
  :root { --bg:#f1f5f9; --card:#ffffff; --navy:#1e3a5f; --blue:#2563eb; --text:#0f172a; --muted:#64748b; --border:#e2e8f0; --red:#dc2626; --green:#15803d; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:'Malgun Gothic', -apple-system, BlinkMacSystemFont, sans-serif; background:var(--bg); color:var(--text); }
  .login-wrap { min-height:100vh; display:flex; align-items:center; justify-content:center; padding:20px; }
  .login-card { background:#fff; padding:36px; border-radius:14px; width:100%; max-width:400px; box-shadow:0 12px 35px rgba(15,23,42,0.1); }
  .login-card h2 { margin:0 0 8px; color:var(--navy); }
  .login-card p { margin:0 0 20px; color:var(--muted); font-size:14px; }
  input, select { padding:9px 12px; border:1px solid #cbd5e1; border-radius:8px; font-size:14px; background:#fff; }
  .btn { border:none; border-radius:8px; padding:9px 15px; font-size:13px; font-weight:600; cursor:pointer; display:inline-flex; align-items:center; gap:6px; text-decoration:none; }
  .btn-primary { background:var(--blue); color:#fff; }
  .btn-green { background:var(--green); color:#fff; }
  .btn-red { background:var(--red); color:#fff; }
  .btn-light { background:#e2e8f0; color:var(--text); }
  .btn-sm { padding:5px 10px; font-size:12px; }
  .topbar { background:var(--navy); color:#fff; padding:14px 24px; display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px; }
  .topbar h1 { margin:0; font-size:18px; }
  .container { max-width:1440px; margin:0 auto; padding:18px 22px; }
  .filter-bar { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:14px 16px; display:flex; flex-wrap:wrap; gap:10px; align-items:center; margin-bottom:16px; }
  .tabs { display:flex; gap:8px; margin-bottom:16px; flex-wrap:wrap; }
  .tab { padding:10px 18px; border-radius:10px; background:#e2e8f0; border:none; font-weight:700; cursor:pointer; font-size:14px; color:#334155; }
  .tab.active { background:var(--navy); color:#fff; }
  .kpis { display:grid; grid-template-columns:repeat(auto-fit, minmax(175px, 1fr)); gap:12px; margin-bottom:18px; }
  .kpi { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:16px; }
  .kpi .lbl { font-size:12px; color:var(--muted); font-weight:600; }
  .kpi .val { font-size:24px; font-weight:800; margin-top:6px; color:var(--navy); }
  .card { background:var(--card); border:1px solid var(--border); border-radius:12px; padding:16px; margin-bottom:16px; overflow:auto; }
  .card h3 { margin:0 0 12px; font-size:15px; color:var(--navy); }
  table { width:100%; border-collapse:collapse; font-size:13px; }
  th, td { padding:10px 12px; border-bottom:1px solid var(--border); text-align:left; }
  th { background:#f8fafc; color:#334155; font-weight:700; white-space:nowrap; }
  .badge { display:inline-block; padding:2px 8px; border-radius:999px; font-size:11px; font-weight:700; background:#e0f2fe; color:#0369a1; }
  .badge-err { background:#fee2e2; color:var(--red); }
  .badge-ppt { background:#fef3c7; color:#b45309; }
  .qa-grid { display:grid; grid-template-columns:380px 1fr; gap:16px; height:72vh; }
  @media (max-width:960px) { .qa-grid { grid-template-columns:1fr; height:auto; } }
  .convo-list { background:var(--card); border:1px solid var(--border); border-radius:12px; overflow-y:auto; }
  .convo-item { padding:12px 14px; border-bottom:1px solid var(--border); cursor:pointer; }
  .convo-item:hover { background:#f8fafc; }
  .convo-item.active { background:#eff6ff; border-left:4px solid var(--blue); }
  .convo-detail { background:var(--card); border:1px solid var(--border); border-radius:12px; overflow-y:auto; padding:18px; }
  .msg { margin-bottom:16px; padding:14px 16px; border-radius:12px; border:1px solid var(--border); }
  .msg.user { background:#f8fafc; border-left:4px solid #64748b; }
  .msg.ai { background:#ffffff; border-left:4px solid var(--blue); }
  .msg-head { display:flex; justify-content:space-between; font-size:12px; color:var(--muted); margin-bottom:8px; }
  .msg-body { font-size:14px; line-height:1.6; white-space:pre-wrap; word-break:break-word; }
  .attach-row { display:flex; flex-wrap:wrap; gap:8px; margin-top:10px; align-items:center; }
  .modal-bg { position:fixed; inset:0; background:rgba(15,23,42,0.65); display:none; align-items:center; justify-content:center; z-index:999; padding:20px; }
  .modal-box { background:#fff; border-radius:12px; width:100%; max-width:1100px; height:85vh; display:flex; flex-direction:column; overflow:hidden; }
  .modal-head { padding:12px 18px; background:var(--navy); color:#fff; display:flex; justify-content:space-between; align-items:center; }
  .modal-body { flex:1; overflow:auto; padding:0; }
  .modal-body iframe { width:100%; height:100%; border:none; }
</style>
</head>
<body>
""" + ("""
<div class="login-wrap">
  <div class="login-card">
    <h2>🏢 (주)래전드산업(RIC)</h2>
    <p>AI 시스템 관리자 대시보드 로그인</p>
    """ + ("""<p style="color:#dc2626;font-weight:700;">⚠️ 서버 환경변수 ADMIN_PASSWORD가 설정되지 않았습니다.</p>""" if not has_pw else """
    <input type="password" id="pwInput" placeholder="관리자 비밀번호 입력" style="width:100%;margin-bottom:12px;" onkeydown="if(event.key==='Enter')doLogin()">
    <button class="btn btn-primary" style="width:100%;justify-content:center;" onclick="doLogin()">로그인</button>
    <div id="loginErr" style="color:#dc2626;font-size:13px;margin-top:10px;"></div>
    """) + """
  </div>
</div>
<script>
async function doLogin() {
  const pw = document.getElementById('pwInput').value;
  const r = await fetch('/admin/api/login', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({password:pw})});
  if (r.ok) location.reload();
  else { const d = await r.json(); document.getElementById('loginErr').textContent = d.error || '로그인 실패'; }
}
</script>
""" if not authed else """
<div class="topbar">
  <h1>🏢 (주)래전드산업(RIC) AI 관리자 대시보드</h1>
  <div style="display:flex;gap:10px;align-items:center;">
    <button class="btn btn-green" onclick="exportExcel()">📥 보고용 엑셀(.xlsx) 다운로드</button>
    <button class="btn btn-light" onclick="logout()">로그아웃</button>
  </div>
</div>

<div class="container">
  <div class="filter-bar">
    <label style="font-size:12px;font-weight:700;">기간:</label>
    <input type="date" id="fStart"> ~ <input type="date" id="fEnd">
    <button class="btn btn-light btn-sm" onclick="setQuickDays(0)">오늘</button>
    <button class="btn btn-light btn-sm" onclick="setQuickDays(7)">7일</button>
    <button class="btn btn-light btn-sm" onclick="setQuickDays(30)">30일</button>
    <button class="btn btn-light btn-sm" onclick="clearDates()">전체</button>
    <select id="fDept"><option value="">전체 부서</option></select>
    <select id="fUser"><option value="">전체 사용자</option></select>
    <select id="fModel"><option value="">전체 모델</option></select>
    <input type="text" id="fSearch" placeholder="제목·질문·답변·파일명 검색" style="min-width:210px;" onkeydown="if(event.key==='Enter')loadData()">
    <button class="btn btn-primary" onclick="loadData()">🔍 조회</button>
  </div>

  <div class="tabs">
    <button class="tab active" onclick="switchTab('tabOverview', this)">📊 사용량 요약</button>
    <button class="tab" onclick="switchTab('tabQA', this)">💬 부서·사용자별 질의응답</button>
    <button class="tab" onclick="switchTab('tabFiles', this)">📁 파일 업로드 · 에러 모니터링</button>
    <button class="tab" onclick="switchTab('tabDepts', this)">🏢 부서 및 사용자 관리</button>
  </div>

  <div id="tabOverview" class="tab-pane">
    <div class="kpis" id="kpiBox"></div>
    <div class="card">
      <h3>🏢 부서별 사용량 요약</h3>
      <table><thead><tr><th>부서</th><th>인원</th><th>질문 수</th><th>답변 수</th><th>첨부파일</th><th>생성파일(PPT/엑셀/워드)</th><th>토큰 합계</th><th>에러</th></tr></thead><tbody id="deptStatsBody"></tbody></table>
    </div>
    <div class="card">
      <h3>👤 사용자별 사용량 및 부서 배정</h3>
      <table><thead><tr><th>사용자</th><th>이메일</th><th>부서(즉시 변경)</th><th>질문 수</th><th>파일 수</th><th>생성파일</th><th>토큰</th><th>에러</th><th>최근 활동(KST)</th></tr></thead><tbody id="userStatsBody"></tbody></table>
    </div>
  </div>

  <div id="tabQA" class="tab-pane" style="display:none;">
    <div class="qa-grid">
      <div class="convo-list" id="convoList"></div>
      <div class="convo-detail" id="convoDetail"><p style="color:#64748b;">왼쪽에서 대화를 선택하면 질문, 답변 및 생성된 엑셀·PPTX·워드·PDF 결과물을 확인/다운로드할 수 있습니다.</p></div>
    </div>
  </div>

  <div id="tabFiles" class="tab-pane" style="display:none;">
    <div class="card">
      <h3>⚠️ 에러 및 제한 초과 발생 이력</h3>
      <table><thead><tr><th>시간(KST)</th><th>부서</th><th>사용자</th><th>모델</th><th>오류 내용</th></tr></thead><tbody id="errorLogsBody"></tbody></table>
    </div>
    <div class="card">
      <h3>📎 파일 업로드 이력</h3>
      <table><thead><tr><th>시간(KST)</th><th>부서</th><th>사용자</th><th>파일명</th><th>형식</th><th>용량(KB)</th></tr></thead><tbody id="fileLogsBody"></tbody></table>
    </div>
  </div>

  <div id="tabDepts" class="tab-pane" style="display:none;">
    <div class="card">
      <h3>🏢 사내 부서 목록 관리</h3>
      <div style="display:flex;gap:8px;margin-bottom:14px;flex-wrap:wrap;">
        <input type="text" id="newDeptInput" placeholder="새 부서명 입력 (예: 해외영업2팀)">
        <button class="btn btn-primary" onclick="addDepartment()">+ 부서 추가</button>
      </div>
      <div id="deptChips" style="display:flex;gap:8px;flex-wrap:wrap;"></div>
    </div>
  </div>
</div>

<div class="modal-bg" id="previewModal">
  <div class="modal-box">
    <div class="modal-head">
      <span id="modalTitle" style="font-weight:700;">미리보기</span>
      <button class="btn btn-light btn-sm" onclick="closeModal()">✕ 닫기</button>
    </div>
    <div class="modal-body" id="modalBody"></div>
  </div>
</div>

<script>
let DATA = null;
let SELECTED_CID = null;

function esc(s) {
  return String(s ?? '').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
}
function kstToday(offsetDays=0) {
  const d = new Date(Date.now() + 9*3600*1000 + offsetDays*86400*1000);
  return d.toISOString().slice(0,10);
}
function setQuickDays(days) {
  document.getElementById('fStart').value = kstToday(-days);
  document.getElementById('fEnd').value = kstToday(0);
  loadData();
}
function clearDates() {
  document.getElementById('fStart').value = '';
  document.getElementById('fEnd').value = '';
  loadData();
}
function switchTab(id, btn) {
  document.querySelectorAll('.tab-pane').forEach(el => el.style.display='none');
  document.querySelectorAll('.tab').forEach(el => el.classList.remove('active'));
  document.getElementById(id).style.display='block';
  btn.classList.add('active');
}
function buildQueryParams() {
  const p = new URLSearchParams();
  for (const [k, id] of [['start_date','fStart'],['end_date','fEnd'],['dept','fDept'],['user_id','fUser'],['model','fModel'],['search','fSearch']]) {
    const v = document.getElementById(id).value.trim();
    if (v) p.set(k, v);
  }
  return p.toString();
}
function exportExcel() {
  window.open('/admin/api/export-excel?' + buildQueryParams(), '_blank');
}
async function logout() {
  await fetch('/admin/api/logout', {method:'POST'});
  location.reload();
}
async function loadData() {
  const r = await fetch('/admin/api/data?' + buildQueryParams());
  if (r.status === 401) { location.reload(); return; }
  DATA = await r.json();
  if (!r.ok) { alert(DATA.error || '조회 실패'); return; }
  populateFilters();
  renderOverview();
  renderConvoList();
  renderFilesAndErrors();
  renderDeptManager();
}
function populateFilters() {
  const fDept = document.getElementById('fDept');
  const curD = fDept.value;
  fDept.innerHTML = '<option value="">전체 부서</option>' +
    [...new Set([...DATA.departments, '미지정'])].map(d => `<option value="${esc(d)}" ${d===curD?'selected':''}>${esc(d)}</option>`).join('');

  const fUser = document.getElementById('fUser');
  const curU = fUser.value;
  fUser.innerHTML = '<option value="">전체 사용자</option>' +
    DATA.user_stats.map(u => `<option value="${esc(u.userId)}" ${u.userId===curU?'selected':''}>${esc(u.name)} (${esc(u.department)})</option>`).join('');

  const fModel = document.getElementById('fModel');
  const curM = fModel.value;
  fModel.innerHTML = '<option value="">전체 모델</option>' +
    DATA.models.map(m => `<option value="${esc(m)}" ${m===curM?'selected':''}>${esc(m)}</option>`).join('');
}
function renderOverview() {
  const s = DATA.summary;
  const items = [
    ['총 대화방', s.total_conversations],
    ['총 질문 수', s.total_questions],
    ['총 답변 수', s.total_answers],
    ['첨부파일 수', s.total_files],
    ['생성파일(PPT/엑셀/워드)', s.total_generated],
    ['총 토큰', s.total_tokens.toLocaleString()],
    ['에러/제한', s.total_errors],
  ];
  document.getElementById('kpiBox').innerHTML = items.map(([l,v]) => `<div class="kpi"><div class="lbl">${l}</div><div class="val">${v}</div></div>`).join('');

  document.getElementById('deptStatsBody').innerHTML = DATA.dept_stats.map(d => `
    <tr><td><span class="badge">${esc(d.department)}</span></td><td>${d.members}명</td><td>${d.questions}</td><td>${d.answers}</td><td>${d.files}</td><td>${d.generated_files}</td><td>${d.tokens.toLocaleString()}</td><td>${d.errors ? `<span class="badge badge-err">${d.errors}</span>` : 0}</td></tr>
  `).join('') || '<tr><td colspan="8">데이터가 없습니다.</td></tr>';

  const deptOpts = [...new Set([...DATA.departments, '미지정'])];
  document.getElementById('userStatsBody').innerHTML = DATA.user_stats.map(u => `
    <tr>
      <td><b>${esc(u.name)}</b></td>
      <td>${esc(u.email)}</td>
      <td>
        <select onchange="changeUserDept('${esc(u.userId)}', this.value)">
          ${deptOpts.map(d => `<option value="${esc(d)}" ${d===u.department?'selected':''}>${esc(d)}</option>`).join('')}
        </select>
      </td>
      <td>${u.questions}</td><td>${u.files}</td><td>${u.generated_files}</td><td>${u.tokens.toLocaleString()}</td>
      <td>${u.errors ? `<span class="badge badge-err">${u.errors}</span>` : 0}</td>
      <td>${esc(u.last_active)}</td>
    </tr>
  `).join('');
}
async function changeUserDept(userId, department) {
  const r = await fetch('/admin/api/user-department', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({userId, department})});
  if (r.ok) loadData();
  else alert('부서 변경 실패');
}
function renderConvoList() {
  const el = document.getElementById('convoList');
  if (!DATA.conversations.length) {
    el.innerHTML = '<div style="padding:20px;color:#64748b;">조건에 맞는 대화가 없습니다.</div>';
    document.getElementById('convoDetail').innerHTML = '';
    return;
  }
  el.innerHTML = DATA.conversations.map(c => `
    <div class="convo-item ${c.conversationId===SELECTED_CID?'active':''}" onclick="selectConvo('${esc(c.conversationId)}')">
      <div style="display:flex;justify-content:space-between;font-size:11px;color:#64748b;margin-bottom:4px;">
        <span><span class="badge">${esc(c.department)}</span> ${esc(c.userName)}</span>
        <span>${esc(c.updatedAt)}</span>
      </div>
      <div style="font-weight:700;font-size:13px;margin-bottom:4px;">${esc(c.title)}</div>
      <div style="font-size:11px;color:#64748b;display:flex;gap:6px;flex-wrap:wrap;">
        <span>${esc(c.model)}</span>
        ${c.fileCount ? `<span class="badge">📎 ${c.fileCount}</span>` : ''}
        ${c.genCount ? `<span class="badge badge-ppt">📄 생성파일 ${c.genCount}</span>` : ''}
        ${c.hasError ? `<span class="badge badge-err">⚠️ 에러</span>` : ''}
      </div>
    </div>
  `).join('');
}
function cleanDisplayText(txt) {
  return esc(txt).replace(/:::artifact\{[^}]*\}[\s\S]*?:::/g, '<div style="color:#2563eb;font-weight:700;margin:8px 0;">[📊 아래 미리보기/다운로드 버튼으로 확인해 주세요]</div>');
}
function selectConvo(cid) {
  SELECTED_CID = cid;
  renderConvoList();
  const c = DATA.conversations.find(x => x.conversationId === cid);
  if (!c) return;
  document.getElementById('convoDetail').innerHTML = `
    <div style="border-bottom:1px solid #e2e8f0;padding-bottom:12px;margin-bottom:16px;">
      <h2 style="margin:0 0 6px;font-size:17px;">${esc(c.title)}</h2>
      <span class="badge">${esc(c.department)}</span> <b>${esc(c.userName)}</b> · <span style="color:#64748b;font-size:12px;">${esc(c.model)} · ${esc(c.updatedAt)}</span>
    </div>
    ${c.messages.map((m, idx) => `
      <div class="msg ${m.isUser?'user':'ai'}">
        <div class="msg-head">
          <span><b>${m.isUser ? '👤 질문 ('+esc(c.userName)+')' : '🤖 답변 ('+esc(m.sender)+')'}</b> ${m.isError ? '<span class="badge badge-err">오류</span>' : ''}</span>
          <span>${esc(m.time)} · ${m.tokens ? m.tokens+' tokens' : ''}</span>
        </div>
        <div class="msg-body">${cleanDisplayText(m.text)}</div>
        ${m.files.length ? `<div class="attach-row">${m.files.map(f => `<span class="badge">📎 ${esc(f.filename)} (${Math.round((f.bytes||0)/1024)}KB)</span>`).join('')}</div>` : ''}
        ${m.pptxDecks.length ? `<div class="attach-row">${m.pptxDecks.map(d => `
          <button class="btn btn-primary btn-sm" onclick="openIframeModal('📊 PPTX 미리보기', '${esc(d.preview_url)}')">🖥️ PPTX 미리보기</button>
          <a class="btn btn-green btn-sm" href="${esc(d.download_url)}" target="_blank">⬇️ PPTX 다운로드</a>
          <a class="btn btn-red btn-sm" href="${esc(d.pdf_url)}" target="_blank">📕 PDF 다운로드</a>
        `).join('')}</div>` : ''}
        ${m.excelFiles.length ? `<div class="attach-row">${m.excelFiles.map(x => `
          <button class="btn btn-primary btn-sm" onclick="openIframeModal('📊 엑셀 미리보기', '${esc(x.preview_url)}')">📊 엑셀 표 미리보기</button>
          <a class="btn btn-green btn-sm" href="${esc(x.download_url)}" target="_blank">⬇️ 엑셀(.xlsx) 다운로드</a>
        `).join('')}</div>` : ''}
        ${m.docxFiles.length ? `<div class="attach-row">${m.docxFiles.map(w => `
          <button class="btn btn-primary btn-sm" onclick="openIframeModal('📘 워드 미리보기', '${esc(w.preview_url)}')">🖥️ 워드 미리보기</button>
          <a class="btn btn-green btn-sm" href="${esc(w.download_url)}" target="_blank">⬇️ 워드(.docx) 다운로드</a>
          <a class="btn btn-red btn-sm" href="${esc(w.pdf_url)}" target="_blank">📕 PDF 다운로드</a>
        `).join('')}</div>` : ''}
        ${m.artifacts.length ? `<div class="attach-row">${m.artifacts.map((a, aIdx) => `
          <button class="btn btn-primary btn-sm" onclick="openArtifactModal('${esc(c.conversationId)}', ${idx}, ${aIdx})">📊 ${esc(a.title)} 미리보기</button>
          ${a.has_table ? `<button class="btn btn-green btn-sm" onclick="downloadArtifactExcel('${esc(c.conversationId)}', ${idx}, ${aIdx})">⬇️ 엑셀(.xlsx) 다운로드</button>` : ''}
          <button class="btn btn-red btn-sm" onclick="downloadArtifactPdf('${esc(c.conversationId)}', ${idx}, ${aIdx})">📕 PDF 다운로드</button>
        `).join('')}</div>` : ''}
        ${!m.isUser ? `<div class="attach-row"><button class="btn btn-light btn-sm" onclick="downloadAnswerPdf('${esc(c.conversationId)}', ${idx})">📕 이 답변 PDF 저장</button></div>` : ''}
      </div>
    `).join('')}
  `;
}
function openIframeModal(title, url) {
  document.getElementById('modalTitle').textContent = title;
  document.getElementById('modalBody').innerHTML = `<iframe src="${url}"></iframe>`;
  document.getElementById('previewModal').style.display = 'flex';
}
function openArtifactModal(cid, mIdx, aIdx) {
  const c = DATA.conversations.find(x => x.conversationId === cid);
  const art = c.messages[mIdx].artifacts[aIdx];
  document.getElementById('modalTitle').textContent = art.title;
  const iframe = document.createElement('iframe');
  iframe.sandbox = 'allow-scripts';
  iframe.srcdoc = art.html;
  const body = document.getElementById('modalBody');
  body.innerHTML = '';
  body.appendChild(iframe);
  document.getElementById('previewModal').style.display = 'flex';
}
async function downloadArtifactExcel(cid, mIdx, aIdx) {
  const c = DATA.conversations.find(x => x.conversationId === cid);
  const art = c.messages[mIdx].artifacts[aIdx];
  const r = await fetch('/admin/api/export-html-table', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({html:art.html, title:art.title})});
  if (!r.ok) { const d = await r.json(); alert(d.error || '추출 실패'); return; }
  const blob = await r.blob();
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = (art.title || 'export') + '.xlsx';
  a.click();
}
async function downloadArtifactPdf(cid, mIdx, aIdx) {
  const c = DATA.conversations.find(x => x.conversationId === cid);
  const art = c.messages[mIdx].artifacts[aIdx];
  const r = await fetch('/admin/api/export-answer-pdf', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({html:art.html, title:art.title})});
  if (!r.ok) { const d = await r.json(); alert(d.error || 'PDF 변환 실패'); return; }
  const blob = await r.blob();
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = (art.title || 'export') + '.pdf';
  a.click();
}
async function downloadAnswerPdf(cid, mIdx) {
  const c = DATA.conversations.find(x => x.conversationId === cid);
  const msg = c.messages[mIdx];
  const r = await fetch('/admin/api/export-answer-pdf', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({text:msg.text, title:c.title || 'AI_답변'})});
  if (!r.ok) { const d = await r.json(); alert(d.error || 'PDF 변환 실패'); return; }
  const blob = await r.blob();
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = (c.title || 'AI_답변') + '.pdf';
  a.click();
}
function closeModal() {
  document.getElementById('previewModal').style.display = 'none';
  document.getElementById('modalBody').innerHTML = '';
}
function renderFilesAndErrors() {
  document.getElementById('errorLogsBody').innerHTML = DATA.error_logs.map(e => `
    <tr><td>${esc(e.time)}</td><td><span class="badge">${esc(e.department)}</span></td><td>${esc(e.user)}</td><td>${esc(e.model)}</td><td style="color:#dc2626;">${esc(e.message)}</td></tr>
  `).join('') || '<tr><td colspan="5">에러 이력이 없습니다.</td></tr>';

  document.getElementById('fileLogsBody').innerHTML = DATA.file_logs.map(f => `
    <tr><td>${esc(f.time)}</td><td><span class="badge">${esc(f.department)}</span></td><td>${esc(f.user)}</td><td><b>${esc(f.filename)}</b></td><td>${esc(f.type)}</td><td>${f.size_kb}</td></tr>
  `).join('') || '<tr><td colspan="6">업로드된 파일 이력이 없습니다.</td></tr>';
}
function renderDeptManager() {
  document.getElementById('deptChips').innerHTML = DATA.departments.map(d => `
    <span class="badge" style="font-size:13px;padding:6px 12px;">${esc(d)} <a href="#" onclick="removeDept('${esc(d)}');return false;" style="margin-left:6px;color:#dc2626;text-decoration:none;">✕</a></span>
  `).join('');
}
async function addDepartment() {
  const v = document.getElementById('newDeptInput').value.trim();
  if (!v || DATA.departments.includes(v)) return;
  const list = [...DATA.departments, v];
  await fetch('/admin/api/departments', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({departments:list})});
  document.getElementById('newDeptInput').value = '';
  loadData();
}
async function removeDept(d) {
  if (!confirm(`'${d}' 부서를 목록에서 삭제할까요?`)) return;
  const list = DATA.departments.filter(x => x !== d);
  await fetch('/admin/api/departments', {method:'POST', headers:{'Content-Type':'application/json'}, body:JSON.stringify({departments:list})});
  loadData();
}

setQuickDays(7);
</script>
""") + """
</body>
</html>"""
    return HTMLResponse(content=html)
