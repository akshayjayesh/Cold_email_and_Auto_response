from fastapi import FastAPI, HTTPException, Query
from pydantic import BaseModel, EmailStr
from typing import Optional, List
from openpyxl import load_workbook
import os, csv, asyncio, json, re, imaplib, email
from email.header import decode_header, make_header
from openai import OpenAI

from .settings import settings
from .mail import send_plain_email
from .scrape import fetch_site  # structured scraper

app = FastAPI(title="Service Outreach API", version="0.3.0")
client = OpenAI(api_key=settings.OPENAI_API_KEY)

# ------------ data models ------------
class RowIn(BaseModel):
    name: str
    email: EmailStr
    company: str
    website: str
    position: Optional[str] = None
    context: Optional[str] = None

class BatchRequest(BaseModel):
    rows: List[RowIn]
    throttle_ms: int = 800
    attach_path: Optional[str] = None

REQUIRED_COLS = ["Name","Email","Company","Website","Position","Context"]

# ------------ loaders ------------
def _rows_from_xlsx(path: str, sheet: str | None) -> list[RowIn]:
    wb = load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    headers = [str(c.value).strip() if c.value else "" for c in next(ws.iter_rows(min_row=1, max_row=1))]
    miss = [h for h in REQUIRED_COLS if h not in headers]
    if miss: raise HTTPException(400, f"Missing columns: {', '.join(miss)}")
    idx = {h: headers.index(h) for h in REQUIRED_COLS}
    rows: list[RowIn] = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        def val(col: str) -> str:
            i = idx[col]; v = r[i] if i < len(r) else None
            return (str(v).strip() if v is not None else "")
        name, email_, company, website = val("Name"), val("Email"), val("Company"), val("Website")
        position, context = val("Position") or None, val("Context") or None
        if not (name and email_ and company and website): continue
        rows.append(RowIn(name=name, email=email_, company=company, website=website, position=position, context=context))
    return rows

def _rows_from_csv(path: str) -> list[RowIn]:
    rows: list[RowIn] = []
    with open(path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        miss = [h for h in REQUIRED_COLS if h not in (reader.fieldnames or [])]
        if miss: raise HTTPException(400, f"Missing columns: {', '.join(miss)}")
        for rec in reader:
            name = (rec.get("Name") or "").strip()
            email_ = (rec.get("Email") or "").strip()
            company = (rec.get("Company") or "").strip()
            website = (rec.get("Website") or "").strip()
            position = (rec.get("Position") or "").strip() or None
            context = (rec.get("Context") or "").strip() or None
            if not (name and email_ and company and website): continue
            rows.append(RowIn(name=name, email=email_, company=company, website=website, position=position, context=context))
    return rows

def _load_rows(path: str, sheet: str | None) -> list[RowIn]:
    ext = os.path.splitext(path)[1].lower()
    try:
        if ext in [".xlsx", ".xlsm", ".xltx", ".xltm"]: return _rows_from_xlsx(path, sheet)
        if ext == ".csv": return _rows_from_csv(path)
        raise HTTPException(400, f"Unsupported file: {ext}. Use .xlsx or .csv")
    except HTTPException: raise
    except Exception as e: raise HTTPException(400, f"Failed to open file: {e}")

# ------------ personalization helpers ------------
def _normalize_company(company: str, website: str, title: str) -> str:
    if company and "@" not in company: return company
    m = re.sub(r"https?://", "", website).split("/")[0]
    domain = m.split(":")[0]
    brand = domain.split(".")[0].capitalize() if domain else ""
    title_brand = title.split("|")[0].split("–")[0].split("-")[0].strip()
    return title_brand or brand or company

def _infer_vertical(text: str) -> str:
    pairs = [("ecommerce", r"(ecommerce|shop|cart|checkout|shopify)"),
             ("healthcare", r"(clinic|patient|appointment|hospital|dental)"),
             ("saas", r"(saas|platform|api|dashboard|subscription)")]
    for label, pat in pairs:
        if re.search(pat, text, re.I): return label
    return "general"

def _site_observations(info: dict) -> dict:
    text = (info.get("title","") + " " + info.get("description","") + " " + info.get("text","")).lower()
    obs = []
    if "book demo" in text or "schedule demo" in text: obs.append("Optimize demo→opportunity with routing + reminders")
    if "pricing" in text: obs.append("Track pricing interactions to improve funnel forecasts")
    if "blog" in text: obs.append("Add lead magnets + retargeting to capture readers")
    return {"vertical": _infer_vertical(text), "ideas": (obs[:3] or None)}

def _wrap_body(recipient_name: str, sender_sig: str, draft_body: str) -> str:
    return f"Hi {recipient_name},\n\n{draft_body}\n\nBest,\n{sender_sig}\n"

def _rb_email(company: str, website: str, recipient_name: str, context: Optional[str], info: dict) -> dict:
    brand = _normalize_company(company, website, info.get("title",""))
    h1 = info.get("h1", [])
    hook = h1[0] if h1 else (info.get("description") or info.get("title") or website)
    vs = _site_observations(info)
    ideas = vs["ideas"] or ["Increase qualified leads with form/chat capture",
                            "Add analytics to locate funnel drop-offs",
                            "Automate repetitive replies and routing"]
    ctx = f" aligned to your goal of {context}" if context else ""
    subject = f"{brand}: quick wins from your site"
    body = (
        f"I looked at {website}—noticed “{hook}”. Here are focused ways we can help{ctx}:\n"
        f"- {ideas[0]}\n- {ideas[1]}\n- {ideas[2]}\n\n"
        "If useful, I can share a one-pager with exact steps and metrics. "
        "Open to a 15-minute call this week?"
    )
    return {"subject": subject[:58], "body": body}

# ------------ drafting ------------
async def _draft_email(company: str, website: str, recipient_name: str, context: Optional[str]) -> dict:
    info = await fetch_site(website)
    prompt = f"""
Use the site info to write a personalized cold email for {company}.

Site:
URL: {info['url']}
Title: {info['title']}
Description: {info['description']}
H1: {info['h1']}
Excerpt: {(info['text'] or '')[:800]}

Return JSON ONLY: {{"subject":"...","body":"..."}}
Rules: subject <60 chars; body 110–140 words; first line references a real page element; include 2–3 concrete improvements; mention how we help (LLM automation, integrations, analytics); single CTA for a 15-min call; context={context or "none"}; plain text.
"""
    try:
        resp = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[{"role":"user","content":prompt}],
            temperature=0.3,
            max_tokens=380,
            response_format={"type":"json_object"},
        )
        return json.loads(resp.choices[0].message.content)
    except Exception as e:
        print(f"[draft][fallback] {company}: {e}")
        return _rb_email(company, website, recipient_name, context, info)

# ------------ send loop ------------
async def _process_rows(rows: list[RowIn], throttle_ms: int, attach_path: Optional[str]):
    sent, errors = [], []
    for row in rows:
        try:
            print(f"[send] drafting → {row.company} <{row.email}> ({row.website})")
            draft = await _draft_email(row.company, row.website, row.name, row.context)
            subject = draft["subject"]
            body = _wrap_body(row.name, f"{settings.SENDER_NAME}\n{settings.SMTP_EMAIL}", draft["body"])
            print(f"[send] smtp → {row.email} | subject='{subject}'")
            send_plain_email(row.email, subject, body, attach_path=attach_path)
            sent.append({"email": row.email, "company": row.company, "subject": subject})
            await asyncio.sleep(throttle_ms / 1000)
        except Exception as e:
            err = {"email": row.email, "company": row.company, "error": str(e)}
            print(f"[send][error] {err}")
            errors.append(err)
    return {"sent": sent, "errors": errors, "count": {"sent": len(sent), "errors": len(errors)}}

# ------------ reply watcher (scans last N messages, not only UNSEEN) ------------
# ------------ reply watcher (scan last N, not only UNSEEN) ------------
_POSITIVE_PAT = re.compile(
    r"\b(yes|sounds good|interested|schedule|book|let'?s (talk|chat|do it|proceed)|go ahead|keen|sure|works)\b",
    re.I,
)

def _msg_to_text(msg: email.message.Message) -> str:
    if msg.is_multipart():
        for part in msg.walk():
            if part.get_content_type() == "text/plain":
                try:
                    return part.get_payload(decode=True).decode(part.get_content_charset() or "utf-8", "ignore")
                except Exception:
                    continue
        try:
            return msg.get_payload(0).get_payload(decode=True).decode("utf-8", "ignore")
        except Exception:
            return ""
    try:
        return msg.get_payload(decode=True).decode(msg.get_content_charset() or "utf-8", "ignore")
    except Exception:
        return ""

def _subject(msg: email.message.Message) -> str:
    raw = msg.get("Subject", "")
    try:
        return str(make_header(decode_header(raw)))
    except Exception:
        return raw

def _name_addr(addr_header: str) -> tuple[str, str]:
    n, a = email.utils.parseaddr(addr_header or "")
    return (n, (a or "").lower())

def _looks_positive(body: str) -> bool:
    return bool(_POSITIVE_PAT.search(body))

def _is_reply(msg: email.message.Message) -> bool:
    return bool(msg.get("In-Reply-To") or msg.get("References") or _subject(msg).strip().lower().startswith("re:"))

async def reply_watcher():
    if not settings.ENABLE_REPLY_AUTOFOLLOWUP:
        return
    host = settings.IMAP_HOST
    port = settings.IMAP_PORT
    user = settings.IMAP_EMAIL or settings.SMTP_EMAIL
    pw   = settings.IMAP_APP_PASSWORD or settings.SMTP_APP_PASSWORD

    LOOKBACK_COUNT = 50
    processed_uids: set[bytes] = set()
    last_seen_uid: bytes | None = None  # only process UIDs > this

    while True:
        try:
            with imaplib.IMAP4_SSL(host, port) as M:
                M.login(user, pw)
                M.select("INBOX")

                # On first run, record the current tip so we ignore historical mail
                typ, data = M.uid("SEARCH", None, "ALL")
                if typ != "OK":
                    M.logout()
                    await asyncio.sleep(max(10, settings.REPLY_POLL_SECONDS))
                    continue

                uids = data[0].split()
                if last_seen_uid is None:
                    last_seen_uid = uids[-1] if uids else b"0"   # set tip and skip old mail
                    M.logout()
                    await asyncio.sleep(max(10, settings.REPLY_POLL_SECONDS))
                    continue

                # Only process strictly newer UIDs
                new_uids = [u for u in uids if int(u) > int(last_seen_uid)]
                # Safety: cap to last N so bursts don’t overwhelm
                new_uids = new_uids[-LOOKBACK_COUNT:]

                for uid in new_uids:
                    if uid in processed_uids:
                        continue
                    typ, raw = M.uid("FETCH", uid, "(RFC822)")
                    if typ != "OK" or not raw or not raw[0]:
                        continue

                    msg = email.message_from_bytes(raw[0][1])
                    frm_name, frm_addr = _name_addr(msg.get("From"))
                    # ignore our own outbound
                    if frm_addr == (settings.SMTP_EMAIL or "").lower():
                        processed_uids.add(uid)
                        continue

                    body = _msg_to_text(msg)
                    subj = _subject(msg)
                    is_reply = _is_reply(msg)
                    positive = _looks_positive(body)
                    print(f"[watch] from={frm_addr} reply={is_reply} positive={positive} subj='{subj}'")

                    if is_reply and positive:
                        follow_subject = "Re: " + subj if subj else "Next step"
                        send_plain_email(
                            to_email=frm_addr,
                            subject=follow_subject,
                            body_plain=(
                                f"Great to hear, {frm_name or 'there'}.\n\n"
                                f"Here is a Google Meet link: {settings.MEET_LINK}\n"
                                "If you prefer, share a time and I will send a calendar invite.\n\n"
                                f"{settings.SENDER_NAME}\n{settings.SMTP_EMAIL}\n"
                            ),
                            attach_path=None,
                        )
                        print(f"[autofollowup] sent to {frm_addr}")

                    processed_uids.add(uid)
                    # advance tip
                    if int(uid) > int(last_seen_uid):
                        last_seen_uid = uid

                M.logout()
        except Exception as e:
            print(f"[reply_watcher][error] {e}")

        await asyncio.sleep(max(10, settings.REPLY_POLL_SECONDS))

# ------------ endpoints ------------
@app.get("/health")
def health(): return {"ok": True}

@app.post("/send/from-excel")
async def send_from_excel(
    path: str | None = Query(None, description="Path to .csv or .xlsx; defaults to settings.EXCEL_PATH"),
    sheet: str | None = Query(None, description="Sheet for .xlsx"),
    throttle_ms: int = Query(800, ge=0),
    attach_path: str | None = Query(None),
):
    xls = path or settings.EXCEL_PATH
    if not xls: raise HTTPException(400, "File path missing")
    rows = _load_rows(xls, sheet)
    return await _process_rows(rows, throttle_ms, attach_path)

@app.post("/send/batch")
async def send_batch(req: BatchRequest):
    return await _process_rows(req.rows, req.throttle_ms, req.attach_path)

# ------------ startup tasks ------------
@app.on_event("startup")
async def autosend_startup():
    # auto-send batch
    if settings.AUTO_SEND_FROM_EXCEL:
        await asyncio.sleep(settings.STARTUP_DELAY_SEC)
        try:
            if not settings.EXCEL_PATH:
                print("[autosend] EXCEL_PATH not set. Skipping.")
            else:
                rows = _load_rows(settings.EXCEL_PATH, settings.EXCEL_SHEET)
                print(f"[autosend] processing {len(rows)} rows")
                result = await _process_rows(rows, settings.THROTTLE_MS, attach_path=None)
                print(f"[autosend] done: {result['count']}")
                for e in result["errors"]: print(f"[autosend][error] {e}")
        except Exception as e:
            print(f"[autosend] failed: {e}")

    # start reply watcher
    asyncio.create_task(reply_watcher())
