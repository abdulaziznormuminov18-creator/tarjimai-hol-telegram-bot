"""Tarjimai Hol Telegram boti — Vercel (serverless) + Telegram webhook.

Vercel Python funksiyasi uchun standart `handler(BaseHTTPRequestHandler)` shakli
ishlatilgan. Polling YO'Q: Telegram har xabarda shu manzilga POST yuboradi.

Environment Variables (Vercel -> Settings -> Environment Variables):
    BOT_TOKEN       BotFather bergan token
    WEBHOOK_SECRET  faqat lotin harf, raqam, _ va - (masalan: Abc123_xyz-789)
"""
import hmac
import io
import json
import os
import re
import traceback
from http.server import BaseHTTPRequestHandler
from urllib.parse import parse_qs, urlparse
from xml.sax.saxutils import escape

import requests
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer

TOKEN = os.environ.get("BOT_TOKEN", "").strip()
SECRET = os.environ.get("WEBHOOK_SECRET", "").strip()
API = "https://api.telegram.org/bot" + TOKEN

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


# --------------------------------------------------------------------------
# Yordamchilar
# --------------------------------------------------------------------------
def log(*parts):
    """Vercel loglariga yozadi. Tokenni yashiradi; foydalanuvchi matnini YOZMAYDI."""
    text = " ".join(str(p) for p in parts)
    if TOKEN:
        text = text.replace(TOKEN, "<TOKEN>")
    print(text, flush=True)


def tg(method, data=None, files=None, json_body=None):
    try:
        r = requests.post(API + "/" + method, data=data, files=files, json=json_body, timeout=20)
        if not r.ok:
            log("Telegram xatosi:", method, r.status_code, r.text[:300])
        return r
    except Exception as e:  # tarmoq xatosi
        log("Telegram so'rovi yiqildi:", method, repr(e))
        return None


def send_text(chat_id, text):
    tg("sendMessage", data={"chat_id": chat_id, "text": text})


def send_file(chat_id, filename, content, mime, caption):
    tg("sendDocument", data={"chat_id": chat_id, "caption": caption},
       files={"document": (filename, content, mime)})


# --------------------------------------------------------------------------
# PDF uchun shrift (Times New Roman bilan bir xil o'lchamli Liberation Serif).
# Standart Helvetica o‘ g‘ kabi belgilarni to'g'ri chiqarmaydi, shuning uchun TTF.
# --------------------------------------------------------------------------
def _find_font(name):
    here = os.path.dirname(os.path.abspath(__file__))
    root = os.path.dirname(here)
    for folder in (root, here, os.path.join(root, "fonts"), os.getcwd()):
        p = os.path.join(folder, name)
        if os.path.exists(p):
            return p
    return None


def _register_fonts():
    reg = _find_font("LiberationSerif-Regular.ttf")
    bold = _find_font("LiberationSerif-Bold.ttf")
    if reg and bold:
        pdfmetrics.registerFont(TTFont("LibSerif", reg))
        pdfmetrics.registerFont(TTFont("LibSerif-Bold", bold))
        pdfmetrics.registerFontFamily("LibSerif", normal="LibSerif", bold="LibSerif-Bold")
        return "LibSerif", "LibSerif-Bold"
    log("OGOHLANTIRISH: shrift fayllari topilmadi, Helvetica ishlatiladi")
    return "Helvetica", "Helvetica-Bold"


FONT, FONT_BOLD = _register_fonts()


# --------------------------------------------------------------------------
# Hujjat yaratish
# --------------------------------------------------------------------------
FIELDS = ["name", "birth", "identity", "education", "legal_self", "legal_family",
          "foreign", "abroad_family", "relatives", "activity", "address", "confirmation"]

LABELS = [
    "F.I.Sh.",
    "Tug‘ilgan sana va joy",
    "Familiya/ism/otasining ismi o‘zgarishi, fuqarolik va millat",
    "Ma’lumot va hozirgi o‘qish/ish joyi",
    "O‘zingizning sud/tergov holatingiz",
    "Yaqin qarindoshlarning sud/tergov holati",
    "Chet elda bo‘lganingiz haqida",
    "Chet elda yashovchi qarindoshlar haqida",
    "Yaqin qarindoshlar (batafsil, alohida qatorda)",
    "O‘quv/mehnat faoliyati (alohida qatorda)",
    "Yashash va doimiy ro‘yxat manzili",
    "Tasdiqlash jumlasi yoki imzo ostidagi F.I.Sh.",
]

SIGN_GAP = " " * 8


def build_docx(d):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Cm(1.7); sec.bottom_margin = Cm(1.6)
    sec.left_margin = Cm(2.2); sec.right_margin = Cm(2.0)
    style = doc.styles["Normal"]
    style.font.name = "Times New Roman"; style.font.size = Pt(12)
    style.paragraph_format.space_after = Pt(3)

    def para(text="", center=False, bold=False, indent=True):
        p = doc.add_paragraph()
        if center:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif indent:
            p.paragraph_format.first_line_indent = Cm(1)
        if text:
            r = p.add_run(text); r.bold = bold
        return p

    p = para(center=True); r = p.add_run("TARJIMAI HOL"); r.bold = True; r.font.size = Pt(14)
    para(f"Men {d['name']}, {d['birth']}. {_sentence(d['identity'])} {_sentence(d['education'])}")
    for k in ["legal_self", "legal_family", "foreign", "abroad_family"]:
        para(d[k])
    para("Mening yaqin qarindoshlarim:", center=True, bold=True)
    for line in d["relatives"].splitlines():
        if line.strip():
            para(line.strip())
    para("Mening o‘quv va mehnat faoliyatim:", center=True, bold=True)
    for line in d["activity"].splitlines():
        if line.strip():
            para(line.strip())
    para("Yashash va doimiy ro‘yxatda turish manzilim: " + d["address"])
    para("Tarjimai holni shaxsan va to‘g‘ri to‘ldirdim, barcha ma’lumotlar to‘g‘riligini tasdiqlayman.")
    para(f"To‘ldirilgan sana: «____» ___________ 202___ yil{SIGN_GAP}{d['name']}", indent=False)
    b = io.BytesIO(); doc.save(b)
    return b.getvalue()


def build_pdf(d):
    b = io.BytesIO()
    styles = getSampleStyleSheet()
    body = ParagraphStyle("UzBody", parent=styles["Normal"], fontName=FONT, fontSize=12,
                          leading=15.5, spaceAfter=4, firstLineIndent=28)
    title = ParagraphStyle("UzTitle", parent=styles["Normal"], fontName=FONT_BOLD, fontSize=14,
                           leading=18, alignment=TA_CENTER, spaceAfter=10)
    section = ParagraphStyle("UzSection", parent=styles["Normal"], fontName=FONT_BOLD, fontSize=12,
                             leading=15.5, alignment=TA_CENTER, spaceBefore=6, spaceAfter=4)
    P = lambda text, style=body: Paragraph(escape(text), style)

    story = [P("TARJIMAI HOL", title)]
    story.append(P(f"Men {d['name']}, {d['birth']}. {_sentence(d['identity'])} {_sentence(d['education'])}"))
    for k in ["legal_self", "legal_family", "foreign", "abroad_family"]:
        story.append(P(d[k]))
    story.append(P("Mening yaqin qarindoshlarim:", section))
    for line in d["relatives"].splitlines():
        if line.strip():
            story.append(P(line.strip()))
    story.append(P("Mening o‘quv va mehnat faoliyatim:", section))
    for line in d["activity"].splitlines():
        if line.strip():
            story.append(P(line.strip()))
    story.append(P("Yashash va doimiy ro‘yxatda turish manzilim: " + d["address"]))
    story.append(P("Tarjimai holni shaxsan va to‘g‘ri to‘ldirdim, barcha ma’lumotlar to‘g‘riligini tasdiqlayman."))
    story.append(Spacer(1, 10))
    story.append(P(f"To‘ldirilgan sana: «____» ___________ 202___ yil{SIGN_GAP}{d['name']}",
                   ParagraphStyle("UzSign", parent=body, firstLineIndent=0)))
    SimpleDocTemplate(b, pagesize=A4, rightMargin=2 * cm, leftMargin=2.2 * cm,
                      topMargin=1.7 * cm, bottomMargin=1.6 * cm,
                      title="Tarjimai hol").build(story)
    return b.getvalue()


# --------------------------------------------------------------------------
# Foydalanuvchi xabarini 12 bandga ajratish
# --------------------------------------------------------------------------
# "1. ...", "2) ..." — raqam, keyin . yoki ) . "11.09.2020" yoki "9-sinf" band hisoblanmaydi.
NUM_RE = re.compile(r"^\s*(\d{1,2})[.)](?:\s+|(?=[^\d\s]))(.*)$")
_APOS = str.maketrans({"‘": "'", "’": "'", "ʻ": "'", "ʼ": "'", "`": "'"})


def _norm(s):
    return s.translate(_APOS).lower()


def _strip_label(first_line, label):
    """Foydalanuvchi shablon yorlig'ini ham nusxalagan bo'lsa, uni olib tashlaydi."""
    short = re.sub(r"\s*\(.*?\)", "", label)  # "(batafsil, alohida qatorda)" qismisiz variant
    for lab in (label, short):
        if _norm(first_line).startswith(_norm(lab)):
            rest = first_line[len(lab):]
            if rest.lstrip().startswith("("):  # yorliqning qavsli qismi qolib ketgan bo'lsa
                rest = re.sub(r"^\s*\(.*?\)", "", rest)
            return rest.lstrip(" \t:–—-").strip()
    return first_line.strip()


def _sentence(s):
    s = s.strip()
    return s if s[-1:] in ".!?" else s + "."


def parse_form(text):
    lines = [ln.rstrip() for ln in text.splitlines() if ln.strip()]

    # 1) Raqamlangan format: 1. ... 12.  (9 va 10-bandlar bir necha qator bo'lishi mumkin)
    items, cur, expected = {}, None, 1
    for ln in lines:
        m = NUM_RE.match(ln)
        if m and int(m.group(1)) == expected and expected <= 12:
            cur = expected; expected += 1
            items[cur] = [m.group(2).strip()]
        elif cur is not None:
            items[cur].append(ln.strip())

    if len(items) == 12:
        values = []
        for i in range(12):
            parts = items[i + 1]
            parts[0] = _strip_label(parts[0], LABELS[i])
            values.append("\n".join(x for x in parts if x))
    # 2) Raqamsiz format: aynan 12 qator, har biri bitta band
    elif len(lines) == 12:
        values = [_strip_label(re.sub(r"^\s*[-•]\s*", "", ln), LABELS[i]) for i, ln in enumerate(lines)]
    else:
        return None, len(items) or len(lines)

    d = dict(zip(FIELDS, values))
    if not d["name"]:
        return None, 0
    return d, 12


def template_text():
    return "\n".join(f"{i + 1}. {lab}: " for i, lab in enumerate(LABELS))


HELP = (
    "Assalomu alaykum! Bot tarjimai holni Word (DOCX) va PDF formatida tayyorlaydi.\n\n"
    "Pastdagi shablonni nusxalab, har bir band oldiga javobingizni yozing va BITTA xabarda yuboring.\n"
    "• 9 va 10-bandlarda har bir qarindosh / faoliyat alohida qatorda yoziladi.\n"
    "• Raqamlarni (1. 2. 3. …) o‘chirmang.\n\n"
    "Bot ma’lumotlarni saqlamaydi va tekshirmaydi — hujjatni ishlatishdan oldin o‘zingiz ko‘rib chiqing."
)


# --------------------------------------------------------------------------
# Yangilanishni qayta ishlash
# --------------------------------------------------------------------------
def process(update):
    msg = update.get("message") or update.get("edited_message")
    if not msg:
        return
    chat_id = msg["chat"]["id"]
    text = (msg.get("text") or "").strip()

    if not text:
        send_text(chat_id, "Iltimos, matn yuboring. Yo‘riqnoma uchun /start.")
        return
    if text.startswith("/start") or text.startswith("/help"):
        send_text(chat_id, HELP)
        send_text(chat_id, template_text())
        return

    data, found = parse_form(text)
    if not data:
        send_text(chat_id, f"12 ta band kerak, men {found} tasini topdim. Raqamlarni (1. … 12.) saqlab, "
                           "shablon bo‘yicha qayta yuboring. Shablon uchun /start.")
        return

    try:
        docx_bytes = build_docx(data)
        pdf_bytes = build_pdf(data)
    except Exception:
        log("Hujjat yaratishda xato:", traceback.format_exc())
        send_text(chat_id, "Hujjat yaratishda xatolik yuz berdi. Biroz keyin qayta urinib ko‘ring.")
        return
    send_file(chat_id, "Tarjimai_hol.docx", docx_bytes, DOCX_MIME, "Tarjimai hol — Word (DOCX)")
    send_file(chat_id, "Tarjimai_hol.pdf", pdf_bytes, "application/pdf", "Tarjimai hol — PDF")
    send_text(chat_id, "Tayyor! Yangi hujjat uchun /start yuboring.")


# --------------------------------------------------------------------------
# Vercel kirish nuqtasi
# --------------------------------------------------------------------------
def _same(a, b):
    return hmac.compare_digest(a.encode("utf-8"), b.encode("utf-8"))


class handler(BaseHTTPRequestHandler):
    def _reply(self, code, body="ok", ctype="text/plain; charset=utf-8"):
        data = body.encode("utf-8") if isinstance(body, str) else body
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def log_message(self, *args):  # BaseHTTPRequestHandler o'z logini yozmasin
        pass

    # Brauzerdan ochiladi: holat + webhook o'rnatish
    def do_GET(self):
        q = parse_qs(urlparse(self.path).query)
        key = (q.get("setup") or q.get("check") or [""])[0]

        if key:
            if not (TOKEN and SECRET and _same(key, SECRET)):
                return self._reply(403, "Kalit noto‘g‘ri yoki BOT_TOKEN/WEBHOOK_SECRET sozlanmagan.")
            if "setup" in q:
                host = os.environ.get("VERCEL_PROJECT_PRODUCTION_URL") or \
                    self.headers.get("x-forwarded-host") or self.headers.get("host", "")
                r = tg("setWebhook", json_body={
                    "url": f"https://{host}/api/index",
                    "secret_token": SECRET,
                    "allowed_updates": ["message", "edited_message"],
                    "drop_pending_updates": True,
                })
            else:
                r = tg("getWebhookInfo")
            out = r.text if r is not None else "Telegramga ulanib bo‘lmadi"
            return self._reply(200, out, "application/json; charset=utf-8")

        problems = []
        if not TOKEN:
            problems.append("BOT_TOKEN kiritilmagan")
        if not SECRET:
            problems.append("WEBHOOK_SECRET kiritilmagan")
        elif not re.fullmatch(r"[A-Za-z0-9_-]{1,256}", SECRET):
            problems.append("WEBHOOK_SECRET faqat lotin harf, raqam, _ va - dan iborat bo‘lishi kerak")
        msg = "Tarjimai Hol boti ishlayapti ✅" if not problems else "Sozlama xatosi: " + "; ".join(problems)
        self._reply(200, msg)

    # Telegram webhook
    def do_POST(self):
        if not (TOKEN and SECRET):
            return self._reply(500, "not configured")
        if not _same(self.headers.get("X-Telegram-Bot-Api-Secret-Token", ""), SECRET):
            return self._reply(403, "forbidden")
        try:
            n = int(self.headers.get("Content-Length") or 0)
            update = json.loads(self.rfile.read(n) or b"{}")
            process(update)
        except Exception:
            log("Yangilanishni qayta ishlashda xato:", traceback.format_exc())
        # Doim 200: aks holda Telegram bir xil xabarni qayta-qayta yuboradi.
        self._reply(200, "ok")
