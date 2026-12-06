import os, json, re, io, requests
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics
from reportlab.lib.units import cm
from xml.sax.saxutils import escape

TOKEN = os.environ.get("BOT_TOKEN", "")
WEBHOOK_SECRET = os.environ.get("WEBHOOK_SECRET", "")

def telegram(method, payload):
    if not TOKEN:
        return
    requests.post(f"https://api.telegram.org/bot{TOKEN}/{method}", json=payload, timeout=15)

def send_text(chat_id, text):
    telegram("sendMessage", {"chat_id": chat_id, "text": text})

def send_file(chat_id, filename, content, caption):
    telegram("sendDocument", {"chat_id": chat_id, "document": (filename, content), "caption": caption})

def build_docx(d):
    doc=Document()
    sec=doc.sections[0]
    sec.top_margin=Cm(1.7); sec.bottom_margin=Cm(1.6); sec.left_margin=Cm(2.2); sec.right_margin=Cm(2.0)
    style=doc.styles["Normal"]; style.font.name="Times New Roman"; style.font.size=Pt(12)
    style.paragraph_format.space_after=Pt(3)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    r=p.add_run("TARJIMAI HOL"); r.bold=True; r.font.name="Times New Roman"; r.font.size=Pt(14)
    p=doc.add_paragraph(); p.paragraph_format.first_line_indent=Cm(1)
    p.add_run(f"Men {d['name']}, {d['birth']}. {d['identity']} {d['education']}.")
    for k in ["legal_self","legal_family","foreign","abroad_family"]:
        p=doc.add_paragraph(d[k]); p.paragraph_format.first_line_indent=Cm(1)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("Mening yaqin qarindoshlarim:").bold=True
    for line in d["relatives"].splitlines():
        if line.strip():
            p=doc.add_paragraph(line.strip()); p.paragraph_format.first_line_indent=Cm(1)
    p=doc.add_paragraph(); p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.add_run("Mening o‘quv va mehnat faoliyatim:").bold=True
    for line in d["activity"].splitlines():
        if line.strip():
            p=doc.add_paragraph(line.strip()); p.paragraph_format.first_line_indent=Cm(1)
    p=doc.add_paragraph(); p.paragraph_format.first_line_indent=Cm(1)
    p.add_run("Yashash va doimiy ro‘yxatda turish manzilim: "+d["address"])
    p=doc.add_paragraph(); p.paragraph_format.first_line_indent=Cm(1)
    p.add_run("Tarjimai holni shaxsan va to‘g‘ri to‘ldirdim, barcha ma’lumotlar to‘g‘riligini tasdiqlayman.")
    p=doc.add_paragraph()
    p.add_run(f"To‘ldirilgan sana: «____» ___________ 202___ yil       {d['name']}")
    b=io.BytesIO(); doc.save(b); return b.getvalue()

def build_pdf(d):
    b=io.BytesIO()
    styles=getSampleStyleSheet()
    body=ParagraphStyle("UzBody", parent=styles["Normal"], fontName="Helvetica", fontSize=10.5, leading=15, spaceAfter=7, firstLineIndent=18)
    title=ParagraphStyle("UzTitle", parent=styles["Title"], fontName="Helvetica-Bold", fontSize=14, alignment=TA_CENTER, spaceAfter=16)
    section=ParagraphStyle("UzSection", parent=styles["Heading2"], fontName="Helvetica-Bold", fontSize=11, alignment=TA_CENTER, spaceBefore=10, spaceAfter=8)
    story=[Paragraph("TARJIMAI HOL",title)]
    story.append(Paragraph(escape(f"Men {d['name']}, {d['birth']}. {d['identity']} {d['education']}."),body))
    for k in ["legal_self","legal_family","foreign","abroad_family"]:
        story.append(Paragraph(escape(d[k]),body))
    story.append(Paragraph("Mening yaqin qarindoshlarim:",section))
    for line in d["relatives"].splitlines():
        if line.strip(): story.append(Paragraph(escape(line.strip()),body))
    story.append(Paragraph("Mening o‘quv va mehnat faoliyatim:",section))
    for line in d["activity"].splitlines():
        if line.strip(): story.append(Paragraph(escape(line.strip()),body))
    story.append(Paragraph(escape("Yashash va doimiy ro‘yxatda turish manzilim: "+d["address"]),body))
    story.append(Paragraph("Tarjimai holni shaxsan va to‘g‘ri to‘ldirdim, barcha ma’lumotlar to‘g‘riligini tasdiqlayman.",body))
    story.append(Spacer(1,10))
    story.append(Paragraph(escape(f"To‘ldirilgan sana: «____» ___________ 202___ yil       {d['name']}"),body))
    SimpleDocTemplate(b,pagesize=A4,rightMargin=2*cm,leftMargin=2.2*cm,topMargin=1.7*cm,bottomMargin=1.6*cm).build(story)
    return b.getvalue()

def parse_form(text):
    # User sends one message with one numbered/labelled answer per line.
    lines=[x.strip() for x in text.splitlines() if x.strip()]
    if len(lines)<12:
        return None
    values=[]
    for line in lines:
        line=re.sub(r"^\s*(?:\d+[.)-]\s*|[-•]\s*)","",line)
        if ":" in line and len(line.split(":",1)[0])<45:
            line=line.split(":",1)[1].strip()
        values.append(line)
    return dict(zip(["name","birth","identity","education","legal_self","legal_family","foreign","abroad_family","relatives","activity","address","confirmation"],values[:12]))

def handler(req):
    if req.method != "POST":
        return {"statusCode":200,"headers":{"Content-Type":"text/plain; charset=utf-8"},"body":"Tarjimai Hol Telegram bot webhook endpoint"}
    if WEBHOOK_SECRET and req.headers.get("x-telegram-bot-api-secret-token") != WEBHOOK_SECRET:
        return {"statusCode":403,"body":"Forbidden"}
    try:
        update=req.get_json()
        msg=update.get("message") or update.get("edited_message")
        if not msg or not msg.get("text"):
            return {"statusCode":200,"body":"ok"}
        chat_id=msg["chat"]["id"]; text=msg["text"].strip()
        if text.startswith("/start") or text.startswith("/help"):
            send_text(chat_id, "Assalomu alaykum! Bot Word (DOCX) va PDF formatida tarjimai hol tayyorlaydi.\n\nMa’lumotlarni bitta xabarda, quyidagi 12 qator tartibida yuboring. Har bir qatorga javob yozing:\n\n1. F.I.Sh.\n2. Tug‘ilgan sana va joy\n3. Familiya/ism/otasining ismi o‘zgarishi, fuqarolik va millat\n4. Ma’lumot va hozirgi o‘qish/ish joyi\n5. O‘zingizning sud/tergov holatingiz\n6. Yaqin qarindoshlarning sud/tergov holati\n7. Chet elda bo‘lganingiz haqida\n8. Chet elda yashovchi qarindoshlar haqida\n9. Yaqin qarindoshlar (batafsil, alohida qatorda)\n10. O‘quv/mehnat faoliyati (alohida qatorda)\n11. Yashash va doimiy ro‘yxat manzili\n12. Tasdiqlash jumlasi yoki imzo ostidagi F.I.Sh.\n\nNamuna: /start\n\nEslatma: Bot yuborgan ma’lumotlarni tekshirmaydi. Hujjatni jo‘natishdan oldin ko‘rib chiqing.")
        else:
            data=parse_form(text)
            if not data:
                send_text(chat_id,"Ma’lumotlar 12 qator bo‘lishi kerak. /start buyrug‘ini yuborib yo‘riqnomani oling.")
            else:
                docx=build_docx(data); pdf=build_pdf(data)
                telegram("sendDocument",{"chat_id":chat_id,"document":("Tarjimai_hol.docx",docx),"caption":"Tarjimai hol — Word (DOCX)"})
                telegram("sendDocument",{"chat_id":chat_id,"document":("Tarjimai_hol.pdf",pdf),"caption":"Tarjimai hol — PDF"})
                send_text(chat_id,"Tayyor! Yangi hujjat uchun /start yuboring.")
        return {"statusCode":200,"body":"ok"}
    except Exception as e:
        return {"statusCode":200,"body":"ok"}
