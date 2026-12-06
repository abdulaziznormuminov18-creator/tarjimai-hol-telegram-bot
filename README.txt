TARJIMAI HOL BOT — VERCEL WEBHOOK VERSIYASI

Bu versiya Vercel serverless + Telegram webhook bilan ishlaydi (polling emas).
DOCX python-docx orqali, PDF ReportLab orqali yaratiladi. LibreOffice kerak emas.

1) ZIPni ochib GitHub repository ichiga fayllarni yuklang (api papkasi, vercel.json, requirements.txt).
2) Vercel'da GitHub repository'ni Import qiling va Deploy bosing.
3) Vercel Project → Settings → Environment Variables:
   BOT_TOKEN = BotFather bergan Telegram bot tokeni
   WEBHOOK_SECRET = ixtiyoriy, maxfiy tasodifiy satr (masalan, uzun harf/raqam aralashmasi)
4) Deploy yakunlangach, webhookni quyidagi URL bilan sozlang (TOKEN va DOMAINni almashtiring):
   https://api.telegram.org/botTOKEN/setWebhook?url=https://DOMAIN/api/index
   Agar WEBHOOK_SECRET ishlatsangiz, Telegram API setWebhook uchun secret_token parametrini ham yuborish kerak. Eng osoni secretni bo‘sh qoldirish yoki setWebhook JSON POST orqali secret_token kiritish.
5) Telegram botga /start yuboring. Bot ma’lumotlarni 12 qator qilib bitta xabarda qabul qiladi va DOCX + PDF yuboradi.

Webhookni secret bilan sozlash (Python):
import requests
requests.post("https://api.telegram.org/bot<TOKEN>/setWebhook",
 json={"url":"https://<VERCEL-DOMAIN>/api/index","secret_token":"<WEBHOOK_SECRET>"})

MUHIM:
- Vercel Hobby bepul tarifidagi limitlar va funksiyalar o‘zgarishi mumkin; webhook model serverless ish uslubiga mos.
- Bu bot 12 javobni bir xabarda qabul qiladi, ko‘p bosqichli chat holatini saqlamaydi.
- Bot hujjat matnini haqqoniyligini tekshirmaydi. Rasmiy foydalanishdan oldin tekshiring.
- PDF/Word matn va bo‘limlar tartibiga tayangan, namunaning pixel-perfect nusxasi emas.
- Tokenni GitHub'ga joylamang; faqat Vercel Environment Variables'da saqlang.
