TARJIMAI HOL BOTI — VERCEL (BEPUL) UCHUN TAYYOR VERSIYA
=========================================================

Bot Vercel serverless + Telegram webhook bilan ishlaydi (polling yo'q).
DOCX python-docx orqali, PDF ReportLab orqali yaratiladi (LibreOffice kerak emas).

PAPKA TUZILMASI (GitHub'dagi repository shunday ko'rinishi kerak):
  api/index.py
  LiberationSerif-Regular.ttf
  LiberationSerif-Bold.ttf
  requirements.txt
  vercel.json

1) GITHUB
   - github.com da yangi repository oching (Private bo'lsa ham bo'ladi).
   - ZIP ichidagi hamma narsani yuklang. Muhim: "api" papkasi ichida index.py
     bo'lishi shart. Telefon/planshetdan papka yuklab bo'lmasa: "Add file ->
     Create new file" ni bosib, nom joyiga   api/index.py   deb yozing (slash
     papka yaratadi) va kodni ichiga joylang. .ttf, vercel.json va
     requirements.txt ni "Upload files" orqali oddiy yuklang.

2) VERCEL
   - vercel.com -> Add New -> Project -> repository'ni Import qiling.
   - Deploy'dan OLDIN "Environment Variables" bo'limiga ikkita qiymat kiriting:
       BOT_TOKEN       = BotFather bergan token
       WEBHOOK_SECRET  = o'zingiz o'ylab topgan maxfiy kalit. FAQAT lotin harf,
                         raqam, _ va - (masalan: Tj7x_Qp29-Lmn84ZaR). Bo'sh joy
                         va boshqa belgilar bo'lmasin.
   - Deploy bosing.

3) ISHLAYAPTIMI?
   Vercel loyiha sahifasidagi asosiy domenni brauzerda oching
   (masalan https://loyiha-nomi.vercel.app). Ekranda
   "Tarjimai Hol boti ishlayapti ✅" chiqishi kerak.
   Agar "Sozlama xatosi" chiqsa — o'sha yerda nima yetishmasligi yozilgan.
   (Environment Variables o'zgartirsangiz, Deployments -> Redeploy qiling.)

4) WEBHOOKNI ULASH (bir marta, brauzerda)
   https://DOMEN/api/index?setup=WEBHOOK_SECRET_QIYMATI
   Javobda  {"ok":true,"result":true,"description":"Webhook was set"}  chiqsa — tayyor.

5) TELEGRAMDA /start yuboring. Bot shablonni yuboradi, uni to'ldirib BITTA
   xabarda qaytaring — bot DOCX va PDF yuboradi.

MUAMMO BO'LSA
   - Bot javob bermasa, brauzerda oching:
       https://DOMEN/api/index?check=WEBHOOK_SECRET_QIYMATI
     "last_error_message" maydoni sababni aytadi.
       * "401" / "Authentication Required": Vercel -> Settings -> Deployment
         Protection -> Vercel Authentication ni o'chiring. Webhook uchun asosiy
         (production) domen ishlating, "...-git-main-..." kabi uzun manzilni emas.
       * "403": WEBHOOK_SECRET Vercel'dagi bilan setup'dagi bir xil emas.
   - Xatolar matni Vercel -> loyiha -> Logs bo'limida ko'rinadi (token va
     foydalanuvchi matnlari loglarga yozilmaydi).
   - Bot boshqa joyda (kompyuter, Replit, Render) polling bilan ham ishlab
     turmasin — ikkalasi bir vaqtda ishlamaydi.
   - Token biron joyda ochiq qolgan bo'lsa, BotFather -> /revoke bilan yangilang
     va Vercel'da BOT_TOKEN ni almashtirib, qayta setup qiling.

ESLATMALAR
   - Bot hech narsani saqlamaydi: har xabar alohida ishlanadi.
   - Bot yozilgan ma'lumotlarning haqiqiyligini tekshirmaydi — rasmiy
     foydalanishdan oldin hujjatni o'zingiz ko'rib chiqing.
   - Vercel Hobby (bepul) tarifi shartlari o'zgarishi mumkin; shaxsiy,
     notijorat loyihalar uchun mo'ljallangan.
   - Shriftlar (Liberation Serif) SIL Open Font License ostida tarqatiladi.
