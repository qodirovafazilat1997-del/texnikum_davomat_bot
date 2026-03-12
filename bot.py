from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import ApplicationBuilder, CommandHandler, CallbackQueryHandler, ContextTypes, MessageHandler, filters
from openpyxl import Workbook, load_workbook
from datetime import datetime, timedelta
import os

# ===== SOZLAMALAR =====
TOKEN = "8267193669:AAFvQv1XwdNnQ7oXx-FllNtOGFUr652UEXk"
ADMIN_ID = 7994666749
EXCEL_DIR = "davomat_fayllari"

if not os.path.exists(EXCEL_DIR):
    os.makedirs(EXCEL_DIR)

# ===== TALABALAR & QR TOKENS =====
talabalar = {
    "1-25": ["ABDULLAYEVA KOMILA G‘ULOMJON QIZI","BOZORBOYEV OTAMUROD","ENDIRBOYEV AZAMAT ",
         "ERDASHEVA SEVINCH", "FAYZULLAYEV OLLOYOR ","GULMONBETOVA SUNBULA","HAYITBOYEV BUNYODBEK","ISKANDAROV ELDOR","ISMOILOV SHOHZODBEK",
         "JUMABOYEV JAVLONBEK","KENGASHBOYEV SHOHRUH ","KURBONBAYEV ALIJON","MAQSUDOVA MAFTUNA ","MURODBOYEV RAHMATJON ","MURODOV DOSTONBEK ","NURULLAYEV JO‘RABEK ","OCHILOVA LAYLO ",
         "OLLOMBERGANOVA IRODA","OLLOMBERGANOVA SEVINCH ","QODIRBOYEV JAVOHIR ", "QODIRBOYEVA ZARINA ","QOSIMOV JAHONGIR ","QOZOQOVA ZUBAYDA MAXSUD QIZI",
         "RAHIMOV SAMADBEK SODIQ O‘G‘LI","SOBIROV OG‘ABEK ANVAR O‘G‘LI","TILOVBOYEVA SHAHLO SA’DULLA QIZI","TILOVBOYEVA SHIRIN SAʼDULLA QIZI",
         "TOJIBOYEV SHERZOD KENJABOY O‘G‘LI","TURSUNBOYEV ASADBEK MADIYOR O‘G‘LI","YO‘LDOSHOVA DIANA YUSUF QIZI"],

    "2-25": ["AYTBOYEVA JAHONA ANVAR QIZI",
"BAHODIROV KAMOLIDDIN BEHZOD O‘G‘LI",
"BOLTABOYEV SANJAR BOZORBOY O‘G‘LI",
"BOZORBOYEVA MAFTUNA XUDOYOR QIZI",
"BOZORBOYEVA NILUFAR ANVAR QIZI",
"BOZORBOYEVA SHABNAM YODGOR QIZI",
"DAVRONOV SHAHJAHON DAVRON O’G’LI",
"DJULLIBOYEVA OYJAMOL JUMAMUROT QIZI",
"DURDIBOYEVA SEVINCH SALOMAT QIZI",
"HAYBULLAYEV JASUR ERGASHBOY O‘G‘LI",
"HAYITBOYEVA DILNURA ZOKIR QIZI",
"ISKANDAROV FARHODJON KAROMADDIN O‘G‘LI",
"JUMANIYOZOVA OYNURA BAXTIYOR QIZI",
"MUXAMBETJONOVA DIANA DJANKELDI QIZI",
"NARBOYEV BEGZOD ZOKIRJON O`G`LI",
"NIYOZIMBETOV JAVLON HAMID O‘G‘LI",
"NURADDINOVA SUG’DIYONA SHUHRAT QIZI",
"O‘ROZBOYEV SARVAR OTABEK O‘G‘LI",
"O‘ROZBOYEVA MADINABONU ZIYNALBOY QIZI",
"O‘ROZOVA OLTINOY BAHODIR QIZI",
"OZODBOYEV AZIZBEK JAMSHID O‘G‘LI",
"RAHIMBERGANOV BEHRUZ RASUL O‘G‘LI",
"RAHIMBOYEV ABDURAHMON BAHROM O‘G‘LI",
"SAFARBOYEVA FARANGIZ OLLAMBERGAN QIZI",
"SATIBALDIYEVA SEVINCHOY UKTAM QIZI",
"TURSUNBOYEV TOSHQINMALIK TOSHPO‘LAT O‘G‘LI",
"VALIYEVA DINARA JAMOL QIZI",
"XUDOYOROV RASUL OLLOYOR O‘G‘LI",
"YANGIBOYEVA KUMUSHOY OZODBOY QIZI",
"YESHCHONOVA NILUFAR FARXOD QIZI",
"ZARIFBOYEV SHODIBEK O‘KTAM O‘G‘LI"],
    "3-25": ["ALDABERGENOV MEYRAMBEK KADIRBAY ULI",
"BAXTIYOROV ILYOS HAMIDULLA O’G’LI",
"BISENBAYEVA GULDANA ALMAT QIZI",
"DAMIROV MIRZABEK MANSURBEK O‘G‘LI",
"ESHBOYEVA NAFISA ALISHER QIZI",
"G‘OYIBBOYEV BEHRUZ JASURBEK O‘G‘LI",
"GULMURZAYEV JAHONGIR IBRAGIM O`G`LI",
"JABBORBERGANOV SHERZOD AMANBOY O‘G‘LI",
"JETKERBAYEVA AYGERIM NURJANAT QIZI",
"JO‘LLIBOYEV DILSHODBEK AZIMJON O‘G‘LI",
"JO‘LLIBOYEV UMIDJON ANVAR O‘G‘LI",
"JOLDASBAYEV NURJAN DANIYAR ULI",
"JUMABAYEVA SHOHISTAXON BEKBERGAN QIZI",
"JUMAMURODOVA KAMOLA OZODBOY QIZI",
"JUMAMURODOVA SEVINCH KOMILJON QIZI",
"KAMOLBOYEVA MAFTUNA MUXTOR QIZI",
"MAQSUDOV RUSTAM BAHROM O‘G‘LI",
"PARAXATOV SERIK MARAT ULI",
"QIDIRBOYEVA MADINA JASUR QIZI",
"QODIRBOYEVA NURHAYOT QAYRAT QIZI",
"QULIMBATOV JURʼAT MANSURBEK O‘G‘LI",
"RAJABOVA SABOHAT MANSUR QIZI",
"SAIDBOYEV JAHONGIR BAHODIR O‘G‘LI",
"SAIDBOYEV JAVOHIR BAHODIR O‘G‘LI",
"SAIDMURADOV ULUG‘BEK FARHOD O‘G‘LI",
"SHOMURODOV SUHROB MUZAFFAR O‘G‘LI",
"TO‘LIBOYEVA CHAROS XURSHID QIZI",
"XAMIDULLAYEVA SVETA BAXADIROVNA",
"XOLBOYEVA SARVINOZ AZIMJON QIZI",
"YO‘LDOSHEVA DILSHODA QODIRBOY QIZI",
"YO’LDOSHEV DILSHODBEK ZAFAR O’G’LI",
"ZARIFBOYEVA DILFUZA AZIZJON QIZI"],


    # qolgan guruhlarni shu tarzda qo‘shing
}

group_qr_tokens = {
    "1-25": "1-25-ABC123",
    "2-25": "2-25-XYZ456",
    "3-25": "3-25-PQR789",
    # qolgan guruhlar tokenlari
}

user_data = {}
attendance_data = {}  # Guruh bo‘yicha saqlanadi

# ===== HELPERS =====
def save_to_excel(guruh):
    sana = datetime.now().strftime("%Y-%m-%d %H:%M")
    file_path = os.path.join(EXCEL_DIR, f"{guruh}_davomat.xlsx")
    wb = Workbook()
    ws = wb.active
    ws.append(["Sana", "Guruh", "Student", "Status"])
    
    for student, status in attendance_data[guruh].items():
        ws.append([sana, guruh, student, status])
    
    wb.save(file_path)
    return file_path

def progress_bar(guruh):
    total = len(talabalar[guruh])
    done = len(attendance_data[guruh])
    progress = int((done/total)*10)
    bar = "🟩"*progress + "⬜"* (10-progress)
    return f"{bar} {done}/{total}"

# ===== BOT FUNKSIYALARI =====
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    keyboard = [[InlineKeyboardButton(g, callback_data=f"group_{g}")] for g in talabalar.keys()]
    await update.message.reply_text(
        "📚 Guruhni tanlang:",
        reply_markup=InlineKeyboardMarkup(keyboard)
    )

async def group_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    data = query.data.split("_")
    
    if data[0] == "group":
        guruh = data[1]
        user_data[query.from_user.id] = {"guruh": guruh, "step": "token"}
        await query.message.reply_text(f"🔑 Guruh tokenini kiriting (QR kod orqali o‘qituvchidan oling):")

async def token_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.message.from_user.id
    text = update.message.text.strip()
    
    if user_id not in user_data:
        return
    
    guruh = user_data[user_id]["guruh"]
    
    if text == group_qr_tokens.get(guruh):
        user_data[user_id]["step"] = "attendance"
        if guruh not in attendance_data:
            attendance_data[guruh] = {}
        
        # InlineKeyboard bilan talabalar
        keyboard = [[InlineKeyboardButton(s, callback_data=f"student_{s}")] for s in talabalar[guruh]]
        await update.message.reply_text(
            f"✅ Token tasdiqlandi. Talabalarni tanlang:",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )
    else:
        await update.message.reply_text("❌ Token noto‘g‘ri, iltimos qayta urinib ko‘ring.")

async def student_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    data = query.data.split("_")
    
    if data[0] == "student":
        student = "_".join(data[1:])
        user_id = query.from_user.id
        guruh = user_data[user_id]["guruh"]
        
        keyboard = [
            [InlineKeyboardButton("✅ Bor", callback_data=f"status_{student}_Bor")],
            [InlineKeyboardButton("❌ Yo‘q", callback_data=f"status_{student}_Yoq")]
        ]
        await query.message.reply_text(f"{student} darsda bormi?", reply_markup=InlineKeyboardMarkup(keyboard))

async def status_handler(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    data = query.data.split("_")
    
    if data[0] == "status":
        student = data[1]
        status = data[2]
        user_id = query.from_user.id
        guruh = user_data[user_id]["guruh"]
        
        # Davomat saqlash
        attendance_data[guruh][student] = status
        
        # Progress
        bar = progress_bar(guruh)
        
        await query.message.reply_text(f"{student} - {status}\n{bar}")
        
        # Yakuniy fayl
        if len(attendance_data[guruh]) == len(talabalar[guruh]):
            file_path = save_to_excel(guruh)
            with open(file_path, "rb") as f:
                await context.bot.send_document(chat_id=ADMIN_ID, document=f, filename=f"{guruh}_davomat.xlsx")
            await query.message.reply_text(f"📂 Guruh {guruh} davomati yakunlandi, adminga yuborildi!")

# ===== HANDLERS =====
app = ApplicationBuilder().token(TOKEN).build()

app.add_handler(CommandHandler("start", start))
app.add_handler(CallbackQueryHandler(group_handler, pattern=r"^group_"))
app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, token_handler))
app.add_handler(CallbackQueryHandler(student_handler, pattern=r"^student_"))
app.add_handler(CallbackQueryHandler(status_handler, pattern=r"^status_"))

print("Bot ishga tushdi...")
app.run_polling()
