import os
import re
from datetime import datetime
from io import BytesIO

from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, ContextTypes, filters

from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

import openpyxl


BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
SPREADSHEET_ID = os.getenv("SPREADSHEET_ID", "").strip()
SHEET_NAME = os.getenv("SHEET_NAME", "Transaksi").strip()
OWNER_TELEGRAM_ID = os.getenv("OWNER_TELEGRAM_ID", "").strip()
GOOGLE_CREDS_FILE = os.getenv("GOOGLE_CREDS_FILE", "credentials.json").strip()

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]


def get_sheets_service():
    creds = Credentials.from_service_account_file(GOOGLE_CREDS_FILE, scopes=SCOPES)
    return build("sheets", "v4", credentials=creds)


def is_owner(update: Update) -> bool:
    if not OWNER_TELEGRAM_ID:
        return True
    return str(update.effective_user.id) == str(OWNER_TELEGRAM_ID)


def rupiah(n: int) -> str:
    s = f"{n:,}".replace(",", ".")
    return f"Rp{s}"


AMOUNT_RE = re.compile(r"(?P<sign>[+-])?\s*(?P<num>\d+(?:[.,]\d+)?)\s*(?P<unit>rb|k|jt|m)?", re.IGNORECASE)

def parse_amount(text: str):
    m = AMOUNT_RE.search(text)
    if not m:
        return None

    sign = m.group("sign")
    num_raw = m.group("num").replace(".", "").replace(",", ".")
    unit = (m.group("unit") or "").lower()

    try:
        val = float(num_raw)
    except ValueError:
        return None

    multiplier = 1
    if unit in ("rb", "k"):
        multiplier = 1_000
    elif unit == "jt":
        multiplier = 1_000_000
    elif unit == "m":
        multiplier = 1_000_000_000

    amount = int(round(val * multiplier))

    if sign == "+":
        signed = amount
    elif sign == "-":
        signed = -amount
    else:
        signed = -amount

    remaining = (text[:m.start()] + text[m.end():]).strip()
    remaining = re.sub(r"\s+", " ", remaining)
    return signed, remaining


def guess_category(desc: str) -> str:
    d = desc.lower()
    rules = [
        ("makan", ["makan", "jajan", "kopi", "ayam", "bakso", "nasi", "minum", "sate"]),
        ("transport", ["bensin", "pertalite", "parkir", "ojek", "grab", "gojek", "taksi", "tol"]),
        ("belanja", ["belanja", "indomaret", "alfamart", "shopee", "tokopedia"]),
        ("tagihan", ["listrik", "air", "wifi", "internet", "pulsa", "pln", "bpjs"]),
        ("gaji", ["gaji", "honor", "tutor", "fee", "upah"]),
    ]
    for cat, keys in rules:
        if any(k in d for k in keys):
            return cat
    return "lainnya"


def append_row(values: list):
    service = get_sheets_service()
    body = {"values": [values]}
    service.spreadsheets().values().append(
        spreadsheetId=SPREADSHEET_ID,
        range=f"{SHEET_NAME}!A:G",
        valueInputOption="USER_ENTERED",
        insertDataOption="INSERT_ROWS",
        body=body
    ).execute()


def read_all_rows():
    service = get_sheets_service()
    result = service.spreadsheets().values().get(
        spreadsheetId=SPREADSHEET_ID,
        range=f"{SHEET_NAME}!A:G"
    ).execute()
    return result.get("values", [])


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "✅ Bot Keuangan aktif.\n\n"
        "Cara catat:\n"
        "• jajan 15000\n"
        "• - 15000 jajan\n"
        "• + 3500000 gaji\n"
        "• bensin 50rb\n\n"
        "Perintah:\n"
        "/whoami (ambil ID kamu)\n"
        "/month (rekap bulan ini)\n"
        "/export YYYY-MM (kirim .xlsx bulan itu)"
    )


async def whoami(update: Update, context: ContextTypes.DEFAULT_TYPE):
    uid = update.effective_user.id
    await update.message.reply_text(
        f"ID Telegram kamu: {uid}\n\n"
        "➡️ Copy angka ini untuk OWNER_TELEGRAM_ID."
    )


async def month(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        return

    ym = datetime.now().strftime("%Y-%m")
    values = read_all_rows()
    if len(values) <= 1:
        await update.message.reply_text("Belum ada transaksi.")
        return

    rows = values[1:]
    masuk = 0
    keluar = 0

    for r in rows:
        if len(r) < 6:
            continue
        tanggal = r[1] if len(r) > 1 else ""
        nominal_str = r[5] if len(r) > 5 else ""
        try:
            nominal = int(str(nominal_str).replace(".", "").replace(",", ""))
        except:
            continue

        if str(tanggal).startswith(ym):
            if nominal >= 0:
                masuk += nominal
            else:
                keluar += abs(nominal)

    saldo = masuk - keluar
    await update.message.reply_text(
        f"📅 Rekap {ym}\n"
        f"• Pemasukan: {rupiah(masuk)}\n"
        f"• Pengeluaran: {rupiah(keluar)}\n"
        f"• Saldo: {rupiah(saldo)}"
    )


def build_xlsx_for_month(target_ym: str) -> BytesIO:
    values = read_all_rows()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Transaksi"

    if values:
        ws.append(values[0])
        for r in values[1:]:
            if len(r) < 6:
                continue
            tanggal = r[1] if len(r) > 1 else ""
            if str(tanggal).startswith(target_ym):
                r2 = r + [""] * (7 - len(r))
                ws.append(r2[:7])
    else:
        ws.append(["(kosong)"])

    ws2 = wb.create_sheet("Rekap")
    ws2.append(["Bulan", target_ym])
    ws2.append([])
    ws2.append(["Keterangan", "Nilai"])

    masuk = 0
    keluar = 0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or len(row) < 6:
            continue
        try:
            nominal = int(str(row[5]).replace(".", "").replace(",", ""))
        except:
            continue
        if nominal >= 0:
            masuk += nominal
        else:
            keluar += abs(nominal)

    ws2.append(["Pemasukan", masuk])
    ws2.append(["Pengeluaran", keluar])
    ws2.append(["Saldo", masuk - keluar])

    bio = BytesIO()
    wb.save(bio)
    bio.seek(0)
    return bio


async def export_month(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update):
        return

    if not context.args:
        await update.message.reply_text("Format: /export YYYY-MM\nContoh: /export 2025-12")
        return

    target = context.args[0].strip()
    if not re.match(r"^\d{4}-\d{2}$", target):
        await update.message.reply_text("Format salah. Contoh: /export 2025-12")
        return

    xlsx = build_xlsx_for_month(target)
    filename = f"rekap_{target}.xlsx"
    await update.message.reply_document(document=xlsx, filename=filename, caption=f"📄 Rekap {target}")


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not is_owner(update) and OWNER_TELEGRAM_ID:
        return

    text = (update.message.text or "").strip()
    if not text:
        return

    parsed = parse_amount(text)
    if not parsed:
        await update.message.reply_text("Aku tidak menemukan nominal. Contoh: 'jajan 15000' atau '+ 3500000 gaji'")
        return

    nominal, desc = parsed
    desc = desc.strip()
    kategori = guess_category(desc) if desc else "lainnya"
    jenis = "pemasukan" if nominal > 0 else "pengeluaran"

    now = datetime.now()
    ts = now.strftime("%Y-%m-%d %H:%M:%S")
    tgl = now.strftime("%Y-%m-%d")

    values = [ts, tgl, jenis, kategori, desc, nominal, "telegram"]

    try:
        append_row(values)
    except Exception as e:
        await update.message.reply_text(
            "❌ Gagal menulis ke Google Sheets.\n"
            "Cek 3 hal ini:\n"
            "1) SPREADSHEET_ID benar\n"
            "2) Nama tab sheet benar (default: Transaksi)\n"
            "3) Google Sheet sudah di-share ke email service account (Editor)\n\n"
            f"Detail: {type(e).__name__}"
        )
        return

    await update.message.reply_text(
        f"✅ Tersimpan: {jenis} {rupiah(abs(nominal))}\n"
        f"Kategori: {kategori}\n"
        f"Catatan: {desc if desc else '-'}"
    )


def main():
    if not BOT_TOKEN:
        raise RuntimeError("BOT_TOKEN belum di-set.")
    if not SPREADSHEET_ID:
        raise RuntimeError("SPREADSHEET_ID belum di-set.")
    if not os.path.exists(GOOGLE_CREDS_FILE):
        raise RuntimeError(f"File {GOOGLE_CREDS_FILE} tidak ditemukan. Taruh credentials.json di folder ini.")

    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("whoami", whoami))
    app.add_handler(CommandHandler("month", month))
    app.add_handler(CommandHandler("export", export_month))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    app.run_polling()


if __name__ == "__main__":
    main()
