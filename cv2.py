import os
import re
import logging
import pandas as pd
import vobject
import openpyxl

from dotenv import load_dotenv

from telegram import Update
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    CallbackContext,
    filters
)

# Setup logging
logging.basicConfig(format='%(asctime)s - %(name)s - %(levelname)s - %(message)s', level=logging.DEBUG)
logger = logging.getLogger(__name__)
# Load .env
load_dotenv()

# Folder setup
INPUT_FOLDER = "assets/input"
OUTPUT_FOLDER = "assets/output"

os.makedirs(INPUT_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# Fungsi untuk memulai bot
async def start(update: Update, context: CallbackContext) -> None:
    await update.message.reply_text(
        "Selamat datang! Pilih perintah konversi yang diinginkan:\n"
        "/txtkevcf - Konversi TXT ke VCF\n"
        "/txtkexlsx - Konversi TXT ke XLSX\n"
        "/vcfketxt - Konversi VCF ke TXT\n"
        "/vcfkexlsx - Konversi VCF ke XLSX\n"
        "/xlsxkevcf - Konversi XLSX ke VCF\n"
        "/xlsxketxt - Konversi XLSX ke TXT\n"
        "/help - Panduan Bot"
    )

# Fungsi untuk menangani file
async def handle_file(update: Update, context: CallbackContext) -> None:
    try:
        # Mengambil file yang dikirimkan oleh pengguna
        file_obj = update.message.document
        file_id = file_obj.file_id
        file_name = file_obj.file_name
        file_path = os.path.join(INPUT_FOLDER, file_name)  # Lokasi penyimpanan file sementara

        # Mendapatkan file dari Telegram dan mengunduhnya
        file = await context.bot.get_file(file_id)
        await file.download_to_drive(file_path)

        # Simpan file path di user_data
        if "file_paths" not in context.user_data:
            context.user_data["file_paths"] = []
        context.user_data["file_paths"].append(file_path)

        # Tanyakan nama hanya satu kali
        if not context.user_data.get("awaiting_name", False):
            context.user_data["awaiting_name"] = True
            await update.message.reply_text(
                "Silakan berikan nama untuk file hasil konversi. Nama ini akan digunakan untuk semua file."
            )

    except Exception as e:
        await update.message.reply_text(f"Terjadi kesalahan saat memproses file: {e}")

# Fungsi untuk menangani pesan (nama file atau jumlah bagian)
async def handle_message(update: Update, context: CallbackContext) -> None:
    if context.user_data.get("awaiting_name"):
        name = update.message.text.strip()

        if not name:
            await update.message.reply_text("Nama tidak boleh kosong. Silakan masukkan nama yang valid.")
            return

        # Simpan nama untuk file dan nomor
        if "file_name" not in context.user_data:
            context.user_data["file_name"] = name
            await update.message.reply_text("Silakan masukkan nama untuk nomor (misalnya: 'Raka').")
            return

        if "number_name" not in context.user_data:
            context.user_data["number_name"] = name
            await update.message.reply_text("Nama untuk nomor sudah diterima, proses konversi dimulai.")
            # Lanjutkan dengan proses konversi
            await start_conversion(update, context)

# Fungsi untuk memulai konversi
async def start_conversion(update: Update, context: CallbackContext):
    file_paths = context.user_data.get("file_paths", [])
    conversion_type = context.user_data.get("conversion_type")
    file_name = context.user_data.get("file_name")
    number_name = context.user_data.get("number_name")

    try:
        for i, file_path in enumerate(file_paths):
            output_name = f"{file_name}_{i+1}.txt"  # Default ke .txt

            # Menyesuaikan konversi berdasarkan tipe yang dipilih
            if conversion_type == "txtkevcf":
                await txt_to_vcf(file_path, update, context, output_name)
            elif conversion_type == "txtkexlsx":
                output_name = f"{file_name}_{i+1}.xlsx"
                await txt_to_xlsx(file_path, update, context, output_name)
            elif conversion_type == "vcfketxt":
                output_name = f"{file_name}_{i+1}.txt"
                await vcf_to_txt(file_path, update, context, output_name)
            elif conversion_type == "vcfkexlsx":
                output_name = f"{file_name}_{i+1}.xlsx"
                await vcf_to_xlsx(file_path, update, context, output_name)
            elif conversion_type == "xlsxkevcf":
                output_name = f"{file_name}_{i+1}.vcf"
                await xlsx_to_vcf(file_path, update, context, output_name)
            elif conversion_type == "xlsxketxt":
                output_name = f"{file_name}_{i+1}.txt"
                await xlsx_to_txt(file_path, update, context, output_name)

        context.user_data.clear()
        await update.message.reply_text("Semua file telah diproses dan dikirimkan.")

    except Exception as e:
        await update.message.reply_text(f"Terjadi kesalahan saat memproses file: {e}")

# Fungsi konversi TXT ke VCF
async def txt_to_vcf(file_path, update, context, filename):
    try:
        with open(file_path, "r", encoding="utf-8") as f:
            numbers = f.readlines()

        filename_without_extension, _ = os.path.splitext(filename)
        vcf_filename = os.path.join(
            OUTPUT_FOLDER,
            f"{filename_without_extension}.vcf"
        )

        with open(vcf_filename, "w", encoding="utf-8") as f:
            for i, number in enumerate(numbers, start=1):
                number = number.strip()
                # Hapus karakter non-angka selain tanda plus
                number = re.sub(r'[^\d+]', '', number)
                if not number.startswith('+'):
                    number = f"+{number}"
                vcard = vobject.vCard()
                vcard.add("fn").value = f"{context.user_data.get('number_name')} {i:02}"
                vcard.add("tel").value = number
                f.write(vcard.serialize())

        await update.message.reply_document(document=open(vcf_filename, "rb"), filename=vcf_filename)

    except Exception as e:
        logger.error(f"Terjadi kesalahan saat konversi TXT KE VCF: {e}")
        await update.message.reply_text(f"Terjadi kesalahan: {e}")

# Fungsi KONVERSI TXT ke XLSX
async def txt_to_xlsx(file_path, update, context, output_name):
    try:
        df = pd.read_csv(file_path, header=None)
        output_path = os.path.join(OUTPUT_FOLDER, output_name)
        df.to_excel(output_path, index=False, header=False)

        # Kirim file hasil konversi ke pengguna
        await update.message.reply_document(document=open(output_path, "rb"), filename=output_name)

    except Exception as e:
        await update.message.reply_text(f"Terjadi kesalahan saat konversi: {e}")

# Fungsi KONVERSI VCF ke TXT
async def vcf_to_txt(file_path, update, context, output_name):
    try:
        with open(file_path, "r", encoding="utf-8") as f:
            vcf_data = f.read()

        # Ekstrak nomor telepon dari file VCF
        lines = []
        for card in vobject.readComponents(vcf_data):
            phone = card.tel.value if hasattr(card, "tel") else ""
            # Hapus karakter non-angka selain tanda plus
            phone = re.sub(r'[^\d+]', '', phone)
            lines.append(phone)

        # Simpan file hasil konversi
        output_path = f"./{output_name}"
        with open(output_path, "w", encoding="utf-8") as f:
            f.writelines([f"{line}\n" for line in lines])

        # Kirim file hasil konversi ke pengguna
        await update.message.reply_document(document=open(output_path, "rb"), filename=output_name)

    except Exception as e:
        await update.message.reply_text(f"Terjadi kesalahan saat konversi: {e}")

# Fungsi KONVERSI VCF ke XLSX
async def vcf_to_xlsx(file_path, update, context, filename):
    try:
        with open(file_path, "r", encoding="utf-8") as f:
            vcf_data = f.read()

        filename_without_extension, file_extension = os.path.splitext(filename)
        xlsx_filename = f"{filename_without_extension}.xlsx"  # Output nama file dengan ekstensi .xlsx

        # Membaca nomor telepon dari vCard
        lines = []
        for card in vobject.readComponents(vcf_data):
            phone = card.tel.value if hasattr(card, "tel") else ""
            if phone:
                phone = phone.split(":")[-1].strip()
                lines.append(phone)

        # Membuat workbook XLSX
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Contacts"

        for phone in lines:
            sheet.append([phone])  # Menambahkan nomor telepon ke baris sheet

        wb.save(xlsx_filename)

        await update.message.reply_document(document=open(xlsx_filename, "rb"), filename=xlsx_filename)

    except Exception as e:
        logger.error(f"Terjadi kesalahan saat konversi VCF KE XLSX: {e}")
        await update.message.reply_text(f"Terjadi kesalahan: {e}")

# Fungsi KONVERSI XLSX ke VCF
async def xlsx_to_vcf(file_path, update, context, output_name):
    try:
        number_name = context.user_data.get('number_name', 'Nomor')
        df = pd.read_excel(file_path, header=None)

        vcf_data = []
        for i, line in enumerate(df[0], start=1):
            vcf_data.append(f"BEGIN:VCARD\nVERSION:3.0\nFN:{number_name} {i}\nTEL:{line}\nEND:VCARD\n")

        output_path = f"./{output_name}"
        with open(output_path, "w", encoding="utf-8") as f:
            f.writelines(vcf_data)

        await update.message.reply_document(document=open(output_path, "rb"), filename=output_name)

    except Exception as e:
        await update.message.reply_text(f"Terjadi kesalahan saat konversi: {e}")

# Fungsi KONVERSI XLSX ke TXT
async def xlsx_to_txt(file_path, update, context, output_name):
    try:
        df = pd.read_excel(file_path, header=None)
        output_path = f"./{output_name}"

        with open(output_path, "w", encoding="utf-8") as f:
            for item in df[0]:
                f.write(f"{item}\n")

        await update.message.reply_document(document=open(output_path, "rb"), filename=output_name)

    except Exception as e:
        await update.message.reply_text(f"Terjadi kesalahan saat konversi: {e}")

# Fungsi perintah konversi
async def convert_txtkevcf(update: Update, context: CallbackContext) -> None:
    context.user_data["conversion_type"] = "txtkevcf"
    await update.message.reply_text("Silakan kirimkan file TXT yang ingin dikonversi.")

async def convert_txtkexlsx(update: Update, context: CallbackContext) -> None:
    context.user_data["conversion_type"] = "txtkexlsx"
    await update.message.reply_text("Silakan kirimkan file TXT yang ingin dikonversi.")

async def convert_vcfketxt(update: Update, context: CallbackContext) -> None:
    context.user_data["conversion_type"] = "vcfketxt"
    await update.message.reply_text("Silakan kirimkan file VCF yang ingin dikonversi.")

async def convert_vcfkexlsx(update: Update, context: CallbackContext) -> None:
    context.user_data["conversion_type"] = "vcfkexlsx"
    await update.message.reply_text("Silakan kirimkan file VCF yang ingin dikonversi.")

async def convert_xlsxkevcf(update: Update, context: CallbackContext) -> None:
    context.user_data["conversion_type"] = "xlsxkevcf"
    await update.message.reply_text("Silakan kirimkan file XLSX yang ingin dikonversi.")

async def convert_xlsxketxt(update: Update, context: CallbackContext) -> None:
    context.user_data["conversion_type"] = "xlsxketxt"
    await update.message.reply_text("Silakan kirimkan file XLSX yang ingin dikonversi.")

# Fungsi help
async def help(update: Update, context: CallbackContext) -> None:
    await update.message.reply_text("Panduan Bot:\n"
                                    "/txtkevcf - Konversi TXT ke VCF\n"
                                    "/txtkexlsx - Konversi TXT ke XLSX\n"
                                    "/vcfketxt - Konversi VCF ke TXT\n"
                                    "/vcfkexlsx - Konversi VCF ke XLSX\n"
                                    "/xlsxkevcf - Konversi XLSX ke VCF\n"
                                    "/xlsxketxt - Konversi XLSX ke TXT\n"
                                    "/help - Panduan Bot")

def main():
    TOKEN = os.getenv("BOT_TOKEN")
    if not TOKEN:
        raise ValueError("BOT_TOKEN tidak ditemukan di .env")
    application = Application.builder().token(TOKEN).build()

    # Menambahkan handler
    application.add_handler(CommandHandler("start", start))
    application.add_handler(CommandHandler("txtkevcf", convert_txtkevcf))
    application.add_handler(CommandHandler("txtkexlsx", convert_txtkexlsx))
    application.add_handler(CommandHandler("vcfketxt", convert_vcfketxt))
    application.add_handler(CommandHandler("vcfkexlsx", convert_vcfkexlsx))
    application.add_handler(CommandHandler("xlsxkevcf", convert_xlsxkevcf))
    application.add_handler(CommandHandler("xlsxketxt", convert_xlsxketxt))
    application.add_handler(CommandHandler("help", help))

    application.add_handler(MessageHandler(filters.Document.ALL, handle_file))
    application.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

    # Menjalankan bot
    application.run_polling()

if __name__ == "__main__":
    main()
