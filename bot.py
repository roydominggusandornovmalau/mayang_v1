from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, filters, ContextTypes
import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

TOKEN = os.getenv("TOKEN")

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Silakan isi template Excel berikut ya KekasihKu 😍😍😍 📊")

    # =========================
    # BUAT TEMPLATE
    # =========================
    columns = [
        "NO",
        "NO. AGGR",
        "NAMA CUSTOMER",
        "STATUS KONTRAK",
        "KETERANGAN",
        "CYCLE"
    ]

    df_template = pd.DataFrame(columns=columns)

    template_file = "template.xlsx"
    df_template.to_excel(template_file, index=False)

    # =========================
    # KIRIM FILE
    # =========================
    await update.message.reply_document(open(template_file, "rb"))

    # hapus file setelah dikirim
    os.remove(template_file)

async def handle_invalid_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("❌ Hanya boleh kirim Excel (.xlsx) 🥰🥰")

async def handle_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    document = update.message.document
    file_name = document.file_name.lower()

    if not (file_name.endswith(".xlsx") or file_name.endswith(".csv")):
        await update.message.reply_text("❌ File harus Excel 🥰🥰")
        return

    file = await document.get_file()
    file_path = file_name
    await file.download_to_drive(file_path)

    try:
        # =========================
        # BACA FILE
        # =========================
        df = pd.read_excel(file_path) if file_name.endswith(".xlsx") else pd.read_csv(file_path)
        df.columns = df.columns.str.strip()

        total_awal = len(df)

        # =========================
        # FILTER DATA
        # =========================
        if "KETERANGAN" in df.columns:
            mask = df["KETERANGAN"].astype(str).str.lower().str.replace("-", " ").str.contains("tip x|tipex", na=False)
            df_deleted = df[mask].copy()
            df = df[~mask].copy()
        else:
            df_deleted = pd.DataFrame()

        total_hapus = len(df_deleted)

        # =========================
        # RESET NO
        # =========================
        df = df.reset_index(drop=True)
        df["NO"] = df.index + 1

        # =========================
        # TAMBAH KOLOM
        # =========================
        df["DUPLIKAT"] = "-"
        df["CYCLE_DUPLIKAT"] = "-"

        # =========================
        # CEK DUPLIKAT
        # =========================
        grouped = df.groupby(["NO. AGGR", "NAMA CUSTOMER"])

        jumlah_duplikat = 0

        for _, group in grouped:
            if len(group) > 1:
                cycles = group["CYCLE"].unique()

                if len(cycles) > 1:
                    no_list = group["NO"].tolist()
                    cycle_list = sorted(cycles)

                    dup_text = (
                        f"ada pada baris {no_list[0]} dan baris {no_list[1]}"
                        if len(no_list) == 2
                        else "ada pada baris " + ", ".join(map(str, no_list))
                    )

                    cycle_text = ",".join(map(str, cycle_list))

                    for idx in group.index:
                        df.at[idx, "DUPLIKAT"] = dup_text
                        df.at[idx, "CYCLE_DUPLIKAT"] = cycle_text

                    jumlah_duplikat += 1

        # =========================
        # AMBIL DUPLIKAT SAJA (1 PER GRUP)
        # =========================
        df_duplicate_only = (
            df[df["DUPLIKAT"] != "-"]
            .sort_values("CYCLE")
            .drop_duplicates(subset=["NO. AGGR", "NAMA CUSTOMER"], keep="first")
        )

        # =========================
        # SIMPAN KE EXCEL
        # =========================
        output_file = "hasil.xlsx"

        with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="HASIL_UTAMA", index=False)
            df_deleted.to_excel(writer, sheet_name="DATA_DIHAPUS", index=False)
            df_duplicate_only.to_excel(writer, sheet_name="DATA_DUPLIKAT", index=False)

        # =========================
        # HIGHLIGHT DUPLIKAT
        # =========================
        wb = load_workbook(output_file)
        ws = wb["HASIL_UTAMA"]

        fill_red = PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid")

        for row in range(2, ws.max_row + 1):
            if ws[f"F{row}"].value != "-":  # kolom DUPLIKAT (kolom ke-6)
                for col in range(1, ws.max_column + 1):
                    ws.cell(row=row, column=col).fill = fill_red

        wb.save(output_file)

        # =========================
        # KIRIM FILE
        # =========================
        await update.message.reply_document(open(output_file, "rb"))

        # =========================
        # SUMMARY KE USER
        # =========================
        await update.message.reply_text(
            f"""
📊 SUMMARY
Total data awal: {total_awal}
🗑 Data dihapus: {total_hapus}
🔁 Grup duplikat: {jumlah_duplikat}
📄 Data hasil: {len(df)}
"""
        )

        os.remove(file_path)
        os.remove(output_file)

    except Exception as e:
        await update.message.reply_text(f"❌ Error: {str(e)}")


# =========================
# INIT BOT
# =========================
app = ApplicationBuilder().token(TOKEN).build()

app.add_handler(CommandHandler("start", start))

app.add_handler(
    MessageHandler(
        filters.Document.FileExtension("xlsx") | filters.Document.FileExtension("csv"),
        handle_file
    )
)

app.add_handler(
    MessageHandler(filters.Document.ALL, handle_invalid_file)
)

print("Bot jalan...")
app.run_polling()