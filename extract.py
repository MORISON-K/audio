import os
from openpyxl import Workbook

# === CONFIGURATION ===
audio_folder = r"E:\Explorer\MAYUNDO\PAPA BISHOP DAVID"   # Change this to your audio folder path
output_excel = "audio_file_names.xlsx"

# Supported audio extensions
audio_extensions = ('.mp3', '.wav', '.aac', '.flac', '.ogg', '.m4a')

# Create Excel workbook and sheet
workbook = Workbook()
sheet = workbook.active
sheet.title = "Audio Files"

# Header
sheet["A1"] = "File Name"

row = 2  # Start writing from second row

# Loop through files in folder
for file in os.listdir(audio_folder):
    if file.lower().endswith(audio_extensions):
        sheet[f"A{row}"] = file
        row += 1

# Save Excel file
workbook.save(output_excel)

print(f"Excel file '{output_excel}' created successfully!")