import os
from openpyxl import Workbook

# === CONFIGURATION ===
audio_folder = r"E:\Explorer\MAYUNDO"
output_excel = "audio_file_names.xlsx"

# Supported audio extensions
audio_extensions = ('.mp3', '.wav', '.aac', '.flac', '.ogg', '.m4a')

# Create Excel workbook
workbook = Workbook()
sheet = workbook.active
sheet.title = "Audio Files"

# Header
sheet.append(["File Name", "Folder", "Full Path"])

# Walk through all folders and subfolders
for root, dirs, files in os.walk(audio_folder):
    for file in files:
        if file.lower().endswith(audio_extensions):
            full_path = os.path.join(root, file)

            # Write to Excel
            sheet.append([file, os.path.basename(root), full_path])

# Save Excel file
workbook.save(output_excel)

print(f"Excel file '{output_excel}' created successfully!")