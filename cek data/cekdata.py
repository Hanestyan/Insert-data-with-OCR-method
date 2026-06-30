import os
import pandas as pd
from docx import Document
import re

# --- KONFIGURASI ---
doc_path = r'C:\Users\Hanestyan\Documents\py automation\Tugas_Pengenalan_Fix.docx'
excel_file = r'C:\Users\Hanestyan\Documents\py automation\Data Kenalan Sejawat.xlsx'

def super_clean(text):
    """Membersihkan teks agar hanya tersisa huruf kecil tanpa spasi/simbol"""
    return re.sub(r'[^a-z]', '', str(text).lower())

def get_names_from_word(path):
    print(f"[*] Memindai Word...")
    doc = Document(path)
    existing_set = set()
    for table in doc.tables:
        for row in table.rows:
            # Ambil semua teks dalam satu baris tabel
            text_baris = " ".join([cell.text for cell in row.cells]).lower()
            if "nama" in text_baris:
                # Ambil teks setelah kata 'nama'
                parts = text_baris.split("nama")
                for part in parts[1:]:
                    raw_name = part.replace(":", "").replace("lengkap", "").split("\n")[0].split(",")[0].strip()
                    if len(raw_name) > 3:
                        existing_set.add(super_clean(raw_name))
    return existing_set

def find_missing_in_excel(existing_set, file_path):
    print(f"[*] Membaca file Excel: {os.path.basename(file_path)}")
    missing_data = []
    
    # Membaca semua sheet sekaligus
    all_sheets = pd.read_excel(file_path, sheet_name=None)
    
    for sheet_name, df in all_sheets.items():
        print(f"[*] Mengecek Sheet: {sheet_name}...")
        
        # Cari kolom NAMA (case insensitive)
        name_col = None
        for col in df.columns:
            if 'NAMA' in str(col).upper():
                name_col = col
                break
        
        if name_col is None:
            # Jika tidak ada kolom NAMA, coba kolom ke-2 (index 1)
            if len(df.columns) > 1:
                name_col = df.columns[1]
            else:
                continue

        for _, row in df.iterrows():
            raw_name = str(row[name_col]).strip()
            if len(raw_name) < 4 or raw_name.lower() == 'nan':
                continue
                
            if super_clean(raw_name) not in existing_set:
                missing_data.append(f"{raw_name} (Sheet: {sheet_name})")
                
    return list(dict.fromkeys(missing_data))

# --- EKSEKUSI ---
if not os.path.exists(excel_file):
    print(f"[!] File Excel tidak ditemukan di: {excel_file}")
else:
    word_names = get_names_from_word(doc_path)
    print(f"[+] Berhasil mendata {len(word_names)} orang dari Word.")

    missing_list = find_missing_in_excel(word_names, excel_file)
    print(f"\n[+] HASIL AKHIR: Ditemukan {len(missing_list)} nama baru.")
    print("-" * 50)

    for i, data in enumerate(sorted(missing_list), 1):
        print(f"{i}. {data}")
        # Target 255 (Misal di Word ada 137, kita butuh 118 lagi)
        if i >= (255 - len(word_names)):
            print("\n--- TARGET 255 TERCAPAI! ---")
            break