import os
import pandas as pd
from docx import Document
import re

# --- KONFIGURASI PATH ---
doc_path = r'C:\Users\Hanestyan\Documents\py automation\Tugas_Pengenalan_Fix.docx'
excel_file = r'C:\Users\Hanestyan\Documents\py automation\data kenalan sejawat new.xlsx'
output_path = r'C:\Users\Hanestyan\Documents\py automation\Tugas_Pengenalan ang_255.docx'

def super_clean(text):
    """Membersihkan teks agar pencocokan nama akurat (lowercase, no space, no symbols)"""
    return re.sub(r'[^a-z]', '', str(text).lower())

def get_existing_data(path):
    """Mengambil semua nama yang sudah ada di file Word"""
    print("[*] Memindai data yang sudah ada di Word...")
    doc = Document(path)
    existing_names = set()
    
    for table in doc.tables:
        for row in table.rows:
            # Menggabungkan teks dari semua sel di baris tersebut
            full_text = " ".join([cell.text for cell in row.cells]).lower()
            # Mencari teks setelah kata 'nama'
            if "nama" in full_text:
                # Regex untuk mengambil nama setelah titik dua atau spasi
                match = re.search(r'nama[:\s]+([a-zA-Z\s\.\']+)', full_text)
                if match:
                    name_raw = match.group(1).split('\n')[0].strip()
                    if len(name_raw) > 2:
                        existing_names.add(super_clean(name_raw))
    return existing_names, doc

def auto_insert_new_data():
    # 1. Ambil nama yang sudah ada
    existing_names, doc = get_existing_data(doc_path)
    current_count = len(existing_names)
    target_total = 255
    needed = target_total - current_count
    
    print(f"[+] Ditemukan {current_count} nama unik di Word.")
    if needed <= 0:
        print("[!] Data sudah mencapai atau melebihi 255. Tidak ada data yang ditambahkan.")
        return

    print(f"[*] Mencari {needed} data baru dari Excel...")

    # 2. Baca Excel (Semua Sheet)
    all_sheets = pd.read_excel(excel_file, sheet_name=None)
    added_count = 0
    
    # Ambil tabel pertama untuk menambahkan baris
    table = doc.tables[0]

    for sheet_name, df in all_sheets.items():
        if added_count >= needed: break
        
        # Identifikasi kolom secara fleksibel
        cols = {str(c).upper(): c for c in df.columns}
        name_col = next((v for k, v in cols.items() if 'NAMA' in k), None)
        asal_daerah = next((v for k, v in cols.items() if 'DAERAH' in k), None)
        asal_sekolah = next((v for k, v in cols.items() if 'SEKOLAH' in k), None)
        minat = next((v for k, v in cols.items() if 'MINAT' in k), None)
        telp_raw_text = str(next((v for k, v in cols.items() if 'WA' in k or 'TELP' in k), "-"))

        if not name_col: continue

        for _, row in df.iterrows():
            if added_count >= needed: break
            
            name_raw = str(row[name_col]).strip()
            # Validasi: Bukan string kosong, minimal 3 huruf, dan BELUM ada di Word
            if len(name_raw) < 3 or name_raw.lower() == 'nan' or super_clean(name_raw) in existing_names:
                continue

            # 3. Format teks sesuai permintaan user
            telp_raw = str(row.get(telp_raw_text, '-'))
            print(telp_raw)
            
            if "." in telp_raw:
                telp = "0"+telp_raw.split('.')[0]
            else:
                telp = telp_raw
            

            formatted_info = (
                f"Nama : {name_raw}\n"
                f"Asal daerah : {row.get(asal_daerah, '-')}\n"
                f"Asal sekolah : {row.get(asal_sekolah, '-')}\n"
                f"Kelas : {sheet_name}\n"
                f"Bidang yg diminati : {row.get(minat, '-')}\n"
                f"No.telp : {telp}"
            )

            # 4. Tambahkan ke baris baru di tabel Word
            new_row = table.add_row().cells
            new_row[0].text = str(current_count + added_count + 1) # Kolom No
            new_row[1].text = formatted_info                      # Kolom Data Diri
            # new_row[2] (Dokumentasi) dibiarkan kosong untuk diisi manual/screenshot
            
            # Tandai sebagai 'sudah ada' agar tidak duplikat lagi
            existing_names.add(super_clean(name_raw))
            added_count += 1

    # 5. Simpan file
    doc.save(output_path)
    print(f"\n[OK] Berhasil menambahkan {added_count} data baru.")
    print(f"[OK] Total data sekarang: {current_count + added_count}")
    print(f"[OK] File disimpan: {output_path}")

if __name__ == "__main__":
    auto_insert_new_data()