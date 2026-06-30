import os
import re
from docx import Document
from docx.shared import Inches

# --- KONFIGURASI ---
doc_path = r'C:\Users\Hanestyan\Documents\py automation\Tugas_Pengenalan_ang 255.docx'
image_folder = r'C:\Users\Hanestyan\Documents\py automation\matched3'
output_path = r'C:\Users\Hanestyan\Documents\py automation\Tugas_Pengenalan_a 255.docx'

def get_clean_words(text):
    """Mengubah teks menjadi list kata-kata kecil tanpa simbol"""
    text = re.sub(r'Nama\s*:', '', text, flags=re.IGNORECASE) # Buang tulisan 'Nama :'
    words = re.findall(r'\b\w+\b', text.lower())
    # Buang kata-kata pendek yang umum (seperti 'm', 'muhammad' jika terlalu banyak)
    return [w for w in words if len(w) > 2]

doc = Document(doc_path)
print("Memulai Deep Scan Matching...")

image_files = os.listdir(image_folder)
count_success = 0

for table in doc.tables:
    for row in table.rows:
        # 1. Ambil teks di kolom data diri
        cell_info = row.cells[1].text
        word_list_in_doc = get_clean_words(cell_info)
        
        if not word_list_in_doc:
            continue

        # 2. Cek apakah kolom dokumentasi sudah ada gambarnya
        xml_check = row.cells[2]._element.xml
        if 'w:drawing' in xml_check or 'w:pict' in xml_check:
            continue

        # 3. Cari gambar dengan logika: Minimal 2 kata nama cocok
        found_path = None
        for filename in image_files:
            name_file_clean = get_clean_words(os.path.splitext(filename)[0])
            
            # Cek berapa banyak kata di nama file yang ada di teks Word
            matches = set(word_list_in_doc) & set(name_file_clean)
            
            # Jika ada 2 kata atau lebih yang cocok (misal 'moch' dan 'djauharil')
            if len(matches) >= 2 or (len(name_file_clean) == 1 and len(matches) == 1):
                found_path = os.path.join(image_folder, filename)
                break
        
        # 4. Eksekusi Masukkan Gambar
        if found_path:
            row.cells[2].text = "" 
            run = row.cells[2].paragraphs[0].add_run()
            try:
                run.add_picture(found_path, width=Inches(1.8))
                print(f"[MATCH] {word_list_in_doc[:2]} <-> {os.path.basename(found_path)}")
                count_success += 1
            except Exception as e:
                print(f"[ERROR] {found_path}: {e}")

doc.save(output_path)
print(f"\nSelesai! Berhasil memasukkan {count_success} gambar.")
print(f"Cek file: {output_path}")