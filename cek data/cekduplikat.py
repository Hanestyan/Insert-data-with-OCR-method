from docx import Document
import re
from collections import defaultdict

# --- KONFIGURASI ---
doc_path = r'C:\Users\Hanestyan\Documents\py automation\Tugas_Pengenalan_a 255.docx'

def cleaning_radikal_v2(text):
    """
    Pembersihan paling dalam:
    1. Kecilkan semua (lowercase)
    2. Hapus kata-kata label umum (nama, asal, kelas, sekolah, bidang, telp, dll)
    3. Hapus semua karakter yang bukan a-z
    """
    t = text.lower()
    # Hapus label agar tidak mengganggu pencocokan
    labels = ['nama', 'asal', 'daerah', 'sekolah', 'kelas', 'bidang', 'minat', 'telp', 'no', 'nrp']
    for label in labels:
        t = t.replace(label, '')
    
    # Ambil 15-20 karakter pertama saja setelah dibersihkan 
    # (Karena biasanya nama ada di depan)
    clean = re.sub(r'[^a-z]', '', t)
    return clean[:20] 

def cek_duplikat_final(path):
    doc = Document(path)
    tracker = defaultdict(list)

    print(f"[*] Memulai Scan Radikal V2 pada: {path}...")

    for table in doc.tables:
        for row in table.rows:
            # Lewati baris yang kolomnya kurang (header)
            if len(row.cells) < 2: continue
            
            no_urut = row.cells[0].text.strip()
            data_diri_raw = row.cells[1].text
            
            # Kunci pencocokan:
            # Kita bersihkan seluruh isi sel data diri
            key = cleaning_radikal_v2(data_diri_raw)
            
            if len(key) > 3: # Pastikan bukan sel kosong
                tracker[key].append({
                    "no": no_urut,
                    "raw": data_diri_raw.split('\n')[0] # Ambil baris pertama buat laporan
                })

    print("\n" + "="*65)
    print("HASIL DETEKSI DUPLIKAT (SCAN SELURUH TEKS SEL)")
    print("="*65)

    found = False
    for key, entries in tracker.items():
        if len(entries) > 1:
            found = True
            print(f"\n[!] DUPLIKAT TERDETEKSI!")
            for e in entries:
                # Menampilkan 30 karakter pertama agar kamu bisa lihat bedanya
                print(f"    -> No. {e['no']} | Teks: {e['raw'][:50]}...")

    if not found:
        print("[V] Tidak ditemukan duplikat. (Jika masih ada, berarti teksnya benar-benar beda karakter)")
    
    print("\n" + "="*65)

if __name__ == "__main__":
    cek_duplikat_final(doc_path)