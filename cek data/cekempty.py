from docx import Document
import re

# Path ke file terbaru kamu
doc_path = r'C:\Users\Hanestyan\Documents\py automation\Tugas_Pengenalan_a 255.docx'

def cek_dokumentasi_benar(path):
    doc = Document(path)
    kosong = []
    
    print(f"[*] Memulai pemindaian mendalam pada: {path}\n")

    for table in doc.tables:
        for row in table.rows:
            # Ambil sel kolom ke-3 (Dokumentasi)
            cell_dokumentasi = row.cells[2]
            cell_data_diri = row.cells[1].text
            
            # Abaikan baris header
            if "nama" not in cell_data_diri.lower():
                continue

            # LOGIKA CEK GAMBAR & TEKS:
            # 1. Cek apakah ada teks (seperti "[Image 2]")
            has_text = len(cell_dokumentasi.text.strip()) > 0
            
            # 2. Cek apakah ada objek gambar (Inline Shapes) di dalam sel
            # Kita cek melalui XML untuk memastikan ada elemen 'drawing' atau 'graphic'
            has_image = 'w:drawing' in cell_dokumentasi._element.xml or 'w:pict' in cell_dokumentasi._element.xml

            if not has_text and not has_image:
                # Jika tidak ada teks DAN tidak ada gambar, maka benar-benar kosong
                match = re.search(r'Nama\s*:\s*([^\n\r]+)', cell_data_diri)
                nama = match.group(1).strip() if match else "Nama Tidak Terdeteksi"
                no_urut = row.cells[0].text.strip()
                kosong.append(f"{no_urut}. {nama}")

    return kosong

# Jalankan
list_kosong = cek_dokumentasi_benar(doc_path)

print(f"[+] Hasil: Ditemukan {len(list_kosong)} mahasiswa yang dokumentasinya BENAR-BENAR KOSONG.")
print("-" * 60)

if list_kosong:
    for orang in list_kosong:
        print(orang)
else:
    print("Selamat! Semua kolom dokumentasi sudah terisi (baik teks maupun gambar).")