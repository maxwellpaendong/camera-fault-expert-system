"""
Sistem Pakar Diagnosa Kerusakan Kamera Digital
Metode : Forward Chaining (Rule-Based Expert System)
Mata Kuliah : Kecerdasan Tiruan (Kelas C)
Nama : Maxwell Rafael Paendong (2205551039)

Cara menjalankan (Anaconda Prompt / terminal VS Code):
    python sistem_pakar_kamera.py          -> mode konsultasi (tanya-jawab)
    python sistem_pakar_kamera.py --uji    -> mode pengujian otomatis dari sheet "Pengujian"

File basis_pengetahuan_kamera.xlsx harus berada di folder yang sama.
"""

import os
import sys
from openpyxl import load_workbook

# Lokasi file Excel basis pengetahuan (satu folder dengan file .py ini)
FILE_KB = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                       "basis_pengetahuan_kamera.xlsx")


# ---------------------------------------------------------------
# 1. BASIS PENGETAHUAN: dibaca dari file Excel
# ---------------------------------------------------------------
def muat_basis_pengetahuan(path):
    """Membaca sheet Gejala, Kerusakan, dan Aturan dari Excel."""
    wb = load_workbook(path, data_only=True)

    # Gejala -> dict {kode: deskripsi}
    gejala = {}
    for kode, teks in wb["Gejala"].iter_rows(min_row=2, values_only=True):
        if kode:
            gejala[kode] = teks

    # Kerusakan -> dict {kode: (nama, solusi)}
    kerusakan = {}
    for kode, nama, solusi in wb["Kerusakan"].iter_rows(min_row=2, values_only=True):
        if kode:
            kerusakan[kode] = (nama, solusi)

    # Aturan -> list of (kode_aturan, [premis], konklusi)
    aturan = []
    for row in wb["Aturan"].iter_rows(min_row=2, max_col=3, values_only=True):
        kode, premis, konklusi = row
        if kode:
            daftar_premis = [p.strip() for p in premis.split(",")]
            aturan.append((kode, daftar_premis, konklusi))

    return gejala, kerusakan, aturan


# ---------------------------------------------------------------
# 2. MESIN INFERENSI: Forward Chaining
# ---------------------------------------------------------------
def forward_chaining(aturan, tanya_fakta):
    """
    Menelusuri setiap aturan secara berurutan (data-driven).
    - tanya_fakta(kode_gejala) mengembalikan True (Ya) / False (Tidak).
    - Jawaban disimpan di working memory (blackboard) agar gejala yang
      sama tidak ditanyakan dua kali.
    - Jika satu premis bernilai Tidak, aturan langsung gugur dan
      pertanyaan sisanya untuk aturan itu dilewati.
    Mengembalikan: daftar aturan yang terpenuhi dan working memory.
    """
    working_memory = {}          # blackboard: {kode_gejala: True/False}
    aturan_terpenuhi = []

    for kode, premis, konklusi in aturan:
        terpenuhi = True
        for g in premis:
            if g not in working_memory:            # tanya hanya jika belum diketahui
                working_memory[g] = tanya_fakta(g)
            if not working_memory[g]:              # satu premis Tidak -> aturan gugur
                terpenuhi = False
                break
        if terpenuhi:                              # semua premis Ya -> aturan "fire"
            aturan_terpenuhi.append((kode, premis, konklusi))

    return aturan_terpenuhi, working_memory


# ---------------------------------------------------------------
# 3. ANTARMUKA PENGGUNA & SUBSISTEM PENJELAS
# ---------------------------------------------------------------
def tampilkan_hasil(hasil, working_memory, gejala, kerusakan):
    print("\n" + "=" * 64)
    print(" HASIL DIAGNOSA")
    print("=" * 64)

    ya = [g for g, v in working_memory.items() if v]
    print("Gejala yang dialami :", ", ".join(ya) if ya else "-")

    if not hasil:
        print("\nKerusakan tidak teridentifikasi oleh basis pengetahuan.")
        print("Saran: periksakan kamera ke service center resmi.")
        return

    for kode_r, premis, k in hasil:
        nama, solusi = kerusakan[k]
        print(f"\n>> Kerusakan : {k} - {nama}")
        # Subsistem penjelas: menunjukkan aturan yang dipakai (HOW)
        print(f"   Alasan    : Aturan {kode_r} terpenuhi "
              f"(IF {' AND '.join(premis)} THEN {k})")
        for g in premis:
            print(f"               - {g}: {gejala[g]}")
        print(f"   Solusi    : {solusi}")


def konsultasi(gejala, kerusakan, aturan):
    print("=" * 64)
    print(" SISTEM PAKAR DIAGNOSA KERUSAKAN KAMERA DIGITAL")
    print(" Metode Forward Chaining")
    print("=" * 64)
    print("Halo, saya pakar kamera. Jawab pertanyaan berikut dengan y / t.\n")

    nomor = [0]

    def tanya(kode):
        nomor[0] += 1
        while True:
            jawab = input(f"[{nomor[0]:02d}] ({kode}) Apakah {gejala[kode].lower()}? (y/t): ")
            jawab = jawab.strip().lower()
            if jawab in ("y", "ya"):
                return True
            if jawab in ("t", "tidak", "n"):
                return False
            print("     Jawaban tidak valid, ketik y atau t.")

    hasil, wm = forward_chaining(aturan, tanya)
    tampilkan_hasil(hasil, wm, gejala, kerusakan)


# ---------------------------------------------------------------
# 4. MODE PENGUJIAN: menjalankan kasus uji dari sheet "Pengujian"
# ---------------------------------------------------------------
def pengujian(gejala, kerusakan, aturan):
    wb = load_workbook(FILE_KB)
    ws = wb["Pengujian"]
    print("=" * 64)
    print(" PENGUJIAN SISTEM PAKAR (dari sheet Pengujian)")
    print("=" * 64)
    print(f"{'Kode':<6}{'Gejala YA':<22}{'Diharapkan':<13}{'Hasil':<13}Status")
    print("-" * 64)

    sesuai = 0
    total = 0
    for row in ws.iter_rows(min_row=2):
        kode, gejala_ya, harapan = row[0].value, row[1].value, row[2].value
        if not kode:
            continue
        fakta_ya = {g.strip() for g in gejala_ya.split(",")}
        # jawaban otomatis: Ya jika gejala ada di daftar kasus uji
        hasil, _ = forward_chaining(aturan, lambda g: g in fakta_ya)
        hasil_str = ", ".join(sorted(k for _, _, k in hasil)) or "-"
        status = "Sesuai" if hasil_str == harapan else "Tidak Sesuai"
        row[3].value = hasil_str       # tulis hasil ke kolom "Hasil Program"
        total += 1
        sesuai += status == "Sesuai"
        print(f"{kode:<6}{gejala_ya:<22}{harapan:<13}{hasil_str:<13}{status}")

    print("-" * 64)
    print(f"Akurasi: {sesuai}/{total} kasus sesuai ({sesuai / total * 100:.0f}%)")
    try:
        wb.save(FILE_KB)
        print("Hasil pengujian disimpan ke sheet 'Pengujian'.")
    except PermissionError:
        print("Catatan: tutup file Excel dulu agar hasil bisa disimpan.")


if __name__ == "__main__":
    G, K, R = muat_basis_pengetahuan(FILE_KB)
    if "--uji" in sys.argv:
        pengujian(G, K, R)
    else:
        konsultasi(G, K, R)
