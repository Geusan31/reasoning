# ============================================================
# SISTEM FUZZY LOGIC - PEMILIHAN 5 RESTORAN TERBAIK
# Mata Kuliah: Kecerdasan Buatan
# S1 Rekayasa Perangkat Lunak - Semester Genap 2025/2026
# ============================================================
# Catatan: Program ini TIDAK menggunakan library fuzzy apapun.
# Semua proses (fuzzifikasi, inferensi, defuzzifikasi)
# diimplementasikan dari nol menggunakan Python murni.
# ============================================================

import openpyxl  # Hanya untuk baca/tulis file Excel

import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import numpy as np

# ============================================================
# BAGIAN 1: MEMBACA DATA DARI FILE
# ============================================================


def baca_data(nama_file):
    """
    Membaca data restoran dari file .xlsx
    Mengembalikan list of dict: [{id, kualitas_servis, harga}, ...]
    """
    wb = openpyxl.load_workbook(nama_file)
    ws = wb.active

    data = []
    # Iterasi mulai baris 2 (baris 1 = header)
    for row in ws.iter_rows(min_row=2, values_only=True):
        id_restoran, kualitas_servis, harga = row[0], row[1], row[2]
        if id_restoran is not None:
            data.append(
                {
                    "id": int(id_restoran),
                    "kualitas_servis": float(kualitas_servis),
                    "harga": float(harga),
                }
            )
    return data


# ============================================================
# BAGIAN 2: FUNGSI KEANGGOTAAN (MEMBERSHIP FUNCTIONS)
# ============================================================
# Desain fungsi keanggotaan:
#
# INPUT 1 - Kualitas Servis (range: 1 - 100)
#   - Rendah  : Trapesium kiri  [1,  1,  30, 50]
#   - Sedang  : Segitiga        [30, 50, 70]
#   - Tinggi  : Trapesium kanan [50, 70, 100, 100]
#
# INPUT 2 - Harga (range: 25000 - 55000)
#   - Murah   : Trapesium kiri  [25000, 25000, 31000, 37000]
#   - Sedang  : Segitiga        [31000, 38000, 45000]
#   - Mahal   : Trapesium kanan [38000, 45000, 55000, 55000]
#
# OUTPUT - Kelayakan (range: 0 - 100)
#   - SangatTidakLayak : Trapesium kiri  [0,  0,  15, 30]
#   - TidakLayak       : Segitiga        [15, 30, 45]
#   - CukupLayak       : Segitiga        [30, 50, 70]
#   - Layak            : Segitiga        [55, 70, 85]
#   - SangatLayak      : Trapesium kanan [70, 85, 100, 100]
# ============================================================


def trapesium_kiri(x, a, b, c, d):
    """
    Fungsi keanggotaan trapesium kiri (plateau di kiri).
    Nilai 1 untuk x <= b, turun linear dari b ke d, 0 untuk x >= d.
    Parameter: a <= b <= c <= d
    """
    if x <= b:
        return 1.0
    elif b < x < d:
        return (d - x) / (d - b)
    else:
        return 0.0


def trapesium_kanan(x, a, b, c, d):
    """
    Fungsi keanggotaan trapesium kanan (plateau di kanan).
    Nilai 0 untuk x <= a, naik linear dari a ke c, 1 untuk x >= c.
    Parameter: a <= b <= c <= d
    """
    if x <= a:
        return 0.0
    elif a < x < c:
        return (x - a) / (c - a)
    else:
        return 1.0


def segitiga(x, a, b, c):
    """
    Fungsi keanggotaan segitiga.
    Naik dari a ke b, turun dari b ke c, 0 di luar [a, c].
    """
    if x <= a or x >= c:
        return 0.0
    elif a < x <= b:
        return (x - a) / (b - a)
    else:
        return (c - x) / (c - b)


# ============================================================
# BAGIAN 3: FUZZIFIKASI
# ============================================================


def fuzzifikasi_kualitas(kualitas):
    """
    Menghitung derajat keanggotaan untuk variabel Kualitas Servis.
    Range: 1 - 100
    Himpunan linguistik: Rendah, Sedang, Tinggi
    """
    rendah = trapesium_kiri(kualitas, 1, 25, 30, 50)
    sedang = segitiga(kualitas, 30, 50, 70)
    tinggi = trapesium_kanan(kualitas, 50, 70, 100, 100)
    return {"rendah": rendah, "sedang": sedang, "tinggi": tinggi}


def fuzzifikasi_harga(harga):
    """
    Menghitung derajat keanggotaan untuk variabel Harga.
    Range: 25000 - 55000
    Himpunan linguistik: Murah, Sedang, Mahal
    """
    murah = trapesium_kiri(harga, 25000, 25000, 31000, 37000)
    sedang = segitiga(harga, 31000, 38000, 45000)
    mahal = trapesium_kanan(harga, 38000, 45000, 55000, 55000)
    return {"murah": murah, "sedang": sedang, "mahal": mahal}


# ============================================================
# BAGIAN 4: INFERENSI (ATURAN FUZZY - MAMDANI)
# ============================================================
# Aturan inferensi menggunakan metode MIN untuk AND
# dan metode MAX untuk agregasi.
#
# Total 9 aturan (3 kualitas x 3 harga):
# R1:  IF Kualitas=Tinggi  AND Harga=Murah   THEN Kelayakan=SangatLayak
# R2:  IF Kualitas=Tinggi  AND Harga=Sedang  THEN Kelayakan=Layak
# R3:  IF Kualitas=Tinggi  AND Harga=Mahal   THEN Kelayakan=CukupLayak
# R4:  IF Kualitas=Sedang  AND Harga=Murah   THEN Kelayakan=Layak
# R5:  IF Kualitas=Sedang  AND Harga=Sedang  THEN Kelayakan=CukupLayak
# R6:  IF Kualitas=Sedang  AND Harga=Mahal   THEN Kelayakan=TidakLayak
# R7:  IF Kualitas=Rendah  AND Harga=Murah   THEN Kelayakan=CukupLayak
# R8:  IF Kualitas=Rendah  AND Harga=Sedang  THEN Kelayakan=TidakLayak
# R9:  IF Kualitas=Rendah  AND Harga=Mahal   THEN Kelayakan=SangatTidakLayak
# ============================================================


def inferensi(fuzzy_kualitas, fuzzy_harga):
    """
    Menerapkan 9 aturan fuzzy dan mengembalikan kekuatan tiap
    himpunan output (metode MIN untuk AND, MAX untuk agregasi).
    """
    k = fuzzy_kualitas  # shorthand
    h = fuzzy_harga  # shorthand

    # --- Hitung alpha (kekuatan tiap aturan) dengan operator MIN ---
    alpha = {
        "sangat_layak": 0.0,
        "layak": 0.0,
        "cukup_layak": 0.0,
        "tidak_layak": 0.0,
        "sangat_tidak_layak": 0.0,
    }

    # R1: IF Tinggi AND Murah  → SangatLayak
    alpha["sangat_layak"] = max(alpha["sangat_layak"], min(k["tinggi"], h["murah"]))

    # R2: IF Tinggi AND Sedang → Layak
    alpha["layak"] = max(alpha["layak"], min(k["tinggi"], h["sedang"]))

    # R3: IF Tinggi AND Mahal  → CukupLayak
    alpha["cukup_layak"] = max(alpha["cukup_layak"], min(k["tinggi"], h["mahal"]))

    # R4: IF Sedang AND Murah  → Layak
    alpha["layak"] = max(alpha["layak"], min(k["sedang"], h["murah"]))

    # R5: IF Sedang AND Sedang → CukupLayak
    alpha["cukup_layak"] = max(alpha["cukup_layak"], min(k["sedang"], h["sedang"]))

    # R6: IF Sedang AND Mahal  → TidakLayak
    alpha["tidak_layak"] = max(alpha["tidak_layak"], min(k["sedang"], h["mahal"]))

    # R7: IF Rendah AND Murah  → CukupLayak
    alpha["cukup_layak"] = max(alpha["cukup_layak"], min(k["rendah"], h["murah"]))

    # R8: IF Rendah AND Sedang → TidakLayak
    alpha["tidak_layak"] = max(alpha["tidak_layak"], min(k["rendah"], h["sedang"]))

    # R9: IF Rendah AND Mahal  → SangatTidakLayak
    alpha["sangat_tidak_layak"] = max(
        alpha["sangat_tidak_layak"], min(k["rendah"], h["mahal"])
    )

    return alpha


# ============================================================
# BAGIAN 5: DEFUZZIFIKASI (CENTROID / CENTER OF GRAVITY)
# ============================================================
# Metode: Centroid (Center of Gravity)
# Formula: z* = Σ[z * μ_agregasi(z)] / Σ[μ_agregasi(z)]
# Diskritisasi dengan n=200 titik pada range [0, 100]
#
# Fungsi keanggotaan OUTPUT:
#   SangatTidakLayak : Trapesium kiri  [0,  0,  15, 30]
#   TidakLayak       : Segitiga        [15, 30, 45]
#   CukupLayak       : Segitiga        [30, 50, 70]
#   Layak            : Segitiga        [55, 70, 85]
#   SangatLayak      : Trapesium kanan [70, 85, 100, 100]
# ============================================================


def hitung_mu_output(z, alpha):
    """
    Menghitung derajat keanggotaan output teragregasi pada titik z,
    menggunakan metode clipping (MIN) dan agregasi MAX.
    """
    # Himpunan keanggotaan output mentah (sebelum clipping)
    mu_stl = trapesium_kiri(z, 0, 0, 15, 30)  # SangatTidakLayak
    mu_tl = segitiga(z, 15, 30, 45)  # TidakLayak
    mu_cl = segitiga(z, 30, 50, 70)  # CukupLayak
    mu_l = segitiga(z, 55, 70, 85)  # Layak
    mu_sl = trapesium_kanan(z, 70, 85, 100, 100)  # SangatLayak

    # Clipping: potong tiap himpunan output sesuai alpha (kekuatan aturan)
    clipped_stl = min(alpha["sangat_tidak_layak"], mu_stl)
    clipped_tl = min(alpha["tidak_layak"], mu_tl)
    clipped_cl = min(alpha["cukup_layak"], mu_cl)
    clipped_l = min(alpha["layak"], mu_l)
    clipped_sl = min(alpha["sangat_layak"], mu_sl)

    # Agregasi: ambil nilai MAX dari semua himpunan yang telah di-clip
    return max(clipped_stl, clipped_tl, clipped_cl, clipped_l, clipped_sl)


def defuzzifikasi(alpha, n_titik=200):
    """
    Menghitung nilai crisp output menggunakan metode Centroid.
    Mendiskritisasi area output menjadi n_titik pada range [0, 100].
    Mengembalikan nilai crisp z* (skor kelayakan).
    """
    z_min = 0.0
    z_max = 100.0
    langkah = (z_max - z_min) / n_titik

    pembilang = 0.0  # Σ[z * μ(z)]
    penyebut = 0.0  # Σ[μ(z)]

    for i in range(n_titik):
        z = z_min + (i + 0.5) * langkah  # titik tengah tiap interval
        mu = hitung_mu_output(z, alpha)
        pembilang += z * mu
        penyebut += mu

    if penyebut == 0:
        return 0.0  # Tidak ada aturan yang aktif
    return pembilang / penyebut


# ============================================================
# BAGIAN 5B: VISUALISASI FUNGSI KEANGGOTAAN
# ============================================================


def plot_kualitas_servis(simpan=True, nama_file="plot_kualitas.png"):
    x = np.linspace(1, 100, 500)
    rendah = [trapesium_kiri(v, 1, 1, 30, 50) for v in x]
    sedang = [segitiga(v, 30, 50, 70) for v in x]
    tinggi = [trapesium_kanan(v, 50, 70, 100, 100) for v in x]

    plt.figure(figsize=(8, 4))
    plt.plot(x, rendah, color="#534AB7", lw=2, label="Rendah (trapesium kiri)")
    plt.plot(x, sedang, color="#0F6E56", lw=2, label="Sedang (segitiga)")
    plt.plot(x, tinggi, color="#993C1D", lw=2, label="Tinggi (trapesium kanan)")
    plt.fill_between(x, rendah, alpha=0.08, color="#534AB7")
    plt.fill_between(x, sedang, alpha=0.08, color="#0F6E56")
    plt.fill_between(x, tinggi, alpha=0.08, color="#993C1D")

    plt.title("Fungsi Keanggotaan — Kualitas Servis (1–100)")
    plt.xlabel("Kualitas Servis")
    plt.ylabel("Derajat Keanggotaan (μ)")
    plt.ylim(0, 1.1)
    plt.xlim(1, 100)
    plt.xticks([1, 10, 20, 30, 40, 50, 60, 70, 80, 90, 100])
    plt.yticks([0, 0.25, 0.5, 0.75, 1.0])
    plt.legend(loc="upper right", fontsize=9)
    plt.grid(alpha=0.2)
    plt.tight_layout()
    if simpan:
        plt.savefig(nama_file, dpi=150)
        print(f"Grafik disimpan: {nama_file}")
    plt.show()


def plot_harga(simpan=True, nama_file="plot_harga.png"):
    x = np.linspace(25000, 55000, 500)
    murah = [trapesium_kiri(v, 25000, 25000, 31000, 37000) for v in x]
    sedang = [segitiga(v, 31000, 38000, 45000) for v in x]
    mahal = [trapesium_kanan(v, 38000, 45000, 55000, 55000) for v in x]

    plt.figure(figsize=(8, 4))
    plt.plot(x, murah, color="#534AB7", lw=2, label="Murah (trapesium kiri)")
    plt.plot(x, sedang, color="#0F6E56", lw=2, label="Sedang (segitiga)")
    plt.plot(x, mahal, color="#993C1D", lw=2, label="Mahal (trapesium kanan)")
    plt.fill_between(x, murah, alpha=0.08, color="#534AB7")
    plt.fill_between(x, sedang, alpha=0.08, color="#0F6E56")
    plt.fill_between(x, mahal, alpha=0.08, color="#993C1D")

    plt.title("Fungsi Keanggotaan — Harga (Rp25.000–Rp55.000)")
    plt.xlabel("Harga (Rp)")
    plt.ylabel("Derajat Keanggotaan (μ)")
    plt.ylim(0, 1.1)
    plt.xlim(25000, 55000)
    xtick_vals = [25000, 31000, 37000, 38000, 45000, 55000]
    plt.xticks(xtick_vals, [f"Rp{v//1000}k" for v in xtick_vals], rotation=15)
    plt.yticks([0, 0.25, 0.5, 0.75, 1.0])
    plt.legend(loc="upper right", fontsize=9)
    plt.grid(alpha=0.2)
    plt.tight_layout()
    if simpan:
        plt.savefig(nama_file, dpi=150)
        print(f"Grafik disimpan: {nama_file}")
    plt.show()


def plot_kelayakan(simpan=True, nama_file="plot_kelayakan.png"):
    x = np.linspace(0, 100, 500)
    stl = [trapesium_kiri(v, 0, 0, 15, 30) for v in x]
    tl = [segitiga(v, 15, 30, 45) for v in x]
    cl = [segitiga(v, 30, 50, 70) for v in x]
    l = [segitiga(v, 55, 70, 85) for v in x]
    sl = [trapesium_kanan(v, 70, 85, 100, 100) for v in x]

    colors = ["#A32D2D", "#BA7517", "#5F5E5A", "#0F6E56", "#534AB7"]
    labels = [
        "Sangat Tidak Layak (trapesium kiri)",
        "Tidak Layak (segitiga)",
        "Cukup Layak (segitiga)",
        "Layak (segitiga)",
        "Sangat Layak (trapesium kanan)",
    ]
    datasets = [stl, tl, cl, l, sl]

    plt.figure(figsize=(9, 4))
    for data, color, label in zip(datasets, colors, labels):
        plt.plot(x, data, color=color, lw=2, label=label)
        plt.fill_between(x, data, alpha=0.07, color=color)

    plt.title("Fungsi Keanggotaan — Output Kelayakan (0–100)")
    plt.xlabel("Skor Kelayakan")
    plt.ylabel("Derajat Keanggotaan (μ)")
    plt.ylim(0, 1.1)
    plt.xlim(0, 100)
    plt.xticks([0, 15, 30, 45, 50, 55, 70, 85, 100])
    plt.yticks([0, 0.25, 0.5, 0.75, 1.0])
    plt.legend(loc="upper right", fontsize=8)
    plt.grid(alpha=0.2)
    plt.tight_layout()
    if simpan:
        plt.savefig(nama_file, dpi=150)
        print(f"Grafik disimpan: {nama_file}")
    plt.show()


# ============================================================
# BAGIAN 6: PIPELINE UTAMA - HITUNG SKOR SEMUA RESTORAN
# ============================================================


def hitung_skor_restoran(data):
    """
    Menjalankan pipeline fuzzy lengkap untuk setiap restoran:
    Fuzzifikasi → Inferensi → Defuzzifikasi
    Mengembalikan data yang sudah dilengkapi skor kelayakan.
    """
    hasil = []
    for restoran in data:
        # --- Fuzzifikasi ---
        fuzzy_k = fuzzifikasi_kualitas(restoran["kualitas_servis"])
        fuzzy_h = fuzzifikasi_harga(restoran["harga"])

        # --- Inferensi ---
        alpha = inferensi(fuzzy_k, fuzzy_h)

        # --- Defuzzifikasi ---
        skor = defuzzifikasi(alpha)

        hasil.append(
            {
                "id": restoran["id"],
                "kualitas_servis": restoran["kualitas_servis"],
                "harga": restoran["harga"],
                "skor": round(skor, 4),
            }
        )

    # Urutkan berdasarkan skor tertinggi
    hasil.sort(key=lambda x: x["skor"], reverse=True)
    return hasil


# ============================================================
# BAGIAN 7: MENYIMPAN OUTPUT KE FILE
# ============================================================


def simpan_output(top5, nama_file):
    """
    Menyimpan 5 restoran terbaik ke file .xlsx.
    Kolom: Peringkat, ID, Kualitas_Servis, Harga, Skor_Kelayakan
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Peringkat Restoran"

    # Header
    ws.append(
        ["Peringkat", "ID_Restoran", "Kualitas_Servis", "Harga", "Skor_Kelayakan"]
    )

    # Isi data 5 terbaik
    for peringkat, r in enumerate(top5, start=1):
        ws.append([peringkat, r["id"], r["kualitas_servis"], r["harga"], r["skor"]])

    wb.save(nama_file)
    print(f"\nOutput tersimpan di: {nama_file}")


# ============================================================
# BAGIAN 8: TAMPILAN OUTPUT DI KONSOL
# ============================================================


def tampilkan_hasil(top5):
    """
    Menampilkan 5 restoran terbaik ke konsol dengan format rapi.
    """
    print("\n" + "=" * 65)
    print("   SISTEM FUZZY LOGIC - KELOMPOK 3   ")
    print("=" * 65)
    print(
        f"{'No':<5} {'ID':>5} {'Kualitas Servis':>17} {'Harga (Rp)':>14} {'Skor':>10}"
    )
    print("-" * 65)
    for i, r in enumerate(top5, start=1):
        print(
            f"{i:<5} {r['id']:>5} {r['kualitas_servis']:>17.2f} "
            f"{r['harga']:>14,.2f} {r['skor']:>10.4f}"
        )
    print("=" * 65)


# ============================================================
# MAIN
# ============================================================

if __name__ == "__main__":
    INPUT_FILE = "restoran.xlsx"
    OUTPUT_FILE = "peringkat.xlsx"

    print("Membaca data dari file:", INPUT_FILE)
    data = baca_data(INPUT_FILE)
    print(f"Total data terbaca: {len(data)} restoran")

    print("Menjalankan sistem Fuzzy Logic...")
    semua_hasil = hitung_skor_restoran(data)

    # Ambil 5 terbaik
    top5 = semua_hasil[:5]

    # Tampilkan di konsol
    tampilkan_hasil(top5)
    
    print("\nMen-generate grafik fungsi keanggotaan...")
    plot_kualitas_servis()
    plot_harga()
    plot_kelayakan()

    # Simpan ke file
    simpan_output(top5, OUTPUT_FILE)
