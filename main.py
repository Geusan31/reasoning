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
    rendah = trapesium_kiri(kualitas, 1, 1, 30, 50)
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
    print("   SISTEM FUZZY LOGIC - 5 RESTORAN TERBAIK DI KOTA BANDUNG")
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

    # Simpan ke file
    simpan_output(top5, OUTPUT_FILE)
