# 🍽️ Sistem Fuzzy Logic — Kelompok 3

> **Kecerdasan Buatan | S1 Rekayasa Perangkat Lunak**

---

## 📋 Deskripsi

Program ini mengimplementasikan **Fuzzy Logic Inference System (Metode Mamdani)** untuk memilih 5 restoran terbaik dari 100 data restoran kota Bandung berdasarkan:

- **Kualitas Servis** — rentang nilai 1 hingga 100
- **Harga** — rentang Rp 25.000 hingga Rp 55.000

> ⚠️ **Catatan:** Tidak ada library fuzzy yang digunakan. Semua proses fuzzy diimplementasikan dari nol.

---

## ⚙️ Persyaratan

| Komponen | Keterangan                          |
| -------- | ----------------------------------- |
| Python   | Versi 3.8 atau lebih baru           |
| Library  | `openpyxl` — `pip install openpyxl` |

---

## 📁 Struktur File

```
📦 project/
├── fuzzy_restoran.py   ← Program utama
├── restoran.xlsx       ← File input (harus ada di folder yang sama)
├── peringkat.xlsx      ← File output (dibuat otomatis)
└── README.md           ← File ini
```

---

## ▶️ Cara Menjalankan

1. Pastikan file `restoran.xlsx` berada di folder yang sama dengan `fuzzy_restoran.py`.

2. Install dependensi jika belum tersedia:

   ```bash
   pip install openpyxl
   ```

3. Jalankan program:

   ```bash
   python fuzzy_restoran.py
   ```

4. **Output yang dihasilkan:**
   - Tabel 5 restoran terbaik ditampilkan di konsol
   - Hasil disimpan ke file `peringkat.xlsx`

---

## 📥 Format File Input (`restoran.xlsx`)

| Kolom             | Keterangan                            |
| ----------------- | ------------------------------------- |
| `ID`              | Identitas unik restoran               |
| `Kualitas_Servis` | Nilai kualitas servis (1–100)         |
| `Harga`           | Harga rata-rata (Rp 25.000–Rp 55.000) |

- Baris 1 : Header
- Baris 2+ : Data restoran

---

## 📤 Format File Output (`peringkat.xlsx`)

| Kolom             | Keterangan                 |
| ----------------- | -------------------------- |
| `Peringkat`       | Urutan peringkat (1–5)     |
| `ID_Restoran`     | ID restoran                |
| `Kualitas_Servis` | Nilai kualitas servis      |
| `Harga`           | Harga rata-rata            |
| `Skor_Kelayakan`  | Skor hasil inferensi fuzzy |

---

## 🧠 Desain Fuzzy System

### Input 1 — Kualitas Servis

| Himpunan | Tipe            | Parameter            |
| -------- | --------------- | -------------------- |
| Rendah   | Trapesium kiri  | `[1, 1, 30, 50]`     |
| Sedang   | Segitiga        | `[30, 50, 70]`       |
| Tinggi   | Trapesium kanan | `[50, 70, 100, 100]` |

### Input 2 — Harga

| Himpunan | Tipe            | Parameter                      |
| -------- | --------------- | ------------------------------ |
| Murah    | Trapesium kiri  | `[25000, 25000, 31000, 37000]` |
| Sedang   | Segitiga        | `[31000, 38000, 45000]`        |
| Mahal    | Trapesium kanan | `[38000, 45000, 55000, 55000]` |

### Output — Kelayakan

| Himpunan           | Tipe            | Parameter            |
| ------------------ | --------------- | -------------------- |
| Sangat Tidak Layak | Trapesium kiri  | `[0, 0, 15, 30]`     |
| Tidak Layak        | Segitiga        | `[15, 30, 45]`       |
| Cukup Layak        | Segitiga        | `[30, 50, 70]`       |
| Layak              | Segitiga        | `[55, 70, 85]`       |
| Sangat Layak       | Trapesium kanan | `[70, 85, 100, 100]` |

### Defuzzifikasi

Metode yang digunakan: **Centroid (Center of Gravity)**

---
