# Distribusi Selayar: Dashboard Statistik Transportasi & Pariwisata

Dashboard interaktif dan repositori data terbuka untuk pemantauan dan analisis statistik distribusi, transportasi, dan pariwisata di **Kabupaten Kepulauan Selayar**, Sulawesi Selatan.

🌐 **Live Dashboard**: [https://stat-selayar.github.io/distribusi/](https://stat-selayar.github.io/distribusi/)

---

## 📌 Cakupan Simpul & Moda Transportasi

| Kode | Simpul Transportasi | Moda | Cakupan Layanan |
| :--- | :--- | :--- | :--- |
| **PMT** | **Pelabuhan Pamatata** | Penyeberangan (ASDP) | Lintasan utama penyeberangan Bira – Pamatata (penumpang & 12 golongan kendaraan). |
| **BTG** | **Pelabuhan Benteng** | Laut (KUPP Selayar) | Logistik ibukota kabupaten, kapal perintis, Pelni, dan kapal layar motor (KLM). |
| **ARO** | **Bandar Udara H. Aroeppala** | Udara | Penerbangan domestik/perintis rute Makassar (UPG) – Selayar (KSR). |
| **JMP** | **Pelabuhan Jampea** | Laut (UPP Jampea) | Simpul konektivitas pulau luar (Pulau Jampea) ke Selayar, Bulukumba, dan Flores. Laporan UPP Jampea juga mencakup Posker Ujung serta Wilker Kayuadi, Bonerate, Kalaotoa, dan Jinato; semuanya direkap sebagai JMP (rinciannya ada di kolom `wilker`). |
| **PTB** | **Pelabuhan Pattumbukang** | Laut (Wilker UPP) | Simpul penyeberangan dan pelayaran wilayah timur & selatan pulau. |

---

## 📂 Struktur Dataset (`data_bersih/` & `data/`)

Dataset disusun dengan prinsip **Tidy Data** (1 baris = 1 observasi) yang siap digunakan di Excel, Power BI, Tableau, Python, dan R:

1. **`master_transportasi_selayar.xlsx`** (Workbook Excel kompilasi 7 sheet dengan header tebal dan siap pakai).
2. **`fact_rekap_bulanan.csv`** (Tabel fakta bulanan per moda/simpul: total trip, penumpang naik/turun/transit, tonase bongkar/muat barang, total kendaraan).
3. **`fact_pamatata_ferry_harian.csv`** (2.058 trip harian kapal ferry ASDP: penumpang dewasa/anak dan rincian kendaraan Golongan I s.d. IX).
4. **`fact_aroeppala_penerbangan_harian.csv`** (334 hari kalender penerbangan: pesawat, penumpang datang/berangkat, bagasi, kargo, dan pos).
5. **`fact_log_pelayaran.csv`** (5.000+ record kunjungan kapal laut: nama kapal, GT, asal/tujuan, muatan komoditas, ternak, kendaraan turun/naik per jenis (SIMOPEL: motor, mobil, truk; Jampea: motor dan mobil, truk kosong), `kendaraan_tanpa_jenis_turun/naik` untuk laporan yang tidak memisahkan jenis kendaraan (Pattumbukang Januari 2026), serta `wilker` dan `jenis_pelayaran` untuk Jampea).
6. **`fact_muatan_komoditas.csv`** (Laporan UPP Jampea, 1 baris = 1 komoditas pada 1 kunjungan kapal):
   - `arah`: `bongkar`, `muat`, atau `lanjutan` (muatan lanjutan tetap di kapal, jadi tidak dihitung ke bongkar/muat).
   - `kategori`: `barang` atau `hewan`; `satuan`: `ton_m3` atau `ekor`.
   - `komoditas_asli` adalah tulisan di laporan; `komoditas` adalah nama yang diseragamkan (`KOMODITAS_ALIAS` di `build_datasets.py`, mis. `B.CAMP` → `BARANG CAMPURAN`, `GC`/`KARGO UMUM` → `GENERAL CARGO`).
   - Kolom laporan berjudul **TON/M3**: laporan tidak membedakan ton dan m³ (mis. untuk BBM/solar), jadi `jumlah` mengikuti apa adanya.
   - `catatan` terisi jika angka dikoreksi, mis. satu baris muatan di atas 10.000 "ton" dianggap ditulis dalam kg.
7. **`fact_hotel_bulanan.csv`** (Survei VHTS, sheet **TPK** dan rekap tahunan dari aplikasi VHTS: 1 baris = 1 bulan gabungan akomodasi sampel):
   - TPK, TPTT, dan rata-rata lama menginap (`rlmt_*`) dihitung ulang dari angka dasar (malam kamar, malam tamu, tamu masuk), lalu dicocokkan dengan rumus di sheet; selisih dicetak sebagai `Warning`.
   - `tpk_perubahan_poin` = TPK bulan itu dikurangi TPK bulan yang sama tahun sebelumnya, dalam poin persen (kosong untuk 2024).
   - `persen_tamu_asing` = tamu asing ÷ semua tamu yang check-in × 100.
   - `gpr` (rata-rata tamu per kamar) = malam tamu ÷ malam kamar terpakai, definisi BPS. Tidak dicocokkan dengan kolom GPR di sheet karena kolom itu tidak sesuai dengan total di sheet yang sama (selisih sampai 0,17 di beberapa bulan).
   - Bulan yang belum diisi (jumlah sampel 0) dilewati.
8. **`dim_simpul.csv`** (Metadata geospasial simpul transportasi).
9. **`data/data_transportasi.json`** (Data ringkas yang dibaca langsung oleh `index.html`; dihasilkan otomatis oleh `build_datasets.py`).

10. **`data/peta_selayar.json`** (Garis pantai untuk peta di kepala halaman; dihasilkan oleh `build_map.py`, hanya perlu dijalankan ulang bila garis pantai ingin diperbarui). Sumber: © kontributor [OpenStreetMap](https://www.openstreetmap.org/copyright), lisensi ODbL.

---

## 🔄 Cara Memperbarui Data (*Updating the Data*)

Untuk memperbarui data saat ada file laporan baru:
1. Simpan file laporan bulanan (Excel/PDF) ke folder `data_mentah/<Simpul>/<Tahun>/`.
2. Jalankan pipeline transformasi:
   ```bash
   python3 build_datasets.py
   ```
   Perintah ini memperbarui `data_bersih/` dan `data/data_transportasi.json`, sehingga website (`index.html`) otomatis menampilkan data terbaru.
   Laporan SIMOPEL (Benteng, Pamatata, Pattumbukang) disimpan di `data_mentah/Benteng/<Tahun>/` dengan awalan `YYYY_MM_`, boleh Excel atau PDF digital. Hasil baca PDF dicocokkan dengan baris jumlah di laporannya; selisih di atas 0,5 dicetak sebagai `Warning`.
   Laporan Jampea boleh berupa PDF digital atau Excel dengan tabel 35 kolom yang sama. Hasil baca tiap laporan dicocokkan dengan baris **JUMLAH TOTAL**-nya; selisih di atas 0,5 dicetak sebagai `Warning` (bisa karena salah rumus di laporan, jadi periksa PDF-nya). Laporan tanpa JUMLAH TOTAL (terpotong) dilewati.
   PDF hasil pindaian (tanpa lapisan teks) tidak bisa dibaca otomatis. Tabelnya disalin manual ke `data_transkripsi/` (SIMOPEL Januari–Februari 2026 dan Jampea April 2026) lalu dicocokkan dengan baris jumlah laporannya; lihat `data_transkripsi/README.md` untuk sumber, format, dan selisih yang berasal dari laporannya sendiri. Bila laporan digital untuk bulan dan pelabuhan yang sama tersedia, laporan digital yang dipakai. `generate_dashboard.py` hanya membuat `dashboard_transportasi.html` (versi statis lama) dan tidak diperlukan untuk website.
   Data hotel dibaca dari `data_mentah/Hotel/vhts_tpk.csv`, yaitu sheet **TPK** dari Google Sheet VHTS yang diunduh sebagai CSV. Bisa diunduh otomatis dengan mengisi variabel lingkungan `VHTS_TPK_CSV_URL` (tautan ekspor CSV sheet TPK, `.../export?format=csv&gid=<gid sheet TPK>`). Jangan unduh atau commit sheet lain: isinya data per akomodasi yang wajib dirahasiakan.
   Rekap tahunan dari aplikasi VHTS (`data_mentah/Hotel/Rekap_Data_VHTS_<tahun>_*.xlsx`) juga dibaca, tetapi hanya sheet **Ringkasan Per Periode** (total bulanan semua akomodasi). Bulan yang ada di rekap menggantikan bulan yang sama dari sheet TPK; jika angka dasarnya berbeda, selisihnya dicetak sebagai `Warning`. Sheet lain di file rekap berisi data per hotel dan nama petugas, jadi file ini tetap di `data_mentah/` (tidak di-commit).
   Butuh paket `openpyxl` dan `PyMuPDF`. Tes: `python3 -m unittest tests.test_build_datasets tests.test_build_map`.
3. Commit dan push ke GitHub:
   ```bash
   git add .
   git commit -m "Update data transportasi periode [Bulan Tahun]"
   git push origin main
   ```
   *Dashboard GitHub Pages akan otomatis terbarui secara instan.*

---

## 🛠️ Lisensi & Sumber Data
- **Sumber Data Mentah**: Laporan Resmi SIMOPPEL Ditjen Perhubungan Laut, BPTD Kelas II Sulsel (Satpel Pamatata), dan Kantor UPBU Kelas III H. Aroeppala Selayar.
- **Pengelola**: Badan Pusat Statistik (BPS) Kabupaten Kepulauan Selayar.
