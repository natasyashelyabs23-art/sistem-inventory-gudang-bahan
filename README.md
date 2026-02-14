# 🔧 Dashboard Inventori Gudang Bahan
### Auto2000 — TSO Pasteur

Dashboard monitoring inventori gudang bahan berbasis **Streamlit** dengan tema dark red Auto2000. Membaca data langsung dari file Excel tanpa perlu konfigurasi database.

---

## 📸 Tampilan

| Fitur | Deskripsi |
|---|---|
| 🎨 Tema | Dark Red — hitam dengan aksen merah Auto2000 |
| 📊 Chart | Interaktif (hover, zoom, download) via Plotly |
| 📋 Tabel | Berwarna otomatis berdasarkan status stok |
| 🖼️ Logo | Otomatis load dari folder, fallback ke A2K |
| 📱 Layout | Wide — optimal di monitor fullscreen |

---

## 📁 Struktur Folder

Letakkan semua file dalam **satu folder yang sama**:

```
📁 caca/  (atau nama folder apapun)
│
├── dashboard_auto2000.py                          ← file utama
├── Sistem_Inventori_Gudang_Bahan_Auto2000 RAPIH.xlsx  ← data Excel
├── logo.png                                       ← logo (opsional)
└── README.md                                      ← dokumentasi ini
```

> ⚠️ **Penting:** File Python dan Excel **harus satu folder**. Jika berbeda folder, dashboard tidak bisa membaca data.

---

## ⚙️ Instalasi

### 1. Pastikan Python sudah terinstall

Cek versi Python di terminal:
```bash
python --version
```
Minimal versi **Python 3.8**. Download di [python.org](https://www.python.org/downloads/) jika belum ada.

### 2. Install library yang dibutuhkan

Buka terminal / Command Prompt, jalankan:
```bash
pip install streamlit pandas plotly openpyxl
```

Atau menggunakan file requirements:
```bash
pip install -r requirements.txt
```

**Library yang digunakan:**

| Library | Versi Minimum | Fungsi |
|---|---|---|
| `streamlit` | 1.32.0 | Framework dashboard web |
| `pandas` | 2.0.0 | Baca & olah data Excel |
| `plotly` | 5.18.0 | Chart interaktif |
| `openpyxl` | 3.1.0 | Engine baca file `.xlsx` |

---

## ▶️ Cara Menjalankan

### Windows
```bash
# Masuk ke folder project
cd C:\Users\Amhar\Downloads\caca

# Jalankan dashboard
streamlit run dashboard_auto2000.py
```

### Mac / Linux
```bash
cd ~/Downloads/caca
streamlit run dashboard_auto2000.py
```

Setelah dijalankan, browser akan otomatis terbuka di:
```
http://localhost:8501
```

> ❌ **Jangan** jalankan dengan `python dashboard_auto2000.py` — tidak akan berjalan. Harus menggunakan `streamlit run`.

---

## 📊 Fitur Dashboard

### Header & Navigasi
- **Logo** — otomatis tampil di header dan sidebar (dari file gambar)
- **Tanggal** — menampilkan hari & tanggal saat ini secara real-time
- **Status indikator** — badge "Data Aktif" dengan animasi

### KPI Cards (5 Kartu)
| Kartu | Data |
|---|---|
| 📦 Jenis Barang | Total item terdaftar di gudang |
| 📥 Unit Barang Masuk | Total unit yang diterima |
| 👷 Total Mekanik | Jumlah mekanik aktif terdaftar |
| ⚠️ Stok Rendah | Item yang perlu segera direstok (≤5 unit) |
| 🔁 Total Transaksi | Total aktivitas transaksi mekanik |

### Section 1 — Rekap Stok Barang
- Tabel lengkap semua item dengan kolom: Kode, Nama, Stok Awal, Masuk, Keluar, Stok Akhir, Status
- **Filter status** langsung di atas tabel (Cukup / Sedang / Rendah)
- Warna otomatis per baris:
  - 🟢 **Cukup** — stok akhir > 20 unit
  - 🟡 **Sedang** — stok akhir 6–20 unit
  - 🔴 **Rendah** — stok akhir ≤ 5 unit

### Section 2 — Chart Distribusi & Barang Masuk
- **Donut chart** — proporsi status stok (Cukup / Sedang / Rendah)
- **Bar chart horizontal** — peringkat penerimaan barang masuk, berwarna gradasi merah→hijau

### Section 3 — Perbandingan Stok & Daftar Mekanik
- **Grouped bar chart** — overlay Stok Awal (biru transparan) vs Stok Akhir (merah)
- **Daftar mekanik** — kartu dengan avatar inisial berwarna + ID mekanik

### Section 4 — Data Barang & Harga
- Tabel lengkap dengan format **Rupiah** otomatis (Rp 3.500)
- Kolom: Kode Barang, Nama Barang, Qty, Harga Beli, Harga Jual+PPN

### Section 5 — Rekap Aktivitas Mekanik
- **Tabel** — total transaksi per mekanik, hijau jika ada transaksi, abu jika belum
- **Bar chart** — perbandingan aktivitas antar mekanik
- **KPI Summary** — Total transaksi, mekanik aktif, belum transaksi, mekanik terbanyak

---

## 🖼️ Mengganti Logo

Letakkan file logo di folder yang sama dengan `dashboard_auto2000.py`.

**Nama file yang dikenali otomatis:**
```
logo.png          ← paling direkomendasikan
logo.jpg
logo.svg
logo_auto2000.png
auto2000.png
brand.png
```

**Format yang didukung:** PNG, JPG, JPEG, SVG, WEBP

Jika nama file logo Anda berbeda, ubah baris ini di bagian atas `dashboard_auto2000.py`:
```python
# Baris 27 — ganti sesuai nama file logo Anda
LOGO_FILE = "nama_logo_anda.png"
```

> Jika tidak ada file logo, dashboard tetap berjalan normal dengan menampilkan kotak merah **A2K** sebagai pengganti.

---

## 📄 Mengganti File Excel

Jika nama file Excel berbeda, ubah baris ini:
```python
# Baris 23 — ganti sesuai nama file Excel Anda
EXCEL_FILE = "Sistem_Inventori_Gudang_Bahan_Auto2000 RAPIH.xlsx"
```

**Sheet yang wajib ada di file Excel:**

| Nama Sheet | Isi |
|---|---|
| `Data Barang` | Daftar item gudang + harga |
| `Barang Masuk` | Transaksi penerimaan barang |
| `Data Mekanik` | Daftar mekanik terdaftar |
| `Rekap Stok` | Rekapitulasi stok per item |
| `Rekap Mekanik` | Rekapitulasi aktivitas mekanik |

> Header kolom di setiap sheet harus berada di **baris ke-5** (row index 4).

---

## 🔧 Troubleshooting

### ❌ "File Excel tidak ditemukan"
- Pastikan file `.xlsx` ada di **folder yang sama** dengan `dashboard_auto2000.py`
- Cek ejaan nama file — perhatikan spasi dan huruf besar/kecil
- Pastikan ekstensi file adalah `.xlsx` bukan `.xls`

### ❌ "ModuleNotFoundError: No module named 'streamlit'"
```bash
pip install streamlit pandas plotly openpyxl
```

### ❌ "streamlit is not recognized" (Windows)
```bash
# Gunakan Python module runner
python -m streamlit run dashboard_auto2000.py
```

### ❌ Browser tidak terbuka otomatis
Buka manual di browser: `http://localhost:8501`

### ❌ Data tidak terupdate setelah edit Excel
Tekan **R** atau klik **Rerun** di pojok kanan atas browser Streamlit untuk refresh data.

### ⚠️ Logo tidak muncul
- Pastikan file logo ada di folder yang sama
- Cek nama file sesuai dengan `LOGO_FILE` di kode
- Format yang didukung: PNG, JPG, SVG, WEBP

---

## 🔄 Update Data

Untuk memperbarui data dashboard:

1. **Edit file Excel** — tambah/ubah data di sheet yang sesuai
2. **Simpan** file Excel
3. **Kembali ke browser** Streamlit
4. Tekan tombol **Rerun** atau **R** di keyboard

> Cache data akan otomatis ter-reset setiap kali file diubah.

---

## 📦 Requirements.txt

```
streamlit>=1.32.0
pandas>=2.0.0
plotly>=5.18.0
openpyxl>=3.1.0
```

---

## 📝 Informasi Teknis

| Item | Detail |
|---|---|
| Bahasa | Python 3.8+ |
| Framework | Streamlit |
| Visualisasi | Plotly Express & Graph Objects |
| Data | Microsoft Excel (.xlsx) |
| Tema | Dark Red — Custom CSS |
| Font | Syne (judul) + Plus Jakarta Sans (body) |
| Port default | `localhost:8501` |

---

## 👤 Dibuat Untuk

**Auto2000 — TSO Pasteur**  
Sistem Inventori Gudang Bahan  
Slok 3900

---

*Dashboard ini dibuat dengan Streamlit + Plotly. Data bersumber dari file Excel sistem inventori gudang.*
