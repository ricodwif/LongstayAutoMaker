# PRODUCT REQUIREMENTS DOCUMENT (PRD)
## LongstayAutoMaker — Automated Warning Letter Generation & Monitoring System
**PT Terminal Petikemas Surabaya (TPS)**

---

| Atribut | Detail |
|---|---|
| Versi Dokumen | v2.0 |
| Tanggal | Mei 2026 |
| Status | Draft — For Review |
| Platform | Web Application (Streamlit) |
| Pemilik Produk | TPS Internal Operations |
| Klasifikasi | Internal / Confidential |
| Perubahan dari v1.0 | Koreksi decision tree logika surat (sequential); penambahan Dashboard Monitoring (Page 4) |

---

## DAFTAR ISI

1. Executive Summary
2. Problem Statement & Background
3. Goals & Objectives
4. User Personas & Stakeholder Analysis
5. Scope & Feature Overview
6. Functional Requirements — Detail per Page
   - 6.1 Login Page
   - 6.2 Homepage
   - 6.3 Surat Maker Page
   - 6.4 Dashboard Monitoring Page (BARU)
7. Non-Functional Requirements
8. Design System & Visual Identity
9. Navigation & User Flow
10. Technical Architecture
11. Data Model Specification
12. Business Rules & Logic Engine
13. Risk Analysis
14. Implementation Roadmap
15. Acceptance Criteria
16. Appendix

---

## 1. EXECUTIVE SUMMARY

**LongstayAutoMaker** adalah aplikasi web internal berbasis Streamlit yang dirancang untuk dua fungsi inti di PT Terminal Petikemas Surabaya (TPS):

1. **Automated Letter Generation** — mengotomatisasi pembuatan Surat Peringatan Longstay Petikemas dengan logika bertingkat yang tepat, kalkulasi tarif otomatis, dan output .docx siap cetak.
2. **Monitoring Dashboard** — menyediakan visualisasi analitik mendalam atas data container longstay yang sudah gate out, mencakup distribusi dwell days, tren per LOP/Consignee, dan insight operasional lainnya.

Sistem terdiri dari **empat halaman utama** yang terintegrasi secara seamless: Login → Homepage → Surat Maker → Dashboard Monitoring.

**Value Proposition:**
- Proses manual 2–4 jam per siklus → < 5 menit, zero human error pada logika penentuan level surat.
- Data monitoring yang sebelumnya tersebar di Excel → dashboard interaktif terpusat, actionable insight real-time.

---

## 2. PROBLEM STATEMENT & BACKGROUND

### 2.1 Konteks Operasional

PT Terminal Petikemas Surabaya (TPS) secara rutin menerbitkan surat peringatan kepada pemilik kargo (*consignee*) dan agen pelayaran (*Line Operator/LOP*) terkait container yang melebihi batas masa penumpukan — kondisi disebut **longstay**. Surat diterbitkan secara bertingkat (Peringatan I, II, III) dengan urutan ketat: LOP selalu mendahului Consignee pada setiap level.

Selain pembuatan surat, TPS juga perlu memantau performa penyelesaian longstay — berapa lama container tetap di yard setelah peringatan dikirim, siapa LOP/Consignee yang paling banyak memiliki container longstay, dan seberapa efektif surat peringatan dalam mendorong gate out.

### 2.2 Pain Points Nyata

| # | Pain Point | Dampak |
|---|---|---|
| P1 | Operator membuat surat secara manual di Word, salin-tempel data dari banyak spreadsheet | 2–4 jam per periode, rentan typo |
| P2 | Tidak ada logika otomatis urutan surat (LOP selalu sebelum Consignee di setiap level) | Surat salah urutan, potensi masalah legal |
| P3 | Perhitungan total biaya dan terbilang dilakukan manual | Risiko kesalahan nominal surat resmi |
| P4 | Data monitoring longstay tersebar di beberapa sheet Excel tanpa visualisasi | Tidak ada insight cepat untuk manajemen |
| P5 | Tidak ada cara mudah menambah/menghapus data monitoring tanpa buka Excel langsung | Operasional tidak efisien |
| P6 | Tidak ada filter cepat per LOP atau Consignee untuk monitoring | Analisis manual dan lambat |

---

## 3. GOALS & OBJECTIVES

### 3.1 Business Goals

| Goal | KPI | Target |
|---|---|---|
| Kurangi waktu pembuatan surat | Waktu rata-rata per batch | < 5 menit (dari 2–4 jam) |
| Hilangkan kesalahan logika urutan surat | Error rate | 0% |
| Standardisasi format surat resmi | Compliance rate | 100% |
| Sentralisasi data monitoring longstay | % data terakses via dashboard | 100% |
| Percepat pengambilan keputusan operasional | Waktu laporan ke manajemen | < 10 menit |

### 3.2 Success Metrics (6 bulan post-launch)

- Adoption rate surat maker: ≥ 90% proses surat melalui sistem
- Error rate surat: < 1%
- Dashboard digunakan minimal 3x/minggu oleh supervisor
- NPS internal: ≥ 7/10

---

## 4. USER PERSONAS & STAKEHOLDER ANALYSIS

### 4.1 Primary User — Operator Longstay

| Atribut | Detail |
|---|---|
| Role | Staff Operasional / Billing TPS |
| Tech Savviness | Menengah — terbiasa Excel |
| Goals | Buat surat cepat + pantau status container longstay |
| Frustrations | Format berubah-ubah, hitung manual, tidak ada ringkasan visual |
| Halaman Utama | Surat Maker + Dashboard Monitoring |

### 4.2 Secondary User — Supervisor / Manager Operasional

| Atribut | Detail |
|---|---|
| Role | Manager Operasional / Kepala Divisi |
| Goals | Review surat, lihat tren longstay, laporan ke direksi |
| Halaman Utama | Homepage (overview) + Dashboard Monitoring |

### 4.3 Tertiary Stakeholder — Tim Hukum / Keuangan

- Butuh surat konsisten secara legal dan nominal akurat.
- Dashboard untuk verifikasi tagihan vs realisasi gate out.

---

## 5. SCOPE & FEATURE OVERVIEW

### 5.1 In Scope (v2.0)

| # | Fitur | Page | Prioritas |
|---|---|---|---|
| F1 | Login username & password | Login | P0 |
| F2 | Homepage + timeline alur surat | Homepage | P0 |
| F3 | Download template Excel | Surat Maker | P0 |
| F4 | Upload & validasi Excel | Surat Maker | P0 |
| F5 | Decision tree logika surat (sequential) | Surat Maker | P0 |
| F6 | Generate .docx per LOP/Consignee | Surat Maker | P0 |
| F7 | Kalkulasi tarif + terbilang otomatis | Surat Maker | P0 |
| F8 | Lampiran otomatis jika container > 5 | Surat Maker | P1 |
| F9 | Add input data monitoring | Dashboard | P0 |
| F10 | Tabel data + inline edit + hapus | Dashboard | P0 |
| F11 | Filter per LOP dan Consignee | Dashboard | P0 |
| F12 | Boxplot durasi Stack to Gate Out | Dashboard | P0 |
| F13 | Bar chart container per LOP | Dashboard | P1 |
| F14 | Stacked bar trend per bulan | Dashboard | P1 |
| F15 | KPI summary cards | Dashboard | P0 |
| F16 | Distribusi level surat (donut chart) | Dashboard | P1 |
| F17 | Scatter plot Arrival Ts vs Dwell Days | Dashboard | P2 |
| F18 | Heatmap Consignee vs Bulan | Dashboard | P2 |

### 5.2 Out of Scope (v2.0)

- Email otomatis ke LOP/Consignee
- Integrasi dengan sistem OPUS / TPS Core
- Digital signature / e-meterai
- Role management multi-level
- Prediksi ML untuk container berisiko longstay
- Database server (v2.0 menggunakan in-memory session state)

---

## 6. FUNCTIONAL REQUIREMENTS — DETAIL PER PAGE

---

### 6.1 LOGIN PAGE

#### 6.1.1 Deskripsi

Halaman pertama saat mengakses aplikasi. Gerbang autentikasi tunggal untuk semua halaman.

#### 6.1.2 Visual Design

| Elemen | Spesifikasi |
|---|---|
| Background | Linear gradient `#0a7bc0` → `#0475bc` full-screen |
| Card | Putih `#ffffff`, border-radius 16px, shadow medium, centered |
| Judul | "LongstayAutoMaker" — Poppins Bold, warna `#0a7bc0` |
| Subjudul | "PT Terminal Petikemas Surabaya" — Poppins Regular, abu-abu |
| Input fields | Poppins, border focus `#0475bc` |
| Tombol Login | Bg `#0a7bc0`, hover `#f89c3f`, text putih |
| Pesan error | Teks merah kecil di bawah form |

#### 6.1.3 Functional Requirements

| ID | Requirement |
|---|---|
| FR-L01 | Form input username dan password |
| FR-L02 | Validasi terhadap daftar user di `secrets.toml` |
| FR-L03 | Login berhasil → redirect ke Homepage |
| FR-L04 | Login gagal → pesan error: "Username atau password salah. Silakan coba lagi." |
| FR-L05 | Password hidden default, ada toggle show/hide |
| FR-L06 | Session tetap aktif setelah refresh halaman |
| FR-L07 | Admin kelola user via file konfigurasi (`secrets.toml`) |
| FR-L08 | Nama user login tampil di header semua halaman setelah berhasil masuk |

---

### 6.2 HOMEPAGE

#### 6.2.1 Deskripsi

Dashboard orientasi setelah login. Menampilkan branding, alur proses visual, dan akses cepat ke semua fitur.

#### 6.2.2 Header Component (Global — Muncul di Semua Halaman)

| Elemen | Spesifikasi |
|---|---|
| Background | `#0a7bc0` (biru tua), tinggi ~70px |
| Kiri | "LongstayAutoMaker" — Poppins Bold putih + tagline kecil putih semi-transparan |
| Tengah | Navigasi tab: Home | Surat Maker | Dashboard |
| Kanan | Username display + space logo TPS (50x50px, ujung kanan) |
| Tab aktif | Border-bottom 3px `#f89c3f` |

#### 6.2.3 Hero Section

| Elemen | Spesifikasi |
|---|---|
| Judul Utama | "Surat Peringatan Longstay" — Poppins Bold 36px, `#0a7bc0` |
| Subjudul | "Automated Maker" — Poppins SemiBold 28px, `#f89c3f` |
| Tagline ketiga | Teks isian bebas, dikustomisasi admin |
| CTA Button | "Mulai Buat Surat →" — bg `#f89c3f`, hover `#0a7bc0` |

#### 6.2.4 Alur Surat Peringatan — Timeline Visualization

Komponen visual utama homepage. Menggambarkan 6 node alur surat secara sequential dan hierarkis.

```
[SP I - LOP] → [SP I - Consignee] → [SP II - LOP] → [SP II - Consignee] → [SP III - LOP] → [SP III - Consignee]
```

| Node | Label | Warna Node | Kondisi Trigger |
|---|---|---|---|
| 1 | SP I — LOP | `#0475bc` | Tidak ada surat sebelumnya |
| 2 | SP I — Consignee | Biru muda | SP I LOP sudah dikirim |
| 3 | SP II — LOP | `#0a7bc0` | SP I LOP + SP I Consignee sudah dikirim |
| 4 | SP II — Consignee | Biru medium | SP I keduanya + SP II LOP sudah dikirim |
| 5 | SP III — LOP | `#f89c3f` | Semua SP I + SP II sudah dikirim |
| 6 | SP III — Consignee | Orange tua | SP I + SP II + SP III LOP sudah dikirim |

**Spesifikasi Teknis Timeline:**
- Garis horizontal penghubung dengan panah arah kanan
- Node berbentuk pill/circle bernomor dengan label di bawah
- Hover tooltip menjelaskan kondisi trigger per node
- Koneksi visual berbeda untuk jalur LOP (biru) dan Consignee (orange)

#### 6.2.5 Info Card Section (3 Cards Horizontal)

| Card | Ikon | Judul | Isi |
|---|---|---|---|
| 1 | Folder | Upload Data | "Upload file Excel dengan template yang disediakan" |
| 2 | Lightning | Generate Otomatis | "Sistem menentukan level surat dan menghitung tarif secara otomatis" |
| 3 | Chart | Dashboard Monitoring | "Pantau container longstay yang sudah gate out dengan visualisasi interaktif" |

**Styling:** Bg putih, border-left 4px solid `#0475bc`, shadow ringan, ikon warna `#f89c3f`.

#### 6.2.6 Functional Requirements Homepage

| ID | Requirement |
|---|---|
| FR-H01 | Hanya dapat diakses user yang sudah login |
| FR-H02 | Header menampilkan nama user yang login |
| FR-H03 | Timeline 6 node dengan koneksi dan tooltip |
| FR-H04 | CTA navigasi ke Surat Maker |
| FR-H05 | Info card Dashboard navigasi ke Dashboard Monitoring |

---

### 6.3 SURAT MAKER PAGE

#### 6.3.1 Deskripsi

Halaman inti pembuatan surat. Dua tahap berurutan: (1) Input data via Excel, (2) Generate surat .docx.

---

#### TAHAP 1 — INPUT DATA

#### 6.3.2 Template Download

| ID | Requirement |
|---|---|
| FR-SM01 | Tombol "Download Template Excel" mengunduh .xlsx kosong siap isi |
| FR-SM02 | Header kolom template terkunci (protected) |
| FR-SM03 | Sheet kedua "Petunjuk Pengisian" berisi instruksi lengkap |
| FR-SM04 | Dropdown validasi: Size (20/40/45), Status (FULL/EMPTY), Type (DRY/OVR/RFR), Type Clearance (SPPB/BC23) |

**Struktur Kolom Template Excel:**

*Section A — Identitas Container:*

| Kolom | Format | Contoh |
|---|---|---|
| Month | Text | Maret |
| No | Integer | 1, 2, 3 |
| Container Name | Text | CSNU7189494 |
| Size | Dropdown | 20, 40, 45 |
| Status | Dropdown | FULL, EMPTY |
| Type | Dropdown | DRY, OVR, RFR |
| Arrival Ts | DateTime | 31/03/2026 19:34 |
| LOP | Text | PT Ocean Network Express Indonesia |
| LOP Address | Text | Jalan Perak 34 |
| Days | Integer | 1, 2, 3 |
| Consignee Name | Text | PT. PAL Indonesia |
| Consignee Address | Text | Kenjeran 234 |
| Type Clearance | Dropdown | SPPB, BC23 |
| Number | Text | 059079/WBC.11/KPP.MP.01/2026 |
| Date | Date | 30/04/2026 |

*Section B — Tarif (angka Rupiah):*

| Kolom | Keterangan Lengkap |
|---|---|
| BK1 | Behandle Karantina 1 |
| BK2 | Behandle Karantina 2 |
| CMI.1 | Masa Penumpukan hari ke-1 |
| CMI.2 | Masa Penumpukan hari ke-2 |
| CMII.1 | Masa Penumpukan hari ke-3 |
| CMII.2 | Masa Penumpukan hari ke-4 |
| CMII.3 | Masa Penumpukan hari ke-5 dan seterusnya |
| CMD | Denda Penumpukan |
| GE1 | Gerakan Ekstra 1 |
| GEE | Gerakan Ekstra Ekspor |
| LIS | Supply Listrik |
| LOF | Lift Off |
| LON | Lift On |
| MOB | Monitoring On Board |
| MON | Monitoring Reefer |
| PAS | Pas Pelabuhan |
| RCO | Receiving Cost |
| STR | Stripping |
| STU | Stuffing |
| WGS | Weighting Surcharge |
| VGM | VGM |

> **Catatan Sistem:** CMI.1 + CMI.2 + CMII.1 + CMII.2 + CMII.3 dijumlahkan otomatis → kolom **"Penumpukan"**. Kolom **"Total"** = seluruh tarif termasuk Penumpukan.

*Section C — Riwayat Surat:*

| Kolom | Keterangan |
|---|---|
| Letter I LOP | Nomor SP I LOP yang sudah dikirim |
| Date Letter I LOP | Tanggal SP I LOP |
| Letter I Consignee | Nomor SP I Consignee yang sudah dikirim |
| Date Letter I Consignee | Tanggal SP I Consignee |
| Letter II LOP | Nomor SP II LOP yang sudah dikirim |
| Date Letter II LOP | Tanggal SP II LOP |
| Letter II Consignee | Nomor SP II Consignee yang sudah dikirim |
| Date Letter II Consignee | Tanggal SP II Consignee |
| Letter III LOP | Nomor SP III LOP yang sudah dikirim |
| Date Letter III LOP | Tanggal SP III LOP |
| Letter III Consignee | Nomor SP III Consignee yang sudah dikirim |
| Date Letter III Consignee | Tanggal SP III Consignee |

#### 6.3.3 Upload Excel

| ID | Requirement |
|---|---|
| FR-SM05 | Area upload file (drag & drop atau browse) |
| FR-SM06 | Hanya menerima .xlsx atau .xls |
| FR-SM07 | Validasi nama kolom sesuai template |
| FR-SM08 | Kolom tidak sesuai → pesan error menyebut kolom bermasalah secara spesifik |
| FR-SM09 | Upload berhasil → preview tabel data (scrollable) |
| FR-SM10 | Summary: jumlah container, LOP unik, Consignee unik |

---

#### TAHAP 2 — GENERATE SURAT

#### 6.3.4 Business Rules Engine — Decision Tree SEQUENTIAL (DIKOREKSI dari v1.0)

Sistem menentukan **satu surat berikutnya** mengikuti urutan ketat. LOP selalu sebelum Consignee. Tidak boleh loncat langkah.

**Decision Tree per Container:**

```
STEP 1: Letter I LOP KOSONG?
        → YA  : Buat "SP I — LOP"     [STOP]
        → TIDAK: Lanjut STEP 2

STEP 2: Letter I Consignee KOSONG?
        → YA  : Buat "SP I — Consignee"     [STOP]
        → TIDAK: Lanjut STEP 3

STEP 3: Letter II LOP KOSONG?
        → YA  : Buat "SP II — LOP"     [STOP]
        → TIDAK: Lanjut STEP 4

STEP 4: Letter II Consignee KOSONG?
        → YA  : Buat "SP II — Consignee"     [STOP]
        → TIDAK: Lanjut STEP 5

STEP 5: Letter III LOP KOSONG?
        → YA  : Buat "SP III — LOP"     [STOP]
        → TIDAK: Lanjut STEP 6

STEP 6: Letter III Consignee KOSONG?
        → YA  : Buat "SP III — Consignee"     [STOP]
        → TIDAK: Semua lengkap → Status "Complete", tidak ada surat baru
```

**Tabel Skenario Lengkap (7 Skenario):**

| Skenario | SP I LOP | SP I Consignee | SP II LOP | SP II Consignee | SP III LOP | SP III Consignee | Surat Dibuat |
|---|---|---|---|---|---|---|---|
| 1 | — | — | — | — | — | — | **SP I LOP** |
| 2 | ✓ | — | — | — | — | — | **SP I Consignee** |
| 3 | ✓ | ✓ | — | — | — | — | **SP II LOP** |
| 4 | ✓ | ✓ | ✓ | — | — | — | **SP II Consignee** |
| 5 | ✓ | ✓ | ✓ | ✓ | — | — | **SP III LOP** |
| 6 | ✓ | ✓ | ✓ | ✓ | ✓ | — | **SP III Consignee** |
| 7 | ✓ | ✓ | ✓ | ✓ | ✓ | ✓ | **Complete — Tidak ada surat baru** |

**Aturan Pengelompokan:**
- Surat LOP: semua container dengan **LOP yang sama** → satu surat
- Surat Consignee: semua container dengan **Consignee Name yang sama** → satu surat

#### 6.3.5 Konten Surat

**HEADER:**

| Elemen | Aturan |
|---|---|
| Kop Surat | Logo + identitas resmi TPS |
| Nomor Surat | Input manual user sebelum generate |
| Tanggal Surat | Default hari ini, dapat diubah |
| Perihal | "Peringatan Ke-[I/II/III] Petikemas Longstay Periode [Month] [Tahun] [LOP / Consignee Name]" |
| Kepada | Nama + Alamat LOP atau Consignee |

**REFERENSI SURAT (Khusus SP II dan SP III):**

Cantumkan referensi semua surat sebelumnya secara hierarkis dari data Letter di Excel:

- SP II LOP: referensi SP I LOP + SP I Consignee
- SP II Consignee: referensi SP I LOP + SP I Consignee + SP II LOP
- SP III LOP: referensi SP I LOP + SP I Consignee + SP II LOP + SP II Consignee
- SP III Consignee: referensi SP I LOP + SP I Consignee + SP II LOP + SP II Consignee + SP III LOP

**BODY SURAT (urutan paragraf):**

1. Pembuka — ucapan terima kasih kepada LOP/Consignee
2. Paragraf duration — durasi penumpukan per container (diurutkan dari terlama, pisahkan dengan koma dan "dan")
3. Paragraf clearance — nomor dan tanggal dokumen SPPB/BC23
4. **Tabel 1** — data container: No | Container No | Size | Status | Type | Arrival Ts | Nama Importir (Consignee)
5. Paragraf biaya — total biaya + terbilang
6. **Tabel 2** — rincian tarif per container (inline ≤5 container; Lampiran >5 container)
7. Paragraf tindak lanjut — 7 hari untuk menyelesaikan
8. Paragraf kewajiban pembayaran
9. Penutup — "Demikian Peringatan [I/II/III] ini disampaikan..."
10. Blok tanda tangan

**ATURAN LAMPIRAN:**
- ≤ 5 container → tabel tarif inline → kalimat: *"sesuai dengan rincian yang tercantum pada tabel di bawah ini:"*
- > 5 container → tabel tarif dipindah ke halaman Lampiran → kalimat: *"sesuai dengan rincian yang tercantum pada lampiran."*

#### 6.3.6 Kalkulasi & Output

| ID | Requirement |
|---|---|
| FR-SM-K01 | Penumpukan = CMI.1 + CMI.2 + CMII.1 + CMII.2 + CMII.3 |
| FR-SM-K02 | Total per container = semua tarif + Penumpukan |
| FR-SM-K03 | Total per surat = penjumlahan seluruh container dalam surat |
| FR-SM-K04 | Terbilang otomatis Bahasa Indonesia, diakhiri "Rupiah" |
| FR-SM-O01 | Output file .docx per surat |
| FR-SM-O02 | Batch generate → download sebagai .zip |
| FR-SM-O03 | Nama file: `SP[Level]_[LOP/Consignee]_[Month]_[Tahun].docx` |
| FR-SM-O04 | Font surat: Times New Roman 12pt |
| FR-SM-O05 | Preview daftar surat tampil sebelum generate |
| FR-SM-O06 | Lampiran menjadi halaman baru dalam file .docx yang sama |

---

### 6.4 DASHBOARD MONITORING PAGE (BARU — v2.0)

#### 6.4.1 Deskripsi

Halaman monitoring terpadu untuk container longstay yang sudah **Gate Out**. Bersumber dari sheet "Realisasi Gate Out" pada file Excel monitoring TPS, yang berisi: Container No, Size, Status, Type, Document Type, Stack Ts, Gate Out Ts, LOP Name, riwayat surat (Letter I–III untuk LOP dan Consignee), dan Consignee Name.

Terdiri dari 4 sub-section: Data Management | Filter | KPI Summary | Visualisasi Analitik.

---

#### 6.4.2 Data Schema — Dashboard Monitoring

Berdasarkan struktur aktual sheet "Realisasi Gate Out":

| Kolom | Tipe | Keterangan |
|---|---|---|
| No | Integer | Nomor urut |
| Container No | String | Nomor container (unik) |
| Size | Integer | 20 / 40 / 45 |
| Status | String | FULL / EMPTY |
| Type | String | DRY / RFR / OVD |
| Document Type | String | SPPB / BC23 / PLP / BCF15 / SPJM / LELANG |
| Stack Ts | DateTime | Waktu container pertama ditumpuk di yard |
| Gate Out Ts | DateTime | Waktu container keluar dari yard |
| LOP Name | String | Nama Line Operator (kode: ASL, ONE, WHL, MAE, dll) |
| Number Letter I LOP | String | Nomor SP I LOP |
| Date Letter I LOP | Date | Tanggal SP I LOP |
| Number Letter II LOP | String | Nomor SP II LOP |
| Date Letter II LOP | Date | Tanggal SP II LOP |
| Number Letter III LOP | String | Nomor SP III LOP |
| Date Letter III LOP | Date | Tanggal SP III LOP |
| Consignee Name | String | Nama consignee |
| Number Letter I Consignee | String | Nomor SP I Consignee |
| Date Letter I Consignee | Date | Tanggal SP I Consignee |
| Number Letter II Consignee | String | Nomor SP II Consignee |
| Date Letter II Consignee | Date | Tanggal SP II Consignee |
| Number Letter III Consignee | String | Nomor SP III Consignee |
| Date Letter III Consignee | Date | Tanggal SP III Consignee |

**Kolom Turunan (Dihitung Sistem):**

| Kolom Turunan | Formula | Kegunaan |
|---|---|---|
| Dwell Days | Gate Out Ts − Stack Ts (dalam hari) | Lama container di yard |
| Level Surat Terakhir | Deteksi dari kolom Letter yang terisi | Status peringatan saat gate out |
| Bulan Gate Out | Ekstrak dari Gate Out Ts | Grouping per bulan |
| Bulan Stack | Ekstrak dari Stack Ts | Grouping arrival per bulan |

---

#### 6.4.3 Sub-Section 1: Data Management

**1a. Add Input Data**

| ID | Requirement |
|---|---|
| FR-DM01 | Tombol "Tambah Data" membuka form input inline atau modal |
| FR-DM02 | Form memiliki semua field sesuai schema, kolom surat bersifat opsional |
| FR-DM03 | Validasi: Container No wajib unik; Gate Out Ts > Stack Ts |
| FR-DM04 | Data baru langsung tampil di tabel tanpa reload halaman |
| FR-DM05 | Upload bulk via file Excel/CSV sesuai format schema sebagai alternatif |
| FR-DM06 | Template upload tersedia untuk didownload |

**1b. Lihat & Edit Data (Tabel Interaktif)**

| ID | Requirement |
|---|---|
| FR-DM07 | Tabel dengan pagination, default 20 baris per halaman |
| FR-DM08 | Sorting per kolom (klik header) |
| FR-DM09 | Inline edit — klik sel untuk mengubah nilai |
| FR-DM10 | Perubahan inline ada tombol "Simpan" dan "Batalkan" |
| FR-DM11 | Tombol "Hapus" per baris dengan konfirmasi dialog |
| FR-DM12 | Setelah hapus, toast notification: "Data [Container No] berhasil dihapus" |
| FR-DM13 | Kolom "Dwell Days" tampil sebagai kolom kalkulasi read-only |

**1c. Filter & Search**

| ID | Requirement |
|---|---|
| FR-DM14 | Dropdown multiselect "LOP" dari daftar LOP yang ada di data |
| FR-DM15 | Dropdown multiselect "Consignee" dari daftar Consignee yang ada |
| FR-DM16 | Filter "Bulan Gate Out" — date range picker atau dropdown bulan/tahun |
| FR-DM17 | Filter "Tipe Container" — DRY / RFR / OVD |
| FR-DM18 | Filter "Level Surat Terakhir" — SP I / SP II / SP III / None |
| FR-DM19 | Search bar teks bebas untuk Container No |
| FR-DM20 | Semua filter bersifat kumulatif (AND logic) |
| FR-DM21 | Tombol "Reset Filter" kembali ke semua data |
| FR-DM22 | Counter: "Menampilkan X dari Y data" |

---

#### 6.4.4 Sub-Section 2: KPI Summary Cards

Ditampilkan di atas visualisasi, mengikuti filter aktif.

| # | KPI | Formula | Warna Aksen |
|---|---|---|---|
| K1 | Total Container Gate Out | COUNT(semua baris) | `#0475bc` |
| K2 | Rata-rata Dwell Days | AVG(Gate Out Ts − Stack Ts) | `#0a7bc0` |
| K3 | Median Dwell Days | MEDIAN(Dwell Days) | `#0475bc` |
| K4 | Container Terlama (Dwell Days) | MAX(Dwell Days) + Container No | `#f89c3f` |
| K5 | Total LOP Unik | COUNT DISTINCT(LOP Name) | Biru |
| K6 | Total Consignee Unik | COUNT DISTINCT(Consignee Name) | Biru |

**Layout:** 3 kolom × 2 baris desktop. Setiap card: bg putih, border-top 4px berwarna, nilai besar Poppins Bold 28px, label Poppins 12px.

---

#### 6.4.5 Sub-Section 3: Visualisasi Analitik

**CHART 1 — Boxplot: Distribusi Dwell Days per LOP**

| Atribut | Spesifikasi |
|---|---|
| Tipe | Box-and-whisker plot (boxplot) |
| X-axis | LOP Name |
| Y-axis | Dwell Days |
| Isi Box | Median, Q1, Q3, IQR, outlier |
| Tooltip | Container No + Dwell Days pada titik outlier |
| Judul | "Distribusi Lama Stack hingga Gate Out per Line Operator" |
| Tujuan | Identifikasi LOP dengan variasi dan outlier terlama |

**CHART 2 — Bar Chart Horizontal: Volume Container per LOP**

| Atribut | Spesifikasi |
|---|---|
| Tipe | Horizontal bar chart, sorted descending |
| X-axis | Jumlah container gate out |
| Y-axis | Nama LOP |
| Interaksi | Klik bar → filter otomatis ke LOP tersebut |
| Judul | "Jumlah Container Longstay Gate Out per Line Operator" |

**CHART 3 — Stacked Bar: Container per Bulan by Type**

| Atribut | Spesifikasi |
|---|---|
| Tipe | Stacked bar chart |
| X-axis | Bulan Gate Out (Jan 2026, Feb 2026, ...) |
| Y-axis | Jumlah container |
| Stack | DRY (biru tua) / RFR (biru muda) / OVD (orange) |
| Judul | "Volume Container Gate Out per Bulan (berdasarkan Tipe)" |

**CHART 4 — Scatter Plot: Arrival Ts vs Dwell Days**

| Atribut | Spesifikasi |
|---|---|
| Tipe | Scatter plot |
| X-axis | Stack Ts (tanggal) |
| Y-axis | Dwell Days |
| Warna titik | Berdasarkan LOP Name |
| Ukuran titik | Berdasarkan Size (20 kecil, 40 sedang, 45 besar) |
| Tooltip | Container No, LOP, Consignee, Dwell Days, Stack Ts, Gate Out Ts |
| Judul | "Korelasi Tanggal Arrival dengan Durasi Penumpukan" |

**CHART 5 — Donut Chart: Level Surat Terakhir saat Gate Out**

| Atribut | Spesifikasi |
|---|---|
| Tipe | Donut chart |
| Segmen | SP I Only / SP II / SP III / No Letter |
| Warna | `#0475bc`, `#0a7bc0`, `#f89c3f`, abu-abu |
| Judul | "Status Level Surat Peringatan saat Gate Out" |

**CHART 6 — Heatmap: Top Consignee vs Bulan**

| Atribut | Spesifikasi |
|---|---|
| Tipe | Heatmap tabel |
| Baris | Top 10 Consignee by volume |
| Kolom | Bulan Gate Out |
| Nilai | Jumlah container gate out |
| Skala Warna | Putih (0) → biru tua (max) |
| Judul | "Volume Longstay Gate Out per Consignee per Bulan" |

**Spesifikasi Umum Semua Chart:**
- Library: **Plotly** (interaktif, hover tooltip)
- Responsive full-width container
- Tema warna konsisten: `#0475bc`, `#0a7bc0`, `#f89c3f`, putih, abu-abu
- Setiap chart: tombol expand full-screen + download PNG
- Semua chart update real-time mengikuti filter aktif

---

#### 6.4.6 Functional Requirements Dashboard

| ID | Requirement |
|---|---|
| FR-DB01 | Hanya dapat diakses user yang sudah login |
| FR-DB02 | KPI cards update real-time mengikuti filter |
| FR-DB03 | Semua chart update mengikuti filter aktif |
| FR-DB04 | Perubahan data langsung tercermin di chart dan KPI |
| FR-DB05 | Data persisten dalam session (tidak hilang saat navigasi) |
| FR-DB06 | Export data yang ditampilkan (setelah filter) ke Excel |
| FR-DB07 | Menangani dataset minimal 500 baris tanpa lag signifikan |
| FR-DB08 | Empty state informatif jika data kosong |

---

## 7. NON-FUNCTIONAL REQUIREMENTS

### 7.1 Performance

| Requirement | Target |
|---|---|
| Upload & parsing Excel ≤ 5 MB | < 3 detik |
| Generate batch ≤ 20 surat | < 30 detik |
| Load halaman initial | < 2 detik |
| Render dashboard dengan 500 baris | < 3 detik |
| Update chart setelah filter | < 1 detik |

### 7.2 Reliability

| Requirement | Target |
|---|---|
| Uptime (jam kerja 08.00–17.00 WIB) | ≥ 99% |
| Error handling graceful dengan pesan informatif | 100% error handled |
| Data tidak hilang saat generate gagal | Zero data loss |

### 7.3 Security

| Requirement | Spesifikasi |
|---|---|
| Autentikasi | Username/password, session-based |
| Data sensitif | In-memory only, tidak disimpan di server |
| File upload | Hanya .xlsx/.xls, validasi MIME type |
| Konfigurasi user | `secrets.toml` (gitignored) |

### 7.4 Usability

- Training operator baru ≤ 30 menit
- Semua pesan error dalam Bahasa Indonesia yang actionable
- Operasi destruktif (hapus) selalu membutuhkan konfirmasi dialog

### 7.5 Compatibility

| Platform | Support |
|---|---|
| Browser | Chrome 100+, Firefox 100+, Edge 100+ |
| Screen | Desktop 1280px+ (primary), tablet 768px (secondary) |
| File Output .docx | Microsoft Word 2016+, LibreOffice Writer |

---

## 8. DESIGN SYSTEM & VISUAL IDENTITY

### 8.1 Color Palette

| Token | Hex | Penggunaan |
|---|---|---|
| `--primary-blue` | `#0475bc` | Gradient background, border, aksen utama |
| `--primary-dark` | `#0a7bc0` | Header, tombol utama, judul H1 |
| `--accent-orange` | `#f89c3f` | CTA button, highlight, aksen hangat |
| `--white` | `#ffffff` | Background utama, teks di atas biru |
| `--black-content` | `#1a1a1a` | Konten teks utama |
| `--gray-subtle` | `#f5f7fa` | Background card |
| `--gray-border` | `#e0e6ed` | Border elemen |
| `--error-red` | `#d32f2f` | Pesan error |
| `--success-green` | `#2e7d32` | Pesan sukses |
| `--warning-amber` | `#f57c00` | Peringatan ringan |

### 8.2 Typography

| Level | Font | Size | Weight | Warna |
|---|---|---|---|---|
| H1 | Poppins | 36px | Bold 700 | `#0a7bc0` |
| H2 | Poppins | 28px | SemiBold 600 | `#0a7bc0` atau `#f89c3f` |
| H3 | Poppins | 20px | SemiBold 600 | `#1a1a1a` |
| Body | Poppins | 14–16px | Regular 400 | `#1a1a1a` |
| Caption | Poppins | 12px | Medium 500 | `#666666` |
| KPI Value | Poppins | 28px | Bold 700 | Per konteks |
| Surat Content | Times New Roman | 12pt | Regular | Hitam |

### 8.3 Component Library

| Komponen | Spesifikasi |
|---|---|
| Button Primary | Bg `#0a7bc0`, putih, hover `#f89c3f`, radius 8px |
| Button Secondary | Transparan, border `#0a7bc0`, hover bg `#0a7bc0` |
| Button Danger | Bg `#d32f2f`, putih, hover lebih gelap |
| Button Download | Bg `#f89c3f`, putih, ikon download |
| Card KPI | Bg putih, border-top 4px berwarna, radius 12px, shadow |
| Card Info | Bg putih, border-left 4px `#0475bc`, shadow ringan |
| Alert Error | Bg `#ffebee`, border-left 4px `#d32f2f` |
| Alert Success | Bg `#e8f5e9`, border-left 4px `#2e7d32` |
| Toast | Bottom-right corner, auto-dismiss 3 detik |

### 8.4 Chart Theme (Plotly)

- Background transparan
- Gridlines abu-abu tipis `#f0f0f0`
- Color sequence: `#0475bc`, `#f89c3f`, `#0a7bc0`, `#66b2d6`, `#ffc07a`
- Tooltip: bg putih, border `#e0e6ed`, shadow ringan

---

## 9. NAVIGATION & USER FLOW

### 9.1 Global Navigation

```
Header (semua halaman setelah login):
┌─────────────────────────────────────────────────────────────┐
│ LongstayAutoMaker   [ Home | Surat Maker | Dashboard ]  [User]  [Logo]│
└─────────────────────────────────────────────────────────────┘
```

- Tab aktif di-highlight border-bottom `#f89c3f`
- Navigasi tidak reload halaman penuh
- Session state surat maker dan data dashboard persisten dalam sesi

### 9.2 Full User Flow

```
[Buka URL]
    │
    ▼
[LOGIN PAGE]
  ├─ Gagal → Error → Coba lagi
  └─ Berhasil ──────────────────────────────────────────────▶ [HOMEPAGE]
                                                                   │
                    ┌──────────────────────────────────────────────┤
                    ▼                                              ▼
            [SURAT MAKER]                              [DASHBOARD MONITORING]
                    │                                              │
       ┌────────────┴────────────┐                 ┌─────────────┼─────────────┐
       ▼                         ▼                 ▼             ▼             ▼
[Download Template]       [Upload Excel]      [Tabel Data]  [Filter]    [Chart &
     (.xlsx)                    │             Add/Edit/Del  LOP/Cons.   Visualisasi]
                         [Validasi Format]
                                │
                        [Preview Data]
                        [Preview List Surat]
                                │
                     [Input Nomor + Tgl Surat]
                                │
                        [Generate Surat]
                                │
                        [Download .docx / .zip]
```

---

## 10. TECHNICAL ARCHITECTURE

### 10.1 Stack Teknologi

| Layer | Teknologi | Alasan |
|---|---|---|
| Frontend + Backend | Python Streamlit | Sesuai permintaan, ideal internal tools |
| Excel Processing | `openpyxl`, `pandas` | Parse, validasi, kalkulasi |
| Document Generation | `python-docx` | Generate .docx surat |
| Terbilang | Custom function / `terbilang` library | Konversi angka ke Bahasa Indonesia |
| Visualisasi | `plotly` | Chart interaktif (boxplot, scatter, heatmap) |
| ZIP Output | `zipfile` | Bundling multi-.docx |
| Autentikasi | `st.session_state` + `secrets.toml` | Simple, cukup untuk internal |
| Custom CSS | `st.markdown` + CSS injection | Design system implementation |
| Data Persistence | `st.session_state` | In-memory, no database v2.0 |

### 10.2 Arsitektur Modul

```
longstay_automaker/
├── app.py                              # Entry point, routing
├── pages/
│   ├── 01_home.py                      # Homepage + timeline
│   ├── 02_surat_maker.py               # Upload + generate
│   └── 03_dashboard.py                 # Dashboard monitoring
├── core/
│   ├── auth.py                         # Session management
│   ├── excel_parser.py                 # Parse Excel surat maker
│   ├── letter_logic.py                 # Decision tree sequential
│   ├── letter_generator.py             # Build .docx
│   ├── terbilang.py                    # Angka → teks Bahasa Indonesia
│   ├── template_builder.py             # Build template Excel
│   ├── dashboard_data.py               # CRUD data monitoring
│   └── dashboard_charts.py             # Plotly chart functions
├── templates/
│   ├── kop_surat.png                   # Logo TPS
│   ├── excel_template_surat.xlsx       # Template surat maker
│   └── excel_template_monitoring.xlsx  # Template dashboard
├── .streamlit/
│   ├── config.toml                     # Theme, port
│   └── secrets.toml                    # Credentials (gitignored)
└── requirements.txt
```

---

## 11. DATA MODEL & VALIDATION

### 11.1 Surat Maker — Validasi Kolom

| Kolom | Tipe | Wajib | Validasi |
|---|---|---|---|
| Container Name | String | Ya | Alphanumeric uppercase, 11 char |
| Size | Integer | Ya | 20 / 40 / 45 |
| Status | String | Ya | FULL atau EMPTY |
| Type | String | Ya | DRY, OVR, atau RFR |
| Arrival Ts | DateTime | Ya | Format dd/mm/yyyy HH:MM |
| LOP | String | Ya | Tidak boleh kosong |
| Days | Integer | Ya | > 0 |
| Consignee Name | String | Ya | Tidak boleh kosong |
| Type Clearance | String | Ya | SPPB atau BC23 |
| Number | String | Ya | Tidak boleh kosong |
| Date | Date | Ya | Format dd/mm/yyyy |
| Semua tarif | Float | Tidak | ≥ 0 jika diisi; kosong = 0 |
| Letter + Date | String/Date | Tidak | Pair: jika Letter terisi, Date wajib terisi |

### 11.2 Dashboard — Validasi Input

| Kolom | Tipe | Wajib | Validasi |
|---|---|---|---|
| Container No | String | Ya | Unik dalam dataset |
| Size | Integer | Ya | 20 / 40 / 45 |
| Type | String | Ya | DRY / RFR / OVD |
| Stack Ts | DateTime | Ya | Format valid |
| Gate Out Ts | DateTime | Ya | Gate Out Ts > Stack Ts |
| LOP Name | String | Ya | Tidak boleh kosong |
| Kolom Letter | String/Date | Tidak | Pair validation |

---

## 12. BUSINESS RULES & LOGIC ENGINE

### 12.1 Sequential Decision Tree (PRINSIP UTAMA)

Setiap container hanya menghasilkan SATU surat berikutnya. Urutan wajib: SP I LOP → SP I Consignee → SP II LOP → SP II Consignee → SP III LOP → SP III Consignee. Tidak boleh loncat langkah.

### 12.2 Grouping Rules

- Satu surat LOP = semua container dari LOP yang sama dalam satu batch
- Satu surat Consignee = semua container dari Consignee yang sama dalam satu batch

### 12.3 Referensi Surat

SP II dan SP III wajib memuat nomor surat sebelumnya. Data diambil dari kolom Letter di Excel. Jika data kosong, sistem memberi peringatan.

### 12.4 Terbilang

- Dibulatkan ke Rupiah penuh sebelum konversi
- Diawali huruf kapital, diakhiri "Rupiah"
- Contoh: 35.700.600 → "Tiga Puluh Lima Juta Tujuh Ratus Ribu Enam Ratus Rupiah"

### 12.5 Dwell Days

- Dwell Days = Gate Out Ts − Stack Ts (hari, 1 desimal)
- Stack Ts dan Gate Out Ts dari Excel adalah serial number Excel → wajib dikonversi ke datetime

---

## 13. RISK ANALYSIS

| # | Risiko | Likelihood | Impact | Mitigasi |
|---|---|---|---|---|
| R1 | Format Excel tidak sesuai template | Tinggi | Tinggi | Validasi kolom ketat + error spesifik + link re-download |
| R2 | Terbilang salah untuk edge case | Sedang | Tinggi | Unit test: nol, ratusan miliar, desimal, angka bulat |
| R3 | Logika surat loncat step | Rendah | Sangat Tinggi | Decision tree terdokumentasi + 7 test case + preview konfirmasi |
| R4 | .docx tidak kompatibel Word lama | Sedang | Sedang | Test Word 2016, 2019, 365, LibreOffice |
| R5 | Dashboard lambat data > 500 baris | Sedang | Sedang | Pagination + `@st.cache_data` + lazy load chart |
| R6 | Data monitoring hilang saat refresh | Tinggi | Sedang | Warning user + tombol export sebelum tutup; v3.0 → SQLite local |
| R7 | Duplikasi Container No saat add | Sedang | Sedang | Validasi unik saat input, warning jika sudah ada |
| R8 | Styling Streamlit terbatas | Sedang | Rendah | Custom CSS + `st.components` untuk elemen khusus |

---

## 14. IMPLEMENTATION ROADMAP

### Phase 1 — MVP Core (3 minggu)

| Minggu | Deliverable |
|---|---|
| M1 | Setup project + Login + Homepage + Timeline visualization |
| M2 | Excel template builder + Upload + Parsing + Validasi + Decision tree |
| M3 | Letter generator SP I (LOP + Consignee) + Output .docx |

### Phase 2 — Full Surat Maker (+2 minggu)

| Minggu | Deliverable |
|---|---|
| M4 | SP II + SP III + referensi surat + terbilang |
| M5 | Lampiran otomatis (>5 container) + ZIP batch + UI polish |

### Phase 3 — Dashboard Monitoring (+3 minggu)

| Minggu | Deliverable |
|---|---|
| M6 | Data table + Add + Delete + Filter (LOP, Consignee, Bulan) |
| M7 | KPI cards + Boxplot + Bar chart LOP + Stacked bar bulan |
| M8 | Scatter plot + Donut chart + Heatmap + Export Excel + QA |

### Phase 4 — Polish & Deployment (+1 minggu)

- Cross-browser testing
- Performance tuning (caching, pagination)
- User acceptance testing dengan operator TPS
- Deployment ke environment produksi
- User guide singkat (1 halaman)

---

## 15. ACCEPTANCE CRITERIA

### AC-1: Login Page
- [ ] Kredensial benar → redirect Homepage
- [ ] Kredensial salah → pesan error tanpa akses halaman lain
- [ ] Password hidden default, toggle show/hide berfungsi
- [ ] Session aktif setelah refresh

### AC-2: Homepage
- [ ] Timeline 6 node dengan koneksi dan tooltip
- [ ] CTA navigasi ke Surat Maker
- [ ] Header menampilkan nama user
- [ ] Tidak dapat diakses tanpa login

### AC-3: Surat Maker — Upload & Validasi
- [ ] Template Excel berisi semua kolom + dropdown validasi + sheet instruksi
- [ ] File non-.xlsx/.xls ditolak dengan pesan error
- [ ] Kolom salah → error menyebut kolom mana
- [ ] Upload valid → preview tabel data muncul

### AC-4: Logic Engine (7 Skenario Sequential)
- [ ] Skenario 1: Semua kosong → SP I LOP
- [ ] Skenario 2: SP I LOP ada → SP I Consignee
- [ ] Skenario 3: SP I LOP + Consignee ada → SP II LOP
- [ ] Skenario 4: SP I + SP II LOP ada → SP II Consignee
- [ ] Skenario 5: SP I + SP II semua ada → SP III LOP
- [ ] Skenario 6: SP I + SP II + SP III LOP ada → SP III Consignee
- [ ] Skenario 7: Semua ada → Complete, tidak ada surat
- [ ] Grouping LOP → satu surat per LOP unik
- [ ] Grouping Consignee → satu surat per Consignee unik

### AC-5: Generate Dokumen
- [ ] .docx bisa dibuka di Word dan LibreOffice
- [ ] Tabel data container terisi sesuai Excel
- [ ] Penumpukan = CMI.1+CMI.2+CMII.1+CMII.2+CMII.3
- [ ] Total dan Terbilang akurat
- [ ] ≤ 5 container → tabel tarif inline
- [ ] > 5 container → tabel tarif di Lampiran
- [ ] SP II/III memuat referensi surat sebelumnya
- [ ] Nama file sesuai konvensi

### AC-6: Dashboard — Data Management
- [ ] Form tambah data berfungsi, data tampil di tabel
- [ ] Inline edit tersimpan dengan benar
- [ ] Hapus menampilkan konfirmasi dan menghapus dari tabel
- [ ] Filter LOP + Consignee + Bulan bekerja kumulatif
- [ ] Reset filter mengembalikan semua data
- [ ] Counter "X dari Y data" akurat

### AC-7: Dashboard — Visualisasi
- [ ] KPI cards menampilkan nilai benar dan update saat filter berubah
- [ ] Boxplot menampilkan distribusi Dwell Days per LOP dengan outlier
- [ ] Bar chart LOP menampilkan hitungan benar, sorted descending
- [ ] Stacked bar bulan menampilkan tren dengan breakdown tipe
- [ ] Scatter plot tooltip: Container No + Dwell Days
- [ ] Donut chart distribusi level surat
- [ ] Semua chart update saat filter berubah

---

## 16. APPENDIX

### A. Daftar Kode Tarif Lengkap

| Kode | Nama Lengkap | Catatan |
|---|---|---|
| BK1 | Behandle Karantina 1 | — |
| BK2 | Behandle Karantina 2 | — |
| CMI.1 | Masa Penumpukan Hari Ke-1 | Digabung → Penumpukan |
| CMI.2 | Masa Penumpukan Hari Ke-2 | Digabung → Penumpukan |
| CMII.1 | Masa Penumpukan Hari Ke-3 | Digabung → Penumpukan |
| CMII.2 | Masa Penumpukan Hari Ke-4 | Digabung → Penumpukan |
| CMII.3 | Masa Penumpukan Hari Ke-5 dst | Digabung → Penumpukan |
| CMD | Denda Penumpukan | — |
| GE1 | Gerakan Ekstra 1 | — |
| GEE | Gerakan Ekstra Ekspor | — |
| LIS | Supply Listrik | — |
| LOF | Lift Off | — |
| LON | Lift On | — |
| MOB | Monitoring On Board | — |
| MON | Monitoring Reefer | — |
| PAS | Pas Pelabuhan | — |
| RCO | Receiving Cost | — |
| STR | Stripping | — |
| STU | Stuffing | — |
| WGS | Weighting Surcharge | — |
| VGM | VGM | — |
| **Penumpukan** | **CMI.1+CMI.2+CMII.1+CMII.2+CMII.3** | Kolom kalkulasi otomatis |
| **Total** | **Semua tarif + Penumpukan** | Kolom kalkulasi otomatis |

### B. Konvensi Nama File Output

```
SP1_LOP_OceanNetworkExpress_Maret2026.docx
SP1_Consignee_PALIndonesia_Maret2026.docx
SP2_LOP_SamuderaIndonesia_April2026.docx
SP2_Consignee_CantaraMitra_April2026.docx
SP3_LOP_MSC_Mei2026.docx
Batch_SuratPeringatan_Maret2026.zip  ← lebih dari 1 surat
```

### C. Catatan Data Sheet "Realisasi Gate Out"

Berdasarkan file Excel yang diupload:
- Stack Ts dan Gate Out Ts tersimpan sebagai Excel serial number → sistem wajib konversi ke datetime
- LOP Name berupa kode singkat (ASL, ONE, WHL, MAE, MSC, dll) — dapat di-mapping ke nama lengkap untuk tampilan
- Dwell Days pada sampel data berkisar dari ~34 hari hingga >1.994 hari (outlier ekstrim) — boxplot akan sangat informatif
- Beberapa container memiliki riwayat surat parsial; mayoritas hanya SP I

### D. Glosarium

| Istilah | Definisi |
|---|---|
| Longstay | Container melewati batas waktu penumpukan normal di yard TPS |
| LOP | Line Operator / Principal — perusahaan agen pelayaran pemilik kapal/slot |
| Consignee | Penerima barang (importir) |
| Stack Ts | Timestamp pertama container ditumpuk di yard TPS |
| Gate Out Ts | Timestamp container keluar (diambil) dari yard TPS |
| Dwell Days | Durasi = Gate Out Ts − Stack Ts (dalam hari) |
| Petikemas | Istilah formal Bahasa Indonesia untuk container |
| SPPB | Surat Persetujuan Pengeluaran Barang (clearance bea cukai impor) |
| BC23 | Dokumen pengeluaran barang dari kawasan pabean |
| PLP | Pemindahan Lokasi Penimbunan |
| BCF15 | Dokumen pita bea cukai |
| SPJM | Surat Perintah Jalur Merah |
| TPS | PT Terminal Petikemas Surabaya |

### E. Changelog

| Versi | Tanggal | Perubahan Utama |
|---|---|---|
| v1.0 | Mei 2026 | Dokumen awal: Login + Homepage + Surat Maker |
| v2.0 | Mei 2026 | (1) Koreksi decision tree menjadi sequential LOP-first 7 skenario; (2) Penambahan Dashboard Monitoring Page (Section 6.4) dengan data schema aktual dari file Excel, 6 chart analitik, CRUD data, filter, KPI cards; (3) Update Risk Analysis; (4) Update Roadmap; (5) Update Acceptance Criteria |

---

*Dokumen ini adalah living document dan akan diperbarui mengikuti hasil diskusi tim developer, designer, dan stakeholder bisnis TPS.*

---

**End of Document — PRD LongstayAutoMaker v2.0**
*Disiapkan untuk keperluan perencanaan pengembangan internal PT Terminal Petikemas Surabaya*