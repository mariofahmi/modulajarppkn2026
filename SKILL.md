---
name: modul-ajar-unirow
description: Menyusun, memperluas, memvalidasi, dan memformat Modul Ajar (Bahan Ajar OBE) resmi Universitas PGRI Ronggolawe (UNIROW) Tuban berbasis dokumen RPS kurikulum OBE 2026 dalam format Word (.docx) siap cetak dengan cover biru elegan, 14 Kegiatan Belajar mendalam, integrasi riset jurnal Scopus/SINTA, LKM Case Method 4 langkah, Glosarium, Daftar Pustaka, serta Lembar Pengesahan ber-TTD resmi Kaprodi dan UJM. Gunakan setiap kali pengguna mengetik '/modul-ajar', '/modulajar', menyebut "modul ajar", "bahan ajar dari RPS", "buatkan modul ajar", atau melampirkan file RPS dan meminta modul ajar.
---

# Skill Modul Ajar UNIROW OBE 2026

Skill resmi untuk menyusun dan menghasilkan dokumen **Modul Ajar (Bahan Ajar Perkuliahan)** berbasis dokumen **Rencana Pembelajaran Semester (RPS)** kurikulum **OBE 2026** di lingkungan **Universitas PGRI Ronggolawe (UNIROW) Tuban**.

---

## 🎯 Standar Mutu & Anatomi Modul Ajar OBE 2026

Setiap Modul Ajar yang dihasilkan **WAJIB** memenuhi anatomi baku berikut:
1. **Sampul Depan (Cover A4 Full-Bleed Biru Tenang)**:
   - Palet biru akademik tenang (`#122B52` Navy Deep, `#25538C` Royal Blue, `#76AEE0` Sky Accent).
   - Memuat logo UNIROW, nama mata kuliah, kode MK, bobot SKS & semester, nama dosen pengembang/pengampu, Program Studi, Fakultas, dan tahun Kurikulum OBE 2026.
2. **Bagian Awal — Identitas Mata Kuliah & Peta Pembelajaran OBE**:
   - Tabel Identitas Resmi (9 baris × 2 kolom): Nama MK/Kode, Rumpun/Bobot/Semester, Prodi/Fakultas, Pengembang RPS & Modul, Koordinator RMK/UJM (`Dwi Wahyu Kartikasari, M.Pd.`), Ketua Prodi (`Mario Fahmi Syahrial, M.Pd.`), Mata Kuliah Prasyarat.
   - Deskripsi Singkat Mata Kuliah, Pemetaan CPL Prodi & CPMK Utama, serta Pedoman Penilaian Resmi UNIROW: `NA = (1P + 2TGS + 3UTS + 4UAS) / 10`.
3. **Bagian Inti — 14 Kegiatan Belajar (Minggu 1–7 & Minggu 9–15)**:
   Setiap Kegiatan Belajar memuat:
   - **Tabel Spesifikasi RPS OBE**: Sub-CPMK berlabel Taksonomi Bloom, Indikator Ketercapaian, Metode & Alokasi Waktu SN-Dikti, serta Bobot Penilaian & Pustaka.
   - **A. Pendahuluan dan Tujuan Pembelajaran**
   - **B. Uraian Materi Pembelajaran** (mendalam, komunikatif, dialogis/*self-instructional*, minimal 3 sub-pokok bahasan)
   - **C. Integrasi Riset & Kajian Jurnal Terkini** (rujukan artikel jurnal terindeks Scopus/SINTA 5–10 tahun terakhir)
   - **D. Studi Kasus Mendalam (*Case Method*) & Lembar Kerja Mahasiswa (LKM)** (4 langkah terstruktur: Identifikasi Masalah, Analisis Teoretis/Regulatif, Perumusan Solusi, Refleksi & Aksi)
   - **E. Rangkuman Materi**
   - **F. Latihan dan Evaluasi Mandiri (HOTS — C4 s.d. C6)**
4. **Evaluasi Semester**:
   - Kisi-kisi & panduan **UTS (Minggu ke-8)** dan **UAS (Minggu ke-16)**.
5. **Bagian Penutup**:
   - **Glosarium Istilah Kunci**
   - **Daftar Pustaka** (A. Pustaka Utama, B. Pustaka Pendukung sesuai RPS, C. Jurnal Ilmiah Terindeks Scopus & SINTA)
   - **Lembar Pengesahan Modul Ajar** dilengkapi gambar tanda tangan resmi Kaprodi dan UJM/Koordinator RMK.

---

## ⚙️ Cara Eksekusi Generator

### 1. Dari File RPS (`.docx`) Secara Langsung
Jalankan script generator resmi:
```powershell
py ".agents\skills\modul-ajar-unirow\scripts\build_modul_ajar.py" "<path_ke_file_rps.docx>" -o "<path_output_modul.docx>"
```

### 2. Dari Berkas Spesifikasi JSON (`--json`)
Jika AI telah menyusun konten mendalam (12.000+ kata, kajian jurnal khusus, dan studi kasus spesifik per pertemuan) dalam format JSON:
```powershell
py ".agents\skills\modul-ajar-unirow\scripts\build_modul_ajar.py" --json "<path_modul_data.json>" -o "<path_output_modul.docx>"
```

---

## 📋 Aturan Penting Penyelarasan
- **Sinkronisasi Dosen Pengampu**: Nama Pengembang RPS & Modul wajib diselaraskan dengan data resmi RPS / `DATA DOSEN MENGAJAR GANJIL dan GENAP.xlsx` (6 DTPS PPKn UNIROW atau `Tim Pengampu Mata Kuliah`).
- **Tipografi & Tata Letak**: A4 Portrait, font **Cambria** (Body 10.5 pt, Heading 1 biru navy `#122B52`, Heading 2 `#25538C`), tabel berbingkai rapi `#CBD5E1`, header baris berwarna navy/biru muda.
- **Tanda Tangan Resmi**: Jangan pernah menghapus gambar tanda tangan (`ttd_mario_fahmi.png`, `ttd_dwi_wahyu.png`) pada Lembar Pengesahan.

---

**Karya: Mario Fahmi Syahrial**
