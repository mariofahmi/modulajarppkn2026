# Referensi Struktur Baku Modul Ajar OBE 2026 UNIROW Tuban

Dokumen ini menjadi acuan teknis anatomi dan skema JSON untuk `scripts/build_modul_ajar.py`.

## 1. Palet Warna Resmi (Cover & Tipografi Biru Tenang)
- **Navy Primary**: `#122B52` (Cover latar utama, Heading 1, Header Tabel)
- **Royal Blue Secondary**: `#25538C` (Aksen cover, Heading 2, Border kotak kajian jurnal)
- **Sky Blue Accent**: `#76AEE0` (Garis aksen cover, label semester/kode)
- **Tint Background**: `#EFF6FF` (Shading kotak Kajian Jurnal & Studi Kasus)
- **Neutral Border**: `#CBD5E1` (Garis tabel single-line 0.5 pt)

## 2. Skema JSON Input (`--json`)
```json
{
  "nama_mk": "Pancasila",
  "kode_mk": "UNV1108",
  "rumpun": "Mata Kuliah Wajib Universitas (MKWU)",
  "sks": "2 SKS (Teori)",
  "semester": "Semester I",
  "prodi": "S1 Pendidikan Pancasila dan Kewarganegaraan",
  "fakultas": "FKIP UNIROW Tuban",
  "pengembang": "Tim Pengampu Mata Kuliah",
  "koordinator": "Dwi Wahyu Kartikasari, M.Pd.",
  "kaprodi": "Mario Fahmi Syahrial, M.Pd. (NIDN: 0725068902)",
  "prasyarat": "Tidak ada",
  "deskripsi": "...",
  "cpl": "...",
  "cpmk": "...",
  "kegiatan_belajar": [
    {
      "kb_no": 1,
      "minggu": 1,
      "judul": "HAKIKAT DAN FUNGSI PANCASILA",
      "sub_cpmk": "Sub-CPMK 1 [C2, A2]: ...",
      "indikator": "...",
      "metode_waktu": "...",
      "bobot_pustaka": "Bobot: 3% | ...",
      "pendahuluan": "...",
      "materi": [
        {"subjudul": "1. ...", "isi": ["Paragraf 1...", "Paragraf 2..."]}
      ],
      "kajian_jurnal": {"judul": "...", "ringkasan": "..."},
      "studi_kasus": {"judul": "...", "narasi": "...", "langkah_lkm": ["Langkah 1...", "Langkah 2...", "Langkah 3...", "Langkah 4..."]},
      "rangkuman": ["Poin 1", "Poin 2"],
      "latihan": ["Soal 1", "Soal 2", "Soal 3"]
    }
  ],
  "glosarium": [{"istilah": "...", "definisi": "..."}],
  "pustaka_utama": ["..."],
  "pustaka_pendukung": ["..."],
  "pustaka_jurnal": ["..."]
}
```
