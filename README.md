# Otomatisasi Konversi Soal PDF / Markdown ke Format Excel RuangNalar

Aplikasi web lokal (**Streamlit**) dan skrip **CLI Python** untuk mengonversi dokumen bank soal CPNS/SKD (**TIU, TWK, dan TKP**) dari format **Markdown (`.md`)**, **Teks (`.txt`)**, maupun **PDF (`.pdf`)** menjadi file Excel (`.xlsx`) **18 kolom** yang siap pakai untuk fitur *Bulk Import* **RuangNalar**.

Mendukung **Gemini AI (`gemini-4-hydrogen`)** via API Key serta **Offline Smart Parser** ringan tanpa API key.

---

## Fitur Utama

### 1. Dukungan 3 Jenis Paket Soal SKD (TIU, TWK, TKP)
Pilih jenis paket soal di awal, lalu seluruh pengaturan otomatis menyesuaikan:
- **TIU (Tes Intelegensia Umum)**: Analogi Verbal, Penalaran Logis (Silogisme), Penalaran Analitis, Deret Angka, Hitung Cepat, Perbandingan Kuantitatif, Soal Cerita Numerik, serta penandaan otomatis `[GAMBAR FIGURAL - PERLU UPLOAD GAMBAR]` untuk soal figural.
- **TWK (Tes Wawasan Kebangsaan)**: Nasionalisme, Integritas, Bela Negara, Pilar Negara (Pancasila, UUD 1945, Bhinneka Tunggal Ika, NKRI), dan Bahasa Negara.
- **TKP (Tes Karakteristik Pribadi)**: Pelayanan Publik, Jejaring Kerja, Sosial Budaya, TIK, Profesionalisme, dan Anti Radikalisme — otomatis memilih opsi **skor 5** sebagai `correct_answer` sambil mempertahankan rincian bobot skor 1–5 di kolom `explanation`.

### 2. Input Fleksibel: Markdown (`.md`), Teks (`.txt`), dan PDF (`.pdf`)
- **Upload langsung `.md`, `.txt`, atau `.pdf`** maupun **Paste / Edit Markdown langsung** di browser.
- **Ekstrak PDF → Draft Markdown (`.md`)**: konversi PDF menjadi draft `.md` dulu agar bisa diperiksa/dirapikan sebelum diekstrak ke Excel.
- **Normalisasi Markdown otomatis**: mendukung hasil konversi dari berbagai tool PDF-to-Markdown (Marker, Docling, Pandoc, MinerU, maupun manual), termasuk heading soal (`### Soal 1`, `## No. 1`), karakter ter-escape (`1\.`, `A\.`), opsi bullet (`- **A.** ...`), blockquote (`> Pembahasan:`), serta tabel Markdown kunci jawaban & skor TKP.
- Dilengkapi **Contoh Template `.md`** siap unduh untuk masing-masing jenis soal (TIU, TWK, TKP).

### 3. Dua Mode Ekstraksi Ringan
1. **Gemini AI Online (Pakai API Key — Default)**
   - Menggunakan model **`gemini-4-hydrogen`** dengan dukungan input `.md`/`.txt` maupun `.pdf` multimodal.
   - Dilengkapi **auto-retry** otomatis saat terjadi lonjakan trafik `503 UNAVAILABLE` / `429`.
2. **Offline Smart Parser (Tanpa API Key)**
   - Ringan, 100% offline tanpa memakai RAM besar.
   - Mendeteksi otomatis tata letak **pembahasan di bagian belakang**, **kunci jawaban di akhir dokumen**, maupun **pembahasan inline di bawah tiap soal**.
   - Menangani daftar pernyataan bernomor di dalam soal (`1) 2) 3)`), penggabungan wacana pengantar (`soal nomor X-Y`), dan klasifikasi topik otomatis berbasis kata kunci.

### 4. Lengkapi Pembahasan Otomatis dengan Gemini AI
- Jika file soal hanya memiliki soal dan kunci jawaban (kolom `explanation` kosong/placeholder), tersedia fitur **✨ Lengkapi Pembahasan Otomatis** langsung di halaman preview menggunakan **Gemini API Key** secara bertahap (*batch* 5 soal dengan *progress bar*).

### 5. Template Excel 18 Kolom & Penamaan File Otomatis
- Output langsung mengikuti skema **18 kolom RuangNalar** pada sheet `TEMPLATE_KOSONG`:
  `topic`, `difficulty`, `question_text`, `option_a`–`option_e`, `correct_answer`, `explanation`, `source`, serta `question_image`, `option_a_image`–`option_e_image`, `explanation_image`.
- Tidak perlu upload template setiap kali pakai: otomatis menggunakan **template bawaan 18 kolom** (lengkap dengan styling header & dropdown *Data Validation* `EASY/MEDIUM/HARD` dan `A–E`), atau memuat template resmi RuangNalar yang disimpan sekali di sidebar (`Pengaturan Template Excel`).
- Nama file hasil otomatis menyertakan jenis ujian dan nama file sumber (contoh: `TIU-Latihan_Paket_1.xlsx`).
- Dilengkapi **Interactive Data Editor** untuk meninjau dan mengedit tabel langsung sebelum mengunduh `.xlsx`.

### 6. Simpan API Key Permanen (`.env`) & Chat AI (Gemini)
- **Simpan API Key sekali saja** di sidebar (**💾 Simpan Key**) ke file `.env` lokal (`chmod 600`) yang otomatis diabaikan oleh `.gitignore` sehingga aman dan tidak ikut ter-push ke GitHub.
- **Menu `💬 Chat AI (Gemini)`**: percakapan multi-turn dengan `gemini-4-hydrogen` untuk tanya jawab materi, cek ulang kunci/pembahasan dari tabel hasil konversi, atau minta dibuatkan soal format Markdown lalu mengirimnya langsung ke editor konverter dalam 1 klik.

---

## Struktur Proyek

```text
.
├── app.py               # Aplikasi web utama (Streamlit)
├── cli_converter.py     # Skrip CLI konversi PDF → Excel via Gemini API
├── requirements.txt     # Daftar dependensi Python
├── .gitignore           # Pengecualian file lokal/venv
└── README.md            # Dokumentasi proyek
```

---

## Instalasi & Cara Menjalankan

### 1. Clone & Siapkan Environment
```bash
git clone https://github.com/WaLMaN-s/Otomatisasi-Konversi-Soal-PDF-Markdown-ke-Format-Excel-RuangNalar.git
cd Otomatisasi-Konversi-Soal-PDF-Markdown-ke-Format-Excel-RuangNalar

python3 -m venv venv
source venv/bin/activate      # Windows: venv\Scripts\activate
pip install -r requirements.txt
```

### 2. Jalankan Aplikasi Web (Streamlit)
```bash
streamlit run app.py
```

### 3. Alur Penggunaan yang Disarankan
1. Pilih **Jenis Paket Soal** di sidebar (`TIU`, `TWK`, atau `TKP`).
2. Pilih **Mode Ekstraksi** (`Gemini AI Online` dengan API Key, atau `Offline Smart Parser` tanpa API Key).
3. Unggah file `.md` / `.txt` / `.pdf` (atau tempel langsung di tab *Paste / Edit Markdown*).
4. Klik **Proses & Konversi Soal**.
5. Jika ada pembahasan yang masih kosong, klik **✨ Lengkapi Pembahasan Otomatis** menggunakan Gemini API Key.
6. Tinjau/edit hasil pada tabel preview, lalu klik **📥 Download `<JENIS>-<namafile>.xlsx`**.

### 4. Penggunaan Mode CLI (Opsional)
```bash
export GEMINI_API_KEY="api_key_anda"
python cli_converter.py \
  --pdf "Soal_Latihan_TIU.pdf" \
  --template "Template_RuangNalar.xlsx" \
  --out "TIU-Soal_Latihan_TIU.xlsx" \
  --source "Latihan Soal HOTS TIU" \
  --difficulty "MEDIUM"
```
