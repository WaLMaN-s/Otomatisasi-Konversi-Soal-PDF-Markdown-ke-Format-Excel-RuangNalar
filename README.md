# Otomatisasi Konversi Soal PDF / Markdown ke Format Excel RuangNalar

Aplikasi web lokal (**Streamlit**) dan skrip **CLI Python** untuk mengonversi dokumen bank soal CPNS/SKD (**TIU, TWK, dan TKP**) dari format **Markdown (`.md`)**, **Teks (`.txt`)**, maupun **PDF (`.pdf`)** menjadi file Excel (`.xlsx`) **18 kolom** yang siap pakai untuk fitur *Bulk Import* **RuangNalar**.

Dirancang agar dapat bekerja **100% offline tanpa API key maupun koneksi internet**, sekaligus menyediakan dukungan opsional **AI Lokal (Ollama)** dan **Gemini AI Online** (dengan auto-retry & auto-fallback) untuk pembuatan pembahasan otomatis maupun pembacaan dokumen kompleks.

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

### 3. Tiga Mode Ekstraksi (Offline-First)
1. **Offline Smart Parser (Default — 100% Offline & Tanpa API Key)**
   - Mendeteksi otomatis tata letak **pembahasan di bagian belakang** maupun **pembahasan inline di bawah tiap soal**.
   - Mendeteksi berbagai format **kunci jawaban di akhir dokumen** (`KUNCI JAWABAN`, `KUNCI`, `JAWABAN`, `PEMBOBOTAN SKOR`, tabel Markdown, maupun daftar kunci tanpa judul).
   - Menangani daftar pernyataan bernomor di dalam soal (`1) 2) 3)`), penggabungan wacana pengantar (`soal nomor X-Y`), dan klasifikasi topik otomatis berbasis kata kunci.
2. **Offline AI Lokal via Ollama (100% Offline)**
   - Menggunakan model AI lokal (misal `qwen2.5:7b`, `gemma3:4b`, `llama3.1:8b`) lewat server Ollama lokal dengan tombol deteksi model otomatis.
3. **Gemini AI Online (Cloud + Auto-Fallback)**
   - Mendukung input `.md`/`.txt` (lebih cepat & hemat token) maupun `.pdf` multimodal.
   - Dilengkapi **auto-retry & auto-fallback** antar model (`gemini-2.5-flash` / `gemini-3.8-flash` / `gemini-2.5-pro`) jika terjadi error `503 UNAVAILABLE` / `429`.

### 4. Lengkapi Pembahasan Otomatis dengan AI
- Jika file soal hanya memiliki soal dan kunci jawaban (kolom `explanation` kosong/placeholder), tersedia fitur **✨ Lengkapi Pembahasan Otomatis** langsung di halaman preview.
- Dapat dijalankan menggunakan **Ollama (Offline)** maupun **Gemini (Online)** secara bertahap (*batch* dengan *progress bar*), khusus untuk soal yang pembahasannya masih kosong.

### 5. Template Excel 18 Kolom RuangNalar Otomatis (Tanpa Upload Berulang)
- Output langsung mengikuti skema **18 kolom RuangNalar** pada sheet `TEMPLATE_KOSONG`:
  `topic`, `difficulty`, `question_text`, `option_a`–`option_e`, `correct_answer`, `explanation`, `source`, serta `question_image`, `option_a_image`–`option_e_image`, `explanation_image`.
- Tidak perlu upload template setiap kali pakai: otomatis menggunakan **template bawaan 18 kolom** (lengkap dengan styling header & dropdown *Data Validation* `EASY/MEDIUM/HARD` dan `A–E`), atau otomatis memuat template resmi RuangNalar yang disimpan sekali di sidebar (`Pengaturan Template Excel`) / diletakkan di folder proyek.
- Dilengkapi **Interactive Data Editor** untuk meninjau dan mengedit tabel langsung sebelum mengunduh `.xlsx`.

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
2. Pilih **Mode Ekstraksi** (`Offline Smart Parser`, `Ollama Lokal`, atau `Gemini AI Online`).
3. Unggah file `.md` / `.txt` / `.pdf` (atau tempel langsung di tab *Paste / Edit Markdown*).
4. Klik **Proses & Konversi Soal**.
5. Jika ada pembahasan yang masih kosong, klik **✨ Lengkapi Pembahasan Otomatis** (bisa offline pakai Ollama atau online pakai Gemini).
6. Tinjau/edit hasil pada tabel preview, lalu klik **📥 Download File Excel RuangNalar (.xlsx)**.

### 4. Penggunaan Mode CLI (Opsional)
```bash
export GEMINI_API_KEY="api_key_anda"
python cli_converter.py \
  --pdf "Soal_Latihan_TIU.pdf" \
  --template "Template_RuangNalar.xlsx" \
  --out "Hasil_TIU_RuangNalar.xlsx" \
  --source "Latihan Soal HOTS TIU" \
  --difficulty "MEDIUM"
```

---

## Persyaratan Opsional untuk AI Lokal (Ollama)
Jika ingin memakai mode **Offline AI Lokal** atau fitur generate pembahasan tanpa internet:
```bash
ollama pull qwen2.5:7b
ollama serve
```
Lalu pilih **Offline AI Lokal (Ollama)** di sidebar aplikasi dan klik **🔄 Deteksi Model Ollama Lokal**.
