import streamlit as st
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from copy import copy
import json
import re
import io
import os
import time
from pypdf import PdfReader

st.set_page_config(page_title="PDF / Markdown Soal → Excel RuangNalar", page_icon="📄", layout="wide")

COLUMNS = [
    'topic', 'difficulty', 'question_text',
    'option_a', 'option_b', 'option_c', 'option_d', 'option_e',
    'correct_answer', 'explanation', 'source',
    'question_image', 'option_a_image', 'option_b_image',
    'option_c_image', 'option_d_image', 'option_e_image', 'explanation_image'
]

GEMINI_MODELS = ["gemini-4-hydrogen"]
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SAVED_TEMPLATE_PATH = os.path.join(BASE_DIR, "templates", "template_ruangnalar.xlsx")
ENV_FILE_PATH = os.path.join(BASE_DIR, ".env")


def load_saved_api_key():
    """Muat GEMINI_API_KEY dari file .env lokal (prioritas) atau environment variable."""
    if os.path.isfile(ENV_FILE_PATH):
        try:
            with open(ENV_FILE_PATH, "r", encoding="utf-8") as f:
                for line in f:
                    stripped = line.strip()
                    if not stripped or stripped.startswith("#") or "=" not in stripped:
                        continue
                    k, v = stripped.split("=", 1)
                    if k.strip() == "GEMINI_API_KEY":
                        val = v.strip().strip('"').strip("'")
                        if val:
                            return val
        except OSError:
            pass
    return os.getenv("GEMINI_API_KEY", "").strip()


def has_saved_env_api_key():
    if not os.path.isfile(ENV_FILE_PATH):
        return False
    try:
        with open(ENV_FILE_PATH, "r", encoding="utf-8") as f:
            for line in f:
                stripped = line.strip()
                if stripped.startswith("GEMINI_API_KEY="):
                    val = stripped.split("=", 1)[1].strip().strip('"').strip("'")
                    if val:
                        return True
    except OSError:
        return False
    return False


def save_api_key_to_env(api_key_value):
    """Simpan GEMINI_API_KEY permanen ke file .env (sudah masuk .gitignore)."""
    clean_key = api_key_value.strip()
    lines = []
    found = False
    if os.path.isfile(ENV_FILE_PATH):
        with open(ENV_FILE_PATH, "r", encoding="utf-8") as f:
            for line in f:
                if line.strip().startswith("GEMINI_API_KEY="):
                    lines.append(f'GEMINI_API_KEY="{clean_key}"\n')
                    found = True
                else:
                    lines.append(line)
    if not found:
        if lines and not lines[-1].endswith("\n"):
            lines[-1] += "\n"
        lines.append(f'GEMINI_API_KEY="{clean_key}"\n')

    with open(ENV_FILE_PATH, "w", encoding="utf-8") as f:
        f.writelines(lines)
    try:
        os.chmod(ENV_FILE_PATH, 0o600)
    except OSError:
        pass
    os.environ["GEMINI_API_KEY"] = clean_key


def delete_saved_api_key():
    """Hapus GEMINI_API_KEY dari file .env lokal."""
    if os.path.isfile(ENV_FILE_PATH):
        with open(ENV_FILE_PATH, "r", encoding="utf-8") as f:
            kept = [ln for ln in f if not ln.strip().startswith("GEMINI_API_KEY=")]
        if kept:
            with open(ENV_FILE_PATH, "w", encoding="utf-8") as f:
                f.writelines(kept)
        else:
            os.remove(ENV_FILE_PATH)
    os.environ.pop("GEMINI_API_KEY", None)


def load_default_template():
    """Otomatis muat template .xlsx tersimpan/lokal jika ada; jika tidak, gunakan template bawaan 18 kolom."""
    if os.path.isfile(SAVED_TEMPLATE_PATH):
        with open(SAVED_TEMPLATE_PATH, "rb") as f:
            return f.read(), "template_ruangnalar.xlsx (tersimpan permanen)"

    for fname in sorted(os.listdir(BASE_DIR)):
        low = fname.lower()
        if low.endswith(".xlsx") and not fname.startswith("~$") and not low.startswith(("hasil_", "soal_import_")):
            fpath = os.path.join(BASE_DIR, fname)
            if os.path.isfile(fpath):
                with open(fpath, "rb") as f:
                    return f.read(), f"{fname} (otomatis dari folder proyek)"

    return None, "Bawaan RuangNalar (18 Kolom + Validasi Otomatis)"


def save_default_template(file_bytes):
    os.makedirs(os.path.dirname(SAVED_TEMPLATE_PATH), exist_ok=True)
    with open(SAVED_TEMPLATE_PATH, "wb") as f:
        f.write(file_bytes)


def delete_saved_template():
    if os.path.isfile(SAVED_TEMPLATE_PATH):
        os.remove(SAVED_TEMPLATE_PATH)


def build_output_filename(exam_type, source_filename=None, ext="xlsx"):
    """Buat nama file output dengan format '<JENIS>-<namafile>.<ext>' (misal: TIU-namafilepdf.xlsx)."""
    ext = ext.lstrip(".")
    if source_filename:
        stem = os.path.splitext(os.path.basename(str(source_filename)))[0].strip()
        stem = re.sub(r'[\\/:*?"<>|]+', '_', stem).strip(" .")
        if stem:
            # Hindari duplikasi prefix seperti TIU-TIU-...
            if re.match(rf'^{re.escape(exam_type)}[\s_\-]+', stem, re.IGNORECASE):
                return f"{stem}.{ext}"
            return f"{exam_type}-{stem}.{ext}"
    if ext == "xlsx":
        return EXAM_PROFILES[exam_type]["default_filename"]
    return f"{exam_type}-Draft_Soal.{ext}"

EXAM_PROFILES = {
    "TIU": {
        "label": "TIU (Tes Intelegensia Umum)",
        "default_source": "Latihan Soal HOTS TIU",
        "default_filename": "Soal_Import_TIU_RuangNalar.xlsx",
        "default_topic": "Penalaran Umum",
        "description": "Analogi verbal, silogisme, penalaran analitis, deret angka, hitung cepat, soal cerita numerik, dan figural.",
        "topics": [
            "Analogi Verbal",
            "Penalaran Logis (Silogisme)",
            "Penalaran Analitis",
            "Deret Angka",
            "Hitung Cepat",
            "Perbandingan Kuantitatif",
            "Soal Cerita Numerik",
            "Figural",
        ],
        "prompt_notes": (
            "Ini adalah paket soal TIU (Tes Intelegensia Umum). "
            "Jika ada soal gambar/figural yang tidak bisa direpresentasikan teks sepenuhnya, beri tanda "
            "`[GAMBAR FIGURAL - PERLU UPLOAD GAMBAR]` pada `question_text`. "
            "Pilih `topic` yang paling relevan dari: Analogi Verbal, Penalaran Logis (Silogisme), "
            "Penalaran Analitis, Deret Angka, Hitung Cepat, Perbandingan Kuantitatif, Soal Cerita Numerik, atau Figural."
        ),
        "topic_keywords": {
            "Figural": [
                "gambar", "figural", "pola gambar", "rotasi", "pencerminan", "cermin",
                "kubus", "jaring-jaring", "bayangan", "lipatan", "diagram venn", "bangun datar"
            ],
            "Analogi Verbal": [
                "analogi", "hubungan kata", "padanan kata", "sinonim", "antonim",
                " : ", "berhubungan dengan", "sepadan dengan"
            ],
            "Penalaran Logis (Silogisme)": [
                "semua ", "sebagian ", "beberapa ", "silogisme", "kesimpulan",
                "simpulan yang tepat", "premis", "tidak ada ", "jika ", " maka "
            ],
            "Penalaran Analitis": [
                "urutan", "meja bundar", "duduk", "bersebelahan", "jadwal",
                "lebih tinggi dari", "lebih cepat dari", "antrean", "posisi", "berdekatan"
            ],
            "Deret Angka": [
                "deret", "barisan", "pola bilangan", "angka selanjutnya",
                "bilangan berikutnya", "seri angka", "seri huruf", "huruf selanjutnya"
            ],
            "Perbandingan Kuantitatif": [
                "hubungan x dan y", "nilai x", "nilai y", "kuantitas p", "kuantitas q",
                "x > y", "x < y", "p > q", "p < q", "hubungan antara p dan q"
            ],
            "Soal Cerita Numerik": [
                "kecepatan", "jarak", "waktu tempuh", "pekerja", "hari selesai",
                "diskon", "untung", "rugi", "bunga", "perbandingan umur",
                "rata-rata", "peluang", "km/jam", "liter"
            ],
            "Hitung Cepat": [
                "hasil dari", "nilai dari", "pecahan", "desimal", "akar",
                "kuadrat", "pangkat", "% dari", "operasi hitung"
            ],
        },
    },
    "TWK": {
        "label": "TWK (Tes Wawasan Kebangsaan)",
        "default_source": "Latihan Soal HOTS TWK",
        "default_filename": "Soal_Import_TWK_RuangNalar.xlsx",
        "default_topic": "Wawasan Kebangsaan",
        "description": "Nasionalisme, integritas, bela negara, pilar negara (Pancasila, UUD 1945, Bhinneka Tunggal Ika, NKRI), dan bahasa negara.",
        "topics": [
            "Nasionalisme",
            "Integritas",
            "Bela Negara",
            "Pilar Negara",
            "Bahasa Negara",
        ],
        "prompt_notes": (
            "Ini adalah paket soal TWK (Tes Wawasan Kebangsaan). "
            "Pertahankan kutipan teks bacaan, pasal UUD 1945, dan pernyataan bernomor secara utuh di `question_text`. "
            "Pilih `topic` yang paling relevan dari: Nasionalisme, Integritas, Bela Negara, Pilar Negara, atau Bahasa Negara."
        ),
        "topic_keywords": {
            "Bahasa Negara": [
                "kalimat efektif", "kalimat utama", "gagasan utama", "ide pokok", "paragraf",
                "ejaan", "eyd", "puebi", "kata baku", "tidak baku", "tanda baca",
                "imbuhan", "konjungsi", "kalimat pasif", "kalimat aktif", "makna kata", "frasa", "klausa"
            ],
            "Pilar Negara": [
                "pancasila", "sila ke", "sila pertama", "sila kedua", "sila ketiga",
                "sila keempat", "sila kelima", "uud 1945", "pasal ", "amandemen",
                "pembukaan uud", "bhinneka tunggal ika", "nkri", "mahkamah konstitusi",
                "dpr", "mpr", "otonomi daerah", "konstitusi", "bpupki", "ppki", "piagam jakarta"
            ],
            "Bela Negara": [
                "bela negara", "pertahanan", "keamanan", "ancaman", "spionase",
                "sabotase", "terorisme", "kedaulatan", "wawasan nusantara",
                "ketahanan nasional", "cinta tanah air", "rela berkorban", "sishankamrata", "tni", "polri"
            ],
            "Integritas": [
                "integritas", "korupsi", "gratifikasi", "suap", "kpk", "kejujuran",
                "jujur", "disiplin", "tanggung jawab", "transparan", "akuntabel",
                "kode etik", "amanah", "benturan kepentingan", "nepotisme", "kolusi"
            ],
            "Nasionalisme": [
                "nasionalisme", "sumpah pemuda", "budi utomo", "proklamasi", "kemerdekaan",
                "pahlawan", "kebangsaan", "persatuan", "kesatuan", "cinta produk",
                "identitas nasional", "patriotisme", "kolonial", "penjajahan", "pergerakan nasional"
            ],
        },
    },
    "TKP": {
        "label": "TKP (Tes Karakteristik Pribadi)",
        "default_source": "Latihan Soal HOTS TKP",
        "default_filename": "Soal_Import_TKP_RuangNalar.xlsx",
        "default_topic": "Karakteristik Pribadi",
        "description": "Pelayanan publik, jejaring kerja, sosial budaya, TIK, profesionalisme, dan anti radikalisme (kunci = opsi skor 5).",
        "topics": [
            "Pelayanan Publik",
            "Jejaring Kerja",
            "Sosial Budaya",
            "Teknologi Informasi dan Komunikasi",
            "Profesionalisme",
            "Anti Radikalisme",
        ],
        "prompt_notes": (
            "Ini adalah paket soal TKP (Tes Karakteristik Pribadi). "
            "Pada TKP setiap opsi A-E memiliki bobot skor 1 sampai 5. "
            "Isi `correct_answer` dengan huruf opsi yang memiliki SKOR TERTINGGI (Skor 5). "
            "Sertakan rincian pembobotan skor semua opsi (misal: Skor: A=5, B=4, C=3, D=2, E=1) "
            "di dalam kolom `explanation` beserta penjelasannya. "
            "Pilih `topic` yang paling relevan dari: Pelayanan Publik, Jejaring Kerja, Sosial Budaya, "
            "Teknologi Informasi dan Komunikasi, Profesionalisme, atau Anti Radikalisme."
        ),
        "topic_keywords": {
            "Anti Radikalisme": [
                "radikal", "radikalisme", "ekstrem", "ekstremis", "intoleran", "intoleransi",
                "terorisme", "ujaran kebencian", "hoaks", "hoax", "provokasi",
                "ideologi", "memecah belah", "sara"
            ],
            "Teknologi Informasi dan Komunikasi": [
                "aplikasi", "sistem informasi", "digital", "komputer", "laptop",
                "software", "perangkat lunak", "internet", "media sosial", "database",
                "daring", "online", "teknologi", "tik", "otomatisasi", "email", "surel", "website"
            ],
            "Pelayanan Publik": [
                "pelayanan", "melayani", "masyarakat", "warga", "pelanggan", "klien",
                "antrean", "loket", "pengaduan", "keluhan", "publik", "pasien",
                "pemohon", "ramah", "sop pelayanan", "customer"
            ],
            "Sosial Budaya": [
                "budaya", "adat", "tradisi", "agama", "suku", "ras", "toleransi",
                "keragaman", "keberagaman", "tetangga", "lingkungan masyarakat",
                "gotong royong", "desa", "daerah baru", "mutasi", "bahasa daerah"
            ],
            "Jejaring Kerja": [
                "rekan kerja", "tim", "kolaborasi", "kerja sama", "kerjasama",
                "koordinasi", "mitra", "relasi", "jejaring", "networking",
                "komunikasi tim", "rapat", "diskusi kelompok", "atasan", "bawahan", "divisi lain"
            ],
            "Profesionalisme": [
                "deadline", "tenggat", "tugas", "pekerjaan", "kantor", "lembur",
                "target", "kinerja", "profesional", "evaluasi", "tanggung jawab",
                "prioritas", "amanah", "peraturan kantor", "prosedur", "kompetensi"
            ],
        },
    },
}


def get_sample_markdown(exam_type):
    if exam_type == "TWK":
        return """# Latihan Soal TWK

### Soal 1
Perhatikan pernyataan berikut:
1) Cinta tanah air dan bangsa
2) Rela berkorban untuk negara
3) Mengutamakan kepentingan pribadi

Yang termasuk nilai bela negara ditunjukkan oleh nomor...
- **A.** 1 dan 2
- **B.** 1 dan 3
- **C.** 2 dan 3
- **D.** 1 saja
- **E.** Semua benar

**Jawaban:** A
**Pembahasan:** Nilai dasar bela negara meliputi cinta tanah air, kesadaran berbangsa dan bernegara, serta rela berkorban untuk bangsa dan negara.

---

### Soal 2
Pengamalan sila ketiga Pancasila dalam kehidupan sehari-hari adalah...
- **A.** Menghormati kebebasan beribadah
- **B.** Menjaga persatuan dan kesatuan NKRI
- **C.** Bermusyawarah untuk mufakat
- **D.** Bersikap adil terhadap sesama
- **E.** Membantu korban bencana alam

**Jawaban:** B
**Pembahasan:** Sila ketiga Pancasila (Persatuan Indonesia) menekankan menjaga persatuan dan keutuhan NKRI.
"""
    if exam_type == "TKP":
        return """# Latihan Soal TKP

### Soal 1
Saat Anda melayani warga di loket pelayanan publik, seorang pemohon marah karena antrean panjang. Sikap Anda adalah...
- **A.** Memintanya menunggu dengan nada tinggi
- **B.** Mendengarkan keluhannya dengan ramah dan menjelaskan prosedur antrean
- **C.** Mengabaikannya dan memanggil nomor berikutnya
- **D.** Menutup loket sementara
- **E.** Menyuruhnya pulang dan datang besok

**Skor:** A=2, B=5, C=1, D=3, E=4
**Pembahasan:** Aspek Pelayanan Publik menuntut sikap ramah, empatik, dan solutif dalam menghadapi keluhan masyarakat.

---

### Soal 2
Kantor Anda menerapkan aplikasi sistem informasi digital baru, namun rekan kerja senior kesulitan menggunakannya. Tindakan Anda adalah...
- **A.** Membiarkannya belajar sendiri
- **B.** Melaporkannya kepada atasan
- **C.** Membantu membimbingnya menggunakan aplikasi digital tersebut dengan sabar
- **D.** Mengerjakan semua tugasnya tanpa mengajarinya
- **E.** Mengusulkan kembali ke cara manual

**Skor:** A=2, B=3, C=5, D=4, E=1
**Pembahasan:** Adaptasi TIK sekaligus kolaborasi membantu rekan kerja memperoleh skor tertinggi.
"""
    return """# Latihan Soal TIU

### Soal 1
Semua ASN wajib berintegritas. Sebagian pegawai di kantor X adalah ASN. Kesimpulan yang tepat adalah...
- **A.** Semua pegawai di kantor X adalah ASN
- **B.** Sebagian pegawai di kantor X wajib berintegritas
- **C.** Tidak ada pegawai yang berintegritas
- **D.** Semua yang berintegritas adalah ASN
- **E.** Sebagian ASN tidak berintegritas

**Jawaban:** B
**Pembahasan:** Berdasarkan penalaran silogisme partikular, sebagian pegawai kantor X yang merupakan ASN wajib berintegritas.

---

### Soal 2
Tentukan angka selanjutnya dari deret: 2, 6, 12, 20, 30, ...
- **A.** 38
- **B.** 40
- **C.** 42
- **D.** 44
- **E.** 46

**Jawaban:** C
**Pembahasan:** Selisih antar suku berturut-turut +4, +6, +8, +10, sehingga suku berikutnya 30 + 12 = 42.
"""


def on_exam_type_change():
    selected = st.session_state["exam_type"]
    st.session_state["default_source_input"] = EXAM_PROFILES[selected]["default_source"]


if "exam_type" not in st.session_state:
    st.session_state["exam_type"] = "TIU"
if "default_source_input" not in st.session_state:
    st.session_state["default_source_input"] = EXAM_PROFILES[st.session_state["exam_type"]]["default_source"]
if "md_editor_text" not in st.session_state:
    st.session_state["md_editor_text"] = ""
if "gemini_api_key_input" not in st.session_state:
    st.session_state["gemini_api_key_input"] = load_saved_api_key()
if "chat_messages" not in st.session_state:
    st.session_state["chat_messages"] = []


def build_extraction_prompt(exam_type, default_diff):
    profile = EXAM_PROFILES[exam_type]
    sample_topic = profile["topics"][0]
    return f"""
Ekstrak seluruh soal, pilihan jawaban (A-E), kunci jawaban, dan pembahasan dari dokumen ini ke dalam JSON array.
Jenis Paket Soal: {profile['label']}

Aturan wajib:
1. Gabungkan teks bacaan/wacana pengantar (misal Teks A, Teks B, Wacana 1) ke awal `question_text` untuk setiap nomor soal yang merujuk pada teks tersebut.
2. Cocokkan nomor soal di halaman depan dengan kunci jawaban & pembahasan di halaman belakang (atau pembahasan langsung di bawah soal).
3. {profile['prompt_notes']}
4. Tentukan `difficulty` (`EASY`, `MEDIUM`, atau `HARD`, default `{default_diff}`).
5. Kembalikan HANYA JSON array valid dengan struktur persis berikut per item:
[
  {{
    "number": 1,
    "topic": "{sample_topic}",
    "difficulty": "{default_diff}",
    "question_text": "...",
    "option_a": "...",
    "option_b": "...",
    "option_c": "...",
    "option_d": "...",
    "option_e": "...",
    "correct_answer": "E",
    "explanation": "..."
  }}
]
""".strip()


def classify_topic_offline(text, exam_type):
    profile = EXAM_PROFILES[exam_type]
    lower = f" {text.lower()} "
    best_topic = profile["default_topic"]
    best_score = 0
    for topic, keywords in profile["topic_keywords"].items():
        score = sum(1 for kw in keywords if kw in lower)
        if score > best_score:
            best_score = score
            best_topic = topic
    return best_topic


def needs_figural_tag(text, exam_type):
    if exam_type != "TIU":
        return False
    lower = text.lower()
    triggers = [
        "perhatikan gambar", "gambar berikut", "gambar di bawah", "gambar di atas",
        "pola gambar", "pencerminan", "rotasi gambar", "jaring-jaring kubus",
        "figural", "gambar yang tepat", "gambar selanjutnya"
    ]
    return any(t in lower for t in triggers)


def extract_and_clean_pdf_text(pdf_bytes):
    reader = PdfReader(io.BytesIO(pdf_bytes))
    pages_text = []
    for page in reader.pages:
        raw = page.extract_text() or ""
        raw = raw.replace("\r\n", "\n").replace("\r", "\n")
        cleaned_lines = []
        for line in raw.split("\n"):
            stripped = line.strip()
            if re.match(r'^(?:Halaman|Hal\.?|Page)\s*\d+(?:\s*(?:dari|/|of)\s*\d+)?$', stripped, re.IGNORECASE):
                continue
            if re.match(r'^[-–—]\s*\d+\s*[-–—]$', stripped):
                continue
            cleaned_lines.append(line)
        page_str = "\n".join(cleaned_lines)
        page_str = re.sub(r'(\w)-\n(\w)', r'\1\2', page_str)
        pages_text.append(page_str)

    full_text = "\n".join(pages_text)
    full_text = re.sub(r'\n{3,}', '\n\n', full_text)
    return full_text.strip()


def normalize_markdown_table_line(line):
    """Konversi baris tabel Markdown kunci jawaban (| 1 | A |) atau skor TKP (| A | 5 |) agar mudah diparse."""
    stripped = line.strip()
    if not (stripped.startswith("|") and stripped.endswith("|")):
        return line

    # Abaikan baris pemisah tabel Markdown seperti |---|---|
    if re.match(r'^\|[\s:\-\|]+\|$', stripped):
        return ""

    cells = [re.sub(r'\*+', '', c).strip() for c in stripped.strip("|").split("|")]
    # Abaikan baris header tabel kunci/skor
    header_words = {"no", "nomor", "soal", "kunci", "jawaban", "opsi", "pilihan", "skor", "poin", "nilai"}
    if cells and all(c.lower() in header_words or c == "" for c in cells):
        return ""

    # Cek apakah tabel kunci jawaban berpasangan (Nomor, A-E)
    if len(cells) >= 2 and len(cells) % 2 == 0:
        key_pairs = []
        all_keys = True
        for i in range(0, len(cells), 2):
            if re.match(r'^\d{1,3}$', cells[i]) and re.match(r'^\(?[A-Ea-e]\)?$', cells[i + 1]):
                key_pairs.append(f"{cells[i]}. {cells[i + 1].strip('()').upper()}")
            else:
                all_keys = False
                break
        if all_keys and key_pairs:
            return "   ".join(key_pairs)

        # Cek apakah tabel skor TKP berpasangan (Opsi A-E, Skor 1-5) atau (Skor 1-5, Opsi A-E)
        score_pairs = []
        all_scores = True
        for i in range(0, len(cells), 2):
            c1, c2 = cells[i].strip("()"), cells[i + 1].strip("()")
            if re.match(r'^[A-Ea-e]$', c1) and re.match(r'^[1-5]$', c2):
                score_pairs.append(f"{c1.upper()}={c2}")
            elif re.match(r'^[1-5]$', c1) and re.match(r'^[A-Ea-e]$', c2):
                score_pairs.append(f"{c2.upper()}={c1}")
            else:
                all_scores = False
                break
        if all_scores and score_pairs:
            return "Skor: " + ", ".join(score_pairs)

    return " | ".join(c for c in cells if c)


def normalize_markdown_text(raw_text):
    """Normalisasi file Markdown (.md) hasil konversi PDF (Marker/Docling/Pandoc/manual) ke teks bersih siap parse."""
    text = raw_text.replace("\r\n", "\n").replace("\r", "\n")

    # Unescape tanda baca yang sering di-escape oleh Pandoc/Marker (misal: 1\., A\., \(A\))
    text = re.sub(r'\\([.\(\)\-\*\_\[\]\:])', r'\1', text)

    # Hapus garis pemisah horizontal Markdown (---, ***, ___)
    text = re.sub(r'(?m)^[ \t]*(?:---+|\*\*\*+|___+)[ \t]*$', '', text)

    # Hapus awalan blockquote (> )
    text = re.sub(r'(?m)^[ \t]*>[ \t]?', '', text)

    # Konversi baris tabel Markdown (kunci jawaban / skor TKP)
    lines = [normalize_markdown_table_line(ln) for ln in text.split("\n")]
    text = "\n".join(lines)

    # Gabungkan heading soal berdiri sendiri: "### Soal 1\nTeks..." atau "**Soal 1**\nTeks..." -> "1. Teks..."
    text = re.sub(
        r'(?im)^[ \t]*(?:#{1,6}[ \t]+|\*{1,2})?(?:Soal|Nomor|No\.?)[ \t]*(\d{1,3})[ \t]*[\.\):]?(?:\*{1,2})?[ \t]*\n+',
        r'\1. ',
        text
    )
    # Gabungkan heading nomor berdiri sendiri: "### 1.\nTeks..." atau "**1.**\nTeks..." -> "1. Teks..."
    text = re.sub(
        r'(?m)^[ \t]*(?:#{1,6}[ \t]+|\*{1,2})(\d{1,3})[ \t]*([\.\)])(?:\*{1,2})?[ \t]*\n+',
        r'\1\2 ',
        text
    )

    # Hapus prefix heading Markdown lainnya (# .. ######)
    text = re.sub(r'(?m)^[ \t]*#{1,6}[ \t]+', '', text)

    # Normalisasi nomor soal ber-bold/bullet sebaris: "**1.** Pertanyaan" / "**Soal 1:** Pertanyaan"
    text = re.sub(
        r'(?im)^[ \t]*(?:[-*+][ \t]+)?\*{1,2}(?:(?:Soal|Nomor|No\.?)[ \t]*)?(\d{1,3})[ \t]*[\.\):]?\*{1,2}[ \t]+',
        r'\1. ',
        text
    )

    # Normalisasi opsi Markdown: "- **A.** ...", "* (A) ...", "**A.** ...", "**A**: ..."
    text = re.sub(
        r'(?m)^[ \t]*(?:[-*+][ \t]+)?(?:\*{1,2})?\(?([A-Ea-e])\)?([\.\)])(?:\*{1,2})?[ \t]+',
        r'\1\2 ',
        text
    )
    text = re.sub(
        r'(?m)^[ \t]*(?:[-*+][ \t]+)?\*{1,2}\(?([A-Ea-e])\)?\*{1,2}[ \t]*[\.\):\-][ \t]+',
        r'\1. ',
        text
    )

    # Normalisasi label ber-bold: "**Jawaban:** B", "**Kunci Jawaban:**", "**Pembahasan:**", "**Skor:**"
    text = re.sub(
        r'(?i)\*{1,2}(Kunci[ \t]+Jawaban|Kunci|Jawaban|Jawab|Pembahasan|Skor(?:[ \t]*[1-5])?|Poin(?:[ \t]*[1-5])?|Nilai(?:[ \t]*[1-5])?)[ \t]*[:=]?\*{1,2}[ \t]*[:=]?',
        r'\1: ',
        text
    )

    # Bersihkan sisa penanda bold **teks** agar hasil Excel rapi
    text = re.sub(r'\*\*([^*\n]+)\*\*', r'\1', text)

    # Hapus nomor halaman berdiri sendiri
    text = re.sub(r'(?im)^[ \t]*(?:Halaman|Hal\.?|Page)\s*\d+(?:\s*(?:dari|/|of)\s*\d+)?[ \t]*$', '', text)
    text = re.sub(r'(?m)^[ \t]*[-–—]\s*\d+\s*[-–—][ \t]*$', '', text)

    text = re.sub(r'\n{3,}', '\n\n', text)
    return text.strip()


def extract_tkp_scores(text):
    """Deteksi pemetaan skor TKP (1-5) untuk opsi A-E jika tersedia."""
    scores = {}
    for m in re.finditer(r'(?<![A-Za-z])\(?([A-E])\)?\s*(?:=|:|->|→|\()\s*([1-5])\)?(?!\d)', text, re.IGNORECASE):
        letter = m.group(1).upper()
        val = int(m.group(2))
        scores[letter] = val

    if len(scores) < 2:
        scores = {}
        for m in re.finditer(
            r'(?:(?:Skor|Poin|Nilai|Bobot)\s*)?([1-5])\s*(?:=|:|->|→|\()\s*\(?([A-E])\)?(?![A-Za-z])',
            text,
            re.IGNORECASE
        ):
            val = int(m.group(1))
            letter = m.group(2).upper()
            scores[letter] = val

    if len(scores) >= 2:
        best_letter = max(scores.items(), key=lambda kv: kv[1])[0]
        ordered = ", ".join(f"{k}={scores[k]}" for k in ["A", "B", "C", "D", "E"] if k in scores)
        return best_letter, f"Skor: {ordered}"
    return None, None


def extract_answer_and_explanation(body, exam_type):
    """Ekstrak kunci jawaban (A-E) dan teks pembahasan bersih dari blok pembahasan."""
    body = body.strip()
    ans = None
    tkp_summary = None

    if exam_type == "TKP":
        tkp_ans, tkp_summary = extract_tkp_scores(body)
        if tkp_ans:
            ans = tkp_ans

    if not ans:
        patterns = [
            r'(?:Kunci\s+)?Jawaban(?:\s+(?:yang\s+)?(?:benar|tepat|paling\s+tepat))?\s*(?::|=|adalah)?\s*\(?([A-E])\)?(?![A-Za-z])',
            r'Kunci\s*(?::|=)\s*\(?([A-E])\)?(?![A-Za-z])',
            r'Jawab\s*(?::|=)\s*\(?([A-E])\)?(?![A-Za-z])',
            r'[☑✓✔]\s*(?:(?:Kunci\s+)?Jawaban\s*[:=]?\s*)?\(?([A-E])\)?(?![A-Za-z])',
            r'(?:Opsi|Pilihan)\s+(?:yang\s+tepat\s+adalah\s+)?\(?([A-E])\)?(?![A-Za-z])',
            r'^\(?([A-E])\)?(?:[\.\)\-:\s]+|$)',
        ]
        for pat in patterns:
            m = re.search(pat, body, re.IGNORECASE)
            if m:
                ans = m.group(1).upper()
                break

    clean_exp = body
    clean_exp = re.sub(
        r'^[☑✓✔]?\s*(?:(?:Kunci\s+)?Jawaban|Kunci|Jawab)\s*[:=]?\s*\(?[A-E]\)?[\.\s\-:]*\n?',
        '',
        clean_exp,
        flags=re.IGNORECASE
    )
    clean_exp = re.sub(r'^Pembahasan\s*[:\-]?\s*', '', clean_exp, flags=re.IGNORECASE).strip()

    if exam_type == "TKP" and tkp_summary:
        # Hapus baris skor satuan duplikat hasil konversi tabel (misal "Skor: A=1") agar rapi dalam 1 baris ringkas
        clean_exp = re.sub(r'(?im)^Skor:\s*[A-E]\s*=\s*[1-5]\s*$\n?', '', clean_exp).strip()
        clean_exp = re.sub(r'^Pembahasan\s*[:\-]?\s*', '', clean_exp, flags=re.IGNORECASE).strip()
        if tkp_summary.lower() not in clean_exp.lower():
            clean_exp = f"{tkp_summary}\n{clean_exp}".strip() if clean_exp else tkp_summary

    return ans, clean_exp


def parse_compact_answer_keys(text, exam_type):
    """Ekstrak daftar kunci jawaban ringkas di akhir dokumen (1. A, 1.A, 1=A, 1) A, tabel multi-kolom, dll)."""
    ans_map = {}
    exp_map = {}

    if exam_type == "TKP":
        for line in text.split("\n"):
            lm = re.match(r'^\s*(?:(?:No\.?|Soal)\s*)?(\d{1,3})\s*[\.\):\-=]\s*(.+)$', line.strip(), re.IGNORECASE)
            if lm:
                num = int(lm.group(1))
                tkp_ans, tkp_summary = extract_tkp_scores(lm.group(2))
                if tkp_ans:
                    ans_map[num] = tkp_ans
                    exp_map[num] = tkp_summary

    # Pola utama: "1. A", "1.A", "1) B", "1: C", "1 = D", "1 - E", "No. 1: A"
    for m in re.finditer(
        r'(?:^|[\s\t,;|])(?:(?:No\.?|Soal)\s*)?(\d{1,3})\s*[\.\):\-=]\s*\(?([A-Ea-e])\)?(?=$|[\s\t,;\.\|])',
        text,
        re.IGNORECASE
    ):
        num = int(m.group(1))
        letter = m.group(2).upper()
        if num not in ans_map:
            ans_map[num] = letter

    # Pola cadangan: "1  A" atau "1\tA" (dipisah spasi/tab tanpa tanda titik)
    if not ans_map:
        for m in re.finditer(r'(?m)^[ \t]*(\d{1,3})[ \t]+\(?([A-Ea-e])\)?[ \t]*$', text):
            num = int(m.group(1))
            ans_map[num] = m.group(2).upper()

    return ans_map, exp_map


def split_numbered_blocks(text, require_monotonic=False):
    """Pecah teks menjadi blok-blok bernomor soal/pembahasan (mendukung nomor 1..999)."""
    anchor_re = re.compile(r'(?m)^[ \t]*(?:(?:No\.?|Soal|Nomor)\s*)?(\d{1,3})\s*([\.\)])\s+')
    matches = list(anchor_re.finditer(text))
    if not matches:
        return []

    selected = []
    primary_delim = None
    for idx, m in enumerate(matches):
        num = int(m.group(1))
        delim = m.group(2)
        if num <= 0:
            continue

        if not selected:
            selected.append((num, m.start(), m.end()))
            primary_delim = delim
            continue

        prev_num, prev_start, _ = selected[-1]
        if not require_monotonic:
            if num != prev_num:
                selected.append((num, m.start(), m.end()))
            continue

        chunk_so_far = text[prev_start:m.start()]
        has_options_so_far = bool(
            re.search(r'(?m)(?:^|\s)\(?A\)?[\.\)]\s+.+(?:^|\s)\(?B\)?[\.\)]\s+', chunk_so_far, re.DOTALL)
        )

        if has_options_so_far and prev_num < num <= prev_num + 5:
            selected.append((num, m.start(), m.end()))
        elif not has_options_so_far:
            later_same_num = any(int(lm.group(1)) == num for lm in matches[idx + 1:])
            if delim == primary_delim and not later_same_num and num == prev_num + 1 and len(chunk_so_far.strip()) > 60:
                selected.append((num, m.start(), m.end()))

    blocks = []
    for i, (num, start, content_start) in enumerate(selected):
        end = selected[i + 1][1] if i + 1 < len(selected) else len(text)
        blocks.append((num, start, text[content_start:end].strip()))
    return blocks


def detect_passages(soal_text):
    """Deteksi teks wacana pengantar untuk rentang nomor soal (misal soal nomor 1-3)."""
    passage_map = {}
    pattern = re.compile(
        r'(?is)((?:Bacalah\s+)?(?:teks|wacana|kutipan|bacaan)\s+[^\n]{0,120}?'
        r'(?:soal\s+)?nomor\s*(\d{1,3})\s*(?:-|–|—|s\.?d\.?|sampai(?:\s+dengan)?|dan)\s*(\d{1,3})[^\n]*\n'
        r'.+?)(?=\n[ \t]*(?:(?:No\.?|Soal|Nomor)\s*)?\2\s*[\.\)]\s+)'
    )
    for m in pattern.finditer(soal_text):
        passage = m.group(1).strip()
        start_num = int(m.group(2))
        end_num = int(m.group(3))
        if 0 < start_num <= end_num <= start_num + 15 and len(passage) >= 30:
            for q_num in range(start_num, end_num + 1):
                passage_map[q_num] = passage
    return passage_map


def split_sections_auto(full_text, layout_mode="auto"):
    """Pisahkan bagian soal, kunci ringkas di akhir dokumen, dan pembahasan secara otomatis."""
    if layout_mode == "inline":
        return full_text, "", ""

    header_re = re.compile(
        r'(?im)^[ \t]*(?:[A-Z]\.\s*)?'
        r'(KUNCI\s+(?:JAWABAN\s+)?(?:DAN|&)\s+PEMBAHASAN[^\n]{0,40}'
        r'|JAWABAN\s+(?:DAN|&)\s+PEMBAHASAN[^\n]{0,40}'
        r'|PEMBAHASAN(?:\s+(?:SOAL|TIU|TWK|TKP|SKD|LENGKAP))?[^\n]{0,40}'
        r'|(?:DAFTAR\s+|TABEL\s+)?KUNCI(?:\s+(?:JAWABAN|SOAL|SKOR))?(?:\s+(?:TIU|TWK|TKP|SKD))?[^\n]{0,40}'
        r'|PEMBOBOTAN\s+SKOR[^\n]{0,40}'
        r'|ANSWER\s+KEY[^\n]{0,40}'
        r'|JAWABAN)[ \t]*:?[ \t]*$'
    )

    candidates = list(header_re.finditer(full_text))
    split_pos = None
    first_kind = None

    for m in candidates:
        before = full_text[:m.start()]
        after = full_text[m.end():].lstrip()
        if len(before.strip()) < 200:
            continue
        restarts_at_one = bool(
            re.search(r'(?:^|\n)[ \t]*(?:(?:No\.?|Soal|Nomor)\s*)?1\s*[\.\):\-=]\s*\S', after[:250], re.IGNORECASE)
            or re.search(r'(?:^|\n)[ \t]*1[ \t]+\(?[A-Ea-e]\)?(?:[ \t]|$)', after[:250])
        )
        has_enough_before = len(re.findall(r'(?m)^[ \t]*\d{1,3}\s*[\.\)]\s+', before)) >= 2
        if layout_mode == "split" or (restarts_at_one and has_enough_before):
            split_pos = m.start()
            first_kind = m.group(1).upper()
            break

    # Fallback: deteksi daftar kunci jawaban tanpa judul di bagian paling akhir dokumen (misal: "1. A  2. B  3. C ...")
    if split_pos is None:
        tail_key_m = re.search(
            r'(?m)\n[ \t]*(?:No\.?\s*)?1\s*[\.\):\-=]\s*\(?[A-Ea-e]\)?[ \t\n,;|]+(?:No\.?\s*)?2\s*[\.\):\-=]\s*\(?[A-Ea-e]\)?',
            full_text
        )
        if tail_key_m and tail_key_m.start() > len(full_text) * 0.45:
            before = full_text[:tail_key_m.start()]
            has_enough_before = len(re.findall(r'(?m)^[ \t]*\d{1,3}\s*[\.\)]\s+', before)) >= 2
            if has_enough_before:
                return before.strip(), full_text[tail_key_m.start():].strip(), ""

    if split_pos is None:
        return full_text, "", ""

    soal_text = full_text[:split_pos].strip()
    tail_text = full_text[split_pos:].strip()

    kunci_text = ""
    pembahasan_text = tail_text

    is_key_only_header = (
        ("KUNCI" in first_kind or "ANSWER KEY" in first_kind or "SKOR" in first_kind or first_kind.strip() == "JAWABAN")
        and "PEMBAHASAN" not in first_kind
    )
    if is_key_only_header:
        sub_match = re.search(
            r'(?im)^[ \t]*(?:[A-Z]\.\s*)?PEMBAHASAN(?:\s+(?:SOAL|TIU|TWK|TKP|SKD|LENGKAP))?[^\n]{0,40}[ \t]*:?[ \t]*$',
            tail_text
        )
        first_nl = tail_text.find("\n")
        tail_body = tail_text[first_nl + 1:].strip() if first_nl != -1 else ""
        if sub_match:
            kunci_text = tail_text[:sub_match.start()].strip()
            pembahasan_text = tail_text[sub_match.end():].strip()
        else:
            kunci_text = tail_body
            pembahasan_text = ""
    else:
        first_nl = tail_text.find("\n")
        pembahasan_text = tail_text[first_nl + 1:].strip() if first_nl != -1 else ""

    return soal_text, kunci_text, pembahasan_text


def extract_ordered_options(content):
    """Ekstrak opsi A-E secara berurutan (mendukung format A., (A), A), a., maupun sebaris)."""
    line_opt_re = re.compile(r'(?m)^[ \t]*\(?([A-Ea-e])\)?[\.\)][ \t]+')
    matches = list(line_opt_re.finditer(content))

    def collect_sequence(match_list):
        seq = []
        expected = ["A", "B", "C", "D", "E"]
        exp_idx = 0
        for m in match_list:
            letter = m.group(1).upper()
            if exp_idx < len(expected) and letter == expected[exp_idx]:
                seq.append((letter, m.start(), m.end()))
                exp_idx += 1
            elif letter == "A" and exp_idx < 3:
                seq = [(letter, m.start(), m.end())]
                exp_idx = 1
        return seq

    seq = collect_sequence(matches)

    if len(seq) < 4:
        inline_opt_re = re.compile(r'(?:^|[\n\t]| {2,})\(?([A-E])\)?[\.\)][ \t]+')
        seq = collect_sequence(list(inline_opt_re.finditer(content)))

    if len(seq) < 4:
        return None, None

    q_text = content[:seq[0][1]].strip()
    opts = {}
    for i, (letter, _, opt_start) in enumerate(seq):
        opt_end = seq[i + 1][1] if i + 1 < len(seq) else len(content)
        opts[letter] = content[opt_start:opt_end].strip()

    return q_text, opts


def strip_inline_answer_tail(text):
    """Pisahkan teks Kunci/Jawaban/Pembahasan/Skor yang menempel di akhir opsi terakhir."""
    marker = re.search(
        r'(?im)\n[ \t]*(?:[☑✓✔]\s*)?'
        r'(?:(?:Kunci\s+Jawaban|Kunci|Jawaban|Jawab|Pembahasan)\b'
        r'|(?:Skor|Poin|Nilai|Bobot)\s*(?:[1-5]\s*)?[:=])',
        text
    )
    if marker:
        return text[:marker.start()].strip(), text[marker.start():].strip()
    return text.strip(), ""


def parse_text_offline(raw_text, exam_type, default_diff, layout_mode="auto", is_markdown=False):
    full_text = normalize_markdown_text(raw_text) if is_markdown else raw_text.strip()
    if not full_text:
        return [], {"detected_layout": "Kosong", "keys_found": 0, "passages_linked": 0}

    soal_text, kunci_text, pembahasan_text = split_sections_auto(full_text, layout_mode=layout_mode)
    detected_layout = (
        "Terpisah (Soal + Kunci/Pembahasan di belakang)"
        if (kunci_text or pembahasan_text)
        else "Inline / Gabungan per Soal"
    )

    ans_map = {}
    exp_map = {}

    if kunci_text:
        k_ans, k_exp = parse_compact_answer_keys(kunci_text, exam_type)
        ans_map.update(k_ans)
        exp_map.update(k_exp)

    if pembahasan_text:
        exp_blocks = split_numbered_blocks(pembahasan_text, require_monotonic=False)
        for num, _, body in exp_blocks:
            ans, clean_exp = extract_answer_and_explanation(body, exam_type)
            if ans:
                ans_map[num] = ans
            if clean_exp:
                exp_map[num] = clean_exp

    passage_map = detect_passages(soal_text)
    q_blocks = split_numbered_blocks(soal_text, require_monotonic=True)

    results = []
    keys_found = 0
    passages_linked = 0

    for num, _, content in q_blocks:
        q_text, opts = extract_ordered_options(content)
        if not opts:
            continue

        last_letter = "E" if "E" in opts else ("D" if "D" in opts else list(opts.keys())[-1])
        cleaned_last_opt, inline_tail = strip_inline_answer_tail(opts[last_letter])
        opts[last_letter] = cleaned_last_opt

        inline_ans = None
        inline_exp = None
        if inline_tail:
            inline_ans, inline_exp = extract_answer_and_explanation(inline_tail, exam_type)

        if num in passage_map and passage_map[num][:40] not in q_text:
            q_text = f"{passage_map[num]}\n\n{q_text}"
            passages_linked += 1

        q_text = re.sub(r'[ \t]+', ' ', q_text).strip()
        for k in list(opts.keys()):
            opts[k] = re.sub(r'[ \t]+', ' ', opts[k]).strip()

        if needs_figural_tag(q_text, exam_type) and "[GAMBAR FIGURAL" not in q_text:
            q_text = f"[GAMBAR FIGURAL - PERLU UPLOAD GAMBAR]\n{q_text}"

        final_ans = ans_map.get(num) or inline_ans
        if final_ans:
            keys_found += 1
        else:
            final_ans = "A"

        final_exp = exp_map.get(num) or inline_exp or f"Kunci jawaban yang tepat adalah opsi {final_ans}."
        topic = classify_topic_offline(f"{q_text} {final_exp}", exam_type)

        results.append({
            "number": num,
            "topic": topic,
            "difficulty": default_diff,
            "question_text": q_text if len(q_text) >= 10 else f"Soal nomor {num}: {q_text}",
            "option_a": opts.get("A", "-"),
            "option_b": opts.get("B", "-"),
            "option_c": opts.get("C", "-"),
            "option_d": opts.get("D", "-"),
            "option_e": opts.get("E", "-"),
            "correct_answer": final_ans,
            "explanation": final_exp if len(final_exp) >= 10 else f"Pembahasan soal nomor {num}: {final_exp}",
        })

    stats = {
        "detected_layout": detected_layout,
        "keys_found": keys_found,
        "passages_linked": passages_linked,
    }
    return results, stats


def parse_with_offline_parser(input_bytes, input_ext, exam_type, default_diff, layout_mode="auto"):
    if input_ext == "pdf":
        raw_text = extract_and_clean_pdf_text(input_bytes)
        return parse_text_offline(raw_text, exam_type, default_diff, layout_mode=layout_mode, is_markdown=False)
    text = input_bytes.decode("utf-8", errors="replace") if isinstance(input_bytes, bytes) else str(input_bytes)
    return parse_text_offline(text, exam_type, default_diff, layout_mode=layout_mode, is_markdown=True)


def parse_json_array_safely(raw_text):
    """Parse JSON output LLM (menangani array langsung, markdown fence, atau objek pembungkus)."""
    if not raw_text:
        return []
    cleaned = raw_text.strip()
    cleaned = re.sub(r'^```(?:json)?\s*', '', cleaned, flags=re.IGNORECASE)
    cleaned = re.sub(r'\s*```$', '', cleaned)

    data = json.loads(cleaned)
    if isinstance(data, list):
        return data
    if isinstance(data, dict):
        for key in ("questions", "soal", "items", "data", "results"):
            if isinstance(data.get(key), list):
                return data[key]
        if "question_text" in data:
            return [data]
    return []


def is_transient_gemini_error(exc):
    msg = str(exc).lower()
    return any(tok in msg for tok in ("503", "unavailable", "high demand", "overloaded", "429", "resource_exhausted"))


def parse_with_gemini(input_bytes, input_ext, key, model_id, exam_type, default_diff, auto_fallback=True):
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=key)
    prompt = build_extraction_prompt(exam_type, default_diff)

    if input_ext == "pdf":
        contents = [
            types.Part.from_bytes(data=input_bytes, mime_type="application/pdf"),
            prompt
        ]
    else:
        md_text = input_bytes.decode("utf-8", errors="replace") if isinstance(input_bytes, bytes) else str(input_bytes)
        if not md_text.strip():
            raise ValueError("Isi file Markdown/teks kosong.")
        contents = [f"{prompt}\n\nBerikut isi dokumen Markdown/Teks:\n\n{md_text}"]

    candidate_models = [model_id]
    if auto_fallback:
        for fb in GEMINI_MODELS:
            if fb not in candidate_models:
                candidate_models.append(fb)

    last_err = None
    max_attempts = 3 if auto_fallback else 1
    for candidate in candidate_models:
        for attempt in range(max_attempts):
            try:
                response = client.models.generate_content(
                    model=candidate,
                    contents=contents,
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        temperature=0.1
                    )
                )
                return parse_json_array_safely(response.text), candidate
            except Exception as e:
                last_err = e
                if is_transient_gemini_error(e):
                    if attempt < max_attempts - 1:
                        time.sleep(2 * (attempt + 1))
                        continue
                    break
                raise

    raise RuntimeError(
        f"Model Gemini ({', '.join(candidate_models)}) sedang sibuk / gagal setelah {max_attempts}x percobaan: {last_err}. "
        "Saran: coba lagi beberapa saat atau gunakan file .md dengan Mode Offline Smart Parser."
    )


def is_placeholder_explanation(text):
    """Deteksi apakah kolom pembahasan masih kosong atau hanya berisi placeholder otomatis."""
    if text is None or pd.isna(text):
        return True
    s = str(text).strip()
    if len(s) < 20:
        return True
    low = s.lower()
    placeholder_prefixes = (
        "kunci jawaban yang tepat adalah",
        "jawaban yang paling tepat adalah",
        "pembahasan soal nomor",
    )
    if any(low.startswith(p) for p in placeholder_prefixes) and len(s) < 90:
        return True
    if re.fullmatch(r'Skor:\s*(?:[A-E]\s*=\s*[1-5][,\s]*)+', s, re.IGNORECASE):
        return True
    return False


def build_explanation_batch_prompt(batch_items, exam_type, solve_answer=False):
    profile = EXAM_PROFILES[exam_type]
    topics_str = ", ".join(profile["topics"])
    answer_rule = (
        "Tentukan juga `correct_answer` (A/B/C/D/E) yang paling tepat (untuk TKP = opsi skor 5)."
        if solve_answer
        else "Gunakan `correct_answer` yang sudah diberikan dan jelaskan secara logis mengapa opsi tersebut adalah jawaban yang paling tepat."
    )
    tkp_rule = (
        "Untuk TKP: jelaskan alasan nilai perilaku/aspek TKP yang diuji, dan jika ada rincian `Skor: ...` pada existing_explanation, pertahankan baris skor tersebut di awal pembahasan."
        if exam_type == "TKP"
        else "Jelaskan langkah penyelesaian / dasar konsep / alasan logis secara ringkas, jelas, dan mudah dipahami dalam bahasa Indonesia."
    )
    payload_json = json.dumps(batch_items, ensure_ascii=False, indent=2)
    return f"""
Kamu adalah tutor ahli CPNS/SKD ({profile['label']}).
Buatkan pembahasan berkualitas untuk setiap soal dalam daftar JSON berikut.

Aturan wajib:
1. {answer_rule}
2. {tkp_rule}
3. Pilih `topic` yang paling sesuai dari: {topics_str}.
4. Kembalikan HANYA JSON array valid dengan jumlah item yang sama persis dan `row_id` yang sama persis:
[
  {{
    "row_id": 0,
    "topic": "{profile['topics'][0]}",
    "correct_answer": "B",
    "explanation": "Pembahasan lengkap dan jelas..."
  }}
]

Daftar soal:
{payload_json}
""".strip()


def generate_explanations_batch(batch_items, exam_type, config, solve_answer=False):
    prompt = build_explanation_batch_prompt(batch_items, exam_type, solve_answer=solve_answer)

    from google import genai
    from google.genai import types

    client = genai.Client(api_key=config["api_key"])
    candidate_models = [config["model_name"]]
    if config.get("auto_fallback", True):
        for fb in GEMINI_MODELS:
            if fb not in candidate_models:
                candidate_models.append(fb)

    last_err = None
    backoff_delays = [3, 6, 12]
    max_attempts = len(backoff_delays) + 1 if config.get("auto_fallback", True) else 1
    for candidate in candidate_models:
        for attempt in range(max_attempts):
            try:
                response = client.models.generate_content(
                    model=candidate,
                    contents=[prompt],
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        temperature=0.2,
                    ),
                )
                return parse_json_array_safely(response.text), f"Gemini ({candidate})"
            except Exception as e:
                last_err = e
                if is_transient_gemini_error(e):
                    if attempt < max_attempts - 1:
                        time.sleep(backoff_delays[attempt])
                        continue
                    break
                raise

    raise RuntimeError(f"Gagal generate pembahasan dengan Gemini ({', '.join(candidate_models)}): {last_err}")


def chat_with_gemini(messages, key, model_id, exam_type, context_df=None, auto_retry=True):
    """Kirim percakapan multi-turn ke Gemini AI dengan konteks soal opsional dan auto-retry 503."""
    from google import genai
    from google.genai import types

    client = genai.Client(api_key=key)
    profile = EXAM_PROFILES[exam_type]

    sys_parts = [
        f"Kamu adalah asisten AI cerdas untuk penyusunan & pembahasan bank soal CPNS/SKD RuangNalar.",
        f"Paket aktif saat ini: {profile['label']} (topik: {', '.join(profile['topics'])}).",
        "Jawab dalam bahasa Indonesia yang jelas, terstruktur, dan akurat.",
        "Jika pengguna meminta dibuatkan soal baru atau merapikan soal untuk dikonversi ke Excel, gunakan format Markdown rapi: "
        "'### Soal 1', opsi '- **A.** ...' s/d '- **E.** ...', '**Jawaban:** X' (atau '**Skor:** A=..., B=...' untuk TKP), dan '**Pembahasan:** ...'.",
    ]

    if context_df is not None and len(context_df) > 0:
        preview_rows = []
        for idx, row in context_df.head(40).iterrows():
            preview_rows.append(
                f"No.{idx + 1} [{row.get('topic', '')}] Kunci={row.get('correct_answer', '')}\n"
                f"Soal: {str(row.get('question_text', ''))[:350]}\n"
                f"A: {row.get('option_a', '')} | B: {row.get('option_b', '')} | C: {row.get('option_c', '')} | "
                f"D: {row.get('option_d', '')} | E: {row.get('option_e', '')}\n"
                f"Pembahasan: {str(row.get('explanation', ''))[:300]}"
            )
        sys_parts.append("Konteks tabel soal hasil ekstraksi pengguna saat ini:\n\n" + "\n---\n".join(preview_rows))

    system_instruction = "\n\n".join(sys_parts)
    contents = []
    for m in messages:
        role = "model" if m["role"] == "assistant" else "user"
        contents.append(types.Content(role=role, parts=[types.Part.from_text(text=m["content"])]))

    backoff_delays = [3, 6, 12]
    max_attempts = len(backoff_delays) + 1 if auto_retry else 1
    last_err = None
    for attempt in range(max_attempts):
        try:
            response = client.models.generate_content(
                model=model_id,
                contents=contents,
                config=types.GenerateContentConfig(
                    system_instruction=system_instruction,
                    temperature=0.4,
                ),
            )
            return (response.text or "").strip()
        except Exception as e:
            last_err = e
            if is_transient_gemini_error(e) and attempt < max_attempts - 1:
                time.sleep(backoff_delays[attempt])
                continue
            raise

    raise RuntimeError(f"Gagal terhubung ke Gemini ({model_id}): {last_err}")


def build_dataframe(items, meta):
    exam_type = meta["exam_type"]
    default_topic = EXAM_PROFILES[exam_type]["default_topic"]
    rows = []
    for idx, item in enumerate(items, start=1):
        num = item.get("number", idx)
        ans = str(item.get("correct_answer", "A")).strip().upper()
        if ans not in ["A", "B", "C", "D", "E"]:
            ans = "A"
        diff = str(item.get("difficulty", meta["difficulty"])).strip().upper()
        if diff not in ["EASY", "MEDIUM", "HARD"]:
            diff = meta["difficulty"]

        q_text = str(item.get("question_text", "")).strip()
        if len(q_text) < 10:
            q_text = f"Soal No. {num}: {q_text}"
        exp_text = str(item.get("explanation", "")).strip()
        if len(exp_text) < 10:
            exp_text = f"Jawaban yang paling tepat adalah opsi {ans}."

        topic = str(item.get("topic", "") or "").strip()
        if not topic or topic.lower() == "umum":
            topic = classify_topic_offline(f"{q_text} {exp_text}", exam_type) or default_topic

        rows.append({
            "topic": topic,
            "difficulty": diff,
            "question_text": q_text,
            "option_a": item.get("option_a", ""),
            "option_b": item.get("option_b", ""),
            "option_c": item.get("option_c", ""),
            "option_d": item.get("option_d", ""),
            "option_e": item.get("option_e", ""),
            "correct_answer": ans,
            "explanation": exp_text,
            "source": f"{meta['source']} (No. {num})",
            "question_image": None,
            "option_a_image": None,
            "option_b_image": None,
            "option_c_image": None,
            "option_d_image": None,
            "option_e_image": None,
            "explanation_image": None
        })
    return pd.DataFrame(rows, columns=COLUMNS)


def export_to_ruangnalar_template(df, template_bytes=None):
    row2_styles = []
    using_template = bool(template_bytes)
    if using_template:
        wb = openpyxl.load_workbook(io.BytesIO(template_bytes))
        ws = wb["TEMPLATE_KOSONG"] if "TEMPLATE_KOSONG" in wb.sheetnames else wb.active
        if "CONTOH_ISI" in wb.sheetnames:
            ws_ex = wb["CONTOH_ISI"]
            for c in range(1, 19):
                cell = ws_ex.cell(2, c)
                row2_styles.append({
                    'font': copy(cell.font),
                    'fill': copy(cell.fill),
                    'border': copy(cell.border),
                    'alignment': copy(cell.alignment),
                    'number_format': cell.number_format
                })
    else:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "TEMPLATE_KOSONG"
        ws.append(COLUMNS)

        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(bold=True, color="FFFFFF")
        thin = Side(style="thin", color="D9D9D9")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        col_widths = {
            1: 24, 2: 12, 3: 55, 4: 26, 5: 26, 6: 26, 7: 26, 8: 26,
            9: 15, 10: 55, 11: 28, 12: 18, 13: 18, 14: 18, 15: 18, 16: 18, 17: 18, 18: 18
        }
        for c in range(1, 19):
            hcell = ws.cell(1, c)
            hcell.fill = header_fill
            hcell.font = header_font
            hcell.alignment = Alignment(horizontal="center", vertical="center")
            hcell.border = border
            col_letter = openpyxl.utils.get_column_letter(c)
            ws.column_dimensions[col_letter].width = col_widths.get(c, 18)

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    default_align = Alignment(vertical="top", wrap_text=True)
    for idx, (_, row) in enumerate(df.iterrows(), start=2):
        for col_idx, col_name in enumerate(COLUMNS, start=1):
            val = row[col_name]
            if pd.isna(val):
                val = None
            cell = ws.cell(row=idx, column=col_idx, value=val)
            if row2_styles and col_idx <= len(row2_styles):
                st_cell = row2_styles[col_idx - 1]
                cell.font = copy(st_cell['font'])
                cell.fill = copy(st_cell['fill'])
                cell.border = copy(st_cell['border'])
                cell.alignment = copy(st_cell['alignment'])
                cell.number_format = st_cell['number_format']
            elif not using_template:
                cell.alignment = default_align

    if not using_template:
        max_r = max(len(df) + 1, 200)
        dv_diff = DataValidation(type="list", formula1='"EASY,MEDIUM,HARD"', allow_blank=True)
        dv_ans = DataValidation(type="list", formula1='"A,B,C,D,E"', allow_blank=True)
        ws.add_data_validation(dv_diff)
        ws.add_data_validation(dv_ans)
        dv_diff.add(f"B2:B{max_r}")
        dv_ans.add(f"I2:I{max_r}")

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out


# ===================== UI =====================

st.title("📄 Konverter Soal → Excel RuangNalar & 💬 Chat Gemini AI")

with st.sidebar:
    st.header("1️⃣ Pilih Jenis Paket Soal")
    exam_type = st.selectbox(
        "Jenis Soal",
        options=["TIU", "TWK", "TKP"],
        format_func=lambda k: EXAM_PROFILES[k]["label"],
        key="exam_type",
        on_change=on_exam_type_change,
    )
    st.caption(EXAM_PROFILES[exam_type]["description"])

    st.divider()
    st.header("🔑 Gemini API Key")
    if has_saved_env_api_key():
        st.caption("✅ API Key tersimpan permanen di `.env` (otomatis dimuat tiap kali jalan).")
    else:
        st.caption("Masukkan key sekali lalu klik **Simpan Key** agar tidak perlu input ulang.")

    api_key = st.text_input(
        "Gemini API Key",
        type="password",
        key="gemini_api_key_input",
        placeholder="AIza...",
    )
    kcol1, kcol2 = st.columns(2)
    with kcol1:
        if st.button("💾 Simpan Key", width="stretch"):
            if api_key.strip():
                save_api_key_to_env(api_key.strip())
                st.success("Tersimpan permanen di `.env`!")
                st.rerun()
            else:
                st.warning("Isi API Key dulu.")
    with kcol2:
        if st.button("🗑️ Hapus Key", width="stretch", disabled=not has_saved_env_api_key()):
            delete_saved_api_key()
            st.session_state["gemini_api_key_input"] = ""
            st.info("Key dihapus dari `.env`.")
            st.rerun()

    model_name = st.selectbox("Model Gemini", GEMINI_MODELS, index=0)
    auto_fallback = st.checkbox(
        "Auto-retry otomatis jika 503 sibuk",
        value=True,
        help="Jika terkena error 503 UNAVAILABLE / 429, otomatis mencoba ulang dengan jeda bertahap."
    )

    st.divider()
    st.header("2️⃣ Metode Ekstraksi")
    mode = st.radio(
        "Pilih Mode:",
        [
            "Gemini AI Online (Pakai API Key)",
            "Offline Smart Parser (Tanpa API Key)",
        ],
        index=0,
    )

    layout_mode = "auto"
    if mode.startswith("Offline Smart"):
        layout_choice = st.selectbox(
            "Tata Letak Dokumen",
            options=["auto", "split", "inline"],
            format_func=lambda x: {
                "auto": "Otomatis (Deteksi Layout)",
                "split": "Pembahasan di Bagian Belakang",
                "inline": "Pembahasan Langsung di Bawah Tiap Soal",
            }[x],
            index=0,
        )
        layout_mode = layout_choice
        st.info("100% offline & ringan. Sangat akurat untuk file `.md` (Markdown) maupun `.pdf` berbasis teks.")

    st.divider()
    st.subheader("3️⃣ Default Metadata Soal")
    default_difficulty = st.selectbox("Default Difficulty", ["EASY", "MEDIUM", "HARD"], index=1)
    default_source = st.text_input("Source / Referensi", key="default_source_input")

    st.divider()
    tpl_bytes_auto, tpl_label = load_default_template()
    with st.expander("📁 Pengaturan Template Excel (Cukup 1x)"):
        st.caption(f"Template aktif saat ini: **{tpl_label}**")
        custom_tpl_upload = st.file_uploader(
            "Ganti / Simpan Template Excel Permanen (.xlsx)",
            type=["xlsx"],
            key="custom_tpl_uploader",
            help="Upload sekali saja jika ingin memakai file template resmi RuangNalar (dengan sheet PETUNJUK/CONTOH_ISI)."
        )
        if custom_tpl_upload is not None:
            if st.button("💾 Simpan sebagai Template Permanen"):
                save_default_template(custom_tpl_upload.getvalue())
                st.success("Template tersimpan permanen! Anda tidak perlu upload lagi di sesi berikutnya.")
                st.rerun()
        if os.path.isfile(SAVED_TEMPLATE_PATH):
            if st.button("🗑️ Kembali ke Template Bawaan"):
                delete_saved_template()
                st.success("Kembali menggunakan template bawaan 18 kolom.")
                st.rerun()

active_page = st.radio(
    "Pilih Menu:",
    ["📄 Konverter Soal → Excel", "💬 Chat AI (Gemini)"],
    horizontal=True,
    label_visibility="collapsed",
    key="active_page_radio",
)

profile_now = EXAM_PROFILES[exam_type]

if active_page.startswith("📄"):
    st.info(
        f"**Format Aktif:** {profile_now['label']} • **Template Excel:** {tpl_label} • "
        f"**Input Didukung:** `.md`, `.txt`, `.pdf`"
    )

    with st.expander(f"💡 Tips & Contoh Format Markdown (.md) Terbaik untuk {exam_type}"):
        st.markdown(
            "Mengubah PDF ke **Markdown (`.md`)** terlebih dahulu membuat hasil ekstraksi jauh lebih rapi "
            "untuk **Mode Offline** maupun **Gemini AI** (lebih sedikit token & lebih cepat). "
            "Parser mendukung heading (`### Soal 1`), bullet opsi (`- **A.** ...`), tabel kunci/skor Markdown, "
            "maupun format pembahasan inline/terpisah."
        )
        sample_md = get_sample_markdown(exam_type)
        st.code(sample_md, language="markdown")
        st.download_button(
            label=f"⬇️ Download Contoh Template {exam_type} (.md)",
            data=sample_md.encode("utf-8"),
            file_name=f"Contoh_Format_{exam_type}.md",
            mime="text/markdown",
        )

    input_method = st.radio(
        "Sumber Soal:",
        ["Upload File (.md / .txt / .pdf)", "Paste / Edit Markdown (.md) Langsung"],
        horizontal=True,
    )
    uploaded_source = None
    if input_method.startswith("Upload"):
        uploaded_source = st.file_uploader(
            f"Upload File Soal {exam_type} (.md, .txt, atau .pdf)",
            type=["md", "txt", "pdf"],
        )
        if uploaded_source is not None and uploaded_source.name.lower().endswith(".pdf"):
            if st.button("📝 Ekstrak PDF ini ke Draft Markdown (.md) Dulu"):
                extracted_md = extract_and_clean_pdf_text(uploaded_source.getvalue())
                st.session_state["md_editor_text"] = extracted_md
                st.session_state["last_uploaded_filename"] = uploaded_source.name
                st.success(
                    "Teks PDF berhasil diekstrak ke tab **Paste / Edit Markdown (.md) Langsung**. "
                    "Anda bisa mengunduh atau merapikannya di sana sebelum diproses!"
                )
    else:
        md_pasted = st.text_area(
            f"Tempel atau Edit Markdown Soal {exam_type}",
            key="md_editor_text",
            height=260,
            placeholder="Tempel isi file .md soal + pembahasan di sini...",
        )
        if md_pasted.strip():
            draft_md_name = build_output_filename(
                exam_type, st.session_state.get("last_uploaded_filename"), ext="md"
            )
            st.download_button(
                label=f"💾 Simpan Draft sebagai {draft_md_name}",
                data=md_pasted.encode("utf-8"),
                file_name=draft_md_name,
                mime="text/markdown",
            )

    has_input = (
        (input_method.startswith("Upload") and uploaded_source is not None)
        or (not input_method.startswith("Upload") and bool(st.session_state.get("md_editor_text", "").strip()))
    )

    if st.button(f"🚀 Proses & Konversi Soal {exam_type}", type="primary", disabled=not has_input):
        meta = {
            "exam_type": exam_type,
            "difficulty": default_difficulty,
            "source": default_source,
        }
        if input_method.startswith("Upload"):
            input_bytes = uploaded_source.getvalue()
            input_ext = os.path.splitext(uploaded_source.name)[1].lower().lstrip(".")
            source_filename = uploaded_source.name
            st.session_state["last_uploaded_filename"] = source_filename
        else:
            input_bytes = st.session_state["md_editor_text"].encode("utf-8")
            input_ext = "md"
            source_filename = st.session_state.get("last_uploaded_filename")

        with st.spinner(f"Sedang mengekstrak soal {exam_type} dari .{input_ext} ke format RuangNalar (18 kolom)..."):
            try:
                parse_stats = None
                used_engine = mode
                if mode.startswith("Offline Smart"):
                    items, parse_stats = parse_with_offline_parser(
                        input_bytes, input_ext, exam_type, default_difficulty, layout_mode=layout_mode
                    )
                else:
                    if not api_key.strip():
                        st.error("Masukkan & simpan Gemini API Key terlebih dahulu di sidebar, atau gunakan Mode Offline Smart Parser.")
                        st.stop()
                    items, used_model = parse_with_gemini(
                        input_bytes, input_ext, api_key.strip(), model_name, exam_type, default_difficulty,
                        auto_fallback=auto_fallback
                    )
                    used_engine = f"Gemini ({used_model})"

                if not items:
                    st.warning(
                        "Tidak ada soal yang berhasil terdeteksi. Coba konversi ke `.md` lalu cek format nomor soal & opsi A–E, "
                        "ubah Tata Letak Dokumen, atau gunakan mode Gemini AI."
                    )
                else:
                    df_result = build_dataframe(items, meta)
                    st.session_state["df_result"] = df_result
                    st.session_state["result_exam_type"] = exam_type
                    st.session_state["result_source_filename"] = source_filename
                    st.session_state["parse_stats"] = parse_stats
                    st.session_state["used_engine"] = used_engine
                    st.success(
                        f"Berhasil mengekstrak {len(df_result)} soal **{exam_type}** "
                        f"(input `.{input_ext}`, engine: {used_engine})!"
                    )
            except Exception as e:
                st.error(f"Terjadi kesalahan saat memproses file .{input_ext}: {e}")

    if "df_result" in st.session_state:
        df_cur = st.session_state["df_result"]
        res_type = st.session_state.get("result_exam_type", exam_type)
        stats = st.session_state.get("parse_stats")

        missing_exp_indices = [
            idx for idx, row in df_cur.iterrows()
            if is_placeholder_explanation(row.get("explanation"))
        ]

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Jenis Paket", res_type)
        m2.metric("Total Soal", len(df_cur))
        m3.metric("Pembahasan Kosong", f"{len(missing_exp_indices)}/{len(df_cur)}")
        if stats:
            m4.metric("Kunci Terdeteksi", f"{stats['keys_found']}/{len(df_cur)}")
            st.caption(
                f"Layout terdeteksi: **{stats['detected_layout']}** | "
                f"Soal terhubung wacana: **{stats['passages_linked']}**"
            )
        else:
            figural_cnt = int(df_cur["question_text"].astype(str).str.contains("GAMBAR FIGURAL", na=False).sum())
            m4.metric("Perlu Upload Gambar", figural_cnt)

        with st.expander(
            f"✨ Lengkapi Pembahasan Otomatis dengan Gemini AI ({len(missing_exp_indices)} soal belum punya pembahasan)",
            expanded=(len(missing_exp_indices) > 0),
        ):
            if missing_exp_indices:
                st.warning(
                    f"Terdeteksi **{len(missing_exp_indices)} dari {len(df_cur)} soal** belum memiliki pembahasan lengkap "
                    "(kosong atau hanya placeholder). Anda bisa melengkapinya otomatis menggunakan **Gemini API Key** di sidebar."
                )
            else:
                st.success("Semua soal sudah memiliki pembahasan. Anda tetap bisa generate ulang jika diperlukan.")

            gcol1, gcol2 = st.columns(2)
            with gcol1:
                gen_scope = st.radio(
                    "Target Soal:",
                    [
                        f"Hanya yang kosong/placeholder ({len(missing_exp_indices)} soal)",
                        f"Semua soal ({len(df_cur)} soal)",
                    ],
                    index=0 if missing_exp_indices else 1,
                    key="gen_exp_scope",
                )
                solve_answer_opt = st.checkbox(
                    "Sekaligus tentukan/verifikasi kunci jawaban (`correct_answer`)",
                    value=(bool(stats) and stats.get("keys_found", len(df_cur)) < len(df_cur)),
                    help="Centang jika file soal Anda tidak memiliki kunci jawaban, atau biarkan tidak tercentang agar AI mengikuti kunci jawaban yang sudah ada."
                )

            with gcol2:
                st.caption(
                    f"Model aktif: **`{model_name}`** • Status Key: "
                    + ("✅ Siap dipakai" if api_key.strip() else "⚠️ Belum diisi di sidebar")
                )

            target_indices = (
                missing_exp_indices
                if gen_scope.startswith("Hanya")
                else list(df_cur.index)
            )

            if st.button(
                f"✨ Generate Pembahasan untuk {len(target_indices)} Soal",
                disabled=(len(target_indices) == 0),
                key="btn_generate_explanations",
            ):
                if not api_key.strip():
                    st.error("Masukkan & simpan Gemini API Key di sidebar terlebih dahulu.")
                else:
                    updated_df = df_cur.copy()
                    batch_size = 5
                    total_batches = (len(target_indices) + batch_size - 1) // batch_size
                    progress_bar = st.progress(0, text="Menyiapkan pembuatan pembahasan...")
                    filled_count = 0
                    used_gen_engine = ""

                    try:
                        for b_idx in range(total_batches):
                            batch_idxs = target_indices[b_idx * batch_size : (b_idx + 1) * batch_size]
                            batch_payload = []
                            for ridx in batch_idxs:
                                r = updated_df.loc[ridx]
                                batch_payload.append({
                                    "row_id": int(ridx),
                                    "question_text": str(r.get("question_text", "")),
                                    "option_a": str(r.get("option_a", "")),
                                    "option_b": str(r.get("option_b", "")),
                                    "option_c": str(r.get("option_c", "")),
                                    "option_d": str(r.get("option_d", "")),
                                    "option_e": str(r.get("option_e", "")),
                                    "correct_answer": str(r.get("correct_answer", "A")),
                                    "existing_explanation": str(r.get("explanation", "")),
                                })

                            progress_bar.progress(
                                b_idx / total_batches,
                                text=f"Membuat pembahasan batch {b_idx + 1}/{total_batches} ({len(batch_idxs)} soal)...",
                            )
                            gen_results, used_gen_engine = generate_explanations_batch(
                                batch_payload,
                                res_type,
                                config={
                                    "api_key": api_key.strip(),
                                    "model_name": model_name,
                                    "auto_fallback": auto_fallback,
                                },
                                solve_answer=solve_answer_opt,
                            )

                            for res_item in gen_results:
                                rid = res_item.get("row_id")
                                if rid is None or rid not in updated_df.index:
                                    continue
                                new_exp = str(res_item.get("explanation", "") or "").strip()
                                if new_exp:
                                    old_exp = str(updated_df.at[rid, "explanation"] or "")
                                    tkp_line_m = re.search(r'(Skor:\s*(?:[A-E]\s*=\s*[1-5][,\s]*)+)', old_exp, re.IGNORECASE)
                                    if res_type == "TKP" and tkp_line_m and "skor:" not in new_exp.lower():
                                        new_exp = f"{tkp_line_m.group(1).strip()}\n{new_exp}"
                                    updated_df.at[rid, "explanation"] = new_exp
                                    filled_count += 1

                                new_topic = str(res_item.get("topic", "") or "").strip()
                                if new_topic and new_topic.lower() != "umum":
                                    updated_df.at[rid, "topic"] = new_topic

                                if solve_answer_opt:
                                    new_ans = str(res_item.get("correct_answer", "") or "").strip().upper()
                                    if new_ans in ["A", "B", "C", "D", "E"]:
                                        updated_df.at[rid, "correct_answer"] = new_ans

                            st.session_state["df_result"] = updated_df

                        progress_bar.progress(1.0, text="Selesai!")
                        st.success(f"Berhasil melengkapi pembahasan untuk {filled_count} soal menggunakan {used_gen_engine}!")
                        st.rerun()
                    except Exception as e:
                        st.session_state["df_result"] = updated_df
                        st.error(f"Terjadi kesalahan pada batch {b_idx + 1}: {e} (hasil batch sebelumnya tetap tersimpan).")

        st.subheader(f"📝 Preview & Edit Hasil ({res_type}) Sebelum Export")
        edited_df = st.data_editor(df_cur, num_rows="dynamic", width="stretch")

        excel_data = export_to_ruangnalar_template(edited_df, tpl_bytes_auto)
        out_filename = build_output_filename(
            res_type, st.session_state.get("result_source_filename"), ext="xlsx"
        )

        st.download_button(
            label=f"📥 Download {out_filename}",
            data=excel_data,
            file_name=out_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

else:
    st.subheader(f"💬 Chat Asisten AI ({model_name} • Konteks: {exam_type})")
    if not api_key.strip():
        st.warning("Masukkan dan klik **💾 Simpan Key** di sidebar kiri terlebih dahulu untuk menggunakan fitur Chat AI.")

    ctx_df = st.session_state.get("df_result")
    c_opt1, c_opt2, c_opt3 = st.columns([3, 2, 1])
    with c_opt1:
        use_table_ctx = st.checkbox(
            f"Sertakan konteks tabel soal hasil konversi ({len(ctx_df)} soal)" if ctx_df is not None else "Belum ada tabel soal hasil konversi",
            value=(ctx_df is not None),
            disabled=(ctx_df is None),
        )
    with c_opt2:
        last_assistant_msgs = [m["content"] for m in st.session_state["chat_messages"] if m["role"] == "assistant"]
        if last_assistant_msgs:
            if st.button("📋 Kirim Balasan Terakhir ke Editor Markdown"):
                st.session_state["md_editor_text"] = last_assistant_msgs[-1]
                st.success("Disalin ke Editor Markdown! Pindah ke menu **📄 Konverter Soal → Excel** lalu klik Proses.")
    with c_opt3:
        if st.button("🗑️ Reset Chat", disabled=not st.session_state["chat_messages"]):
            st.session_state["chat_messages"] = []
            st.rerun()

    quick_prompt = None
    if not st.session_state["chat_messages"]:
        st.caption("Mulai cepat:")
        q1, q2, q3 = st.columns(3)
        with q1:
            if st.button(f"✨ Buatkan 5 soal {exam_type} format .md"):
                quick_prompt = f"Buatkan 5 soal HOTS {profile_now['label']} lengkap dengan opsi A-E, kunci jawaban, dan pembahasan dalam format Markdown siap konversi."
        with q2:
            if st.button(f"📘 Ringkas materi & trik {exam_type}"):
                quick_prompt = f"Berikan ringkasan kisi-kisi topik dan trik cepat menjawab soal {profile_now['label']}."
        with q3:
            if ctx_df is not None:
                if st.button("🔍 Cek ulang kunci tabel soal"):
                    quick_prompt = "Periksa kunci jawaban dan pembahasan pada tabel soal hasil konversi saya. Sebutkan nomor mana saja yang perlu diperbaiki jika ada."
            else:
                if st.button("🛠️ Cara ubah teks soal jadi Markdown"):
                    quick_prompt = f"Bagaimana cara merapikan teks soal {exam_type} mentah dari PDF menjadi format Markdown yang rapi? Berikan contohnya."

    for msg in st.session_state["chat_messages"]:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    typed_prompt = st.chat_input(
        f"Tanya apa saja soal {exam_type}, minta buatkan soal Markdown, atau cek pembahasan...",
        disabled=not bool(api_key.strip()),
    )
    final_prompt = typed_prompt or quick_prompt

    if final_prompt:
        if not api_key.strip():
            st.error("Masukkan Gemini API Key di sidebar terlebih dahulu.")
        else:
            st.session_state["chat_messages"].append({"role": "user", "content": final_prompt})
            with st.chat_message("user"):
                st.markdown(final_prompt)

            with st.chat_message("assistant"):
                with st.spinner(f"Sedang mengetik ({model_name})..."):
                    try:
                        reply = chat_with_gemini(
                            st.session_state["chat_messages"],
                            key=api_key.strip(),
                            model_id=model_name,
                            exam_type=exam_type,
                            context_df=ctx_df if use_table_ctx else None,
                            auto_retry=auto_fallback,
                        )
                        st.markdown(reply)
                        st.session_state["chat_messages"].append({"role": "assistant", "content": reply})
                        st.rerun()
                    except Exception as e:
                        st.error(f"Gagal membalas chat: {e}")
