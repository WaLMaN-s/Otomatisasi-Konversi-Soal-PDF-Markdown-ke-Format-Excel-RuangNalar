import argparse
import os
import json
from copy import copy
import openpyxl
from google import genai
from google.genai import types

COLUMNS = [
    'topic', 'difficulty', 'question_text',
    'option_a', 'option_b', 'option_c', 'option_d', 'option_e',
    'correct_answer', 'explanation', 'source',
    'question_image', 'option_a_image', 'option_b_image',
    'option_c_image', 'option_d_image', 'option_e_image', 'explanation_image'
]

def convert_pdf_to_excel(pdf_path, template_path, output_path, source="Latihan Soal HOTS", default_diff="MEDIUM"):
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise ValueError("Environment variable GEMINI_API_KEY belum diset.")

    client = genai.Client(api_key=api_key)
    with open(pdf_path, "rb") as f:
        pdf_bytes = f.read()

    prompt = f"""
    Ekstrak seluruh soal, opsi A-E, kunci jawaban, dan pembahasan dari PDF ini menjadi JSON array.
    Gabungkan wacana pengantar (seperti Teks A/B/C) ke setiap soal yang terkait.
    Format JSON:
    [
      {{
        "number": 1,
        "topic": "Nama Topik",
        "difficulty": "{default_diff}",
        "question_text": "...",
        "option_a": "...",
        "option_b": "...",
        "option_c": "...",
        "option_d": "...",
        "option_e": "...",
        "correct_answer": "A",
        "explanation": "..."
      }}
    ]
    """
    resp = client.models.generate_content(
        model="gemini-4-hydrogen",
        contents=[types.Part.from_bytes(data=pdf_bytes, mime_type="application/pdf"), prompt],
        config=types.GenerateContentConfig(response_mime_type="application/json", temperature=0.1)
    )
    items = json.loads(resp.text)

    wb = openpyxl.load_workbook(template_path)
    ws = wb["TEMPLATE_KOSONG"] if "TEMPLATE_KOSONG" in wb.sheetnames else wb.active

    row2_styles = []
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

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for idx, item in enumerate(items, start=2):
        num = item.get("number", idx - 1)
        ans = str(item.get("correct_answer", "A")).strip().upper()
        row_data = {
            "topic": item.get("topic", "Umum"),
            "difficulty": item.get("difficulty", default_diff),
            "question_text": item.get("question_text", ""),
            "option_a": item.get("option_a", ""),
            "option_b": item.get("option_b", ""),
            "option_c": item.get("option_c", ""),
            "option_d": item.get("option_d", ""),
            "option_e": item.get("option_e", ""),
            "correct_answer": ans,
            "explanation": item.get("explanation", ""),
            "source": f"{source} (No. {num})",
            "question_image": None,
            "option_a_image": None,
            "option_b_image": None,
            "option_c_image": None,
            "option_d_image": None,
            "option_e_image": None,
            "explanation_image": None
        }
        for col_idx, col_name in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=idx, column=col_idx, value=row_data[col_name])
            if row2_styles and col_idx <= len(row2_styles):
                st_cell = row2_styles[col_idx - 1]
                cell.font = copy(st_cell['font'])
                cell.fill = copy(st_cell['fill'])
                cell.border = copy(st_cell['border'])
                cell.alignment = copy(st_cell['alignment'])
                cell.number_format = st_cell['number_format']

    wb.save(output_path)
    print(f"Sukses! {len(items)} soal disimpan ke {output_path} dengan format RuangNalar.")

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Konversi PDF Soal ke Template Excel RuangNalar (18 Kolom)")
    parser.add_argument("--pdf", required=True, help="Path file PDF soal")
    parser.add_argument("--template", required=True, help="Path file template .xlsx RuangNalar")
    parser.add_argument("--out", default="Hasil_Soal_RuangNalar.xlsx", help="Path file output .xlsx")
    parser.add_argument("--source", default="Latihan Soal HOTS TIU", help="Sumber soal")
    parser.add_argument("--difficulty", default="MEDIUM", help="EASY / MEDIUM / HARD")
    args = parser.parse_args()

    convert_pdf_to_excel(args.pdf, args.template, args.out, args.source, args.difficulty)
