import os
import re
import json
from flask import Flask, render_template, request, redirect, url_for, send_file
from dotenv import load_dotenv
from gigachat import GigaChat
from docx import Document
from PyPDF2 import PdfReader

load_dotenv()
GIGACHAT_CLIENT_SECRET = os.getenv("GIGACHAT_CLIENT_SECRET")

app = Flask(__name__)

UPLOAD_FOLDER = "uploads"
GENERATED_FOLDER = "generated"
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(GENERATED_FOLDER, exist_ok=True)

# =================== HELPERS ===================

def get_opposite_role(role):
    pairs = {
        "Поставщик": "Покупатель",
        "Покупатель": "Поставщик",
        "Заказчик": "Исполнитель",
        "Исполнитель": "Заказчик",
        "Арендодатель": "Арендатор",
        "Арендатор": "Арендодатель",
    }
    return pairs.get(role, "Другая сторона")

def extract_text(path):
    if path.endswith(".docx"):
        doc = Document(path)
        return "\n".join(p.text for p in doc.paragraphs if p.text.strip())
    if path.endswith(".pdf"):
        reader = PdfReader(path)
        return "".join(page.extract_text() or "" for page in reader.pages)
    return ""

def extract_contract_meta(text):
    number_match = re.search(r"№\s*([\w\-\/]+)", text)
    date_match = re.search(r"от\s*(\d{1,2}\.\d{1,2}\.\d{4})", text)
    return {
        "number": number_match.group(1) if number_match else "______",
        "date": date_match.group(1) if date_match else "______",
    }

def extract_clause_text(contract_text, clause_number):
    if not clause_number:
        return ""

    stripped_number = clause_number.strip().rstrip(".")
    escaped = re.escape(stripped_number)

    lines = contract_text.split("\n")
    result = []
    capturing = False
    current_depth = stripped_number.count(".") + 1

    start_pattern = re.compile(r"^\s*" + escaped + r"(?=[\.\s]|$)(?!\d)")
    next_clause_pattern = re.compile(r"^\s*(\d+(?:\.\d+)*)[.\s]")

    for line in lines:
        if not capturing:
            if start_pattern.match(line):
                capturing = True
                result.append(line.strip())
        else:
            m = next_clause_pattern.match(line)
            if m:
                found_num = m.group(1).rstrip(".")
                if found_num.count(".") + 1 <= current_depth and found_num != stripped_number:
                    break
            result.append(line.strip())

    return " ".join(r for r in result if r).strip()

def enrich_with_contract_text(data, contract_text):
    enriched = []
    for item in data:
        number = item.get("number", "").strip()
        extracted = extract_clause_text(contract_text, number)
        if extracted:
            item["original"] = extracted
        enriched.append(item)
    return enriched

# =================== AI ===================

def analyze_contract(text, role):
    prompt = f"""
Ты старший юрист по договорному праву РФ.
Проанализируй ВЕСЬ договор с позиции стороны: {role}.

Найди ВСЕ пункты договора, которые невыгодны, рискованны или ущемляют права стороны {role}.
Не ограничивай количество — включи каждый спорный или невыгодный пункт.

Для каждого такого пункта верни объект в JSON-массиве:
- "number": точный номер пункта из договора (например "3.2", "5.1.4")
- "original": дословный оригинальный текст этого пункта из договора
- "proposal": новая редакция пункта, защищающая интересы {role}
- "comment": краткое юридическое обоснование (1-2 предложения)

Верни ТОЛЬКО валидный JSON-массив. Никакого текста вне JSON. Никаких markdown-блоков.

Договор:
{text[:14000]}
"""
    try:
        with GigaChat(
            credentials=GIGACHAT_CLIENT_SECRET,
            scope="GIGACHAT_API_PERS",
            verify_ssl_certs=False,
            timeout=300,
        ) as giga:
            response = giga.chat({
                "messages": [{"role": "user", "content": prompt}],
                "temperature": 0.2,
                "max_tokens": 4000,
            })

        content = response.choices[0].message.content.strip()
        start = content.find("[")
        end = content.rfind("]") + 1
        if start == -1 or end <= 0:
            return []
        return json.loads(content[start:end])
    except Exception as e:
        print("GigaChat ERROR:", e)
        return []

# =================== WORD GENERATION ===================

def generate_protocol(data, meta, filepath, title):
    doc = Document()
    doc.add_heading(title, level=1)
    doc.add_paragraph(f"к договору № {meta['number']} от {meta['date']}")
    doc.add_paragraph("")

    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"

    headers = ["№ пункта", "Оригинальная редакция", "Предлагаемая редакция", "Комментарий"]
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True

    for item in data:
        row = table.add_row().cells
        row[0].text = item.get("number", "")
        row[1].text = item.get("original", "")
        row[2].text = item.get("proposal", "")
        row[3].text = item.get("comment", "")

    doc.save(filepath)

def generate_comparison(main_data, counter_data, meta, filepath, main_role, counter_role):
    doc = Document()
    doc.add_heading("Сравнение редакций", level=1)
    doc.add_paragraph(f"к договору № {meta['number']} от {meta['date']}")
    doc.add_paragraph("")

    table = doc.add_table(rows=1, cols=5)
    table.style = "Table Grid"

    headers = ["№ пункта", "Оригинал", f"Редакция ({main_role})", f"Редакция ({counter_role})", "Комментарий"]
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = h
        cell.paragraphs[0].runs[0].bold = True

    main_dict = {item.get("number"): item for item in main_data}
    counter_dict = {item.get("number"): item for item in counter_data}
    all_numbers = list(dict.fromkeys(
        [item.get("number") for item in main_data] +
        [item.get("number") for item in counter_data]
    ))

    for number in all_numbers:
        m = main_dict.get(number, {})
        c = counter_dict.get(number, {})
        row = table.add_row().cells
        row[0].text = number
        row[1].text = m.get("original") or c.get("original", "")
        row[2].text = m.get("proposal", "—")
        row[3].text = c.get("proposal", "—")
        row[4].text = m.get("comment") or c.get("comment", "")

    doc.save(filepath)

# =================== ROUTES ===================

@app.route("/", methods=["GET"])
def index():
    return render_template("index.html")

@app.route("/upload", methods=["POST"])
def upload():
    file = request.files.get("contract")
    role = request.form.get("role", "Заказчик")

    if not file or file.filename == "":
        return "Файл не загружен", 400

    filepath = os.path.join(UPLOAD_FOLDER, file.filename)
    file.save(filepath)

    text = extract_text(filepath)
    if not text.strip():
        return "Не удалось извлечь текст из файла", 400

    meta = extract_contract_meta(text)
    opposite_role = get_opposite_role(role)

    main_data = analyze_contract(text, role)
    counter_data = analyze_contract(text, opposite_role)

    main_data = enrich_with_contract_text(main_data, text)
    counter_data = enrich_with_contract_text(counter_data, text)

    with open("analysis_main.json", "w", encoding="utf-8") as f:
        json.dump(main_data, f, ensure_ascii=False, indent=2)
    with open("analysis_counter.json", "w", encoding="utf-8") as f:
        json.dump(counter_data, f, ensure_ascii=False, indent=2)
    with open("contract_meta.json", "w", encoding="utf-8") as f:
        json.dump({"meta": meta, "role": role, "opposite_role": opposite_role}, f, ensure_ascii=False, indent=2)

    generate_protocol(main_data, meta,
                      os.path.join(GENERATED_FOLDER, "protocol_main.docx"),
                      f"Протокол разногласий ({role})")

    generate_protocol(counter_data, meta,
                      os.path.join(GENERATED_FOLDER, "protocol_counter.docx"),
                      f"Встречный протокол разногласий ({opposite_role})")

    generate_comparison(main_data, counter_data, meta,
                        os.path.join(GENERATED_FOLDER, "comparison.docx"),
                        role, opposite_role)

    return redirect(url_for("result"))

@app.route("/result")
def result():
    try:
        with open("contract_meta.json", encoding="utf-8") as f:
            meta_info = json.load(f)
    except Exception:
        return redirect(url_for("index"))
    return render_template("result.html",
                           meta=meta_info["meta"],
                           role=meta_info["role"],
                           opposite_role=meta_info["opposite_role"])

@app.route("/protocol/main")
def view_main():
    try:
        with open("analysis_main.json", encoding="utf-8") as f:
            data = json.load(f)
        with open("contract_meta.json", encoding="utf-8") as f:
            meta_info = json.load(f)
    except Exception:
        return redirect(url_for("index"))
    return render_template("protocol_main.html",
                           data=data,
                           meta=meta_info["meta"],
                           role=meta_info["role"])

@app.route("/protocol/counter")
def view_counter():
    try:
        with open("analysis_counter.json", encoding="utf-8") as f:
            data = json.load(f)
        with open("contract_meta.json", encoding="utf-8") as f:
            meta_info = json.load(f)
    except Exception:
        return redirect(url_for("index"))
    return render_template("protocol_counter.html",
                           data=data,
                           meta=meta_info["meta"],
                           opposite_role=meta_info["opposite_role"])

@app.route("/protocol/comparison")
def view_comparison():
    try:
        with open("analysis_main.json", encoding="utf-8") as f:
            main_data = json.load(f)
        with open("analysis_counter.json", encoding="utf-8") as f:
            counter_data = json.load(f)
        with open("contract_meta.json", encoding="utf-8") as f:
            meta_info = json.load(f)
    except Exception:
        return redirect(url_for("index"))

    main_dict = {item.get("number"): item for item in main_data}
    counter_dict = {item.get("number"): item for item in counter_data}
    all_numbers = list(dict.fromkeys(
        [item.get("number") for item in main_data] +
        [item.get("number") for item in counter_data]
    ))
    rows = []
    for number in all_numbers:
        m = main_dict.get(number, {})
        c = counter_dict.get(number, {})
        rows.append({
            "number": number,
            "original": m.get("original") or c.get("original", ""),
            "main_proposal": m.get("proposal", "—"),
            "counter_proposal": c.get("proposal", "—"),
            "comment": m.get("comment") or c.get("comment", ""),
        })

    return render_template("comparison.html",
                           rows=rows,
                           meta=meta_info["meta"],
                           role=meta_info["role"],
                           opposite_role=meta_info["opposite_role"])

@app.route("/download/<doctype>")
def download(doctype):
    files = {
        "main":       ("protocol_main.docx",    "Протокол_разногласий.docx"),
        "counter":    ("protocol_counter.docx", "Встречный_протокол_разногласий.docx"),
        "comparison": ("comparison.docx",        "Сравнение_редакций.docx"),
    }
    if doctype not in files:
        return "Файл не найден", 404
    internal, display = files[doctype]
    path = os.path.join(GENERATED_FOLDER, internal)
    if not os.path.exists(path):
        return "Файл ещё не создан. Сначала загрузите договор.", 404
    return send_file(path, as_attachment=True, download_name=display)

if __name__ == "__main__":
    app.run(debug=True)