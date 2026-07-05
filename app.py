from datetime import datetime
import base64
import html
import io
import json
import os
from pathlib import Path
import re
import secrets
import sqlite3
from zipfile import ZIP_DEFLATED, ZipFile

from flask import Flask, Response, jsonify, redirect, render_template, request, session, url_for


BASE_DIR = Path(__file__).resolve().parent
DEFAULT_QUESTION_FILE = BASE_DIR / "questions.json"
DB_FILE = BASE_DIR / "submissions.db"
STATIC_ASSET_DIR = BASE_DIR / "static" / "assets"
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "123456")
NORMAL_POINT = 0.25
TF_SCORE = {4: 1.0, 3: 0.5, 2: 0.25, 1: 0.1, 0: 0.0}
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".gif", ".webp"}

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "doi-secret-key-khi-dua-len-hosting")


def db():
    conn = sqlite3.connect(DB_FILE)
    conn.row_factory = sqlite3.Row
    return conn


def init_db():
    with db() as conn:
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS exams (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                slug TEXT NOT NULL UNIQUE,
                name TEXT NOT NULL,
                duration_minutes INTEGER NOT NULL DEFAULT 45,
                is_open INTEGER NOT NULL DEFAULT 1,
                questions_json TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS submissions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                exam_id INTEGER,
                exam_name TEXT NOT NULL DEFAULT '',
                submitted_at TEXT NOT NULL,
                student_name TEXT NOT NULL,
                score REAL NOT NULL,
                max_score REAL NOT NULL,
                answered INTEGER NOT NULL,
                normal_correct INTEGER NOT NULL,
                true_false_points REAL NOT NULL,
                answers_json TEXT NOT NULL,
                review_json TEXT NOT NULL,
                ip_address TEXT,
                FOREIGN KEY (exam_id) REFERENCES exams(id)
            )
            """
        )
        conn.execute(
            """
            CREATE TABLE IF NOT EXISTS exam_drafts (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                duration_minutes INTEGER NOT NULL DEFAULT 45,
                questions_json TEXT NOT NULL,
                created_at TEXT NOT NULL
            )
            """
        )
        columns = [row[1] for row in conn.execute("PRAGMA table_info(submissions)").fetchall()]
        if "exam_id" not in columns:
            conn.execute("ALTER TABLE submissions ADD COLUMN exam_id INTEGER")
        if "exam_name" not in columns:
            conn.execute("ALTER TABLE submissions ADD COLUMN exam_name TEXT NOT NULL DEFAULT ''")
        ensure_default_exam(conn)


def ensure_default_exam(conn):
    existing = conn.execute("SELECT id FROM exams LIMIT 1").fetchone()
    if existing or not DEFAULT_QUESTION_FILE.exists():
        return
    questions = json.loads(DEFAULT_QUESTION_FILE.read_text(encoding="utf-8"))
    exam = {
        "exam_name": "KT mac dinh",
        "duration_minutes": 45,
        "questions": questions,
    }
    create_exam(conn, exam)


def slugify(text):
    value = re.sub(r"[^A-Za-z0-9]+", "-", text).strip("-").lower()
    return value or "bai-thi"


def unique_slug(conn, name):
    base = slugify(name)
    slug = base
    while conn.execute("SELECT id FROM exams WHERE slug = ?", (slug,)).fetchone():
        slug = f"{base}-{secrets.token_hex(2)}"
    return slug


def validate_exam(exam):
    errors = []
    if not isinstance(exam, dict):
        return ["File de phai la mot JSON object."]
    if not str(exam.get("exam_name", "")).strip():
        errors.append("Thieu exam_name.")
    if not isinstance(exam.get("duration_minutes"), int) or exam.get("duration_minutes", 0) <= 0:
        errors.append("duration_minutes phai la so nguyen duong.")
    questions = exam.get("questions")
    if not isinstance(questions, list) or not questions:
        errors.append("questions phai la danh sach cau hoi.")
        return errors
    for index, question in enumerate(questions, start=1):
        qtype = question.get("type")
        if qtype not in {"multiple_choice", "true_false_group", "fill_blank"}:
            errors.append(f"Cau {index}: type khong hop le.")
        if not str(question.get("question", "")).strip():
            errors.append(f"Cau {index}: thieu noi dung cau hoi.")
        if "answer" not in question:
            errors.append(f"Cau {index}: thieu dap an.")
        if qtype == "multiple_choice" and len(question.get("choices", [])) != 4:
            errors.append(f"Cau {index}: cau ABCD can dung 4 lua chon.")
        if qtype == "true_false_group":
            if len(question.get("statements", [])) != 4:
                errors.append(f"Cau {index}: dung/sai can dung 4 y.")
            if len(question.get("answer", [])) != 4:
                errors.append(f"Cau {index}: dung/sai can dung 4 dap an.")
    return errors


def clean_line(text):
    return " ".join(str(text or "").replace("\xa0", " ").split())


def read_docx_text(file_storage):
    try:
        from docx import Document
    except ImportError as exc:
        raise RuntimeError("Server chua cai python-docx. Hay them python-docx vao requirements.txt roi deploy lai.") from exc
    document = Document(io.BytesIO(file_storage.read()))
    lines = []
    for paragraph in document.paragraphs:
        text = clean_line(paragraph.text)
        if text:
            lines.append(text)
    for table in document.tables:
        for row in table.rows:
            cells = [clean_line(cell.text) for cell in row.cells if clean_line(cell.text)]
            if cells:
                lines.append(" | ".join(cells))
    return lines


def split_question_blocks(lines):
    blocks = []
    current = []
    question_start = re.compile(r"^\s*(câu|cau)\s*\d+", re.IGNORECASE)
    for line in lines:
        if question_start.match(line) and current:
            blocks.append(current)
            current = [line]
        else:
            current.append(line)
    if current:
        blocks.append(current)
    return [block for block in blocks if any(question_start.match(line) for line in block[:2])]


def pop_answer(lines):
    answer = ""
    kept = []
    answer_pattern = re.compile(r"^(đáp\s*án|dap\s*an|answer)\s*[:：\-]?\s*(.*)$", re.IGNORECASE)
    for line in lines:
        match = answer_pattern.match(line)
        if match:
            answer = match.group(2).strip()
        else:
            kept.append(line)
    return kept, answer


def parse_choice_line(line):
    match = re.match(r"^\s*([A-D])\s*[\.\):\-]\s*(.+)$", line)
    if not match:
        return None
    return match.group(1).upper(), match.group(2).strip()


def parse_statement_line(line):
    match = re.match(r"^\s*([a-d])\s*[\.\):\-]\s*(.+)$", line)
    if not match:
        return None
    return match.group(2).strip()


def parse_true_false_answer(answer):
    values = []
    for token in re.split(r"[,;|/\s]+", answer.strip()):
        text = normalize_true_false(token)
        if text in {"\u0110", "S"}:
            values.append(text)
    return values[:4]


def parse_word_questions(file_storage):
    lines = read_docx_text(file_storage)
    questions = []
    for index, block in enumerate(split_question_blocks(lines), start=1):
        block, answer_text = pop_answer(block)
        first = block[0] if block else f"Cau {index}"
        label_match = re.match(r"^\s*((?:Câu|Cau)\s*\d+)[\.\):\-]?\s*(.*)$", first, re.IGNORECASE)
        label = label_match.group(1).strip() if label_match else f"Cau {index}"
        first_text = label_match.group(2).strip() if label_match else first
        body_lines = ([first_text] if first_text else []) + block[1:]

        choices = {}
        statements = []
        question_lines = []
        for line in body_lines:
            choice = parse_choice_line(line)
            statement = parse_statement_line(line)
            if choice:
                choices[choice[0]] = choice[1]
            elif statement:
                statements.append(statement)
            else:
                question_lines.append(line)

        question_text = "\n".join(question_lines).strip() or first
        mc_answer = re.search(r"[A-D]", answer_text.upper())
        tf_answer = parse_true_false_answer(answer_text)
        if len(choices) == 4:
            questions.append({
                "label": label,
                "type": "multiple_choice",
                "question": question_text,
                "choices": [choices.get(letter, "") for letter in ["A", "B", "C", "D"]],
                "answer": mc_answer.group(0) if mc_answer else "",
                "images": [],
            })
        elif len(statements) >= 4:
            questions.append({
                "label": label,
                "type": "true_false_group",
                "question": question_text,
                "statements": statements[:4],
                "answer": tf_answer if len(tf_answer) == 4 else ["", "", "", ""],
                "images": [],
            })
        else:
            questions.append({
                "label": label,
                "type": "fill_blank",
                "question": question_text,
                "answer": answer_text.strip(),
                "images": [],
            })
    return questions


def create_draft(conn, name, duration_minutes, questions):
    created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    cursor = conn.execute(
        """
        INSERT INTO exam_drafts (name, duration_minutes, questions_json, created_at)
        VALUES (?, ?, ?, ?)
        """,
        (name, int(duration_minutes), json.dumps(questions, ensure_ascii=False), created_at),
    )
    return cursor.lastrowid


def get_draft(draft_id):
    with db() as conn:
        return conn.execute("SELECT * FROM exam_drafts WHERE id = ?", (draft_id,)).fetchone()


def save_draft_questions(draft_id, questions):
    with db() as conn:
        conn.execute("UPDATE exam_drafts SET questions_json = ? WHERE id = ?", (json.dumps(questions, ensure_ascii=False), draft_id))


def create_exam(conn, exam, slug=None):
    name = str(exam["exam_name"]).strip()
    slug = slug or unique_slug(conn, name)
    created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    conn.execute(
        """
        INSERT INTO exams (slug, name, duration_minutes, is_open, questions_json, created_at)
        VALUES (?, ?, ?, ?, ?, ?)
        """,
        (
            slug,
            name,
            int(exam["duration_minutes"]),
            1,
            json.dumps(exam["questions"], ensure_ascii=False),
            created_at,
        ),
    )
    return slug


def safe_asset_name(filename):
    value = str(filename or "").replace("\\", "/").strip("/")
    parts = []
    for part in value.split("/"):
        if not part or part in {".", ".."}:
            continue
        if part.lower() == "assets":
            continue
        clean = re.sub(r"[^A-Za-z0-9._-]+", "_", part)
        if clean:
            parts.append(clean)
    if not parts:
        return ""
    return "/".join(parts)


def load_exam_package(file_storage):
    data = file_storage.read()
    with ZipFile(io.BytesIO(data)) as package:
        files = [item for item in package.infolist() if not item.is_dir()]
        json_file = next((item for item in files if Path(item.filename).name.lower() == "exam.json"), None)
        if json_file is None:
            json_file = next((item for item in files if Path(item.filename).suffix.lower() == ".json"), None)
        if json_file is None:
            raise ValueError("Trong ZIP phai co file exam.json.")

        exam = json.loads(package.read(json_file).decode("utf-8-sig"))
        assets = {}
        for item in files:
            suffix = Path(item.filename).suffix.lower()
            if suffix not in IMAGE_EXTENSIONS:
                continue
            safe_name = safe_asset_name(item.filename)
            if not safe_name:
                continue
            assets[safe_name] = package.read(item)
    return exam, assets


def save_exam_assets(exam, assets, slug):
    target_dir = STATIC_ASSET_DIR / slug
    target_dir.mkdir(parents=True, exist_ok=True)
    saved_names = set()
    for safe_name, content in assets.items():
        target = target_dir / safe_name
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(content)
        saved_names.add(safe_name)

    missing = []
    for question in exam.get("questions", []):
        new_images = []
        for image in question.get("images", []) or []:
            safe_name = safe_asset_name(image)
            if not safe_name:
                continue
            if safe_name not in saved_names:
                missing.append(image)
                continue
            new_images.append(f"assets/{slug}/{safe_name}")
        question["images"] = new_images
    return missing


def get_exam(slug):
    with db() as conn:
        return conn.execute("SELECT * FROM exams WHERE slug = ?", (slug,)).fetchone()


def get_exam_by_id(exam_id):
    with db() as conn:
        return conn.execute("SELECT * FROM exams WHERE id = ?", (exam_id,)).fetchone()


def exam_questions(exam):
    return json.loads(exam["questions_json"])


def public_questions(exam):
    items = []
    for question in exam_questions(exam):
        item = {
            "label": question.get("label", ""),
            "type": question["type"],
            "question": question["question"],
        }
        if question["type"] == "multiple_choice":
            item["choices"] = question["choices"]
        if question["type"] == "true_false_group":
            item["statements"] = question["statements"]
        if question.get("images"):
            item["images"] = ["/static/" + image.replace("assets/", "assets/") for image in question["images"]]
        items.append(item)
    return items


def normalize_true_false(value):
    text = str(value or "").strip().upper()
    if text in {"\u0110", "D", "TRUE", "T", "DUNG", "\u0110UNG", "\u0110\u00daNG"}:
        return "\u0110"
    if text in {"S", "FALSE", "F", "SAI"}:
        return "S"
    return text


def normalize_answer(value, question_type):
    if question_type == "true_false_group":
        return normalize_true_false(value)
    if question_type == "multiple_choice":
        return str(value or "").strip().upper()
    return " ".join(str(value or "").strip().lower().split())


def format_answer(answer):
    if isinstance(answer, list):
        return ", ".join(f"{chr(ord('a') + index)}:{item or '-'}" for index, item in enumerate(answer))
    return answer or "-"


def count_true_false_group_correct(selected, correct):
    selected = selected or [None, None, None, None]
    count = 0
    for selected_item, correct_item in zip(selected, correct):
        if selected_item and normalize_true_false(selected_item) == normalize_true_false(correct_item):
            count += 1
    return count


def grade(exam, answers):
    questions = exam_questions(exam)
    normal_correct = 0
    true_false_points = 0.0
    review = []
    for index, question in enumerate(questions):
        selected = answers[index] if index < len(answers) else None
        label = question.get("label", f"Cau {index + 1}")
        if question["type"] == "true_false_group":
            correct_count = count_true_false_group_correct(selected, question["answer"])
            item_score = TF_SCORE.get(correct_count, 0.0)
            true_false_points += item_score
            review.append({"label": label, "type": question["type"], "selected": format_answer(selected), "correct": format_answer(question["answer"]), "result": f"{correct_count}/4", "score": item_score})
        else:
            is_correct = normalize_answer(selected, question["type"]) == normalize_answer(question["answer"], question["type"])
            if is_correct:
                normal_correct += 1
            review.append({"label": label, "type": question["type"], "selected": selected or "-", "correct": question["answer"], "result": "Dung" if is_correct else "Sai", "score": NORMAL_POINT if is_correct else 0.0})
    answered = sum(1 for answer in answers if answer and (not isinstance(answer, list) or any(answer)))
    normal_total = sum(1 for question in questions if question["type"] != "true_false_group")
    true_false_total = sum(1 for question in questions if question["type"] == "true_false_group")
    max_score = normal_total * NORMAL_POINT + true_false_total
    score = normal_correct * NORMAL_POINT + true_false_points
    return {"score": round(score, 2), "max_score": round(max_score, 2), "answered": answered, "normal_correct": normal_correct, "true_false_points": round(true_false_points, 2), "review": review}


def require_admin():
    return session.get("admin_ok") is True


@app.route("/")
def index():
    with db() as conn:
        exams = conn.execute("SELECT * FROM exams WHERE is_open = 1 ORDER BY id DESC").fetchall()
    return render_template("exam_list.html", exams=exams)


@app.route("/exam/<slug>")
def student_page(slug):
    exam = get_exam(slug)
    if not exam:
        return "Khong tim thay bai thi.", 404
    if not exam["is_open"]:
        return "Bai thi dang dong.", 403
    return render_template("student.html", questions=public_questions(exam), exam=exam)


@app.post("/exam/<slug>/submit")
def submit(slug):
    exam = get_exam(slug)
    if not exam or not exam["is_open"]:
        return jsonify({"error": "Bai thi khong ton tai hoac da dong."}), 404
    data = request.get_json(force=True)
    student_name = str(data.get("student_name", "")).strip()
    answers = data.get("answers", [])
    if not student_name:
        return jsonify({"error": "Vui long nhap ho ten."}), 400
    result = grade(exam, answers)
    submitted_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with db() as conn:
        cursor = conn.execute(
            """
            INSERT INTO submissions (
                exam_id, exam_name, submitted_at, student_name, score, max_score, answered,
                normal_correct, true_false_points, answers_json, review_json, ip_address
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (exam["id"], exam["name"], submitted_at, student_name, result["score"], result["max_score"], result["answered"], result["normal_correct"], result["true_false_points"], json.dumps(answers, ensure_ascii=False), json.dumps(result["review"], ensure_ascii=False), request.headers.get("X-Forwarded-For", request.remote_addr)),
        )
        submission_id = cursor.lastrowid
    return jsonify({"submission_id": submission_id, "score": result["score"], "max_score": result["max_score"], "message": "Da nop bai thanh cong."})


@app.route("/admin/login", methods=["GET", "POST"])
def admin_login():
    error = ""
    if request.method == "POST":
        if request.form.get("password") == ADMIN_PASSWORD:
            session["admin_ok"] = True
            return redirect(url_for("admin"))
        error = "Sai mat khau."
    return render_template("login.html", error=error)


@app.route("/admin/logout")
def admin_logout():
    session.clear()
    return redirect(url_for("admin_login"))


@app.route("/admin", methods=["GET", "POST"])
def admin():
    if not require_admin():
        return redirect(url_for("admin_login"))
    message = ""
    errors = []
    if request.method == "POST":
        file = request.files.get("exam_file")
        if not file or not file.filename:
            errors.append("Vui long chon file ZIP de upload.")
        else:
            try:
                if not file.filename.lower().endswith(".zip"):
                    raise ValueError("Hay upload file .zip gom exam.json va thu muc assets.")
                exam, assets = load_exam_package(file)
                errors = validate_exam(exam)
                if not errors:
                    with db() as conn:
                        slug = unique_slug(conn, exam["exam_name"])
                        missing_images = save_exam_assets(exam, assets, slug)
                        create_exam(conn, exam, slug=slug)
                    message = f"Da tao bai thi: {exam['exam_name']}."
                    if missing_images:
                        message += " Mot so anh trong JSON khong thay trong ZIP: " + ", ".join(missing_images)
            except Exception as exc:
                errors.append(f"Khong doc duoc goi de ZIP: {exc}")
    selected_exam = request.args.get("exam", "")
    with db() as conn:
        exams = conn.execute("SELECT e.*, COUNT(s.id) AS submission_count FROM exams e LEFT JOIN submissions s ON s.exam_id = e.id GROUP BY e.id ORDER BY e.id DESC").fetchall()
        if selected_exam:
            submissions = conn.execute("SELECT * FROM submissions WHERE exam_id = ? ORDER BY id DESC", (selected_exam,)).fetchall()
        else:
            submissions = conn.execute("SELECT * FROM submissions ORDER BY id DESC").fetchall()
    return render_template("admin.html", exams=exams, submissions=submissions, selected_exam=selected_exam, message=message, errors=errors)


@app.post("/admin/upload-word")
def upload_word():
    if not require_admin():
        return redirect(url_for("admin_login"))
    file = request.files.get("word_file")
    if not file or not file.filename:
        return redirect(url_for("admin"))
    if not file.filename.lower().endswith(".docx"):
        return "Vui long upload file Word .docx.", 400
    exam_name = request.form.get("exam_name") or Path(file.filename).stem
    duration = int(request.form.get("duration_minutes") or 45)
    try:
        questions = parse_word_questions(file)
    except Exception as exc:
        return f"Khong doc duoc file Word: {exc}", 400
    if not questions:
        return "Khong tim thay cau hoi. Hay kiem tra cac cau co bat dau bang 'Cau 1' hoac 'Cau 1.'.", 400
    with db() as conn:
        draft_id = create_draft(conn, exam_name, duration, questions)
    return redirect(url_for("edit_draft", draft_id=draft_id))


@app.route("/admin/draft/<int:draft_id>", methods=["GET", "POST"])
def edit_draft(draft_id):
    if not require_admin():
        return redirect(url_for("admin_login"))
    draft = get_draft(draft_id)
    if draft is None:
        return "Khong tim thay ban nhap.", 404
    errors = []
    questions = json.loads(draft["questions_json"])
    if request.method == "POST":
        exam_name = request.form.get("exam_name", draft["name"]).strip() or draft["name"]
        duration = int(request.form.get("duration_minutes") or draft["duration_minutes"])
        try:
            questions = json.loads(request.form.get("questions_json", "[]"))
        except json.JSONDecodeError:
            errors.append("Du lieu cau hoi khong hop le.")
        exam = {"exam_name": exam_name, "duration_minutes": duration, "questions": questions}
        errors.extend(validate_exam(exam))
        if not errors:
            with db() as conn:
                create_exam(conn, exam)
                conn.execute("DELETE FROM exam_drafts WHERE id = ?", (draft_id,))
            return redirect(url_for("admin"))
    return render_template("draft_editor.html", draft=draft, questions=questions, questions_json=json.dumps(questions, ensure_ascii=False), errors=errors)


@app.post("/admin/draft/<int:draft_id>/image")
def upload_draft_image(draft_id):
    if not require_admin():
        return jsonify({"error": "Chua dang nhap."}), 403
    draft = get_draft(draft_id)
    if draft is None:
        return jsonify({"error": "Khong tim thay ban nhap."}), 404
    data = request.get_json(force=True)
    image_data = str(data.get("image", ""))
    question_index = int(data.get("question_index", -1))
    questions = json.loads(draft["questions_json"])
    if question_index < 0 or question_index >= len(questions):
        return jsonify({"error": "Cau hoi khong hop le."}), 400
    match = re.match(r"^data:image/(png|jpeg|jpg|webp);base64,(.+)$", image_data)
    if not match:
        return jsonify({"error": "Hay dan anh vao o mau xam."}), 400
    ext = "jpg" if match.group(1) == "jpeg" else match.group(1)
    content = base64.b64decode(match.group(2))
    folder = f"draft_{draft_id}"
    filename = f"cau_{question_index + 1}_{secrets.token_hex(4)}.{ext}"
    target_dir = STATIC_ASSET_DIR / folder
    target_dir.mkdir(parents=True, exist_ok=True)
    (target_dir / filename).write_bytes(content)
    path = f"assets/{folder}/{filename}"
    questions[question_index].setdefault("images", []).append(path)
    save_draft_questions(draft_id, questions)
    return jsonify({"path": path, "url": "/static/" + path})


@app.post("/admin/exam/<int:exam_id>/toggle")
def toggle_exam(exam_id):
    if not require_admin():
        return redirect(url_for("admin_login"))
    with db() as conn:
        exam = conn.execute("SELECT * FROM exams WHERE id = ?", (exam_id,)).fetchone()
        if exam:
            conn.execute("UPDATE exams SET is_open = ? WHERE id = ?", (0 if exam["is_open"] else 1, exam_id))
    return redirect(url_for("admin"))


@app.route("/admin/submission/<int:submission_id>")
def admin_submission(submission_id):
    if not require_admin():
        return redirect(url_for("admin_login"))
    with db() as conn:
        submission = conn.execute("SELECT * FROM submissions WHERE id = ?", (submission_id,)).fetchone()
    if submission is None:
        return "Khong tim thay bai nop.", 404
    return render_template("submission_detail.html", submission=submission, review=json.loads(submission["review_json"]))


def cell_ref(row_index, col_index):
    letters = ""
    col = col_index
    while col:
        col, remainder = divmod(col - 1, 26)
        letters = chr(65 + remainder) + letters
    return f"{letters}{row_index}"


def sheet_xml(rows):
    xml_rows = []
    for row_index, row in enumerate(rows, start=1):
        cells = []
        for col_index, value in enumerate(row, start=1):
            ref = cell_ref(row_index, col_index)
            text = html.escape("" if value is None else str(value))
            cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>')
        xml_rows.append(f'<row r="{row_index}">{"".join(cells)}</row>')
    return '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + "".join(xml_rows) + '</sheetData></worksheet>'


def safe_sheet_name(name, used_names):
    cleaned = re.sub(r"[\[\]\:\*\?\/\\]", "_", name).strip() or "Hoc sinh"
    cleaned = cleaned[:31]
    candidate = cleaned
    suffix = 2
    while candidate.lower() in used_names:
        suffix_text = f" {suffix}"
        candidate = cleaned[:31 - len(suffix_text)] + suffix_text
        suffix += 1
    used_names.add(candidate.lower())
    return candidate


def make_xlsx(sheets):
    import io
    output = io.BytesIO()
    with ZipFile(output, "w", ZIP_DEFLATED) as xlsx:
        xlsx.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
        content_types = ['<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>']
        workbook_sheets = []
        workbook_rels = []
        for index, (name, rows) in enumerate(sheets, start=1):
            workbook_sheets.append(f'<sheet name="{html.escape(name)}" sheetId="{index}" r:id="rId{index}"/>')
            workbook_rels.append(f'<Relationship Id="rId{index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{index}.xml"/>')
            content_types.append(f'<Override PartName="/xl/worksheets/sheet{index}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
            xlsx.writestr(f"xl/worksheets/sheet{index}.xml", sheet_xml(rows))
        xlsx.writestr("xl/workbook.xml", '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>' + "".join(workbook_sheets) + "</sheets></workbook>")
        xlsx.writestr("xl/_rels/workbook.xml.rels", '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(workbook_rels) + "</Relationships>")
        xlsx.writestr("[Content_Types].xml", "".join(content_types) + "</Types>")
    output.seek(0)
    return output.read()


@app.route("/admin/export.xlsx")
def export_xlsx():
    if not require_admin():
        return redirect(url_for("admin_login"))
    selected_exam = request.args.get("exam", "")
    with db() as conn:
        if selected_exam:
            rows = conn.execute("SELECT * FROM submissions WHERE exam_id = ? ORDER BY id ASC", (selected_exam,)).fetchall()
        else:
            rows = conn.execute("SELECT * FROM submissions ORDER BY id ASC").fetchall()
    summary = [["Bai thi", "Thoi gian", "Ho ten", "Diem", "Diem toi da", "So cau da tra loi"]]
    detail = [["Bai thi", "Thoi gian", "Ho ten", "Cau", "Loai", "Tra loi", "Dap an", "Ket qua", "Diem cau"]]
    student_sheets = []
    used_names = {"tong hop", "chi tiet"}
    for row in rows:
        summary.append([row["exam_name"], row["submitted_at"], row["student_name"], row["score"], row["max_score"], row["answered"]])
        student_rows = [["Bai thi", row["exam_name"]], ["Ho ten", row["student_name"]], ["Thoi gian", row["submitted_at"]], ["Diem", f"{row['score']}/{row['max_score']}"], [], ["Cau", "Loai", "Tra loi", "Dap an", "Ket qua", "Diem cau"]]
        for item in json.loads(row["review_json"]):
            detail.append([row["exam_name"], row["submitted_at"], row["student_name"], item["label"], item["type"], item["selected"], item["correct"], item["result"], item["score"]])
            student_rows.append([item["label"], item["type"], item["selected"], item["correct"], item["result"], item["score"]])
        student_sheets.append((safe_sheet_name(row["student_name"], used_names), student_rows))
    data = make_xlsx([("Tong hop", summary), ("Chi tiet", detail), *student_sheets])
    return Response(data, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", headers={"Content-Disposition": "attachment; filename=teacher_results.xlsx"})


init_db()


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=True)
