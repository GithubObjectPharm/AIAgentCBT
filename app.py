from flask import Flask, request, jsonify, render_template, redirect, url_for
from werkzeug.utils import secure_filename
from pptx import Presentation
from docx import Document
import os, uuid

app = Flask(__name__, template_folder="templates")
app.config["UPLOAD_FOLDER"] = "uploads"
os.makedirs("uploads", exist_ok=True)

# Store questions in memory by file_id
session_questions = {}


# ---------- Parsing helpers ----------

def parse_block(block_text: str):
    """Parse one MCQ block (question + options + answer)."""
    lines = [l.strip() for l in block_text.split("\n") if l.strip()]
    if not lines:
        return None

    question = None
    options = []
    answer = None

    for line in lines:
        lower = line.lower()

        # Question line usually starts with "1." / "2." etc.
        if question is None and (lower[0].isdigit() and "." in lower):
            question = line
            continue

        # Options: a. / b. / c. / d. (any case)
        if lower.startswith(("a.", "a)")) or lower.startswith(("b.", "b)")) \
           or lower.startswith(("c.", "c)")) or lower.startswith(("d.", "d)")):
            options.append(line)
            continue

        # Answer line: "Answer: c"
        if lower.startswith("answer:"):
            answer = line.split(":", 1)[1].strip()
            continue

    if question and options:
        return {
            "question": question,
            "options": options,
            "answer": answer  # may be None
        }
    return None


def extract_from_docx(path: str):
    doc = Document(path)
    text = "\n".join(p.text for p in doc.paragraphs)

    # Your file uses '---' as separator; fall back to big gaps if not present
    blocks = text.split("---")
    if len(blocks) == 1:
        blocks = text.split("\n\n\n")

    mcqs = []
    for block in blocks:
        parsed = parse_block(block)
        if parsed:
            mcqs.append(parsed)
    return mcqs


def extract_from_pptx(path: str):
    prs = Presentation(path)
    mcqs = []
    for slide in prs.slides:
        txt = ""
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                txt += shape.text + "\n"
        parsed = parse_block(txt)
        if parsed:
            mcqs.append(parsed)
    return mcqs


# ---------- Routes ----------

@app.route("/")
def upload_page():
    return render_template("upload.html")


@app.route("/process-upload", methods=["POST"])
def process_upload():
    file = request.files["file"]
    filename = secure_filename(file.filename)
    filepath = os.path.join(app.config["UPLOAD_FOLDER"], filename)
    file.save(filepath)

    ext = filename.lower().rsplit(".", 1)[-1]

    if ext == "docx":
        questions = extract_from_docx(filepath)
    elif ext == "pptx":
        questions = extract_from_pptx(filepath)
    else:
        return "Unsupported file type. Use DOCX or PPTX.", 400

    if not questions:
        # Still allow going to exam page, but JS will show "no questions"
        questions = []

    file_id = str(uuid.uuid4())
    session_questions[file_id] = questions

    return redirect(url_for("exam_page", file_id=file_id))


@app.route("/exam")
def exam_page():
    return render_template("exam.html")


@app.route("/questions")
def get_questions():
    file_id = request.args.get("file_id")
    return jsonify(session_questions.get(file_id, []))


if __name__ == "__main__":
    app.run(debug=True)
