from flask import Flask, render_template, request, jsonify, session, send_file
from flask_sqlalchemy import SQLAlchemy
from anthropic import Anthropic
from dotenv import load_dotenv
import os
import io
import re
import PyPDF2
import docx
import json
import uuid
import subprocess
import sys
import tempfile
from datetime import datetime, timezone, date
from pptx import Presentation
from docx import Document as DocxDocument
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch

load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv("SECRET_KEY", "dev-secret-key-change-me")
app.config["SQLALCHEMY_DATABASE_URI"] = "sqlite:///studyholics.db"
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
db = SQLAlchemy(app)
client = Anthropic(api_key=os.getenv("ANTHROPIC_API_KEY"))

DAILY_LIMIT = 40


class Notebook(db.Model):
    id = db.Column(db.String, primary_key=True)
    name = db.Column(db.String, default="New chat")
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))
    updated_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))


class Source(db.Model):
    id = db.Column(db.String, primary_key=True)
    notebook_id = db.Column(db.String, db.ForeignKey("notebook.id"))
    name = db.Column(db.String)
    text = db.Column(db.Text)


class Message(db.Model):
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    notebook_id = db.Column(db.String, db.ForeignKey("notebook.id"))
    role = db.Column(db.String)
    html = db.Column(db.Text)
    created_at = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))


class UsageLog(db.Model):
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    session_id = db.Column(db.String, index=True)
    day = db.Column(db.String)
    count = db.Column(db.Integer, default=0)


with app.app_context():
    db.create_all()


def get_session_id():
    if "usage_session_id" not in session:
        session["usage_session_id"] = str(uuid.uuid4())
    return session["usage_session_id"]


def check_and_increment_usage():
    sid = get_session_id()
    today = date.today().isoformat()
    log = UsageLog.query.filter_by(session_id=sid, day=today).first()
    if not log:
        log = UsageLog(session_id=sid, day=today, count=0)
        db.session.add(log)
    if log.count >= DAILY_LIMIT:
        return False, log.count
    log.count += 1
    db.session.commit()
    return True, log.count


def usage_limit_response():
    return jsonify({"error": f"You've hit the daily limit of {DAILY_LIMIT} AI requests on this device 😅 This resets tomorrow — thanks for being an active user!"}), 429


def extract_text_from_pdf(file):
    reader = PyPDF2.PdfReader(file)
    text = ""
    for page in reader.pages:
        text += page.extract_text()
    return text


def extract_text_from_docx(file):
    doc = docx.Document(file)
    text = ""
    for para in doc.paragraphs:
        text += para.text + "\n"
    return text


def extract_text_from_pptx(file):
    prs = Presentation(file)
    text = ""
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text += shape.text + "\n"
    return text


def get_or_create_notebook():
    nb_id = session.get("notebook_id")
    if nb_id:
        nb = db.session.get(Notebook, nb_id)
        if nb:
            return nb
    nb = Notebook(id=str(uuid.uuid4()), name="New chat")
    db.session.add(nb)
    db.session.commit()
    session["notebook_id"] = nb.id
    return nb


def get_combined_text(nb_id):
    parts = []
    for src in Source.query.filter_by(notebook_id=nb_id).all():
        parts.append(f"--- Source: {src.name} ---\n{src.text}")
    return "\n\n".join(parts)


def call_claude(prompt, max_tokens=1200):
    message = client.messages.create(
        model="claude-haiku-4-5-20251001",
        max_tokens=max_tokens,
        messages=[{"role": "user", "content": prompt}]
    )
    return message.content[0].text


def parse_json_response(text):
    clean = text.strip()
    if clean.startswith("```"):
        clean = clean.split("```")[1]
        if clean.startswith("json"):
            clean = clean[4:]
    return json.loads(clean.strip())


def require_sources(nb_id):
    if Source.query.filter_by(notebook_id=nb_id).count() == 0:
        return jsonify({"error": "Add a source first, or just paste your notes in the chat box"}), 400
    return None


def save_message(nb_id, role, html):
    msg = Message(notebook_id=nb_id, role=role, html=html)
    db.session.add(msg)
    nb = db.session.get(Notebook, nb_id)
    nb.updated_at = datetime.now(timezone.utc)
    db.session.commit()


def generate_title(first_message):
    fallback = first_message[:40].strip() or "New chat"
    try:
        title = call_claude(
            f"Reply with ONLY a short 3-5 word title (no quotes, no explanation, no punctuation at the end) for a study chat that starts with this message: \"{first_message[:300]}\"",
            max_tokens=20
        )
        title = title.strip().strip('"').strip("'").split("\n")[0][:50]
        if not title or len(title) < 2 or "unable" in title.lower() or "sorry" in title.lower():
            return fallback
        return title
    except Exception:
        return fallback


SUBJECT_NOTE = "The student may be studying ANY subject - biology, chemistry, physics, math, engineering, computer science/coding, languages (Malay, French, Chinese, etc.), literature, history, business, or anything else. Automatically detect the subject from the content provided and adapt your tone, notation, vocabulary, and explanation style to fit that subject naturally. For coding/CS topics, use proper code formatting, technical accuracy, and a debugging mindset. For sciences, use correct formulas and notation. For languages, use correct grammar conventions of that language."


def strip_markdown_for_doc(text):
    text = re.sub(r"\*\*(.+?)\*\*", r"\1", text)
    text = re.sub(r"\*(.+?)\*", r"\1", text)
    text = re.sub(r"^#+\s*", "", text, flags=re.MULTILINE)
    return text


def run_python_code(code):
    try:
        with tempfile.NamedTemporaryFile(mode="w", suffix=".py", delete=False) as f:
            f.write(code)
            temp_path = f.name

        result = subprocess.run(
            [sys.executable, temp_path],
            capture_output=True,
            text=True,
            timeout=8
        )
        os.unlink(temp_path)

        return {"output": result.stdout, "error": result.stderr, "success": result.returncode == 0}
    except subprocess.TimeoutExpired:
        return {"output": "", "error": "Code took too long to run (8 second limit) - check for infinite loops.", "success": False}
    except Exception as e:
        return {"output": "", "error": str(e), "success": False}


@app.route("/")
def index():
    return render_template("index.html")


@app.route("/api/usage", methods=["GET"])
def get_usage():
    sid = get_session_id()
    today = date.today().isoformat()
    log = UsageLog.query.filter_by(session_id=sid, day=today).first()
    used = log.count if log else 0
    return jsonify({"used": used, "limit": DAILY_LIMIT})


@app.route("/api/notebooks", methods=["GET"])
def list_notebooks():
    nbs = Notebook.query.order_by(Notebook.updated_at.desc()).all()
    return jsonify({"notebooks": [{"id": n.id, "name": n.name} for n in nbs]})


@app.route("/api/notebooks", methods=["POST"])
def new_notebook():
    nb = Notebook(id=str(uuid.uuid4()), name="New chat")
    db.session.add(nb)
    db.session.commit()
    session["notebook_id"] = nb.id
    return jsonify({"id": nb.id, "name": nb.name})


@app.route("/api/notebooks/<nb_id>/switch", methods=["POST"])
def switch_notebook(nb_id):
    nb = db.session.get(Notebook, nb_id)
    if not nb:
        return jsonify({"error": "Chat not found."}), 404
    session["notebook_id"] = nb_id
    return jsonify({"ok": True})


@app.route("/api/notebooks/<nb_id>", methods=["PATCH"])
def rename_notebook(nb_id):
    nb = db.session.get(Notebook, nb_id)
    if not nb:
        return jsonify({"error": "Chat not found."}), 404
    new_name = request.json.get("name", "").strip()
    if new_name:
        nb.name = new_name
        db.session.commit()
    return jsonify({"ok": True, "name": nb.name})


@app.route("/api/notebooks/<nb_id>", methods=["DELETE"])
def delete_notebook(nb_id):
    Message.query.filter_by(notebook_id=nb_id).delete()
    Source.query.filter_by(notebook_id=nb_id).delete()
    Notebook.query.filter_by(id=nb_id).delete()
    db.session.commit()
    if session.get("notebook_id") == nb_id:
        session.pop("notebook_id", None)
    return jsonify({"ok": True})


@app.route("/api/notebooks/clear-all", methods=["POST"])
def clear_all_notebooks():
    Message.query.delete()
    Source.query.delete()
    Notebook.query.delete()
    db.session.commit()
    session.pop("notebook_id", None)
    return jsonify({"ok": True})


@app.route("/api/notebook/current", methods=["GET"])
def current_notebook():
    nb = get_or_create_notebook()
    sources = Source.query.filter_by(notebook_id=nb.id).all()
    messages = Message.query.filter_by(notebook_id=nb.id).order_by(Message.id).all()
    return jsonify({
        "id": nb.id,
        "name": nb.name,
        "sources": [{"id": s.id, "name": s.name} for s in sources],
        "messages": [{"role": m.role, "html": m.html} for m in messages]
    })


@app.route("/api/sources", methods=["POST"])
def add_source():
    nb = get_or_create_notebook()
    uploaded_file = request.files.get("file")
    pasted_text = request.form.get("text", "").strip()

    try:
        if uploaded_file and uploaded_file.filename != "":
            filename = uploaded_file.filename
            lower = filename.lower()
            if lower.endswith(".pdf"):
                text = extract_text_from_pdf(uploaded_file)
            elif lower.endswith(".docx"):
                text = extract_text_from_docx(uploaded_file)
            elif lower.endswith(".pptx"):
                text = extract_text_from_pptx(uploaded_file)
            else:
                return jsonify({"error": "Unsupported file type. Please upload PDF, DOCX, or PPTX."}), 400

            if not text.strip():
                return jsonify({"error": "Couldn't read any text from that file."}), 400

            src = Source(id=str(uuid.uuid4()), notebook_id=nb.id, name=filename, text=text)
            db.session.add(src)
            db.session.commit()
            return jsonify({"id": src.id, "name": filename})

        elif pasted_text:
            name = (pasted_text[:30] + "...") if len(pasted_text) > 30 else pasted_text
            src = Source(id=str(uuid.uuid4()), notebook_id=nb.id, name=name or "Pasted text", text=pasted_text)
            db.session.add(src)
            db.session.commit()
            return jsonify({"id": src.id, "name": src.name})

        else:
            return jsonify({"error": "No file or text provided."}), 400

    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/sources/<source_id>", methods=["DELETE"])
def delete_source(source_id):
    Source.query.filter_by(id=source_id).delete()
    db.session.commit()
    return jsonify({"ok": True})


@app.route("/api/chat", methods=["POST"])
def chat():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()

    nb = get_or_create_notebook()
    message = request.json.get("message", "").strip()
    subject_hint = request.json.get("subject_hint", "")

    if not message:
        return jsonify({"error": "Type a question first"}), 400

    is_first_message = Message.query.filter_by(notebook_id=nb.id).count() == 0
    save_message(nb.id, "user", message)
    combined = get_combined_text(nb.id)

    try:
        if combined:
            prompt = f"""You are Studyholics, a friendly, encouraging AI study buddy. {SUBJECT_NOTE} {subject_hint}

Answer the student's question using the sources below as your primary reference. If the sources don't fully cover it, you can also use your general knowledge, but mention that. Use markdown formatting (bold for key terms, bullet points for lists, code blocks for code) and 1-3 relevant emojis naturally to keep it warm and friendly. Keep explanations clear and appropriately detailed.

SOURCES:
{combined}

QUESTION:
{message}"""
        else:
            prompt = f"""You are Studyholics, a friendly, encouraging AI study buddy. {SUBJECT_NOTE} {subject_hint}

The student hasn't uploaded any sources, so just answer using your general knowledge as a helpful tutor would. Use markdown formatting (bold for key terms, bullet points for lists, code blocks for code) and 1-3 relevant emojis naturally to keep it warm and friendly. Keep explanations clear and appropriately detailed.

QUESTION:
{message}"""

        reply = call_claude(prompt)
        save_message(nb.id, "bot", reply)

        notebook_name = nb.name
        if is_first_message and nb.name == "New chat":
            notebook_name = generate_title(message)
            nb.name = notebook_name
            db.session.commit()

        return jsonify({"reply": reply, "notebook_name": notebook_name, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/quiz", methods=["POST"])
def studio_quiz():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_sources(nb.id)
    if err: return err
    combined = get_combined_text(nb.id)
    try:
        response = call_claude(f"""You are a friendly study assistant. {SUBJECT_NOTE}

Given these notes, do two things:
1. Write a clear SHORT summary (max 5 bullet points, use markdown bold for key terms)
2. Generate 5 quiz questions with answers

Notes:
{combined}

Format your response exactly like this:
SUMMARY:
- point 1
- point 2

QUIZ:
Q1: question
A1: answer

Q2: question
A2: answer""")
        parts = response.split("QUIZ:")
        summary = parts[0].replace("SUMMARY:", "").strip()
        quiz = parts[1].strip() if len(parts) > 1 else ""
        save_message(nb.id, "bot", "[Generated a summary and quiz]")
        return jsonify({"summary": summary, "quiz": quiz, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/flashcards", methods=["POST"])
def studio_flashcards():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_sources(nb.id)
    if err: return err
    combined = get_combined_text(nb.id)
    try:
        response = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Generate 8 flashcards from these notes.

Notes:
{combined}

Respond ONLY with a JSON array, no extra text, like this:
[
  {{"front": "question or term", "back": "answer or definition"}},
  {{"front": "question or term", "back": "answer or definition"}}
]""")
        cards = parse_json_response(response)
        save_message(nb.id, "bot", "[Generated flashcards]")
        return jsonify({"cards": cards, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/exam", methods=["POST"])
def studio_exam():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_sources(nb.id)
    if err: return err
    combined = get_combined_text(nb.id)
    try:
        response = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Create an 8-question multiple choice practice exam from these notes.

Notes:
{combined}

Respond ONLY with a JSON array, no extra text, like this:
[
  {{"question": "question text", "options": ["A. option 1", "B. option 2", "C. option 3", "D. option 4"], "answer": "A", "explanation": "short explanation of why this is correct"}}
]""", max_tokens=2000)
        questions = parse_json_response(response)
        save_message(nb.id, "bot", "[Generated a practice exam]")
        return jsonify({"questions": questions, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/mindmap", methods=["POST"])
def studio_mindmap():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_sources(nb.id)
    if err: return err
    combined = get_combined_text(nb.id)
    try:
        response = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Create a mind map structure from these notes with one central topic and 3-6 branches, each with 2-4 sub-points.

Notes:
{combined}

Respond ONLY with JSON, no extra text, like this:
{{"central": "main topic", "branches": [{{"label": "branch name", "points": ["sub-point 1", "sub-point 2"]}}]}}""")
        mindmap = parse_json_response(response)
        save_message(nb.id, "bot", "[Generated a mind map]")
        return jsonify({"mindmap": mindmap, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/explain", methods=["POST"])
def studio_explain():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_sources(nb.id)
    if err: return err
    combined = get_combined_text(nb.id)
    try:
        reply = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Rewrite these notes in very simple, plain language as if explaining to someone with no background in the subject. Use everyday analogies where helpful, markdown formatting, and a couple of friendly emojis. Keep it organized with clear sections.

Notes:
{combined}""", max_tokens=1500)
        save_message(nb.id, "bot", reply)
        return jsonify({"explanation": reply, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/cheatsheet", methods=["POST"])
def studio_cheatsheet():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_sources(nb.id)
    if err: return err
    combined = get_combined_text(nb.id)
    try:
        reply = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Create a dense, compact cheat sheet from these notes - only the most important definitions, formulas, and key facts. Use short bullet points and markdown bold for key terms, no fluff. Organize by topic with clear headers.

Notes:
{combined}""", max_tokens=1200)
        save_message(nb.id, "bot", "[Generated a cheat sheet]")
        return jsonify({"cheatsheet": reply, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/plan", methods=["POST"])
def studio_plan():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_sources(nb.id)
    if err: return err
    days = request.json.get("days", 7) if request.is_json else 7
    combined = get_combined_text(nb.id)
    try:
        reply = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Create a {days}-day study plan to review these notes before an exam. Spread topics across days logically, with harder/bigger topics earlier and a final review day at the end. Use markdown formatting and a friendly emoji here and there.

Notes:
{combined}

Format as:
DAY 1: topic(s) to cover
DAY 2: topic(s) to cover
...""", max_tokens=1000)
        save_message(nb.id, "bot", reply)
        return jsonify({"plan": reply, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/code/run", methods=["POST"])
def code_run():
    code = request.json.get("code", "")
    if not code.strip():
        return jsonify({"error": "Paste some code first"}), 400
    result = run_python_code(code)
    return jsonify(result)


@app.route("/api/code/explain", methods=["POST"])
def code_explain():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    code = request.json.get("code", "")
    error = request.json.get("error", "")
    if not code.strip():
        return jsonify({"error": "Paste some code first"}), 400

    try:
        if error:
            prompt = f"""You are Studyholics, a friendly coding tutor. A student's Python code produced an error. Explain in simple terms:
1. What the error means
2. Why it likely happened in THIS code
3. How to fix it (show the corrected code in a code block)

Use markdown formatting and 1-2 friendly emojis. Keep it encouraging, not condescending.

CODE:
````python
{code}
````

ERROR:
{error}"""
        else:
            prompt = f"""You are Studyholics, a friendly coding tutor. Explain what this Python code does, step by step, in simple beginner-friendly terms. Use markdown formatting with code snippets where helpful, and 1-2 friendly emojis.

CODE:
````python
{code}
```"""
        reply = call_claude(prompt, max_tokens=1200)
        return jsonify({"explanation": reply, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/code/practice", methods=["POST"])
def code_practice():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    topic = request.json.get("topic", "").strip()
    nb = get_or_create_notebook()
    combined = get_combined_text(nb.id)

    context = combined if combined else (topic if topic else "general beginner Python concepts like variables, loops, conditionals, and functions")

    try:
        response = call_claude(f"""You are a coding tutor. Based on this context, create 3 Python coding practice problems of increasing difficulty (easy, medium, hard).

CONTEXT:
{context}

Respond ONLY with a JSON array, no extra text, like this:
[
  {{"difficulty": "Easy", "title": "short title", "description": "problem description", "starter_code": "# starter code with a function signature, no solution", "solution": "complete working solution code"}},
  {{"difficulty": "Medium", "title": "short title", "description": "problem description", "starter_code": "# starter code", "solution": "complete working solution code"}},
  {{"difficulty": "Hard", "title": "short title", "description": "problem description", "starter_code": "# starter code", "solution": "complete working solution code"}}
]""", max_tokens=2000)
        problems = parse_json_response(response)
        return jsonify({"problems": problems, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/download/docx", methods=["POST"])
def download_docx():
    data = request.json
    title = data.get("title", "Studyholics Export")
    content = strip_markdown_for_doc(data.get("content", ""))

    doc = DocxDocument()
    doc.add_heading(title, level=1)
    for line in content.split("\n"):
        line = line.strip()
        if not line:
            continue
        if line.startswith("- "):
            doc.add_paragraph(line[2:], style="List Bullet")
        else:
            doc.add_paragraph(line)

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    safe_name = re.sub(r"[^a-zA-Z0-9_ -]", "", title)[:50] or "studyholics-export"
    return send_file(buf, as_attachment=True, download_name=f"{safe_name}.docx",
                      mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.route("/api/download/pdf", methods=["POST"])
def download_pdf():
    data = request.json
    title = data.get("title", "Studyholics Export")
    content = strip_markdown_for_doc(data.get("content", ""))

    buf = io.BytesIO()
    doc = SimpleDocTemplate(buf, pagesize=letter, topMargin=0.75 * inch, bottomMargin=0.75 * inch)
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("CustomTitle", parent=styles["Heading1"], spaceAfter=16)
    body_style = ParagraphStyle("CustomBody", parent=styles["Normal"], spaceAfter=8, leading=15)

    story = [Paragraph(title, title_style), Spacer(1, 12)]
    for line in content.split("\n"):
        line = line.strip()
        if not line:
            continue
        safe_line = line.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        story.append(Paragraph(safe_line, body_style))

    doc.build(story)
    buf.seek(0)
    safe_name = re.sub(r"[^a-zA-Z0-9_ -]", "", title)[:50] or "studyholics-export"
    return send_file(buf, as_attachment=True, download_name=f"{safe_name}.pdf", mimetype="application/pdf")


if __name__ == "__main__":
    app.run(debug=True)
