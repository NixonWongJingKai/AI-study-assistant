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
import base64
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


class TopicMastery(db.Model):
    id = db.Column(db.Integer, primary_key=True, autoincrement=True)
    notebook_id = db.Column(db.String, index=True)
    topic = db.Column(db.String)
    correct_count = db.Column(db.Integer, default=0)
    wrong_count = db.Column(db.Integer, default=0)
    last_seen = db.Column(db.DateTime, default=lambda: datetime.now(timezone.utc))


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


def extract_text_from_image(file):
    image_bytes = file.read()
    image_data = base64.standard_b64encode(image_bytes).decode("utf-8")
    filename = file.filename.lower()
    ext = filename.split(".")[-1]
    media_type = f"image/{'jpeg' if ext in ('jpg', 'jpeg') else ext}"
    message = client.messages.create(
        model="claude-haiku-4-5-20251001",
        max_tokens=2000,
        messages=[{
            "role": "user",
            "content": [
                {"type": "image", "source": {"type": "base64", "media_type": media_type, "data": image_data}},
                {"type": "text", "text": "Transcribe ALL text visible in this image exactly as written, including handwritten notes, diagrams labels, equations, and any other readable content. If there are diagrams, briefly describe what they show. Output only the transcribed/described content, no extra commentary."}
            ]
        }]
    )
    return message.content[0].text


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


def get_context_text(nb_id):
    combined = get_combined_text(nb_id)
    if combined:
        return combined
    messages = Message.query.filter_by(notebook_id=nb_id, role="user").order_by(Message.id).all()
    return "\n".join(m.html for m in messages)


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
        parts = clean.split("```")
        clean = parts[1] if len(parts) > 1 else clean
        if clean.startswith("json"):
            clean = clean[4:]
    clean = clean.strip()
    try:
        return json.loads(clean)
    except json.JSONDecodeError:
        match = re.search(r"(\[.*\]|\{.*\})", clean, re.DOTALL)
        if match:
            return json.loads(match.group(1))
        raise


def require_context(nb_id):
    if not get_context_text(nb_id).strip():
        return jsonify({"error": "Add a source or chat a bit about your topic first so I have something to work with 📚"}), 400
    return None


def record_topic_result(nb_id, topic, correct):
    topic = topic.strip()[:80]
    if not topic:
        return
    entry = TopicMastery.query.filter_by(notebook_id=nb_id, topic=topic).first()
    if not entry:
        entry = TopicMastery(notebook_id=nb_id, topic=topic, correct_count=0, wrong_count=0)
        db.session.add(entry)
    if correct:
        entry.correct_count += 1
    else:
        entry.wrong_count += 1
    entry.last_seen = datetime.now(timezone.utc)
    db.session.commit()


def get_weak_topics(nb_id, limit=5):
    entries = TopicMastery.query.filter_by(notebook_id=nb_id).all()
    scored = []
    for e in entries:
        total = e.correct_count + e.wrong_count
        if total == 0:
            continue
        accuracy = e.correct_count / total
        scored.append((e.topic, accuracy, total))
    scored.sort(key=lambda x: x[1])
    return scored[:limit]


def get_mastery_summary(nb_id):
    entries = TopicMastery.query.filter_by(notebook_id=nb_id).order_by(TopicMastery.last_seen.desc()).all()
    if not entries:
        return ""
    lines = []
    for e in entries[:15]:
        total = e.correct_count + e.wrong_count
        if total == 0:
            continue
        pct = round(100 * e.correct_count / total)
        lines.append(f"- {e.topic}: {pct}% accuracy ({e.correct_count}/{total} correct)")
    if not lines:
        return ""
    return "STUDENT'S PAST PERFORMANCE (use this to calibrate difficulty - go easier on weak topics, push harder on strong ones):\n" + "\n".join(lines)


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

TONE_NOTE = "Write like a sharp, warm, genuinely engaged study partner — the way Claude talks. Be direct and clear, never robotic or stiff. Use natural sentence rhythm, vary sentence length, and sound like you actually care whether the student understands, not like a corporate FAQ bot. Avoid generic filler phrases. A little personality and warmth is good; forced enthusiasm or excessive emoji is not."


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
            elif lower.endswith((".png", ".jpg", ".jpeg", ".webp")):
                text = extract_text_from_image(uploaded_file)
            else:
                return jsonify({"error": "Unsupported file type. Please upload PDF, DOCX, PPTX, or an image (PNG/JPG)."}), 400

            if not text.strip():
                return jsonify({"error": "Couldn't read any text from that file."}), 400

            src = Source(id=str(uuid.uuid4()), notebook_id=nb.id, name=filename, text=text)
            db.session.add(src)
            db.session.commit()
            return jsonify({"id": src.id, "name": filename})

        else:
            return jsonify({"error": "No file provided."}), 400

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
            prompt = f"""You are Studyholics, an AI study buddy. {TONE_NOTE} {SUBJECT_NOTE} {subject_hint}

Answer the student's question using the sources below as your primary reference. If the sources don't fully cover it, use your general knowledge too, but mention that. Use markdown formatting (bold for key terms, bullet points for lists, code blocks for code).

SOURCES:
{combined}

QUESTION:
{message}"""
        else:
            prompt = f"""You are Studyholics, an AI study buddy. {TONE_NOTE} {SUBJECT_NOTE} {subject_hint}

The student hasn't uploaded any sources, so just answer using your general knowledge as a helpful tutor would. Use markdown formatting (bold for key terms, bullet points for lists, code blocks for code).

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


@app.route("/api/studio/summary", methods=["POST"])
def studio_summary():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_context(nb.id)
    if err: return err
    context = get_context_text(nb.id)
    try:
        summary = call_claude(f"""You are a study assistant. {TONE_NOTE} {SUBJECT_NOTE}

Write a clear summary of these notes (use markdown bold for key terms, length should scale naturally with how much content is here).

Notes:
{context}""")
        save_message(nb.id, "bot", "[Generated a summary]")
        return jsonify({"summary": summary, "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/quiz", methods=["POST"])
def studio_quiz():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_context(nb.id)
    if err: return err
    quiz_format = request.json.get("format", "mcq") if request.is_json else "mcq"
    context = get_context_text(nb.id)
    try:
        mastery_note = get_mastery_summary(nb.id)
        if quiz_format == "mcq":
            response = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

{mastery_note}

Create a 5-question multiple choice quiz from these notes. Each question must include a short "topic" field (2-4 words).

Notes:
{context}

Respond ONLY with a JSON array, no extra text, like this:
[
  {{"question": "question text", "topic": "short topic name", "options": ["A. option 1", "B. option 2", "C. option 3", "D. option 4"], "answer": "A", "explanation": "short explanation"}}
]""", max_tokens=1800)
            questions = parse_json_response(response)
            save_message(nb.id, "bot", "[Generated a multiple choice quiz]")
            return jsonify({"format": "mcq", "questions": questions, "usage_count": count})
        else:
            response = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

{mastery_note}

Create 5 open-ended quiz questions from these notes, each with a short "topic" field (2-4 words) and a model answer covering the key points a correct answer should include.

Notes:
{context}

Respond ONLY with a JSON array, no extra text, like this:
[
  {{"question": "question text", "topic": "short topic name", "model_answer": "key points a good answer should cover"}}
]""", max_tokens=1800)
            questions = parse_json_response(response)
            save_message(nb.id, "bot", "[Generated an open-ended quiz]")
            return jsonify({"format": "open", "questions": questions, "usage_count": count})
    except Exception as e:
        return jsonify({"error": f"Couldn't generate the quiz this time — try again? ({str(e)[:100]})"}), 500


@app.route("/api/quiz/check", methods=["POST"])
def quiz_check():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    data = request.json
    question = data.get("question", "")
    model_answer = data.get("model_answer", "")
    student_answer = data.get("student_answer", "")
    nb = get_or_create_notebook()

    try:
        result = call_claude(f"""You are checking a student's quiz answer. Be encouraging but honest about accuracy.

QUESTION: {question}
KEY POINTS A GOOD ANSWER SHOULD COVER: {model_answer}
STUDENT'S ANSWER: {student_answer}

Respond ONLY with JSON, no extra text:
{{"correct": true or false, "feedback": "2-3 sentence friendly feedback explaining what they got right and what's missing, in a warm conversational tone like Claude would give"}}""", max_tokens=400)
        parsed = parse_json_response(result)
        return jsonify({"correct": parsed.get("correct", False), "feedback": parsed.get("feedback", ""), "usage_count": count})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/studio/flashcards", methods=["POST"])
def studio_flashcards():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_context(nb.id)
    if err: return err
    context = get_context_text(nb.id)
    try:
        response = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Generate flashcards covering the key concepts in these notes. Decide how many flashcards are appropriate based on how much distinct content is here — a short topic might only need 5-6, a dense set of notes might need 20+. Don't pad with redundant cards, and don't skip important concepts to hit a fixed number.

Notes:
{context}

Respond ONLY with a JSON array, no extra text, no markdown code fences, no commentary before or after. Just the raw JSON array exactly like this:
[{{"front": "question or term", "back": "answer or definition"}}]""", max_tokens=3000)
        cards = parse_json_response(response)
        save_message(nb.id, "bot", "[Generated flashcards]")
        return jsonify({"cards": cards, "usage_count": count})
    except Exception as e:
        return jsonify({"error": f"Couldn't generate flashcards this time — try again? ({str(e)[:100]})"}), 500


@app.route("/api/studio/exam", methods=["POST"])
def studio_exam():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_context(nb.id)
    if err: return err
    context = get_context_text(nb.id)
    mastery_note = get_mastery_summary(nb.id)
    try:
        response = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

{mastery_note}

Create an 8-question multiple choice practice exam from these notes. Each question must include a short "topic" field (2-4 words) identifying which concept it tests, so we can track the student's mastery per topic.

Notes:
{context}

Respond ONLY with a JSON array, no extra text, like this:
[
  {{"question": "question text", "topic": "short topic name", "options": ["A. option 1", "B. option 2", "C. option 3", "D. option 4"], "answer": "A", "explanation": "short explanation of why this is correct"}}
]""", max_tokens=2200)
        questions = parse_json_response(response)
        save_message(nb.id, "bot", "[Generated a practice exam]")
        return jsonify({"questions": questions, "usage_count": count})
    except Exception as e:
        return jsonify({"error": f"Couldn't generate the exam this time — try again? ({str(e)[:100]})"}), 500


@app.route("/api/exam/record", methods=["POST"])
def exam_record():
    nb = get_or_create_notebook()
    data = request.json
    topic = data.get("topic", "General")
    correct = data.get("correct", False)
    record_topic_result(nb.id, topic, correct)
    return jsonify({"ok": True})


@app.route("/api/mastery", methods=["GET"])
def mastery():
    nb = get_or_create_notebook()
    weak = get_weak_topics(nb.id, limit=8)
    return jsonify({"weak_topics": [{"topic": t, "accuracy": round(a * 100), "attempts": n} for t, a, n in weak]})


@app.route("/api/studio/mindmap", methods=["POST"])
def studio_mindmap():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_context(nb.id)
    if err: return err
    context = get_context_text(nb.id)
    try:
        response = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Create a mind map structure from these notes with one central topic and 3-6 branches, each with 2-4 sub-points.

Notes:
{context}

Respond ONLY with JSON, no extra text, like this:
{{"central": "main topic", "branches": [{{"label": "branch name", "points": ["sub-point 1", "sub-point 2"]}}]}}""")
        mindmap = parse_json_response(response)
        save_message(nb.id, "bot", "[Generated a mind map]")
        return jsonify({"mindmap": mindmap, "usage_count": count})
    except Exception as e:
        return jsonify({"error": f"Couldn't generate the mind map this time — try again? ({str(e)[:100]})"}), 500


@app.route("/api/studio/explain", methods=["POST"])
def studio_explain():
    ok, count = check_and_increment_usage()
    if not ok:
        return usage_limit_response()
    nb = get_or_create_notebook()
    err = require_context(nb.id)
    if err: return err
    context = get_context_text(nb.id)
    try:
        reply = call_claude(f"""You are a study assistant. {TONE_NOTE} {SUBJECT_NOTE}

Rewrite these notes in very simple, plain language as if explaining to someone with no background in the subject. Use everyday analogies where helpful and markdown formatting. Keep it organized with clear sections.

Notes:
{context}""", max_tokens=1800)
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
    err = require_context(nb.id)
    if err: return err
    context = get_context_text(nb.id)
    try:
        reply = call_claude(f"""You are a study assistant. {SUBJECT_NOTE}

Create a dense, compact cheat sheet from these notes - only the most important definitions, formulas, and key facts. Use short bullet points and markdown bold for key terms, no fluff. Organize by topic with clear headers.

Notes:
{context}""", max_tokens=1500)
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
    err = require_context(nb.id)
    if err: return err
    days = request.json.get("days", 7) if request.is_json else 7
    context = get_context_text(nb.id)
    try:
        reply = call_claude(f"""You are a study assistant. {TONE_NOTE} {SUBJECT_NOTE}

Create a {days}-day study plan to review these notes before an exam. Spread topics across days logically, with harder/bigger topics earlier and a final review day at the end. Use markdown formatting.

Notes:
{context}

Format as:
DAY 1: topic(s) to cover
DAY 2: topic(s) to cover
...""", max_tokens=1200)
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
            prompt = f"""You are Studyholics, a coding tutor. {TONE_NOTE} A student's Python code produced an error. Explain in simple terms:
1. What the error means
2. Why it likely happened in THIS code
3. How to fix it (show the corrected code in a code block)

CODE:
{code}

ERROR:
{error}"""
        else:
            prompt = f"""You are Studyholics, a coding tutor. {TONE_NOTE} Explain what this Python code does, step by step, in simple beginner-friendly terms. Use markdown formatting with code snippets where helpful.

CODE:
{code}"""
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
    context = get_context_text(nb.id)

    final_context = context if context else (topic if topic else "general beginner Python concepts like variables, loops, conditionals, and functions")

    try:
        response = call_claude(f"""You are a coding tutor. Based on this context, create 3 Python coding practice problems of increasing difficulty (easy, medium, hard).

CONTEXT:
{final_context}

Respond ONLY with a JSON array, no extra text, like this:
[
  {{"difficulty": "Easy", "title": "short title", "description": "problem description", "starter_code": "# starter code with a function signature, no solution", "solution": "complete working solution code"}},
  {{"difficulty": "Medium", "title": "short title", "description": "problem description", "starter_code": "# starter code", "solution": "complete working solution code"}},
  {{"difficulty": "Hard", "title": "short title", "description": "problem description", "starter_code": "# starter code", "solution": "complete working solution code"}}
]""", max_tokens=2000)
        problems = parse_json_response(response)
        return jsonify({"problems": problems, "usage_count": count})
    except Exception as e:
        return jsonify({"error": f"Couldn't generate problems this time — try again? ({str(e)[:100]})"}), 500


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