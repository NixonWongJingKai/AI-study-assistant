from flask import Flask, render_template, request, jsonify
from anthropic import Anthropic
from dotenv import load_dotenv
import os
import PyPDF2
import docx
import base64
import json
from pptx import Presentation

load_dotenv()

app = Flask(__name__)
client = Anthropic(api_key=os.getenv("ANTHROPIC_API_KEY"))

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

def build_prompt(notes):
    return f"""You are a study assistant. Given these notes, do two things:

1. Write a clear SHORT summary (max 5 bullet points)
2. Generate 5 quiz questions with answers

Notes:
{notes}

Format your response exactly like this:
SUMMARY:
- point 1
- point 2

QUIZ:
Q1: question
A1: answer

Q2: question
A2: answer"""

def build_flashcard_prompt(notes):
    return f"""You are a study assistant. Generate 8 flashcards from these notes.

Notes:
{notes}

Respond ONLY with a JSON array, no extra text, like this:
[
  {{"front": "question or term", "back": "answer or definition"}},
  {{"front": "question or term", "back": "answer or definition"}}
]"""

@app.route("/", methods=["GET", "POST"])
def index():
    summary = None
    quiz = None
    error = None

    if request.method == "POST":
        notes = request.form.get("notes", "")
        uploaded_file = request.files.get("file")
        messages_content = []

        try:
            if uploaded_file and uploaded_file.filename != "":
                filename = uploaded_file.filename.lower()

                if filename.endswith(".pdf"):
                    notes = extract_text_from_pdf(uploaded_file)
                    messages_content = [{"type": "text", "text": build_prompt(notes)}]
                elif filename.endswith(".docx"):
                    notes = extract_text_from_docx(uploaded_file)
                    messages_content = [{"type": "text", "text": build_prompt(notes)}]
                elif filename.endswith(".pptx"):
                    notes = extract_text_from_pptx(uploaded_file)
                    messages_content = [{"type": "text", "text": build_prompt(notes)}]
                elif filename.endswith((".png", ".jpg", ".jpeg", ".webp")):
                    image_data = base64.standard_b64encode(uploaded_file.read()).decode("utf-8")
                    ext = filename.split(".")[-1]
                    media_type = f"image/{'jpeg' if ext == 'jpg' else ext}"
                    messages_content = [
                        {"type": "image", "source": {"type": "base64", "media_type": media_type, "data": image_data}},
                        {"type": "text", "text": """You are a study assistant. Look at this image and do two things:

1. Write a clear SHORT summary (max 5 bullet points)
2. Generate 5 quiz questions with answers

Format your response exactly like this:
SUMMARY:
- point 1
- point 2

QUIZ:
Q1: question
A1: answer

Q2: question
A2: answer"""}
                    ]
                else:
                    error = "Unsupported file type."

            elif notes:
                messages_content = [{"type": "text", "text": build_prompt(notes)}]
            else:
                error = "Please paste some notes or upload a file."

            if messages_content:
                message = client.messages.create(
                    model="claude-haiku-4-5-20251001",
                    max_tokens=1000,
                    messages=[{"role": "user", "content": messages_content}]
                )
                response = message.content[0].text
                parts = response.split("QUIZ:")
                summary = parts[0].replace("SUMMARY:", "").strip()
                quiz = parts[1].strip() if len(parts) > 1 else ""

        except Exception as e:
            error = str(e)

    return render_template("index.html", summary=summary, quiz=quiz, error=error)

@app.route("/flashcards", methods=["POST"])
def flashcards():
    notes = request.form.get("notes", "")
    uploaded_file = request.files.get("file")
    error = None
    cards = []

    try:
        if uploaded_file and uploaded_file.filename != "":
            filename = uploaded_file.filename.lower()
            if filename.endswith(".pdf"):
                notes = extract_text_from_pdf(uploaded_file)
            elif filename.endswith(".docx"):
                notes = extract_text_from_docx(uploaded_file)
            elif filename.endswith(".pptx"):
                notes = extract_text_from_pptx(uploaded_file)

        if notes:
            message = client.messages.create(
                model="claude-haiku-4-5-20251001",
                max_tokens=1000,
                messages=[{"role": "user", "content": build_flashcard_prompt(notes)}]
            )
            response = message.content[0].text
            clean = response.strip()
            if clean.startswith("```"):
                clean = clean.split("```")[1]
                if clean.startswith("json"):
                    clean = clean[4:]
            cards = json.loads(clean.strip())
        else:
            error = "Please paste notes or upload a file."

    except Exception as e:
        error = str(e)

    return render_template("flashcards.html", cards=cards, error=error)

if __name__ == "__main__":
    app.run(debug=True)