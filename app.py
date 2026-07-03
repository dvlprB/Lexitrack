import pdfplumber
import os
import re
import json
from datetime import datetime
from google import genai
from docx import Document as DocxDocument
from flask import Flask, render_template, request, redirect, url_for, session
from werkzeug.utils import secure_filename

# --- CONFIG ---
API_KEY = "YOUR_API_KEY"
client = genai.Client(api_key=API_KEY)

app = Flask(__name__)
app.secret_key = "lexitrack_secret"

UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), "uploads")
DATA_FILE = os.path.join(os.path.dirname(__file__), "data.json")
ALLOWED_EXTENSIONS = {"pdf", "docx", "txt"}
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

documents = []
all_tasks = {}
doc_id_counter = 1
task_id_counter = 1


# --- PERSISTENCE: save/load from disk so data survives restarts ---

def save_data():
    with open(DATA_FILE, "w") as f:
        json.dump({
            "documents": documents,
            "all_tasks": {str(k): v for k, v in all_tasks.items()},
            "doc_id_counter": doc_id_counter,
            "task_id_counter": task_id_counter,
        }, f)


def load_data():
    global documents, all_tasks, doc_id_counter, task_id_counter
    if os.path.exists(DATA_FILE):
        try:
            with open(DATA_FILE, "r") as f:
                data = json.load(f)
            documents = data.get("documents", [])
            all_tasks = {int(k): v for k, v in data.get("all_tasks", {}).items()}
            doc_id_counter = data.get("doc_id_counter", 1)
            task_id_counter = data.get("task_id_counter", 1)
            print(f"[LOADED] {len(documents)} docs from disk")
        except Exception as e:
            print(f"[LOAD ERROR]: {e}")


load_data()


def allowed_file(filename):
    return "." in filename and filename.rsplit(".", 1)[1].lower() in ALLOWED_EXTENSIONS


# --- STEP 1: Extract raw text ---
def extract_text_from_file(filepath, filename):
    text = ""
    try:
        if filename.lower().endswith(".pdf"):
            with pdfplumber.open(filepath) as pdf:
                for page in pdf.pages:
                    text += (page.extract_text() or "") + "\n"
                    for table in page.extract_tables():
                        for row in table:
                            text += " | ".join(str(c).strip() if c else "" for c in row) + "\n"
        elif filename.lower().endswith(".docx"):
            docx = DocxDocument(filepath)
            text = "\n".join(p.text for p in docx.paragraphs)
        else:
            with open(filepath, 'r') as f:
                text = f.read()
    except Exception as e:
        print(f"[EXTRACT ERROR]: {e}")
    return text


# --- STEP 2: Gemini classifies doc type only ---
def classify_document(text):
    try:
        prompt = f"""Read this document and give it a short 2-3 word label describing what type it is.
Examples: "Rent Agreement", "Court Order", "Lease Deed", "Employment Contract",
"Loan Agreement", "Legal Notice", "Case Management Order", "Non-Disclosure Agreement"

Reply with ONLY the label. Nothing else. No punctuation.

Document:
{text[:1500]}"""
        response = client.models.generate_content(
            model="gemini-1.5-flash",
            contents=prompt
        )
        label = response.text.strip().replace('"', '').replace("'", "")
        print(f"[DOC TYPE]: {label}")
        return label
    except Exception as e:
        print(f"[CLASSIFY ERROR]: {e}")
        return "Legal Document"


# --- STEP 3: Regex date extraction — instant, no AI ---
def extract_dates_from_text(text):
    global task_id_counter

    month_map = {
        "january": "01", "february": "02", "march": "03", "april": "04",
        "may": "05", "june": "06", "july": "07", "august": "08",
        "september": "09", "october": "10", "november": "11", "december": "12"
    }

    found_dates = {}
    lines = text.split("\n")

    for line in lines:
        line_clean = line.strip()
        if not line_clean:
            continue

        # "01 May 2026" or "Friday, 01 May 2026"
        for m in re.finditer(
            r'(?:Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday,?\s+)?'
            r'(\d{1,2})\s+(January|February|March|April|May|June|July|August|'
            r'September|October|November|December)\s+(\d{4})',
            line_clean, re.IGNORECASE
        ):
            day = m.group(1).zfill(2)
            month = month_map[m.group(2).lower()]
            year = m.group(3)
            date_str = f"{year}-{month}-{day}"
            if date_str not in found_dates:
                found_dates[date_str] = line_clean

        # "May 1, 2026"
        for m in re.finditer(
            r'(January|February|March|April|May|June|July|August|'
            r'September|October|November|December)\s+(\d{1,2}),?\s+(\d{4})',
            line_clean, re.IGNORECASE
        ):
            month = month_map[m.group(1).lower()]
            day = m.group(2).zfill(2)
            year = m.group(3)
            date_str = f"{year}-{month}-{day}"
            if date_str not in found_dates:
                found_dates[date_str] = line_clean

        # ISO "2026-05-01"
        for m in re.finditer(r'(\d{4})-(\d{2})-(\d{2})', line_clean):
            date_str = m.group(0)
            if date_str not in found_dates:
                found_dates[date_str] = line_clean

    print(f"[DATES FOUND]: {list(found_dates.keys())}")

    today = datetime.now()
    tasks = []
    for date_str, context in found_dates.items():
        try:
            deadline_dt = datetime.strptime(date_str, "%Y-%m-%d")
        except:
            continue

        if deadline_dt < today:
            continue

        days_away = (deadline_dt - today).days
        if days_away <= 30:
            urgency, score = "high", 9
        elif days_away <= 90:
            urgency, score = "medium", 6
        else:
            urgency, score = "low", 3

        task_name = context[:80].strip(" |—-")

        tasks.append({
            "task": task_name,
            "deadline": date_str,
            "urgency": urgency,
            "priority_score": score,
            "reason": f"Deadline in {days_away} days",
            "id": task_id_counter,
            "user_date": None,
        })
        task_id_counter += 1

    tasks.sort(key=lambda t: t["deadline"])
    return tasks


# --- ROUTES ---

@app.route("/", methods=["GET", "POST"])
def login():
    if session.get("logged_in"):
        return redirect(url_for("dashboard"))
    if request.method == "POST":
        if request.form.get("password") == "lex2024":
            session["logged_in"] = True
            return redirect(url_for("dashboard"))
        return render_template("login.html", error="Invalid Key")
    return render_template("login.html")


@app.route("/dashboard")
def dashboard():
    if not session.get("logged_in"):
        return redirect(url_for("login"))
    return render_template("dashboard.html", docs=documents)


@app.route("/upload", methods=["POST"])
def upload():
    global doc_id_counter
    if not session.get("logged_in"):
        return redirect(url_for("login"))

    file = request.files.get("file")
    if not file or not allowed_file(file.filename):
        return redirect(url_for("dashboard"))

    filename = secure_filename(file.filename)
    path = os.path.join(UPLOAD_FOLDER, filename)
    file.save(path)

    current_doc_id = doc_id_counter
    doc_id_counter += 1

    text = extract_text_from_file(path, filename)
    doc_type = classify_document(text)
    tasks = extract_dates_from_text(text)

    for t in tasks:
        t["doc_id"] = current_doc_id

    all_tasks[current_doc_id] = tasks

    summary = (
        f"[{tasks[0]['urgency'].upper()}] {tasks[0]['task'][:60]} — {len(tasks)} deadlines"
        if tasks else "No upcoming dates found"
    )

    documents.insert(0, {
        "id": current_doc_id,
        "name": filename,           # FIX 3: actual filename shown on card
        "doc_type": doc_type,       # Gemini label shown as subtitle
        "snippet": summary,
        "uploaded_at": datetime.now().strftime("%d %b %Y, %I:%M %p"),
        "task_count": len(tasks),
    })

    save_data()   # FIX 2: persist to disk immediately
    return redirect(url_for("dashboard"))


@app.route("/calendar/<int:doc_id>")
def calendar(doc_id):
    if not session.get("logged_in"):
        return redirect(url_for("login"))
    tasks = all_tasks.get(doc_id, [])
    doc = next((d for d in documents if d["id"] == doc_id), None)
    return render_template("calendar.html", tasks=tasks, doc=doc)


@app.route("/set_date", methods=["POST"])
def set_date():
    if not session.get("logged_in"):
        return redirect(url_for("login"))
    doc_id = int(request.form.get("doc_id"))
    task_id = int(request.form.get("task_id"))
    user_date = request.form.get("user_date")
    for t in all_tasks.get(doc_id, []):
        if t["id"] == task_id:
            t["user_date"] = user_date
            break
    save_data()
    return redirect(url_for("calendar", doc_id=doc_id))


@app.route("/delete/<int:doc_id>", methods=["POST"])
def delete(doc_id):
    if not session.get("logged_in"):
        return redirect(url_for("login"))
    global documents
    documents = [d for d in documents if d["id"] != doc_id]
    all_tasks.pop(doc_id, None)
    save_data()
    return redirect(url_for("dashboard"))


@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


if __name__ == "__main__":
    app.run(debug=True, port=5001)