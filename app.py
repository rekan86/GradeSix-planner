import os, json, re
from datetime import datetime, date
from flask import Flask, render_template, request, jsonify, send_file, abort
from flask_sqlalchemy import SQLAlchemy
from dotenv import load_dotenv
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from io import BytesIO

load_dotenv()
app = Flask(__name__)
app.config["SECRET_KEY"] = os.getenv("SECRET_KEY", "change-this-local-secret")
db_url = os.getenv("DATABASE_URL", "sqlite:///lesson_plans.db")
app.config["SQLALCHEMY_DATABASE_URI"] = db_url
app.config["SQLALCHEMY_TRACK_MODIFICATIONS"] = False
db = SQLAlchemy(app)

DEFAULT_INSTRUCTOR = "Rekan Ramadhan Salim"
DAYS = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday"]

class LessonPlan(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    instructor = db.Column(db.String(160), nullable=False)
    subject = db.Column(db.String(80), default="Mathematics")
    grade = db.Column(db.String(40), default="Grade 6")
    week_label = db.Column(db.String(40), nullable=False)
    date_range = db.Column(db.String(80), nullable=False)
    duration = db.Column(db.String(40), default="35 minutes")
    lessons_json = db.Column(db.Text, nullable=False)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

def clean_text(value, limit=3000):
    return str(value or "").strip()[:limit]

def fallback_lesson(topic, examples, day):
    t = topic.strip()
    lower = t.lower()
    exercise = any(k in lower for k in ["exercise", "exercises", "practice", "revision", "review", "solving"])
    objectives = [
        f"Identify and explain the main ideas related to {t.lower()}.",
        f"Apply the appropriate mathematical rules to solve questions about {t.lower()}.",
        f"Explain answers and check solutions using clear mathematical steps."
    ]
    if exercise:
        objectives = [
            f"Recall the key rules and procedures related to {t.lower()}.",
            f"Solve a range of Grade 6 exercises about {t.lower()} accurately.",
            "Show working clearly, explain strategies, and correct common mistakes."
        ]
    materials = ["Whiteboard and markers", "Data show / projector (if available)", "Mathematics textbook", "Prepared examples and exercise questions"]
    methods = ["Direct instruction", "Guided practice", "Questions and discussion"]
    intro = ["Greet students and check attendance/homework.", f"Ask short questions to review prior knowledge connected to {t.lower()}.", "Share the lesson objective and explain why the skill is useful."]
    direct = [f"Introduce and explain the key ideas and steps for {t.lower()}.", "Model worked examples step by step on the board.", "Highlight common errors and demonstrate how to check an answer."]
    guided = ["Solve a question together and invite students to explain each step.", "Students work on selected questions individually or in pairs.", "Review answers, give feedback, and correct misunderstandings."]
    if exercise:
        intro = ["Greet students and check the previous homework.", f"Briefly review the rules needed for {t.lower()}.", "Ask students to explain one example before starting practice."]
        direct = ["Review the method for solving this type of question.", "Work through one representative exercise, explaining each step.", "Discuss common mistakes and useful checking strategies."]
        guided = ["Students solve the assigned textbook or teacher-prepared exercises.", "Support students who need help and extend learning with a challenge question.", "Check selected answers together and correct mistakes."]
    assessment = ["Ask oral questions during the lesson.", "Check students' written solutions and mathematical reasoning.", "Use a short exit question to identify who needs further support."]
    homework = "Complete the remaining textbook exercises or the teacher-assigned practice questions."
    if examples:
        homework += " Use the supplied examples as a guide."
    return {
        "day": day, "topic": t, "objectives": objectives, "materials": materials,
        "methods": methods, "introduction": intro, "direct_instruction": direct,
        "guided_practice": guided, "assessment": assessment,
        "closure": ["Summarize the main learning points.", "Ask one student to explain what they learned.", homework],
        "homework": homework, "examples": examples
    }

def generate_with_openai(instructor, week, date_range, lessons):
    key = os.getenv("OPENAI_API_KEY")
    if not key:
        return [fallback_lesson(x["topic"], x.get("examples", ""), x["day"]) for x in lessons]
    try:
        from openai import OpenAI
        client = OpenAI(api_key=key)
        prompt = {
            "role": "user",
            "content": (
                "Create a professional, realistic Grade 6 Mathematics weekly lesson plan. "
                "Return ONLY valid JSON: an array of exactly five objects with keys: day, topic, "
                "objectives (3 concise measurable items), materials (3-5 items), methods (2-4 items), "
                "introduction (2-3 steps), direct_instruction (2-4 steps), guided_practice (2-4 steps), "
                "assessment (2-3 checks), closure (2-3 items), homework (one concise assignment), examples. "
                "Use age-appropriate language, specific math pedagogy, and align activities to each day's "
                "own topic. Distinguish teaching a new concept from solving exercises/revision. "
                "Do not invent textbook page or exercise numbers; only use those supplied. "
                "Keep the five days in Sunday, Monday, Tuesday, Wednesday, Thursday order. "
                f"Instructor: {instructor}. Week: {week}. Dates: {date_range}. "
                "Daily inputs:\n" + json.dumps(lessons, ensure_ascii=False)
            )
        }
        response = client.chat.completions.create(
            model=os.getenv("OPENAI_MODEL", "gpt-4o-mini"),
            response_format={"type": "json_object"},
            messages=[
                {"role":"system","content":"You are an experienced Grade 6 mathematics curriculum planner. Be academically clear and practical."},
                prompt
            ],
            temperature=0.4
        )
        raw = response.choices[0].message.content
        parsed = json.loads(raw)
        result = parsed.get("lessons", parsed if isinstance(parsed, list) else [])
        if not isinstance(result, list) or len(result) != 5:
            raise ValueError("AI response did not contain five lessons.")
        for i, item in enumerate(result):
            item["day"] = DAYS[i]
            item.setdefault("examples", lessons[i].get("examples", ""))
            item.setdefault("homework", "Complete the assigned textbook exercises.")
        return result
    except Exception as exc:
        print("AI generation fallback:", exc)
        return [fallback_lesson(x["topic"], x.get("examples", ""), x["day"]) for x in lessons]

def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:fill'), fill)
    tcPr.append(shd)

def set_cell_text(cell, text, bold=False, color=None, size=9):
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(str(text))
    r.bold = bold
    r.font.name = "Arial"
    r.font.size = Pt(size)
    if color:
        r.font.color.rgb = RGBColor(*color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

def add_bullets(cell, items):
    cell.text = ""
    for i, item in enumerate(items or []):
        p = cell.paragraphs[0] if i == 0 else cell.add_paragraph()
        p.style = "List Bullet"
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(str(item))
        run.font.name = "Arial"
        run.font.size = Pt(8)

def build_docx(plan):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(0.55); sec.bottom_margin = Inches(0.55)
    sec.left_margin = Inches(0.45); sec.right_margin = Inches(0.45)
    styles = doc.styles
    styles["Normal"].font.name = "Arial"
    styles["Normal"].font.size = Pt(9)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run("WEEKLY LESSON PLAN")
    r.bold = True; r.font.name = "Arial"; r.font.size = Pt(22); r.font.color.rgb = RGBColor(0, 91, 160)
    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rr = sub.add_run("GRADE 6 • MATHEMATICS")
    rr.bold = True; rr.font.size = Pt(11); rr.font.color.rgb = RGBColor(80, 90, 100)

    info = doc.add_table(rows=3, cols=4)
    info.alignment = WD_TABLE_ALIGNMENT.CENTER
    info.style = "Table Grid"
    rows = [
        ("Instructor", plan["instructor"], "Subject / Course", plan.get("subject","Mathematics")),
        ("Class", plan.get("grade","Grade 6"), "Week", plan["week_label"]),
        ("Date", plan["date_range"], "Duration", plan.get("duration","35 minutes"))
    ]
    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            set_cell_text(info.cell(i,j), val, bold=(j in [0,2]), size=9)
            if j in [0,2]:
                shade(info.cell(i,j), "DCEAF5")
    doc.add_paragraph()
    for idx, lesson in enumerate(plan["lessons"]):
        h = doc.add_paragraph()
        h.paragraph_format.space_before = Pt(8)
        h.paragraph_format.space_after = Pt(4)
        hr = h.add_run(f"{lesson['day'].upper()}  |  {lesson.get('topic','')}")
        hr.bold = True; hr.font.size = Pt(14); hr.font.color.rgb = RGBColor(0, 91, 160)
        table = doc.add_table(rows=2, cols=5)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.style = "Table Grid"
        headers = [
            "1. Topic & Learning Objectives\n(SMART / Bloom's)",
            "2. Materials & Methods",
            "3. Instructional Sequence\n(25 mins)",
            "4. Assessment & Evaluation\n(5 mins)",
            "5. Closure & Next Steps\n(5 mins)"
        ]
        for j, head in enumerate(headers):
            set_cell_text(table.cell(0,j), head, bold=True, color=(255,255,255), size=8)
            shade(table.cell(0,j), "075FA5")
        add_bullets(table.cell(1,0), lesson.get("objectives",[]))
        # Materials and methods share the second column.
        cell = table.cell(1,1); cell.text = ""
        p = cell.paragraphs[0]; p.add_run("Materials").bold = True
        for item in lesson.get("materials",[]):
            p = cell.add_paragraph(style="List Bullet"); p.add_run(str(item))
        p = cell.add_paragraph(); p.add_run("Methods").bold = True
        for item in lesson.get("methods",[]):
            p = cell.add_paragraph(style="List Bullet"); p.add_run(str(item))
        for p in cell.paragraphs:
            for run in p.runs: run.font.size = Pt(7.5); run.font.name = "Arial"
        seq = []
        for label, key in [("A. Introduction & Hook","introduction"),("B. Direct Instruction / Content","direct_instruction"),("C. Guided Practice","guided_practice")]:
            seq.append(label)
            seq.extend(["• " + str(x) for x in lesson.get(key,[])])
        set_cell_text(table.cell(1,2), "\n".join(seq), size=7.5)
        add_bullets(table.cell(1,3), lesson.get("assessment",[]))
        closure = lesson.get("closure",[]) or []
        add_bullets(table.cell(1,4), closure)
        for row in table.rows:
            for cell in row.cells:
                cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        if lesson.get("examples"):
            p = doc.add_paragraph()
            p.paragraph_format.space_before = Pt(2)
            r = p.add_run("Teacher-provided examples / references: ")
            r.bold = True; r.font.size = Pt(8)
            r2 = p.add_run(lesson["examples"]); r2.font.size = Pt(8)
        if idx < 4:
            doc.add_paragraph()
    doc.add_paragraph()
    sign = doc.add_table(rows=1, cols=2)
    sign.style = "Table Grid"
    set_cell_text(sign.cell(0,0), "Academic Supervisor: ______________________", size=9)
    set_cell_text(sign.cell(0,1), "Principal: ______________________", size=9)
    out = BytesIO()
    doc.save(out); out.seek(0)
    return out

@app.route("/")
def index():
    return render_template("index.html", days=DAYS, instructor=DEFAULT_INSTRUCTOR)

@app.post("/api/generate")
def api_generate():
    data = request.get_json(force=True)
    instructor = clean_text(data.get("instructor") or DEFAULT_INSTRUCTOR, 160)
    week = clean_text(data.get("week_label"), 40)
    date_range = clean_text(data.get("date_range"), 80)
    incoming = data.get("lessons", [])
    if not week or not date_range:
        return jsonify(error="Please enter the week number/name and date range."), 400
    if len(incoming) != 5 or any(not clean_text(x.get("topic")) for x in incoming):
        return jsonify(error="Please enter a topic for all five days, Sunday through Thursday."), 400
    lessons = [{"day": DAYS[i], "topic": clean_text(incoming[i].get("topic"), 180),
                "examples": clean_text(incoming[i].get("examples"), 2500)} for i in range(5)]
    generated = generate_with_openai(instructor, week, date_range, lessons)
    return jsonify(plan={"instructor":instructor, "subject":"Mathematics", "grade":"Grade 6",
                         "week_label":week, "date_range":date_range, "duration":"35 minutes",
                         "lessons":generated})

@app.post("/api/save")
def api_save():
    data = request.get_json(force=True)
    required = ["instructor","week_label","date_range","lessons"]
    if any(not data.get(k) for k in required):
        return jsonify(error="Generate a complete plan before saving."), 400
    plan = LessonPlan(instructor=clean_text(data["instructor"],160),
                      week_label=clean_text(data["week_label"],40),
                      date_range=clean_text(data["date_range"],80),
                      duration=clean_text(data.get("duration","35 minutes"),40),
                      lessons_json=json.dumps(data["lessons"], ensure_ascii=False))
    db.session.add(plan); db.session.commit()
    return jsonify(id=plan.id, message="Plan saved successfully.")

@app.get("/api/plans")
def api_plans():
    plans = LessonPlan.query.order_by(LessonPlan.created_at.desc()).limit(30).all()
    return jsonify(plans=[{"id":p.id,"week":p.week_label,"dates":p.date_range,
                           "created":p.created_at.strftime("%Y-%m-%d %H:%M")} for p in plans])

@app.get("/download/<int:plan_id>")
def download(plan_id):
    p = LessonPlan.query.get_or_404(plan_id)
    data = {"instructor":p.instructor,"subject":p.subject,"grade":p.grade,
            "week_label":p.week_label,"date_range":p.date_range,"duration":p.duration,
            "lessons":json.loads(p.lessons_json)}
    docx = build_docx(data)
    safe_week = re.sub(r"[^A-Za-z0-9_-]+","_",p.week_label)
    return send_file(docx, as_attachment=True,
                     download_name=f"Grade6_Math_Week_{safe_week}_Lesson_Plan.docx",
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")

@app.post("/api/export-preview")
def export_preview():
    data = request.get_json(force=True)
    if not data.get("lessons") or len(data["lessons"]) != 5:
        return jsonify(error="Generate the five daily lessons first."), 400
    p = LessonPlan(instructor=clean_text(data.get("instructor") or DEFAULT_INSTRUCTOR,160),
                   week_label=clean_text(data.get("week_label"),40) or "Draft",
                   date_range=clean_text(data.get("date_range"),80) or "Dates not set",
                   lessons_json=json.dumps(data["lessons"], ensure_ascii=False))
    db.session.add(p); db.session.commit()
    return jsonify(url=f"/download/{p.id}")

with app.app_context():
    db.create_all()

if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.getenv("PORT", 5000)), debug=True)
