# Grade 6 AI Mathematics Lesson Planner

A private local web application for preparing a Sunday–Thursday Grade 6 Mathematics weekly plan and exporting it as an editable `.docx` Word document.

## Features
- Five fixed teaching days: Sunday, Monday, Tuesday, Wednesday, Thursday.
- Instructor name prefilled as **Rekan Ramadhan Salim** (editable).
- Mathematics and Grade 6 are prefilled.
- Enter a different topic and examples/textbook references for every day.
- AI generation when an OpenAI API key is configured.
- Built-in structured lesson-plan generator works without an API key.
- Preview, save plans to a database, view saved history, and download Word documents.
- Word layout follows the uploaded example's five-column lesson structure:
  1. Topic and SMART learning objectives (Bloom's)
  2. Materials and methods of teaching
  3. Instructional sequence (25 minutes)
  4. Assessment and evaluation (5 minutes)
  5. Closure and next steps (5 minutes)

## 1. Requirements
- Python 3.10 or newer
- VS Code
- For MySQL storage: MySQL Server 8 and a database/user
- Internet is only needed to install packages and use the optional OpenAI API.

## 2. Open the project in VS Code
Extract the ZIP, then open the `grade6_ai_lesson_planner` folder in VS Code.

Open the VS Code terminal in that folder.

### Windows
```bash
py -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

### macOS / Linux
```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
cp .env.example .env
```

Edit `.env` and set a strong `SECRET_KEY`.

## 3. Database setup

### Easiest: SQLite
No database installation is needed. The app creates `lesson_plans.db` automatically when it starts.

### MySQL
Create a database and a dedicated user in MySQL Workbench or the MySQL command line:

```sql
CREATE DATABASE grade6_planner CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;
CREATE USER 'lesson_user'@'localhost' IDENTIFIED BY 'choose_a_strong_password';
GRANT ALL PRIVILEGES ON grade6_planner.* TO 'lesson_user'@'localhost';
FLUSH PRIVILEGES;
```

Then edit `.env`:
```env
DATABASE_URL=mysql+pymysql://lesson_user:choose_a_strong_password@localhost/grade6_planner?charset=utf8mb4
```
Use URL-safe characters in the database password, or URL-encode special characters.

The database tables are created automatically at first launch.

## 4. Optional AI setup
To use AI generation, add your own API key to `.env`:
```env
OPENAI_API_KEY=your_api_key_here
OPENAI_MODEL=gpt-4o-mini
```
Keep the key private. Never put it in `static/app.js`, HTML, or a public repository. API usage may cost money depending on your provider account.

If no API key is configured, the built-in generator still creates a structured five-day plan. It uses your topics and examples as context but is less tailored than the AI mode.

## 5. Run the website
```bash
python app.py
```
Open this address in your browser:
`http://127.0.0.1:5000`

To stop the server, press `Ctrl + C` in the terminal.

## 6. Weekly workflow
1. Enter the week label, for example `10th week`.
2. Enter the date range yourself.
3. Enter Sunday's topic and examples.
4. Enter Monday's topic and examples, then continue through Thursday.
5. Click **Generate my weekly plan**.
6. Review all five lesson sections.
7. Click **Download Word document (.docx)**.
8. Optionally click **Save to my history** to keep a database copy.

Example inputs:
- Sunday: Integers — introduce positive and negative integers; number-line examples.
- Monday: Solving Integer Exercises — textbook page and exercise numbers.
- Tuesday: Adding and Subtracting Integers — supplied examples.
- Wednesday: Integer Word Problems — teacher-provided questions.
- Thursday: Review of Integers — mixed practice and recap.

The planner does not invent textbook page numbers or exercise numbers. Add them to the examples/reference field when you want them included.

## Important notes
- This starter app is intended for private use on your own computer.
- The development server is bound to `127.0.0.1`, so it is not exposed to your local network by default.
- The generated Word file is editable. Check the content and school-specific requirements before submitting it.
- The uploaded reference showed 35 minutes in total (25 minutes instruction, 5 minutes assessment, 5 minutes closure). The exported plan keeps that timing structure.
- School logos are not included because no separate high-resolution logo files were supplied. They can be added later.
