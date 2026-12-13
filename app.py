import os, re, io, csv, secrets, sqlite3
from datetime import datetime
from functools import wraps
from flask import Flask, request, redirect, url_for, session, flash, render_template, send_file, abort
from werkzeug.security import generate_password_hash, check_password_hash
from werkzeug.utils import secure_filename
from werkzeug.middleware.proxy_fix import ProxyFix
from openpyxl import Workbook
import qrcode

try:
    import psycopg
    from psycopg.rows import dict_row
except ImportError:
    psycopg = None
    dict_row = None

DB_INTEGRITY_ERRORS = (sqlite3.IntegrityError,) + ((psycopg.errors.UniqueViolation,) if psycopg else ())

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()
DB_PATH = os.environ.get("DATABASE_PATH", os.path.join(APP_DIR, "lecture_quiz.db"))
UPLOAD_DIR = os.path.join(APP_DIR, "uploads")
os.makedirs(UPLOAD_DIR, exist_ok=True)

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "change-this-secret-before-deployment")
app.config["MAX_CONTENT_LENGTH"] = 2 * 1024 * 1024
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["SESSION_COOKIE_SECURE"] = os.environ.get("RENDER", "") == "true"
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)

class HybridRow(dict):
    """Dictionary-style DB row that also supports SQLite-style numeric indexes."""
    def __getitem__(self, key):
        if isinstance(key, int):
            return list(self.values())[key]
        return super().__getitem__(key)

def hybrid_row(cursor):
    # Commands such as CREATE TABLE do not return rows, so description is None.
    if cursor.description is None:
        return lambda row: row
    names = [col.name for col in cursor.description]
    def make_row(row):
        return HybridRow(zip(names, row))
    return make_row

def sql_for_postgres(sql):
    # Translate the small SQLite placeholder subset used by this application.
    sql = re.sub(r":([A-Za-z_][A-Za-z0-9_]*)", r"%(\1)s", sql)
    sql = sql.replace("?", "%s")
    return sql

def db():
    if DATABASE_URL:
        if psycopg is None:
            raise RuntimeError("psycopg is required when DATABASE_URL is configured")
        conn = psycopg.connect(DATABASE_URL.replace("postgres://", "postgresql://", 1), row_factory=hybrid_row)
        return conn
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn

def execute(c, sql, params=None):
    if DATABASE_URL:
        return c.execute(sql_for_postgres(sql), params or ())
    return c.execute(sql, params or ())

def executemany(c, sql, params):
    if DATABASE_URL:
        cur = c.cursor()
        cur.executemany(sql_for_postgres(sql), params)
        return cur
    return c.executemany(sql, params)

def init_db():
    with db() as c:
        if DATABASE_URL:
            statements = [
                "CREATE TABLE IF NOT EXISTS admins (id BIGSERIAL PRIMARY KEY, username TEXT UNIQUE NOT NULL, password_hash TEXT NOT NULL)",
                "CREATE TABLE IF NOT EXISTS groups_list (id BIGSERIAL PRIMARY KEY, name TEXT UNIQUE NOT NULL)",
                "CREATE TABLE IF NOT EXISTS quizzes (id BIGSERIAL PRIMARY KEY, title TEXT NOT NULL, code TEXT UNIQUE NOT NULL, question_count INTEGER NOT NULL, time_limit INTEGER NOT NULL DEFAULT 0, is_active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL)",
                "CREATE TABLE IF NOT EXISTS questions (id BIGSERIAL PRIMARY KEY, quiz_id BIGINT NOT NULL REFERENCES quizzes(id), body TEXT NOT NULL, a TEXT NOT NULL, b TEXT NOT NULL, c TEXT NOT NULL, d TEXT NOT NULL, correct TEXT NOT NULL)",
                "CREATE TABLE IF NOT EXISTS attempts (id BIGSERIAL PRIMARY KEY, quiz_id BIGINT NOT NULL REFERENCES quizzes(id), full_name TEXT NOT NULL, group_name TEXT NOT NULL, score INTEGER NOT NULL, total INTEGER NOT NULL, started_at TEXT NOT NULL, finished_at TEXT NOT NULL)",
                "CREATE TABLE IF NOT EXISTS answers (id BIGSERIAL PRIMARY KEY, attempt_id BIGINT NOT NULL REFERENCES attempts(id), question_id BIGINT NOT NULL REFERENCES questions(id), selected TEXT, is_correct INTEGER NOT NULL)"
            ]
            for statement in statements:
                c.execute(statement)
            admin_exists = c.execute("SELECT id FROM admins LIMIT 1").fetchone()
            if not admin_exists:
                username = os.environ.get("ADMIN_USERNAME", "admin")
                password = os.environ.get("ADMIN_PASSWORD")
                if not password:
                    raise RuntimeError("Set ADMIN_PASSWORD in the hosting environment before first deployment")
                c.execute("INSERT INTO admins(username,password_hash) VALUES(%s,%s)",
                          (username, generate_password_hash(password)))
            if not c.execute("SELECT id FROM groups_list LIMIT 1").fetchone():
                executemany(c, "INSERT INTO groups_list(name) VALUES(%s) ON CONFLICT (name) DO NOTHING",
                            [(x,) for x in ["SE-2401", "SE-2402", "CS-2401"]])
        else:
            c.executescript("""
            CREATE TABLE IF NOT EXISTS admins (id INTEGER PRIMARY KEY, username TEXT UNIQUE NOT NULL, password_hash TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS groups_list (id INTEGER PRIMARY KEY, name TEXT UNIQUE NOT NULL);
            CREATE TABLE IF NOT EXISTS quizzes (id INTEGER PRIMARY KEY, title TEXT NOT NULL, code TEXT UNIQUE NOT NULL, question_count INTEGER NOT NULL, time_limit INTEGER NOT NULL DEFAULT 0, is_active INTEGER NOT NULL DEFAULT 1, created_at TEXT NOT NULL);
            CREATE TABLE IF NOT EXISTS questions (id INTEGER PRIMARY KEY, quiz_id INTEGER NOT NULL, body TEXT NOT NULL, a TEXT NOT NULL, b TEXT NOT NULL, c TEXT NOT NULL, d TEXT NOT NULL, correct TEXT NOT NULL, FOREIGN KEY(quiz_id) REFERENCES quizzes(id));
            CREATE TABLE IF NOT EXISTS attempts (id INTEGER PRIMARY KEY, quiz_id INTEGER NOT NULL, full_name TEXT NOT NULL, group_name TEXT NOT NULL, score INTEGER NOT NULL, total INTEGER NOT NULL, started_at TEXT NOT NULL, finished_at TEXT NOT NULL, FOREIGN KEY(quiz_id) REFERENCES quizzes(id));
            CREATE TABLE IF NOT EXISTS answers (id INTEGER PRIMARY KEY, attempt_id INTEGER NOT NULL, question_id INTEGER NOT NULL, selected TEXT, is_correct INTEGER NOT NULL, FOREIGN KEY(attempt_id) REFERENCES attempts(id), FOREIGN KEY(question_id) REFERENCES questions(id));
            """)
            if not c.execute("SELECT id FROM admins LIMIT 1").fetchone():
                username = os.environ.get("ADMIN_USERNAME", "admin")
                password = os.environ.get("ADMIN_PASSWORD", "ChangeMe123!")
                c.execute("INSERT INTO admins(username,password_hash) VALUES(?,?)",
                          (username, generate_password_hash(password)))
            if not c.execute("SELECT id FROM groups_list LIMIT 1").fetchone():
                c.executemany("INSERT OR IGNORE INTO groups_list(name) VALUES(?)",
                              [(x,) for x in ["SE-2401", "SE-2402", "CS-2401"]])

def parse_questions(text):
    blocks = re.split(r"(?im)(?=^\s*Q\s*:)", text.strip())
    parsed, errors = [], []
    for idx, block in enumerate(blocks, 1):
        if not block.strip():
            continue
        lines = [x.strip() for x in block.splitlines() if x.strip()]
        qline = next((x for x in lines if re.match(r"(?i)^Q\s*:", x)), None)
        opts = {}
        ans = None
        if not qline:
            errors.append(f"Block {idx}: missing Q: line")
            continue
        for line in lines:
            m = re.match(r"(?i)^([A-D])\s*[\)\.]\s*(.+)$", line)
            if m: opts[m.group(1).upper()] = m.group(2).strip()
            m = re.match(r"(?i)^(?:ANSWER|CORRECT)\s*:\s*([A-D])\s*$", line)
            if m: ans = m.group(1).upper()
        body = re.sub(r"(?i)^Q\s*:\s*", "", qline).strip()
        if len(opts) != 4 or ans not in opts or not body:
            errors.append(f"Block {idx}: expected Q:, A)-D), and ANSWER: A-D")
            continue
        parsed.append({"body": body, **{k.lower(): opts[k] for k in "ABCD"}, "correct": ans})
    return parsed, errors

def admin_required(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        if not session.get("admin_id"):
            return redirect(url_for("login"))
        return fn(*args, **kwargs)
    return wrapped

@app.context_processor
def inject_globals():
    return {"site_name": "Lecture Quiz"}

@app.route("/")
def index():
    return redirect(url_for("admin"))

@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        with db() as c:
            user = execute(c, "SELECT * FROM admins WHERE username=?", (request.form.get("username",""),)).fetchone()
        if user and check_password_hash(user["password_hash"], request.form.get("password","")):
            session["admin_id"] = user["id"]
            return redirect(url_for("admin"))
        flash("Incorrect username or password.", "error")
    return render_template("login.html")

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/admin")
@admin_required
def admin():
    with db() as c:
        quizzes = execute(c, """
          SELECT q.*, COUNT(DISTINCT a.id) attempts,
          ROUND(AVG(CASE WHEN a.total>0 THEN 100.0*a.score/a.total END),1) avg_score
          FROM quizzes q LEFT JOIN attempts a ON a.quiz_id=q.id
          GROUP BY q.id ORDER BY q.id DESC
        """).fetchall()
        groups = execute(c, "SELECT * FROM groups_list ORDER BY name").fetchall()
        recent = execute(c, """
          SELECT a.*, q.title FROM attempts a JOIN quizzes q ON q.id=a.quiz_id
          ORDER BY a.id DESC LIMIT 10
        """).fetchall()
    return render_template("admin.html", quizzes=quizzes, groups=groups, recent=recent)

@app.route("/groups", methods=["POST"])
@admin_required
def add_group():
    name = request.form.get("name","").strip()
    if name:
        with db() as c:
            try: execute(c, "INSERT INTO groups_list(name) VALUES(?)", (name,))
            except DB_INTEGRITY_ERRORS: flash("This group already exists.", "error")
    return redirect(url_for("admin"))

@app.route("/quiz/create", methods=["POST"])
@admin_required
def create_quiz():
    title = request.form.get("title","").strip()
    time_limit = max(0, min(180, int(request.form.get("time_limit") or 0)))
    try:
        requested_count = int(request.form.get("question_count") or 0)
    except (TypeError, ValueError):
        requested_count = 0
    file = request.files.get("question_file")
    if not title or not file or not file.filename.lower().endswith(".txt"):
        flash("Enter a quiz title and upload a .txt file.", "error")
        return redirect(url_for("admin"))
    content = file.read().decode("utf-8-sig", errors="replace")
    questions, errors = parse_questions(content)
    if errors or not questions:
        flash("TXT format error: " + "; ".join(errors[:5]), "error")
        return redirect(url_for("admin"))
    if requested_count < 1 or requested_count > len(questions):
        flash(f"Choose a question count between 1 and {len(questions)} (the uploaded bank contains {len(questions)} valid questions).", "error")
        return redirect(url_for("admin"))
    code = secrets.token_urlsafe(6).replace("-", "").replace("_", "")[:8].upper()
    with db() as c:
        insert_sql = "INSERT INTO quizzes(title,code,question_count,time_limit,is_active,created_at) VALUES(?,?,?,?,1,?)"
        if DATABASE_URL:
            insert_sql += " RETURNING id"
        cur = execute(c, insert_sql,
                      (title, code, requested_count, time_limit, datetime.now().isoformat(timespec="seconds")))
        qid = cur.fetchone()[0] if DATABASE_URL else cur.lastrowid
        executemany(c, """INSERT INTO questions(quiz_id,body,a,b,c,d,correct)
                         VALUES(:quiz_id,:body,:a,:b,:c,:d,:correct)""",
                      [dict(x, quiz_id=qid) for x in questions])
    flash(f"Quiz created successfully. Access code: {code}", "success")
    return redirect(url_for("quiz_detail", quiz_id=qid))

@app.route("/quiz/<int:quiz_id>")
@admin_required
def quiz_detail(quiz_id):
    with db() as c:
        quiz = execute(c, "SELECT * FROM quizzes WHERE id=?", (quiz_id,)).fetchone()
        if not quiz: abort(404)
        attempts = execute(c, "SELECT * FROM attempts WHERE quiz_id=? ORDER BY id DESC", (quiz_id,)).fetchall()
        bank_count = execute(c, "SELECT COUNT(*) AS total FROM questions WHERE quiz_id=?", (quiz_id,)).fetchone()["total"]
    return render_template("quiz_detail.html", quiz=quiz, attempts=attempts, bank_count=bank_count)

@app.route("/quiz/<int:quiz_id>/toggle", methods=["POST"])
@admin_required
def toggle_quiz(quiz_id):
    with db() as c:
        execute(c, "UPDATE quizzes SET is_active=1-is_active WHERE id=?", (quiz_id,))
    return redirect(url_for("quiz_detail", quiz_id=quiz_id))

@app.route("/quiz/<int:quiz_id>/delete", methods=["POST"])
@admin_required
def delete_quiz(quiz_id):
    """Permanently delete a quiz and all its questions, attempts, and answers."""
    with db() as c:
        quiz = execute(c, "SELECT id, title FROM quizzes WHERE id=?", (quiz_id,)).fetchone()
        if not quiz:
            flash("Quiz was not found.", "error")
            return redirect(url_for("admin"))
        attempt_ids = [row[0] for row in execute(c, 
            "SELECT id FROM attempts WHERE quiz_id=?", (quiz_id,)
        ).fetchall()]
        if attempt_ids:
            placeholders = ",".join("?" for _ in attempt_ids)
            execute(c, f"DELETE FROM answers WHERE attempt_id IN ({placeholders})", attempt_ids)
        execute(c, "DELETE FROM attempts WHERE quiz_id=?", (quiz_id,))
        execute(c, "DELETE FROM questions WHERE quiz_id=?", (quiz_id,))
        execute(c, "DELETE FROM quizzes WHERE id=?", (quiz_id,))
    flash(f'Quiz "{quiz["title"]}" and its results were permanently deleted.', "success")
    return redirect(url_for("admin"))

@app.route("/quiz/<int:quiz_id>/qr.png")
@admin_required
def quiz_qr(quiz_id):
    with db() as c:
        q = execute(c, "SELECT code FROM quizzes WHERE id=?", (quiz_id,)).fetchone()
    if not q: abort(404)
    url = request.url_root.rstrip("/") + url_for("join_quiz", code=q["code"])
    img = qrcode.make(url)
    out = io.BytesIO(); img.save(out, format="PNG"); out.seek(0)
    return send_file(out, mimetype="image/png", download_name="quiz-qr.png")

@app.route("/q/<code>", methods=["GET", "POST"])
def join_quiz(code):
    with db() as c:
        quiz = execute(c, "SELECT * FROM quizzes WHERE code=?", (code.upper(),)).fetchone()
        groups = execute(c, "SELECT name FROM groups_list ORDER BY name").fetchall()
    if not quiz or not quiz["is_active"]:
        return render_template("closed.html"), 404
    if request.method == "POST":
        name = re.sub(r"\s+", " ", request.form.get("full_name","").strip())
        group = request.form.get("group_name","").strip()
        if len(name) < 3 or group not in [g["name"] for g in groups]:
            flash("Enter your full name and select a valid group.", "error")
        else:
            return redirect(url_for("take_quiz", code=code.upper(), name=name, group=group))
    return render_template("join.html", quiz=quiz, groups=groups, code=code)

@app.route("/q/<code>/start")
def take_quiz(code):
    name = re.sub(r"\s+", " ", request.args.get("name","").strip())
    group = request.args.get("group","").strip()
    with db() as c:
        quiz = execute(c, "SELECT * FROM quizzes WHERE code=?", (code.upper(),)).fetchone()
        questions = execute(c, "SELECT id,body,a,b,c,d FROM questions WHERE quiz_id=?", (quiz["id"],)).fetchall() if quiz else []
    if not quiz or not quiz["is_active"] or not name or not group: abort(404)
    # Draw a fresh random sample from the full question bank for each student.
    # The chosen IDs are kept in the signed server-side session for grading.
    import random
    if len(questions) < int(quiz["question_count"]):
        abort(500, description="The question bank contains fewer questions than the configured quiz length.")
    qlist = random.sample([dict(x) for x in questions], k=int(quiz["question_count"]))
    session["quiz_run"] = {"quiz_id": quiz["id"], "code": code.upper(), "name": name, "group": group,
                           "question_ids": [x["id"] for x in qlist], "started": datetime.now().isoformat(timespec="seconds")}
    return render_template("take_quiz.html", quiz=quiz, questions=qlist)

@app.route("/q/<code>/submit", methods=["POST"])
def submit_quiz(code):
    run = session.get("quiz_run")
    if not run or run["code"] != code.upper(): abort(400)
    with db() as c:
        quiz = execute(c, "SELECT * FROM quizzes WHERE id=? AND is_active=1", (run["quiz_id"],)).fetchone()
        if not quiz: return render_template("closed.html"), 403
        qs = execute(c, "SELECT * FROM questions WHERE quiz_id=?", (quiz["id"],)).fetchall()
        by_id = {str(q["id"]): q for q in qs}
        score, total = 0, len(run["question_ids"])
        chosen = []
        for qid in run["question_ids"]:
            q = by_id[str(qid)]
            selected = request.form.get("q_"+str(qid), "")
            ok = int(selected == q["correct"])
            score += ok
            chosen.append((qid, selected, ok))
        insert_sql = """INSERT INTO attempts(quiz_id,full_name,group_name,score,total,started_at,finished_at)
                           VALUES(?,?,?,?,?,?,?)"""
        if DATABASE_URL:
            insert_sql += " RETURNING id"
        cur = execute(c, insert_sql,
                      (quiz["id"], run["name"], run["group"], score, total, run["started"], datetime.now().isoformat(timespec="seconds")))
        aid = cur.fetchone()[0] if DATABASE_URL else cur.lastrowid
        executemany(c, "INSERT INTO answers(attempt_id,question_id,selected,is_correct) VALUES(?,?,?,?)",
                      [(aid, *x) for x in chosen])
    session.pop("quiz_run", None)
    return render_template("result.html", score=score, total=total, percent=round(score*100/total) if total else 0)

@app.route("/results/<int:quiz_id>.xlsx")
@admin_required
def export_results(quiz_id):
    with db() as c:
        quiz = execute(c, "SELECT * FROM quizzes WHERE id=?", (quiz_id,)).fetchone()
        if not quiz: abort(404)
        attempts = execute(c, "SELECT * FROM attempts WHERE quiz_id=? ORDER BY finished_at", (quiz_id,)).fetchall()
        details = execute(c, """
          SELECT a.full_name,a.group_name,a.finished_at,q.body,an.selected,q.correct,an.is_correct
          FROM answers an JOIN attempts a ON a.id=an.attempt_id
          JOIN questions q ON q.id=an.question_id
          WHERE a.quiz_id=? ORDER BY a.id,q.id
        """, (quiz_id,)).fetchall()
    wb = Workbook()
    ws = wb.active; ws.title = "Results"
    ws.append(["No.", "Full name", "Group", "Correct", "Total", "Score %", "Finished at"])
    for i,a in enumerate(attempts,1):
        pct = round(a["score"]*100/a["total"]) if a["total"] else 0
        ws.append([i,a["full_name"],a["group_name"],a["score"],a["total"],pct,a["finished_at"]])
    wd = wb.create_sheet("Answer details")
    wd.append(["Full name","Group","Finished at","Question","Selected answer","Correct answer","Correct?"])
    for d in details:
        wd.append([d["full_name"],d["group_name"],d["finished_at"],d["body"],d["selected"],d["correct"],"Yes" if d["is_correct"] else "No"])
    out = io.BytesIO(); wb.save(out); out.seek(0)
    return send_file(out, as_attachment=True, download_name=f"quiz_{quiz_id}_results.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

@app.route("/change-password", methods=["GET","POST"])
@admin_required
def change_password():
    if request.method == "POST":
        old, new = request.form.get("old",""), request.form.get("new","")
        with db() as c:
            user = execute(c, "SELECT * FROM admins WHERE id=?", (session["admin_id"],)).fetchone()
            if not check_password_hash(user["password_hash"], old) or len(new) < 10:
                flash("Current password is incorrect or new password is shorter than 10 characters.", "error")
            else:
                execute(c, "UPDATE admins SET password_hash=? WHERE id=?",(generate_password_hash(new), user["id"]))
                flash("Password updated.", "success")
                return redirect(url_for("admin"))
    return render_template("change_password.html")

init_db()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
