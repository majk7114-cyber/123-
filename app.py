import os, json, secrets, sqlite3, hashlib
from datetime import datetime
from functools import wraps
from io import BytesIO
from flask import Flask, render_template, request, redirect, url_for, session, flash, send_file, abort, make_response
from werkzeug.middleware.proxy_fix import ProxyFix
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

ROOT = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.environ.get("DB_PATH", os.path.join(ROOT, "survey.db"))
DEVICE_COOKIE = "ai_survey_device"
COOKIE_MAX_AGE = 60 * 60 * 24 * 365

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "")

app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)
app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=os.environ.get("COOKIE_SECURE", "true").lower() == "true",
    MAX_CONTENT_LENGTH=2 * 1024 * 1024,
)

QUESTIONS = [
    ("q1", "1 AI 인식"), ("q2_use", "2 사용 여부"),
    ("q2_frequency", "2-1 사용 빈도"), ("q3_purpose", "2-2 사용 목적"),
    ("q3_other", "기타 사용 목적"), ("q4_trust", "3 답변 신뢰도"),
    ("q5_workplace", "4 직장 내 활용"), ("q6_news", "5 뉴스 경험"),
    ("q6_positive", "5-1 긍정 사례"), ("q6_negative", "5-2 부정 사례"),
    ("q7_impact", "6 일자리 영향"), ("q7_reason", "6-1 이유"),
    ("q8_importance", "7 취업 중요도"), ("q9_intent", "8 참여 의향"),
    ("q9_reason", "8-1 참여 이유"), ("q9_field", "8-2 희망 분야"),
    ("q10_opinion", "9 추가 의견"),
]


def connect():
    os.makedirs(os.path.dirname(DB_PATH) or ".", exist_ok=True)
    con = sqlite3.connect(DB_PATH, timeout=20)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA foreign_keys=ON")
    return con


def init_db():
    with connect() as con:
        con.execute("""CREATE TABLE IF NOT EXISTS public_responses(
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            device_hash TEXT NOT NULL UNIQUE,
            submitted_at TEXT NOT NULL,
            answers TEXT NOT NULL
        )""")
        con.execute("""CREATE TABLE IF NOT EXISTS survey_settings(
            id INTEGER PRIMARY KEY CHECK(id=1), active INTEGER NOT NULL DEFAULT 1
        )""")
        con.execute("INSERT OR IGNORE INTO survey_settings(id, active) VALUES(1,1)")


def csrf_token():
    if "csrf" not in session:
        session["csrf"] = secrets.token_urlsafe(32)
    return session["csrf"]

app.jinja_env.globals["csrf_token"] = csrf_token


@app.before_request
def protect_posts():
    if request.method == "POST":
        supplied = request.form.get("csrf_token", "")
        expected = session.get("csrf", "")
        if not supplied or not expected or not secrets.compare_digest(supplied, expected):
            abort(400, "요청이 만료되었습니다. 페이지를 새로고침한 뒤 다시 시도해 주세요.")


@app.after_request
def security_headers(response):
    response.headers.setdefault("X-Content-Type-Options", "nosniff")
    response.headers.setdefault("X-Frame-Options", "DENY")
    response.headers.setdefault("Referrer-Policy", "strict-origin-when-cross-origin")
    response.headers.setdefault("Permissions-Policy", "camera=(), microphone=(), geolocation=()")
    if request.is_secure:
        response.headers.setdefault("Strict-Transport-Security", "max-age=31536000; includeSubDomains")
    return response


def admin_only(fn):
    @wraps(fn)
    def wrapped(*args, **kwargs):
        if not session.get("admin"):
            return redirect(url_for("login", next=request.path))
        return fn(*args, **kwargs)
    return wrapped


def get_device_id():
    return request.cookies.get(DEVICE_COOKIE, "").strip()


def device_hash(device_id):
    return hashlib.sha256(device_id.encode("utf-8")).hexdigest()


def attach_device_cookie(response, device_id):
    if device_id:
        response.set_cookie(
            DEVICE_COOKIE, device_id, max_age=COOKIE_MAX_AGE,
            httponly=True, secure=app.config["SESSION_COOKIE_SECURE"], samesite="Lax",
            path="/"
        )
    return response


@app.get("/")
def home():
    return redirect(url_for("take_survey"))


@app.route("/survey", methods=["GET", "POST"])
def take_survey():
    device_id = get_device_id()
    new_device = not device_id
    if new_device:
        device_id = secrets.token_urlsafe(32)

    with connect() as con:
        active = con.execute("SELECT active FROM survey_settings WHERE id=1").fetchone()["active"]
        prior = None
        if not new_device:
            prior = con.execute("SELECT id FROM public_responses WHERE device_hash=?", (device_hash(device_id),)).fetchone()

    if not active:
        response = make_response(render_template("complete.html", closed=True, already=False))
        return attach_device_cookie(response, device_id) if new_device else response
    if prior:
        response = make_response(render_template("complete.html", already=True, closed=False))
        return attach_device_cookie(response, device_id) if new_device else response

    if request.method == "POST":
        if new_device:
            # 쿠키가 없는 직접 POST는 GET에서 기기 쿠키를 발급받도록 유도
            response = make_response(redirect(url_for("take_survey")))
            return attach_device_cookie(response, device_id)
        a = {
            "q1": request.form.get("q1", ""),
            "q2_use": request.form.get("q2_use", ""),
            "q2_frequency": request.form.get("q2_frequency", ""),
            "q3_purpose": request.form.getlist("q3_purpose"),
            "q3_other": request.form.get("q3_other", "").strip(),
            "q4_trust": request.form.get("q4_trust", ""),
            "q5_workplace": request.form.get("q5_workplace", ""),
            "q6_news": request.form.get("q6_news", ""),
            "q6_positive": request.form.get("q6_positive", "").strip(),
            "q6_negative": request.form.get("q6_negative", "").strip(),
            "q7_impact": request.form.get("q7_impact", ""),
            "q7_reason": request.form.get("q7_reason", "").strip(),
            "q8_importance": request.form.get("q8_importance", ""),
            "q9_intent": request.form.get("q9_intent", ""),
            "q9_reason": request.form.get("q9_reason", "").strip(),
            "q9_field": request.form.get("q9_field", "").strip(),
            "q10_opinion": request.form.get("q10_opinion", "").strip(),
        }
        required = ["q1", "q2_use", "q4_trust", "q5_workplace", "q6_news", "q7_impact", "q8_importance", "q9_intent"]
        if any(not a.get(k) for k in required):
            flash("필수 문항을 확인해 주세요.")
            response = make_response(render_template("survey.html"))
            return attach_device_cookie(response, device_id)
        if a["q2_use"] == "사용해 본 적이 없다":
            a["q2_frequency"], a["q3_purpose"], a["q3_other"] = "", [], ""
        try:
            with connect() as con:
                con.execute(
                    "INSERT INTO public_responses(device_hash, submitted_at, answers) VALUES(?,?,?)",
                    (device_hash(device_id), datetime.now().astimezone().isoformat(timespec="seconds"), json.dumps(a, ensure_ascii=False))
                )
        except sqlite3.IntegrityError:
            response = make_response(render_template("complete.html", already=True, closed=False))
            return response
        return render_template("complete.html", already=False, closed=False)

    response = make_response(render_template("survey.html"))
    return attach_device_cookie(response, device_id) if new_device else response


@app.route("/admin/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        password = os.environ.get("SURVEY_ADMIN_PASSWORD", "")
        if password and secrets.compare_digest(request.form.get("password", ""), password):
            session.clear()
            session["admin"] = True
            session["csrf"] = secrets.token_urlsafe(32)
            return redirect(url_for("dashboard"))
        flash("비밀번호가 올바르지 않거나 서버 비밀번호가 설정되지 않았습니다.")
    return render_template("login.html")


@app.get("/admin/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))


@app.route("/admin", methods=["GET", "POST"])
@admin_only
def dashboard():
    if request.method == "POST":
        active = 1 if request.form.get("active") == "1" else 0
        with connect() as con:
            con.execute("UPDATE survey_settings SET active=? WHERE id=1", (active,))
        flash("설문 공개 상태를 변경했습니다.")
    with connect() as con:
        total = con.execute("SELECT COUNT(*) FROM public_responses").fetchone()[0]
        latest = con.execute("SELECT submitted_at FROM public_responses ORDER BY id DESC LIMIT 1").fetchone()
        active = con.execute("SELECT active FROM survey_settings WHERE id=1").fetchone()[0]
        rows = con.execute("SELECT id, submitted_at FROM public_responses ORDER BY id DESC LIMIT 100").fetchall()
    return render_template("admin.html", total=total, latest=latest[0] if latest else "—", active=active, rows=rows,
                           public_url=request.url_root.rstrip("/") + url_for("take_survey"))


@app.get("/admin/export")
@admin_only
def export():
    with connect() as con:
        rows = con.execute("SELECT submitted_at, answers FROM public_responses ORDER BY submitted_at DESC").fetchall()
    wb = Workbook()
    ws = wb.active
    ws.title = "설문 응답"
    headers = ["제출 시각"] + [label for _, label in QUESTIONS]
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="263B63")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for r in rows:
        a = json.loads(r["answers"])
        vals = [r["submitted_at"]]
        for key, _ in QUESTIONS:
            value = a.get(key, "")
            vals.append(", ".join(value) if isinstance(value, list) else value)
        ws.append(vals)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for col in ws.columns:
        letter = col[0].column_letter
        ws.column_dimensions[letter].width = min(max(14, max(len(str(c.value or "")) for c in col) + 2), 38)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(vertical="top", wrap_text=True)
    out = BytesIO()
    wb.save(out)
    out.seek(0)
    return send_file(out, as_attachment=True, download_name="AI_survey_results.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.get("/health")
def health():
    return {"status": "ok"}, 200


init_db()

if __name__ == "__main__":
    from waitress import serve
    serve(app, host="0.0.0.0", port=int(os.environ.get("PORT", "5000")))
